"""Local file desk. No shell, executable upload, link traversal or implicit overwrites."""
from collections import Counter
from contextlib import contextmanager, ExitStack
import ctypes
import hashlib
import json
import os
from pathlib import Path, PurePosixPath
import re
import secrets
import shutil
import socket
import socketserver
import stat
import struct
import tempfile
import threading
import time
import zipfile

STATE = Path('/var/lib/auditcabin-desk')
SOCKET = '/run/auditcabin-desk/files.sock'
MIB = 1024**2
MAX_UPLOAD = 200 * MIB
MAX_ZIP = 512 * MIB
HARD = (
    '/proc', '/sys', '/dev', '/run', '/etc/ssh', '/etc/ssl/private', '/etc/letsencrypt',
    '/etc/sudoers', '/etc/sudoers.d', '/etc/pam.d', '/etc/security', '/etc/polkit-1',
    '/etc/crypttab', '/etc/credstore', '/etc/credstore.encrypted', '/etc/auditcabin',
    '/var/lib/cloud', '/var/lib/private', '/var/lib/systemd/credential.secret',
    '/var/lib/auditcabin-desk', '/var/lib/auditcabin-files/operations.log',
    '/usr/local/sbin/auditcabin-desk', '/etc/systemd/system/auditcabin-desk.service',
    '/etc/default/auditcabin', '/root', '/etc/systemd/system/auditcabin.service',
    '/etc/systemd/system/auditcabin.service.d', '/var/lib/auditcabin-files',
    '/home/cabinops', '/home/cabinfiles', '/var/lib/auditcabin/sessions',
    '/var/lib/auditcabin/.config', '/var/lib/snapd/auth.json',
)
PRIVATE = set(('.ssh .gnupg .aws .kube .docker .tencentcloud .tccli .pki .secrets .env .azure '
               '.config .quarantine .netrc .git-credentials .npmrc .pypirc .bash_history '
               '.python_history .mysql_history .pgpass authorized_keys credentials '
               'shadow gshadow passwd sudoers django-secret.key id_rsa id_ed25519').split())
# All system locations require independent console authorization. This includes
# newly added top-level directories and ancestors of sensitive locations.
NORMAL = ('/data/auditcabin-files', '/var/lib/auditcabin/release-downloads',
          '/var/lib/auditcabin/release-mirror/assets', '/var/lib/auditcabin/uploads',
          '/var/lib/auditcabin/learning', '/var/lib/auditcabin/.cache/pip')
GROUPS = (('/var/lib/auditcabin',), ('/opt/auditcabin',), ('/var/backups',),
          ('/var/cache', '/var/log', '/var/lib/snapd/cache', '/var/lib/auditcabin/.cache',
           '/usr/local/qcloud/monitor/barad/log'), ('/data/auditcabin-files',))
WRITES = {'mkdir', 'upload', 'move', 'trash', 'restore', 'purge'}


def require(test, message='操作参数无效'):
    if not test:
        raise ValueError(message)


def within(path, roots):
    return any(path == r or path.startswith(r + '/') for r in roots)


def group(path):
    return next((i for i in range(len(GROUPS), 0, -1) if within(path, GROUPS[i-1])), 0)


def parts(path):
    require(isinstance(path, str) and path.startswith('/') and len(path) <= 2048)
    if path == '/':
        return []
    names = path[1:].split('/')
    require(len(names) <= 64 and not within(path, HARD), '禁止访问此路径')
    for name in names:
        key = name.lower().rstrip('~-')
        require(name not in ('', '.', '..') and name.isprintable() and '\\' not in name
                and len(name.encode()) <= 255 and key not in PRIVATE and not key.startswith(('.env.', '.desk-'))
                and not key.endswith(('.key', '.pem', '.pfx', '.p12', '.keystore', '.env', '.kdbx'))
                and not re.search(r'(^|[-_.])(secret|secrets|credentials|password|passwd|shadow|gshadow|token)([-_.]|$)', key)
                and not key.startswith(('auditcabin-ops', 'auditcabin-release', 'auditcabin-files-controller')),
                '路径无效或属于凭据保护范围')
    return names


def protected(path):
    return not within(path, NORMAL) or path in NORMAL


def movable(path):
    require(path != '/' and path not in NORMAL and not any(r.startswith(path+'/') for r in (*HARD,*NORMAL)),
            '包含受保护区域，不能整体移动')


def kind(st):
    if stat.S_ISDIR(st.st_mode):
        return 'dir'
    if stat.S_ISREG(st.st_mode) and st.st_nlink == 1:
        return 'file'
    return 'blocked'


def rename(source, target):
    if os.name == 'nt':  # sandbox tests
        os.rename(source, target)
        return
    libc = ctypes.CDLL(None, use_errno=True)
    if libc.renameat2(-100, os.fsencode(source), -100, os.fsencode(target), 1):
        err = ctypes.get_errno()
        raise OSError(err, os.strerror(err))


def info(path, st):
    return dict(path=path, name=path.rsplit('/', 1)[-1], kind=kind(st), size=st.st_size,
                time=int(st.st_mtime), uid=st.st_uid, gid=st.st_gid, mode=oct(stat.S_IMODE(st.st_mode)),
                protected=protected(path), group=group(path),
                version=f'{st.st_dev}-{st.st_ino}-{st.st_mtime_ns if os.name == "nt" else st.st_ctime_ns}-{st.st_size}')


def jsonline(value):
    return (json.dumps(value, ensure_ascii=True, separators=(',', ':')) + '\n').encode()


def copy_exact(src, dest, size):
    while size:
        block = src.read(min(size, 256 * 1024))
        require(block, '文件大小发生变化或传输中断')
        dest.write(block)
        size -= len(block)


class Desk:
    def __init__(self, root, state):
        self.root, self.state = root, state
        self.device = root.stat().st_dev
        self.hold = state/'hold'
        self.hold.mkdir(mode=0o700, exist_ok=True)
        self.lock = threading.RLock()
        self.scan_lock = threading.Lock()
        self.snapshot = {}
        self.sessions = {}

    def new_folder(self, entry):
        entry.mkdir(mode=0o750)
        if os.name != 'nt':
            parent = entry.parent.stat()
            fd = os.open(entry, os.O_RDONLY | os.O_NOFOLLOW | os.O_DIRECTORY)
            try:
                os.fchown(fd, parent.st_uid, parent.st_gid)
            finally:
                os.close(fd)

    @contextmanager
    def directory(self, path, create=False):
        names = parts(path)
        current = self.root
        with ExitStack() as stack:
            for name in names:
                entry = current/name
                if create and not os.path.lexists(entry):
                    self.new_folder(entry)
                st = entry.lstat()
                require(kind(st)=='dir' and st.st_dev==self.device, '目录受限或位于其他挂载点')
                if os.name == 'nt':
                    current = entry
                else:
                    fd = os.open(entry, os.O_DIRECTORY | os.O_NOFOLLOW | os.O_RDONLY)
                    stack.callback(os.close, fd)
                    require(os.path.samestat(st, os.fstat(fd)), '目录已更改')
                    current = Path('/proc/self/fd')/str(fd)
            yield current

    @contextmanager
    def entry(self, path, create=False):
        names = parts(path)
        require(names, '请选择具体项目')
        with self.directory(path.rsplit('/', 1)[0] or '/', create) as directory:
            yield directory/names[-1]

    def inspect(self, path, item, version=None):
        st = item.lstat()
        require(st.st_dev == self.device and kind(st) != 'blocked', '不支持链接、特殊文件或跨盘操作')
        row = info(path, st)
        require(version is None or row['version']==version, '文件已更改，请刷新后再操作')
        return row

    def read(self, path, version):
        with self.entry(path) as item:
            row = self.inspect(path, item, version)
            require(row['kind']=='file', '请选择普通文件')
            fd = os.open(item, os.O_RDONLY | getattr(os, 'O_NOFOLLOW', 0) | getattr(os, 'O_NONBLOCK', 0)
                         | getattr(os, 'O_BINARY', 0))
            try:
                st = os.fstat(fd)
                require(kind(st)=='file' and info(path, st)['version']==row['version'], '文件已更改')
                return os.fdopen(fd, 'rb'), row
            except Exception:
                os.close(fd)
                raise

    def listing(self, path):
        with self.directory(path) as directory:
            for item in directory.iterdir():
                child = path.rstrip('/')+'/'+item.name
                try:
                    parts(child)
                    st = item.lstat()
                    row = info(child, st)
                    if st.st_dev != self.device:
                        row['kind']='blocked'
                    row['disk']=getattr(st, 'st_blocks', 0)*512 if hasattr(st,'st_blocks') else st.st_size
                    yield row
                except (OSError, ValueError):
                    yield dict(path=child, name=item.name, kind='blocked', protected=True, size=0, time=0)

    def scan(self):
        # Publish only a complete generation. Never index credentials or retain file contents.
        totals, counts, candidates, skipped, largest = Counter(), Counter(), [], [], []
        pending = ['/']
        files = dirs = omitted = 0
        try:
            while pending and files+dirs+omitted < 400000:
                path = pending.pop()
                try:
                    for row in self.listing(path):
                        if row['kind']=='dir':
                            dirs += 1
                            pending.append(row['path'])
                        elif row['kind']=='file':
                            files += 1
                            totals[row['group']] += row['disk']
                            if row['size'] >= MIB:
                                candidates.append(row)
                                counts[row['name'],row['size']] += 1
                        else:
                            omitted += 1
                            if len(skipped)<500:
                                skipped.append(row)
                except (ValueError, OSError):
                    omitted += 1
                    if len(skipped)<500:
                        skipped.append(dict(path=path, name=path, kind='blocked', size=0, time=0, protected=True))
            for row in candidates:
                row['copies']=counts[row['name'],row['size']]
            candidates.sort(key=lambda r:r['size'], reverse=True)
            largest = [r for r in candidates if r['copies']>1][:1000]
            largest += [r for r in candidates if r['copies']==1][:100]
            self.snapshot = dict(time=int(time.time()), totals=dict(totals), files=files, dirs=dirs,
                                 omitted=omitted, partial=bool(pending), large=largest, skipped=skipped)
        finally:
            self.scan_lock.release()

    def summary(self, refresh):
        if (refresh or not self.snapshot) and self.scan_lock.acquire(False):
            threading.Thread(target=self.scan, daemon=True).start()
        disk = shutil.disk_usage(self.root)
        busy = self.scan_lock.locked()
        snap = self.snapshot
        return dict(total=disk.total, free=disk.free, used=disk.used, scanning=busy, roots=GROUPS,
                    **{k:v for k,v in snap.items() if k not in ('large','skipped')})

    def audit(self, req, phase):
        record = {k:req[k] for k in ('op','path','dest','actor','id','conflict','size') if k in req}
        with (self.state/'operations.jsonl').open('ab') as log:
            log.write(jsonline(dict(record, phase=phase, at=int(time.time()))))
            log.flush()
            os.fsync(log.fileno())

    def validate_tree(self, path):
        # Moving a parent must never bypass a protected descendant.
        pending = [path]
        count = 0
        while pending:
            for row in self.listing(pending.pop()):
                count += 1
                require(count <= 20000, '请拆分目录操作，每次不超过 2 万项')
                require(row['kind']!='blocked', '目录含锁定项或链接，请拆分操作')
                if row['kind']=='dir':
                    pending.append(row['path'])

    def isolate(self, item, row):
        movable(row['path'])
        if row['kind']=='dir':
            self.validate_tree(row['path'])
        ident = secrets.token_hex(16)
        data = dict(row, id=ident, removed=int(time.time()))
        manifest = self.hold/(ident+'.json')
        with manifest.open('xb') as stream:
            stream.write(jsonline(data))
            stream.flush()
            os.fsync(stream.fileno())
        self.inspect(row['path'], item, row['version'])
        rename(item, self.hold/ident)
        return ident

    def held(self):
        for manifest in self.hold.glob('*.json'):
            if (self.hold/manifest.stem).exists():
                yield json.loads(manifest.read_bytes())

    def recover(self, req):
        ident = req.get('id')
        require(isinstance(ident,str) and re.fullmatch('[0-9a-f]{32}',ident))
        manifest, item = self.hold/(ident+'.json'), self.hold/ident
        data = json.loads(manifest.read_bytes())
        require(data['path']==req['path'] and data['id']==ident)
        if req['op']=='restore':
            with self.entry(data['path']) as target:
                rename(item, target)
        else:
            require(req.get('confirm')=='永久清除 '+ident[-6:], '永久清除确认词不匹配')
            if stat.S_ISDIR(item.lstat().st_mode):
                shutil.rmtree(item)
            else:
                item.unlink()
        manifest.unlink()
        return dict(ok=True)

    def upload(self, req, source):
        size, path, conflict = req.get('size'), req['path'], req.get('conflict')
        require(type(size) is int and 0 <= size <= MAX_UPLOAD, '单文件不得超过 200 MiB')
        require(conflict in ('skip','rename','replace'))
        if conflict=='replace':
            require(req.get('confirm')=='覆盖并隔离')
        with self.entry(path, create=True) as item:
            old = None
            if os.path.lexists(item):
                if conflict=='skip':
                    return dict(skipped=True)
                if conflict=='rename':
                    for i in range(1,1001):
                        candidate = item.with_name(f'{item.stem} ({i}){item.suffix}')
                        if not os.path.lexists(candidate):
                            item = candidate
                            path = path.rsplit('/',1)[0]+'/'+item.name
                            parts(path)
                            break
                    else:
                        raise ValueError('同名文件过多')
                else:
                    old = self.inspect(path, item)
                    require(old['kind']=='file', '不能覆盖目录')
            # Stage on the same volume, out of reach of any upload target.
            with tempfile.NamedTemporaryFile(dir=self.state, delete=False) as out:
                temp = Path(out.name)
                try:
                    copy_exact(source, out, size)
                    out.flush()
                    os.fsync(out.fileno())
                except Exception:
                    out.close()
                    temp.unlink(missing_ok=True)
                    raise
            try:
                if os.name != 'nt' and within(path, NORMAL):
                    parent = item.parent.stat()
                    os.chown(temp, parent.st_uid, parent.st_gid)
                saved = self.isolate(item, old) if old else None
                try:
                    rename(temp,item)
                except Exception:
                    if saved and not os.path.lexists(item):
                        rename(self.hold/saved,item)
                        (self.hold/(saved+'.json')).unlink()
                    raise
                return dict(path=path, held=saved)
            finally:
                temp.unlink(missing_ok=True)

    def change(self, req, source):
        path, op = req['path'], req['op']
        parts(path)
        require(path != '/')
        if op in ('restore','purge'):
            return self.recover(req)
        if op=='upload':
            return self.upload(req, source)
        with self.entry(path) as item:
            if op=='mkdir':
                self.new_folder(item)
                return dict(ok=True)
            movable(path)
            row = self.inspect(path,item,req['version'])
            if op=='trash':
                require(req.get('confirm')=='移入隔离区')
                return dict(id=self.isolate(item,row))
            require(op=='move')
            dest = req['dest']
            movable(dest)
            require(not dest.startswith(path+'/'))
            if row['kind']=='dir':
                self.validate_tree(path)
            with self.entry(dest) as target:
                self.inspect(path,item,row['version'])
                rename(item,target)
            return dict(ok=True)

    def unlock(self, req):
        # A website session alone must not confer system write access.
        challenge = self.state/'challenge'
        require(req.get('confirm')=='解锁高危区写入' and challenge.is_file()
                and 0 <= time.time()-challenge.stat().st_mtime <= 300
                and secrets.compare_digest(challenge.read_text().strip(),req.get('code','')),
                '请从实例控制台取得有效的五分钟授权码')
        challenge.unlink()
        token = secrets.token_hex(32)
        self.sessions = {req['actor']:(token,time.monotonic()+300)}
        return dict(token=token, seconds=300)

    def authorized(self, req):
        token, end = self.sessions.get(req['actor'], ('',0))
        return time.monotonic() < end and secrets.compare_digest(token, req.get('token',''))

    def transfer(self, req):
        if req['op']=='zip':
            rows = req['items']
            require(isinstance(rows,list) and 1<=len(rows)<=100)
            stream = tempfile.TemporaryFile(dir=self.state)
            total = 0
            try:
                with zipfile.ZipFile(stream,'w') as archive:
                    for row in rows:
                        src, meta = self.read(row['path'], row['version'])
                        with src:
                            total += meta['size']
                            require(total<=MAX_ZIP, '打包合计上限 512 MiB')
                            with archive.open(row['path'][1:],'w') as dest:
                                copy_exact(src,dest,meta['size'])
                size = stream.tell()
                stream.seek(0)
                return dict(size=size, name='AuditCabin.zip'), stream
            except Exception:
                stream.close()
                raise
        src, meta = self.read(req['path'], req['version'])
        if req['op']=='digest':
            with src:
                h = hashlib.sha256()
                for block in iter(lambda:src.read(MIB), b''):
                    h.update(block)
                require(os.fstat(src.fileno()).st_size==meta['size'], '文件已变化')
                return dict(sha256=h.hexdigest()), None
        if req['op']=='preview' and meta['size']>8*MIB:
            src.close()
            raise ValueError('预览上限为 8 MiB')
        return meta, src

    def dispatch(self, req, source):
        op = req['op']
        if op=='summary':
            return self.summary(req.get('refresh')), None
        if op in ('list','large','held','skipped'):
            if op=='list':
                rows = list(self.listing(req['path']))
            elif op=='held':
                rows = list(self.held())
            else:
                rows = self.snapshot.get(op, [])
            text = req.get('q','').casefold()
            category = req.get('kind','')
            rows = [r for r in rows if text in r['path'].casefold() and
                    (not category or r['kind']==category or category=='copies' and r.get('copies',0)>1)]
            key = req.get('sort','name')
            require(key in ('size','name','time','removed'))
            rows.sort(key=lambda r:(r.get(key,0),r['path']), reverse=bool(req.get('desc')))
            if op=='list':
                rows.sort(key=lambda r:r['kind']!='dir')
            start = max(0,int(req.get('offset',0)))
            return dict(items=rows[start:start+100], count=len(rows), protected=not within(req.get('path','/'), NORMAL)), None
        require(re.fullmatch(r'[0-9]+:[a-f0-9]{64}',req['actor']))
        if op in ('preview','download','zip','digest'):
            paths = [item['path'] for item in req['items']] if op=='zip' else [req['path']]
            if op!='digest' and any(re.search(r'(?i)(\.sqlite3?(\W|$)|/auditcabin-config/|/swap\.img|/shadow-)', p) for p in paths):
                require(self.authorized(req), '数据库、配置快照和交换文件须先解锁高危区')
            return self.transfer(req)
        require(op in WRITES or op in ('unlock','lock'))
        with self.lock:
            self.audit(req,'start')
            try:
                if op=='unlock':
                    result = self.unlock(req)
                elif op=='lock':
                    self.sessions.pop(req['actor'],None)
                    result = dict(ok=True)
                else:
                    if protected(req['path']) or (op=='move' and protected(req['dest'])):
                        require(self.authorized(req), '高危区已锁定，请先授权')
                    result = self.change(req, source)
            except Exception:
                self.audit(req,'failed')
                raise
            self.audit(req, 'ok')
            return result, None


class Handler(socketserver.StreamRequestHandler):
    timeout = 120

    def handle(self):
        raw = self.connection.getsockopt(socket.SOL_SOCKET,socket.SO_PEERCRED,12)
        if struct.unpack('3i',raw)[1] != self.server.uid:
            return
        try:
            line = self.rfile.readline(256*1024)
            require(line.endswith(b'\n'))
            meta, stream = self.server.desk.dispatch(json.loads(line), self.rfile)
        except FileExistsError:
            meta, stream = dict(error='目标已存在，请重新选择'), None
        except FileNotFoundError:
            meta, stream = dict(error='文件不存在，请刷新当前目录'), None
        except ValueError as exc:
            meta, stream = dict(error=str(exc)[:120]), None
        except (OSError, KeyError, TypeError, AttributeError):
            meta, stream = dict(error='请求失败，请检查路径、可用空间及访问范围'), None
        try:
            self.wfile.write(jsonline(meta))
            if stream:
                copy_exact(stream,self.wfile,meta['size'])
        finally:
            if stream:
                stream.close()


def main():
    import pwd
    import sys
    os.umask(0o077)
    if sys.argv[1:]==['unlock']:
        code = secrets.token_hex(8)
        (STATE/'challenge').write_text(code)
        print('五分钟一次性授权码',code)
        return
    if sys.argv[1:]==['test']:
        import io
        with tempfile.TemporaryDirectory(dir=STATE) as temp:
            root = Path(temp)
            path = '/data/auditcabin-files/sample.txt'
            (root/'data/auditcabin-files').mkdir(parents=True)
            desk = Desk(root,root)
            def call(op, **kwargs):
                return desk.dispatch(dict(op=op,actor='1:'+'0'*64,**kwargs),io.BytesIO(b'abc'))
            call('upload',path=path,size=3,conflict='skip')
            item = call('list',path='/data/auditcabin-files')[0]['items'][0]
            with call('download',**item)[1] as stream:
                require(stream.read()==b'abc')
            (root/'data/link').symlink_to(root/'data/auditcabin-files')
            for blocked in ('/data/link','/etc/ssh','/proc','/data/../etc'):
                try:
                    call('list',path=blocked)
                except ValueError:
                    continue
                raise RuntimeError('unexpected access')
            ident = call('trash',confirm='移入隔离区',**item)[0]['id']
            call('restore',id=ident,path=path)
            require((root/path[1:]).read_bytes()==b'abc')
            print('PASS isolated broker self-test')
        return
    require(sys.argv[1:]==[])
    account = pwd.getpwnam('auditcabin')
    class LocalServer(socketserver.ThreadingMixIn, socketserver.UnixStreamServer):
        daemon_threads = True
    with LocalServer(SOCKET, Handler) as server:
        server.uid = account.pw_uid
        server.desk = Desk(Path('/'), STATE)
        os.chown(SOCKET,0,account.pw_gid)
        os.chmod(SOCKET,0o660)
        server.serve_forever()


if __name__=='__main__':
    main()
