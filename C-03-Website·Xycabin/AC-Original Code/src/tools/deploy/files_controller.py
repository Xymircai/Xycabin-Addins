"""Restricted inventory and filing operations. No generic shell or file download."""
import contextlib
import ctypes
import fcntl
import hashlib
import json
import os
from pathlib import Path
import pwd
import re
import secrets
import signal
import stat
import subprocess
import sys
import time

BASE = '/data/auditcabin-files'
USER = 'cabinfiles'
STATE = '/var/lib/auditcabin-files'
LOG = 'operations.log'
HOLD = '.quarantine'
STOP = {'/proc', '/sys', '/dev', '/run', '/etc/ssl/private', '/etc/ssh',
        '/etc/letsencrypt', '/var/lib/private', '/var/lib/cloud'}
HIDDEN = {'.ssh', '.gnupg', '.aws', '.kube', '.docker', '.env', '.azure', '.config',
          '.tencentcloud', '.tccli', '.pki', '.secrets', HOLD}
MODES = {'mkdir', 'move', 'trash', 'restore', 'purge'}
FLAGS = os.O_DIRECTORY | os.O_NOFOLLOW | os.O_RDONLY | os.O_CLOEXEC
def need(ok, why):
    if not ok:
        raise ValueError(why)

def packed(obj):
    return json.dumps(obj, sort_keys=True, separators=(',', ':'), ensure_ascii=True)

def parts(path, absolute):
    need(type(path) is str and path.startswith('/') == absolute and len(path) <= 2048, 'path type')
    if absolute and path == '/':
        return []
    names = (path[1:] if absolute else path).split('/')
    need(0 < len(names) <= 48, 'depth')
    for name in names:
        need(name and name not in {'.', '..'} and name not in HIDDEN and name.isprintable()
             and '\\' not in name and len(name.encode()) <= 255, 'unsafe name')
        if not absolute:
            need(not name.startswith('.') and not any(c in name for c in '*?[]'), 'explicit names only')
    return names

def mount_id(fd):
    if os.geteuid()!=0:
        return os.fstat(fd).st_dev
    with open('/proc/self/fdinfo/'+str(fd), encoding='ascii') as info:
        for line in info:
            if line.startswith('mnt_id:'):
                return int(line.split()[1])
    raise ValueError('mount unavailable')

def local_mounts():
    with open('/proc/self/mountinfo', encoding='ascii', errors='replace') as stream:
        lines=stream.readlines()
        need(not any(line.split()[4].startswith(BASE+'/') or line.split()[4]==BASE for line in lines),'nested mount in workspace')
        return {int(line.split()[0]) for line in lines
                if line.split(' - ',1)[1].split()[0] in
                {'ext2','ext3','ext4','xfs','btrfs','f2fs','zfs','overlay','vfat','exfat','squashfs'}}

@contextlib.contextmanager
def directory(names, base=None):
    fd = os.open('/',FLAGS) if base is None else os.dup(base)
    try:
        initial = mount_id(fd)
        current = ''
        for name in names:
            current += '/' + name
            need(current not in STOP and name not in HIDDEN, 'private or virtual directory')
            child = os.open(name,FLAGS,dir_fd=fd)
            os.close(fd)
            fd = child
            if base is not None:
                need(mount_id(fd)==initial,'mount boundary')
            elif os.geteuid()==0:
                need(mount_id(fd) in LOCAL,'nonlocal mount')
        yield fd
    finally:
        os.close(fd)

def row(name, s):
    return dict(name=name, mode=stat.filemode(s.st_mode), bytes=s.st_size, allocated=s.st_blocks*512,
                modified=s.st_mtime_ns, uid=s.st_uid, gid=s.st_gid)

def inventory(action, path, offset):
    start = time.monotonic()
    with directory(parts(path,True)) as root:
        volume = mount_id(root)
        need(volume in LOCAL, 'not local disk')
        if action=='list':
            result=[]
            with os.scandir(root) as it:
                for i,e in enumerate(it):
                    if i<offset:
                        continue
                    if len(result)>=500:
                        return dict(entries=result,next=i)
                    try:
                        result.append(row(e.name,e.stat(follow_symlinks=False)))
                    except OSError:
                        result.append(dict(name=e.name, unavailable=True))
            return dict(entries=result,next=None)
        fs=os.fstatvfs(root)
        counts={'entries':0,'skipped':0,'partial':False}
        def walk(fd,prefix,depth):
            total=os.fstat(fd).st_blocks*512
            with os.scandir(fd) as it:
                for e in it:
                    if counts['entries']>=300000 or time.monotonic()-start>35:
                        counts['partial']=True
                        break
                    counts['entries']+=1
                    item=prefix.rstrip('/')+'/'+e.name
                    try:
                        s=e.stat(follow_symlinks=False)
                        if stat.S_ISDIR(s.st_mode):
                            if depth>=48 or item in STOP or e.name in HIDDEN:
                                counts['skipped']+=1
                                continue
                            child=os.open(e.name,FLAGS,dir_fd=fd)
                            try:
                                if mount_id(child)!=volume:
                                    counts['skipped']+=1
                                    continue
                                size=walk(child,item,depth+1)
                            finally:
                                os.close(child)
                        else:
                            size=s.st_blocks*512
                            if stat.S_ISREG(s.st_mode):
                                top.append((size,item))
                                if len(top)>40:
                                    top.remove(min(top))
                        total+=size
                        if depth==0:
                            groups.append((size,item))
                            if len(groups)>100:
                                groups.remove(min(groups))
                    except OSError:
                        counts['skipped']+=1
            return total
        groups,top=[],[]
        total=walk(root,path,0)
        return dict(allocated_estimate=total, free=fs.f_bavail*fs.f_frsize,
                    volume_bytes=fs.f_blocks*fs.f_frsize, largest=sorted(top,reverse=True),
                    children=sorted(groups,reverse=True), **counts)

def file_info(fd, name, digest=False):
    s=os.stat(name,dir_fd=fd,follow_symlinks=False)
    need(stat.S_ISREG(s.st_mode) and s.st_nlink==1,'single regular file required')
    info=dict(dev=s.st_dev,ino=s.st_ino,size=s.st_size,mtime=s.st_mtime_ns,
              change=s.st_ctime_ns,uid=s.st_uid,mode=s.st_mode)
    if digest:
        f=os.open(name,os.O_NOFOLLOW|os.O_NONBLOCK|os.O_RDONLY,dir_fd=fd)
        with os.fdopen(f,'rb') as stream:
            t=os.fstat(f)
            need(t.st_dev==s.st_dev and t.st_ino==s.st_ino and stat.S_ISREG(t.st_mode)
                 and mount_id(f)==mount_id(fd) and t.st_size<=2**30,'digest denied')
            h=hashlib.sha256()
            for chunk in iter(lambda:stream.read(1024*1024),b''):
                h.update(chunk)
            need(file_info(fd,name)==info,'file changed')
            info['sha256']=h.hexdigest()
    return info

def absent(fd, name):
    try:
        os.stat(name,dir_fd=fd,follow_symlinks=False)
    except FileNotFoundError:
        return
    raise ValueError('destination occupied')

def audit(log, event, data):
    line=packed(dict(at=int(time.time()),event=event,record=data))+'\n'
    need(os.write(log,line.encode())==len(line),'audit unavailable')
    os.fsync(log)

def identity(fd):
    s=os.fstat(fd)
    return [s.st_dev,s.st_ino]

def transfer(src,dst):
    # Atomic no-overwrite even if a local administrator writes to this folder concurrently.
    rename = ctypes.CDLL(None,use_errno=True).renameat2
    rename.argtypes=[ctypes.c_int,ctypes.c_char_p,ctypes.c_int,ctypes.c_char_p,ctypes.c_uint]
    if rename(src[0],os.fsencode(src[1]),dst[0],os.fsencode(dst[1]),1):
        err=ctypes.get_errno()
        raise OSError(err,os.strerror(err))

def filing(base, trash, log, action, path, target, confirm, offset=0):
    with contextlib.ExitStack() as stack:
        def loc(p):
            names=parts(p,False)
            return stack.enter_context(directory(names[:-1],base)),names[-1]
        def ticket(key):
            need(re.fullmatch('[0-9a-f]{32}',key),'invalid ticket')
            fd=os.open(key+'.json',os.O_RDONLY|os.O_NOFOLLOW|os.O_NONBLOCK,dir_fd=trash)
            with os.fdopen(fd,'rb') as f:
                need(stat.S_ISREG(os.fstat(fd).st_mode),'manifest')
                return json.loads(f.read(32768))
        if action=='held':
            items=set(os.listdir(trash))
            keys=sorted(k for k in items if re.fullmatch('[0-9a-f]{32}',k) and k+'.json' in items)
            return dict(entries=[dict(ticket=k,**ticket(k)) for k in keys[offset:offset+500]],total=len(keys))
        if action=='digest':
            return file_info(*loc(path),digest=True)
        need(action in MODES and bool(target)==(action=='move'),'action or target')
        src=dst=None
        plan=dict(action=action,path=path,target=target)
        if action in ('restore','purge'):
            rec=ticket(path)
            src=(trash,path)
            plan['original']=rec['path']
            if action=='restore':
                dst=loc(rec['path'])
                need(identity(dst[0])==rec['parent'],'original folder changed')
        elif action=='mkdir':
            dst=loc(path)
        else:
            src=loc(path)
            if action=='move':
                dst=loc(target)
        if src:
            plan['file']=file_info(*src)
            if action in ('restore','purge'):
                need(plan['file']==rec['held'],'quarantined file changed')
        if dst:
            absent(*dst)
            plan['parent']=identity(dst[0])
        token=hashlib.sha256(packed(plan).encode()).hexdigest()
        if not confirm:
            return dict(preview=plan,confirm=token)
        need(secrets.compare_digest(token,confirm),'stale or incorrect confirmation')
        if action=='trash':
            key=secrets.token_hex(16)
            plan['ticket']=key
            dst=(trash,key)
            absent(*dst)
            absent(trash,key+'.json')
        audit(log,'begin',plan)
        if src:
            need(file_info(*src)==plan['file'],'changed before action')
        if dst:
            absent(*dst)
        if action=='mkdir':
            os.mkdir(dst[1],0o700,dir_fd=dst[0])
        elif action=='purge':
            os.unlink(path,dir_fd=trash)
        else:
            transfer(src,dst)
            if action=='trash':
                try:
                    record=dict(path=path,parent=identity(src[0]),at=int(time.time()),held=file_info(trash,key))
                    out=os.open(key+'.json',os.O_WRONLY|os.O_CREAT|os.O_EXCL|os.O_NOFOLLOW,0o600,dir_fd=trash)
                    with os.fdopen(out,'w') as stream:
                        stream.write(packed(record))
                        stream.flush()
                        os.fsync(stream.fileno())
                except BaseException:
                    absent(*src)
                    transfer(dst,src)
                    raise
        if action in ('restore','purge'):
            os.unlink(path+'.json',dir_fd=trash)
        for fd in {item[0] for item in (src,dst) if item}:
            os.fsync(fd)
        audit(log,'done',plan)
        return dict(done=plan)

def dispatch(q,me):
    need(type(q) is dict and set(q)<={'action','path','target','confirm','offset','controller'},'schema')
    need(q.get('controller')==me,'controller revision')
    action=q['action']
    path=q.get('path','')
    target=q.get('target','')
    offset=q.get('offset',0)
    confirm=q.get('confirm','')
    need(all(type(x) is str for x in (action,path,target,confirm)) and type(offset) is int
         and 0<=offset<=10000000,'argument')
    if action=='status':
        with directory(parts(BASE,True)):
            pass
        return dict(version='files-v1',digest=me,workspace=BASE)
    if action in ('list','usage'):
        return inventory(action,path,offset)
    if action in ('packages','services'):
        args=(['/usr/bin/dpkg-query','-W','-f='+'$'+'{binary:Package}\t$'+'{Version}\t$'+'{db:Status-Abbrev}\n']
              if action=='packages' else ['/usr/bin/systemctl','list-units','--type=service',
              '--all','--no-pager','--no-legend','--plain'])
        result=subprocess.check_output(args,stdin=subprocess.DEVNULL,text=True,timeout=12)
        rows=result.splitlines()
        if action=='services':
            rows=[' '.join(x.split()[:4]) for x in rows]
        return dict(entries=rows[offset:offset+500],total=len(rows))
    need(action in MODES|{'held','digest'},'unknown action')
    with directory(parts(BASE,True)):
        pass
    with directory(parts(STATE,True)) as state:
        st=os.fstat(state)
        need(st.st_uid==0 and stat.S_IMODE(st.st_mode)==0o700,'audit directory mode')
        log=os.open(LOG,os.O_WRONLY|os.O_APPEND|os.O_NOFOLLOW|os.O_NONBLOCK,dir_fd=state)
    s=os.fstat(log)
    need(stat.S_ISREG(s.st_mode) and s.st_uid==0 and s.st_nlink==1 and stat.S_IMODE(s.st_mode)==0o600,'audit mode')
    fcntl.flock(log,fcntl.LOCK_EX|fcntl.LOCK_NB)
    user=pwd.getpwnam(USER)
    need(user.pw_uid!=0 and user.pw_gid!=0,'account')
    os.setgroups([])
    os.setgid(user.pw_gid)
    os.setuid(user.pw_uid)
    with directory(parts(BASE,True)) as base:
        trash=os.open(HOLD,FLAGS,dir_fd=base)
        for fd in (base,trash):
            s=os.fstat(fd)
            need(s.st_uid==user.pw_uid and s.st_mode&0o077==0 and mount_id(fd)==mount_id(base),'workspace mode')
        return filing(base,trash,log,action,path,target,confirm,offset)

if __name__=='__main__':
    try:
        os.chdir('/')
        os.umask(0o077)
        os.environ.clear()
        os.environ.update(PATH='/usr/bin:/bin:/usr/sbin:/sbin',LANG='C.UTF-8')
        signal.alarm(90)
        need(os.geteuid()==0 and len(sys.argv)==1,'restricted entry')
        LOCAL=local_mounts()
        data=sys.stdin.buffer.readline(32769)
        need(0<len(data)<=32768,'one request required')
        decoded=json.loads(data)
        reply=dispatch(decoded,hashlib.sha256(Path(__file__).read_bytes()).hexdigest())
        print(packed(reply),flush=True)
    except Exception as e:
        print(packed(dict(error=type(e).__name__,detail=str(e)[:180])),flush=True)
        sys.exit(1)
