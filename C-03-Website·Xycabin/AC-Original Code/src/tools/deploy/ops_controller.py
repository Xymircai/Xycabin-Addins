"""Root-owned forced command. Site code and migrations run only as auditcabin."""
import fcntl
import hashlib
import json
import os
from pathlib import Path
import pwd
import re
import shutil
import signal
import stat
import subprocess
import sys
import tempfile
import time

ROOT = Path('/opt/auditcabin/repo/C-03-Website·Xycabin')
SRC = ROOT / 'src'
PAGE = ROOT / 'AA-Program/XyCabin.html'
SERVICE = 'auditcabin.service'
DB = Path('/var/lib/auditcabin/xycabin.sqlite3')
LIMIT = 8 * 1024**2

# INSERT_PINNED_HELPERS


def restore_db(rt, dbcopy):
    code = """
import os,sys,tempfile,shutil
from pathlib import Path
db=Path('/var/lib/auditcabin/xycabin.sqlite3')
with tempfile.NamedTemporaryFile(dir=db.parent, delete=False) as out:
    shutil.copyfileobj(sys.stdin.buffer,out)
    out.flush()
    os.fsync(out.fileno())
for suffix in ('-wal','-journal','-shm'):
    Path(str(db)+suffix).unlink(missing_ok=True)
os.replace(out.name,db)
"""
    with dbcopy.open('rb') as stream:
        subprocess.run(['/usr/bin/python3', '-I', '-B', '-c', code], stdin=stream, timeout=300,
                       check=True, **rt[3])


def service_runtime():
    rt = runtime(SERVICE)
    need(rt[0] == SRC and rt[2] == '/opt/auditcabin/venv/bin/python', 'unexpected service')
    need(rt[3]['user'] == pwd.getpwnam('auditcabin').pw_uid != 0, 'service identity')
    env = rt[3]['env']
    need(env.get('XYCABIN_ENV') == 'production' and env.get('XYCABIN_SECRET_KEY'), 'production environment')
    return rt


def app(rt, code, phase):
    # Never interpret an incoming script with elevated privileges.
    subprocess.run([rt[2], '-I', '-B', '-', phase], input=code.encode(), cwd=SRC,
                   timeout=300, check=True, **rt[3])


def current(path):
    safe(path)
    if not path.exists():
        return None
    st = path.lstat()
    need(stat.S_ISREG(st.st_mode) and st.st_nlink == 1 and st.st_size < 128 * 1024**2, 'unsafe file')
    return path.read_bytes()


def plan(package):
    paths = {}
    old, new = {}, {}
    for key, patches in package['patches'].items():
        need(re.fullmatch(r'site_[a-z_]+\.(css|js)|site_template\.html|xyserver/[a-z][a-z0-9_]*\.(py|js)', key), 'file')
        paths[key] = SRC / key
        old[key] = current(paths[key])
        state, new[key] = transform(key, old[key], patches)
        need(state == 'before', 'unexpected version: ' + key)
    for key, body in package['add'].items():
        need(re.fullmatch(r'xyserver/(migrations/[0-9]{4}_)?[a-z][a-z0-9_]*\.py', key), 'new module')
        paths[key] = SRC / key
        old[key] = current(paths[key])
        need(old[key] is None and paths[key].parent.is_dir(), 'module exists')
        new[key] = body.encode()
    for key, body in new.items():
        if key.endswith('.py'):
            compile(body, key, 'exec')
    need(paths, 'empty deployment')
    paths['page'] = PAGE
    page = old['page'] = current(PAGE)
    need(digest(page) == package['parent_html'], 'production HTML changed')
    a = page.index(b'<script id="site-data"')
    b = page.index(b'</script>', page.index(b'<script id="installer-assets"', a)) + len(b'</script>')
    parts = {'head': page[:a], 'scripts': page[b:]}
    for key, patches in package['page'].items():
        state, parts[key] = transform(key, parts[key], patches)
        need(state == 'before', 'unexpected page version')
    new['page'] = parts['head'] + page[a:b] + parts['scripts']
    need(protected(page) == protected(new['page']), 'protected page data changed')
    print('PASS plan', digest(page), digest(new['page']), protected(page), flush=True)
    return paths, old, new


def summary(files):
    return {key: digest(value) if value is not None else None for key, value in files.items()}


def file_hash(path):
    h = hashlib.sha256()
    with path.open('rb') as stream:
        for block in iter(lambda: stream.read(1024**2), b''):
            h.update(block)
    return h.hexdigest()


def backup_database(directory, rt):
    # Only copy a quiescent, checkpointed SQLite main file. A live WAL is a hard stop.
    path = safe(DB)
    st = path.lstat()
    need(st.st_uid == rt[3]['user'] and stat.S_ISREG(st.st_mode) and st.st_nlink == 1, 'database location')
    for suffix in ('-wal', '-journal'):
        side = safe(Path(str(path) + suffix))
        need(not side.exists() or side.stat().st_size == 0, 'database still has an active journal')
    dest = directory / 'database.sqlite3'
    need(shutil.disk_usage(directory).free > 2 * st.st_size + 256 * 1024**2, 'insufficient space')
    need(shutil.disk_usage(path.parent).free > 3 * st.st_size + 128 * 1024**2, 'insufficient migration space')
    with os.fdopen(os.open(path, os.O_RDONLY | os.O_NOFOLLOW), 'rb') as source, dest.open('xb') as out:
        need(os.path.samestat(os.fstat(source.fileno()), st), 'database changed')
        shutil.copyfileobj(source, out)
        out.flush()
        os.fsync(out.fileno())
    need(file_hash(dest) == file_hash(path) and dest.stat().st_size == st.st_size, 'database backup mismatch')
    print('PASS backup', directory, st.st_size, file_hash(dest), flush=True)
    return dest


def publish(package, checksum, rt, backup_only):
    paths, old, new = plan(package)
    base = safe(Path('/var/backups') / ('auditcabin-' + package['name']))
    need(not base.exists(), 'version already used')
    for key, value in old.items():
        need(current(paths[key]) == value, 'files changed')
        need(shutil.disk_usage(paths[key].parent).free > 256 * 1024**2, 'insufficient disk space')
    base.mkdir(mode=0o700)
    for key, value in old.items():
        if value is not None:
            (base / key).parent.mkdir(parents=True, exist_ok=True)
            save(base / key, value, 0o600)
            need((base / key).read_bytes() == value, 'file backup mismatch')
    changed = []
    restart_ok = True
    try:
        ctl('stop', SERVICE)
        need(ctl('show', '-p', 'ActiveState', '--value', SERVICE) == 'inactive', 'stop failed')
        need(all(current(p) == old[k] for k, p in paths.items()), 'concurrent edit')
        app(rt, package['probe'], 'offline')
        dbcopy = backup_database(base, rt)
        receipt = dict(package=checksum, before=summary(old), after=summary(new), database=file_hash(dbcopy))
        save(base / 'receipt.json', json.dumps(receipt, sort_keys=True).encode(), 0o600)
        if backup_only:
            return
        for key, path in paths.items():
            if old[key] != new[key]:
                restart_ok = False
                save(path, new[key])
                changed.append(key)
        need(changed, "empty update")
        need(all(current(p) == new[k] for k, p in paths.items()), 'write failed')
        app(rt, package['probe'], 'migrate')
        app(rt, package['probe'], 'after')
        restart_ok = True
    except BaseException:
        if changed:
            # Before the service accepts traffic, restore only this transaction's files.
            need(ctl('show', '-p', 'ActiveState', '--value', SERVICE) == 'inactive', 'service changed')
            for key in reversed(changed):
                need(current(paths[key]) == new[key], 'concurrent edit')
                put(paths[key], old[key])
            restore_db(rt, dbcopy)
            need(file_hash(safe(DB)) == receipt['database'], 'automatic DB rollback requires operator review')
            app(rt, package['probe'], 'before')
            restart_ok = True
            print('RESTORED pre-publication snapshot', flush=True)
        raise
    finally:
        if restart_ok or not changed:
            ctl('start', SERVICE)
    # A restarted service can accept new data. Never overwrite those writes.
    time.sleep(2)
    verify(package, checksum, service_runtime())


def verify(package, checksum, rt):
    base = safe(Path('/var/backups') / ('auditcabin-' + package['name']))
    receipt = json.loads((base / 'receipt.json').read_bytes())
    need(receipt['package'] == checksum, 'unexpected release')
    for key, expected in receipt['after'].items():
        need(digest(current(PAGE if key == 'page' else SRC / key)) == expected, 'digest mismatch: ' + key)
    app(rt, package['probe'], 'after')
    print('PASS verify', package['name'], digest(current(PAGE)), protected(current(PAGE)))


def main():
    need(os.geteuid() == 0 and len(sys.argv) == 1, 'entry')
    os.chdir('/')
    os.umask(0o077)
    os.environ.clear()
    os.environ.update(PATH='/usr/bin:/bin:/usr/sbin:/sbin', LANG='C.UTF-8')
    signal.alarm(90)
    command = sys.stdin.buffer.readline(120).decode('ascii').strip()
    if command == 'status':
        service_runtime()
        print('PASS ops-v1', ctl('is-active', SERVICE), digest(current(PAGE)), digest(Path(__file__).read_bytes()))
        return
    if command == 'logs':
        subprocess.run(['/usr/bin/journalctl', '--no-pager', '-u', SERVICE, '-n', '60'], check=True)
        return
    if command == 'restart':
        ctl('restart', SERVICE)
        time.sleep(2)
        service_runtime()
        print('PASS restart')
        return
    action, checksum = command.split()
    need(action in ('check', 'publish', 'verify', 'backup'), 'action')
    data = sys.stdin.buffer.read(LIMIT + 1)
    signal.alarm(0)
    need(len(data) <= LIMIT and digest(data) == checksum, 'package digest')
    package = json.loads(data)
    need(re.fullmatch(r'[0-9]{8}-ops-[a-z0-9-]{1,42}', package['name']), 'release name')
    rt = service_runtime()
    if action == 'verify':
        verify(package, checksum, rt)
        return
    app(rt, package['probe'], 'before')
    if action == 'check':
        plan(package)
    else:
        publish(package, checksum, rt, action == 'backup')
    print('PASS', action, package['name'], checksum)


if __name__ == '__main__':
    with os.fdopen(os.open('/run/lock/auditcabin-update.lock', os.O_WRONLY | os.O_CREAT | os.O_NOFOLLOW, 0o600), 'a') as lock:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        main()
