"""Generate an offline, administrator-reviewed receiver upgrade for the existing forced command.

No SSH key, credential, public download URL, or website patch is embedded.
The original root-owned handler is kept for an explicit reversal.
"""
import argparse
import hashlib
from pathlib import Path
import subprocess

from deploy.ssh_receiver import SITE_TRUSTED

DEPLOY = Path(__file__).resolve().parent / 'deploy'
ORIGINAL = 'fa6b1da40030880921d18dc1fcaa82e706ca2ea76b799926b5be82b7ab5a69ae'
UPGRADE = r"""sudo /usr/bin/python3 -I -B - <<'CABIN_SSH_UPGRADE'
# AuditCabin. Replace only the existing restricted receiver. No change to SSH keys or services.
from pathlib import Path
import fcntl, hashlib, os, socket, stat, subprocess, sys, tempfile
def need(value, reason):
    if not value:
        raise SystemExit(reason)
def sha(data):
    return hashlib.sha256(data).hexdigest()
def checked(path):
    st = path.lstat()
    need(stat.S_ISREG(st.st_mode) and st.st_uid == 0 and st.st_nlink == 1 and
         stat.S_IMODE(st.st_mode) == 0o600 and path.resolve() == path, 'Unsafe receiver file')
    return path.read_bytes()
def replace(path, data):
    f = tempfile.NamedTemporaryFile(dir=path.parent, delete=False)
    tmp = Path(f.name)
    try:
        with f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        need(checked(tmp) == data, 'Short write')
        os.replace(tmp, path)
    finally:
        tmp.unlink(missing_ok=True)
def run(path, command):
    return subprocess.check_output([sys.executable, '-I', '-B', str(path), command],
                                   text=True, timeout=20).strip()
os.umask(0o077)
need(os.geteuid() == 0 and socket.gethostname() == 'VM-0-17-ubuntu', 'Wrong server or user')
path = Path('/usr/local/sbin/auditcabin-release')
backup = path.with_name('auditcabin-release.pre-site-v2')
need(path.parent.resolve() == path.parent and path.parent.stat().st_uid == 0 and
     not path.parent.stat().st_mode & 0o022, 'Unsafe directory')
original = '__OLD__'
next_digest = '__NEW__'
expected = 'PASS capabilities site-v2 __ENGINE__'
operation = '__OPERATION__'
code = r'''__RECEIVER__'''.encode('utf8')
need(sha(code) == next_digest, 'Receiver copy incomplete')
compile(code, str(path), 'exec')
with open('/run/lock/auditcabin-update.lock', 'a') as lock:
    fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
    before = checked(path)
    need(sha(before) in (original, next_digest), 'Unknown receiver. Nothing changed.')
    pid = run(path, 'ping')
    need(pid.startswith('PASS ping auditcabin.service active '), 'Wrong service')
    if not backup.exists():
        need(sha(before) == original and operation == 'install', 'Missing original backup')
        with backup.open('xb') as f:
            f.write(before)
            f.flush()
            os.fsync(f.fileno())
    saved = checked(backup)
    need(sha(saved) == original, 'Backup mismatch')
    target = code if operation == 'install' else saved
    try:
        if before != target:
            replace(path, target)
        need(checked(path) == target and run(path, 'ping') == pid, 'Health check failed')
        if operation == 'install':
            need(run(path, 'capabilities') == expected, 'Incorrect installer version')
    except BaseException:
        if checked(path) == target and before != target:
            replace(path, before)
        raise
    print('PASS receiver', operation, sha(target), pid)
CABIN_SSH_UPGRADE
"""


def render(operation):
    if operation not in ('install','restore'):
        raise ValueError('Use install or restore')
    source = (DEPLOY/'ssh_receiver.py').read_text(encoding='utf8')
    if "'''" in source or 'CABIN_SSH_UPGRADE' in source:
        raise ValueError('Invalid receiver quoting')
    for key,digest in SITE_TRUSTED.items():
        text=(DEPLOY/('site_update.py' if key=='update.py' else key)).read_text('utf8')
        if hashlib.sha256(text.encode()).hexdigest()!=digest:
            raise ValueError('Review pinned installer first: '+key)
    result=(UPGRADE.replace('__OLD__',ORIGINAL)
            .replace('__ENGINE__',SITE_TRUSTED['update.py'])
            .replace('__NEW__',hashlib.sha256(source.encode()).hexdigest())
            .replace('__OPERATION__',operation).replace('__RECEIVER__',source))
    compile('\n'.join(result.splitlines()[1:-1]),'upgrade','exec')
    subprocess.run(['sh','-n'],input=result.encode(),check=True)
    return result


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('directory',type=Path)
    args=parser.parse_args()
    args.directory.mkdir(exist_ok=True,parents=True)
    for operation in ('install','restore'):
        path=args.directory/('receiver-'+operation+'.txt')
        data=render(operation).encode()
        if not path.exists():
            with path.open('xb') as f:
                f.write(data)
        if path.read_bytes()!=data:
            raise SystemExit('Conflicting receiver artifact: '+str(path))
        print('PASS',operation,len(data),hashlib.sha256(data).hexdigest())
