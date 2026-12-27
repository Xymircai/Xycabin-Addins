"""Generate the one-time device enrollment and the pinned server components."""
import ast
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import subprocess
import sys

from deploy.ssh_receiver import SITE_TRUSTED
from lighthouse_ssh import HOST_FP, fingerprint

DEPLOY = Path(__file__).resolve().parent / 'deploy'
OLD = '3bf91334aadf5e7a82391af9f8686965537dd26fdbc32aa90f35325954ae8b76'
DIR = Path(os.environ['LOCALAPPDATA']) / 'AuditCabin/Operations'


def components():
    base = (DEPLOY / 'site_update.py').read_text('utf8')
    assert sha256(base.encode()).hexdigest() == SITE_TRUSTED['update.py']
    names = ('need', 'digest', 'safe', 'ctl', 'runtime', 'save', 'transform', 'protected', 'put')
    funcs = {n.name: ast.get_source_segment(base, n) for n in ast.parse(base).body if isinstance(n, ast.FunctionDef)}
    controller = (DEPLOY / 'ops_controller.py').read_text('utf8').replace(
        '# INSERT_PINNED_HELPERS', '\n\n\n'.join(funcs[key] for key in names))
    receiver = (DEPLOY / 'ssh_receiver.py').read_text('utf8')
    compile(controller, 'ops', 'exec')
    compile(receiver, 'receiver', 'exec')
    return controller, receiver


SETUP = """sudo /usr/bin/python3 -I -B - <<'CABIN_OPS_INIT'
import os,pwd,subprocess,hashlib
from pathlib import Path
def need(ok,reason):
    if not ok: raise SystemExit(reason)
def out(*cmd):
    return subprocess.check_output(cmd,text=True).strip()
os.umask(0o077)
need(os.getuid()==0,'sudo required')
need(out('ssh-keygen','-lf','/etc/ssh/ssh_host_ed25519_key.pub','-E','sha256').split()[1]=='SHA256:@HOST@','Wrong host')
need(out('systemctl','show','-p','User','--value','auditcabin.service')=='auditcabin','Wrong service')
need(out('systemctl','is-active','auditcabin.service')=='active','Website inactive')
name='cabinops'
home=Path('/home/cabinops')
entry=Path('/usr/local/sbin/auditcabin-ops')
rule=Path('/etc/sudoers.d/auditcabin-ops')
public='@PUBLIC@'
key='restrict,command="/usr/bin/sudo -n /usr/bin/python3 -I -B '+str(entry)+'" '+public
policy=name+' ALL=(root) NOPASSWD: /usr/bin/python3 -I -B '+str(entry)
def create(path,body,mode):
    with path.open('x') as f: f.write(body+'\\n')
    path.chmod(mode)
need(all(not p.exists() and not p.is_symlink() for p in (entry,rule,home)),'Existing setup - stop and verify')
need(not any(u.pw_name==name for u in pwd.getpwall()),'Existing account')
need(hashlib.sha256(entry.with_name('auditcabin-release').read_bytes()).hexdigest()=='@OLD@','Unknown original receiver')
subprocess.run(['useradd','-M','-d',str(home),'-s','/bin/sh','-U',name],check=True)
home.mkdir()
home.chmod(0o755)
(home/'.ssh').mkdir()
(home/'.ssh').chmod(0o755)
create(home/'.ssh/authorized_keys',key,0o644)
create(entry,r'''@BOOT@''',0o600)
create(rule,policy,0o440)
try: out('visudo','-cf',str(rule))
except BaseException:
    rule.unlink()
    raise
print('PASS cabinops enrolled @FINGERPRINT@')
CABIN_OPS_INIT
"""

# This one-use handler can install exactly two fully hashed, reviewed programs.
# Once installed, the ops controller replaces the handler itself.
BOOT = """import hashlib,json,os,sys,subprocess,tempfile,fcntl,signal
from pathlib import Path
os.umask(0o077)
signal.alarm(60)
def check(ok):
    if not ok: raise SystemExit('REFUSED ops initialization')
def digest(data): return hashlib.sha256(data).hexdigest()
with os.fdopen(os.open('/run/lock/auditcabin-update.lock',os.O_WRONLY|os.O_CREAT|os.O_NOFOLLOW,0o600),'a') as lk:
    fcntl.flock(lk,fcntl.LOCK_EX)
    data=sys.stdin.buffer.read(131073)
    check(digest(data)=='@DIGEST@')
    ops,receiver=[s.encode() for s in json.loads(data)]
    for s in (ops,receiver): compile(s,'server','exec')
    entry=Path(__file__)
    orig=entry.with_name('auditcabin-release')
    prev=entry.with_name('auditcabin-release.pre-ops')
    def replace(p,b):
        with tempfile.NamedTemporaryFile(dir=p.parent,delete=False) as f:
            f.write(b)
            f.flush()
            os.fsync(f.fileno())
        os.replace(f.name,p)
    old=orig.read_bytes()
    check(orig.resolve()==orig and orig.stat().st_uid==0 and digest(old)=='@OLD@')
    if not prev.exists():
        with prev.open('xb') as f:f.write(old)
    check(prev.read_bytes()==old)
    try:
        replace(orig,receiver)
        check(subprocess.check_output(['/usr/bin/python3','-I','-B',str(orig),'ping']).startswith(b'PASS ping'))
        replace(entry,ops)
    except BaseException:
        replace(orig,old)
        raise
    print('PASS ops installed',digest(ops),digest(receiver))"""


def generate(folder):
    public = (DIR / 'ops_ed25519.pub').read_text('ascii').strip()
    if not re.fullmatch(r'ssh-ed25519 [A-Za-z0-9+/=]+ auditcabin-ops-[a-f0-9]{12}', public):
        raise ValueError('Unexpected device key')
    fp = fingerprint(public.split()[1])
    files = components()
    data = json.dumps(files, ensure_ascii=False).encode()
    script = (SETUP.replace('@BOOT@', BOOT).replace('@HOST@', HOST_FP).replace('@PUBLIC@', public)
              .replace('@FINGERPRINT@', fp).replace('@OLD@', OLD).replace('@DIGEST@', sha256(data).hexdigest()))
    compile('\n'.join(script.splitlines()[1:-1]), 'setup', 'exec')
    compile(script.split("r'''")[1].split("'''")[0], 'initial', 'exec')
    subprocess.run(['sh', '-n'], input=script.encode(), check=True)
    folder.mkdir(exist_ok=True, parents=True)
    for name, body in [('enroll.txt', script.encode()), ('components.json', data),
                       ('controller.py', files[0].encode()), ('receiver.py', files[1].encode())]:
        path = folder / name
        if not path.exists():
            with path.open('xb') as f:
                f.write(body)
        if path.read_bytes() != body:
            raise ValueError('Conflicting artifact: ' + name)
        print(name, len(body), sha256(body).hexdigest())


if __name__ == '__main__':
    generate(Path(sys.argv[1]))
