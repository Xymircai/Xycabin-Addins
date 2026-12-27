"""Forced command for AuditCabin releases. Installed root-owned outside the site."""
import gzip
import hashlib
import io
import json
import os
from pathlib import Path
import re
import signal
import subprocess
import sys
import tarfile
import tempfile

ROOT = '/opt/auditcabin/repo/C-03-Website·Xycabin'
SERVICE = 'auditcabin.service'
ACTIONS = {'check': ('check',), 'publish': ('check', 'apply', 'verify'),
           'verify': ('verify',), 'rollback': ('rollback',)}
TRUSTED = {
    'apply-update.sh': 'dab8437ea7f29a8457ba7a70c38c8f8915c7747c835e5ec643920de4fe28422e',
    'update.py': 'f9da432f22d9507c2b04bd9b046017f9e8af391bf6f233ab38bdb0695bfbce18',
    'probe.py': '17bbbabe6fc066882d11b9a86c5e957b223d67dd4004dd2f673abe35ecdb5c87',
}
# Only an administrator can change the trusted engine. The per-release
# manifest and patch carry data, never a new privileged deployment hook.
SITE_TRUSTED = dict(TRUSTED, **{'update.py': '4852f54c0289b950ef1195b36692d4d8d8fbbd2791c9e39eeaad6492c4ab13ac'})
SITE_TRUSTED['probe.py'] = 'd07a3eacf62b29f2f3465f34b878d321eb0a1183c27938dab1b95e4741e25b0b'
SITE_VERSION = r'[0-9]{8}-site-[a-z0-9-]{1,42}'
MAX = 8 * 1024 * 1024


def require(ok, reason):
    if not ok:
        raise SystemExit('REFUSED ' + reason)


def digest(data):
    return hashlib.sha256(data).hexdigest()


def validate(data, version, expected):
    require(len(data) <= MAX and digest(data) == expected, 'archive digest')
    if version == '20261226-arch-r25':
        require(expected == 'c956da62abedf37a27e60f6334a9c706af7523bc9c2087bf8fd3a52b50c26d40', 'r25 digest')
    with gzip.GzipFile(fileobj=io.BytesIO(data)) as stream:
        raw = stream.read(MAX + 1)
    require(len(raw) <= MAX, 'archive size')
    items = {}
    with tarfile.open(fileobj=io.BytesIO(raw),mode='r:') as archive:
        for item in archive:
            require(len(items)<100 and item.isreg() and not item.sparse and 0<=item.size<=MAX
                    and re.fullmatch(r'[A-Za-z0-9_][A-Za-z0-9_.-]*',item.name)
                    and item.name not in items, 'member')
            items[item.name] = archive.extractfile(item).read()
    site_patch = bool(re.fullmatch(SITE_VERSION, version))
    trusted = SITE_TRUSTED if site_patch else TRUSTED
    for name, checksum in trusted.items():
        require(name in items, 'missing installer '+name)
        allowed = {checksum}
        if site_patch and name == 'probe.py':
            allowed.add(TRUSTED[name])  # Historical signed bundles still pin their original probe.
        require(digest(items[name]) in allowed, 'unapproved installer '+name)
    sums = ''.join(digest(items[n])+'  '+n+'\n' for n in sorted(items) if n!='SHA256SUMS')
    require(items['SHA256SUMS']==sums.encode(), 'manifest')
    release = json.loads(items['release.json'])
    patch = json.loads(items['patch.json'])
    if site_patch:
        require(set(items)==set(SITE_TRUSTED) | {'release.json','patch.json','SHA256SUMS'},'unexpected files')
        require(release['name']==version and release['schema']==2,'site release')
        # The independently pinned installer enforces the exact file list, base
        # HTML and fragment checks again, including for non-SSH rehearsals.
        require(set(patch)=={'sources','page'} and bool(patch['sources']),'empty site patch')
        for path in patch['sources']:
            require(re.fullmatch(r'site_template\.html|site_[a-z_]+\.(?:js|css)|xyserver/[a-z_]+\.py',path),'target')
        return items
    require(release['name']==version and release['schema']==1, 'release')
    require(set(patch)=={'bundles','server','invoices'}, 'stages')
    paths = {key for group in patch.values() for key in group}
    modules = set(release['modules'])
    require(not paths.intersection(modules), 'duplicate target')
    for path in paths | modules:
        require(re.fullmatch(r'(?:xyserver/[a-z][a-z0-9_]*\.(?:py|js)|site_[a-z_]+\.(?:css|js)|run_server\.py)',path)
                and Path(path).name not in TRUSTED, 'target')
    allowed = set(TRUSTED) | {'release.json','patch.json','SHA256SUMS'} | {Path(m).name for m in modules}
    require(set(items) == allowed, 'unexpected files')
    return items


def main(command):
    os.umask(0o077)
    os.chdir('/')
    os.environ.clear()
    os.environ.update(PATH='/usr/bin:/bin:/usr/sbin:/sbin', LANG='C.UTF-8')
    def info(field):
        return subprocess.check_output(['/usr/bin/systemctl','show','-p',field,'--value',SERVICE],
                                       timeout=10,text=True).strip()
    require(info('User')=='auditcabin' and info('ActiveState')=='active','service identity')
    pid = int(info('MainPID'))
    require(pid>1 and Path('/proc',str(pid),'cwd').resolve()==Path(ROOT)/'src','service location')
    if command=='capabilities':
        print('PASS capabilities site-v2',SITE_TRUSTED['update.py'])
        return
    if command=='ping':
        print('PASS ping auditcabin.service active',pid)
        return
    match = re.fullmatch(r'([a-z]+) ([0-9]{8}-[a-z0-9-]{1,50}) ([0-9a-f]{64})',command)
    require(match and match[1] in ACTIONS,'command')
    signal.alarm(90)
    files = validate(sys.stdin.buffer.read(MAX+1),match[2],match[3])
    signal.alarm(0)
    print('PASS package',match[2],match[3],flush=True)
    with tempfile.TemporaryDirectory(dir='/var/tmp',prefix='auditcabin-ssh-') as name:
        for file, content in files.items():
            with (Path(name)/file).open('xb') as out:
                out.write(content)
        for action in ACTIONS[match[1]]:
            subprocess.run(['/bin/sh','./apply-update.sh',action,'--root',ROOT,'--service',SERVICE],
                           cwd=name,check=True,stdin=subprocess.DEVNULL)


if __name__=='__main__':
    require(len(sys.argv)==2 and os.geteuid()==0, 'entry')
    main(sys.argv[1])
