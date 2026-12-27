"""Prepare a checked Lighthouse console release. No login secrets or cloud writes.

The caller supplies an exact version and independently approved SHA-256.
Use the existing Tencent Cloud session to transfer the one verified artifact
and run its matching instruction. Never auto-select a version by timestamp.
"""
import argparse
import hashlib
import json
from pathlib import Path
import re
import tarfile
from urllib.request import Request, urlopen

BUILD = Path(__file__).resolve().parents[3] / 'AD-Temporary Space/build'
ACTIONS = {'check': 'check', 'publish': 'check-apply-verify', 'verify': 'verify', 'rollback': 'rollback'}
SITE = 'https://www.gyrsmsj.com/'
SERVICE = 'auditcabin.service'
ROOT = '/opt/auditcabin/repo/C-03-Website·Xycabin'


def require(value, message):
    if not value:
        raise ValueError(message)


def sha(payload):
    return hashlib.sha256(payload).hexdigest()


def prepare(version, digest, action='check', build=BUILD):
    require(re.fullmatch(r'[0-9]{8}-[a-z0-9-]+', version), 'Invalid release name')
    require(re.fullmatch('[a-f0-9]{64}', digest), 'Supply the approved SHA-256')
    release = build / 'releases' / version
    files = json.loads((release/'manifest.json').read_text('utf8'))
    require(files['version'] == version, 'Release tag mismatch')
    name = 'auditcabin-site-update-' + version + '.tar.gz'
    path = build/'server-update'/name
    require(path.is_file() and not path.is_symlink() and path.resolve().parent == (build/'server-update').resolve(),
            'Expected an original release file')
    require(sha(path.read_bytes()) == files['files'][name] == digest, 'Release digest mismatch')
    require(sha((release/name).read_bytes()) == digest, 'Release mirror mismatch')
    require(Path(str(path)+'.sha256').read_text('utf8').split()==[digest,name],'Sidecar mismatch')
    with tarfile.open(path) as tar:
        entries = tar.getmembers()
        require(len(set(tar.getnames()))==len(entries) and
                all(t.isfile() and re.fullmatch(r'[a-zA-Z0-9_.-]+', t.name) and t.name not in ('.','..')
                    for t in entries),'Unexpected archive structure')
        sums = tar.extractfile('SHA256SUMS').read().decode('utf8').splitlines()
        expected = {t.name:sha(tar.extractfile(t).read()) for t in entries if t.name!='SHA256SUMS'}
        require(sorted(sums)==sorted(value+'  '+key for key,value in expected.items()),'Member mismatch')
        require(json.load(tar.extractfile('release.json'))['name']==version,'Wrong release metadata')
    command = ACTIONS[action]
    script = command+'.sh'
    raw = (release/script).read_bytes()
    require(sha(raw)==files['files'][script] and b'\r' not in raw, 'Instruction changed')
    steps = '\n'.join('sh "$stage/apply-update.sh" '+word+' "$@"' for word in command.split('-'))
    template = Path(__file__).with_name('deploy').joinpath('command.sh.in').read_text('utf8')
    generated = template.replace('__PACKAGE__',name).replace('__SHA256__',digest).replace('__STEPS__',steps)
    require(raw.decode('utf8')==generated and ("set -- --root '"+ROOT+"' --service "+SERVICE) in generated,
            'Unexpected deployment target or command')
    return path,generated


def public_check(version):
    """Report only public response metadata. Never send credentials or print HTML."""
    # The r25a installer correction leaves the application's r25 header intact.
    expected = 'r25' if version == '20261226-arch-r25a' or version[8:].startswith('-site-') else version.rsplit('-',1)[-1]
    with urlopen(Request(SITE, headers={'Cache-Control':'no-cache'}),timeout=15) as response:
        actual = response.headers.get('X-AuditCabin-Architecture')
        result = {'url':SITE,'status':response.status,'architecture':actual}
        if version=='20261227-site-cabin-r26a':
            page=response.read(1024*1024)
            require(b'id="login-gate"' in page and b'function cabinPasswordEye(' in page
                    and b'.auth-eye-slash' in page and page.count(b'data-password-target=')==5,
                    'New account component not found in the public login page')
            result['passwordControls']=5
        print(json.dumps(result))
        require(response.url==SITE and response.status==200 and actual==expected,
                'Public architecture revision not confirmed. Check the application and reverse proxy.')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('version')
    parser.add_argument('sha256')
    parser.add_argument('--action', choices=ACTIONS, default='check')
    parser.add_argument('--public-check', action='store_true',help='Only request the public page after local validation')
    args = parser.parse_args()
    path,script = prepare(args.version,args.sha256,args.action)
    print('PASS local',path,path.stat().st_size,'bytes')
    if args.public_check:
        public_check(args.version)
    else:
        print(script,end='')


if __name__=='__main__':
    main()
