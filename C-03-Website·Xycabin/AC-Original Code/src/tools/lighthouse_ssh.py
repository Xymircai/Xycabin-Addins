"""Use the restricted AuditCabin key from this PC. The default is preflight only."""
import argparse
import base64
import hashlib
import os
from pathlib import Path
import sys

from lighthouse_release import ACTIONS, prepare, require, sha

sys.path.insert(0, str(Path(__file__).resolve().parents[4]/'C-00-Shared'))
from process_support import configure_background, run_process

HOST = '43.143.45.146'
USER = 'ubuntu'
HOST_FP = 'J8ocSmjLI24uBnAnwvgL9SKq/wdCGRMSiUEZjKm5RcM'
CLIENT_FP = 'ce2GzKPXMabqflltjBikKK9VatyrUIZfliuSdsLy6l4'


def fingerprint(encoded):
    data = base64.b64decode(encoded, validate=True)
    return base64.b64encode(hashlib.sha256(data).digest()).decode().rstrip('=')


def connection():
    folder = Path(os.environ['LOCALAPPDATA'])/'AuditCabin/Publish'
    return pinned_connection(folder/'website_ed25519', CLIENT_FP, USER)


def pinned_connection(identity, expected_fp, user):
    known = Path(os.environ['LOCALAPPDATA'])/'AuditCabin/Publish/known_hosts'
    record = known.read_text('ascii').split()
    require(len(record)==3 and record[:2]==[HOST,'ssh-ed25519'] and fingerprint(record[2])==HOST_FP,
            'Host pin differs, confirm via the console')
    client = identity.with_suffix('.pub').read_text('ascii').split()
    require(len(client)>=2 and client[0]=='ssh-ed25519' and fingerprint(client[1])==expected_fp, 'Unexpected deployment key')
    ssh = Path(os.environ['SystemRoot'])/'System32/OpenSSH/ssh.exe'
    options = ['BatchMode=yes','IdentitiesOnly=yes','IdentityAgent=none','StrictHostKeyChecking=yes',
               'UserKnownHostsFile="'+known.as_posix()+'"','GlobalKnownHostsFile=NUL','UpdateHostKeys=no',
               'PreferredAuthentications=publickey','ConnectTimeout=15','ConnectionAttempts=3','ClearAllForwardings=yes',
               'HostKeyAlgorithms=ssh-ed25519','ServerAliveInterval=15','ServerAliveCountMax=4']
    return [str(ssh),'-F','NUL','-T',*[s for v in options for s in ('-o',v)],'-i',str(identity),user+'@'+HOST]


def invoke(command, body=b''):
    result = run_process([*connection(),command],input=body,capture_output=True,timeout=1500)
    out = result.stdout.decode('utf8','replace')
    print(out,end='',flush=True)
    if result.stderr:
        print(result.stderr.decode('utf8','replace'),end='',file=sys.stderr)
    if result.returncode:
        phase = 'SSH connection' if result.returncode == 255 else 'Remote '+command.split()[0]
        detail = ' Check the site state before retrying.' if command.startswith(('publish ', 'rollback ')) else ''
        raise SystemExit(f'{phase} failed (exit {result.returncode}).{detail}')
    return out.splitlines()


def release_action(version,digest,action):
    path,_ = prepare(version,digest,action)
    data = path.read_bytes()
    require(sha(data)==digest, 'Unexpected archive change')
    print('PASS local',version,len(data),digest,flush=True)
    pre = invoke('ping')
    require(len(pre)==1 and pre[0].startswith('PASS ping auditcabin.service active '),'Invalid SSH response')
    if version[8:].startswith('-site-'):
        from deploy.ssh_receiver import SITE_TRUSTED, validate
        validate(data,version,digest)
        require(invoke('capabilities')==['PASS capabilities site-v2 '+SITE_TRUSTED['update.py']],
                'Server site installer is not approved or not yet configured')
    prefix = 'PASS package '+version+' '+digest
    answer = invoke(' '.join([action,version,digest]),data)
    expected = [prefix]+['PASS '+key for key in ACTIONS[action].split('-')]
    require([s for s in answer if s.startswith('PASS ')]==expected,'Incomplete deployment receipt')
    post = invoke('ping')
    if action=='check':
        require(pre==post,'Service PID changed during preflight')
    print('PASS receipt',action,version)


def main():
    configure_background(True)
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('version')
    parser.add_argument('digest')
    parser.add_argument('--action',choices=[*ACTIONS,'deploy'],default='check',
                        help='deploy runs check, publish, independent verify and public GET')
    args=parser.parse_args()
    if args.action!='deploy':
        release_action(args.version,args.digest,args.action)
        return
    from lighthouse_release import public_check
    for action in ('check','publish','verify'):
        release_action(args.version,args.digest,action)
    public_check(args.version)
    print('PASS deployment',args.version)


if __name__=='__main__':
    main()
