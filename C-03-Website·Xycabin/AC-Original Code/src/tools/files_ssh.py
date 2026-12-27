"""Generate a pinned, auditable console setup or invoke files-v1 from the enrolled PC."""
import argparse
import hashlib
import json
from pathlib import Path
import os
import re
import sys

from lighthouse_ssh import HOST_FP, fingerprint, configure_background, pinned_connection, run_process
from lighthouse_release import require
from ops_enroll import components

DIR = Path(__file__).resolve().parent / 'deploy'
KEY = Path(os.environ['LOCALAPPDATA'])/'AuditCabin/Operations/ops_ed25519'
MODES = ('mkdir','move','trash','restore','purge')
ACTIONS = ('status','list','usage','packages','services','held','digest',*MODES)
WORK = '/data/auditcabin-files'


def controller():
    body = (DIR/'files_controller.py').read_text('utf-8')
    compile(body, 'files_controller.py', 'exec')
    return body, hashlib.sha256(body.encode()).hexdigest()


def setup_text():
    body,digest=controller()
    pub=KEY.with_suffix('.pub').read_text('ascii').split()
    fp=KEY.with_name('device.fp').read_text('ascii').strip()
    require(pub[0]=='ssh-ed25519' and fingerprint(pub[1])==fp,'unapproved device')
    pinned_connection(KEY,fp,'cabinfiles')
    ops = hashlib.sha256(components()[0].encode()).hexdigest()
    text=(DIR/'files_setup.sh.in').read_text('utf8')
    for key, value in [('HOST',HOST_FP),('PUB',' '.join(pub[:2])),('OPS',ops),('DIGEST',digest),('SCRIPT',body)]:
        require(text.count('@'+key+'@')==1,'invalid template')
        text=text.replace('@'+key+'@',value)
    compile(text.split('\n',1)[1].rsplit('\nCABIN_FILES_SETUP',1)[0],'console','exec')
    require('PRIVATE KEY' not in text and max(map(len,text.splitlines()))<1024, 'unsafe setup text')
    return text


def invoke(request):
    fp=KEY.with_name('device.fp').read_text('ascii').strip()
    require(re.fullmatch(r'[a-zA-Z0-9+/]{43}',fp),'device identity')
    cmd=pinned_connection(KEY,fp,'cabinfiles')
    data=json.dumps(request,ensure_ascii=True).encode()+b'\n'
    require(len(data)<=32768,'request too large')
    reply=run_process([*cmd,'files-v1'],input=data,capture_output=True,timeout=135)
    if reply.returncode:
        print((reply.stdout+reply.stderr)[:512].decode('utf8','replace'),file=sys.stderr)
        raise SystemExit('Inspect response before proceeding. No action replayed.')
    return json.loads(reply.stdout)


def main():
    configure_background(True)
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action',choices=('setup',*ACTIONS))
    parser.add_argument('path',nargs='?',default='')
    parser.add_argument('target',nargs='?',default='')
    parser.add_argument('--offset',type=int,default=0)
    parser.add_argument('--confirm',default='',help='Exact preview hash for this one action')
    args=parser.parse_args()
    if args.action=='setup':
        require(args.path and not (args.target or args.offset or args.confirm),'specify setup output only')
        text=setup_text()
        path=Path(args.path)
        if not path.exists():
            with path.open('xb') as f:
                f.write(text.encode())
        require(path.read_bytes()==text.encode(),'conflicting console file')
        print('PASS setup',len(text.encode()),'bytes',controller()[1])
        return
    need_path=args.action in ('digest','list','usage',*MODES)
    require(bool(args.path)==need_path and bool(args.target)==(args.action=='move'),'check path arguments')
    require(not args.confirm or (args.action in MODES and re.fullmatch('[0-9a-f]{64}',args.confirm)),'confirmation format')
    require(not args.offset or args.action in ('packages','services','list','held'),'pagination')
    request=vars(args)
    request['controller']=controller()[1]
    data=invoke(request)
    if args.action=='status':
        require(data==dict(version='files-v1',workspace=WORK,digest=request['controller']),'unexpected status')
    print(json.dumps(data,ensure_ascii=False,indent=2))


if __name__=='__main__':
    main()
