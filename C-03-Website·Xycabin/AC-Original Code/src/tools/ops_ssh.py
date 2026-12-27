"""Run a digest-pinned maintenance operation. No shell or password fallback."""
import argparse
import json
import os
from pathlib import Path
import re
import sys

from lighthouse_release import require, sha
from lighthouse_ssh import configure_background, pinned_connection, run_process
from ops_enroll import components

KEY = Path(os.environ['LOCALAPPDATA'])/'AuditCabin/Operations/ops_ed25519'
ACTIONS = ('status', 'install', 'check', 'publish', 'verify', 'backup', 'restart', 'logs')


def invoke(op, data):
    fp = KEY.with_name('device.fp').read_text('ascii').strip()
    require(re.fullmatch(r'[a-zA-Z0-9+/]{43}', fp), 'Check the approved device pin')
    cmd = pinned_connection(KEY, fp, 'cabinops')
    result = run_process([*cmd, op], input=data, capture_output=True, timeout=1200)
    text = result.stdout.decode('utf8', 'replace')
    print(text, end='', flush=True)
    if result.returncode:
        print(result.stderr.decode('utf8', 'replace'), file=sys.stderr)
        raise SystemExit('SSH operation failed. Check service and receipt before retrying: ' + str(result.returncode))
    return text.splitlines()


def status():
    lines = invoke('status', b'status\n')
    expected = sha(components()[0].encode())
    require(len(lines) == 1 and re.fullmatch('PASS ops-v1 active [0-9a-f]{64} ' + expected, lines[0]),
            'Service or controller identity mismatch')
    return lines[0].split()[3]


def main():
    configure_background(True)
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action', choices=ACTIONS)
    parser.add_argument('artifact', nargs='?', type=Path)
    parser.add_argument('digest', nargs='?')
    args = parser.parse_args()
    op = args.action
    if op in ('status', 'restart', 'logs'):
        require(not args.artifact and not args.digest, 'Unexpected parameters')
        if op != 'status':
            invoke(op, (op+'\n').encode())
        status()
        return
    require(args.artifact and args.digest and not args.artifact.is_symlink(), 'Provide file and SHA-256')
    data = args.artifact.read_bytes()
    require(len(data) <= 8*1024**2 and sha(data) == args.digest, 'Unexpected local artifact')
    print('PASS local', args.artifact.name, len(data), args.digest, flush=True)
    if op == 'install':
        scripts = components()
        require(json.dumps(scripts, ensure_ascii=False).encode() == data, 'Unverified installer')
        expected = 'PASS ops installed ' + ' '.join(sha(s.encode()) for s in scripts)
        require(invoke(op, data) == [expected], 'Incomplete enrollment')
        status()
        return
    package = json.loads(data)
    require(set(package) == {'name','parent_html','patches','add','page','probe'}, 'Schema mismatch')
    version = package['name']
    require(re.fullmatch(r'[0-9]{8}-ops-[a-z0-9-]{1,42}', version), 'Unexpected version')
    require(args.artifact.name == version+'.json', 'Version does not match filename')
    html = status()
    if op != 'verify':
        require(html == package['parent_html'], 'Wrong live baseline')
    def send(action):
        result = invoke(action, (action+' '+args.digest+'\n').encode() + data)
        if action == 'verify':
            require(any(s.startswith('PASS verify '+version+' ') for s in result), 'Incomplete verification')
        else:
            require('PASS '+action+' '+version+' '+args.digest in result, 'Incomplete receipt')
        return result

    if op == 'publish':
        preflight = send('check')
        targets = [line.split()[3] for line in preflight if line.startswith('PASS plan ')]
        require(len(targets) == 1, 'Missing target')
        published = send(op)
        require(any(line.startswith('PASS backup ') for line in published), 'Missing backup receipt')
        verified = send('verify')
        require(any(line.startswith('PASS verify '+version+' '+targets[0]+' ') for line in verified)
                and status() == targets[0], 'Unexpected deployed version')
    else:
        send(op)
        if op == 'check':
            require(status() == html, 'Page changed during preflight')
    print('PASS receipt', op, version, args.digest)


if __name__ == '__main__':
    main()
