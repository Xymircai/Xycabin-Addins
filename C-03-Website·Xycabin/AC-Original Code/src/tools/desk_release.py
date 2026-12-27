"""Build an ops-v1 artifact from an approved immutable baseline and a local full preview."""
from pathlib import Path
import argparse
import json
import re
import sys

from site_release import SRC, DEPLOY, catalog, page_outputs, page_sections, read, require, sha, site_delta

FILES = ('site_admin.js', 'site_api.js', 'site_admin.css', 'site_invoices.js',
         'xyserver/invoice_policy.py', 'xyserver/invoice_api.py', 'xyserver/urls.py', 'xyserver/views.py')
BRIDGE = 'xyserver/server_files.py'


def prepare(source, name, parent):
    before = source / 'before'
    require(re.fullmatch('[0-9]{8}-ops-[a-z0-9-]{1,42}', name), 'Unexpected name')
    require(parent == 'c8ff8190ec2dd699d271de3e46fd4de5cc8731170af66ac524232de1a6ec8d26', 'Wrong parent')
    require(not (before/BRIDGE).exists(), 'Module exists')
    require(sha((source/'base.html').read_bytes()) == 'bf9d9296db697e1d61a52c6591932c9116b4e51df3f002ca87eb87417e5998a1',
            'Use the approved offline r29b baseline')
    old, protected = page_sections(read(source/'base.html'))
    new, target = page_sections(read(source/'preview.html'))
    require(protected == target, 'Protected sections changed')
    patches = {}
    for key in (*FILES,BRIDGE):
        require(read(SRC/key) == read(source/'inputs/w/AC-Original Code/src'/key), 'Stale preview input: '+key)
        if key!=BRIDGE:
            # Shanghai still keeps the invoice entry in the library concatenation.
            remote = 'site_learning.js' if key=='site_invoices.js' else key
            left, right = read(before/key), read(SRC/key)
            if key=='site_admin.css' and right.startswith(left):
                anchor=left[left.rindex('.backup-diff input{'):]
                require(left.count(anchor)==1, 'ambiguous CSS suffix')
                patches[remote]=[[anchor,anchor+right[len(left):]]]
            else:
                patches[remote] = site_delta(left,right,key)
            require(patches[remote], 'Unexpected unchanged input')
    page = {k:site_delta(old[k], new[k], k) for k in old if old[k] != new[k]}
    probe = read(DEPLOY/'desk_probe.py')
    compile(probe, 'desk_probe.py', 'exec')
    return dict(name=name, parent_html=parent, patches=patches, add={BRIDGE:read(SRC/BRIDGE)},
                page=page, probe=probe)


def put(path, data):
    if not path.exists():
        with path.open('xb') as stream:
            stream.write(data)
    require(path.read_bytes() == data, 'Conflicting artifact: '+str(path))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('name')
    parser.add_argument('parent')
    parser.add_argument('--release', action='store_true')
    args = parser.parse_args()
    source = args.source.resolve()
    name = args.name
    package = prepare(source, name, args.parent)
    data = json.dumps(package, ensure_ascii=False, separators=(',', ':')).encode('utf8')
    require(len(data) < 8 * 1024**2, 'Artifact exceeds receiver limit')
    folder = source/'candidate'
    if args.release:
        folder = source.parent/'releases'/name
    folder.mkdir(exist_ok=True, parents=True)
    if args.release:
        require((source/'candidate'/(name+'.json')).read_bytes() == data, 'Candidate mismatch')
        require((source/'inputs/w/AA-Program/XyCabin.html').read_bytes() == (source/'preview.html').read_bytes(),
                'Unexpected offline input')
        require(not (folder/'manifest.json').exists(), 'Release is immutable')
        metadata = page_outputs(folder, source/'inputs/w')
    for out in ([folder, source.parent/'server-update'] if args.release else [folder]):
        put(out/(name+'.json'), data)
        put(out/(name+'.json.sha256'), (sha(data)+'  '+name+'.json\n').encode('ascii'))
    if args.release:
        receipt = dict(version=name, parent_html=args.parent, files=catalog(folder), **metadata)
        put(folder/'manifest.json', (json.dumps(receipt, ensure_ascii=False, indent=2)+'\n').encode())
    print('PASS', 'release' if args.release else 'candidate', name, len(data), sha(data), flush=True)


if __name__ == '__main__':
    main()
