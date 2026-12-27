"""Build an ops-v1 artifact from an approved immutable baseline and a local full preview."""
from pathlib import Path
import argparse
import json
import re
import sys

from site_release import SRC, DEPLOY, catalog, page_outputs, page_sections, read, require, sha, site_delta

FILES = ('site_admin.js', 'site_app.js', 'site_daily.css', 'site_daily.js', 'site_learning.js',
         'site_style.css', 'site_template.html', 'xyserver/authority.py', 'xyserver/catalog_library.py',
         'xyserver/models.py', 'xyserver/services.py', 'xyserver/urls.py', 'xyserver/views.py')
MIGRATION = 'xyserver/migrations/0026_category_navigation_remove_resource_groups.py'


def prepare(source, name, parent):
    before = source / 'normalized'  # r28b did not include the optional group UI and routes.
    require(re.fullmatch('[0-9]{8}-ops-[a-z0-9-]{1,42}', name), 'Unexpected name')
    require(re.fullmatch('[0-9a-f]{64}', parent), 'Unexpected parent')
    require(not (before/MIGRATION).exists(), 'Migration already present')
    require(sha((source/'base.html').read_bytes()) == 'd3e2871905300f1a7fdc0ab01daf68477bd786bac11d45ad6dd2b18e38859546',
            'Use the approved offline r28b baseline')
    old, protected = page_sections(read(before/'page.html'))
    new, target = page_sections(read(source/'preview.html'))
    require(protected == target, 'Protected sections changed')
    patches = {}
    for key in FILES:
        if read(before/key) != read(SRC/key):
            patches[key] = site_delta(read(before/key), read(SRC/key), key)
        require(read(SRC/key) == read(source/'inputs/w/AC-Original Code/src'/key), 'Stale preview input: '+key)
    page = {k:site_delta(old[k], new[k], k) for k in old if old[k] != new[k]}
    probe = read(DEPLOY/'catalog_0026.py')
    compile(probe, 'catalog_0026.py', 'exec')
    return dict(name=name, parent_html=parent, patches=patches, add={MIGRATION: read(SRC/MIGRATION)},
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
