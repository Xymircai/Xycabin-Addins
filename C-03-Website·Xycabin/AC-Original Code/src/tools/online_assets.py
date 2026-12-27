"""Inspect the live asset compiler against a trusted offline delivery, without starting Django."""
import argparse
import json
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[3]
OUTPUT = ROOT / 'AD-Temporary Space/build/online-assets/bundles'
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from xyserver.site_bundles import compile_snapshot


def _manifest(assets):
    return {
        kind: {'url': asset.url, 'integrity': asset.integrity, 'bytes': len(asset.content),
               'file': kind + '.' + asset.url.rsplit('/', 1)[1] + ('.css' if kind == 'style' else '.js'),
               'gzip_bytes': len(asset.compressed)}
        for kind, asset in assets.items()
    }


def build(page, output):
    _, assets = compile_snapshot(page)
    manifest = _manifest(assets)
    output.mkdir(parents=True, exist_ok=True)
    for kind, entry in manifest.items():
        target = output / entry['file']
        if target.exists():
            if target.read_bytes() != assets[kind].content:
                raise ValueError('Existing hashed asset differs: ' + target.name)
        else:
            with target.open('xb') as stream:
                stream.write(assets[kind].content)
    temp = output / 'manifest.json.new'
    temp.write_text(json.dumps(manifest, indent=2) + '\n', encoding='utf-8')
    temp.replace(output / 'manifest.json')
    return manifest


def preview_shell(page, manifest):
    shell, assets = compile_snapshot(page)
    if manifest != _manifest(assets):
        raise ValueError('Manifest does not match this snapshot')
    return shell


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--html', type=Path, default=ROOT / 'AA-Program/XyCabin.html')
    args = parser.parse_args()
    page = args.html.read_text('utf-8')
    manifest = build(page, OUTPUT)
    preview_shell(page, manifest)
    print(OUTPUT / 'manifest.json')
