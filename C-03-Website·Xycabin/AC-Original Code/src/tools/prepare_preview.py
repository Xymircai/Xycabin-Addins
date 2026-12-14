"""Build the local website and companion resource downloads without running them."""
from pathlib import Path
import argparse
import hashlib
import json
import stat
import sys
import zipfile

sys.dont_write_bytecode = True
ROOT = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(ROOT / 'AC-Original Code/src'))
from site_core import embedded_snapshot, load, generate


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--resource-root', type=Path, required=True,
                        help='Directory containing the two unpacked Skill folders and EasLoginHelper.exe')
    args = parser.parse_args()
    source_root = args.resource_root.resolve()
    config = vars(load(ROOT / 'AA-Program/C3-XycabinSite_Configure.py'))
    sources = []
    for resource in config.get('CATALOG', []):
        if resource.get('download_url'):
            continue
        name = resource['filename']
        source = source_root / name
        if not source.is_file() and name.endswith('.zip'):
            source = source_root / name[:-4]
        if not source.exists():
            raise FileNotFoundError('Missing download input: ' + str(source))
        sources.append((source, name))
    generate(config, ROOT)
    preview = ROOT / 'AD-Temporary Space/build/preview'
    destination = preview / 'downloads'
    destination.mkdir(parents=True, exist_ok=True)
    website = (ROOT / 'AA-Program/XyCabin.html').read_text(encoding='utf-8')
    (preview / 'index.html').write_bytes(embedded_snapshot(website).encode('utf-8'))
    manifest = {}
    for source, name in sources:
        target = destination / name
        if source.is_dir():
            # Preserve the entire original Skill tree, including licenses and resources.
            with zipfile.ZipFile(target, 'w', zipfile.ZIP_DEFLATED) as archive:
                for file in sorted(source.rglob('*')):
                    if file.is_file():
                        archive.write(file, file.relative_to(source))
        elif source.resolve() != target.resolve():
            if target.exists():
                target.chmod(target.stat().st_mode | stat.S_IWRITE)
            shutil.copyfile(source, target)
        with target.open('rb') as stream:
            hasher = hashlib.sha256()
            for block in iter(lambda: stream.read(1024 * 1024), b''):
                hasher.update(block)
            digest = hasher.hexdigest()
        manifest[name] = {'bytes': target.stat().st_size, 'sha256': digest}
    (destination / 'manifest.json').write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding='utf-8')
    print('Local preview: ' + str(preview / 'index.html'))
    print('Companion downloads: ' + str(destination))
    print('Serve with account checks: python src/run_server.py serve --port 8770')


if __name__ == '__main__':
    main()
