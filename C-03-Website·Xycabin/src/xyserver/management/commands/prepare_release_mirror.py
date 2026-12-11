import json
from pathlib import Path
from tempfile import NamedTemporaryFile
from time import monotonic

from django.core.exceptions import ValidationError
from django.core.management.base import BaseCommand, CommandError

from xyserver.release_assets import (
    MIRROR_MANIFEST, RELEASE_ASSETS, REPOSITORY, asset_entry, latest_release,
    mirror_item, open_release_asset, save_release_file,
)


class Command(BaseCommand):
    help = 'Build a verified local mirror of public AuditCabin Release assets.'

    def add_arguments(self, parser):
        parser.add_argument('directory', type=Path)

    def handle(self, *args, directory, **options):
        staged = None
        try:
            latest = latest_release()
            known_assets = [asset for asset in latest['assets'] if asset['name'] in RELEASE_ASSETS.values()]
            if not known_assets:
                raise CommandError('当前 Release 没有网站对应的附件。')
            for asset in known_assets:
                entry, _ = asset_entry(latest, asset['name'])
                self.stdout.write(f'正在下载 {asset["name"]} ...')
                with open_release_asset(asset) as source:
                    save_release_file(source, directory / mirror_item(entry), entry, monotonic() + 300)
            content = {'repository': REPOSITORY, 'id': latest['id'], 'tag_name': latest['tag_name'],
                       'published_at': latest.get('published_at'),
                       'assets': [{key: asset[key] for key in ('id', 'name', 'size', 'digest')}
                                  for asset in known_assets]}
            with NamedTemporaryFile(dir=directory, prefix='.manifest-', delete=False) as output:
                staged = Path(output.name)
                output.write((json.dumps(content, ensure_ascii=False, indent=2) + '\n').encode('utf-8'))
            staged.replace(directory / MIRROR_MANIFEST)
        except (OSError, ValueError, KeyError, ValidationError) as exc:
            raise CommandError(f'无法生成 Release 镜像：{exc}') from exc
        finally:
            if staged:
                staged.unlink(missing_ok=True)
        self.stdout.write(self.style.SUCCESS(f'{content["tag_name"]} 镜像已生成：{directory.resolve()}'))
