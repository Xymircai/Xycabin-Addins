"""Version metadata for downloads listed in resource management."""
import re

from site_core import addin_update_manifest

from .models import UploadSubmission
from .release_assets import RELEASE_ASSETS, registry
from .services import (download_targets, enabled_installer_version,
                       managed_resources, published_resources, resource_data)
from .submissions import storage_path


def version_manifest(packages, user, *, page=''):
    releases = registry()
    products, files = {}, {}
    rows = managed_resources() if user.is_staff else published_resources()
    for row in rows:
        identity = row.slug
        upload = getattr(row, 'submission', None)
        public = (row.visible and row.category.visible
                  and (upload is None or upload.status == UploadSubmission.Status.APPROVED))
        if not public and not user.is_staff:
            continue
        resource = resource_data(row, public=True)
        synced = releases.get(identity)
        direct, baidu = download_targets(resource, synced, identity in packages)
        filename = resource.get('filename') or RELEASE_ASSETS.get(identity, '')
        if direct == 'release':
            filename = synced['filename']
        elif direct == 'embedded':
            filename = packages[identity].get('filename') or filename
        elif upload and direct == f'/downloads/resources/{identity}' and not storage_path(upload).is_file():
            direct = ''
        if not (filename or direct or baidu or resource.get('direct_download_url')):
            continue
        version = (enabled_installer_version(resource, direct, synced, packages)
                   if row.builtin else resource.get('version', ''))
        embedded = None
        if row.builtin and direct == 'embedded' and page:
            embedded = addin_update_manifest(page, identity, packages)
            version = embedded['version'] if embedded else None
        if not isinstance(version, str) or not re.match(r'^v?[0-9]', version, re.I):
            version = None
        download_page = f'/#guide/{identity}/downloads' if public else None
        file_info = {'version': version, 'available': public and bool(direct or baidu), 'download_page': download_page}
        if upload is None or user.is_authenticated:
            file_info.update(name=resource['name'], filename=filename)
        files[f'resource:{identity}'] = file_info
        if row.builtin and public and version:
            notes = (embedded['notes'] if embedded else next(
                (item['summary'] for item in resource.get('versions', []) if item['version'] == version), ''))
            products[identity] = {'version': version, 'download_page': download_page, 'notes': notes}
            if direct == 'release' and synced.get('published_on'):
                products[identity]['published_on'] = synced['published_on']
    return {'schema': 1, 'products': products, 'files': files}
