from .authority import can
"""Version metadata for downloads listed in resource management."""
import re

from site_core import addin_update_manifest, display_version

from .models import UploadSubmission
from .release_assets import RELEASE_ASSETS, publication_timestamp, registry
from .services import (current_download_version, download_targets,
                       managed_resources, published_resources, resource_data)
from .submissions import storage_path


def publication_fields(entry):
    """Read optional date/time metadata without discarding legacy date-only entries."""
    entry = entry if isinstance(entry, dict) else {}
    published_at = publication_timestamp(entry.get('published_at'))
    published_on = entry.get('published_on')
    if published_at:
        published_on = published_at[:10]
    elif not isinstance(published_on, str) or not re.fullmatch(r'[0-9]{4}-[0-9]{2}-[0-9]{2}', published_on):
        published_on = ''
    return published_on, published_at


def publication_history(resource, synced, version, updated_at):
    """Build versioned timestamps and select the entry for the active download version."""
    identity = display_version(version)
    history = []
    current = None
    for entry in resource.get('versions', []):
        if not isinstance(entry, dict):
            continue
        entry_version = display_version(entry.get('version'))
        published_on, published_at = publication_fields(entry)
        if not entry_version or not (published_on or published_at):
            continue
        item = {'version': entry_version, 'published_on': published_on}
        if published_at:
            item['published_at'] = published_at
        history.append(item)
        if entry_version == identity:
            current = entry
    if synced and display_version(synced.get('tag')) == identity and publication_fields(synced) != ('', ''):
        current = synced
        if not any(item['version'] == identity for item in history):
            published_on, published_at = publication_fields(synced)
            item = {'version': identity, 'published_on': published_on}
            if published_at:
                item['published_at'] = published_at
            history.insert(0, item)
    published_on, published_at = publication_fields(current)
    if not published_at and updated_at:
        # Existing active releases predate published_at; use their last known server timestamp once.
        published_at = publication_timestamp(updated_at)
        if published_at:
            published_on = published_at[:10]
    current_item = next((item for item in history if item['version'] == identity), None)
    if current_item is None and (published_on or published_at):
        current_item = {'version': identity}
        history.insert(0, current_item)
    if current_item is not None:
        current_item['published_on'] = published_on
        if published_at:
            current_item['published_at'] = published_at
        else:
            current_item.pop('published_at', None)
    return history, (published_on, published_at)


def version_manifest(packages, user, *, page=''):
    releases = registry()
    products, files = {}, {}
    rows = managed_resources() if can(user, 'access') else published_resources(user)
    for row in rows:
        identity = row.slug
        upload = getattr(row, 'submission', None)
        public = (row.visible and row.category.visible
                  and (upload is None or upload.status == UploadSubmission.Status.APPROVED))
        if not public and not can(user, 'access'):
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
        version = current_download_version(resource, direct, baidu, synced, packages)
        embedded = None
        if row.builtin and direct == 'embedded' and page:
            embedded = addin_update_manifest(page, identity, packages)
            version = version if embedded else None
        if not isinstance(version, str) or not re.match(r'^v?[0-9]', version, re.I):
            version = None
        download_page = f'/#guide/{identity}/downloads' if public else None
        file_info = {'version': version, 'available': public and bool(direct or baidu), 'download_page': download_page}
        if upload is None or user.is_authenticated:
            file_info.update(name=resource['name'], filename=filename)
        files[f'resource:{identity}'] = file_info
        if row.builtin and public and version:
            notes = (embedded['notes'] if embedded and embedded['version'] == version else next(
                (item['summary'] for item in resource.get('versions', []) if item['version'] == version), ''))
            products[identity] = {'version': version, 'download_page': download_page, 'notes': notes}
            history, (published_on, published_at) = publication_history(resource, synced, version, row.updated_at)
            if published_on:
                products[identity]['published_on'] = published_on
            if published_at:
                products[identity]['published_at'] = published_at
            if history:
                products[identity]['releases'] = history
    return {'schema': 1, 'products': products, 'files': files}
