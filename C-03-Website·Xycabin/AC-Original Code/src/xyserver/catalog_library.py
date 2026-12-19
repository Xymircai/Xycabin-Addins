from collections import defaultdict
from pathlib import Path

from django.conf import settings
from django.core.paginator import Paginator
from django.utils.dateparse import parse_datetime

from .download_policy import permitted_learning, policy_indicators
from .learning import PREVIEW_TYPES, display_options, item_data, trail
from .learning_names import learning_name_sort_key
from .models import LearningItem
from .release_assets import registry, release_file
from .services import (GROUPABLE_CATEGORIES, NON_CATALOG_CATEGORIES, attachment_url, download_targets,
                       managed_resources, published_resources, resource_data, resource_group_data)
from .submissions import storage_path


def resource_file_info(row, synced):
    resource = resource_data(row, public=True)
    submission = getattr(row, 'submission', None)
    direct, _ = download_targets(resource, synced)
    filename = synced['filename'] if direct == 'release' else (resource.get('filename') or '')
    size = submission.size if submission else None
    if direct == 'release':
        asset = release_file(row.slug, synced)
    elif direct and direct == attachment_url(filename):
        asset = settings.SITE_ROOT / 'AD-Temporary Space/build/preview/downloads' / filename
    else:
        asset = None
    if asset is not None:
        try:
            size = asset.stat().st_size
        except FileNotFoundError:
            pass
    return resource, filename, size


def resource_entry(row, user, synced, parent_indicators):
    resource, filename, size = resource_file_info(row, synced)
    submission = getattr(row, 'submission', None)
    mime = PREVIEW_TYPES.get(Path(filename).suffix.lower()) if submission else None
    return {
        'id': 'resource-' + row.slug, 'resource': row.slug, 'kind': 'file', 'name': resource['name'], 'filename': filename,
        'group': row.group_id, 'index_number': row.library_index, 'file_type': Path(filename).suffix[1:].upper() or '无扩展名',
        'owner': submission.uploader_name if submission else '',
        'size': size, 'updated_at': row.updated_at.isoformat(), 'can_manage': user.is_staff,
        'preview': mime.split('/')[0] if mime else '',
        **policy_indicators(row, parent_indicators=parent_indicators),
    }


def catalog_preview_asset(slug, user):
    row = published_resources(user).filter(slug=slug, submission__isnull=False).exclude(
        category__slug__in=NON_CATALOG_CATEGORIES).first()
    if row is None:
        return None
    upload = row.submission
    mime = PREVIEW_TYPES.get(Path(upload.filename).suffix.lower())
    return (row, storage_path(upload), mime) if mime else None


def catalog_folder_sizes(roots, folders, resources, synced):
    sizes = dict.fromkeys(roots, 0)
    partial = set()
    if not sizes:
        return sizes, partial
    children = defaultdict(list)
    for identity, parent in folders.order_by().values_list('id', 'parent_id'):
        children[parent].append(identity)
    root_by_folder = {identity: identity for identity in roots}
    pending = list(roots)
    while pending:
        parent = pending.pop()
        for child in children[parent]:
            root_by_folder[child] = root_by_folder[parent]
            pending.append(child)
    for row in resources.exclude(library_folder=None).iterator():
        root = root_by_folder.get(row.library_folder_id)
        if root is not None:
            _, _, size = resource_file_info(row, synced.get(row.slug))
            if size is None:
                partial.add(root)
            else:
                sizes[root] += size
    return sizes, partial


def list_catalog(category, folder, user, params, *, manage=False):
    sort, direction, _ = display_options(params, groups=())
    folders = permitted_learning(LearningItem.active().filter(library=category.slug,
                                                               kind=LearningItem.Kind.FOLDER), user)
    roots = list(folders.filter(parent=folder).select_related('owner'))
    rows = managed_resources() if manage else published_resources(user)
    resources = rows.filter(category=category)
    synced = registry()
    indicators = policy_indicators(folder)
    sizes, partial = catalog_folder_sizes([row.pk for row in roots], folders, resources, synced)
    files = resources.filter(library_folder=folder)
    groups = None
    if category.slug in GROUPABLE_CATEGORIES:
        groups = [resource_group_data(group) for group in category.resource_groups.all()]
        selected = params.get('resource_group', '')
        if selected == 'ungrouped':
            files = files.filter(group__isnull=True)
        elif any(str(group['id']) == selected for group in groups):
            files = files.filter(group_id=int(selected))
    items = [
        *[dict(item_data(row, user, parent_indicators=indicators), file_type='文件夹',
               size=sizes[row.pk] if sizes[row.pk] or row.pk not in partial else None, size_partial=row.pk in partial)
          for row in roots],
        *[resource_entry(row, user, synced.get(row.slug), indicators) for row in files],
    ]
    query = params.get('q', '').strip()[:160].casefold()
    if query:
        items = [entry for entry in items if query in entry['name'].casefold()
                 or query in entry.get('filename', '').casefold()]

    def index_key(entry):
        value = entry['index_number']
        if not value:
            return (2, '')
        if value.isascii() and value.isdecimal():
            return (0, int(value))
        return (1, value.casefold())

    sort_keys = {
        'name': lambda row: learning_name_sort_key(row['name']),
        'index': index_key,
        'owner': lambda row: (row['owner'] or '未记录').casefold(),
        'type': lambda row: row['file_type'].casefold(),
        'modified': lambda row: parse_datetime(row['updated_at']),
        'size': lambda row: row['size'] or 0,
    }
    items.sort(key=lambda row: (row['kind'] != 'folder', sort_keys['name'](row), row['id']))
    items.sort(key=sort_keys[sort], reverse=direction == 'desc')
    if sort == 'index':
        items.sort(key=lambda row: index_key(row)[0])
    elif sort == 'size':
        items.sort(key=lambda row: row['size'] is None)
    if sort != 'index':
        items.sort(key=lambda row: row['kind'] != 'folder')
    page = Paginator(items, 30).get_page(params.get('page', 1))
    result = {'items': list(page), 'trail': trail(folder), 'page': page.number, 'pages': page.paginator.num_pages}
    if groups is not None:
        result['resource_groups'] = groups
    return result
