from .authority import can
from collections import defaultdict
from pathlib import Path

from django.conf import settings
from django.core.paginator import Paginator
from django.utils.dateparse import parse_datetime

from .download_policy import permitted_learning, policy_indicators
from .folder_rules import active_rule_payload, effective_folder_rule
from .learning import PREVIEW_TYPES, display_options, item_data, trail
from .learning_names import learning_name_sort_key
from .models import AuditEvent, LearningItem
from .release_assets import registry, release_file
from .services import (GROUPABLE_CATEGORIES, NON_CATALOG_CATEGORIES, attachment_url, download_targets,
                       managed_resources, published_resources, resource_data, resource_group_data)
from .submissions import storage_path


def resource_file_info(row, synced, packages=None):
    resource = resource_data(row, public=True)
    package = (packages or {}).get(row.slug)
    submission = getattr(row, 'submission', None)
    direct, _ = download_targets(resource, synced, bool(package))
    filename = resource.get('filename') or ''
    if direct == 'release':
        filename = synced['filename']
        asset = release_file(row.slug, synced)
    elif direct == 'embedded':
        return resource, package.get('filename') or filename, package.get('bytes'), direct
    elif submission and direct == f'/downloads/resources/{row.slug}':
        asset = storage_path(submission)
    elif direct and direct == attachment_url(filename):
        asset = settings.SITE_ROOT / 'AD-Temporary Space/build/preview/downloads' / filename
        direct = 'local'
    else:
        asset = None
    size = None
    if asset is not None:
        try:
            size = asset.stat().st_size
        except FileNotFoundError:
            pass
    return resource, filename, size, direct


def managed_file_metadata(rows, packages):
    releases = registry()
    # Legacy release records have an audit actor but no uploader field.
    actors = {}
    slugs = [row.slug for row in rows if row.slug in releases and not releases[row.slug].get('uploader')]
    events = AuditEvent.objects.filter(target__in=slugs, action__in=('release.replace', 'release.sync'))
    for slug, action, actor in events.order_by('-id').values_list('target', 'action', 'actor__username').iterator():
        actors.setdefault(slug, (action, actor))
    for row in rows:
        data = resource_data(row)
        entry = releases.get(row.slug)
        _, filename, size, source = resource_file_info(row, entry, packages)
        owner = data['owner']
        if source == 'release':
            owner = entry.get('uploader') or ''
            local = entry.get('source') == 'local-upload'
            action, actor = actors.get(row.slug, (None, None))
            if not owner and local and action == 'release.replace':
                owner = actor or ''
            if not owner and not local and action == 'release.sync' and actor:
                owner = f'GitHub Release · 同步人 {actor}'
            if not owner:
                owner = '站内上传（历史未记录）' if local else 'GitHub Release'
        elif source == 'embedded':
            owner = '系统内置'
        elif source == 'local':
            owner = '站点附件（历史未记录）'
        elif not owner:
            owner = '外部来源' if source or data.get('baidu_download_url') else '未记录'
        data.update(filename=filename, size=size, owner=owner)
        yield data


def resource_entry(row, user, synced, parent_indicators):
    resource, filename, size, _ = resource_file_info(row, synced)
    submission = getattr(row, 'submission', None)
    mime = PREVIEW_TYPES.get(Path(filename).suffix.lower()) if submission else None
    return {
        'id': 'resource-' + row.slug, 'resource': row.slug, 'kind': 'file', 'name': resource['name'], 'filename': filename,
        'group': row.group_id, 'index_number': row.library_index, 'file_type': Path(filename).suffix[1:].upper() or '无扩展名',
        'owner': submission.uploader_name if submission else '',
        'size': size, 'updated_at': row.updated_at.isoformat(), 'can_manage': can(user, 'resources'),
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
            _, _, size, _ = resource_file_info(row, synced.get(row.slug))
            if size is None:
                partial.add(root)
            else:
                sizes[root] += size
    return sizes, partial


def list_catalog(category, folder, user, params, *, manage=False):
    sort, direction, _ = display_options(params, groups=())
    folders = permitted_learning(LearningItem.active().filter(library=category.slug,
                                                               kind=LearningItem.Kind.FOLDER), user)
    roots = list(folders.filter(parent=folder).select_related('owner', 'folder_rule'))
    rows = managed_resources() if manage else published_resources(user)
    resources = rows.filter(category=category)
    synced = registry()
    indicators = policy_indicators(folder)
    parent_rule = effective_folder_rule(folder)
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
        *[dict(item_data(row, user, parent_indicators=indicators, parent_rule=parent_rule), file_type='文件夹',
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
    result = {'items': list(page), 'trail': trail(folder), 'page': page.number, 'pages': page.paginator.num_pages,
              'active_rule': active_rule_payload(folder, effective=parent_rule)}
    if groups is not None:
        result['resource_groups'] = groups
    return result
