"""Index managed files and remove only unreferenced release packages by verified index ID."""
import hashlib
import os
import re
import shutil
from collections import defaultdict
from pathlib import Path
from tempfile import SpooledTemporaryFile
from zipfile import ZipFile

from django.conf import settings
from django.core.exceptions import ValidationError
from django.db import connection, transaction
from django.http import FileResponse, HttpResponse, JsonResponse

from . import archives, file_attachments, music_library
from .learning import learning_path
from .models import AuditEvent, Category, InvoiceDocument, LearningItem, Resource, SiteSettings, UploadSubmission
from .release_assets import (REGISTRY_KEY, RELEASE_ASSETS, publish_release, registry,
                             release_entries, release_file, release_id)
from .submissions import storage_path

MIB = 1024 ** 2
CATEGORIES = {'addins': 'WPS 插件', 'skills': 'Skill 仓库', 'tools': '效率工具',
              'learning': '启学指南', 'music': '音乐盒'}
OPS = {'index', 'index_preview', 'index_download', 'index_zip', 'index_delete', 'index_delete_release'}


def fingerprint(stat):
    return stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns


def build_index():
    root = settings.RUNTIME_ROOT
    rows, sources, folders = [], {}, {}
    # The five fixed filters stay stable. Custom libraries are visible under 全部.
    labels = {**dict(Category.objects.values_list('slug', 'name')), **CATEGORIES}
    sizes = dict.fromkeys(labels, 0)
    parents = {}
    invoices = set(InvoiceDocument.objects.exclude(published='').values_list('published', flat=True))

    def add(category, path, name, state, owner='', parent='', manage='', version='', title='', deletable=False,
            slug='', version_id=''):
        if category not in labels or not path.is_relative_to(root):
            return
        try:
            if path.resolve() != path or not path.is_file():
                return
            stat = path.stat()
        except (OSError, RuntimeError):
            return
        signature = fingerprint(stat)
        identity = hashlib.sha256(str((path, signature)).encode()).hexdigest()
        if identity in sources:
            return
        sources[identity] = (path, signature)
        sizes[category] += stat.st_size
        rows.append(dict(id=identity, kind='file', category=category, parent=str(parent or ''), name=name,
                         title=title, size=stat.st_size, time=stat.st_mtime, path=str(path), owner=owner or '未记录',
                         status=state, version=version, deletable=bool(deletable), slug=slug, release_id=version_id,
                         manage=manage or '#admin/resources/' + category))

    for item in LearningItem.active().filter(library__in=labels).select_related('owner'):
        parent = str(item.parent_id or '')
        owner = item.owner.get_username() if item.owner else ''
        if item.kind == 'folder':
            folder = dict(id=str(item.pk), kind='dir', category=item.library, parent=parent, name=item.name,
                          owner=owner, time=item.updated_at.timestamp(), size=0, status='文件夹',
                          manage='#admin/resources/' + item.library)
            folders[folder['id']] = folder
            rows.append(folder)
        elif item.review_status != 'rejected' and 'file:' + str(item.pk) not in invoices:
            pending = item.review_status == 'pending'
            parents['file:' + str(item.pk)] = (item.library, parent, item.name)
            add(item.library, learning_path(item), item.name, '待审核' if pending else '已发布', owner,
                parent, '#admin/uploads' if pending else '', item.version)

    submissions = UploadSubmission.objects.filter(status__in=['pending', 'approved']).select_related(
        'resource__category', 'category')
    for upload in submissions:
        pending = upload.status == 'pending'
        row = upload.resource
        if not pending and (not row or row.trashed_at or 'res:' + row.slug in invoices):
            continue
        category = upload.category if pending else row.category
        if category:
            add(category.slug, storage_path(upload), upload.filename,
                '待审核' if pending else ('已发布' if row.visible else '未公开'), upload.uploader_name,
                upload.target_folder if pending else row.library_folder_id, '#admin/uploads' if pending else '',
                upload.version, upload.title)

    for item in Resource.active().select_related('category'):
        if 'res:' + item.slug not in invoices:
            parents['res:' + item.slug] = (item.category.slug, item.library_folder_id, item.data.get('name', item.slug))
    for target, entries in file_attachments.indexes(parents).items():
        category, parent, title = parents[target]
        for entry in entries:
            add(category, file_attachments.blob(entry['id']), entry['name'], '文件附件', entry['owner'], parent,
                title='所属文件 · ' + title)

    releases = registry()
    active = Resource.active().filter(slug__in=RELEASE_ASSETS, submission__isnull=True).select_related('category')
    for row in active:
        if 'res:' + row.slug in invoices:
            continue
        for i, entry in enumerate(release_entries(releases.get(row.slug), row.data)):
            add(row.category.slug, release_file(row.slug, entry), entry['filename'],
                '历史版本' if i else ('已发布' if row.visible else '未公开'), entry.get('uploader'),
                row.library_folder_id, version=entry['tag'], title=row.data['name'],
                slug=row.slug, version_id=release_id(entry))

    # Old single-version publishers left some unregistered packages. Never infer a
    # public version from the directory, or scan other parts of the runtime root.
    for slug in RELEASE_ASSETS:
        directory = root / 'release-downloads' / slug
        # A recycled or hidden resource may still have current and past versions.
        registered = {release_file(slug, entry) for entry in release_entries(releases.get(slug))}
        category = 'addins' if slug in ('excel', 'word') else 'tools' if slug == 'eas-login-helper' else 'skills'
        if not directory.is_dir() or directory.resolve() != directory:
            continue
        for bucket in directory.iterdir():
            if not re.fullmatch('[a-f0-9]{64}', bucket.name) or bucket.is_symlink() or not bucket.is_dir():
                continue
            for path in bucket.iterdir():
                if path not in registered and not path.name.startswith('.'):
                    add(category, path, path.name, '未上架旧包', title=slug, deletable=True, slug=slug)

    tracks = music_library.music_entries()
    owners = {}
    events = AuditEvent.objects.filter(action='music.update', target__in=[t['id'] for t in tracks])
    for identity, actor in events.order_by('id').values_list('target', 'actor__username'):
        owners.setdefault(identity, actor)
    for track in tracks:
        key = track.get('file_key', '')
        if re.fullmatch('[a-f0-9]{32}', key):
            add('music', music_library.music_path(key), track.get('filename') or track['name'],
                '已启用' if track['enabled'] else '已停用', track.get('uploader') or owners.get(track['id']), title=track['name'])

    for row in rows:
        names, seen = [], set()
        parent = row['parent']
        while parent in folders and parent not in seen and folders[parent]['category'] == row['category']:
            seen.add(parent)
            folder = folders[parent]
            names.append(folder['name'])
            if row['kind'] == 'file':
                folder['size'] += row['size']
            parent = folder['parent']
        if not names:
            row['parent'] = ''
        row['trail'] = [labels[row['category']], *reversed(names)]
    return rows, sizes, sources


def open_indexed(source):
    path, signature = source
    try:
        if path.resolve() == path:
            file = path.open('rb')
            if fingerprint(os.fstat(file.fileno())) == signature:
                return file
            file.close()
    except OSError:
        pass
    raise ValidationError('文件已变更，请刷新后再试。')


def delete_unlisted_batch(pairs):
    """Atomically delete verified unlisted packages after checking every item and reference."""
    if not 1 <= len(pairs) <= 500:
        raise ValidationError('每次请选择 1 至 500 个未上架旧包。')
    with transaction.atomic():
        if connection.vendor == 'sqlite':
            SiteSettings.objects.filter(key=REGISTRY_KEY).update(key=REGISTRY_KEY)
        row = SiteSettings.objects.select_for_update().filter(key=REGISTRY_KEY).first()
        data = (row.data if row else {}) or {}
        active = {release_file(s, entry) for s in RELEASE_ASSETS for entry in release_entries(data.get(s))}
        checked = []
        for item, source in pairs:
            slug = item.get('title', '')
            path, signature = source
            if slug not in RELEASE_ASSETS or item.get('status') != '未上架旧包' or not item.get('deletable'):
                raise ValidationError('仅允许删除未上架旧包。')
            base = (settings.RUNTIME_ROOT / 'release-downloads' / slug).resolve()
            bucket = path.parent
            if (not re.fullmatch('[a-f0-9]{64}', bucket.name) or bucket.is_symlink() or bucket.parent != base
                    or path.is_symlink() or path.resolve() != path or not path.is_file()):
                raise ValidationError('文件路径异常，已拒绝删除。')
            if path in active:
                raise ValidationError('该安装包已被版本记录引用，无法删除。')
            try:
                stat = path.lstat()
            except FileNotFoundError:
                raise ValidationError('文件已不存在，请刷新后再试。') from None
            if fingerprint(stat) != signature:
                raise ValidationError('文件已变更，请刷新后再试。')
            checked.append((slug, path, bucket, item))
        results = []
        for slug, path, bucket, item in checked:
            try:
                path.unlink()
            except FileNotFoundError:
                raise ValidationError('文件已不存在，请刷新后再试。') from None
            try:
                bucket.rmdir()
            except OSError:
                pass
            results.append(dict(deleted=True, slug=slug, name=item['name'], size=item['size'], path=str(path)))
    return results


def delete_unlisted(item, source):
    return delete_unlisted_batch([(item, source)])[0]


def delete_history_version(item, source, user):
    """Remove one non-head release version via publish_release and free its unreferenced file."""
    if user is None or not user.is_superuser or not user.is_active:
        raise ValidationError('仅超级管理员可删除历史版本。')
    slug = item.get('slug') or ''
    target = item.get('release_id') or ''
    path, signature = source
    if (item.get('status') != '历史版本' or item.get('kind') != 'file' or slug not in RELEASE_ASSETS
            or not re.fullmatch('[0-9a-f]{32}', target)):
        raise ValidationError('仅允许按此入口删除历史版本，当前在架版本不可删除。')
    with transaction.atomic():
        if connection.vendor == 'sqlite':
            SiteSettings.objects.filter(key=REGISTRY_KEY).update(key=REGISTRY_KEY)
        row = SiteSettings.objects.select_for_update().filter(key=REGISTRY_KEY).first()
        entries = release_entries((row.data if row else {}).get(slug))
        # Search strictly after the head so the current active release can never match.
        entry = next((e for e in entries[1:] if release_id(e) == target), None)
        if entry is None or release_file(slug, entry) != path:
            raise ValidationError('该历史版本已变更，请刷新后再试。')
        try:
            stat = path.lstat()
            if fingerprint(stat) != signature:
                raise ValidationError('文件已变更，请刷新后再试。')
        except FileNotFoundError:
            raise ValidationError('文件已不存在，请刷新后再试。') from None
        tag, filename, size = entry['tag'], entry['filename'], item['size']
        publish_release(slug, None, user, target=target, delete=True)
    return dict(removed=True, deleted=True, slug=slug, version=tag, name=filename, size=size, path=str(path))


def respond(data, preview, user=None):
    rows, sizes, sources = build_index()
    op = data['op']
    if op == 'index':
        usage = shutil.disk_usage(settings.RUNTIME_ROOT.anchor)
        return JsonResponse(dict(items=rows, categories=CATEGORIES, sizes=sizes, total=usage.total, used=usage.used))
    ids = data.get('ids')
    if (not isinstance(ids, list) or not 1 <= len(ids) <= 500
            or not all(isinstance(key, str) and key in sources for key in ids)
            or len(set(ids)) != len(ids) or (op not in ('index_zip', 'index_delete') and len(ids) != 1)):
        raise ValidationError('文件不存在、已变更或选择无效，请刷新后再试。')
    by_id = {row['id']: row for row in rows}
    item = by_id[ids[0]]
    if op == 'index_delete':
        results = delete_unlisted_batch([(by_id[key], sources[key]) for key in ids])
        return JsonResponse(dict(results[0], results=results, deleted_count=len(results),
                                 freed_bytes=sum(r['size'] for r in results)))
    if op == 'index_delete_release':
        return JsonResponse(delete_history_version(item, sources[item['id']], user))
    if op == 'index_download':
        return FileResponse(open_indexed(sources[item['id']]), as_attachment=True, filename=item['name'],
                            content_type='application/octet-stream')
    if op == 'index_preview':
        if item['size'] > 8 * MIB:
            raise ValidationError('预览仅支持 8 MiB 以内的文件。')
        with open_indexed(sources[item['id']]) as stream:
            content = stream.read(8 * MIB + 1)
        if item['category'] == 'music':
            return HttpResponse(content, content_type=music_library.detect_file_mime(sources[item['id']][0]) or 'audio/mpeg')
        if b'\0' not in content and len(content) <= 8 * MIB:
            try:
                return HttpResponse(content.decode('utf-8-sig'), content_type='text/plain; charset=utf-8')
            except UnicodeDecodeError:
                pass
        try:
            return preview(content)
        except ValidationError:
            return HttpResponse(f"{item['name']}\n{item['size']:,} 字节\nSHA-256  {hashlib.sha256(content).hexdigest()}"
                                "\n此格式仅展示文件信息，请下载后查看内容。", content_type='text/plain; charset=utf-8')

    if sum(by_id[key]['size'] for key in ids) > 512 * MIB:
        raise ValidationError('打包下载合计不能超过 512 MiB。')
    output = SpooledTemporaryFile(max_size=4 * MIB)
    names = defaultdict(set)
    try:
        with ZipFile(output, 'w') as archive:
            for key in ids:
                row = by_id[key]
                folder = '/'.join(map(archives.zip_name, row['trail']))
                name = folder + '/' + archives.unique_name(row['name'], names[folder.casefold()])
                with open_indexed(sources[key]) as stream, archive.open(name, 'w') as target:
                    shutil.copyfileobj(stream, target, length=256 * 1024)
        output.seek(0)
        return FileResponse(output, as_attachment=True, filename='站内资源.zip', content_type='application/zip')
    except Exception:
        output.close()
        raise
