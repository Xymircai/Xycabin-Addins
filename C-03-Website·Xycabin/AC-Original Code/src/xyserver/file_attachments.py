"""Private, unversioned companions for resource and learning files.

The parent is the authority for access. Only UUID-based blob names ever reach
the filesystem. The index lives outside the configuration backup whitelist.
"""
from collections import defaultdict
from hashlib import sha256
from pathlib import Path
from uuid import UUID, uuid4

from django.conf import settings
from django.core.exceptions import PermissionDenied, ValidationError
from django.db import connection, transaction
from django.db.models import F
from django.http import Http404, JsonResponse
from django.utils import timezone
from django.utils.http import content_disposition_header

from . import archives, download_policy, invoice_policy, music_library
from .authority import can
from .learning import PREVIEW_TYPES, item_name
from .models import AuditEvent, LearningItem, Resource, SiteSettings, UploadSubmission
from .release_assets import registry
from .services import attach_people, read_json, published_resources
from .site_delivery import media_response
from .submissions import ATTACHMENT_LIMIT, store_upload, submission_formats

MEDIA = {
    **PREVIEW_TYPES,
    '.mp3': 'audio/mpeg', '.wav': 'audio/wav', '.ogg': 'audio/ogg', '.m4a': 'audio/mp4',
    '.flac': 'audio/flac', '.aac': 'audio/aac',
}
TEXT = {'.txt', '.json', '.yaml', '.yml', '.py', '.js', '.ts', '.css', '.csv', '.log', '.ini', '.toml',
        '.java', '.cs', '.c', '.cpp', '.h', '.go', '.rs', '.sh', '.sql', '.xml', '.html', '.md', '.markdown'}


def media_format(upload):
    """Record the file signature once. A rename never grants a new inline MIME type."""
    head = upload.read(16)
    upload.seek(0)
    signatures = (
        (b'%PDF-', 'application/pdf'), (b'\x89PNG\r\n\x1a\n', 'image/png'),
        (b'\xff\xd8\xff', 'image/jpeg'), ((b'GIF87a', b'GIF89a'), 'image/gif'),
        (b'\x1a\x45\xdf\xa3', 'video/webm'),
    )
    for prefix, mime in signatures:
        if head.startswith(prefix):
            return mime
    if head[:4] == b'RIFF' and head[8:12] == b'WEBP':
        return 'image/webp'
    if head[4:8] == b'ftyp':
        return 'mp4'
    try:
        return music_library.detect_stream_mime(upload, upload.size)
    finally:
        upload.seek(0)


def preview(entry):
    ext = Path(entry['name']).suffix.lower()
    mime = entry.get('signature')
    if mime == 'mp4':
        mime = 'audio/mp4' if ext == '.m4a' else 'video/mp4'
    if ext in MEDIA and MEDIA[ext] == mime:
        return MEDIA[ext].split('/')[0], MEDIA[ext]
    if ext in TEXT and entry['size'] <= 2 * 1024**2:
        return ('markdown' if ext in ('.md', '.markdown') else 'text'), 'text/plain; charset=utf-8'
    if ext == '.pdf' and mime == 'application/pdf':
        return 'pdf', 'application/pdf'
    return '', ''


def blob(identity):
    path = settings.RUNTIME_ROOT / 'file-attachments' / (UUID(identity).hex + '.blob')
    if path.resolve() != path:
        raise ValidationError('附件存储路径无效')
    return path


def index_key(target):
    return 'fidx:' + sha256(target.encode()).hexdigest()[:24]


def indexes(targets):
    """Resolve whole pages or archive selections, bounded by backend SQL limits."""
    keys = {index_key(target): target for target in targets}
    return {keys[key]: row.data['items'] for key, row in SiteSettings.objects.in_bulk(keys, field_name='key').items()
            if row.data['target'] == keys[key]}


def public_entry(target, entry):
    prefix, identity = target.split(':', 1)
    kind = 'resource' if prefix == 'res' else 'learning'
    base = f"/file-attachments/{kind}/{identity}/{entry['id']}"
    mode, _ = preview(entry)
    data = dict(entry, preview=mode, download_url='/downloads' + base, preview_url='/media' + base if mode else '')
    data.pop('signature', None)
    return data


def owned_resources(user, slugs):
    """Only a stable account reference may confer authority, never a display name."""
    if not slugs:
        return set()
    releases = registry()
    # Publishing an older version also emits release.replace. The newest actor
    # in the audit log is not necessarily the uploader of the current version.
    local = {s for s in slugs if releases.get(s, {}).get('source') == 'local-upload'
             and releases[s].get('uploader_id') == user.pk}
    current = Resource.active().filter(slug__in=local, data__direct_download_url='')
    uploaded = UploadSubmission.objects.filter(resource__slug__in=slugs - releases.keys(),
                                               status='approved', uploader_id=user.pk)
    return set(uploaded.values_list('resource__slug', flat=True)) | set(current.values_list('slug', flat=True))


def enrich(items, user, *, resource_key=None, manage=False):
    targets = {}
    for item in items:
        if item.get('kind') != 'folder':
            key = 'res:' + item[resource_key] if resource_key else 'file:' + item['id']
            targets[key] = item
    if not targets:
        return
    slugs = {r[resource_key] for r in targets.values()} if resource_key else set()
    if manage and slugs:
        # Management lists can contain unpublished or restricted resources.
        visible = set(published_resources(user).filter(slug__in=slugs).values_list('slug', flat=True))
        targets = {k: r for k, r in targets.items() if r[resource_key] in visible}
    allowed = can(user, 'resources')
    owned = owned_resources(user, slugs) if user.is_authenticated and not allowed else set()
    records = indexes(targets)
    limit = submission_formats()[ATTACHMENT_LIMIT]
    people = []
    for target, row in targets.items():
        owns = row[resource_key] in owned if resource_key else user.is_authenticated and row.get('owner_id') == user.pk
        entries = [public_entry(target, entry) for entry in records.get(target, ())]
        row.update(attachments=entries, can_manage_attachments=allowed or owns, attachment_max_mb=limit)
        people.extend(entries)
    attach_people(people)


def check_target(request, item, *, write=False):
    invoice_policy.guard_file(item)
    if write and not can(request.user, 'resources'):
        owns = (item.slug in owned_resources(request.user, {item.slug}) if isinstance(item, Resource)
                else item.owner_id == request.user.pk)
        if not owns:
            raise PermissionDenied
    return download_policy.require_password(request, item)


def check_size(upload):
    if not upload.size:
        raise ValidationError({'file': '请选择非空附件'})
    limit = submission_formats()[ATTACHMENT_LIMIT]
    if limit and upload.size > limit * 1024 ** 2:
        raise ValidationError({'file': f'单份附件上限为 {limit} MB'})


def metadata(entry, fields):
    entry['name'] = item_name(fields.get('name', entry['name']))
    for field, limit in [('tag', 32), ('note', 300)]:
        value = fields.get(field, entry.get(field, ''))
        if not isinstance(value, str) or len(value) > limit or '\x00' in value:
            raise ValidationError({field: f'请填写不超过 {limit} 个字符的内容'})
        entry[field] = value.strip()
    entry['updated_at'] = timezone.now().isoformat()


def find(entries, identity):
    for entry in entries:
        if entry['id'] == str(identity):
            return entry
    raise Http404()


def discard(entry):
    path = blob(entry['id'])
    transaction.on_commit(lambda: path.unlink(missing_ok=True), robust=True)


def paths(item):
    target = invoice_policy.key(item)
    for entry in indexes([target]).get(target, ()):
        yield blob(entry['id'])


def purge(item):
    target = invoice_policy.key(item)
    row = SiteSettings.objects.select_for_update().filter(key=index_key(target)).first()
    if row and row.data['target'] == target:
        for entry in row.data['items']:
            discard(entry)
        row.delete()


def change(request, resolve, identity=None):
    parent = resolve()
    denied = check_target(request, parent, write=True)
    if denied is not None:
        return denied
    if request.method == 'POST':
        uploads = request.FILES.getlist('file')
        if len(uploads) != 1:
            raise ValidationError({'file': '每次请求请选择一份附件'})
        upload = uploads[0]
        check_size(upload)
        entry = dict(id=str(uuid4()), name=upload.name, size=upload.size, owner_id=request.user.pk,
                     owner=request.user.get_username(), created_at=timezone.now().isoformat(),
                     signature=media_format(upload))
        metadata(entry, request.POST)
    elif request.method == 'PATCH':
        fields = read_json(request)
        if not fields or fields.keys() - {'name', 'tag', 'note'}:
            raise ValidationError('请指定附件名称、标签或说明')

    @transaction.atomic
    def persist():
        # Take the SQLite writer slot before reading the index. Other backends
        # lock the parent, including when the first index row doesn't yet exist.
        rows = type(parent).active().filter(pk=parent.pk)
        if connection.vendor == 'sqlite':
            rows.update(updated_at=F('updated_at'))
        elif not rows.select_for_update().exists():
            raise Http404()
        item = resolve()
        if item.pk != parent.pk:
            raise Http404()
        if check_target(request, item, write=True) is not None:
            raise PermissionDenied
        target = invoice_policy.key(item)
        row, _ = SiteSettings.objects.select_for_update().get_or_create(
            key=index_key(target), defaults={'data': dict(target=target, items=[])})
        if row.data['target'] != target:
            raise ValidationError('附件索引不匹配')
        entries = row.data['items']
        if request.method == 'POST':
            check_size(upload)
            current, action = entry, 'add'
            entries.append(current)
        else:
            current = find(entries, identity)
            if request.method == 'PATCH':
                metadata(current, fields)
                action = 'rename'
            else:
                entries.remove(current)
                discard(current)
                action = 'delete'
        if entries:
            row.save(update_fields=['data'])
        else:
            row.delete()
        AuditEvent.objects.create(actor=request.user, action='file_attachment.' + action,
                                  target=target + '/' + UUID(current['id']).hex)
        if action == 'delete':
            return JsonResponse({'ok': True})
        return JsonResponse({'item': public_entry(target, current)}, status=201 if action == 'add' else 200)

    # Streaming to a unique private path precedes the write transaction.
    # store_upload removes the blob if any validation or commit fails.
    return store_upload(blob(entry['id']), upload, persist) if request.method == 'POST' else persist()


def serve(request, parent, identity, *, inline=False):
    denial = check_target(request, parent)
    if denial is not None:
        return denial
    target = invoice_policy.key(parent)
    entry = find(indexes([target]).get(target, ()), identity)
    mime = preview(entry)[1] if inline else 'application/octet-stream'
    if not mime:
        raise Http404()
    response = media_response(request, blob(entry['id']), mime)
    response['Content-Disposition'] = content_disposition_header(not inline, entry['name'])
    response['X-Content-Type-Options'] = 'nosniff'
    response['Cache-Control'] = 'private, no-store'
    response['X-Frame-Options'] = 'SAMEORIGIN'
    response['Content-Security-Policy'] = "default-src 'none'; frame-ancestors 'self'; base-uri 'none'"
    return response


def append_archive(items, entries):
    names = defaultdict(set)
    files = {}
    for path, item in items:
        parent, _, component = path.rpartition('/')
        names[parent].add(component.casefold())
        if isinstance(item, Resource) or item.kind == LearningItem.Kind.FILE:
            files[invoice_policy.key(item)] = (parent, component)
    for target, rows in indexes(files).items():
        parent, component = files[target]
        folder = archives.unique_name(Path(component).stem + '-附件', names[parent])
        directory = parent + '/' + folder if parent else folder
        used = set()
        for entry in rows:
            if len(entries) >= 2000:
                raise ValidationError('含附件的项目过多，请分批下载')
            path = blob(entry['id'])
            if not path.is_file():
                raise Http404()
            entries.append((directory + '/' + archives.unique_name(entry['name'], used), path))
