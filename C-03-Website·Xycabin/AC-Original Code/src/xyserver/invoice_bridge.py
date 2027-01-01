"""Bridge invoice-channel attachments and file_attachments supplementary bundles.

Both directions share the same dropdown model:
- In the file library, published channel attachments fold under their main invoice's
  ``attachments`` list alongside ``file_attachments`` entries, and supplementary
  entries keep their own binary blobs while channel entries point to library files.
- In invoice management, supplementary ``file_attachments`` on a main invoice's
  published item are appended to ``attachments`` and counted/exported/downloaded
  together with invoice-channel attachments.
"""
from collections import defaultdict
from io import BytesIO
from pathlib import Path
from tempfile import SpooledTemporaryFile
from uuid import UUID

from django.core.exceptions import PermissionDenied, ValidationError
from django.db import connection, transaction
from django.db.models import F
from django.http import FileResponse, Http404, HttpResponse, JsonResponse
from django.utils.http import content_disposition_header

from . import archives, download_policy, file_attachments, invoice_jobs, invoice_policy as p
from .authority import can
from .learning import can_manage
from .models import AuditEvent, InvoiceDocument, InvoiceRecord, LearningItem, Resource, SiteSettings
from .services import attach_people, published_resources, read_json
from .site_delivery import media_response

IMAGE_EXTS = {'.png', '.jpg', '.jpeg', '.bmp', '.webp'}
CONVERTIBLE_EXTS = IMAGE_EXTS | {'.pdf'}
IMAGE_MIMES = {
    '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
    '.bmp': 'image/bmp', '.webp': 'image/webp',
}
ACTIVE_DOC_STAGES = ('released', 'partial', 'pending')


def _parent_pk(fields):
    raw = str((fields or {}).get('matched_invoice_id') or '').strip()
    if raw.startswith('rec:') and raw[4:].isdigit():
        return int(raw[4:])
    return None


def target_of(item):
    return p.key(item)


def channel_groups_for_targets(targets):
    """Map parent published target -> channel attachment InvoiceRecords ordered by upload time."""
    targets = [t for t in dict.fromkeys(t for t in targets if t)]
    if not targets:
        return {}
    parents = (InvoiceRecord.objects.filter(kind='invoice', document__published__in=targets)
               .exclude(document__stage__in=('trashed', 'draft', 'cancelled', 'failed'))
               .values_list('pk', 'document__published'))
    target_by_rec = {pk: pub for pk, pub in parents if pub}
    if not target_by_rec:
        return {}
    rec_ids = [f'rec:{pk}' for pk in target_by_rec]
    atts = (InvoiceRecord.objects.select_related('document')
            .filter(kind='attachment', document__stage__in=ACTIVE_DOC_STAGES, fields__matched_invoice_id__in=rec_ids)
            .order_by('document__created', 'pk'))
    grouped = {}
    for a in atts:
        pt = target_by_rec.get(_parent_pk(a.fields))
        if pt is not None and a.document.published:
            grouped.setdefault(pt, []).append(a)
    return grouped


def supp_entries_for_targets(targets):
    raw = file_attachments.indexes(list(targets))
    return {t: sorted(rows, key=lambda e: (e.get('created_at', ''), e.get('id', ''))) for t, rows in raw.items()}


def channel_fold_plan(child_models):
    """Compute which channel attachment items fold under a visible parent in the same folder."""
    items_by_target = {target_of(m): m for m in child_models}
    groups = channel_groups_for_targets(list(items_by_target))
    by_parent, hidden_targets = {}, set()
    for pt, atts in groups.items():
        if pt not in items_by_target:
            continue
        valid = [a for a in atts if a.document.published in items_by_target and a.document.published != pt]
        if valid:
            by_parent[pt] = valid
            hidden_targets.update(a.document.published for a in valid)
    return {'by_parent': by_parent, 'hidden_targets': hidden_targets, 'items_by_target': items_by_target}


def _channel_search_match(a, child_model, q_low):
    if isinstance(child_model, Resource):
        names = [child_model.data.get('name') or '', child_model.data.get('filename') or '']
    else:
        names = [child_model.name or '']
    f = a.fields or {}
    hay = names + [
        a.document.filename or '', a.document.original or '', a.reason or '',
        a.document.owner.username if a.document.owner else '',
        str(f.get('tag') or ''), str(f.get('number') or ''), str(f.get('total') or ''),
        str(f.get('matched_invoice_name') or ''),
    ]
    return any(q_low in str(h).casefold() for h in hay if h)


def _supp_search_match(entry, q_low):
    return any(q_low in str(h).casefold() for h in (
        entry.get('name') or '', entry.get('tag') or '', entry.get('note') or '', entry.get('owner') or '',
    ) if h)


def matching_parent_targets(plan, q_text):
    """Parent targets whose linked channel or supplementary attachments match q_text."""
    q_low = (q_text or '').strip().casefold()
    if not q_low:
        return set()
    by_parent, items_by_target = plan['by_parent'], plan['items_by_target']
    supp = supp_entries_for_targets(by_parent.keys())
    found = set()
    for pt, atts in by_parent.items():
        child_match = any(_channel_search_match(a, items_by_target[a.document.published], q_low) for a in atts)
        supp_match = any(_supp_search_match(e, q_low) for e in supp.get(pt, ()))
        if child_match or supp_match:
            found.add(pt)
    return found


def _item_size(item):
    if isinstance(item, LearningItem):
        return int(item.size or 0)
    return int((item.data or {}).get('size') or 0)


def library_channel_entry(a, child_model, library, user):
    """Serialize a folded channel attachment for cabinFileAttachments in file libraries."""
    d = a.document
    is_res = isinstance(child_model, Resource)
    name = (child_model.data.get('filename') or child_model.data.get('name') or child_model.slug) if is_res else child_model.name
    ext = Path(name or d.filename or '').suffix.lower()
    preview = 'pdf' if ext == '.pdf' else ('image' if ext in IMAGE_MIMES else '')
    preview_url = f'/downloads/invoices/inline/{d.pk}/' if preview else ''
    download_url = f'/downloads/resources/{child_model.slug}' if is_res else f'/downloads/learning/{child_model.pk}'
    if is_res:
        edit_url = f'/api/catalog/{library}/resource-{child_model.slug}/'
        can_manage_item = can(user, 'resources')
    else:
        edit_url = f'/api/learning/{child_model.pk}/' if library == 'learning' else f'/api/catalog/{library}/{child_model.pk}/'
        can_manage_item = can_manage(user, child_model)
    f = a.fields or {}
    owner_user = d.owner
    return {
        'id': f'ic:{a.pk}',
        'source': 'invoice',
        'name': name,
        'size': _item_size(child_model) or int(Path(p.original(d)).stat().st_size if Path(p.original(d)).is_file() else 0),
        'tag': str(f.get('tag') or '关联附件'),
        'note': a.reason or '',
        'preview': preview,
        'preview_url': preview_url,
        'download_url': download_url,
        'updated_at': (child_model.updated_at if not is_res else child_model.updated_at).isoformat(),
        'owner': owner_user.username if owner_user else '',
        'owner_id': d.owner_id,
        'item_kind': 'resource' if is_res else 'learning',
        'item_id': child_model.slug if is_res else str(child_model.pk),
        'item_library': library,
        'can_manage_item': bool(can_manage_item),
        'edit_url': edit_url,
        'delete_url': edit_url,
        'invoice_record_id': a.pk,
        'invoice_doc_id': str(d.pk),
        'fields': {'tag': str(f.get('tag') or ''), 'number': str(f.get('number') or '')},
    }


def merge_channel_into_items(items, plan, user, *, library=None, query=''):
    """Attach channel subentries after file_attachments.enrich populated supplementary ones."""
    matched_parents = matching_parent_targets(plan, query) if query else set()
    new_children = []
    for item in items:
        if item.get('kind') == 'folder':
            item['channel_attachment_count'] = 0
            continue
        target = ('res:' + item['resource']) if item.get('resource') else ('file:' + str(item['id']))
        children = plan['by_parent'].get(target, ())
        item['channel_attachment_count'] = len(children)
        if not children:
            continue
        lib = library or 'learning'
        rows = [library_channel_entry(a, plan['items_by_target'][a.document.published], lib, user) for a in children]
        item['attachments'] = rows + list(item.get('attachments') or [])
        item['attachment_count'] = len(item['attachments'])
        if target in matched_parents:
            item['auto_expand_attachments'] = True
        new_children.extend(rows)
    if new_children:
        attach_people(new_children)


# ---------------------------------------------------------------------------
# Supplementary attachments inside invoice report / management UI
# ---------------------------------------------------------------------------

def _can_review_record(user, folder):
    return p.allowed(user, folder, 'invoice_review')


def supp_row_entry(entry, d, folder, user):
    can_review = _can_review_record(user, folder)
    can_correct = p.allowed(user, folder, 'invoice_correct')
    sid = str(entry['id'])
    mode, mime = file_attachments.preview(entry)
    preview = mode if mime else ''
    base_dl = f'/downloads/invoices/supp/{d.pk}/{sid}/'
    base_pv = f'/media/invoices/supp/{d.pk}/{sid}/'
    target = d.published or ''
    prefix, ident = target.split(':', 1) if ':' in target else ('file', '')
    return {
        'id': 'fa:' + sid,
        'source': 'file',
        'kind': 'attachment',
        'attachment_id': sid,
        'parent_kind': 'learning' if prefix == 'file' else 'resource',
        'parent_id': ident,
        'doc': str(d.pk),
        'name': entry.get('name') or '',
        'size': entry.get('size'),
        'owner': entry.get('owner') or '',
        'owner_id': entry.get('owner_id'),
        'person': entry.get('person'),
        'tag': entry.get('tag') or '',
        'note': entry.get('note') or '',
        'fields': {'tag': entry.get('tag') or '', 'number': ''},
        'created': entry.get('created_at') or (d.created.isoformat() if d.created else ''),
        'state': 'linked',
        'amount': None,
        'effective': None,
        'reason': entry.get('note') or '',
        'preview': preview,
        'preview_url': base_pv if preview else '',
        'download_url': base_dl,
        'can_edit': can_correct,
        'can_change_owner': can_correct,
        'can_delete': can_review,
        'can_correct': False,
        'can_verify': False,
        'review': False,
        'detail': False,
        'folder': folder.name,
    }


def bundle_fallback_hint(attachments):
    """Whether merging these attachment rows would trigger a ZIP fallback."""
    return any(Path(a.get('name') or '').suffix.lower() not in CONVERTIBLE_EXTS for a in (attachments or ()))


def _get_doc_and_folder(request, identity):
    d = InvoiceDocument.objects.select_related('folder').filter(pk=identity).exclude(stage='trashed').first()
    if d is None:
        raise Http404
    folder = p.folder_for(request.user, d.folder_id)
    denial = download_policy.require_password(request, folder)
    if denial is not None and not request.user.is_superuser:
        raise PermissionDenied('目录需要下载密码验证')
    return d, folder


def _resolve_index_entry(d, attachment_id):
    target = d.published
    if not target:
        raise Http404
    rows = file_attachments.indexes([target]).get(target, ())
    return file_attachments.find(rows, attachment_id), target


def _supp_download_allowed(user, folder, d):
    return any((
        p.allowed(user, folder, 'invoice_original'),
        p.allowed(user, folder, 'invoice_review'),
        p.allowed(user, folder, 'invoice_stats'),
        p.allowed(user, folder, 'invoice_correct'),
        d.owner_id == user.pk,
        user.is_superuser,
    ))


def bundle_files_for_doc(user, folder, d, admin):
    """Collect (channel_items, supp_items) ordered for PDF/ZIP bundling of a main document."""
    inv_pks = list(d.pages.filter(kind='invoice').values_list('pk', flat=True))
    atts = invoice_jobs.linked_attachment_records(inv_pks, folder_id=d.folder_id) if inv_pks else []
    channel_items, seen_docs = [], {d.pk}
    for a in sorted(atts, key=lambda r: (r.document.created, r.pk)):
        ad = a.document
        if ad.pk in seen_docs:
            continue
        seen_docs.add(ad.pk)
        path = p.original(ad)
        if path.is_file():
            channel_items.append((ad.filename or ad.original, path))
    supp_items = []
    if d.published:
        for e in supp_entries_for_targets([d.published]).get(d.published, ()):
            blob_path = file_attachments.blob(e['id'])
            if blob_path.is_file():
                supp_items.append((e.get('name') or '附件', blob_path))
    return channel_items, supp_items


def enrich_library_invoice_bundle(items, user, *, resource_key=None):
    """Mark released main invoice documents for library-authorized merge/original downloads.

    Runs for every authenticated viewer (not only invoice_correct users). Channel
    attachments must already be merged into ``item['attachments']`` by the caller.
    """
    if not items or not user or not user.is_authenticated:
        return
    key_map = {}
    for item in items:
        if item.get('kind') == 'folder':
            continue
        ident = ('res:' + item[resource_key]) if resource_key and item.get(resource_key) else ('file:' + str(item['id']))
        key_map[ident] = item
    if not key_map:
        return
    docs = InvoiceDocument.objects.filter(published__in=key_map.keys(), stage='released').values('pk', 'published')
    for row in docs:
        item = key_map.get(row['published'])
        if item is None:
            continue
        item['has_invoice_doc'] = True
        item['invoice_bundle_doc'] = str(row['pk'])
        item['bundle_fallback_hint'] = bundle_fallback_hint(item.get('attachments'))


def library_bundle_files(request, folder, d):
    """Collect (channel_items, supp_items) restricted to files this library user can download."""
    user = request.user
    from .views import visible_learning_files
    inv_pks = list(d.pages.filter(kind='invoice').values_list('pk', flat=True))
    atts = invoice_jobs.linked_attachment_records(inv_pks, folder_id=d.folder_id) if inv_pks else []
    child_targets = set()
    rows_by_doc = []
    seen_docs = {d.pk}
    for a in sorted(atts, key=lambda r: (r.document.created, r.pk)):
        ad = a.document
        ct = ad.published or ''
        if ad.pk in seen_docs or ':' not in ct:
            continue
        seen_docs.add(ad.pk)
        prefix, ident = ct.split(':', 1)
        child_targets.add((ct, prefix, ident, ad))
    visible_l = {}
    visible_r = {}
    l_uuids = [ident for _, prefix, ident, _ in child_targets if prefix == 'file']
    r_slugs = [ident for _, prefix, ident, _ in child_targets if prefix == 'res']
    if l_uuids:
        visible_l = {str(m.pk): m for m in visible_learning_files(
            LearningItem.active().filter(kind='file', pk__in=l_uuids), user)}
    if r_slugs:
        visible_r = {m.slug: m for m in published_resources(user).filter(slug__in=r_slugs, visible=True)}
    channel_items = []
    for _, prefix, ident, ad in sorted(child_targets, key=lambda t: (t[3].created, t[3].pk)):
        model = visible_l.get(ident) if prefix == 'file' else visible_r.get(ident)
        if model is None or download_policy.require_password(request, model) is not None:
            continue
        path = p.original(ad)
        if path.is_file():
            channel_items.append((ad.filename or ad.original, path))
    supp_items = []
    if d.published:
        for e in supp_entries_for_targets([d.published]).get(d.published, ()):
            blob_path = file_attachments.blob(e['id'])
            if blob_path.is_file():
                supp_items.append((e.get('name') or '附件', blob_path))
    return channel_items, supp_items


def inline_file_preview(request, identity):
    user = request.user
    d, folder = _get_doc_and_folder(request, identity)
    allowed = _supp_download_allowed(user, folder, d)
    if d.published and not user.is_superuser:
        from .download_policy import permitted_learning, permitted_resources
        prefix, ident = d.published.split(':', 1)
        if prefix == 'res':
            item = permitted_resources(Resource.active().filter(slug=ident, visible=True, category__visible=True), user).first()
        else:
            item = permitted_learning(LearningItem.active().filter(pk=ident, review_status='approved'), user).first()
        if item is None:
            raise PermissionDenied
        denial = download_policy.require_password(request, item)
        if denial is not None and not user.is_superuser:
            return denial
    if not allowed and d.published:
        from .download_policy import permitted_learning
        prefix, ident = d.published.split(':', 1)
        if prefix == 'file':
            row = permitted_learning(LearningItem.active().filter(pk=ident, kind='file'), user).first()
        else:
            row = published_resources(user).filter(slug=ident).first()
        if row is not None and download_policy.require_password(request, row) is None:
            allowed = True
    if not allowed:
        raise PermissionDenied
    path = p.original(d)
    ext = path.suffix.lower()
    mime = 'application/pdf' if ext == '.pdf' else IMAGE_MIMES.get(ext)
    if not mime or not path.is_file():
        raise Http404()
    response = media_response(request, path, mime)
    response['Content-Disposition'] = content_disposition_header(False, d.filename or d.original)
    response['X-Content-Type-Options'] = 'nosniff'
    response['Cache-Control'] = 'private, no-store'
    response['X-Frame-Options'] = 'SAMEORIGIN'
    response['Content-Security-Policy'] = "default-src 'none'; frame-ancestors 'self'; base-uri 'none'"
    return response


def serve_supplementary(request, identity, attachment, inline=False):
    user = request.user
    d, folder = _get_doc_and_folder(request, identity)
    if not _supp_download_allowed(user, folder, d):
        raise PermissionDenied
    entry, _ = _resolve_index_entry(d, attachment)
    mode, mime = file_attachments.preview(entry)
    if inline:
        content_type = mime if mime else None
        if not content_type:
            # Fallback to extension-based safe inline types for common invoice attachments
            ext = Path(entry.get('name') or '').suffix.lower()
            content_type = IMAGE_MIMES.get(ext) or ('application/pdf' if ext == '.pdf' else None)
        if not content_type:
            raise Http404()
    else:
        content_type = 'application/octet-stream'
    path = file_attachments.blob(entry['id'])
    if not path.is_file():
        raise Http404()
    response = media_response(request, path, content_type)
    response['Content-Disposition'] = content_disposition_header(not inline, entry['name'])
    response['X-Content-Type-Options'] = 'nosniff'
    response['Cache-Control'] = 'private, no-store'
    response['X-Frame-Options'] = 'SAMEORIGIN'
    response['Content-Security-Policy'] = "default-src 'none'; frame-ancestors 'self'; base-uri 'none'"
    return response


def edit_supplementary(request, data):
    user = request.user
    raw_doc = data.get('parent_doc') or data.get('doc')
    d = InvoiceDocument.objects.filter(pk=raw_doc).exclude(stage='trashed').first() if raw_doc else None
    if d is None:
        raise Http404
    folder = p.folder_for(user, d.folder_id)
    if download_policy.require_password(request, folder) is not None and not user.is_superuser:
        raise PermissionDenied('目录需要下载密码验证')
    if not p.allowed(user, folder, 'invoice_correct'):
        raise PermissionDenied
    fields = data.get('fields', data)
    if not isinstance(fields, dict):
        raise ValidationError('请填写附件名称、标签或说明')
    clean_fields = {k: fields[k] for k in ('name', 'tag', 'note') if k in fields}
    if not clean_fields:
        raise ValidationError('请指定附件名称、标签或说明')
    target = d.published
    if not target:
        raise Http404
    attachment_id = data.get('attachment_id')
    UUID(str(attachment_id))

    def persist():
        parent_qs = LearningItem.active().filter(pk=UUID(target[5:])) if target.startswith('file:') else None
        if connection.vendor == 'sqlite':
            if parent_qs is not None:
                parent_qs.update(updated_at=F('updated_at'))
            else:
                Resource.active().filter(slug=target[4:]).update(updated_at=F('updated_at'))
        row = SiteSettings.objects.select_for_update().filter(key=file_attachments.index_key(target)).first()
        if not row or row.data.get('target') != target:
            raise Http404
        current = file_attachments.find(row.data.get('items', []), UUID(str(attachment_id)))
        file_attachments.metadata(current, clean_fields)
        row.save(update_fields=['data'])
        AuditEvent.objects.create(actor=user, action='file_attachment.rename', target=target + '/' + UUID(current['id']).hex)
        pub = file_attachments.public_entry(target, current)
        attach_people([pub])
        return JsonResponse({'ok': True, 'item': pub})

    return transaction.atomic()(persist)()


def delete_supplementary(request, data):
    user = request.user
    raw_doc = data.get('parent_doc') or data.get('doc')
    d = InvoiceDocument.objects.filter(pk=raw_doc).exclude(stage='trashed').first() if raw_doc else None
    if d is None:
        raise Http404
    folder = p.folder_for(user, d.folder_id)
    if download_policy.require_password(request, folder) is not None and not user.is_superuser:
        raise PermissionDenied('目录需要下载密码验证')
    if not _can_review_record(user, folder):
        raise PermissionDenied
    target = d.published
    if not target:
        raise Http404
    attachment_id = UUID(str(data.get('attachment_id')))

    def persist():
        if connection.vendor == 'sqlite':
            if target.startswith('file:'):
                LearningItem.active().filter(pk=UUID(target[5:])).update(updated_at=F('updated_at'))
            else:
                Resource.active().filter(slug=target[4:]).update(updated_at=F('updated_at'))
        row = SiteSettings.objects.select_for_update().filter(key=file_attachments.index_key(target)).first()
        if not row or row.data.get('target') != target:
            raise Http404
        current = file_attachments.find(row.data.get('items', []), attachment_id)
        entries = [e for e in row.data['items'] if e['id'] != current['id']]
        if entries:
            row.data['items'] = entries
            row.save(update_fields=['data'])
        else:
            row.delete()
        file_attachments.discard(current)
        AuditEvent.objects.create(actor=user, action='file_attachment.delete', target=target + '/' + UUID(current['id']).hex)
        return JsonResponse({'ok': True, 'name': current['name']})

    return transaction.atomic()(persist)()


# ---------------------------------------------------------------------------
# Cascade delete & ZIP archive for file library
# ---------------------------------------------------------------------------

def _audit_removed_entry(request, entry):
    from .views import audit
    if entry.get('target_kind') == 'learning':
        audit(request, 'learning.trash', entry['target_id'])
    elif entry.get('target_kind') == 'resource':
        audit(request, 'resource.trash', entry['target_id'])
    audit(request, 'invoice.trash' if entry.get('mode') == 'trashed' else 'invoice.delete', entry['doc_id'])


def cascade_trash_children_for_item(user, item):
    """Trash linked invoice-channel attachment records when a main invoice is trashed in library.

    Returns a list of per-attachment outcome dicts (excluding the main item itself).
    """
    target = target_of(item)
    doc = InvoiceDocument.objects.filter(published=target).exclude(stage='trashed').first()
    if doc is None:
        return []
    inv_pks = list(doc.pages.filter(kind='invoice').values_list('pk', flat=True))
    if not inv_pks:
        return []
    folder_id = doc.folder_id
    children = invoice_jobs.linked_attachment_records(inv_pks, folder_id=folder_id)
    seen_docs, outcomes = {doc.pk}, []
    for att in children:
        if att.document_id in seen_docs:
            continue
        seen_docs.add(att.document_id)
        info = invoice_jobs.delete_document(user, att.pk, cascade_attachments=False)
        if info:
            outcomes.append(info)
    return outcomes


def write_library_audit(request, outcomes):
    for info in outcomes:
        _audit_removed_entry(request, info)


def archive_channel_children(items, user):
    """Extra (archive_path, model) tuples for channel attachments of selected library files."""
    file_items = [(path, row) for path, row in items if not (isinstance(row, LearningItem) and row.kind == 'folder')]
    if not file_items:
        return []
    items_by_target = {target_of(row): row for _, row in file_items}
    groups = channel_groups_for_targets(list(items_by_target))
    child_targets = {a.document.published for atts in groups.values() for a in atts if a.document.published}
    child_targets -= set(items_by_target)
    if not child_targets:
        return []

    child_models = {}
    for m in LearningItem.active().filter(kind='file', pk__in=[t[5:] for t in child_targets if t.startswith('file:')]):
        child_models[target_of(m)] = m
    for m in Resource.active().filter(slug__in=[t[4:] for t in child_targets if t.startswith('res:')]).select_related('category', 'submission'):
        child_models[target_of(m)] = m
    if not child_models:
        return []

    from .views import visible_learning_files
    cand_uuids = [m.pk for m in child_models.values() if isinstance(m, LearningItem)]
    cand_slugs = [m.slug for m in child_models.values() if isinstance(m, Resource)]
    vis_files = {m.pk for m in visible_learning_files(LearningItem.active().filter(kind='file', pk__in=cand_uuids), user)} if cand_uuids else set()
    vis_res = set(published_resources(user).filter(slug__in=cand_slugs).values_list('slug', flat=True)) if cand_slugs else set()

    names = defaultdict(set)
    for path, _ in items:
        parent, _, component = path.rpartition('/')
        names[parent].add(component.casefold())
    present_targets = {target_of(row) for _, row in file_items}
    extra = []

    for path, row in file_items:
        pt = target_of(row)
        atts = groups.get(pt, ())
        if not atts:
            continue
        candidates = []
        row_parent = row.library_folder_id if isinstance(row, Resource) else row.parent_id
        for a in atts:
            ct = a.document.published
            if ct in present_targets or ct not in child_models:
                continue
            model = child_models[ct]
            model_parent = model.library_folder_id if isinstance(model, Resource) else model.parent_id
            if model_parent != row_parent:
                continue
            if isinstance(model, Resource):
                if model.slug not in vis_res:
                    continue
            elif model.pk not in vis_files:
                continue
            candidates.append(model)
        if not candidates:
            continue
        parent_dir = path.rpartition('/')[0]
        dir_name = archives.unique_name(Path(archive_base_name(row)).stem + '-附件', names[parent_dir])
        dir_path = (parent_dir + '/' + dir_name) if parent_dir else dir_name
        file_used = set()
        for model in candidates:
            if len(extra) >= 2000:
                raise ValidationError('含附件的项目过多，请分批下载')
            arc_path = dir_path + '/' + archives.unique_name(archive_base_name(model), file_used)
            extra.append((arc_path, model))
    return extra


def archive_base_name(item):
    if isinstance(item, LearningItem):
        return item.name
    return (item.data or {}).get('filename') or (item.data or {}).get('name') or item.slug


# ---------------------------------------------------------------------------
# Merged PDF download with ZIP fallback
# ---------------------------------------------------------------------------

import json
import os
import subprocess
import sys
import threading

# Bound concurrent PDFium child processes per web worker (project convention: never load PDFium in web threads).
_MERGE_SLOTS = threading.BoundedSemaphore(2)


def build_merged_pdf(file_pairs):
    """Merge (name, path) pairs via an isolated `invoice_pdf.py merge` subprocess.

    PDFium never loads inside the Django web process (mirrors project_files.py and invoice_ocr.py).
    Raises on invalid or failed merge inputs so callers can fall back to ZIP.
    """
    pairs = [[str(name), str(Path(path).resolve())] for name, path in file_pairs]
    if not (1 <= len(pairs) <= 200):
        raise ValueError('合并文件数量超出范围')
    worker = Path(__file__).resolve().with_name('invoice_pdf.py')
    if not worker.is_file():
        raise RuntimeError('缺少 PDF 合并子进程脚本')
    env = {key: os.environ[key] for key in ('SYSTEMROOT', 'WINDIR', 'LANG', 'LC_ALL') if key in os.environ}
    if not _MERGE_SLOTS.acquire(timeout=20):
        raise RuntimeError('PDF 合并繁忙，请稍后重试')
    try:
        result = subprocess.run(
            [sys.executable, '-I', '-B', str(worker), 'merge'],
            input=json.dumps(pairs, ensure_ascii=False).encode('utf-8'),
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            timeout=60,
            env=env,
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0),
        )
    except subprocess.TimeoutExpired:
        raise ValueError('PDF 合并超时') from None
    finally:
        _MERGE_SLOTS.release()
    if result.returncode != 0 or not result.stdout.startswith(b'%PDF-') or len(result.stdout) < 100:
        raise ValueError('PDF 合并失败')
    return result.stdout


def merge_or_zip_bundle(main_item, channel_items, supp_items):
    """Return (bytes_or_fileobj, filename, content_type) for merged download."""
    main_name, main_path = main_item
    base = Path(main_name).name or '发票原件'
    stem = Path(base).stem or '发票原件'
    ordered = [(main_name, main_path)] + list(channel_items) + list(supp_items)
    convertible, unconvertible = [], []
    for name, path in ordered:
        if Path(name).suffix.lower() in CONVERTIBLE_EXTS and Path(path).is_file():
            convertible.append((name, path))
        else:
            unconvertible.append((name, path))

    pdf_bytes = None
    if convertible:
        try:
            pdf_bytes = build_merged_pdf(convertible)
        except Exception:
            pdf_bytes = None

    if not unconvertible and pdf_bytes is not None:
        return BytesIO(pdf_bytes), f'{stem}-含附件.pdf', 'application/pdf'

    # Fallback to ZIP containing merged PDF (if any) + remaining unmergeable originals.
    spool = SpooledTemporaryFile(max_size=16 * 1024 ** 2)
    try:
        from zipfile import ZipFile, ZIP_DEFLATED
        names = set()
        with ZipFile(spool, 'w', ZIP_DEFLATED) as zf:
            if pdf_bytes is not None:
                zf.writestr(archives.unique_name(f'{stem}-含附件.pdf', names), pdf_bytes)
                for name, path in unconvertible:
                    zf.write(path, arcname=archives.unique_name(name, names))
            else:
                for name, path in ordered:
                    zf.write(path, arcname=archives.unique_name(name, names))
        spool.seek(0)
        return spool, f'{stem}-含附件.zip', 'application/zip'
    except Exception:
        spool.close()
        raise
