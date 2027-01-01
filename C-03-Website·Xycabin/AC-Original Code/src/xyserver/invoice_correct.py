"""Owner reassignment and invoice/attachment correction with bidirectional sync and audit trail."""
from collections import deque
from datetime import datetime
from decimal import Decimal
from pathlib import Path
import re
from uuid import UUID

from django.core.exceptions import PermissionDenied, ValidationError
from django.db import IntegrityError, connection, transaction
from django.db.models import Case, F, IntegerField, Q, Value, When
from django.http import Http404, JsonResponse
from django.utils import timezone

from . import download_policy, file_attachments, folder_export, folder_rules
from . import invoice_jobs as jobs, invoice_ocr as ocr, invoice_policy as policy
from .authority import can
from .learning import item_name
from .learning_names import learning_name_sort_key
from .models import (
    AuditEvent, InvoiceDocument, InvoiceEvent, InvoiceRecord, LearningItem,
    Resource, SiteSettings, UploadFieldSnapshot, UploadSubmission, User,
)
from .services import attach_people, avatar_key, avatar_url

VERIFY_CORE_FIELDS = ('type', 'code', 'number', 'date', 'total', 'net', 'check', 'buyer_tax', 'seller_tax')
ROLE_LABELS = {'superadmin': '超级管理员', 'admin': '管理员', 'user': '普通用户'}


class _PasswordLocked(Exception):
    def __init__(self, response):
        self.response = response


def _require_correct(user):
    if not can(user, 'invoice_correct'):
        raise PermissionDenied('当前账号未获「修改上传人与发票信息」权限')


def _clean_reason(raw):
    if raw is None:
        return ''
    if not isinstance(raw, str):
        raise ValidationError('修改原因格式无效')
    text = raw.strip()
    if len(text) > 200 or any(ord(ch) < 32 or ord(ch) == 127 for ch in text):
        raise ValidationError('修改原因最多 200 个常规字符')
    return text


def _user_label(user, fallback=''):
    if user is None:
        return fallback or '未记录'
    nick = (user.first_name or '').strip()
    if nick and nick != user.username:
        return f'{nick}（{user.username}）'
    return user.username


def eligible_uploaders(actor):
    _require_correct(actor)
    qs = User.objects.filter(
        removed_at__isnull=True,
        registration_status=User.RegistrationStatus.APPROVED,
    )
    if not actor.is_superuser:
        qs = qs.filter(is_superuser=False)
    return qs


def resolve_target_uploader(actor, owner_id):
    _require_correct(actor)
    if isinstance(owner_id, bool) or not str(owner_id or '').isdigit():
        raise ValidationError('请选择有效的目标上传人')
    pk = int(owner_id)
    target = User.objects.filter(
        pk=pk,
        removed_at__isnull=True,
        registration_status=User.RegistrationStatus.APPROVED,
    ).first()
    if target is None:
        raise ValidationError('目标上传人不存在、已移入回收站或未通过注册审核')
    if target.is_superuser and not actor.is_superuser:
        raise PermissionDenied('普通管理员不能将上传人修改为超级管理员')
    return target


def uploader_candidates(request, data):
    actor = request.user
    _require_correct(actor)
    q = str((data or {}).get('q') or '').strip()[:100]
    raw_limit = (data or {}).get('limit', 80)
    limit = int(raw_limit) if str(raw_limit).isdigit() else 80
    limit = max(1, min(limit, 200))
    qs = eligible_uploaders(actor)
    if q:
        qs = qs.filter(Q(username__icontains=q) | Q(first_name__icontains=q))
    total = qs.count()
    rows = list(
        qs.annotate(
            role_rank=Case(
                When(is_superuser=True, then=Value(3)),
                When(is_staff=True, then=Value(2)),
                default=Value(1),
                output_field=IntegerField(),
            )
        ).order_by('-is_active', '-role_rank', 'username', 'pk')[:limit]
    )
    keys = [avatar_key(u.pk) for u in rows]
    saved = dict(SiteSettings.objects.filter(key__in=keys).values_list('key', 'data')) if keys else {}
    items = []
    for u in rows:
        role = 'superadmin' if u.is_superuser else 'admin' if u.is_staff else 'user'
        items.append({
            'id': u.pk,
            'username': u.username,
            'nickname': u.first_name or '',
            'display_name': (u.first_name or '').strip() or u.username,
            'role': role,
            'role_label': ROLE_LABELS[role],
            'active': bool(u.is_active),
            'is_superuser': bool(u.is_superuser),
            'is_admin': bool(u.is_staff),
            'avatar': avatar_url(u.pk, saved),
        })
    return JsonResponse({
        'items': items,
        'total': total,
        'can_pick_superuser': bool(actor.is_superuser),
    })


def _check_learning_access(request, item, *, lock=False):
    user = request.user
    qs = LearningItem.active()
    if not user.is_superuser:
        qs = download_policy.permitted_learning(qs, user)
    if lock:
        qs = qs.select_for_update()
    row = qs.filter(pk=item.pk if isinstance(item, LearningItem) else item).first()
    if row is None:
        raise Http404('项目不存在或不在当前账号可见范围内')
    if not user.is_superuser:
        denial = download_policy.require_password(request, row)
        if denial is not None:
            raise _PasswordLocked(denial)
    return row


def _check_resource_access(request, slug, *, lock=False):
    user = request.user
    clean_slug = str(slug or '').removeprefix('resource-').strip()
    qs = Resource.active()
    if not user.is_superuser:
        if not can(user, 'resources'):
            qs = qs.filter(visible=True, category__visible=True)
        qs = download_policy.permitted_resources(qs, user)
    if lock:
        qs = qs.select_for_update()
    row = qs.filter(slug=clean_slug).first()
    if row is None:
        raise Http404('资源不存在或不在当前账号可见范围内')
    if not user.is_superuser:
        denial = download_policy.require_password(request, row)
        if denial is not None:
            raise _PasswordLocked(denial)
    return row


def _check_doc_access(request, doc):
    user = request.user
    folder = _check_learning_access(request, doc.folder_id)
    if doc.published and not user.is_superuser:
        prefix, ident = doc.published.split(':', 1)
        if prefix == 'file':
            _check_learning_access(request, ident)
        elif prefix == 'res':
            _check_resource_access(request, ident)
    return folder


def _linked_attachments_for(targets, folder_id=None):
    target_set = {str(t) for t in (targets or ()) if t}
    if not target_set:
        return []
    qs = InvoiceRecord.objects.select_related('document', 'document__owner', 'document__folder').filter(
        kind='attachment',
        document__stage__in=('released', 'partial', 'pending'),
    )
    if folder_id is not None:
        qs = qs.filter(document__folder_id=folder_id)
    return [r for r in qs.order_by('pk') if isinstance(r.fields, dict) and r.fields.get('matched_invoice_id') in target_set]


def _set_resource_owner(row, target_user):
    old_owner = None
    submission = UploadSubmission.objects.select_for_update().filter(resource=row).first()
    if submission is not None:
        old_owner = submission.uploader
        old_label = _user_label(old_owner, submission.uploader_name)
        submission.uploader = target_user
        submission.uploader_name = target_user.username
        submission.save(update_fields=['uploader', 'uploader_name'])
    else:
        old_id = (row.data or {}).get('owner_id')
        old_owner = User.objects.filter(pk=old_id).first() if old_id else None
        old_label = _user_label(old_owner, str((row.data or {}).get('author') or ''))
    data = dict(row.data or {})
    data['author'] = target_user.username
    data['owner_id'] = target_user.pk
    row.data = data
    row.save(update_fields=['data', 'updated_at'])
    # Keep local release attachment registry in sync when applicable.
    rel_row = SiteSettings.objects.select_for_update().filter(key='release_attachments').first()
    if rel_row and isinstance(rel_row.data, dict):
        entry = rel_row.data.get(row.slug)
        if isinstance(entry, dict) and entry.get('source') == 'local-upload':
            if not old_owner and entry.get('uploader_id'):
                old_owner = User.objects.filter(pk=entry['uploader_id']).first()
                old_label = _user_label(old_owner, str(entry.get('uploader') or ''))
            entry['uploader'] = target_user.username
            entry['uploader_id'] = target_user.pk
            rel_row.save(update_fields=['data'])
    return old_owner, old_label


def _record_owner_event(doc, actor, old_label, new_label, reason, *, cascade=False):
    prefix = '随主发票同步修改上传人' if cascade else '修改上传人'
    summary = f'{prefix}：{old_label} → {new_label}'
    if reason:
        summary += f'（原因：{reason}）'
    details = {
        'action': 'change_owner',
        'cascade': bool(cascade),
        'reason': reason,
        'changes': [{'field': 'owner', 'label': '上传人', 'before': old_label, 'after': new_label}],
    }
    for rec in doc.pages.order_by('page'):
        InvoiceEvent.objects.create(
            record=rec,
            actor=actor,
            state=rec.state,
            note=summary[:245],
            details=details,
        )


def _sync_published_owner(doc, target_user):
    if doc.published:
        prefix, ident = doc.published.split(':', 1)
        if prefix == 'file':
            item = LearningItem.objects.select_for_update().filter(pk=ident).first()
            if item is not None:
                item.owner = target_user
                item.save(update_fields=['owner', 'updated_at'])
        elif prefix == 'res':
            row = Resource.objects.select_for_update().filter(slug=ident).first()
            if row is not None:
                _set_resource_owner(row, target_user)
    elif doc.folder.library != 'learning' and doc.filename:
        # Unpublished catalog attachment may have a pending UploadSubmission.
        sub = UploadSubmission.objects.select_for_update().filter(
            target_folder=doc.folder_id,
            filename=doc.filename,
            status=UploadSubmission.Status.PENDING,
        ).order_by('-created_at').first()
        if sub is not None:
            sub.uploader = target_user
            sub.uploader_name = target_user.username
            sub.save(update_fields=['uploader', 'uploader_name'])


def _apply_doc_owner(doc, target_user, actor, reason, *, cascade=False, sync_published=True):
    doc = InvoiceDocument.objects.select_for_update().select_related('owner', 'folder').get(pk=doc.pk)
    old_owner = doc.owner
    old_id = old_owner.pk if old_owner else 0
    old_label = _user_label(old_owner)
    new_label = _user_label(target_user)
    doc.owner = target_user
    opts = dict(doc.options or {})
    opts['owner_reassigned'] = True
    doc.options = opts
    doc.save(update_fields=['owner', 'options'])
    if sync_published:
        _sync_published_owner(doc, target_user)
    _record_owner_event(doc, actor, old_label, new_label, reason, cascade=cascade)
    AuditEvent.objects.create(
        actor=actor,
        action='invoice.owner',
        target=f'{doc.pk}:{old_id}->{target_user.pk}'[:100],
    )
    return doc


def _cascade_linked_attachments_owner(targets, folder_id, target_user, actor, reason, seen_docs):
    synced = 0
    for att in _linked_attachments_for(targets, folder_id=folder_id):
        if att.document_id in seen_docs:
            continue
        seen_docs.add(att.document_id)
        _apply_doc_owner(att.document, target_user, actor, reason, cascade=True, sync_published=True)
        synced += 1
    return synced


def _sync_docs_for_published(pub_key, target_user, actor, reason, seen_docs, *, sync_attachments=True, folder_id=None):
    docs = list(
        InvoiceDocument.objects.select_for_update()
        .filter(published=pub_key)
        .exclude(stage='trashed')
    )
    inv_targets = {pub_key}
    doc_folder_id = folder_id
    for d in docs:
        if d.pk not in seen_docs:
            seen_docs.add(d.pk)
            _apply_doc_owner(d, target_user, actor, reason, cascade=False, sync_published=False)
        doc_folder_id = doc_folder_id or d.folder_id
        for rpk in d.pages.filter(kind='invoice').values_list('pk', flat=True):
            inv_targets.add(f'rec:{rpk}')
    if sync_attachments and doc_folder_id:
        return _cascade_linked_attachments_owner(inv_targets, doc_folder_id, target_user, actor, reason, seen_docs)
    return 0


def _cascade_folder_children_owner(request, root_folder, target_user, reason, seen_docs):
    user = request.user
    queue = deque([root_folder])
    visited_folders = {root_folder.pk}
    all_folder_ids = [root_folder.pk]
    updated_children = 0
    skipped_children = 0
    while queue:
        current = queue.popleft()
        child_qs = LearningItem.active().filter(parent=current, library=root_folder.library)
        if not user.is_superuser:
            child_qs = download_policy.permitted_learning(child_qs, user)
        for child in list(child_qs.select_for_update().order_by('pk')):
            if not user.is_superuser and download_policy.require_password(request, child) is not None:
                skipped_children += 1
                continue
            old_id = child.owner_id or 0
            child.owner = target_user
            child.save(update_fields=['owner', 'updated_at'])
            AuditEvent.objects.create(
                actor=user,
                action='learning.owner',
                target=f'{child.pk}:{old_id}->{target_user.pk}'[:100],
            )
            updated_children += 1
            if child.kind == LearningItem.Kind.FOLDER:
                if child.pk not in visited_folders:
                    visited_folders.add(child.pk)
                    all_folder_ids.append(child.pk)
                    queue.append(child)
            else:
                _sync_docs_for_published(
                    policy.key(child), target_user, user, reason, seen_docs,
                    sync_attachments=False, folder_id=child.parent_id,
                )
    if root_folder.library != 'learning':
        res_qs = Resource.active().filter(library_folder_id__in=all_folder_ids)
        if not user.is_superuser:
            if not can(user, 'resources'):
                res_qs = res_qs.filter(visible=True, category__visible=True)
            res_qs = download_policy.permitted_resources(res_qs, user)
        for row in list(res_qs.select_for_update().order_by('pk')):
            if not user.is_superuser and download_policy.require_password(request, row) is not None:
                skipped_children += 1
                continue
            old_owner, _ = _set_resource_owner(row, target_user)
            old_id = old_owner.pk if old_owner else 0
            AuditEvent.objects.create(
                actor=user,
                action='resource.owner',
                target=f'{row.slug}:{old_id}->{target_user.pk}'[:100],
            )
            updated_children += 1
            _sync_docs_for_published(
                policy.key(row), target_user, user, reason, seen_docs,
                sync_attachments=False, folder_id=row.library_folder_id,
            )
    return updated_children, skipped_children


def _change_file_attachment_owner(request, parent_type, parent_id, attachment_id, target_user):
    if parent_type == 'learning':
        parent = _check_learning_access(request, UUID(str(parent_id)))
    elif parent_type == 'resource':
        parent = _check_resource_access(request, str(parent_id))
    else:
        raise ValidationError('附件所属项目类型无效')
    rows = type(parent).active().filter(pk=parent.pk)
    if connection.vendor == 'sqlite':
        rows.update(updated_at=F('updated_at'))
    elif not rows.select_for_update().exists():
        raise Http404('所属文件已不存在')
    pub_key = policy.key(parent)
    row = SiteSettings.objects.select_for_update().filter(key=file_attachments.index_key(pub_key)).first()
    if not row or row.data.get('target') != pub_key:
        raise Http404('附件不存在')
    entry = file_attachments.find(row.data.get('items', []), UUID(str(attachment_id)))
    old_id = entry.get('owner_id') or 0
    entry['owner_id'] = target_user.pk
    entry['owner'] = target_user.username
    entry['updated_at'] = timezone.now().isoformat()
    row.save(update_fields=['data'])
    AuditEvent.objects.create(
        actor=request.user,
        action='file_attachment.owner',
        target=f'{pub_key}/{UUID(entry["id"]).hex}:{old_id}->{target_user.pk}'[:100],
    )
    return entry['name']


def change_owner(request, data):
    actor = request.user
    _require_correct(actor)
    if not isinstance(data, dict):
        raise ValidationError('参数格式无效')
    target_user = resolve_target_uploader(actor, data.get('owner_id'))
    reason = _clean_reason(data.get('reason', ''))
    sync_attachments = bool(data.get('sync_attachments', True))
    include_children = bool(data.get('include_children', False))
    targets = data.get('targets')
    if not isinstance(targets, list) or not 1 <= len(targets) <= 200:
        raise ValidationError('请选择 1 至 200 个修改对象')

    single = len(targets) == 1
    seen_docs = set()
    updated = 0
    synced_attachments = 0
    synced_children = 0
    skipped_children = 0
    failures = []

    for entry in targets:
        if not isinstance(entry, dict):
            failures.append({'id': '', 'message': '对象格式无效'})
            continue
        t_type = str(entry.get('type') or '').strip()
        t_id = entry.get('id')
        try:
            with transaction.atomic():
                if t_type == 'learning':
                    uid = UUID(str(t_id))
                    item = _check_learning_access(request, uid, lock=True)
                    old_id = item.owner_id or 0
                    item.owner = target_user
                    item.save(update_fields=['owner', 'updated_at'])
                    AuditEvent.objects.create(
                        actor=actor,
                        action='learning.owner',
                        target=f'{item.pk}:{old_id}->{target_user.pk}'[:100],
                    )
                    updated += 1
                    if item.kind == LearningItem.Kind.FILE:
                        synced_attachments += _sync_docs_for_published(
                            policy.key(item), target_user, actor, reason, seen_docs,
                            sync_attachments=sync_attachments, folder_id=item.parent_id,
                        )
                    elif include_children:
                        ch_upd, ch_skip = _cascade_folder_children_owner(request, item, target_user, reason, seen_docs)
                        synced_children += ch_upd
                        skipped_children += ch_skip
                elif t_type == 'resource':
                    row = _check_resource_access(request, str(t_id), lock=True)
                    old_owner, _ = _set_resource_owner(row, target_user)
                    old_id = old_owner.pk if old_owner else 0
                    AuditEvent.objects.create(
                        actor=actor,
                        action='resource.owner',
                        target=f'{row.slug}:{old_id}->{target_user.pk}'[:100],
                    )
                    updated += 1
                    synced_attachments += _sync_docs_for_published(
                        policy.key(row), target_user, actor, reason, seen_docs,
                        sync_attachments=sync_attachments, folder_id=row.library_folder_id,
                    )
                elif t_type == 'file_attachment':
                    _change_file_attachment_owner(
                        request,
                        str(entry.get('parent_type') or ''),
                        entry.get('parent_id'),
                        entry.get('attachment_id'),
                        target_user,
                    )
                    updated += 1
                elif t_type == 'invoice':
                    if not str(t_id or '').isdigit():
                        raise ValidationError('发票记录编号无效')
                    rec = InvoiceRecord.objects.select_related('document', 'document__folder').filter(
                        pk=int(t_id),
                        document__stage__in=('pending', 'partial', 'released'),
                    ).first()
                    if rec is None:
                        raise Http404('发票记录不存在')
                    doc = rec.document
                    _check_doc_access(request, doc)
                    if doc.pk not in seen_docs:
                        seen_docs.add(doc.pk)
                        _apply_doc_owner(doc, target_user, actor, reason, cascade=False, sync_published=True)
                        updated += 1
                        if sync_attachments and rec.kind == 'invoice':
                            inv_pks = list(doc.pages.filter(kind='invoice').values_list('pk', flat=True))
                            inv_targets = {f'rec:{pk}' for pk in inv_pks}
                            if doc.published:
                                inv_targets.add(doc.published)
                            synced_attachments += _cascade_linked_attachments_owner(
                                inv_targets, doc.folder_id, target_user, actor, reason, seen_docs,
                            )
                else:
                    raise ValidationError('不支持的修改对象类型')
        except _PasswordLocked as locked:
            if single:
                return locked.response
            failures.append({'id': str(t_id or ''), 'message': '目录或文件需要下载密码'})
        except (Http404, PermissionDenied, ValidationError, ValueError) as exc:
            msg = '；'.join(exc.messages) if isinstance(exc, ValidationError) else (str(exc) or '无权操作或对象不存在')
            if single:
                if isinstance(exc, Http404):
                    raise Http404(msg) from None
                if isinstance(exc, PermissionDenied):
                    raise PermissionDenied(msg) from None
                raise ValidationError(msg) from None
            failures.append({'id': str(t_id or ''), 'message': msg})

    owner_info = {'owner_id': target_user.pk, 'owner': target_user.username}
    attach_people([owner_info])
    return JsonResponse({
        'ok': True,
        'updated': updated,
        'synced_attachments': synced_attachments,
        'synced_children': synced_children,
        'skipped_children': skipped_children,
        'failed': len(failures),
        'failures': failures,
        'owner_id': target_user.pk,
        'owner': owner_info['owner'],
        'person': owner_info.get('person'),
    })


def _rule_info(rule):
    if not rule:
        return None
    return {
        'id': str(rule.pk),
        'name': rule.name,
        'separator': rule.separator,
        'allowed_extensions': list(rule.allowed_extensions or []),
        'fields': list(rule.fields or []),
    }


def _folder_info(folder):
    from .learning import trail
    return {
        'id': str(folder.pk),
        'name': folder.name,
        'library': folder.library,
        'path': ' / '.join(t['name'] for t in trail(folder)),
    }


def _serialize_linked_attachments(atts):
    return [{
        'id': a.pk,
        'doc_id': str(a.document_id),
        'filename': a.document.filename or a.document.original,
        'tag': str((a.fields or {}).get('tag') or '行程单'),
        'number': str((a.fields or {}).get('number') or ''),
        'matched_invoice_id': str((a.fields or {}).get('matched_invoice_id') or ''),
    } for a in atts]


def _resolve_correct_target(request, data):
    record_id = data.get('record_id')
    doc_id = data.get('doc_id')
    target_type = str(data.get('target_type') or '').strip()
    target_id = data.get('target_id')

    if record_id is not None and str(record_id).strip() != '':
        if not str(record_id).isdigit():
            raise ValidationError('发票记录编号无效')
        rec = InvoiceRecord.objects.select_related('document', 'document__folder').filter(
            pk=int(record_id),
            document__stage__in=('pending', 'partial', 'released'),
        ).first()
        if rec is None:
            raise Http404('发票记录不存在')
        _check_doc_access(request, rec.document)
        return ('attachment' if rec.kind == 'attachment' else 'ocr_invoice'), rec.document, rec, None

    if doc_id:
        try:
            uid = UUID(str(doc_id))
        except (ValueError, TypeError):
            raise ValidationError('发票文档标识无效') from None
        doc = InvoiceDocument.objects.select_related('folder').filter(
            pk=uid,
            stage__in=('pending', 'partial', 'released'),
        ).first()
        if doc is None:
            raise Http404('发票记录不存在')
        _check_doc_access(request, doc)
        first = doc.pages.order_by('page').first()
        if first is None:
            raise Http404('发票明细不存在')
        is_att = first.kind == 'attachment' and not doc.pages.filter(kind='invoice').exists()
        return ('attachment' if is_att else 'ocr_invoice'), doc, first, None

    if target_type in ('learning', 'resource') and target_id:
        if target_type == 'learning':
            try:
                uid = UUID(str(target_id))
            except (ValueError, TypeError):
                raise ValidationError('文件标识无效') from None
            item = _check_learning_access(request, uid)
            if item.kind != LearningItem.Kind.FILE:
                raise ValidationError('文件夹不支持修改发票信息')
            folder = item.parent
        else:
            item = _check_resource_access(request, str(target_id))
            folder = item.library_folder
        pub_key = policy.key(item)
        doc = InvoiceDocument.objects.select_related('folder').filter(
            published=pub_key,
            stage__in=('pending', 'partial', 'released'),
        ).first()
        if doc is not None:
            _check_doc_access(request, doc)
            first = doc.pages.order_by('page').first()
            is_att = bool(first and first.kind == 'attachment' and not doc.pages.filter(kind='invoice').exists())
            return ('attachment' if is_att else 'ocr_invoice'), doc, first, item
        if folder is None or policy.public(folder) is None:
            raise ValidationError('该文件未关联发票记录，且所在目录未启用发票规则')
        return 'manual_invoice', None, None, item

    raise ValidationError('缺少要编辑的发票对象标识')


def _infer_manual_fields(item, folder, rule, opts, snap):
    fname = item.name if isinstance(item, LearningItem) else (item.data.get('filename') or item.data.get('name') or item.slug)
    if snap:
        schema = snap.schema or (rule.fields if rule else [])
        raw_values = dict(snap.values or {})
    elif rule:
        schema, raw_values, _ = folder_export.parse_old(rule, fname)
    else:
        schema, raw_values = [], {}
    saved_inv = raw_values.get('__invoice__') if isinstance(raw_values.get('__invoice__'), dict) else {}
    rule_values = {k: str(v or '') for k, v in raw_values.items() if k != '__invoice__'}
    maps = policy.mapping(rule, opts) if rule else {}
    inv_fields = {k: '' for k in policy.LABELS}
    # Infer from rule values using folder mapping & aliases first.
    for f in (schema or []):
        k = f.get('key', '')
        val = str(rule_values.get(k, '') or '').strip()
        if not val:
            continue
        target = maps.get(k) or policy.ALIASES.get(f.get('label', ''))
        if target in inv_fields and not inv_fields[target]:
            inv_fields[target] = val
    # Saved explicit invoice fields take precedence (including fields not in rule).
    for k in policy.LABELS:
        val = str(saved_inv.get(k, '') or '').strip()
        if val:
            inv_fields[k] = val
    return fname, rule_values, inv_fields


def correct_load(request, data):
    _require_correct(request.user)
    try:
        mode, doc, active_rec, item = _resolve_correct_target(request, data or {})
    except _PasswordLocked as locked:
        return locked.response

    if mode == 'ocr_invoice':
        folder = doc.folder
        opts = policy.option(folder)
        rule = folder_rules.effective_folder_rule(folder)['rule']
        maps = policy.mapping(rule, opts) if rule else {}
        can_preview = policy.allowed(request.user, folder, 'invoice_original')
        pages = []
        inv_pks = []
        for r in doc.pages.order_by('page'):
            if r.kind == 'invoice':
                inv_pks.append(r.pk)
            pages.append({
                'id': r.pk,
                'page': r.page,
                'kind': r.kind,
                'state': r.state,
                'state_label': policy.STATES.get(r.state, r.state),
                'reason': r.reason,
                'fields': {k: str((r.fields or {}).get(k, '') or '') for k in policy.LABELS},
                'values': dict(r.values or {}),
                'amount': f'{r.amount:.2f}' if r.amount is not None else '',
                'booked': f'{r.booked:.2f}' if r.booked is not None else '',
                'effective': f'{r.effective:.2f}' if r.effective is not None else '',
                'checked': r.checked.isoformat() if r.checked else None,
                'is_verified': bool(r.checked),
                'can_reverify': r.kind == 'invoice' and r.state not in ('draft', 'pending', 'blocked', 'rejected', 'void', 'linked'),
                'preview_url': f'/downloads/invoices/page/{doc.pk}/?page={r.page}&preview=1' if can_preview else '',
            })
        targets = {f'rec:{pk}' for pk in inv_pks}
        if doc.published:
            targets.add(doc.published)
        atts = _linked_attachments_for(targets, folder_id=folder.pk)
        return JsonResponse({
            'mode': 'ocr_invoice',
            'doc_id': str(doc.pk),
            'active_page_id': active_rec.pk if active_rec else pages[0]['id'],
            'filename': doc.filename or doc.original,
            'original': doc.original,
            'stage': doc.stage,
            'published': bool(doc.published),
            'folder': _folder_info(folder),
            'rule': _rule_info(rule),
            'mapping': maps,
            'labels': policy.LABELS,
            'types': ocr.TYPES,
            'core_verify_fields': list(VERIFY_CORE_FIELDS),
            'can_preview': can_preview,
            'pages': pages,
            'linked_attachments': _serialize_linked_attachments(atts),
        })

    if mode == 'attachment':
        from .invoice_api import _folder_invoice_candidates
        folder = doc.folder
        opts = policy.option(folder)
        rule = folder_rules.effective_folder_rule(folder)['rule']
        maps = policy.mapping(rule, opts) if rule else {}
        can_preview = policy.allowed(request.user, folder, 'invoice_original')
        r = active_rec
        f = r.fields or {}
        return JsonResponse({
            'mode': 'attachment',
            'record_id': r.pk,
            'doc_id': str(doc.pk),
            'filename': doc.filename or doc.original,
            'original': doc.original,
            'stage': doc.stage,
            'published': bool(doc.published),
            'state': r.state,
            'state_label': policy.STATES.get(r.state, r.state),
            'folder': _folder_info(folder),
            'rule': _rule_info(rule),
            'mapping': maps,
            'labels': policy.LABELS,
            'amount': f'{r.amount:.2f}' if r.amount is not None else str(f.get('total') or ''),
            'date': str(f.get('date') or ''),
            'tag': str(f.get('tag') or ''),
            'number': str(f.get('number') or ''),
            'matched_invoice_id': str(f.get('matched_invoice_id') or ''),
            'matched_invoice_name': str(f.get('matched_invoice_name') or ''),
            'values': dict(r.values or {}),
            'folder_invoices': _folder_invoice_candidates(folder),
            'can_preview': can_preview,
            'preview_url': f'/downloads/invoices/page/{doc.pk}/?page={r.page}&preview=1' if can_preview else '',
        })

    # mode == 'manual_invoice'
    folder = item.parent if isinstance(item, LearningItem) else item.library_folder
    opts = policy.option(folder)
    rule = folder_rules.effective_folder_rule(folder)['rule']
    maps = policy.mapping(rule, opts) if rule else {}
    pub_key = policy.key(item)
    snap = UploadFieldSnapshot.objects.filter(identity=pub_key).first()
    fname, rule_values, inv_fields = _infer_manual_fields(item, folder, rule, opts, snap)
    atts = _linked_attachments_for({pub_key}, folder_id=folder.pk)
    return JsonResponse({
        'mode': 'manual_invoice',
        'target_type': 'learning' if isinstance(item, LearningItem) else 'resource',
        'target_id': str(item.pk) if isinstance(item, LearningItem) else item.slug,
        'filename': fname,
        'original': snap.filename if snap else fname,
        'folder': _folder_info(folder),
        'rule': _rule_info(rule),
        'mapping': maps,
        'labels': policy.LABELS,
        'types': ocr.TYPES,
        'fields': inv_fields,
        'values': rule_values,
        'linked_attachments': _serialize_linked_attachments(atts),
    })


def _used_names_excluding(folder, *, exclude_learning_id=None, exclude_resource_id=None, exclude_doc_id=None):
    if folder.library == 'learning':
        qs = LearningItem.active().filter(parent=folder)
        if exclude_learning_id is not None:
            qs = qs.exclude(pk=exclude_learning_id)
        used = set(qs.values_list('name_key', flat=True))
    else:
        qs = Resource.active().filter(library_folder=folder)
        if exclude_resource_id is not None:
            qs = qs.exclude(pk=exclude_resource_id)
        used = {str((r.data or {}).get('filename') or (r.data or {}).get('name') or '').casefold() for r in qs}
    docs = InvoiceDocument.objects.filter(folder=folder, stage__in=('pending', 'partial', 'released'))
    if exclude_doc_id is not None:
        docs = docs.exclude(pk=exclude_doc_id)
    for fname in docs.values_list('filename', flat=True):
        if fname:
            used.add(fname.casefold())
    return used


def _rename_published_item(pub_key, new_name, rule=None, *, new_values=None, original_name=''):
    if not pub_key or not new_name:
        return None
    prefix, ident = pub_key.split(':', 1)
    if prefix == 'file':
        item = LearningItem.objects.select_for_update().filter(pk=ident, trashed_at__isnull=True).first()
        if item is not None and item.name != new_name:
            item.name = new_name
            item.name_key = new_name.casefold()
            item.name_sort_key = learning_name_sort_key(new_name)
            item.save(update_fields=['name', 'name_key', 'name_sort_key', 'updated_at'])
    elif prefix == 'res':
        row = Resource.objects.select_for_update().filter(slug=ident, trashed_at__isnull=True).first()
        if row is not None:
            stem, _, _ = folder_rules.split_filename_extension(new_name, rule.allowed_extensions if rule else None)
            data = dict(row.data or {})
            data['name'] = stem[:100]
            data['filename'] = new_name
            row.data = data
            row.save(update_fields=['data', 'updated_at'])
            sub = UploadSubmission.objects.select_for_update().filter(resource=row).first()
            if sub is not None:
                sub.filename = new_name
                sub.title = stem[:100]
                sub.save(update_fields=['filename', 'title'])
    if new_values is not None and rule is not None:
        snap = UploadFieldSnapshot.objects.filter(identity=pub_key).first()
        if snap is not None:
            snap.schema = rule.fields
            snap.values = new_values
            if original_name and not snap.filename:
                snap.filename = original_name[:180]
            snap.save(update_fields=['schema', 'values', 'filename'])


def _sync_linked_attachments_info(atts, folder, rule, opts, parent_fields, parent_values, parent_filename, actor, reason):
    maps = policy.mapping(rule, opts) if rule else {}
    updated = []
    for att in atts:
        att_doc = InvoiceDocument.objects.select_for_update().get(pk=att.document_id)
        att_rec = InvoiceRecord.objects.select_for_update().get(pk=att.pk)
        old_fields = dict(att_rec.fields or {})
        old_values = dict(att_rec.values or {})
        old_name = att_doc.filename or att_doc.original
        new_fields = dict(old_fields)
        new_number = str(parent_fields.get('number') or '')
        new_fields['number'] = new_number
        new_fields['matched_invoice_name'] = parent_filename
        new_values = dict(old_values)
        if rule:
            for f in rule.fields:
                fk = f['key']
                target = maps.get(fk, 'common')
                val = ''
                if target not in ('common', 'page') and parent_fields.get(target):
                    val = str(parent_fields[target])
                elif parent_values.get(fk):
                    val = str(parent_values[fk])
                if val:
                    new_values[fk] = folder_rules.validate_field_value(f, val, rule.separator)
        tag = folder_rules.clean_attachment_tag(new_fields.get('tag') or opts.get('attachment_tag'), rule) or '行程单'
        new_fields['tag'] = tag
        new_name = old_name
        if rule:
            excl_l = att_doc.published.split(':', 1)[1] if att_doc.published.startswith('file:') else None
            excl_r = None
            if att_doc.published.startswith('res:'):
                r_obj = Resource.active().filter(slug=att_doc.published.split(':', 1)[1]).first()
                excl_r = r_obj.pk if r_obj else None
            used = _used_names_excluding(
                folder,
                exclude_learning_id=excl_l,
                exclude_resource_id=excl_r,
                exclude_doc_id=att_doc.pk,
            )
            new_name = folder_rules.allocate_attachment_filename(rule, old_name, new_values, used, tag=tag)
        changes = []
        if str(old_fields.get('number') or '') != new_number:
            changes.append({'field': 'number', 'label': '关联发票号码', 'before': str(old_fields.get('number') or ''), 'after': new_number})
        if str(old_fields.get('matched_invoice_name') or '') != parent_filename:
            changes.append({'field': 'matched_invoice_name', 'label': '关联主发票文件', 'before': str(old_fields.get('matched_invoice_name') or ''), 'after': parent_filename})
        if old_name != new_name:
            changes.append({'field': 'filename', 'label': '附件文件名', 'before': old_name, 'after': new_name})
        if not changes:
            continue
        att_rec.fields = new_fields
        att_rec.values = new_values
        att_rec.name = new_name
        att_rec.reason = (f'关联发票：{new_number}（{parent_filename}）' if new_number else f'关联文件：{parent_filename}')[:190]
        att_rec.save(update_fields=['fields', 'values', 'name', 'reason'])
        att_doc.filename = new_name
        att_doc.save(update_fields=['filename'])
        if att_doc.published:
            _rename_published_item(att_doc.published, new_name, rule, new_values=new_values, original_name=att_doc.original)
        note = '随主发票修改同步更新关联附件' + (f'（原因：{reason}）' if reason else '')
        InvoiceEvent.objects.create(
            record=att_rec,
            actor=actor,
            state=att_rec.state,
            note=note[:245],
            details={'action': 'correct', 'cascade': True, 'reason': reason, 'changes': changes},
        )
        AuditEvent.objects.create(actor=actor, action='invoice.attachment.sync', target=str(att_doc.pk))
        updated.append({'id': att_rec.pk, 'filename': new_name})
    return updated


def _clean_optional_invoice_fields(raw):
    if not isinstance(raw, dict):
        return {}
    cleaned = {}
    for k in policy.LABELS:
        val = ocr.normalize(raw.get(k, ''))[:160]
        if not val:
            continue
        if k == 'type':
            policy.require(val in ocr.TYPES, '请选择支持的票种')
        elif k == 'date':
            digits = re.sub(r'[-./年月日]', '', val)
            try:
                datetime.strptime(digits, '%Y%m%d')
                policy.require(len(digits) == 8, '开票日期格式应为 YYYYMMDD')
            except ValueError:
                raise ValidationError('开票日期格式应为 YYYYMMDD') from None
            val = digits
        elif k in ('total', 'tax', 'net'):
            v = val.replace(',', '').replace('¥', '').replace('￥', '')
            policy.require(re.fullmatch(r'-?[0-9]{1,15}(?:\.[0-9]{1,2})?', v), '请核对' + policy.LABELS[k])
            val = format(Decimal(v), '.2f')
        cleaned[k] = val
    if cleaned.get('total') and cleaned.get('tax') and cleaned.get('net'):
        policy.require(
            Decimal(cleaned['total']) == Decimal(cleaned['tax']) + Decimal(cleaned['net']),
            '价税合计与税额、不含税金额不一致',
        )
    return cleaned


def _save_ocr_invoice(request, data, reason):
    actor = request.user
    doc_id = data.get('doc_id')
    raw_pages = data.get('pages')
    sync_attachments = bool(data.get('sync_attachments', True))
    reverify = bool(data.get('reverify', False))
    policy.require(isinstance(raw_pages, list) and len(raw_pages) > 0, '请提交要保存的发票页面数据')

    verify_pks = []
    synced_atts = []
    renamed_to = ''
    changed_total = 0

    with transaction.atomic():
        # Serialize duplicate checks identically to invoice_jobs.submit().
        mutex, _ = SiteSettings.objects.get_or_create(key='invoice_claims')
        SiteSettings.objects.filter(pk=mutex.pk).update(data={})
        try:
            uid = UUID(str(doc_id))
        except (ValueError, TypeError):
            raise ValidationError('发票文档标识无效') from None
        doc = InvoiceDocument.objects.select_for_update().select_related('folder').filter(
            pk=uid, stage__in=('pending', 'partial', 'released'),
        ).first()
        if doc is None:
            raise Http404('发票记录不存在')
        folder = _check_doc_access(request, doc)
        opts = policy.option(folder)
        rule = folder_rules.effective_folder_rule(folder)['rule']
        maps = policy.mapping(rule, opts) if rule else {}

        all_pages = list(doc.pages.select_for_update().order_by('page'))
        by_pk = {r.pk: r for r in all_pages}
        edits_by_pk = {}
        for item in raw_pages:
            policy.require(isinstance(item, dict) and str(item.get('id') or '').isdigit(), '页面数据格式无效')
            rpk = int(item['id'])
            policy.require(rpk in by_pk, '包含不属于该文件的页面记录')
            edits_by_pk[rpk] = item

        # Validate all edited pages and prepare new state before mutating/renaming.
        prepared = {}
        sibling_identities = {}
        for r in all_pages:
            if r.kind != 'invoice':
                continue
            if r.pk in edits_by_pk:
                form = edits_by_pk[r.pk]
                new_fields = jobs.clean_invoice(form.get('fields'))
                new_ident = (new_fields['code'] + '/' + new_fields['number']
                             if len(new_fields['number']) == 8 else new_fields['number'])
                new_amount = Decimal(new_fields['total'])
                submitted_vals = form.get('values') if isinstance(form.get('values'), dict) else {}
                new_values = dict(r.values or {})
                if rule:
                    new_values = {}
                    for f in rule.fields:
                        fk = f['key']
                        mapped_key = maps.get(fk, 'common')
                        if mapped_key in policy.LABELS:
                            raw_val = new_fields.get(mapped_key, '') or submitted_vals.get(fk, '')
                        else:
                            raw_val = submitted_vals.get(fk, (r.values or {}).get(fk, ''))
                        new_values[fk] = folder_rules.validate_field_value(f, raw_val, rule.separator)
                # Intra-document collision check
                if new_ident in sibling_identities:
                    raise ValidationError(f'同文档第 {sibling_identities[new_ident]} 页与第 {r.page} 页的发票号码冲突（{new_fields["number"]}）')
                sibling_identities[new_ident] = r.page
                # Duplicate check against other active valid invoices in scope
                dup_qs = InvoiceRecord.objects.select_related('document', 'document__folder').filter(
                    identity=new_ident,
                    document__stage__in=('pending', 'partial', 'released'),
                ).exclude(pk=r.pk).exclude(document_id=doc.pk).exclude(
                    state__in=('rejected', 'blocked', 'linked', 'duplicate', 'draft')
                )
                if opts.get('scope') != 'site':
                    dup_qs = dup_qs.filter(document__folder_id=folder.pk)
                conflict = dup_qs.order_by('pk').first()
                if conflict is not None:
                    cname = conflict.document.filename or conflict.document.original
                    cfolder = conflict.document.folder.name
                    raise ValidationError(
                        f'发票号码 {new_fields["number"]} 与已有有效发票重复（文件「{cname}」第 {conflict.page} 页，目录「{cfolder}」），已拦截保存'
                    )
                prepared[r.pk] = (new_fields, new_ident, new_amount, new_values)
            else:
                if r.identity:
                    if r.identity in sibling_identities:
                        raise ValidationError(f'同文档第 {sibling_identities[r.identity]} 页与第 {r.page} 页的发票号码冲突')
                    sibling_identities[r.identity] = r.page

        # Recompute filename(s) per folder naming rule.
        old_doc_name = doc.filename or doc.original
        excl_l = doc.published.split(':', 1)[1] if doc.published.startswith('file:') else None
        excl_r = None
        if doc.published.startswith('res:'):
            r_obj = Resource.active().filter(slug=doc.published.split(':', 1)[1]).first()
            excl_r = r_obj.pk if r_obj else None
        used_keys = _used_names_excluding(
            folder,
            exclude_learning_id=excl_l,
            exclude_resource_id=excl_r,
            exclude_doc_id=doc.pk,
        )
        preserved = ''
        if rule and len(all_pages) == 1:
            cur_stem, _, _ = folder_rules.split_filename_extension(old_doc_name, rule.allowed_extensions)
            _, preserved = folder_rules.extract_auto_timestamp_suffix(cur_stem, rule)

        page_names = []
        common = {}
        doc_total = Decimal(0)
        for r in all_pages:
            if r.kind != 'invoice':
                continue
            nf, _, na, nv = prepared.get(r.pk, (r.fields, r.identity, r.amount or Decimal(0), r.values))
            doc_total += na
            if rule:
                for f in rule.fields:
                    fk = f['key']
                    if maps.get(fk) == 'common':
                        common.setdefault(f['label'], set()).add(nv.get(fk, ''))
                if len(all_pages) == 1:
                    pname = folder_rules.allocate_unique_rule_filename(
                        rule, old_doc_name, nv, used_keys, preserved_suffix=preserved,
                    )
                else:
                    pname = folder_rules.allocate_unique_rule_filename(rule, old_doc_name, nv, used_keys)
                    used_keys.add(pname.casefold())
            else:
                pname = r.name or old_doc_name
            page_names.append((r.pk, pname))

        if len(all_pages) == 1 and page_names:
            new_doc_name = page_names[0][1]
        elif len(all_pages) > 1 and page_names:
            vals = {k: next(iter(v)) if len(v) == 1 else '多项' for k, v in common.items()}
            vals.update({
                '公共字段': '_'.join(v for v in vals.values() if v) or '发票',
                '张数': str(len(page_names)),
                '合计': f'{doc_total:.2f}',
            })
            stem = re.sub(r'\{([^{}]+)\}', lambda m: vals.get(m[1], ''), opts['template']).strip(' _.')
            suffix = Path(old_doc_name).suffix.lower() or Path(doc.original).suffix.lower()
            candidate = (stem[:150] + suffix) if stem else old_doc_name
            if candidate.casefold() in used_keys:
                candidate = folder_rules.next_timestamp_collision_name(rule, candidate, used_keys)
            new_doc_name = candidate
        else:
            new_doc_name = old_doc_name

        # Apply edits per page and record detailed InvoiceEvent diffs.
        page_name_map = dict(page_names)
        primary_page_data = None
        for r in all_pages:
            if r.pk not in prepared:
                continue
            new_fields, new_ident, new_amount, new_values = prepared[r.pk]
            old_fields = dict(r.fields or {})
            old_values = dict(r.values or {})
            old_amount = r.amount
            old_checked = r.checked
            old_state = r.state
            old_rname = r.name

            changes = []
            for k, label in policy.LABELS.items():
                ov = str(old_fields.get(k, '') or '')
                nv = str(new_fields.get(k, '') or '')
                if ov != nv:
                    before_disp = ocr.TYPES.get(ov, ov) if k == 'type' else ov
                    after_disp = ocr.TYPES.get(nv, nv) if k == 'type' else nv
                    changes.append({'field': k, 'label': label, 'before': before_disp, 'after': after_disp})
            if rule:
                for f in rule.fields:
                    fk = f['key']
                    if maps.get(fk) in policy.LABELS:
                        continue
                    ov = str(old_values.get(fk, '') or '')
                    nv = str(new_values.get(fk, '') or '')
                    if ov != nv:
                        changes.append({'field': f'rule:{fk}', 'label': f['label'], 'before': ov, 'after': nv})
            if old_doc_name != new_doc_name:
                changes.append({'field': 'filename', 'label': '文件名', 'before': old_doc_name, 'after': new_doc_name})

            core_changed = any(
                str(old_fields.get(k, '') or '') != str(new_fields.get(k, '') or '')
                for k in VERIFY_CORE_FIELDS
            )
            cleared_verify = False
            if core_changed and old_checked is not None:
                r.checked = None
                r.due = None
                cleared_verify = True
                changes.append({'field': 'checked', 'label': '验真状态', 'before': '已验真', 'after': '已清空（待重新验真）'})

            r.fields = new_fields
            r.values = new_values
            r.identity = new_ident
            r.amount = new_amount
            r.name = page_name_map.get(r.pk, old_rname)
            if r.booked is not None or r.state == 'accepted':
                r.booked = new_amount
            if r.state == 'accepted':
                r.effective = new_amount
                if cleared_verify and r.reason == '核验通过':
                    r.reason = '已修改票面信息，待重新验真'
            elif r.state in ('mismatch', 'missing', 'failed') and changes:
                r.state = 'review'
                r.reason = '已修改票面信息，待复核或重新验真'
                changes.append({'field': 'state', 'label': '处理状态', 'before': policy.STATES.get(old_state, old_state), 'after': policy.STATES['review']})
            elif r.state == 'duplicate' and (r.duplicate_id or changes):
                r.duplicate = None
                r.state = 'review'
                r.reason = '已修改票号解除撞号，待复核或重新验真'
                changes.append({'field': 'state', 'label': '处理状态', 'before': policy.STATES.get(old_state, old_state), 'after': policy.STATES['review']})
            if old_amount != new_amount:
                pass  # Already captured under 'total' (价税合计)

            r.save()
            if primary_page_data is None:
                primary_page_data = (new_fields, new_values)
            if changes or reason:
                changed_total += len(changes)
                note = f'修改发票信息（{len(changes)} 项）' if changes else '修改发票信息'
                if reason:
                    note += f' · 原因：{reason}'
                InvoiceEvent.objects.create(
                    record=r,
                    actor=actor,
                    state=r.state,
                    note=note[:245],
                    details={'action': 'correct', 'reason': reason, 'changes': changes},
                )
            if reverify and r.state not in ('draft', 'pending', 'blocked', 'rejected', 'void', 'linked'):
                verify_pks.append(r.pk)

        if new_doc_name != old_doc_name:
            doc.filename = new_doc_name
            doc.save(update_fields=['filename'])
            if doc.published:
                _rename_published_item(
                    doc.published,
                    new_doc_name,
                    rule,
                    new_values=primary_page_data[1] if (len(all_pages) == 1 and primary_page_data) else None,
                    original_name=doc.original,
                )
        renamed_to = doc.filename

        if sync_attachments and primary_page_data is not None:
            inv_pks = [r.pk for r in all_pages if r.kind == 'invoice']
            att_targets = {f'rec:{pk}' for pk in inv_pks}
            if doc.published:
                att_targets.add(doc.published)
            atts = _linked_attachments_for(att_targets, folder_id=folder.pk)
            if atts:
                synced_atts = _sync_linked_attachments_info(
                    atts, folder, rule, opts, primary_page_data[0], primary_page_data[1], renamed_to, actor, reason,
                )

        AuditEvent.objects.create(actor=actor, action='invoice.correct', target=str(doc.pk))

    # Run optional immediate re-verification outside the database transaction.
    verify_results = []
    verify_warning = ''
    if reverify and verify_pks:
        for rpk in verify_pks:
            try:
                updated_rec = jobs.verify_now(actor, rpk, skip_original_check=True)
                verify_results.append({
                    'id': updated_rec.pk,
                    'page': updated_rec.page,
                    'state': updated_rec.state,
                    'state_label': policy.STATES.get(updated_rec.state, updated_rec.state),
                    'reason': updated_rec.reason,
                    'checked': updated_rec.checked.isoformat() if updated_rec.checked else None,
                })
                AuditEvent.objects.create(actor=actor, action='invoice.verify', target=str(updated_rec.pk))
            except ocr.Unavailable as exc:
                verify_warning = str(exc)
                verify_results.append({'id': rpk, 'error': str(exc)})
            except ValidationError as exc:
                err_msg = '；'.join(exc.messages)
                verify_warning = err_msg
                verify_results.append({'id': rpk, 'error': err_msg})

    return JsonResponse({
        'ok': True,
        'mode': 'ocr_invoice',
        'doc_id': str(doc_id),
        'filename': renamed_to,
        'changed': changed_total,
        'synced_attachments': synced_atts,
        'verify_results': verify_results,
        'verify_warning': verify_warning,
    })


def _save_manual_invoice(request, data, reason):
    actor = request.user
    target_type = str(data.get('target_type') or '').strip()
    target_id = data.get('target_id')
    sync_attachments = bool(data.get('sync_attachments', True))
    raw_fields = data.get('fields') if isinstance(data.get('fields'), dict) else {}
    raw_values = data.get('values') if isinstance(data.get('values'), dict) else {}
    clean_inv = _clean_optional_invoice_fields(raw_fields)

    with transaction.atomic():
        if target_type == 'learning':
            item = _check_learning_access(request, UUID(str(target_id)), lock=True)
            policy.require(item.kind == LearningItem.Kind.FILE, '文件夹不支持修改发票信息')
            folder = item.parent
            old_name = item.name
        elif target_type == 'resource':
            item = _check_resource_access(request, str(target_id), lock=True)
            folder = item.library_folder
            old_name = (item.data or {}).get('filename') or (item.data or {}).get('name') or item.slug
        else:
            raise ValidationError('文件类型无效')

        policy.require(folder is not None and policy.public(folder) is not None, '所在目录未启用发票规则')
        pub_key = policy.key(item)
        policy.require(
            not InvoiceDocument.objects.filter(published=pub_key).exclude(stage='trashed').exists(),
            '该文件已关联 OCR 发票记录，请刷新后重试',
        )
        opts = policy.option(folder)
        rule = folder_rules.effective_folder_rule(folder)['rule']
        maps = policy.mapping(rule, opts) if rule else {}
        snap = UploadFieldSnapshot.objects.select_for_update().filter(identity=pub_key).first()

        clean_values = {}
        if rule:
            for f in rule.fields:
                fk = f['key']
                mapped_key = maps.get(fk, 'common')
                if mapped_key in policy.LABELS and clean_inv.get(mapped_key):
                    raw_v = clean_inv[mapped_key]
                else:
                    raw_v = raw_values.get(fk, '')
                clean_values[fk] = folder_rules.validate_field_value(f, raw_v, rule.separator)
                # Also backfill clean_inv from rule values if user entered via rule field
                if mapped_key in policy.LABELS and clean_values[fk] and not clean_inv.get(mapped_key):
                    clean_inv[mapped_key] = clean_values[fk]
            clean_inv = _clean_optional_invoice_fields(clean_inv)
            cur_stem, _, _ = folder_rules.split_filename_extension(old_name, rule.allowed_extensions)
            _, preserved = folder_rules.extract_auto_timestamp_suffix(cur_stem, rule)
            used_keys = _used_names_excluding(
                folder,
                exclude_learning_id=item.pk if isinstance(item, LearningItem) else None,
                exclude_resource_id=item.pk if isinstance(item, Resource) else None,
            )
            new_name = folder_rules.allocate_unique_rule_filename(
                rule, old_name, clean_values, used_keys, preserved_suffix=preserved,
            )
        else:
            new_name = old_name

        if new_name != old_name:
            _rename_published_item(pub_key, new_name, rule)

        stored_values = {**clean_values, '__invoice__': clean_inv}
        orig_filename = (snap.filename if snap and snap.filename else old_name)[:180]
        UploadFieldSnapshot.objects.update_or_create(
            identity=pub_key,
            defaults={
                'filename': orig_filename,
                'schema': rule.fields if rule else (snap.schema if snap else []),
                'values': stored_values,
            },
        )

        synced_atts = []
        if sync_attachments:
            atts = _linked_attachments_for({pub_key}, folder_id=folder.pk)
            if atts:
                synced_atts = _sync_linked_attachments_info(
                    atts, folder, rule, opts, clean_inv, clean_values, new_name, actor, reason,
                )

        AuditEvent.objects.create(actor=actor, action='invoice.correct', target=pub_key[:100])

    return JsonResponse({
        'ok': True,
        'mode': 'manual_invoice',
        'filename': new_name,
        'fields': clean_inv,
        'values': clean_values,
        'synced_attachments': synced_atts,
    })


def _save_attachment(request, data, reason):
    from .invoice_api import _folder_invoice_candidates
    actor = request.user
    record_id = data.get('record_id')
    policy.require(str(record_id or '').isdigit(), '附件记录编号无效')
    raw_amount = str(data.get('amount') if data.get('amount') is not None else '').strip()
    raw_date = str(data.get('date') if data.get('date') is not None else '').strip()
    raw_tag = str(data.get('tag') if data.get('tag') is not None else '').strip()
    matched_id = str(data.get('matched_invoice_id') or '').strip()
    raw_values = data.get('values') if isinstance(data.get('values'), dict) else {}

    amt_dec = None
    if raw_amount:
        v = raw_amount.replace(',', '').replace('¥', '').replace('￥', '')
        policy.require(re.fullmatch(r'-?[0-9]{1,15}(?:\.[0-9]{1,2})?', v), '请核对识别金额')
        amt_dec = Decimal(v).quantize(Decimal('0.01'))

    clean_date = ''
    if raw_date:
        digits = re.sub(r'[-./年月日]', '', raw_date)
        try:
            datetime.strptime(digits, '%Y%m%d')
            policy.require(len(digits) == 8, '识别日期格式应为 YYYYMMDD')
        except ValueError:
            raise ValidationError('识别日期格式应为 YYYYMMDD') from None
        clean_date = digits

    with transaction.atomic():
        rec = InvoiceRecord.objects.select_for_update().select_related('document', 'document__folder').filter(
            pk=int(record_id),
            kind='attachment',
            document__stage__in=('pending', 'partial', 'released'),
        ).first()
        if rec is None:
            raise Http404('附件记录不存在')
        doc = InvoiceDocument.objects.select_for_update().select_related('folder').get(pk=rec.document_id)
        folder = _check_doc_access(request, doc)
        opts = policy.option(folder)
        rule = folder_rules.effective_folder_rule(folder)['rule']

        matched_number = ''
        matched_name = ''
        if matched_id:
            candidates = _folder_invoice_candidates(folder)
            hit = next((c for c in candidates if c['id'] == matched_id), None)
            policy.require(hit is not None, '所选关联主发票不在当前目录或已不可用')
            matched_number = str(hit.get('number') or '')
            matched_name = str(hit.get('filename') or '')

        clean_tag = folder_rules.clean_attachment_tag(raw_tag, rule) or folder_rules.clean_attachment_tag(opts.get('attachment_tag'), rule) or '行程单'
        old_fields = dict(rec.fields or {})
        old_values = dict(rec.values or {})
        old_name = doc.filename or doc.original

        clean_values = {}
        if rule:
            for f in rule.fields:
                fk = f['key']
                raw_v = raw_values.get(fk, old_values.get(fk, ''))
                clean_values[fk] = folder_rules.validate_field_value(f, raw_v, rule.separator)
            excl_l = doc.published.split(':', 1)[1] if doc.published.startswith('file:') else None
            excl_r = None
            if doc.published.startswith('res:'):
                r_obj = Resource.active().filter(slug=doc.published.split(':', 1)[1]).first()
                excl_r = r_obj.pk if r_obj else None
            used_keys = _used_names_excluding(
                folder,
                exclude_learning_id=excl_l,
                exclude_resource_id=excl_r,
                exclude_doc_id=doc.pk,
            )
            new_name = folder_rules.allocate_attachment_filename(rule, old_name, clean_values, used_keys, tag=clean_tag)
        else:
            new_name = old_name

        new_fields = {
            **old_fields,
            'number': matched_number,
            'date': clean_date,
            'total': f'{amt_dec:.2f}' if amt_dec is not None else '',
            'matched_invoice_id': matched_id,
            'matched_invoice_name': matched_name,
            'tag': clean_tag,
        }

        changes = []
        old_amt_str = f'{rec.amount:.2f}' if rec.amount is not None else str(old_fields.get('total') or '')
        new_amt_str = new_fields['total']
        if old_amt_str != new_amt_str:
            changes.append({'field': 'amount', 'label': '识别金额', 'before': old_amt_str, 'after': new_amt_str})
        if str(old_fields.get('date') or '') != clean_date:
            changes.append({'field': 'date', 'label': '识别日期', 'before': str(old_fields.get('date') or ''), 'after': clean_date})
        if str(old_fields.get('tag') or '') != clean_tag:
            changes.append({'field': 'tag', 'label': '附件后缀标签', 'before': str(old_fields.get('tag') or ''), 'after': clean_tag})
        if str(old_fields.get('matched_invoice_id') or '') != matched_id:
            before_inv = str(old_fields.get('matched_invoice_name') or old_fields.get('number') or '未关联')
            after_inv = matched_name or matched_number or '未关联'
            changes.append({'field': 'matched_invoice', 'label': '关联主发票', 'before': before_inv, 'after': after_inv})
        if str(old_fields.get('number') or '') != matched_number:
            changes.append({'field': 'number', 'label': '关联发票号码', 'before': str(old_fields.get('number') or ''), 'after': matched_number})
        if rule:
            for f in rule.fields:
                fk = f['key']
                ov = str(old_values.get(fk, '') or '')
                nv = str(clean_values.get(fk, '') or '')
                if ov != nv:
                    changes.append({'field': f'rule:{fk}', 'label': f['label'], 'before': ov, 'after': nv})
        if old_name != new_name:
            changes.append({'field': 'filename', 'label': '附件文件名', 'before': old_name, 'after': new_name})

        rec.fields = new_fields
        rec.values = clean_values
        rec.amount = amt_dec
        rec.name = new_name
        rec.reason = (
            f'关联发票：{matched_number}（{matched_name}）' if matched_number
            else (f'关联文件：{matched_name}' if matched_name else '独立附件')
        )[:190]
        rec.save(update_fields=['fields', 'values', 'amount', 'name', 'reason'])

        doc.filename = new_name
        doc.save(update_fields=['filename'])
        if doc.published:
            _rename_published_item(doc.published, new_name, rule, new_values=clean_values, original_name=doc.original)

        if changes or reason:
            note = f'修改附件信息（{len(changes)} 项）' if changes else '修改附件信息'
            if reason:
                note += f' · 原因：{reason}'
            InvoiceEvent.objects.create(
                record=rec,
                actor=actor,
                state=rec.state,
                note=note[:245],
                details={'action': 'correct', 'reason': reason, 'changes': changes},
            )
        AuditEvent.objects.create(actor=actor, action='invoice.correct', target=str(doc.pk))

    return JsonResponse({
        'ok': True,
        'mode': 'attachment',
        'record_id': rec.pk,
        'filename': new_name,
        'changed': len(changes),
    })


def correct_save(request, data):
    _require_correct(request.user)
    if not isinstance(data, dict):
        raise ValidationError('提交数据格式无效')
    mode = str(data.get('mode') or '').strip()
    reason = _clean_reason(data.get('reason', ''))
    try:
        if mode == 'ocr_invoice':
            return _save_ocr_invoice(request, data, reason)
        if mode == 'manual_invoice':
            return _save_manual_invoice(request, data, reason)
        if mode == 'attachment':
            return _save_attachment(request, data, reason)
    except _PasswordLocked as locked:
        return locked.response
    except IntegrityError:
        raise ValidationError('目标目录已存在同名文件，请重试') from None
    raise ValidationError('不支持的发票编辑模式')


def enrich_invoice_flags(items, user, *, resource_key=None, invoice_policy=None):
    """Attach owner-change and invoice-correction metadata to directory listing items in bulk."""
    if not items or not user or not user.is_authenticated:
        return
    allowed = can(user, 'invoice_correct')
    if not allowed:
        for item in items:
            item['can_change_owner'] = False
            item['can_edit_invoice'] = False
        return
    key_map = {}
    for item in items:
        item['can_change_owner'] = True
        item['can_edit_invoice'] = False
        item['has_invoice_doc'] = False
        if item.get('kind') == 'folder':
            continue
        ident = ('res:' + item[resource_key]) if resource_key and item.get(resource_key) else ('file:' + str(item['id']))
        key_map[ident] = item
    if not key_map:
        return
    docs = list(
        InvoiceDocument.objects.filter(
            published__in=key_map.keys(),
            stage__in=('pending', 'partial', 'released'),
        ).values('pk', 'published')
    )
    doc_by_pub = {d['published']: d['pk'] for d in docs}
    rec_by_doc = {}
    if doc_by_pub:
        for doc_id, rpk, kind in InvoiceRecord.objects.filter(
            document_id__in=doc_by_pub.values()
        ).order_by('page').values_list('document_id', 'pk', 'kind'):
            rec_by_doc.setdefault(doc_id, (rpk, kind))
    has_policy = bool(invoice_policy)
    for ident, item in key_map.items():
        doc_id = doc_by_pub.get(ident)
        if doc_id is not None:
            rpk, kind = rec_by_doc.get(doc_id, (None, 'invoice'))
            item['has_invoice_doc'] = True
            item['invoice_doc_id'] = str(doc_id)
            item['invoice_record_id'] = rpk
            item['invoice_kind'] = kind
            item['can_edit_invoice'] = True
        elif has_policy:
            item['can_edit_invoice'] = True
