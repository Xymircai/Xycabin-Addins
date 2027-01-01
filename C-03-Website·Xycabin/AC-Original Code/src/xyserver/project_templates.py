"""Shared and private mind-map templates, reference bundles and purge review."""
from contextlib import contextmanager
from copy import deepcopy
from pathlib import Path
from uuid import UUID, uuid4

from django.conf import settings
from django.core.exceptions import PermissionDenied, ValidationError, RequestDataTooBig
from django.db import transaction
from django.db.models import F, Max, Q
from django.db.models.signals import post_delete
from django.dispatch import receiver
from django.http import JsonResponse
from django.utils import timezone

from . import project_graph as graph, project_store as store
from .models import AuditEvent, Category, ProjectFile, ProjectMap, ProjectTemplate, ProjectTemplateFile, User
from .services import read_json, throttle_key
from .views import endpoint

MAX_TEMPLATE_FILES_BYTES = 100 * 1024 * 1024  # 100 MiB per template
MODES = ('shared_edit', 'shared_locked', 'private')
MODE_LABELS = {
    ProjectTemplate.Mode.SHARED_EDIT: '可编辑共享',
    ProjectTemplate.Mode.SHARED_LOCKED: '只读共享',
    ProjectTemplate.Mode.PRIVATE: '隐私',
}


def error(message, status=400):
    return JsonResponse({'message': message}, status=status)


def payload(request):
    if request.content_type != 'application/json':
        raise ValidationError('请使用 JSON 请求。')
    try:
        return read_json(request)
    except (RecursionError, RequestDataTooBig):
        raise ValidationError('请求过大或结构过深，请拆分模板。') from None


def available(request):
    if not request.user.can_use_projects or not Category.objects.filter(slug='tools', visible=True).exists():
        raise PermissionDenied


def limited(request, scope, count, seconds=60):
    return not throttle_key('project-templates/' + scope + '/' + str(request.user.pk), count, seconds)


def location(template_id, file_id):
    root = (settings.RUNTIME_ROOT / 'project-template-files').resolve()
    path = (root / UUID(str(template_id)).hex / UUID(str(file_id)).hex).resolve()
    if not path.is_relative_to(root):
        raise ValidationError('模板附件存储路径无效')
    return path


@receiver(post_delete, sender=ProjectTemplateFile)
def discard_file(sender, instance, **kwargs):
    path = location(instance.template_id, instance.pk)

    def cleanup():
        path.unlink(missing_ok=True)
        try:
            path.parent.rmdir()
        except OSError:
            pass

    transaction.on_commit(cleanup, robust=True)


@contextmanager
def atomic_files():
    created = []
    try:
        with transaction.atomic():
            yield created
    except Exception:
        for path in created:
            path.unlink(missing_ok=True)
        raise


def is_owner(row, user):
    return bool(row.owner_id and user.is_authenticated and row.owner_id == user.pk)


def can_edit(row, user):
    """Content update / rename / description / attachment bundle permission."""
    if user.is_superuser:
        return True
    if row.mode == ProjectTemplate.Mode.SHARED_EDIT:
        return True
    return is_owner(row, user)


def can_edit_mode(row, user):
    return bool(user.is_superuser or is_owner(row, user))


def can_trash(row, user):
    return can_edit(row, user)


def can_view(row, user):
    if row.trashed_at is not None:
        return can_view_recycle(row, user)
    if row.mode in (ProjectTemplate.Mode.SHARED_EDIT, ProjectTemplate.Mode.SHARED_LOCKED):
        return True
    return can_edit_mode(row, user)


def can_view_recycle(row, user):
    return bool(user.is_superuser or can_trash(row, user))


def _username(user_or_id_row, field):
    obj = getattr(user_or_id_row, field, None)
    return obj.username if obj is not None else ''


def serialize(row, user, *, full=False):
    out = {
        'id': str(row.pk),
        'title': row.title,
        'description': row.description or '',
        'mode': row.mode,
        'mode_label': MODE_LABELS.get(row.mode, row.mode),
        'builtin': bool(row.builtin),
        'attachment_count': row.attachment_count,
        'owner_id': row.owner_id,
        'owner': _username(row, 'owner'),
        'updated_by': _username(row, 'updated_by'),
        'created': row.created.isoformat() if row.created else None,
        'updated': row.updated.isoformat() if row.updated else None,
        'can_edit': can_edit(row, user),
        'can_edit_mode': can_edit_mode(row, user),
        'can_trash': can_trash(row, user),
        'trashed_at': row.trashed_at.isoformat() if row.trashed_at else None,
        'trashed_by': _username(row, 'trashed_by'),
        'purge_requested': bool(row.purge_requested),
        'purge_reason': row.purge_reason or '',
        'purge_requested_by': _username(row, 'purge_requested_by'),
        'purge_requested_at': row.purge_requested_at.isoformat() if row.purge_requested_at else None,
    }
    if row.trashed_at is not None:
        out['can_restore'] = can_trash(row, user) and (user.is_superuser or not row.purge_requested)
        out['can_purge_request'] = can_trash(row, user) and not row.purge_requested
    else:
        out['can_restore'] = False
        out['can_purge_request'] = False
    out['can_purge'] = bool(user.is_superuser and row.trashed_at is not None)
    if full:
        out['graph'] = deepcopy(row.graph)
    return out


def _title(raw):
    title = graph.string(raw, 80).strip()
    graph.require(bool(title) and len(title) <= 80, '请填写不超过 80 字的模板名称。')
    return title


def _description(raw):
    if raw is None:
        return ''
    return graph.string(raw, 240, blank=True).strip()


def _mode(raw, default=ProjectTemplate.Mode.SHARED_EDIT):
    value = default if raw is None else raw
    graph.require(value in MODES, '请选择有效的模板共享模式。')
    return value


def _bundle_from_map(user, clean_graph, *, include_files, source_map_id=None):
    """Return (clean_graph, [(node_id, src_ProjectFile_or_None, original_id)]) and size validation.

    Files without an 'id' carry inline extracted text only and need no binary copy.
    """
    refs = store.inputs(clean_graph)
    if not include_files:
        for node in clean_graph['nodes']:
            if node['kind'] != 'task':
                continue
            node['files'] = [f for f in node.get('files', []) if 'id' not in f]
            if node.get('delivery', '').startswith('edit:'):
                node['delivery'] = 'auto'
        graph.definition(clean_graph)
        return clean_graph, []

    ids = [f['id'] for _, f in refs]
    qs = ProjectFile.objects.filter(pk__in=ids, project__owner=user, output=False).select_related('project')
    if source_map_id:
        try:
            sid = UUID(str(source_map_id))
        except ValueError:
            raise ValidationError('来源导图标识无效。') from None
        graph.require(ProjectMap.objects.filter(pk=sid, owner=user).exists(), '来源导图不存在。')
        qs = qs.filter(project_id=sid)
    originals = {f.pk.hex: f for f in qs}
    total_size = 0
    bundles = []
    seen_tf = set()
    for node, f in refs:
        src = originals.get(f['id'])
        graph.require(src is not None and src.name == f['name'] and src.size == f['size'] and src.text == f['text'],
                      '部分节点原件不存在或已变更，请先保存导图并重新上传原件。')
        graph.require(src.pk not in seen_tf, '同一节点的原件不能重复打包。')
        seen_tf.add(src.pk)
        path = store.location(src.project_id, src.pk)
        graph.require(path.is_file(), '节点原件文件缺失，请重新上传。')
        total_size += src.size
        bundles.append((node['id'], src))
    graph.require(total_size <= MAX_TEMPLATE_FILES_BYTES, '模板参考附件合计最多 100 MiB，请减少附件后再保存。')
    return clean_graph, bundles


def _write_bundle_files(tpl, clean_graph, bundles, created):
    """Create ProjectTemplateFile rows and copy binary data, rewriting ids in clean_graph."""
    by_node_id = {}
    for node_id, src in bundles:
        by_node_id.setdefault(node_id, []).append(src)

    for node in clean_graph['nodes']:
        if node['kind'] != 'task':
            continue
        queue = list(by_node_id.get(node['id'], ()))
        out_files = []
        for f in node.get('files', []):
            if 'id' not in f:
                out_files.append(f)
                continue
            old_id = f['id']
            graph.require(bool(queue), '附件匹配失败，请重新保存模板。')
            src = queue.pop(0)
            graph.require(src.name == f['name'] and src.size == f['size'], '附件与模板记录不一致。')
            tf = ProjectTemplateFile(template=tpl, node=node['id'], name=src.name, size=src.size, text=src.text)
            raw = store.location(src.project_id, src.pk).read_bytes()
            graph.require(len(raw) == src.size, '原件读取不完整，请重试。')
            path = location(tpl.pk, tf.pk)
            path.parent.mkdir(parents=True, exist_ok=True, mode=0o700)
            with path.open('xb') as writer:
                created.append(path)
                writer.write(raw)
            tf.save(force_insert=True)
            fid = tf.pk.hex
            item = {'name': tf.name, 'size': tf.size, 'id': fid, 'text': tf.text}
            if 'role' in f:
                item['role'] = f['role']
            if node.get('delivery') == 'edit:' + old_id:
                node['delivery'] = 'edit:' + fid
            f.update(item)
            out_files.append(f)
        node['files'] = out_files
    return clean_graph


def _clean_graph_input(raw_graph):
    graph.require(isinstance(raw_graph, dict), '请提供有效的导图结构。')
    # Validate before and after stripping unused file references so structure, keys and secrets are rejected early.
    clean = graph.definition(deepcopy(raw_graph))
    return clean


@endpoint(['GET', 'POST'], authenticated=True)
def templates(request):
    available(request)
    if request.method == 'GET':
        active = ProjectTemplate.objects.filter(trashed_at__isnull=True)
        shared = active.filter(mode__in=(ProjectTemplate.Mode.SHARED_EDIT, ProjectTemplate.Mode.SHARED_LOCKED)).select_related('owner', 'updated_by').order_by('created', 'id')
        mine_private = active.filter(mode=ProjectTemplate.Mode.PRIVATE, owner=request.user).select_related('owner', 'updated_by').order_by('-updated', 'id')
        recycle_qs = ProjectTemplate.objects.filter(trashed_at__isnull=False)
        if not request.user.is_superuser:
            recycle_qs = recycle_qs.filter(Q(mode=ProjectTemplate.Mode.SHARED_EDIT) | Q(owner=request.user))
        recycle = recycle_qs.select_related('owner', 'trashed_by', 'purge_requested_by').order_by('-trashed_at', 'id')
        recycle_list = [serialize(r, request.user) for r in recycle]
        pending_count = (ProjectTemplate.objects.filter(trashed_at__isnull=False, purge_requested=True).count()
                         if request.user.is_superuser
                         else sum(1 for item in recycle_list if item['purge_requested']))
        payload_out = {
            'shared': [serialize(r, request.user) for r in shared],
            'mine_private': [serialize(r, request.user) for r in mine_private],
            'recycle': recycle_list,
            'is_superuser': request.user.is_superuser,
            'pending_purge_count': pending_count,
            'max_files_mib': 100,
        }
        if request.user.is_superuser:
            all_private = active.filter(mode=ProjectTemplate.Mode.PRIVATE).select_related('owner', 'updated_by').order_by('-updated', 'id')
            payload_out['all_private'] = [serialize(r, request.user) for r in all_private]
        return JsonResponse(payload_out)

    if limited(request, 'save', 40):
        return error('模板保存过于频繁，请稍后重试。', 429)
    data = payload(request)
    title = _title(data.get('title'))
    description = _description(data.get('description'))
    mode = _mode(data.get('mode'))
    include_files = data.get('include_files', False)
    graph.require(type(include_files) is bool, '参考附件选项格式无效。')
    clean_graph = _clean_graph_input(data.get('graph'))
    source_map_id = data.get('source_map_id')

    with atomic_files() as created:
        clean_graph, bundles = _bundle_from_map(request.user, clean_graph, include_files=include_files,
                                                source_map_id=source_map_id)
        row = ProjectTemplate(
            title=title, description=description, mode=mode, graph=clean_graph,
            attachment_count=0, builtin=False, owner=request.user, updated_by=request.user,
        )
        # Reserve pk before writing files so storage uses the final template UUID.
        row.pk = uuid4()
        row.save(force_insert=True)
        if include_files:
            _write_bundle_files(row, clean_graph, bundles, created)
            graph.definition(clean_graph)
        row.graph = clean_graph
        row.attachment_count = row.files.count()
        row.save(update_fields=['graph', 'attachment_count', 'updated'])
    AuditEvent.objects.create(actor=request.user, action='project.template.save', target=f'{row.pk}:create'[:100])
    return JsonResponse({'item': serialize(row, request.user, full=True)}, status=201)


def _detail_queryset():
    return ProjectTemplate.objects.select_related('owner', 'updated_by', 'trashed_by', 'purge_requested_by')


@endpoint(['POST'], authenticated=True)
def template_detail(request, identity):
    available(request)
    data = payload(request)
    op = data.get('action')
    graph.require(isinstance(op, str), '请指定模板操作。')

    with atomic_files() as created:
        with transaction.atomic():
            row = _detail_queryset().select_for_update().filter(pk=identity).first()
            if row is None:
                return error('模板不存在。', 404)
            user = request.user

            if op == 'trash':
                if row.trashed_at is not None:
                    return JsonResponse({'item': serialize(row, user, full=True)})
                if not can_trash(row, user):
                    raise PermissionDenied
                row.trashed_at = timezone.now()
                row.trashed_by = user
                row.purge_requested = False
                row.purge_reason = ''
                row.purge_requested_by = None
                row.purge_requested_at = None
                row.save(update_fields=['trashed_at', 'trashed_by', 'purge_requested', 'purge_reason',
                                       'purge_requested_by', 'purge_requested_at'])
                AuditEvent.objects.create(actor=user, action='project.template.trash', target=str(row.pk)[:100])
                return JsonResponse({'item': serialize(row, user, full=True)})

            if row.trashed_at is None:
                # Active template operations
                if op == 'save':
                    if not can_edit(row, user):
                        raise PermissionDenied
                    if 'mode' in data and data['mode'] != row.mode:
                        if not can_edit_mode(row, user):
                            return error('仅模板创建者或超级管理员可更改共享与隐私模式。', 403)
                        new_mode = _mode(data['mode'])
                        row.mode = new_mode
                        if new_mode == ProjectTemplate.Mode.PRIVATE and row.owner_id is None:
                            row.owner = user
                    row.title = _title(data.get('title', row.title))
                    row.description = _description(data.get('description', row.description))
                    if 'graph' in data and data['graph'] is not None:
                        include_files = data.get('include_files', False)
                        graph.require(type(include_files) is bool, '参考附件选项格式无效。')
                        clean_graph = _clean_graph_input(data['graph'])
                        source_map_id = data.get('source_map_id')
                        clean_graph, bundles = _bundle_from_map(user, clean_graph, include_files=include_files,
                                                                source_map_id=source_map_id)
                        # Old bundle files are unlinked on commit; newly written files are tracked in `created`.
                        row.files.all().delete()
                        row.graph = clean_graph
                        if include_files:
                            _write_bundle_files(row, clean_graph, bundles, created)
                            graph.definition(clean_graph)
                            row.graph = clean_graph
                        row.attachment_count = row.files.count()
                    row.updated_by = user
                    row.save()
                    AuditEvent.objects.create(actor=user, action='project.template.save', target=f'{row.pk}:update'[:100])
                    return JsonResponse({'item': serialize(row, user, full=True)})

                if op == 'mode':
                    if not can_edit_mode(row, user):
                        return error('仅模板创建者或超级管理员可更改共享与隐私模式。', 403)
                    new_mode = _mode(data.get('mode'))
                    row.mode = new_mode
                    if new_mode == ProjectTemplate.Mode.PRIVATE and row.owner_id is None:
                        row.owner = user
                    row.updated_by = user
                    row.save(update_fields=['mode', 'owner', 'updated_by', 'updated'])
                    AuditEvent.objects.create(actor=user, action='project.template.mode', target=f'{row.pk}:{new_mode}'[:100])
                    return JsonResponse({'item': serialize(row, user, full=True)})

                raise ValidationError('不支持对该模板执行此操作。')

            # Recycle bin operations (trashed_at is not None)
            if not can_view_recycle(row, user):
                raise PermissionDenied

            if op == 'restore':
                if not can_trash(row, user):
                    raise PermissionDenied
                if row.purge_requested and not user.is_superuser:
                    return error('该模板已有待审的彻底删除申请，请等待超级管理员处理。', 409)
                row.trashed_at = None
                row.trashed_by = None
                row.purge_requested = False
                row.purge_reason = ''
                row.purge_requested_by = None
                row.purge_requested_at = None
                row.save(update_fields=['trashed_at', 'trashed_by', 'purge_requested', 'purge_reason',
                                       'purge_requested_by', 'purge_requested_at', 'updated'])
                AuditEvent.objects.create(actor=user, action='project.template.restore', target=str(row.pk)[:100])
                return JsonResponse({'item': serialize(row, user, full=True)})

            if op == 'purge_request':
                if not can_trash(row, user):
                    raise PermissionDenied
                reason = data.get('reason', '')
                graph.require(isinstance(reason, str) and len(reason) <= 200 and '\x00' not in reason, '申请原因最多 200 字。')
                row.purge_requested = True
                row.purge_reason = reason.strip()
                row.purge_requested_by = user
                row.purge_requested_at = timezone.now()
                row.save(update_fields=['purge_requested', 'purge_reason', 'purge_requested_by',
                                       'purge_requested_at', 'updated'])
                AuditEvent.objects.create(actor=user, action='project.template.purge_request', target=str(row.pk)[:100])
                return JsonResponse({'item': serialize(row, user, full=True)})

            if op == 'dismiss_purge':
                if not user.is_superuser:
                    raise PermissionDenied
                row.purge_requested = False
                row.purge_reason = ''
                row.purge_requested_by = None
                row.purge_requested_at = None
                row.save(update_fields=['purge_requested', 'purge_reason', 'purge_requested_by',
                                       'purge_requested_at', 'updated'])
                AuditEvent.objects.create(actor=user, action='project.template.purge_reject', target=str(row.pk)[:100])
                return JsonResponse({'item': serialize(row, user, full=True)})

            if op == 'purge':
                if not user.is_superuser:
                    raise PermissionDenied
                tid = str(row.pk)
                title = row.title
                row.delete()
                AuditEvent.objects.create(actor=user, action='project.template.purge', target=f'{tid}:{title}'[:100])
                return JsonResponse({'ok': True, 'purged': True, 'id': tid})

            raise ValidationError('不支持对该回收站模板执行此操作。')


@endpoint(['GET'], administrator=True)
def admin_template_recycle(request):
    # Named superuser-only endpoint; authority.allowed also denies non-superusers not in BY_VIEW.
    if not request.user.is_superuser:
        raise PermissionDenied
    qs = ProjectTemplate.objects.filter(trashed_at__isnull=False).select_related(
        'owner', 'updated_by', 'trashed_by', 'purge_requested_by').order_by('-purge_requested', '-trashed_at', 'id')
    items = [serialize(r, request.user, full=False) for r in qs]
    return JsonResponse({
        'items': items,
        'pending_purge_count': sum(1 for item in items if item['purge_requested']),
    })


def clone_template_to_map(request, tpl, title):
    """Create a private ProjectMap for request.user from a visible template, cloning attachments."""
    definition = graph.definition(deepcopy(tpl.graph))
    user = request.user
    rows = ProjectMap.objects.filter(owner=user)
    with store.atomic_files() as created:
        with transaction.atomic():
            graph.require(rows.count() < graph.MAX_MAPS, f'每个账号最多创建 {graph.MAX_MAPS} 张导图。')
            User.objects.filter(pk=user.pk).update(session_epoch=F('session_epoch'))
            last = rows.aggregate(value=Max('position'))['value']
            row = ProjectMap.objects.create(
                owner=user, title=title, graph=definition,
                position=0 if last is None else last + 1,
            )
            tfiles = {tf.pk.hex: tf for tf in ProjectTemplateFile.objects.filter(template=tpl)}
            refs = store.inputs(row.graph)
            if refs:
                used_ids = [f['id'] for _, f in refs]
                graph.require(all(tid in tfiles for tid in used_ids), '模板参考附件记录不完整，请联系管理员重新保存模板。')
                for node, f in refs:
                    tid = f['id']
                    tf = tfiles[tid]
                    graph.require(tf.node == node['id'] and tf.name == f['name'] and tf.size == f['size'],
                                  '模板参考附件与模板结构不一致。')
                    src_path = location(tpl.pk, tf.pk)
                    graph.require(src_path.is_file(), '模板参考附件原件缺失，请联系管理员重新保存模板。')
                    raw = src_path.read_bytes()
                    copy_info = store.store(row, node['id'], {'name': tf.name, 'text': tf.text}, raw, created, output=False)
                    if node.get('delivery') == 'edit:' + tid:
                        node['delivery'] = 'edit:' + copy_info['id']
                    f.update(copy_info)
                graph.definition(row.graph)
                row.save(update_fields=['graph'])
    AuditEvent.objects.create(actor=user, action='project.template.use', target=f'{tpl.pk}->{row.pk}'[:100])
    return row


def create_from_template(request, data):
    from .project_api import expose
    raw_id = str(data.get('template_id') or '').strip()
    try:
        identity = UUID(raw_id)
    except ValueError:
        raise ValidationError('模板标识无效。') from None
    tpl = ProjectTemplate.objects.filter(pk=identity, trashed_at__isnull=True).first()
    if tpl is None or not can_view(tpl, request.user):
        return error('模板不存在或未获使用权限。', 404)
    title = _title(data.get('title') or tpl.title)
    row = clone_template_to_map(request, tpl, title)
    return JsonResponse(expose(row), status=201)
