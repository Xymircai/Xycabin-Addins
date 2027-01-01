"""Account-scoped project endpoints; no customer credentials are stored."""
from threading import BoundedSemaphore

from django.core.exceptions import PermissionDenied, ValidationError, RequestDataTooBig
from django.db import transaction
from django.db.models import F, Max
from django.http import JsonResponse
from django.views.decorators.debug import sensitive_post_parameters, sensitive_variables

from . import project_agents as agents, project_graph as graph, project_jobs as jobs
from .authority import can
from .models import Category, ProjectMap, SiteSettings, User
from .project_files import DEFAULT_MIB, MAX_INPUT_MIB, extract_document, validate_limit
from .services import PROJECT_LIMIT_KEY as LIMIT
from . import project_store as store, expense_spec, project_expenses
from .services import PROJECT_SHORTCUTS_KEY as SHORTCUTS, PROJECT_MODELS_KEY as MODELS, read_json, throttle_key
from .views import audit, endpoint

TEST_SLOTS = BoundedSemaphore(2)


def error(message, status=400):
    return JsonResponse({'message': message}, status=status)


def limited(request, scope, count, seconds=60):
    return not throttle_key('projects/' + scope + '/' + str(request.user.pk), count, seconds)


def payload(request):
    if request.content_type != 'application/json':
        raise ValidationError('请使用 JSON 请求。')
    try:
        return read_json(request)
    except (RecursionError, RequestDataTooBig):
        raise ValidationError('请求过大或结构过深，请拆分导图。') from None


def available(request):
    if not request.user.can_use_projects or not Category.objects.filter(slug='tools', visible=True).exists():
        raise PermissionDenied


def expose(row, *, full=True):
    data = {'id': row.pk, 'title': row.title, 'revision': row.revision, 'updated': row.updated,
            'running': bool(row.run)}
    if full:
        data.update(graph=row.graph, progress=row.progress, run_id=row.run)
    return data


def controls():
    saved = dict(SiteSettings.objects.filter(key__in=[SHORTCUTS, MODELS, LIMIT]).values_list('key', 'data'))
    return {'attachment_mib': saved.get(LIMIT, DEFAULT_MIB),
            'shortcuts': graph.shortcuts(saved.get(SHORTCUTS, graph.DEFAULT_SHORTCUTS)),
            'defaults': graph.DEFAULT_SHORTCUTS, 'labels': graph.SHORTCUT_LABELS,
            'reserved': sorted(graph.RESERVED), 'presets': saved.get(MODELS, agents.PRESETS)}


@endpoint(['GET', 'POST'], administrator=True)
def project_shortcuts(request):
    if not can(request.user, 'welcome'):
        raise PermissionDenied
    if request.method == 'POST':
        if not request.user.is_superuser:
            raise PermissionDenied
        data = payload(request)
        with transaction.atomic():
            if isinstance(data, dict) and set(data) == {'attachment_mib'}:
                value = validate_limit(data['attachment_mib'])
                SiteSettings.objects.update_or_create(key=LIMIT, defaults={'data': value})
                audit(request, 'projects.attachment_limit', 'tools')
            elif isinstance(data, dict) and set(data) == {'presets'}:
                SiteSettings.objects.update_or_create(key=MODELS, defaults={'data': graph.presets(data['presets'])})
                audit(request, 'projects.presets', 'tools')
            else:
                SiteSettings.objects.update_or_create(key=SHORTCUTS, defaults={'data': graph.shortcuts(data)})
                audit(request, 'projects.shortcuts', 'tools')
    return JsonResponse({**controls(), 'attachment_default': DEFAULT_MIB, 'attachment_max': MAX_INPUT_MIB,
                         'model_defaults': agents.PRESETS, 'editable': request.user.is_superuser,
                         'vendors': {k: v[0] for k, v in agents.PROVIDERS.items()}})


@endpoint(['POST'], authenticated=True)
@sensitive_variables()
@sensitive_post_parameters()
def models(request):
    available(request)
    if limited(request, 'models', 20) or not TEST_SLOTS.acquire(blocking=False):
        return error('刷新过于频繁，请稍后再试。', 429)
    try:
        data = payload(request)
        return JsonResponse({'models': agents.list_models(data.get('provider'), data.get('key'))})
    except agents.AgentError as exc:
        return error(str(exc))
    finally:
        TEST_SLOTS.release()


def list_maps(rows):
    return [expose(r, full=False) for r in rows.defer('graph', 'progress').order_by('position', 'id')]


@endpoint(['POST'], authenticated=True)
def reorder(request):
    available(request)
    data = payload(request)
    ids = data.get('ids')
    graph.require(isinstance(ids, list) and all(isinstance(i, str) for i in ids)
                  and len(ids) <= graph.MAX_MAPS and len(ids) == len(set(ids)))
    with transaction.atomic():
        User.objects.filter(pk=request.user.pk).update(session_epoch=F('session_epoch'))
        rows = ProjectMap.objects.filter(owner=request.user)
        found = {str(r.pk): r for r in rows.select_for_update().only('id').order_by('position', 'id')}
        if found.keys() != set(ids) or data.get('before') != list(found):
            return JsonResponse({'message': '导图列表已变化，请重新排序。', 'maps': list_maps(rows)}, status=409)
        for i, key in enumerate(ids):
            found[key].position = i
        ProjectMap.objects.bulk_update(list(found.values()), ['position'])
        return JsonResponse({'maps': list_maps(rows)})


def graph_input(data):
    return graph.string(data.get('title'), 80).strip(), graph.definition(data.get('graph'))


@endpoint(['GET', 'POST'], authenticated=True)
def collection(request):
    available(request)
    rows = ProjectMap.objects.filter(owner=request.user)
    jobs.recover(request.user)
    if request.method == 'GET':
        config = controls()
        settings = {k: {'name': n, 'url': url, 'model': config['presets'][k][0],
                        'docs': agents.DOCS[k], 'levels': agents.PROFILES[k]}
                    for k, (n, url, _) in agents.PROVIDERS.items()}
        return JsonResponse({**config, 'providers': settings, 'maps': list_maps(rows)})
    body = payload(request)
    if body.get('template_id'):
        from . import project_templates
        return project_templates.create_from_template(request, body)
    title, definition = graph_input(body)
    with store.atomic_files() as created:
        User.objects.filter(pk=request.user.pk).update(session_epoch=F('session_epoch'))
        graph.require(rows.count() < graph.MAX_MAPS, f'每个账号最多创建 {graph.MAX_MAPS} 张导图。')
        last = rows.aggregate(value=Max('position'))['value']
        row = ProjectMap.objects.create(owner=request.user, title=title, graph=definition,
                                        position=0 if last is None else last + 1)
        store.clone_inputs(row, created)
    return JsonResponse(expose(row), status=201)


@endpoint(['POST'], authenticated=True)
def attachment(request):
    available(request)
    if limited(request, 'files', 20):
        return error('附件处理次数过多，请稍后重试。', 429)
    files = request.FILES.getlist('file')
    limit = SiteSettings.objects.filter(key=LIMIT).values_list('data', flat=True).first()
    limit = DEFAULT_MIB if limit is None else validate_limit(limit)
    if 'role' in request.POST or request.POST.get('intake') == 'auto':
        return project_expenses.upload(request, files, limit)
    graph.require(len(files) == 1, '请每次上传一份文档。')
    if 'project' not in request.POST:
        return JsonResponse({'file': extract_document(files[0], limit_mib=limit)})  # legacy text extraction
    return store.upload(request, files[0], limit)


@endpoint(['GET'], authenticated=True)
def expense_rules(request):
    available(request)
    expense_spec.office_runtime()
    from .expense_rules import rulebook
    from io import BytesIO
    from django.http import FileResponse
    return store.private(FileResponse(BytesIO(rulebook()), as_attachment=True, filename='主体对应与分类规则.xlsx',
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'))


@endpoint(['GET'], authenticated=True)
def document(request, identity, file_id):
    available(request)
    return store.download(request, identity, file_id)


@endpoint(['GET'], authenticated=True)
def bundle(request, identity):
    available(request)
    return store.archive(request, identity)


@endpoint(['POST'], authenticated=True)
@sensitive_variables()
@sensitive_post_parameters()
def test_provider(request):
    available(request)
    if limited(request, 'test', 8) or not TEST_SLOTS.acquire(blocking=False):
        return error('测试过于频繁，请稍后重试。', 429)
    try:
        data = payload(request)
        result = agents.complete(data.get('provider'), data.get('model'), data.get('key'),
                                 '只回复 OK。', test=True, thinking=data.get('thinking', 'default'),
                                 max_tokens=data.get('max_tokens', 0))
        return JsonResponse({'ok': True, 'tokens': result['tokens']})
    except agents.AgentError as exc:
        return error(str(exc))
    finally:
        TEST_SLOTS.release()


@endpoint(['GET', 'POST'], authenticated=True)
@sensitive_variables()
@sensitive_post_parameters()
def detail(request, identity):
    available(request)
    rows = ProjectMap.objects.filter(owner=request.user, pk=identity)
    if request.method == 'GET':
        jobs.recover(request.user)
        # Unchanged polling must not repeatedly deserialize large attachments and results.
        revision = request.GET.get('revision')
        if revision and str(rows.values_list('revision', flat=True).first() or '') == revision:
            return JsonResponse({'unchanged': True})
        row = rows.first()
        if not row:
            return error('未找到该导图。', 404)
        return JsonResponse(expose(row))
    data = payload(request)
    op = data.get('action')
    if op in ('start', 'retry') and limited(request, 'run', 30):
        return error('启动次数过多，请稍后重试。', 429)
    if op == 'save':
        title, definition = graph_input(data)
    with transaction.atomic():
        row = jobs.locked(rows)
        if not row:
            return error('未找到该导图。', 404)
        if type(data.get('revision')) is not int or data['revision'] != row.revision:
            return error('另一页面或执行进度已更新，请重新载入导图后再试。', 409)
        if row.run and op not in ('stop', 'approve', 'remove_output'):
            return error('任务正在执行，请先停止运行再编辑。', 409)
        key = data.get('node', '')
        graph.require(isinstance(key, str))
        node = next((n for n in row.graph['nodes'] if n['id'] == key), None)
        state = row.progress.get('nodes', {}).get(key, {})
        if op == 'rename':
            row.title = graph.string(data.get('title'), 80).strip()
            jobs.save(row, 'title')
        elif op == 'save':
            store.check_inputs(row, definition)
            graph.reset_changes(row.progress, row.graph, definition)
            row.title, row.graph = title, definition
            graph.settle(definition, row.progress)
            jobs.save(row, 'title', 'graph')
        elif op == 'delete':
            row.delete()
            return JsonResponse({'deleted': True})
        elif op == 'reset':
            row.progress = {}
            jobs.save(row)
        elif op in ('start', 'retry'):
            if key:
                graph.require(node and node['kind'] == 'task', '请选择一个任务节点。')
                if op == 'retry':
                    graph.reset_changes(row.progress, row.graph, row.graph, {key})
            graph.require(op != 'retry' or key)
            jobs.schedule(row, data.get('keys', {}), key, data.get('node_keys', {}))
        elif op == 'stop':
            graph.require(row.run, '运行已结束。')
            jobs.pause(row)
            jobs.save(row)
        elif op == 'approve':
            graph.require(node and state.get('status') in ('review', 'manual'), '该节点当前无需确认。')
            text = graph.string(data.get('text'), graph.MAX_RESULT).strip()
            graph.transition(row.progress, node, 'done', text=text, confirmed=True, files=state.get('files', []),
                             **{field: state[field] for field in ('reasoning', 'audit') if field in state})
            # Approval is not a second paid operation.
            if 'tokens' in state:
                row.progress['nodes'][key]['tokens'] = state['tokens']
            graph.settle(row.graph, row.progress)
            jobs.save(row)
        elif op == 'remove_output':
            graph.require(node and not expense_spec.special(node) and not state.get('audit'),
                          '成套文件请修改原始输入后重跑。')
            graph.require(node and state.get('status') in ('review', 'manual'))
            files = state.get('files', [])
            state['files'] = [f for f in files if f['id'] != data.get('file')]
            graph.require(len(state['files']) < len(files), '该文件已移除。')
            jobs.save(row)
        elif op == 'reset_node':
            graph.require(node and node['kind'] == 'task')
            graph.reset_changes(row.progress, row.graph, row.graph, {key})
            jobs.save(row)
        else:
            return error('不支持的导图操作。')
    return JsonResponse(expose(row))
