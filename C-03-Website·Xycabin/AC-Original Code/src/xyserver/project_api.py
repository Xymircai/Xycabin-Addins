"""Account-scoped project endpoints; no customer credentials are stored."""
from threading import BoundedSemaphore

from django.core.exceptions import PermissionDenied, ValidationError, RequestDataTooBig
from django.db import transaction
from django.db.models import F
from django.http import JsonResponse
from django.views.decorators.debug import sensitive_post_parameters, sensitive_variables

from . import project_agents as agents, project_graph as graph, project_jobs as jobs
from .authority import can
from .models import Category, ProjectMap, SiteSettings, User
from .project_files import extract_document
from .services import PROJECT_SHORTCUTS_KEY as SHORTCUTS, read_json, throttle_key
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
    if not Category.objects.filter(slug='tools', visible=True).exists():
        raise PermissionDenied


def expose(row, *, full=True):
    data = {'id': row.pk, 'title': row.title, 'revision': row.revision, 'updated': row.updated,
            'running': bool(row.run)}
    if full:
        data.update(graph=row.graph, progress=row.progress, run_id=row.run)
    return data


def controls():
    keys = SiteSettings.objects.filter(key=SHORTCUTS).values_list('data', flat=True).first()
    return {'shortcuts': keys or graph.DEFAULT_SHORTCUTS, 'defaults': graph.DEFAULT_SHORTCUTS}


@endpoint(['GET', 'POST'], administrator=True)
def project_shortcuts(request):
    if not can(request.user, 'welcome'):
        raise PermissionDenied
    if request.method == 'POST':
        keys = graph.shortcuts(payload(request))
        with transaction.atomic():
            SiteSettings.objects.update_or_create(key=SHORTCUTS, defaults={'data': keys})
            audit(request, 'projects.shortcuts', 'tools')
    return JsonResponse(controls())


def graph_input(data):
    return graph.string(data.get('title'), 80).strip(), graph.definition(data.get('graph'))


@endpoint(['GET', 'POST'], authenticated=True)
def collection(request):
    available(request)
    rows = ProjectMap.objects.filter(owner=request.user)
    jobs.recover(request.user)
    if request.method == 'GET':
        settings = {k: {'name': n, 'url': url, 'model': model}
                    for k, (n, url, model) in agents.PROVIDERS.items()}
        return JsonResponse({**controls(), 'providers': settings, 'maps': [
            expose(r, full=False) for r in rows.defer('graph', 'progress').order_by('-updated')]})
    title, definition = graph_input(payload(request))
    with transaction.atomic():
        User.objects.filter(pk=request.user.pk).update(session_epoch=F('session_epoch'))
        graph.require(rows.count() < graph.MAX_MAPS, f'每个账号最多创建 {graph.MAX_MAPS} 张导图。')
        row = ProjectMap.objects.create(owner=request.user, title=title, graph=definition)
    return JsonResponse(expose(row), status=201)


@endpoint(['POST'], authenticated=True)
def attachment(request):
    available(request)
    if limited(request, 'files', 20):
        return error('附件处理次数过多，请稍后重试。', 429)
    files = request.FILES.getlist('file')
    graph.require(len(files) == 1, '请每次上传一份文档。')
    return JsonResponse({'file': extract_document(files[0])})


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
                                 '只回复 OK。', test=True)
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
        if row.run and op not in ('stop', 'approve'):
            return error('任务正在执行，请先停止运行再编辑。', 409)
        key = data.get('node', '')
        graph.require(isinstance(key, str))
        node = next((n for n in row.graph['nodes'] if n['id'] == key), None)
        state = row.progress.get('nodes', {}).get(key, {})
        if op == 'save':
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
            jobs.schedule(row, data.get('keys', {}), key)
        elif op == 'stop':
            graph.require(row.run, '运行已结束。')
            jobs.pause(row)
            jobs.save(row)
        elif op == 'approve':
            graph.require(node and state.get('status') in ('review', 'manual'), '该节点当前无需确认。')
            text = graph.string(data.get('text'), graph.MAX_RESULT).strip()
            graph.transition(row.progress, node, 'done', text=text, confirmed=True)
            graph.settle(row.graph, row.progress)
            jobs.save(row)
        elif op == 'reset_node':
            graph.require(node and node['kind'] == 'task')
            graph.reset_changes(row.progress, row.graph, row.graph, {key})
            jobs.save(row)
        else:
            return error('不支持的导图操作。')
    return JsonResponse(expose(row))
