"""A bounded dispatcher. A durable run UUID fences late results after cancellation."""
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from datetime import timedelta
from threading import BoundedSemaphore, Event, Thread
from time import monotonic
from uuid import uuid4

from django.db import close_old_connections, connections, transaction
from django.db.models import F
from django.utils import timezone

from . import project_agents as agents
from .models import Category, ProjectMap, ProjectFile
from . import expense_spec, project_delivery, project_store, project_expenses, project_workflows
from .project_graph import ordered, prompt_for, ready, record, require, settle, transition

RUN_SLOTS = BoundedSemaphore(4)
PARALLEL = 3
# Two attempts plus local document workers and connection overhead.
STALE = timedelta(seconds=2 * agents.REQUEST_TIMEOUT + 300)


def locked(rows):
    # SQLite's select_for_update is a no-op. Reserve a write before reading state.
    if not rows.update(revision=F('revision')):
        return None
    return rows.select_for_update().first()


def save(row, *fields):
    project_store.prune(row)
    row.revision += 1
    row.save(update_fields=['revision', 'progress', 'updated', 'run', *fields])


def pause(row, reason='stop'):
    row.run = None
    for key, state in list(row.progress.get('nodes', {}).items()):
        if state['status'] == 'running':
            del row.progress['nodes'][key]
    record(row.progress, reason)


def recover(owner):
    stale = ProjectMap.objects.filter(owner=owner, run__isnull=False, updated__lt=timezone.now() - STALE)
    if stale.exists():
        with transaction.atomic():
            row = locked(stale)
            if row:
                pause(row, 'interrupted')
                save(row)


def interrupt_owner(owner):
    """Fence pending provider work in the same transaction as access revocation."""
    if owner.pk:
        row = locked(ProjectMap.objects.filter(owner=owner, run__isnull=False))
        if row:
            pause(row, 'interrupted')
            save(row)


def schedule(row, credentials, single='', node_keys=None):
    nodes = row.graph['nodes']
    require(nodes, '请先添加任务。')
    settle(row.graph, row.progress)
    states = row.progress['nodes']
    pending = [n for n in nodes if n['kind'] == 'task' and n['id'] not in states and
               (not single or n['id'] == single)]
    require(any(ready(n, states) for n in pending), '暂无可运行任务，请先确认前置结果、重试失败任务或重置进度。')
    by_id = {node['id']: node for node in nodes}
    for n in pending:
        if expense_spec.special(n):
            expense_spec.validate_start(n, by_id, require)
    require(isinstance(credentials, dict) and set(credentials) <= agents.PROVIDERS.keys(), '服务商配置无效。')
    if node_keys is None:
        node_keys = {}
    require(isinstance(node_keys, dict) and set(node_keys) <= {n['id'] for n in pending if expense_spec.vendor(n)},
            '节点密钥与本次运行的任务不匹配，请重新选择任务。')
    secrets = {}
    for n in pending:
        provider = expense_spec.vendor(n)
        if not provider:
            continue
        key = node_keys.get(n['id'], credentials.get(provider))
        try:
            agents.check_key(key)
        except agents.AgentError:
            require(False, '请为「' + n['name'] + '」填写 ' + agents.PROVIDERS[provider][0] + ' 的有效密钥。')
        secrets[n['id']] = key
    require(not ProjectMap.objects.filter(owner_id=row.owner_id, run__isnull=False).exists(),
            '已有导图运行中，请先等待或停止该次运行。')
    row.run = uuid4()
    record(row.progress, 'single' if single else 'start')
    row.progress['scope'] = single
    save(row)
    identity, token = row.pk, row.run
    # Never start a paid operation before the transaction has committed.
    transaction.on_commit(lambda: launch(identity, token, secrets, single))


def launch(identity, token, secrets, single):
    if RUN_SLOTS.acquire(blocking=False):
        try:
            Thread(target=dispatch, args=(identity, token, secrets, single), daemon=True,
                   name='project-dispatch').start()
            return
        except RuntimeError:
            RUN_SLOTS.release()
    secrets.clear()
    abort(identity, token, 'busy')


def abort(identity, token, reason):
    with transaction.atomic():
        row = locked(ProjectMap.objects.filter(pk=identity, run=token))
        if row:
            pause(row, reason)
            save(row)


def compute(node, key, prompt):
    try:
        if expense_spec.special(node):
            return project_expenses.run(node, key)
        if project_workflows.workbook_task(node):
            return project_workflows.run(node, key, prompt)
        return project_delivery.run(node, key, prompt)
    except agents.AgentError as exc:
        return {'message': str(exc)}
    except Exception:
        if expense_spec.special(node):
            return {'message': '未能完成表格处理。请检查文件是否可打开、已重算并保存。'}
        return {'message': '模型服务异常，请检查服务商配置后重试。'}


def cycle(identity, token, single, results, limit):
    with project_store.atomic_files() as created:
        row = locked(ProjectMap.objects.filter(pk=identity, run=token))
        if not row:
            return None
        if (not row.owner.can_use_projects
                or not Category.objects.filter(slug='tools', visible=True).exists()):
            pause(row, 'interrupted')
            save(row)
            return None
        graph, progress = row.graph, row.progress
        states = progress.setdefault('nodes', {})
        nodes = {n['id']: n for n in ordered(graph['nodes'])}
        for key, result in results:
            n = nodes[key]
            mode = graph['mode'] if n['review'] == 'inherit' else n['review']
            status = 'error' if 'message' in result else ('review' if mode == 'review' else 'done')
            if '_outputs' in result:
                result['files'] = [project_store.store(row, key, item, item['data'], created, output=True)
                                   for item in result.pop('_outputs')]
                if result.get('audit', {}).get('links'):
                    outputs = {f['name']: f['id'] for f in result['files']}
                    for link in result['audit']['links']:
                        link['source'] = outputs[link['file']]
            if 'warning' in result:
                status = 'review'
            transition(progress, n, status, **result)
        settle(graph, progress)
        work = []
        files = None
        for k, n in nodes.items():
            if k in states or n['kind'] == 'join' or (single and k != single) or not ready(n, states):
                continue
            if n['provider'] == 'manual':
                transition(progress, n, 'manual')
            elif len(work) < limit:
                transition(progress, n, 'running')
                if files is None:
                    files = {f.pk.hex: f for f in ProjectFile.objects.filter(project=row)}
                refs = [files[f['id']] for f in n['files'] if f.get('id') in files]
                if expense_spec.special(n):
                    task = {**n, 'options': dict(n['options'])}
                    if n['provider'] == expense_spec.WORD:
                        parents = expense_spec.source_for(n, nodes)
                        if parents:
                            parent = parents[0]
                            state = states[parent['id']]
                            task['options']['year'] = parent['options']['year']
                            task['_parent'] = parent['id']
                            allowed = set(state.get('audit', {}).get('eligible', []))
                            refs = [files[f['id']] for f in state.get('files', [])
                                    if f['id'] in files and f['name'] in allowed
                                    and files[f['id']].output and files[f['id']].node == parent['id']]
                            task['_skipped'] = state.get('audit', {}).get('companies', 0) - len(refs)
                    work.append(({**task, '_sources': refs}, ''))
                else:
                    prompt = prompt_for(n, nodes, states, files, refs)
                    inputs = project_workflows.parents(n, nodes, states, files)
                    work.append(({**n, '_sources': refs, '_parents': inputs}, prompt))
        if not any(s['status'] == 'running' for s in states.values()):
            row.run = None
            record(progress, 'finish' if all(states.get(k, {}).get('status') == 'done' for k in nodes) else 'wait')
        save(row)
        return work if row.run else None


def dispatch(identity, token, secrets, single):
    close_old_connections()
    futures = {}
    cancel = Event()
    pool = None
    try:
        pool = ThreadPoolExecutor(max_workers=PARALLEL, thread_name_prefix='project-task')
        results = []
        heartbeat = monotonic()
        while True:
            work = cycle(identity, token, single, results, PARALLEL - len(futures))
            if work is None:
                return
            for n, prompt in work:
                if not ProjectMap.objects.filter(pk=identity, run=token).exists():
                    return
                n['_cancel'] = cancel
                future = pool.submit(compute, n, secrets.get(n['id']), prompt)
                futures[future] = n['id']
            if not futures:
                break
            while True:
                done, _ = wait(futures, timeout=2, return_when=FIRST_COMPLETED)
                if done:
                    break
                active = ProjectMap.objects.filter(pk=identity, run=token)
                if not active.exists():
                    return
                # A long, multi-step model run can outlive the stale-job window.
                if monotonic() - heartbeat >= 60:
                    active.update(updated=timezone.now())
                    heartbeat = monotonic()
            results = [(futures.pop(f), f.result()) for f in done]
    except Exception:
        # Avoid logging prompts, keys or raw provider errors. Interrupted work needs explicit restart.
        abort(identity, token, 'interrupted')
    finally:
        cancel.set()
        secrets.clear()
        if pool:
            pool.shutdown(wait=True, cancel_futures=True)
        connections.close_all()
        RUN_SLOTS.release()
