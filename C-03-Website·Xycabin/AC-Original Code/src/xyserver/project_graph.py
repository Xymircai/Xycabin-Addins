"""Definition checks and dependency semantics shared by the HTTP and job layers."""
import json
import re
from datetime import datetime, timezone

from django.core.exceptions import ValidationError

from .project_agents import MODEL_ID, PROVIDERS

MAX_NODES = 80
MAX_MAPS = 30
MAX_GRAPH_BYTES = 700_000
MAX_RESULT = 30_000
DEFAULT_SHORTCUTS = {'child': 'Tab', 'parallel': 'Enter', 'join': 'Ctrl+R'}
# Users navigate out of a focused task with Shift+Tab or Escape.
SHORTCUT = re.compile(r'(?:Tab|Enter|Insert|(?:Ctrl\+|Alt\+|Ctrl\+Shift\+|Alt\+Shift\+)(?:[A-Z0-9]|Enter))')
RESERVED = {'Ctrl+K', 'Ctrl+W', 'Ctrl+T', 'Ctrl+N', 'Ctrl+L', 'Ctrl+P', 'Ctrl+F', 'Ctrl+S',
            'Ctrl+C', 'Ctrl+X', 'Ctrl+V', 'Ctrl+A', 'Ctrl+Z', 'Ctrl+Y', 'Ctrl+Shift+T', 'Ctrl+Shift+W'}
NODE_ID = re.compile(r'n[A-Za-z0-9_-]{1,47}')


def require(ok, message='导图格式无效，请检查后重试。'):
    if not ok:
        raise ValidationError(message)


def string(value, limit, *, blank=False):
    require(isinstance(value, str) and len(value) <= limit and (blank or value.strip())
            and not re.search(r'[\0\ud800-\udfff]', value), f'内容为空、含无效字符或超过 {limit} 字符。')
    return value


def shortcuts(data):
    require(isinstance(data, dict) and data.keys() == DEFAULT_SHORTCUTS.keys(), '请为三项操作分别设置快捷键。')
    for key in data.values():
        require(isinstance(key, str) and SHORTCUT.fullmatch(key) and key not in RESERVED, '快捷键无效或已被占用。')
    require(len(set(data.values())) == 3, '三项快捷键不能重复。')
    return data


def definition(data):
    require(isinstance(data, dict) and set(data) == {'mode', 'nodes'})
    require(data['mode'] in ('auto', 'review') and isinstance(data['nodes'], list))
    nodes = data['nodes']
    require(len(nodes) <= MAX_NODES, f'每张导图最多 {MAX_NODES} 个节点。')
    ids = set()
    for node in nodes:
        require(isinstance(node, dict) and node.get('kind') in ('task', 'join'))
        fields = {'name', 'kind', 'id', 'x', 'y', 'after'}
        if node['kind'] == 'task':
            fields |= {'prompt', 'files', 'provider', 'model', 'review'}
        require(node.keys() == fields, '只可保存节点定义，不可包含密钥或执行状态。')
        key = node['id']
        require(isinstance(key, str) and NODE_ID.fullmatch(key) and key not in ids, '节点标识无效或重复。')
        ids.add(key)
        string(node['name'], 80)
        require(all(type(node[k]) is int and 0 <= node[k] <= 50000 for k in ('x', 'y')), '节点位置超出画布。')
        deps = node['after']
        require(isinstance(deps, list) and len(deps) < MAX_NODES and all(isinstance(d, str) for d in deps))
        require(len(set(deps)) == len(deps) and key not in deps, '不能重复依赖或连接自身。')
        if node['kind'] == 'join':
            require(len(deps) >= 2, '汇总框至少要连接两个前置节点。')
            continue
        string(node['prompt'], 12000, blank=True)
        provider = node['provider']
        require(isinstance(provider, str) and (provider == 'manual' or provider in PROVIDERS), '不支持的服务商。')
        require(isinstance(node['model'], str) and (MODEL_ID.fullmatch(node['model'])
                if provider != 'manual' else node['model'] == ''), '请填写有效模型名称。')
        require(not node['model'].lower().startswith('sk-'), '模型名称栏不能填写密钥。')
        require(node['review'] in ('inherit', 'review', 'auto'), '请选择确认模式。')
        files = node['files']
        require(isinstance(files, list) and len(files) <= 5, '每个节点最多添加 5 份附件。')
        for f in files:
            require(isinstance(f, dict) and set(f) == {'name', 'size', 'text'})
            string(f['name'], 255)
            string(f['text'], 30000)
            require(type(f['size']) is int and 0 < f['size'] <= 5242880)
    for node in nodes:
        require(set(node['after']) <= ids, '前置节点不存在，请重新选择。')
    require(len(json.dumps(data, ensure_ascii=False, separators=(',', ':')).encode()) <= MAX_GRAPH_BYTES,
            '导图内容过大，请减少附件或拆分项目。')
    ordered(nodes)
    return data


def ordered(nodes):
    found = set()
    result = []
    while len(result) < len(nodes):
        pending = [n for n in nodes if n['id'] not in found and found.issuperset(n['after'])]
        require(pending, '连接会形成循环，无法保存。请检查前置节点。')
        result.extend(pending)
        found.update(n['id'] for n in pending)
    return result


def ready(node, states):
    return all(states.get(dep, {}).get('status') == 'done' for dep in node['after'])


def record(progress, kind, node=None):
    now = datetime.now(timezone.utc).isoformat(timespec='seconds')
    event = {'at': now, 'action': kind, 'name': node['name'] if node else ''}
    progress['events'] = (progress.get('events', []) + [event])[-100:]
    return now


def transition(progress, node, state, **data):
    when = record(progress, state, node)
    progress.setdefault('nodes', {})[node['id']] = dict(data, status=state, at=when)
    progress['tokens'] = progress.get('tokens', 0) + data.get('tokens', 0)


def reset_changes(progress, previous, graph, reset=()):
    """Moving nodes alone keeps results. Changed inputs invalidate their entire downstream."""
    was = {n['id']: n for n in previous['nodes']}
    stale = set(reset)
    keep = {}
    for n in ordered(graph['nodes']):
        k = n['id']
        old = was.get(k, {})
        if stale.intersection(n['after']) or any(old.get(a) != b for a, b in n.items()
                                                if a not in ('x', 'y', 'review')):
            stale.add(k)
        if k not in stale and k in progress.get('nodes', {}):
            keep[k] = progress['nodes'][k]
    if len(keep) != len(progress.get('nodes', {})):
        record(progress, 'reset')
    progress['nodes'] = keep


def settle(graph, progress):
    """Joins aggregate references, never duplicate nested result text or spend tokens."""
    states = progress.setdefault('nodes', {})
    for n in ordered(graph['nodes']):
        if n['kind'] == 'join' and n['id'] not in states and ready(n, states):
            transition(progress, n, 'done')


def prompt_for(node, nodes, states):
    sources = []
    seen = set()

    def visit(key):
        if key in seen:
            return
        seen.add(key)
        source = nodes[key]
        if source['kind'] == 'join':
            for dep in source['after']:
                visit(dep)
        else:
            sources.append({'任务': source['name'], '结果': states[key]['text']})

    for dep in node['after']:
        visit(dep)
    info = {'当前任务': node['name'], '要求': node['prompt'],
            '附件': [{'文件名': f['name'], '文字': f['text']} for f in node['files']], '前置结果': sources}
    return json.dumps(info, ensure_ascii=False, separators=(',', ':'))
