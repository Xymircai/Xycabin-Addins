"""Definition checks and dependency semantics shared by the HTTP and job layers."""
import json
import re
from datetime import datetime, timezone

from django.core.exceptions import ValidationError

from . import expense_spec as special
from .project_files import INPUT_CEILING
from .project_agents import AgentError, MAX_RESULT, PRESETS, PROVIDERS, valid_id, validate_options

MAX_NODES = 80
MAX_MAPS = 30
MAX_GRAPH_BYTES = 700_000
SHORTCUT_LABELS = {
    'child': '添加子节点', 'parallel': '添加并行节点', 'join': '创建汇总框', 'delete': '删除节点',
    'undo': '撤销', 'redo': '重做', 'all': '全选节点', 'fit': '适应画布', 'in': '放大画布',
    'out': '缩小画布', 'edit': '查看或编辑详情',
}
DEFAULT_SHORTCUTS = dict(zip(SHORTCUT_LABELS, [
    ['Tab', ''], ['Enter', ''], ['Ctrl+R', ''], ['Delete', 'Backspace'], ['Ctrl+Z', ''],
    ['Ctrl+Y', 'Ctrl+Shift+Z'], ['Ctrl+A', ''], ['Ctrl+0', ''], ['Ctrl+=', ''], ['Ctrl+-', ''], ['F2', '']
]))
SHORTCUT = re.compile(r'(?:Ctrl\+)?(?:Alt\+)?(?:Shift\+)?(?:[A-Z0-9=-]|F(?:[1-9]|1[0-2])|Tab|Enter|Insert|Delete|Backspace)')
RESERVED = {'Shift+Tab', 'Ctrl+Tab', 'Ctrl+Shift+Tab', 'Alt+Tab', 'Alt+Shift+Tab', 'Alt+F4',
            'Ctrl+K', 'Ctrl+W', 'Ctrl+T', 'Ctrl+N', 'Ctrl+L', 'Ctrl+P', 'Ctrl+F', 'Ctrl+S',
            'Ctrl+C', 'Ctrl+X', 'Ctrl+V', 'Ctrl+Shift+T', 'Ctrl+Shift+W', 'Ctrl+Shift+N',
            'Ctrl+Shift+Delete', 'Ctrl+Alt+Delete'}
FORMATS = ('xlsx', 'docx', 'pptx', 'pdf', 'csv', 'md', 'txt', 'json')
NODE_ID = re.compile(r'n[A-Za-z0-9_-]{1,47}')


def require(ok, message='导图格式无效，请检查后重试。'):
    if not ok:
        raise ValidationError(message)


def string(value, limit, *, blank=False):
    require(isinstance(value, str) and len(value) <= limit and (blank or value.strip())
            and not re.search(r'[\0\ud800-\udfff]', value), f'内容为空、含无效字符或超过 {limit} 字符。')
    return value


def shortcuts(data):
    require(isinstance(data, dict), '请检查快捷键设置。')
    if set(data) == {'child', 'join', 'parallel'}:
        require(all(isinstance(v, str) for v in data.values()))
        # Ctrl+0 and Ctrl+Shift+Z used to be assignable to one of the first three actions.
        # Preserve a legacy assignment and resolve only the new default that collides.
        legacy = set(data.values())
        data = {**DEFAULT_SHORTCUTS, **{k: [v, ''] for k, v in data.items()}}
        if 'Ctrl+0' in legacy:
            data['fit'] = ['F6', '']
        if 'Ctrl+Shift+Z' in legacy:
            data['redo'] = ['Ctrl+Y', '']
    require(data.keys() == DEFAULT_SHORTCUTS.keys(), '请设置全部 11 项快捷键。')
    seen = set()
    for pair in data.values():
        require(isinstance(pair, list) and len(pair) == 2 and pair[0], '请设置主快捷键。')
        for key in pair:
            if key == '':
                continue
            require(isinstance(key, str) and SHORTCUT.fullmatch(key) and key not in RESERVED,
                    '快捷键无效或已被浏览器占用。')
            require(key not in seen, '主快捷键和备用快捷键不能重复。')
            seen.add(key)
    return data


def presets(data):
    require(isinstance(data, dict) and data.keys() == PRESETS.keys(), '请为每家服务商设置模型。')
    for ids in data.values():
        require(isinstance(ids, list) and 1 <= len(ids) <= 50 and all(valid_id(i) for i in ids)
                and len(set(ids)) == len(ids), '请为每家服务商填写 1 到 50 个不重复的模型 ID，请勿填写密钥。')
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
            if special.special(node):
                fields.add('options')
            elif node.get('provider') != 'manual':
                fields.update(node.keys() & {'thinking', 'max_tokens'})
            if 'delivery' in node and not special.special(node):
                fields.add('delivery')
                value = node['delivery']
                require(isinstance(value, str) and (value in ('auto', 'text', *FORMATS)
                        or re.fullmatch(r'edit:[0-9a-f]{32}', value)), '请选择文件格式或待修改的附件。')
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
        if special.special(node):
            require(node['review'] in ('inherit', 'review', 'auto'), '请选择确认模式。')
            special.validate(node, require, INPUT_CEILING)
            continue
        string(node['prompt'], 12000, blank=True)
        provider = node['provider']
        require(isinstance(provider, str) and (provider == 'manual' or provider in PROVIDERS), '不支持的服务商。')
        require(isinstance(node['model'], str) and (valid_id(node['model'])
                if provider != 'manual' else node['model'] == ''), '请填写有效模型名称。')
        require(not node['model'].lower().startswith('sk-'), '模型名称栏不能填写密钥。')
        if provider != 'manual':
            try:
                validate_options(provider, node['model'], node.get('thinking', 'default'), node.get('max_tokens', 0))
            except AgentError as exc:
                raise ValidationError(str(exc)) from None
        require(node['review'] in ('inherit', 'review', 'auto'), '请选择确认模式。')
        files = node['files']
        require(isinstance(files, list) and len(files) <= special.MAX_FILES, '每个节点最多添加 66 份附件。')
        seen = set()
        ordinary = 0
        for f in files:
            require(isinstance(f, dict) and set(f) - {'id', 'role'} == {'name', 'size', 'text'})
            if 'role' in f:
                require('id' in f and f['role'] in special.AUTO_ROLES and special.safe_xlsx(f['name']),
                        '工作簿记录无效，请重新上传。')
            else:
                ordinary += 1
            if 'id' in f:
                require(isinstance(f['id'], str) and re.fullmatch('[0-9a-f]{32}', f['id']))
                require(f['id'] not in seen, '同一份文件不能重复添加。')
                seen.add(f['id'])
            string(f['name'], 255)
            string(f['text'], 30000)
            require(type(f['size']) is int and 0 < f['size'] <= INPUT_CEILING)
        require(ordinary <= 5, '每个节点最多添加 5 份非工作簿附件。')
        require(sum(f['size'] for f in files) <= special.MAX_TOTAL, '每个节点的附件合计最多 64 MiB。')
        if node.get('delivery', '').startswith('edit:'):
            require(any(f.get('id') == node['delivery'][5:] for f in files), '请选择已上传原件的附件。')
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
    defaults = {'thinking': 'default', 'max_tokens': 0}
    was = {n['id']: n for n in previous['nodes']}
    stale = set(reset)
    keep = {}
    for n in ordered(graph['nodes']):
        k = n['id']
        old = was.get(k, {})
        if stale.intersection(n['after']) or any(
                old.get(a, defaults.get(a)) != n.get(a, defaults.get(a))
                for a in old.keys() | n.keys() if a not in ('x', 'y', 'review')):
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


def prompt_for(node, nodes, states, files=None, refs=None):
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
            item = {'任务': source['name'], '结果': states[key]['text']}
            # Financial workbooks are never implicitly turned into model inputs or model-editable files.
            for ref in ([] if special.special(source) or states[key].get('audit') else states[key].get('files', [])):
                if files and ref['id'] in files:
                    f = files[ref['id']]
                    refs.append(f)
                    item.setdefault('文件', []).append({'文件名': f.name, '文字': f.text, 'source': len(refs)})
            sources.append(item)

    for dep in node['after']:
        visit(dep)
    info = {'当前任务': node['name'], '要求': node['prompt'],
            '附件': [{'文件名': f['name'], '文字': f['text']} for f in node['files']], '前置结果': sources}
    if refs:
        info['可用文件'] = [{'source': i, '文件名': f.name} for i, f in enumerate(refs, 1)]
    return json.dumps(info, ensure_ascii=False, separators=(',', ':'))
