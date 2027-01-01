"""Private file lifecycle. Only map owners may address files through the project API."""
from contextlib import contextmanager
from pathlib import Path
import re
from tempfile import SpooledTemporaryFile
from zipfile import ZipFile

from django.conf import settings
from django.db import transaction
from django.db.models.signals import post_delete
from django.dispatch import receiver
from django.http import FileResponse, JsonResponse, Http404

from . import project_graph as graph, expense_spec
from .models import ProjectMap, ProjectFile
from .project_files import extract_document, process


def location(project, identity):
    # Always derive both UUIDs from a locked/authorized row, never from a filename.
    return settings.RUNTIME_ROOT / 'project-files' / project.hex / identity.hex


@receiver(post_delete, sender=ProjectFile)
def discard(sender, instance, **kwargs):
    path = location(instance.project_id, instance.pk)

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


def store(row, node, info, raw, created, *, output):
    f = ProjectFile(project=row, node=node, name=info['name'], text=info['text'], size=len(raw), output=output)
    path = location(row.pk, f.pk)
    path.parent.mkdir(exist_ok=True, parents=True, mode=0o700)
    with path.open('xb') as writer:
        created.append(path)
        writer.write(raw)
    f.save(force_insert=True)
    return {'name': f.name, 'size': f.size, 'id': f.pk.hex, **({} if output else {'text': f.text})}


def inputs(definition):
    return [(n, f) for n in definition['nodes'] for f in n.get('files', []) if 'id' in f]


def check_inputs(row, definition):
    known = {(n['id'], f['id']): f for n, f in inputs(row.graph)}
    for n, f in inputs(definition):
        graph.require(known.get((n['id'], f['id'])) == f, '原件记录已变更，请重新上传。')


def prune(row):
    keep = [f['id'] for _, f in inputs(row.graph)]
    keep.extend(f['id'] for state in row.progress.get('nodes', {}).values() for f in state.get('files', []))
    ProjectFile.objects.filter(project=row).exclude(pk__in=keep).delete()


def clone_inputs(row, created):
    refs = inputs(row.graph)
    if not refs:
        return
    ids = [f['id'] for _, f in refs]
    originals = {f.pk.hex: f for f in ProjectFile.objects.filter(project__owner_id=row.owner_id,
                                                               output=False, pk__in=ids)}
    graph.require(len(originals) == len(ids), '附件原件不存在，请重新上传。')
    for n, f in refs:
        src = originals[f['id']]
        graph.require(src.name == f['name'] and src.text == f['text'] and src.size == f['size'])
        raw = location(src.project_id, src.pk).read_bytes()
        copy = store(row, n['id'], f, raw, created, output=False)
        if n.get('delivery') == 'edit:' + f['id']:
            n['delivery'] = 'edit:' + copy['id']
        f.update(copy)
    row.save(update_fields=['graph'])


def upload(request, file, limit_mib):
    from . import project_jobs as jobs
    from .project_api import error, expose

    data = request.POST
    graph.require(re.fullmatch('[a-f0-9-]{36}', data.get('project', '')), '请选择有效导图。')
    output = data.get('output') == '1'
    info = extract_document(file, output=output, limit_mib=limit_mib)
    file.seek(0)
    raw = file.read()
    with atomic_files() as created:
        row = jobs.locked(ProjectMap.objects.filter(owner=request.user, pk=data['project']))
        if not row:
            return error('找不到该导图。', 404)
        if str(row.revision) != data.get('revision'):
            return error('导图已更新，请重新选择文件。', 409)
        node = next((n for n in row.graph['nodes'] if n['id'] == data.get('node') and n['kind'] == 'task'), None)
        graph.require(node, '请先选择任务节点。')
        graph.require(not expense_spec.special(node), '专项任务请按用途选择 .xlsx 原件。')
        key = node['id']
        if output:
            state = row.progress.get('nodes', {}).get(key, {})
            graph.require(not state.get('audit'), '成套文件请修改任务要求后重跑。')
            graph.require(state.get('status') in ('manual', 'review'), '仅待确认或人工任务可替换文件。')
            files = state.setdefault('files', [])
            state.pop('warning', None)
        else:
            graph.require(not row.run, '请先停止执行。')
            files = node['files']
        target = data.get('replace')
        index = next((i for i, f in enumerate(files) if f.get('id') == target), None) if target else None
        graph.require(not target or (output and index is not None), '原文件已变更。')
        graph.require(index is not None or len(files) < 5, '每个节点最多 5 份文件。')
        item = store(row, key, info, raw, created, output=output)
        if index is None:
            files.append(item)
        else:
            files[index] = item
        if not output:
            graph.definition(row.graph)
            graph.reset_changes(row.progress, row.graph, row.graph, {key})
        jobs.save(row, 'graph')
    return JsonResponse(expose(row))


def safe_name(name):
    if not isinstance(name, str) or not 1 < len(name) <= 160 or not name.isprintable():
        return False
    return (not re.search(r'[\\/:*?"<>|]', name) and not name.startswith('.')
            and Path(name).suffix.lower()[1:] in graph.FORMATS)


def private(response):
    response['Cache-Control'] = 'private, no-store'
    response['X-Content-Type-Options'] = 'nosniff'
    return response


def download(request, identity, file_id):
    if not re.fullmatch('[0-9a-f]{32}', file_id):
        raise Http404
    file = ProjectFile.objects.filter(project_id=identity, project__owner=request.user, pk=file_id).first()
    if file is None:
        raise Http404
    path = location(file.project_id, file.pk)
    if not path.is_file():
        raise Http404
    kind = Path(file.name).suffix[1:].lower()
    if request.GET.get('preview') == '1':
        financial = file.project.progress.get('nodes', {}).get(file.node, {}).get('audit')
        if kind == 'xlsx' and (financial and file.output or any(
                n['id'] == file.node and (expense_spec.special(n) or any(
                    f.get('id') == file_id and f.get('role') for f in n.get('files', [])))
                for n in file.project.graph['nodes'])):
            from .project_expenses import preview
            return private(JsonResponse(preview(path, file.name)))
        if kind == 'pdf':
            response = FileResponse(path.open('rb'), filename=file.name, content_type='application/pdf')
            response['X-Frame-Options'] = 'SAMEORIGIN'
            response['Content-Security-Policy'] = "default-src 'none'; frame-ancestors 'self'; base-uri 'none'"
            return private(response)
        return private(JsonResponse(process(path.read_bytes(), kind, {'action': 'preview'})))
    return private(FileResponse(path.open('rb'), as_attachment=True, filename=file.name,
                                content_type='application/octet-stream'))


def archive(request, identity):
    row = ProjectMap.objects.filter(pk=identity, owner=request.user).first()
    if row is None:
        raise Http404
    only = request.GET.get('node', '')
    selected = [n for n in row.graph['nodes'] if not only or n['id'] == only]
    files = {f.pk.hex: f for f in ProjectFile.objects.filter(project=row).defer('text')}
    states = row.progress.get('nodes', {})
    if not any(states.get(n['id'], {}).get('files') for n in selected):
        raise Http404

    # Deliver a two-step audit as one folder. In a larger graph each linked Word
    # report travels with its parent's workbook, so there is only one copy to edit.
    nodes = {n['id']: n for n in row.graph['nodes']}
    linked = {n['id']: sources[0]['id'] for n in nodes.values()
              if n.get('provider') == expense_spec.WORD and len(sources := expense_spec.source_for(n, nodes)) == 1}
    for k, state in states.items():
        parent = state.get('audit', {}).get('parent')
        if parent and parent in nodes:
            linked[k] = parent
    flat = bool(only) or (len(nodes) == 1 and (expense_spec.special(selected[0]) or
            states.get(selected[0]['id'], {}).get('audit')) or len(nodes) == 2 and len(linked) == 1)
    folders = {}
    for i, n in enumerate(nodes.values(), 1):
        label = re.sub(r'[\\/:*?"<>|\x00-\x1f]', '_', n['name']).strip('. ')[:60]
        folders[n['id']] = '' if flat or only else f'{i:02d}-{label}/'

    def add_file(archive, item, name):
        path = location(row.pk, item.pk)
        if not path.is_file():
            raise Http404
        archive.write(path, name)
    stream = SpooledTemporaryFile(max_size=4*1024**2)
    try:
        with ZipFile(stream, 'w') as archive:
            for i, node in enumerate(row.graph['nodes'], 1):
                if only and node['id'] != only:
                    continue
                state = states.get(node['id'], {})
                prefix = folders[node['id']]
                parent = linked.get(node['id'])
                together = parent and not only
                if together:
                    prefix = folders[parent] + ('' if flat else '过程表/')
                audit = state.get('audit', {})
                word = node.get('provider') == expense_spec.WORD or audit.get('stage') == 'word'
                if word:
                    # The exact workbook basename is embedded in Word's LINK fields.
                    for link in state.get('audit', {}).get('rows', []):
                        source = files.get(link['source'])
                        if not source or source.name != link['file'] or not expense_spec.safe_xlsx(source.name):
                            raise Http404
                        if together:
                            if not source.output or source.node != parent or not any(
                                    f['id'] == link['source'] for f in states.get(parent, {}).get('files', [])):
                                raise Http404
                        else:
                            add_file(archive, source, prefix + source.name)
                for j, ref in enumerate(state.get('files', []), 1):
                    item = files.get(ref['id'])
                    if not item or not item.output or item.node != node['id']:
                        raise Http404
                    if expense_spec.special(node) or audit:
                        linked_file = j > 1 and item.name.lower().endswith(('.xlsx', '.docx'))
                        sub = '过程表/' if not flat and not word and linked_file else ''
                        name = sub + item.name
                        if together and not flat and list(linked.values()).count(parent) > 1:
                            name = f'{i:02d}-' + name
                    else:
                        name = f'{j}-{item.name}'
                    add_file(archive, item, prefix + name)
        stream.seek(0)
        return private(FileResponse(stream, as_attachment=True, filename='项目产出.zip', content_type='application/zip'))
    except Exception:
        stream.close()
        raise
