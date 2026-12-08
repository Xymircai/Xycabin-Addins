"""Shared learning folders and private file storage."""

from pathlib import Path
from uuid import UUID

from django.conf import settings
from django.core.exceptions import PermissionDenied, ValidationError
from django.db import IntegrityError, transaction
from django.db.models import Case, CharField, Count, F, Min, Q, TextField, Value, When
from django.db.models.functions import Cast, Coalesce, Reverse, StrIndex, Substr, TruncDate, Upper
from django.http import Http404

from .models import LearningItem, UploadSubmission
from .submissions import store_upload

PREVIEW_TYPES = {
    '.mp4': 'video/mp4', '.webm': 'video/webm',
    '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
    '.gif': 'image/gif', '.webp': 'image/webp',
}
MB = 1024 * 1024
SORTS = {'name': 'name_sort_key', 'index': 'index_number', 'modified': 'updated_at', 'size': 'size',
         'owner': 'owner_name', 'type': 'file_type'}
GROUPS = ('index', 'name', 'modified', 'size', 'owner', 'type')


def organize_items(rows, params):
    sort = params.get('sort', 'name')
    direction = params.get('direction', 'asc')
    fields = params.getlist('group')
    if fields == ['']:
        fields = []
    if (sort not in SORTS or direction not in ('asc', 'desc') or len(fields) != len(set(fields))
            or any(field not in GROUPS for field in fields)):
        raise ValidationError('请选择有效的排序和分组方式')
    reversed_name = Reverse('name_key')
    rows = rows.annotate(
        owner_name=Coalesce('owner__username', Value('未记录')),
        file_type=Case(
            When(kind=LearningItem.Kind.FOLDER, then=Value('文件夹')),
            When(name_key__endswith='.', then=Value('无扩展名')),
            When(name_key__contains='.', then=Upper(Reverse(Substr(reversed_name, 1, StrIndex(reversed_name, Value('.')) - 1)))),
            default=Value('无扩展名'),
        ),
    )
    order = ['-kind']
    if sort != 'name':
        order.append(Case(When(kind=LearningItem.Kind.FOLDER, then=F('name_sort_key')),
                          default=Value(''), output_field=TextField()).asc())
    order += [('-' if direction == 'desc' else '') + SORTS[sort], 'name_sort_key', 'name_key', 'id']
    if not fields:
        return rows.order_by(*order), [], []

    keys = {
        'index': F('index_number'),
        'name': F('name'),
        'modified': Cast(TruncDate('updated_at'), CharField()),
        'size': Case(
            When(kind=LearningItem.Kind.FOLDER, then=Value('0')),
            When(size__lt=MB, then=Value('1')),
            When(size__lt=100 * MB, then=Value('2')),
            When(size__lt=1024 * MB, then=Value('3')),
            default=Value('4'),
        ),
        'owner': F('owner_name'),
        'type': F('file_type'),
    }
    columns = ['group_key', *(f'group_{index}' for index in range(1, len(fields)))]
    rows = rows.annotate(**{column: keys[field] for column, field in zip(columns, fields)})
    grouped_order = []
    for column, field in zip(columns, fields):
        if field == 'name':
            grouped_order.append('name_sort_key')
        grouped_order.append('-' + column if field == 'modified' else column)
    first_level = rows.values('group_key').annotate(count=Count('pk'))
    if fields[0] == 'name':
        first_level = first_level.alias(first_name=Min('name_sort_key')).order_by('first_name', 'group_key')
    else:
        first_level = first_level.order_by(grouped_order[0])
    groups = list(first_level)
    choice = params.get('group_value')
    if choice is not None:
        rows = rows.filter(group_key=choice)
    return rows.order_by(*grouped_order, *order), groups, columns


def nested_group_counts(rows, paths, columns):
    counts = []
    for depth in range(2, len(columns) + 1):
        level = columns[:depth]
        visible_paths = {tuple(path[:depth]) for path in paths}
        if not visible_paths:
            break
        matches = Q()
        for path in visible_paths:
            matches |= Q(**dict(zip(level, path)))
        totals = rows.filter(matches).order_by().values(*level).annotate(count=Count('pk'))
        counts.extend({'path': [total[column] for column in level], 'count': total['count']} for total in totals)
    return counts


def item_name(value):
    if not isinstance(value, str):
        raise ValidationError({'name': '请输入名称'})
    name = value.strip()
    if (not 0 < len(name) <= 160 or name in ('.', '..') or any(
        char in '/\\' or ord(char) < 32 or ord(char) == 127 for char in name
    )):
        raise ValidationError({'name': '名称须为 1 至 160 个字符，且不能包含斜杠或控制字符'})
    return name


def item_index(value):
    if not isinstance(value, str):
        raise ValidationError({'index_number': '请输入有效的索引号'})
    value = value.strip()
    if len(value) > 64 or (value and not value.isprintable()):
        raise ValidationError({'index_number': '索引号最多 64 个字符，请填写单行文字'})
    return value


def parent_folder(value, *, lock=False):
    if value is None or value == '':
        return None
    try:
        identity = UUID(str(value))
    except (ValueError, TypeError):
        raise ValidationError({'parent': '文件夹标识无效'}) from None
    rows = LearningItem.active()
    if lock:
        rows = rows.select_for_update()
    folder = rows.filter(pk=identity, kind=LearningItem.Kind.FOLDER).first()
    if folder is None:
        raise Http404()
    return folder


def trail(folder):
    ancestors = []
    while folder is not None:
        ancestors.append({'id': str(folder.pk), 'name': folder.name})
        folder = folder.parent
    return ancestors[::-1]


def can_manage(user, item):
    return user.is_staff or item.owner_id == user.pk


@transaction.atomic
def move_item(user, identity, destination):
    rows = LearningItem.active()
    initial = rows.filter(pk=identity).first()
    if initial is None:
        raise Http404()
    if not can_manage(user, initial):
        raise PermissionDenied()
    parents = {}
    if initial.kind == LearningItem.Kind.FOLDER:
        # Serialize folder moves before inspecting the ancestor chain.
        parents = dict(rows.filter(kind=LearningItem.Kind.FOLDER).order_by('pk')
                       .select_for_update().values_list('pk', 'parent_id'))
    item = rows.select_for_update().filter(pk=identity).first()
    if item is None:
        raise Http404()
    target = parent_folder(destination, lock=True)
    target_id = target.pk if target else None
    ancestor, visited = target_id, set()
    while parents and ancestor is not None:
        if ancestor == identity or ancestor in visited:
            raise ValidationError('不能把文件夹移入自身或它的子文件夹')
        visited.add(ancestor)
        ancestor = parents.get(ancestor)
    if item.parent_id != target_id:
        item.parent = target
        item.save(update_fields=['parent', 'updated_at'])
    return item


def item_data(item, user):
    mime = preview_type(item)
    return {'id': str(item.pk), 'kind': item.kind, 'name': item.name, 'size': item.size, 'index_number': item.index_number,
            'created_at': item.created_at.isoformat(), 'owner': item.owner.username if item.owner else '',
            'updated_at': item.updated_at.isoformat(), 'file_type': getattr(item, 'file_type', ''),
            'group_key': getattr(item, 'group_key', ''),
            'can_manage': can_manage(user, item), 'preview': mime.split('/')[0] if mime else '',
            'review_status': item.review_status, 'review_label': item.get_review_status_display()}


def preview_type(item):
    return PREVIEW_TYPES.get(Path(item.name).suffix.lower()) if item.kind == LearningItem.Kind.FILE else None


def learning_path(item):
    return settings.RUNTIME_ROOT / 'learning' / (item.pk.hex + '.blob')


def insert_item(user, folder, name, upload=None, *, index_number=''):
    item = LearningItem(owner=user, parent=folder, name=name, name_key=name.casefold(),
                        index_number=index_number,
                        kind=LearningItem.Kind.FILE if upload is not None else LearningItem.Kind.FOLDER)
    def persist():
        with transaction.atomic():
            if folder and not LearningItem.active().select_for_update().filter(pk=folder.pk).first():
                raise IntegrityError('Learning folder is no longer active')
            item.save(force_insert=True)

    if upload is not None:
        item.size = upload.size
        if not user.is_staff:
            item.review_status = UploadSubmission.Status.PENDING
        store_upload(learning_path(item), upload, persist)
    else:
        persist()
    return item
