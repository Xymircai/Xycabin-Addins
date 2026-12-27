from .authority import can
"""Shared learning folders and private file storage."""

from pathlib import Path
from uuid import UUID

from django.conf import settings
from django.core.exceptions import PermissionDenied, ValidationError
from django.db import IntegrityError, transaction
from django.db.models import BigIntegerField, Case, CharField, Count, F, Min, Q, Value, When
from django.db.models.expressions import RawSQL
from django.db.models.functions import Cast, Coalesce, Lower, LPad, Reverse, StrIndex, Substr, TruncDate, Upper
from django.http import Http404

from .download_policy import permitted_learning, policy_chain, policy_indicators
from .folder_rules import effective_folder_rule, folder_rule_indicators, is_attachment_file, validate_filename_against_rule
from .models import LearningItem, UploadSubmission
from .submissions import store_upload

PREVIEW_TYPES = {
    '.mp4': 'video/mp4', '.webm': 'video/webm',
    '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
    '.gif': 'image/gif', '.webp': 'image/webp',
}
MB = 1024 * 1024
SORTS = {'name': 'name_sort_key', 'index': 'index_order', 'modified': 'updated_at', 'size': 'size',
         'owner': 'owner_order', 'type': 'file_type', 'visibility': 'visibility_order'}
GROUPS = ('index', 'name', 'modified', 'size', 'owner', 'type')


def display_options(params, groups=GROUPS):
    sort = params.get('sort', 'index')
    direction = params.get('direction', 'asc')
    fields = params.getlist('group')
    if fields == ['']:
        fields = []
    directions = params.getlist('group_order') or ['desc' if field == 'modified' else 'asc' for field in fields]
    if (sort not in SORTS or direction not in ('asc', 'desc') or len(fields) != len(set(fields))
            or any(field not in groups for field in fields) or len(directions) != len(fields)
            or any(order not in ('asc', 'desc') for order in directions)):
        raise ValidationError('请选择有效的排序和分组方式')
    return sort, direction, tuple(zip(fields, directions))


def with_learning_sizes(rows, descendants):
    # The recursive query reaches files only through visible, active folders.
    visible_sql, params = descendants.order_by().values('id', 'parent_id', 'kind', 'size').query.sql_with_params()
    folder_size = RawSQL(f"""
        WITH RECURSIVE visible(id, parent_id, kind, size) AS ({visible_sql}),
        tree(id, kind, size) AS (
            SELECT id, kind, size FROM visible WHERE parent_id = xycabin_learningitem.id
            UNION ALL
            SELECT child.id, child.kind, child.size FROM visible child
            JOIN tree ON child.parent_id = tree.id AND tree.kind = 'folder'
        )
        SELECT CAST(COALESCE(SUM(size), 0) AS bigint) FROM tree WHERE kind = 'file'
        """, params, output_field=BigIntegerField())
    return rows.annotate(display_size=Case(
        When(kind=LearningItem.Kind.FOLDER, then=folder_size),
        default=F('size'), output_field=BigIntegerField(),
    ))


def organize_items(rows, params, *, sized=False):
    sort, direction, grouping = display_options(params)
    fields = [field for field, _ in grouping]
    reversed_name = Reverse('name_key')
    rows = rows.annotate(
        owner_name=Case(When(owner__first_name='', then='owner__username'),
                        default=Coalesce('owner__first_name', Value('未记录'))),
        file_type=Case(
            When(kind=LearningItem.Kind.FOLDER, then=Value('文件夹')),
            When(name_key__endswith='.', then=Value('无扩展名')),
            When(name_key__contains='.', then=Upper(Reverse(Substr(reversed_name, 1, StrIndex(reversed_name, Value('.')) - 1)))),
            default=Value('无扩展名'),
        ),
    )
    rows = rows.alias(
        owner_order=Lower('owner_name'),
        visibility_order=Case(
            When(audience='admin', then=Value(3)),
            When(audience='selected', then=Value(2)),
            default=Value(1),
        ),
    )
    if sort == 'index' or 'index' in fields:
        numeric = r'^[0-9]+$'
        rows = rows.alias(
            index_empty=Case(When(index_number='', then=Value(1)), default=Value(0)),
            index_text=Case(When(index_number__regex=numeric, then=Value(0)), default=Value(1)),
            index_order=Case(When(index_number__regex=numeric, then=LPad('index_number', 64, Value('0'))),
                             default=Lower('index_number')),
        )

    def ordered(field, descending, column):
        prefix = '-' if descending == 'desc' else ''
        if field == 'index':
            return ['index_empty', 'index_text', prefix + 'index_order']
        return [prefix + column]

    sort_column = 'display_size' if sort == 'size' and sized else SORTS[sort]
    columns = ordered(sort, direction, sort_column)
    order = [*columns, '-kind'] if sort == 'index' else ['-kind', *columns]
    order += ['name_sort_key', 'name_key', 'id']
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
    first_order = []
    for column, (field, group_direction) in zip(columns, grouping):
        key = SORTS[field] if field in ('name', 'owner') else column
        terms = ordered(field, group_direction, key)
        if key != column or field == 'index':
            terms.append(column)
        if not grouped_order:
            first_order = terms
        grouped_order.extend(terms)
    first_level = rows.values('group_key').annotate(count=Count('pk'))
    aliases = {f'first_{i}': Min(term.lstrip('-')) for i, term in enumerate(first_order) if term.lstrip('-') != 'group_key'}
    first_level = first_level.alias(**aliases).order_by(*[
        term if term.lstrip('-') == 'group_key' else ('-' if term.startswith('-') else '') + f'first_{i}'
        for i, term in enumerate(first_order)
    ])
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


def parent_folder(value, *, lock=False, library='learning', user=None):
    if value is None or value == '':
        return None
    try:
        identity = UUID(str(value))
    except (ValueError, TypeError):
        raise ValidationError({'parent': '文件夹标识无效'}) from None
    rows = LearningItem.active().filter(library=library)
    if user is not None:
        rows = permitted_learning(rows, user)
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
    return can(user, 'resources') or (user.is_authenticated and item.owner_id == user.pk and all(
        policy.audience == 'all' and not policy.download_password for policy in policy_chain(item)))


@transaction.atomic
def move_item(user, identity, destination, *, library='learning'):
    rows = LearningItem.active().filter(library=library)
    initial = rows.filter(pk=identity).first()
    if initial is None:
        raise Http404()
    if not can_manage(user, initial) or not permitted_learning(rows, user).filter(pk=identity).exists():
        raise PermissionDenied()
    parents = {}
    if initial.kind == LearningItem.Kind.FOLDER:
        # Serialize folder moves before inspecting the ancestor chain.
        parents = dict(rows.filter(kind=LearningItem.Kind.FOLDER).order_by('pk')
                       .select_for_update().values_list('pk', 'parent_id'))
    item = rows.select_for_update().filter(pk=identity).first()
    if item is None:
        raise Http404()
    target = parent_folder(destination, lock=True, library=library, user=user)
    target_id = target.pk if target else None
    ancestor, visited = target_id, set()
    while parents and ancestor is not None:
        if ancestor == identity or ancestor in visited:
            raise ValidationError('不能把文件夹移入自身或它的子文件夹')
        visited.add(ancestor)
        ancestor = parents.get(ancestor)
    if item.parent_id != target_id:
        from .invoice_policy import guard_move
        guard_move(item,target)
        if item.kind == LearningItem.Kind.FILE and target is not None:
            active_rule = effective_folder_rule(target)['rule']
            if active_rule is not None:
                validate_filename_against_rule(active_rule, item.name, allow_attachment_tag=is_attachment_file(item))
        item.parent = target
        item.save(update_fields=['parent', 'updated_at'])
    return item


def item_data(item, user, *, parent_indicators=None, parent_rule=None):
    mime = preview_type(item)
    return {'id': str(item.pk), 'kind': item.kind, 'name': item.name,
            'size': getattr(item, 'display_size', item.size), 'index_number': item.index_number,
            'version': item.version, 'description': item.description,
            'created_at': item.created_at.isoformat(), 'owner': item.owner.username if item.owner else '', 'owner_id': item.owner_id,
            'updated_at': item.updated_at.isoformat(), 'file_type': getattr(item, 'file_type', ''),
            'group_key': getattr(item, 'group_key', ''),
            'can_manage': can_manage(user, item), 'preview': mime.split('/')[0] if mime else '',
            'review_status': item.review_status, 'review_label': item.get_review_status_display(),
            **policy_indicators(item, parent_indicators=parent_indicators),
            **folder_rule_indicators(item, parent_effective=parent_rule),
            **({'audience': item.audience} if can(user, 'resources') else {})}


def preview_type(item):
    return PREVIEW_TYPES.get(Path(item.name).suffix.lower()) if item.kind == LearningItem.Kind.FILE else None


def learning_path(item):
    return settings.RUNTIME_ROOT / 'learning' / (item.pk.hex + '.blob')


def insert_item(user, folder, name, upload=None, *, index_number='', library='learning', version='', description='',
                rule_mode=None, folder_rule=None):
    is_file = upload is not None
    item = LearningItem(owner=user, parent=folder, name=name, name_key=name.casefold(), library=library,
                        index_number=index_number, version=version, description=description,
                        rule_mode=LearningItem.RuleMode.INHERIT if is_file else (rule_mode or LearningItem.RuleMode.INHERIT),
                        folder_rule=None if is_file else folder_rule,
                        kind=LearningItem.Kind.FILE if is_file else LearningItem.Kind.FOLDER)
    def persist():
        with transaction.atomic():
            if folder and not LearningItem.active().select_for_update().filter(pk=folder.pk, library=library).first():
                raise IntegrityError('Learning folder is no longer active')
            item.save(force_insert=True)

    if upload is not None:
        item.size = upload.size
        from .invoice_policy import direct
        if not direct(user,folder):
            item.review_status = UploadSubmission.Status.PENDING
        store_upload(learning_path(item), upload, persist)
    else:
        persist()
    return item
