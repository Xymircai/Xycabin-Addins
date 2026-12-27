"""Reusable folder naming rules, nested hierarchy priority, and filename validation."""

from collections import defaultdict
from datetime import datetime
from pathlib import Path
import re
from uuid import UUID

from django.core.exceptions import ValidationError
from django.db.models import Count
from django.utils import timezone

from .models import Category, FolderRule, LearningItem, Resource

FIELD_TYPES = ('text', 'date', 'number')
FIELD_TYPE_LABELS = {'text': '普通文本', 'date': '日期', 'number': '数字/金额'}
DEFAULT_SEPARATOR = '—'
FORBIDDEN_NAME_CHARS = set('/\\:*?"<>|')
FORBIDDEN_SEP_CHARS = FORBIDDEN_NAME_CHARS | {'.'}
EXTENSION_RE = re.compile(r'[a-z0-9]+(?:\.[a-z0-9]+)*')
NUMBER_RE = re.compile(r'^\d+(?:,\d{3})*(?:\.\d{1,4})?$')
DATE_FORMATS = ('%Y%m%d', '%Y-%m-%d', '%Y.%m.%d', '%Y年%m月%d日')


def _has_control_chars(value):
    return any(ord(ch) < 32 or ord(ch) == 127 for ch in value)


def clean_separator(value):
    if value is None:
        return DEFAULT_SEPARATOR
    if not isinstance(value, str):
        raise ValidationError({'separator': '请填写有效的连接符'})
    if not 1 <= len(value) <= 4 or _has_control_chars(value) or any(ch in FORBIDDEN_SEP_CHARS for ch in value):
        raise ValidationError({'separator': '连接符须为 1 至 4 个常规字符，不能包含点号、斜杠或非法文件名字符'})
    return value


def clean_extensions(raw):
    if raw is None or raw == '' or raw == []:
        return []
    if isinstance(raw, str):
        items = [part for part in re.split(r'[,，;\s；]+', raw.strip()) if part]
    elif isinstance(raw, list):
        items = raw
    else:
        raise ValidationError({'allowed_extensions': '请填写有效的文件后缀列表'})
    if len(items) > 80:
        raise ValidationError({'allowed_extensions': '允许的文件后缀最多填写 80 个'})
    normalized = []
    for item in items:
        ext = item.strip().lower().lstrip('.') if isinstance(item, str) else ''
        if not ext or len(ext) > 32 or not EXTENSION_RE.fullmatch(ext):
            raise ValidationError({'allowed_extensions': '文件后缀只能包含英文字母、数字和分隔多段后缀的点（例如 pdf、xlsx）'})
        if ext not in normalized:
            normalized.append(ext)
    return normalized


def clean_fields(raw):
    if not isinstance(raw, list) or not 1 <= len(raw) <= 12:
        raise ValidationError({'fields': '请至少设置 1 个、最多 12 个命名字段'})
    cleaned = []
    seen_labels = set()
    seen_keys = set()
    for index, entry in enumerate(raw, 1):
        if not isinstance(entry, dict):
            raise ValidationError({'fields': '字段定义格式无效'})
        label = entry.get('label', '')
        if not isinstance(label, str):
            raise ValidationError({'fields': f'第 {index} 个字段缺少名称'})
        label = label.strip()
        if not 1 <= len(label) <= 30 or _has_control_chars(label):
            raise ValidationError({'fields': f'第 {index} 个字段名称须为 1 至 30 个常规字符'})
        label_key = label.casefold()
        if label_key in seen_labels:
            raise ValidationError({'fields': f'字段名称「{label}」重复，请使用不同名称'})
        seen_labels.add(label_key)
        field_type = entry.get('field_type', 'text')
        if not isinstance(field_type, str) or field_type not in FIELD_TYPES:
            raise ValidationError({'fields': f'字段「{label}」的格式类型无效'})
        required = bool(entry.get('required', True))
        placeholder = entry.get('placeholder', '')
        if placeholder is None:
            placeholder = ''
        if not isinstance(placeholder, str) or len(placeholder.strip()) > 60 or _has_control_chars(placeholder):
            raise ValidationError({'fields': f'字段「{label}」的填写提示最多 60 个常规字符'})
        placeholder = placeholder.strip()
        raw_key = entry.get('key', '')
        key = raw_key.strip() if isinstance(raw_key, str) else ''
        if not re.fullmatch(r'f[0-9]{1,3}', key) or key in seen_keys:
            candidate = index
            while f'f{candidate}' in seen_keys:
                candidate += 1
            key = f'f{candidate}'
        seen_keys.add(key)
        cleaned.append({
            'key': key,
            'label': label,
            'required': required,
            'field_type': field_type,
            'placeholder': placeholder,
        })
    if not any(item['required'] for item in cleaned):
        raise ValidationError({'fields': '至少需要将一个命名字段设为必填'})
    return cleaned


def validate_rule_payload(data, *, exclude_id=None):
    if not isinstance(data, dict):
        raise ValidationError('请提交有效的规则配置')
    raw_name = data.get('name', '')
    if not isinstance(raw_name, str):
        raise ValidationError({'name': '请填写规则名称'})
    name = raw_name.strip()
    if not 1 <= len(name) <= 80 or _has_control_chars(name):
        raise ValidationError({'name': '规则名称须为 1 至 80 个常规字符'})
    duplicates = FolderRule.objects.filter(name_key=name.casefold())
    if exclude_id is not None:
        duplicates = duplicates.exclude(pk=exclude_id)
    if duplicates.exists():
        raise ValidationError({'name': '已存在同名规则，请换一个名称'})
    raw_desc = data.get('description', '')
    if raw_desc is None:
        raw_desc = ''
    if not isinstance(raw_desc, str) or len(raw_desc.strip()) > 240 or _has_control_chars(raw_desc):
        raise ValidationError({'description': '规则说明最多 240 个常规字符'})
    return {
        'name': name,
        'description': raw_desc.strip(),
        'separator': clean_separator(data.get('separator')),
        'allowed_extensions': clean_extensions(data.get('allowed_extensions')),
        'fields': clean_fields(data.get('fields')),
    }


def valid_date_value(value):
    for fmt in DATE_FORMATS:
        try:
            parsed = datetime.strptime(value, fmt)
        except ValueError:
            continue
        if 1900 <= parsed.year <= 2100:
            return True
    return False


def valid_number_value(value):
    return bool(NUMBER_RE.fullmatch(value))


def validate_field_value(field, raw_value, separator):
    value = raw_value.strip() if isinstance(raw_value, str) else ''
    label = field['label']
    if not value:
        if field.get('required'):
            raise ValidationError({'rule_values': f'请填写必填字段「{label}」'})
        return ''
    if len(value) > 60 or _has_control_chars(value) or any(ch in FORBIDDEN_NAME_CHARS for ch in value):
        raise ValidationError({'rule_values': f'字段「{label}」须为 1 至 60 个合法文件名字符'})
    if separator and separator in value:
        if field.get('field_type') == 'date' and separator == '-':
            raise ValidationError({'rule_values': f'字段「{label}」不能包含连接符「-」，日期请改用 YYYYMMDD 或 YYYY.MM.DD 格式'})
        raise ValidationError({'rule_values': f'字段「{label}」不能包含连接符「{separator}」'})
    field_type = field.get('field_type', 'text')
    if field_type == 'date' and not valid_date_value(value):
        hint = '20261222 或 2026.12.22' if separator == '-' else '20261222 或 2026-12-22'
        raise ValidationError({'rule_values': f'字段「{label}」请填写有效日期（例如 {hint}）'})
    if field_type == 'number' and not valid_number_value(value):
        raise ValidationError({'rule_values': f'字段「{label}」请填写有效数字或金额（例如 1280 或 1280.50）'})
    return value


def _field_value_matches(field, value, separator):
    try:
        return bool(validate_field_value(field, value, separator))
    except ValidationError:
        return False


def split_filename_extension(filename, allowed_extensions=None):
    name = Path(filename).name
    lowered = name.lower()
    for ext in sorted(allowed_extensions or (), key=len, reverse=True):
        suffix = '.' + ext
        if lowered.endswith(suffix) and len(name) > len(suffix):
            return name[:-len(suffix)], suffix, ext
    suffix = Path(name).suffix
    if suffix and len(name) > len(suffix):
        return name[:-len(suffix)], suffix.lower(), suffix.lower().lstrip('.')
    return name, '', ''


def check_allowed_extension(rule, filename):
    stem, ext_dot, ext = split_filename_extension(filename, rule.allowed_extensions)
    if rule.allowed_extensions and ext not in rule.allowed_extensions:
        formats = '、'.join('.' + item for item in rule.allowed_extensions)
        raise ValidationError({'file': f'当前文件夹规则「{rule.name}」仅接收 {formats} 格式的文件'})
    return stem, ext_dot, ext


def rule_format_summary(rule):
    parts = [f"{item['label']}{'（选填）' if not item.get('required') else ''}" for item in rule.fields]
    return rule.separator.join(parts)


def rule_example_filename(rule, *, include_optional=True):
    samples = []
    for item in rule.fields:
        if not include_optional and not item.get('required'):
            continue
        ftype = item.get('field_type', 'text')
        if ftype == 'date':
            samples.append('20261222')
        elif ftype == 'number':
            samples.append('1280.50')
        else:
            samples.append(item['label'])
    ext = '.' + rule.allowed_extensions[0] if rule.allowed_extensions else '.pdf'
    return rule.separator.join(samples) + ext


def rule_full_summary(rule):
    fmt = rule_format_summary(rule)
    types = '、'.join(ext.upper() for ext in rule.allowed_extensions) if rule.allowed_extensions else '不限类型'
    return f'{fmt} ｜ {types}'


def compose_filename(rule, original_filename, values, *, max_length=160):
    _, ext_dot, _ = check_allowed_extension(rule, original_filename)
    if isinstance(values, list):
        if len(values) != len(rule.fields):
            raise ValidationError({'rule_values': '提交的命名字段数量与规则不一致'})
        raw_values = values
    elif isinstance(values, dict):
        raw_values = [values.get(item['key'], values.get(item['label'], '')) for item in rule.fields]
    else:
        raise ValidationError({'rule_values': '请按文件夹命名规则填写字段'})
    parts = []
    for field, raw in zip(rule.fields, raw_values):
        cleaned = validate_field_value(field, raw, rule.separator)
        if cleaned:
            parts.append(cleaned)
    if not parts:
        raise ValidationError({'rule_values': '请至少填写一项有效的命名字段'})
    composed = rule.separator.join(parts) + ext_dot
    if not 0 < len(composed) <= max_length or composed in ('.', '..'):
        raise ValidationError({'name': f'按规则生成的文件名超过 {max_length} 个字符限制，请精简字段内容'})
    return composed


def is_single_required_rule(rule):
    return bool(rule and sum(1 for item in (rule.fields or []) if item.get('required')) == 1)


def format_upload_stamp(dt=None):
    local_dt = timezone.localtime(dt) if dt is not None else timezone.localtime()
    return local_dt.strftime('%Y-%m-%d—%H.%M')


def extract_auto_timestamp_suffix(stem, rule):
    if not stem or not rule:
        return stem or '', ''
    sep = rule.separator or DEFAULT_SEPARATOR
    match = re.search(re.escape(sep) + r'(\d{4}-\d{2}-\d{2}—\d{2}\.\d{2}（\d+）)$', stem)
    if not match:
        return stem, ''
    return stem[:match.start()], match.group(0)


def strip_auto_timestamp_suffix(stem, rule):
    return extract_auto_timestamp_suffix(stem, rule)[0]


def clean_attachment_tag(tag, rule=None):
    sep = (rule.separator if rule else None) or DEFAULT_SEPARATOR
    text = str(tag or '').strip()
    while sep and text.startswith(sep):
        text = text[len(sep):].lstrip()
    text = text.lstrip('—-_－·• ')
    text = re.sub(r'[\\/:*?"<>|（）()\r\n\t]+', '', text).strip()
    while sep and text.endswith(sep):
        text = text[:-len(sep)].rstrip()
    return text[:20]


def extract_attachment_suffix(stem, rule, *, allow_custom=False):
    if not stem or not rule:
        return stem or '', ''
    sep = rule.separator or DEFAULT_SEPARATOR
    match = re.search(re.escape(sep) + r'((?:附件|行程单)(?:（[^）]{1,24}）)?)$', stem)
    if match:
        return stem[:match.start()], match.group(0)
    if allow_custom:
        idx = stem.rfind(sep)
        if idx > 0:
            tail = stem[idx + len(sep):]
            if 1 <= len(tail) <= 24:
                return stem[:idx], stem[idx:]
    return stem, ''


def strip_attachment_suffix(stem, rule):
    return extract_attachment_suffix(stem, rule)[0]


def is_attachment_file(item):
    if item is None:
        return False
    from .models import InvoiceRecord
    key = f'res:{item.slug}' if isinstance(item, Resource) else f'file:{item.pk}'
    return InvoiceRecord.objects.filter(document__published=key, kind='attachment').exists()


def allocate_attachment_filename(rule, original_filename, values, existing_keys=(), *, tag='', dt=None, max_length=160):
    composed = compose_filename(rule, original_filename, values, max_length=max_length)
    stem, ext_dot, _ = split_filename_extension(composed, rule.allowed_extensions)
    sep = rule.separator or DEFAULT_SEPARATOR
    clean_tag = clean_attachment_tag(tag, rule)
    att_suffix = sep + (clean_tag or '行程单')
    base = stem[:max(1, max_length - len(att_suffix) - len(ext_dot))] + att_suffix
    candidate = base + ext_dot
    used = {str(key).casefold() for key in (existing_keys or ()) if key}
    if candidate.casefold() not in used:
        return candidate
    prefix = f'{sep}{format_upload_stamp(dt)}'
    for seq in range(1, 100000):
        tail = f'{prefix}（{seq}）{ext_dot}'
        head = base[:max(1, max_length - len(tail))]
        cand = head + tail
        if cand.casefold() not in used:
            return cand
    raise ValidationError({'name': '当前分钟内同名附件数量过多，请稍后重试'})


def allocate_unique_rule_filename(rule, original_filename, values, existing_keys=(), *, dt=None, max_length=160,
                                  preserved_suffix=''):
    composed = compose_filename(rule, original_filename, values, max_length=max_length)
    used = {str(key).casefold() for key in (existing_keys or ()) if key}
    if composed.casefold() not in used:
        return composed
    stem, ext_dot, _ = split_filename_extension(composed, rule.allowed_extensions)
    if preserved_suffix:
        head = stem[:max(1, max_length - len(preserved_suffix) - len(ext_dot))]
        candidate = head + preserved_suffix + ext_dot
        if candidate.casefold() not in used:
            return candidate
    sep = rule.separator or DEFAULT_SEPARATOR
    prefix = f'{sep}{format_upload_stamp(dt)}'
    for seq in range(1, 100000):
        tail = f'{prefix}（{seq}）{ext_dot}'
        head = stem[:max(1, max_length - len(tail))]
        candidate = head + tail
        if candidate.casefold() not in used:
            return candidate
    raise ValidationError({'name': '当前分钟内同名文件数量过多，请稍后重试'})


def next_timestamp_collision_name(rule, filename, existing_keys=(), *, dt=None, max_length=160):
    stem, ext_dot, _ = split_filename_extension(filename, rule.allowed_extensions if rule else None)
    base_stem = strip_auto_timestamp_suffix(stem, rule) if rule else stem
    sep = (rule.separator if rule else None) or DEFAULT_SEPARATOR
    used = {str(key).casefold() for key in (existing_keys or ()) if key}
    prefix = f'{sep}{format_upload_stamp(dt)}'
    for seq in range(1, 100000):
        tail = f'{prefix}（{seq}）{ext_dot}'
        head = base_stem[:max(1, max_length - len(tail))]
        candidate = head + tail
        if candidate.casefold() not in used:
            return candidate
    raise ValidationError({'name': '当前分钟内同名文件数量过多，请稍后重试'})


def _stem_matches_rule(rule, stem):
    if not stem or not stem.strip():
        return False, f'文件名不符合文件夹规则「{rule.name}」（格式：{rule_format_summary(rule)}）'
    parts = stem.split(rule.separator)
    if any(not part or part != part.strip() for part in parts):
        return False, f'文件名包含空白分隔段，不符合文件夹规则「{rule.name}」（格式：{rule_format_summary(rule)}）'
    fields = rule.fields
    n, m = len(fields), len(parts)
    if m > n:
        return False, f'文件名分段过多，不符合文件夹规则「{rule.name}」（格式：{rule_format_summary(rule)}）'
    dp = [[False] * (m + 1) for _ in range(n + 1)]
    dp[0][0] = True
    for i in range(1, n + 1):
        field = fields[i - 1]
        for j in range(m + 1):
            if not field.get('required') and dp[i - 1][j]:
                dp[i][j] = True
            if j > 0 and dp[i - 1][j - 1] and _field_value_matches(field, parts[j - 1], rule.separator):
                dp[i][j] = True
    if not dp[n][m]:
        return False, f'文件名不符合文件夹规则「{rule.name}」（期望格式：{rule_format_summary(rule)}）'
    return True, ''


def validate_filename_against_rule(rule, filename, *, allow_attachment_tag=False):
    stem, _, _ = check_allowed_extension(rule, filename)
    no_ts = strip_auto_timestamp_suffix(stem, rule)
    # Only the legacy suffix is implicit for ordinary uploads. A new attachment
    # must be identified as such before its extra segment can pass validation.
    base = strip_attachment_suffix(no_ts, rule)
    if not allow_attachment_tag and no_ts.endswith((rule.separator or DEFAULT_SEPARATOR) + '行程单'):
        base = no_ts
    ok, err = _stem_matches_rule(rule, base)
    if not ok and allow_attachment_tag:
        alt, custom_tail = extract_attachment_suffix(no_ts, rule, allow_custom=True)
        if custom_tail and _stem_matches_rule(rule, alt)[0]:
            ok = True
    if not ok:
        raise ValidationError({'name': err})
    return filename


def folder_depth(folder):
    depth = 0
    current = folder
    visited = set()
    while current is not None and current.pk not in visited:
        visited.add(current.pk)
        depth += 1
        current = current.parent
    return depth


def effective_folder_rule(folder):
    """Resolve highest-priority rule by walking deepest folder -> root."""
    if folder is None:
        return {'rule': None, 'source_folder': None, 'status': '', 'level': 0, 'current_level': 0}
    chain = []
    current = folder
    visited = set()
    while current is not None and current.pk not in visited:
        visited.add(current.pk)
        chain.append(current)
        current = current.parent
    current_level = len(chain)
    for offset, node in enumerate(chain):
        node_level = current_level - offset
        if node.rule_mode == LearningItem.RuleMode.CUSTOM and node.folder_rule_id:
            return {
                'rule': node.folder_rule,
                'source_folder': node,
                'status': 'direct' if offset == 0 else 'inherited',
                'level': node_level,
                'current_level': current_level,
            }
        if node.rule_mode == LearningItem.RuleMode.NONE:
            return {
                'rule': None,
                'source_folder': node,
                'status': 'disabled' if offset == 0 else '',
                'level': node_level,
                'current_level': current_level,
            }
    return {'rule': None, 'source_folder': None, 'status': '', 'level': 0, 'current_level': current_level}


def folder_rule_indicators(item, *, parent_effective=None):
    if item is None or item.kind != LearningItem.Kind.FOLDER:
        return {}
    if parent_effective is None:
        parent_effective = effective_folder_rule(item.parent)
    parent_rule = parent_effective.get('rule')
    current_level = parent_effective.get('current_level', 0) + 1
    if item.rule_mode == LearningItem.RuleMode.CUSTOM and item.folder_rule_id:
        rule = item.folder_rule
        return {
            'rule_mode': item.rule_mode,
            'rule_status': 'direct',
            'rule_id': str(rule.pk),
            'rule_name': rule.name,
            'rule_summary': rule_full_summary(rule),
            'rule_source_name': item.name,
            'rule_level': current_level,
        }
    if item.rule_mode == LearningItem.RuleMode.NONE:
        return {
            'rule_mode': item.rule_mode,
            'rule_status': 'disabled' if parent_rule is not None else '',
            'rule_id': '',
            'rule_name': '',
            'rule_summary': '',
            'rule_source_name': item.name,
            'rule_level': current_level,
        }
    if parent_rule is not None:
        source = parent_effective.get('source_folder')
        return {
            'rule_mode': item.rule_mode,
            'rule_status': 'inherited',
            'rule_id': str(parent_rule.pk),
            'rule_name': parent_rule.name,
            'rule_summary': rule_full_summary(parent_rule),
            'rule_source_name': source.name if source else '',
            'rule_level': parent_effective.get('level', 0),
        }
    return {
        'rule_mode': item.rule_mode,
        'rule_status': '',
        'rule_id': '',
        'rule_name': '',
        'rule_summary': '',
        'rule_source_name': '',
        'rule_level': 0,
    }


def rule_payload(rule, *, folder_count=None):
    data = {
        'id': str(rule.pk),
        'name': rule.name,
        'description': rule.description,
        'separator': rule.separator,
        'allowed_extensions': list(rule.allowed_extensions or []),
        'fields': list(rule.fields or []),
        'format_summary': rule_format_summary(rule),
        'summary': rule_full_summary(rule),
        'example': rule_example_filename(rule, include_optional=True),
        'example_required': rule_example_filename(rule, include_optional=False),
        'single_required': is_single_required_rule(rule),
        'created_at': rule.created_at.isoformat(),
        'updated_at': rule.updated_at.isoformat(),
    }
    if folder_count is not None:
        data['folder_count'] = folder_count
    return data


def active_rule_payload(folder, *, effective=None):
    info = effective if effective is not None else effective_folder_rule(folder)
    rule = info.get('rule')
    if rule is None:
        return None
    source = info.get('source_folder')
    return {
        **rule_payload(rule),
        'status': info['status'],
        'level': info['level'],
        'current_level': info['current_level'],
        'source_folder_id': str(source.pk) if source else '',
        'source_folder_name': source.name if source else '',
    }


def available_rule_choices():
    return [
        {
            'id': str(rule.pk),
            'name': rule.name,
            'summary': rule_full_summary(rule),
            'format_summary': rule_format_summary(rule),
        }
        for rule in FolderRule.objects.all()
    ]


def parse_folder_rule_assignment(data):
    mode = data.get('rule_mode', LearningItem.RuleMode.INHERIT)
    if mode is None or mode == '':
        mode = LearningItem.RuleMode.INHERIT
    if not isinstance(mode, str) or mode not in LearningItem.RuleMode.values:
        raise ValidationError({'rule_mode': '请选择有效的文件夹规则方式'})
    if mode != LearningItem.RuleMode.CUSTOM:
        return mode, None
    raw_id = data.get('folder_rule_id')
    if not raw_id:
        raise ValidationError({'folder_rule_id': '请选择要应用的规则文件夹模板'})
    try:
        rule_id = UUID(str(raw_id))
    except (ValueError, TypeError):
        raise ValidationError({'folder_rule_id': '规则模板标识无效'}) from None
    rule = FolderRule.objects.filter(pk=rule_id).first()
    if rule is None:
        raise ValidationError({'folder_rule_id': '所选规则模板不存在或已被删除'})
    return mode, rule


def next_duplicate_rule_name(source_name):
    base = (source_name or '').strip() or '规则文件夹'
    existing = set(FolderRule.objects.select_for_update().values_list('name_key', flat=True))
    for index in range(1, 1000):
        suffix = ' 副本' if index == 1 else f' 副本 {index}'
        prefix = base[:max(1, 80 - len(suffix))].rstrip() or base[:1]
        candidate = f'{prefix}{suffix}'
        if candidate.casefold() not in existing:
            return candidate
    raise ValidationError({'name': '同名规则副本数量过多，请先清理或手动修改名称'})


def duplicate_rule(rule, *, created_by=None):
    name = next_duplicate_rule_name(rule.name)
    fields = [
        {
            'key': f'f{idx}',
            'label': item['label'],
            'required': bool(item.get('required', True)),
            'field_type': item.get('field_type', 'text'),
            'placeholder': item.get('placeholder', ''),
        }
        for idx, item in enumerate(rule.fields or [], 1)
    ]
    return FolderRule.objects.create(
        name=name,
        description=rule.description,
        separator=rule.separator,
        allowed_extensions=list(rule.allowed_extensions or []),
        fields=fields,
        created_by=created_by,
    )


def _library_metadata():
    defaults = {'learning': '启学指南', 'skills': 'Skill仓库', 'tools': '效率工具'}
    names = dict(defaults)
    order = {'learning': 0, 'skills': 1, 'tools': 2}
    for idx, (slug, name) in enumerate(Category.objects.order_by('position', 'id').values_list('slug', 'name'), start=10):
        if slug == 'addins':
            continue
        names[slug] = name
        order.setdefault(slug, idx)
    return names, order


def list_folders_for_rule(rule):
    all_folders = list(
        LearningItem.active()
        .filter(kind=LearningItem.Kind.FOLDER)
        .select_related('folder_rule')
        .order_by('library', 'name_sort_key', 'id')
    )
    by_id = {row.pk: row for row in all_folders}
    children_by_parent = defaultdict(list)
    roots_by_lib = defaultdict(list)
    for row in all_folders:
        if row.parent_id and row.parent_id in by_id and by_id[row.parent_id].library == row.library:
            children_by_parent[row.parent_id].append(row)
        else:
            roots_by_lib[row.library].append(row)

    file_counts = defaultdict(int)
    for parent_id, total in (
        LearningItem.active()
        .filter(kind=LearningItem.Kind.FILE, parent_id__isnull=False)
        .values_list('parent_id')
        .annotate(total=Count('pk'))
    ):
        file_counts[parent_id] += total
    for folder_id, total in (
        Resource.objects.filter(trashed_at__isnull=True, library_folder_id__isnull=False)
        .values_list('library_folder_id')
        .annotate(total=Count('pk'))
    ):
        file_counts[folder_id] += total

    lib_names, lib_order = _library_metadata()
    sorted_libs = sorted(roots_by_lib.keys(), key=lambda slug: (lib_order.get(slug, 9999), slug))

    entries = []
    libraries = []
    direct_count = 0
    inherited_count = 0
    target_id = str(rule.pk)
    visited = set()

    def walk(node, lib_slug, lib_label, path_parts, parent_eff):
        nonlocal direct_count, inherited_count
        if node.pk in visited:
            return
        visited.add(node.pk)
        depth = len(path_parts) + 1
        current_path = [*path_parts, node.name]
        parent_rule, parent_source, parent_level = parent_eff
        if node.rule_mode == LearningItem.RuleMode.CUSTOM and node.folder_rule_id:
            eff_rule, eff_source, eff_level, eff_status = node.folder_rule, node, depth, 'direct'
        elif node.rule_mode == LearningItem.RuleMode.NONE:
            eff_rule, eff_source, eff_level = None, node, depth
            eff_status = 'disabled' if parent_rule is not None else ''
        elif parent_rule is not None:
            eff_rule, eff_source, eff_level, eff_status = parent_rule, parent_source, parent_level, 'inherited'
        else:
            eff_rule, eff_source, eff_level, eff_status = None, None, 0, ''

        eff_rule_id = str(eff_rule.pk) if eff_rule else ''
        if eff_rule_id == target_id:
            if eff_status == 'direct':
                direct_count += 1
            elif eff_status == 'inherited':
                inherited_count += 1

        children = children_by_parent.get(node.pk, [])
        entries.append({
            'id': str(node.pk),
            'name': node.name,
            'library': lib_slug,
            'library_name': lib_label,
            'parent_id': str(node.parent_id) if node.parent_id and node.parent_id in by_id else '',
            'depth': depth,
            'path': ' / '.join(current_path),
            'parent_path': ' / '.join(path_parts),
            'rule_mode': node.rule_mode,
            'folder_rule_id': str(node.folder_rule_id) if node.folder_rule_id else '',
            'folder_rule_name': node.folder_rule.name if node.folder_rule_id else '',
            'effective_rule_id': eff_rule_id,
            'effective_rule_name': eff_rule.name if eff_rule else '',
            'effective_status': eff_status,
            'effective_source_id': str(eff_source.pk) if eff_source else '',
            'effective_source_name': eff_source.name if eff_source else '',
            'effective_level': eff_level,
            'child_folder_count': len(children),
            'file_count': file_counts.get(node.pk, 0),
        })
        next_eff = (eff_rule, eff_source, eff_level)
        for child in children:
            walk(child, lib_slug, lib_label, current_path, next_eff)

    for lib_slug in sorted_libs:
        lib_label = lib_names.get(lib_slug, lib_slug)
        before_len = len(entries)
        for root in roots_by_lib[lib_slug]:
            walk(root, lib_slug, lib_label, [], (None, None, 0))
        lib_rows = entries[before_len:]
        libraries.append({
            'id': lib_slug,
            'name': lib_label,
            'folder_count': len(lib_rows),
            'active_count': sum(1 for row in lib_rows if row['effective_rule_id'] == target_id),
        })

    return {
        'rule': rule_payload(rule, folder_count=direct_count),
        'summary': {
            'direct_count': direct_count,
            'inherited_count': inherited_count,
            'effective_count': direct_count + inherited_count,
            'total_folders': len(entries),
        },
        'libraries': libraries,
        'folders': entries,
    }


def _parse_folder_id_list(data, field_name):
    raw = data.get(field_name, [])
    if raw is None:
        return []
    if not isinstance(raw, list):
        raise ValidationError({field_name: '文件夹标识列表格式无效'})
    seen = []
    seen_set = set()
    for value in raw:
        try:
            parsed = UUID(str(value))
        except (ValueError, TypeError):
            raise ValidationError({field_name: '包含无效的文件夹标识'}) from None
        if parsed not in seen_set:
            seen_set.add(parsed)
            seen.append(parsed)
    return seen


def apply_rule_folder_changes(rule, data):
    if not isinstance(data, dict):
        raise ValidationError('请提交有效的文件夹变更数据')
    apply_ids = _parse_folder_id_list(data, 'apply_ids')
    remove_ids = _parse_folder_id_list(data, 'remove_ids')
    restore_ids = _parse_folder_id_list(data, 'restore_inherit_ids')
    apply_set, remove_set, restore_set = set(apply_ids), set(remove_ids), set(restore_ids)
    if (apply_set & remove_set) or (apply_set & restore_set) or (remove_set & restore_set):
        raise ValidationError('同一文件夹不能同时出现在应用、恢复继承和移除列表中')
    total_requested = len(apply_set) + len(remove_set) + len(restore_set)
    if total_requested > 500:
        raise ValidationError('单次最多批量调整 500 个文件夹，请分批操作')
    if total_requested == 0:
        return {'applied': 0, 'removed': 0, 'restored': 0, 'unchanged': 0}

    all_active = list(
        LearningItem.active()
        .filter(kind=LearningItem.Kind.FOLDER)
        .select_for_update()
    )
    by_id = {row.pk: row for row in all_active}
    rule_ids = {row.folder_rule_id for row in all_active if row.folder_rule_id}
    rule_names = dict(FolderRule.objects.filter(pk__in=rule_ids).values_list('pk', 'name')) if rule_ids else {}
    missing = (apply_set | remove_set | restore_set) - by_id.keys()
    if missing:
        raise ValidationError('部分文件夹已不存在或已移入回收站，请刷新后重试')

    for fid in remove_set:
        item = by_id[fid]
        if item.rule_mode == LearningItem.RuleMode.CUSTOM and item.folder_rule_id and item.folder_rule_id != rule.pk:
            other_name = rule_names.get(item.folder_rule_id, '')
            raise ValidationError(f'文件夹「{item.name}」当前使用其他规则「{other_name}」，不能从本规则移除')

    planned_mode = {fid: row.rule_mode for fid, row in by_id.items()}
    planned_rule = {fid: row.folder_rule_id for fid, row in by_id.items()}

    for fid in apply_set:
        planned_mode[fid] = LearningItem.RuleMode.CUSTOM
        planned_rule[fid] = rule.pk
    for fid in restore_set:
        planned_mode[fid] = LearningItem.RuleMode.INHERIT
        planned_rule[fid] = None
    for fid in remove_set:
        planned_mode[fid] = LearningItem.RuleMode.INHERIT
        planned_rule[fid] = None

    def depth_of(fid):
        depth = 0
        cur = fid
        seen = set()
        while cur and cur in by_id and cur not in seen:
            seen.add(cur)
            depth += 1
            cur = by_id[cur].parent_id
        return depth

    def planned_ancestor_rule(fid):
        cur = by_id[fid].parent_id
        seen = {fid}
        while cur and cur in by_id and cur not in seen:
            seen.add(cur)
            mode = planned_mode[cur]
            if mode == LearningItem.RuleMode.CUSTOM and planned_rule[cur]:
                return planned_rule[cur]
            if mode == LearningItem.RuleMode.NONE:
                return None
            cur = by_id[cur].parent_id
        return None

    ordered_targets = sorted(remove_set | restore_set, key=depth_of)
    for fid in ordered_targets:
        anc_rule = planned_ancestor_rule(fid)
        if fid in remove_set:
            if anc_rule == rule.pk:
                planned_mode[fid] = LearningItem.RuleMode.NONE
                planned_rule[fid] = None
            elif anc_rule is not None and by_id[fid].rule_mode == LearningItem.RuleMode.NONE:
                planned_mode[fid] = LearningItem.RuleMode.NONE
                planned_rule[fid] = None
            else:
                planned_mode[fid] = LearningItem.RuleMode.INHERIT
                planned_rule[fid] = None
        else:
            if anc_rule == rule.pk:
                planned_mode[fid] = LearningItem.RuleMode.INHERIT
                planned_rule[fid] = None
            else:
                planned_mode[fid] = LearningItem.RuleMode.CUSTOM
                planned_rule[fid] = rule.pk

    applied = removed = restored = unchanged = 0
    for fid in apply_set | remove_set | restore_set:
        item = by_id[fid]
        new_mode = planned_mode[fid]
        new_rule_id = planned_rule[fid]
        if item.rule_mode == new_mode and item.folder_rule_id == new_rule_id:
            unchanged += 1
            continue
        item.rule_mode = new_mode
        item.folder_rule = rule if new_rule_id == rule.pk else None
        item.save(update_fields=['rule_mode', 'folder_rule', 'updated_at'])
        if fid in apply_set:
            applied += 1
        elif fid in remove_set:
            removed += 1
        else:
            restored += 1

    return {'applied': applied, 'removed': removed, 'restored': restored, 'unchanged': unchanged}
