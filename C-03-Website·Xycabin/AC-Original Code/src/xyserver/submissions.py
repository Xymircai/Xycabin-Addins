"""Private upload storage and publication into the existing resource catalog."""

from codecs import BOM_UTF16_BE, BOM_UTF16_LE, BOM_UTF8, getincrementaldecoder
from pathlib import Path
import re
from zipfile import is_zipfile

from django.conf import settings
from django.core.exceptions import ValidationError
from django.http import FileResponse, Http404

from .folder_rules import (allocate_unique_rule_filename, compose_filename, is_single_required_rule,
                           split_filename_extension, validate_filename_against_rule)
from .models import Category, Resource, SiteSettings, UploadSubmission
from site_core import display_version

from .services import NON_CATALOG_CATEGORIES, checked_version, text


SUBMISSION_TYPES = {
    'skills': ('md',),
    'tools': ('exe', 'py', 'bat', 'cmd', 'ps1', 'ahk', 'sh', 'vbs', 'js', 'zip'),
}
DETAIL_EXTENSIONS = {'exe', 'zip', 'md'}
NON_TEXT = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]')
EXTENSION = re.compile(r'[a-z0-9]+(?:\.[a-z0-9]+)*')
POLICY_KEY = 'submission_formats'
ATTACHMENT_LIMIT = 'attachment_max_mb'
DEFAULT_ATTACHMENT_MB = 250


def upload_details_required(name):
    return Path(name).suffix.lower().lstrip('.') in DETAIL_EXTENSIONS


def submission_formats():
    stored = SiteSettings.objects.filter(key=POLICY_KEY).values_list('data', flat=True).first() or {}
    value = {slug: stored.get(slug, list(default)) for slug, default in SUBMISSION_TYPES.items()}
    value[ATTACHMENT_LIMIT] = stored.get(ATTACHMENT_LIMIT, DEFAULT_ATTACHMENT_MB)
    return value


def validate_submission_formats(data):
    data = data.copy()
    formats = {}
    # Accept older configuration snapshots and clients which only send extensions.
    if ATTACHMENT_LIMIT in data:
        limit = data.pop(ATTACHMENT_LIMIT)
        if type(limit) is not int or not 0 <= limit <= (2 ** 53 - 1):
            raise ValidationError('文件附件单份上限须为非负整数，填 0 表示程序侧不限')
        formats[ATTACHMENT_LIMIT] = limit
    if set(data) != SUBMISSION_TYPES.keys():
        raise ValidationError('请设置 Skill 仓库和效率工具的投稿格式')
    for slug, values in data.items():
        if values is None:
            formats[slug] = None
            continue
        if not isinstance(values, list) or not 1 <= len(values) <= 80:
            raise ValidationError('指定格式时，请填写 1 至 80 个文件后缀')
        normalized = []
        for value in values:
            ext = value.strip().lower().removeprefix('.') if isinstance(value, str) else ''
            if len(ext) > 32 or not EXTENSION.fullmatch(ext):
                raise ValidationError('后缀只能包含英文字母、数字和分隔多段后缀的点')
            if ext not in normalized:
                normalized.append(ext)
        formats[slug] = normalized
    return formats


def submission_file_types(slug, formats=None):
    if formats is None:
        formats = submission_formats()
    return formats.get(slug, formats['tools']) if slug in SUBMISSION_TYPES else formats['tools']


def upload_categories():
    formats = submission_formats()
    return [{'id': category.slug, 'name': category.name, 'file_types': submission_file_types(category.slug, formats)}
            for category in Category.objects.filter(visible=True).exclude(slug__in=NON_CATALOG_CATEGORIES)]


def submission_data(item, review=False):
    resource = item.resource
    active = bool(resource and resource.trashed_at is None)
    published = active and resource.visible and resource.category.visible
    data = {
        'id': str(item.pk), 'title': item.title, 'version': display_version(item.version), 'description': item.description,
        'filename': item.filename, 'size': item.size, 'category': item.category_name, 'status': item.status,
        'status_label': item.get_status_display(),
        'review_note': item.review_note, 'created_at': item.created_at.isoformat(),
        'reviewed_at': item.reviewed_at.isoformat() if item.reviewed_at else None,
        'published_slug': resource.slug if published else '',
        'can_edit_guide': not review and active and item.status == UploadSubmission.Status.APPROVED,
    }
    if review:
        data['uploader'] = item.uploader_name
        data['review_download'] = f'/downloads/review/{item.pk}'
    return data


def storage_path(submission):
    return settings.RUNTIME_ROOT / 'submissions' / (submission.pk.hex + '.blob')


def valid_pe(upload):
    header = upload.read(64)
    if len(header) != 64 or header[:2] != b'MZ':
        return False
    offset = int.from_bytes(header[60:64], 'little')
    if not 64 <= offset <= upload.size - 4:
        return False
    upload.seek(offset)
    return upload.read(4) == b'PE\x00\x00'


def valid_text(upload):
    prefix = upload.read(3)
    encodings = ('utf-8', 'gb18030')
    if prefix.startswith((BOM_UTF16_LE, BOM_UTF16_BE)):
        encodings = ('utf-16',)
    elif prefix.startswith(BOM_UTF8):
        encodings = ('utf-8-sig',)
    for encoding in encodings:
        decoder = getincrementaldecoder(encoding)()
        try:
            if not any(NON_TEXT.search(decoder.decode(chunk)) for chunk in upload.chunks()):
                if not NON_TEXT.search(decoder.decode(b'', final=True)):
                    return True
        except UnicodeError:
            continue
    return False


def valid_content(kind, upload):
    if kind == 'exe':
        return valid_pe(upload)
    if kind == 'zip':
        return is_zipfile(upload)
    if kind in ('md', 'py', 'bat', 'cmd', 'ps1', 'ahk', 'sh', 'vbs', 'js'):
        return valid_text(upload)
    return True


def save_submission(user, fields, upload, *, target_folder=None, target_index='', folder_rule=None, rule_values=None):
    slug = text(fields, 'category', 48)
    category = Category.objects.filter(slug=slug, visible=True).exclude(slug__in=NON_CATALOG_CATEGORIES).first()
    if category is None:
        raise ValidationError({'category': '请选择已公开的资源分类'})
    name = upload_filename(upload)
    if folder_rule is not None:
        if rule_values is not None:
            used_keys = set()
            if target_folder is not None:
                folder_id = getattr(target_folder, 'pk', target_folder)
                for row in Resource.active().filter(library_folder_id=folder_id):
                    fname = (row.data.get('filename') or row.data.get('name') or '').strip()
                    if fname:
                        used_keys.add(fname.casefold())
                for fname in UploadSubmission.objects.filter(
                    target_folder=folder_id,
                    status__in=(UploadSubmission.Status.PENDING, UploadSubmission.Status.APPROVED),
                ).values_list('filename', flat=True):
                    if fname:
                        used_keys.add(fname.casefold())
            name = allocate_unique_rule_filename(folder_rule, name, rule_values, used_keys)
        else:
            validate_filename_against_rule(folder_rule, name)
    allowed = list(folder_rule.allowed_extensions) if (folder_rule and folder_rule.allowed_extensions) else submission_file_types(slug)
    stem, _, inferred_ext = split_filename_extension(name, allowed)
    title = text(fields, 'title', 100, required=folder_rule is None) or stem[:100]
    details = upload_details_required(name)
    description = text(fields, 'description', 400, required=details) if details else ''
    version = checked_version(text(fields, 'version', 40, required=details)) if details else ''
    kind = text(fields, 'file_type', 32, required=allowed is not None and folder_rule is None)
    if folder_rule is not None and not kind and allowed is not None:
        kind = inferred_ext
    if allowed is not None and (kind not in allowed or not name.lower().endswith('.' + kind)):
        formats = '、'.join('.' + ext for ext in allowed)
        raise ValidationError({'file': f'此分类支持 {formats}，请选择与文件类型匹配的文件'})
    if not 0 < upload.size <= settings.SUBMISSION_MAX_BYTES:
        raise ValidationError({'file': f'请选择非空文件，单个文件上限为 {settings.SUBMISSION_MAX_BYTES // (1024 * 1024)} MB'})
    kind = Path(name).suffix.lower().lstrip('.') if allowed is None else kind
    if not valid_content(kind, upload):
        raise ValidationError({'file': f'文件内容与 .{kind} 格式不符，请检查原文件'})
    upload.seek(0)
    item = UploadSubmission(uploader=user, uploader_name=user.username, category=category,
                            category_name=category.name, title=title, description=description,
                            version=version, filename=name, size=upload.size,
                            target_folder=target_folder, target_index=target_index if details else '')
    store_upload(storage_path(item), upload, lambda: item.save(force_insert=True))
    return item


def upload_filename(upload):
    name = Path(upload.name).name
    if not name or name in ('.', '..') or len(name) > 160 or '\\' in name or any(
        ord(char) < 32 or ord(char) == 127 for char in name
    ):
        raise ValidationError({'file': '文件名无效或过长'})
    return name


def store_upload(path, upload, persist):
    path.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    target = path.open('xb')
    try:
        with target:
            for chunk in upload.chunks():
                target.write(chunk)
        return persist()
    except BaseException:
        path.unlink(missing_ok=True)
        raise


def publish_submission(item, category, *, folder=None):
    if not storage_path(item).is_file():
        raise ValidationError('上传文件已不可用，无法发布')
    return Resource.objects.create(
        slug='submission-' + item.pk.hex, category=category, position=1000,
        library_folder=folder, library_index=item.target_index,
        data={
            'name': item.title, 'summary': item.description, 'purpose': item.description,
            'version': display_version(item.version) or '待补充', 'author': item.uploader_name, 'license': '',
            'filename': item.filename, 'guides': [{
                'title': '下载与使用', 'summary': item.description,
                'steps': ['登录后下载文件，按投稿者提供的说明使用。'], 'note': '',
            }],
        },
    )


def submission_attachment(item):
    return upload_attachment(storage_path(item), item.filename)


def upload_attachment(path, filename):
    try:
        stream = path.open('rb')
    except FileNotFoundError:
        raise Http404() from None
    return FileResponse(stream, as_attachment=True, filename=filename, content_type='application/octet-stream')
