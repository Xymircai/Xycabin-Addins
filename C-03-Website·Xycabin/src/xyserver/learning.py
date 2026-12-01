"""Shared learning folders and private file storage."""

import logging
from pathlib import Path
from uuid import UUID

from django.conf import settings
from django.core.exceptions import ValidationError
from django.db import transaction
from django.http import Http404

from .models import LearningItem, UploadSubmission
from .submissions import store_upload

PREVIEW_TYPES = {
    '.mp4': 'video/mp4', '.webm': 'video/webm',
    '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
    '.gif': 'image/gif', '.webp': 'image/webp',
}
logger = logging.getLogger(__name__)


def item_name(value):
    if not isinstance(value, str):
        raise ValidationError({'name': '请输入名称'})
    name = value.strip()
    if (not 0 < len(name) <= 160 or name in ('.', '..') or any(
        char in '/\\' or ord(char) < 32 or ord(char) == 127 for char in name
    )):
        raise ValidationError({'name': '名称须为 1 至 160 个字符，且不能包含斜杠或控制字符'})
    return name


def parent_folder(value):
    if value is None or value == '':
        return None
    try:
        identity = UUID(str(value))
    except (ValueError, TypeError):
        raise ValidationError({'parent': '文件夹标识无效'}) from None
    folder = LearningItem.objects.filter(pk=identity, kind=LearningItem.Kind.FOLDER).first()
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


def item_data(item, user):
    mime = preview_type(item)
    return {'id': str(item.pk), 'kind': item.kind, 'name': item.name, 'size': item.size,
            'created_at': item.created_at.isoformat(), 'owner': item.owner.username if item.owner else '',
            'can_manage': can_manage(user, item), 'preview': mime.split('/')[0] if mime else '',
            'review_status': item.review_status, 'review_label': item.get_review_status_display()}


def preview_type(item):
    return PREVIEW_TYPES.get(Path(item.name).suffix.lower()) if item.kind == LearningItem.Kind.FILE else None


def learning_path(item):
    return settings.RUNTIME_ROOT / 'learning' / (item.pk.hex + '.blob')


def insert_item(user, folder, name, upload=None):
    item = LearningItem(owner=user, parent=folder, name=name, name_key=name.casefold(),
                        kind=LearningItem.Kind.FILE if upload is not None else LearningItem.Kind.FOLDER)
    def persist():
        with transaction.atomic():
            item.save(force_insert=True)

    if upload is not None:
        item.size = upload.size
        if not user.is_staff:
            item.review_status = UploadSubmission.Status.PENDING
        if not 0 < item.size <= settings.SUBMISSION_MAX_BYTES:
            raise ValidationError({'file': '请选择非空文件，上传大小不能超出单个文件的限制'})
        store_upload(learning_path(item), upload, persist)
    else:
        persist()
    return item


def discard_blob(path):
    try:
        path.unlink(missing_ok=True)
    except OSError:
        logger.warning('Could not remove learning upload %s', path.name, exc_info=True)
