"""Metadata and file handling for tutorial demonstrations attached to submissions."""

import logging
from pathlib import Path

from django.conf import settings
from django.core.exceptions import ValidationError
from django.db import transaction

from site_core import TUTORIAL_TYPES, VIDEO_TYPES

from .models import SubmissionTutorial, UploadSubmission

logger = logging.getLogger(__name__)


def tutorial_upload_path(identity):
    return settings.RUNTIME_ROOT / 'submission-tutorials' / (identity.hex + '.blob')


def validate_tutorial_file(upload, filename):
    suffix = Path(filename).suffix.lower()
    if suffix not in TUTORIAL_TYPES:
        raise ValidationError({'file': '请选择 MP4、WebM、GIF、PNG、JPEG 或 WebP 文件'})
    if not 0 < upload.size <= settings.SUBMISSION_MAX_BYTES:
        raise ValidationError({'file': '请选择非空文件，大小不能超过单个附件上限'})
    header = upload.read(16)
    upload.seek(0)
    signatures = {
        '.png': header.startswith(b'\x89PNG\r\n\x1a\n'),
        '.jpg': header.startswith(b'\xff\xd8\xff'),
        '.jpeg': header.startswith(b'\xff\xd8\xff'),
        '.mp4': header[4:8] == b'ftyp',
        '.webm': header.startswith(b'\x1a\x45\xdf\xa3'),
        '.gif': header.startswith((b'GIF87a', b'GIF89a')),
        '.webp': header.startswith(b'RIFF') and header[8:12] == b'WEBP',
    }
    if not signatures[suffix]:
        raise ValidationError({'file': '文件内容与所选演示格式不符'})


def ordered_media(records):
    def position(record):
        order = record.resource.data.get('tutorial_order', {}).get(record.guide_id, [])
        key = str(record.pk)
        return order.index(key) if key in order else len(order)
    return sorted(records, key=position)


def attach_uploaded_tutorials(catalog):
    guides = {(resource['id'], guide['id']): guide
              for resource in catalog for guide in resource['guides']}
    if not guides:
        return
    records = SubmissionTutorial.objects.filter(resource__slug__in={slug for slug, _ in guides},
                                                review_status=UploadSubmission.Status.APPROVED).select_related('resource')
    for record in reversed(ordered_media(records)):
        guide = guides.get((record.resource.slug, record.guide_id))
        if guide is not None:
            guide.setdefault('tutorials', []).insert(0, {
                'kind': 'video' if Path(record.filename).suffix.lower() in VIDEO_TYPES else 'image',
                'src': f'/media/submission-tutorials/{record.pk}',
                'alt': guide['title'],
            })


def delete_tutorials(rows):
    paths = [tutorial_upload_path(identity) for identity in rows.values_list('pk', flat=True)]
    if not paths:
        return
    rows.delete()

    def remove_files():
        for path in paths:
            try:
                path.unlink(missing_ok=True)
            except OSError:
                logger.warning('Could not remove tutorial file %s', path.name, exc_info=True)

    transaction.on_commit(remove_files)
