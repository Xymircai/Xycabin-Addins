"""Playlist settings and authenticated storage for uploaded MP3 files."""

import logging
from pathlib import Path
from uuid import uuid4

from django.conf import settings
from django.core.exceptions import ValidationError
from django.db import transaction
from django.http import Http404

from . import services
from .models import AuditEvent, SiteSettings
from .submissions import store_upload, upload_filename

KEY = 'music_playlist'
MAX_BYTES = 20 * 1024 * 1024
logger = logging.getLogger(__name__)


def music_entries(saved=None):
    if saved is None:
        saved = SiteSettings.objects.filter(key=KEY).values_list('data', flat=True).first() or {}
    overrides = saved.get('tracks', {})
    entries = []
    for index, track in enumerate(services.defaults()['background']['scenes'], 1):
        entry = {key: track[key] for key in ('id', 'name', 'description')}
        entry.update(enabled=True, position=index * 10, builtin=True)
        entry.update(overrides.get(track['id'], {}))
        entries.append(entry)
    entries.extend(overrides[key] for key in overrides if not overrides[key]['builtin'])
    return sorted(entries, key=lambda entry: (entry['position'], entry['id']))


def public_tracks():
    tracks = []
    for entry in music_entries():
        if entry['enabled']:
            item = {key: entry[key] for key in ('id', 'name', 'description')}
            if entry.get('file_key'):
                item['audio_url'] = '/media/site-music/' + entry['file_key']
            tracks.append(item)
    return tracks


def music_path(key):
    return settings.RUNTIME_ROOT / 'music' / f'{key}.mp3'


def published_path(identity):
    key = identity.hex
    if not any(entry['enabled'] and entry.get('file_key') == key for entry in music_entries()):
        raise Http404()
    return music_path(key)


def validate_mp3(upload):
    filename = upload_filename(upload)
    if Path(filename).suffix.lower() != '.mp3' or not 128 <= upload.size <= MAX_BYTES:
        raise ValidationError({'file': '请选择有效的 MP3 文件，单份最多 20 MB'})
    header = upload.read(10)
    if header.startswith(b'ID3'):
        tag_size = header[6:10]
        if len(tag_size) != 4 or any(byte >= 128 for byte in tag_size):
            raise ValidationError({'file': 'MP3 标签无效'})
        offset = 10 + sum(byte << shift for byte, shift in zip(tag_size, (21, 14, 7, 0)))
        if header[3] == 4 and header[5] & 0x10:
            offset += 10
    else:
        offset = 0
    if offset + 128 > upload.size:
        raise ValidationError({'file': '文件中找不到有效的 MP3 音频起始帧'})
    upload.seek(offset)
    frame = upload.read(4)
    if (len(frame) != 4 or frame[0] != 0xff
            or frame[1] & 0xe0 != 0xe0 or frame[1] & 0x18 == 0x08 or frame[1] & 0x06 != 0x02
            or frame[2] >> 4 in (0, 15) or frame[2] & 0x0c == 0x0c):
        raise ValidationError({'file': '文件中找不到有效的 MP3 音频起始帧'})
    upload.seek(0)
    return filename


def remove_file(key):
    try:
        music_path(key).unlink(missing_ok=True)
    except OSError:
        logger.warning('Could not remove retired music file %s', key)


def save_track(fields, upload, actor, identity=None):
    creates = identity is None
    if creates and upload is None:
        raise ValidationError({'file': '新增曲目需要上传 MP3 文件'})
    updates = {'name': services.text(fields, 'name', 80),
               'description': services.text(fields, 'description', 160, False),
               'position': services.position(fields), 'enabled': services.flag(fields, 'enabled')}
    identity = uuid4().hex if creates else identity
    if upload is not None:
        updates.update(filename=validate_mp3(upload), file_key=uuid4().hex)

    def persist():
        with transaction.atomic():
            row, _ = SiteSettings.objects.select_for_update().get_or_create(key=KEY)
            current = next((entry for entry in music_entries(row.data) if entry['id'] == identity), None)
            if not creates and current is None:
                raise Http404()
            entry = {**(current or {'id': identity, 'builtin': False}), **updates}
            row.data.setdefault('tracks', {})[identity] = entry
            row.save(update_fields=['data'])
            AuditEvent.objects.create(actor=actor, action='music.update', target=identity)
            if upload is not None and current and current.get('file_key'):
                previous = current['file_key']
                transaction.on_commit(lambda: remove_file(previous))
            return entry

    if upload is None:
        return persist()
    # The file exists before it is published in the playlist. Failed saves remove it.
    return store_upload(music_path(updates['file_key']), upload, persist)


@transaction.atomic
def delete_track(identity, actor):
    row, _ = SiteSettings.objects.select_for_update().get_or_create(key=KEY)
    entry = next((track for track in music_entries(row.data) if track['id'] == identity), None)
    if entry is None:
        raise Http404()
    if entry['builtin']:
        raise ValidationError('内置曲目可以停用')
    row.data['tracks'].pop(identity)
    row.save(update_fields=['data'])
    AuditEvent.objects.create(actor=actor, action='music.delete', target=identity)
    transaction.on_commit(lambda: remove_file(entry['file_key']))
