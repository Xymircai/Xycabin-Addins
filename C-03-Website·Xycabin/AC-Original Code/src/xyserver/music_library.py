"""Playlist settings and authenticated storage for uploaded MP3 files."""

from functools import lru_cache
import logging
from pathlib import Path
import struct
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


BUILTIN_TRACKS = (
    {'id': 'tranquility', 'name': '宁静平原', 'description': '宁静旋律 · 片刻安歇'},
    {'id': 'velvet_jazz', 'name': '微醺爵士', 'description': '爵士乐 · 慵懒电钢与摇摆贝斯'},
    {'id': 'graceful_nocturne', 'name': '月色回廊', 'description': '舒缓优雅 · 温润钢琴与轻柔弦乐'},
    {'id': 'sunny_stroll', 'name': '晴空漫步', 'description': '轻松愉快 · 明快拨弦与轻盈律动'},
)


def music_entries(saved=None):
    if saved is None:
        saved = SiteSettings.objects.filter(key=KEY).values_list('data', flat=True).first() or {}
    overrides = saved.get('tracks', {})
    removed = set(saved.get('removed', ()))
    entries = []
    for index, track in enumerate(BUILTIN_TRACKS, 1):
        if track['id'] in removed:
            continue
        entry = {key: track[key] for key in ('id', 'name', 'description')}
        entry.update(enabled=True, position=index * 10, builtin=True)
        entry.update(overrides.get(track['id'], {}))
        entries.append(entry)
    entries.extend(overrides[key] for key in overrides if not overrides[key].get('builtin'))
    return sorted(entries, key=lambda entry: (entry['position'], entry['id']))


PLAY_MODES = ('list', 'single', 'shuffle', 'sequence')


def factory_audio_defaults():
    cfg = services.defaults()
    bg = cfg['background']
    sound = cfg['sound']
    bg_pct = round(float(bg.get('volume', 0.25)) * 100)
    max_gain = float(sound.get('max_gain', 1.0)) or 1.0
    fx_pct = round(float(sound.get('gain', 0.40)) / max_gain * 100)
    return {
        'autoplay': bool(bg.get('autoplay')),
        'mode': 'list',
        'background_volume': max(0, min(100, int(bg_pct))),
        'effects_volume': max(0, min(100, int(fx_pct))),
    }


def _clean_percent(raw, field_name):
    if isinstance(raw, bool) or raw is None or raw == '':
        raise ValidationError({field_name: '音量须为 0 至 100 的整数'})
    try:
        value = float(raw)
    except (TypeError, ValueError):
        raise ValidationError({field_name: '音量须为 0 至 100 的整数'}) from None
    if value != value or value < 0 or value > 100 or int(value) != value:
        raise ValidationError({field_name: '音量须为 0 至 100 的整数'})
    return int(value)


def audio_defaults(saved=None):
    if saved is None:
        saved = SiteSettings.objects.filter(key=KEY).values_list('data', flat=True).first() or {}
    factory = factory_audio_defaults()
    stored = saved.get('defaults') if isinstance(saved.get('defaults'), dict) else {}
    bg = stored.get('background_volume', factory['background_volume'])
    fx = stored.get('effects_volume', factory['effects_volume'])
    rev = stored.get('revision', 0)
    return {
        'background_volume': max(0, min(100, int(bg))) if isinstance(bg, (int, float)) else factory['background_volume'],
        'effects_volume': max(0, min(100, int(fx))) if isinstance(fx, (int, float)) else factory['effects_volume'],
        'revision': int(rev) if isinstance(rev, int) and rev >= 0 else 0,
        'autoplay': stored.get('autoplay') if type(stored.get('autoplay')) is bool else factory['autoplay'],
        'factory_autoplay': factory['autoplay'],
        'mode': stored.get('mode') if stored.get('mode') in PLAY_MODES else factory['mode'],
        'factory_background_volume': factory['background_volume'],
        'factory_effects_volume': factory['effects_volume'],
    }


@transaction.atomic
def save_audio_defaults(payload, actor):
    if not isinstance(payload, dict):
        raise ValidationError('请提供有效的默认音量配置')
    bg = _clean_percent(payload.get('background_volume'), 'background_volume')
    fx = _clean_percent(payload.get('effects_volume'), 'effects_volume')
    row, _ = SiteSettings.objects.select_for_update().get_or_create(key=KEY)
    prev = row.data.get('defaults') if isinstance(row.data.get('defaults'), dict) else {}
    rev = int(prev.get('revision', 0)) + 1 if isinstance(prev.get('revision', 0), int) else 1
    current = audio_defaults(row.data)
    autoplay = payload.get('autoplay', current['autoplay'])
    mode = payload.get('mode', current['mode'])
    if type(autoplay) is not bool or mode not in PLAY_MODES:
        raise ValidationError('自动播放或播放方式无效')
    row.data['defaults'] = dict(background_volume=bg, effects_volume=fx, revision=rev,
                                autoplay=autoplay, mode=mode)
    row.save(update_fields=['data'])
    AuditEvent.objects.create(actor=actor, action='music.defaults', target=f'bg:{bg},fx:{fx}')
    return audio_defaults(row.data)


def public_tracks(saved=None):
    tracks = []
    for entry in music_entries(saved):
        if entry['enabled']:
            item = {key: entry[key] for key in ('id', 'name', 'description')}
            if entry.get('file_key'):
                item['audio_url'] = '/media/site-music/' + entry['file_key']
                info = audio_stream_info(music_path(entry['file_key']))
                if info['mime']:
                    item['mime'] = info['mime']
                if info['duration'] > 0:
                    item['duration'] = info['duration']
            tracks.append(item)
    return tracks


def music_path(key):
    return settings.RUNTIME_ROOT / 'music' / f'{key}.mp3'


def published_path(identity):
    key = identity.hex
    if not any(entry['enabled'] and entry.get('file_key') == key for entry in music_entries()):
        raise Http404()
    return music_path(key)


ALLOWED_AUDIO_EXTS = {'.mp3', '.ogg', '.oga', '.m4a', '.aac', '.wav', '.flac'}
_ID3_SKIP_THRESHOLD = 1024
_MP3_BR_V1_L3 = (0, 32, 40, 48, 56, 64, 80, 96, 112, 128, 160, 192, 224, 256, 320, 0)
_MP3_BR_V2_L3 = (0, 8, 16, 24, 32, 40, 48, 56, 64, 80, 96, 112, 128, 144, 160, 0)
_MP3_SR = {3: (44100, 48000, 32000, 0), 2: (22050, 24000, 16000, 0), 0: (11025, 12000, 8000, 0)}


def _find_mp3_frame(buf):
    limit = len(buf) - 3
    for i in range(max(0, limit)):
        if (buf[i] == 0xff
                and (buf[i + 1] & 0xe0) == 0xe0
                and (buf[i + 1] & 0x18) != 0x08
                and (buf[i + 1] & 0x06) != 0x00
                and (buf[i + 2] >> 4) not in (0, 15)
                and (buf[i + 2] & 0x0c) != 0x0c):
            return i
    return -1


def _has_mp3_frame(buf):
    return _find_mp3_frame(buf) >= 0


def _id3v2_end(header):
    if len(header) < 10 or not header.startswith(b'ID3'):
        return 0
    tag_size = header[6:10]
    if any(byte >= 128 for byte in tag_size):
        return -1
    end = 10 + sum(byte << shift for byte, shift in zip(tag_size, (21, 14, 7, 0)))
    if header[3] == 4 and header[5] & 0x10:
        end += 10
    return end


def _mp3_duration(stream, size, frame_offset, probe, rel_pos):
    if rel_pos < 0 or rel_pos + 4 > len(probe):
        return 0.0
    b1, b2, b3 = probe[rel_pos + 1], probe[rel_pos + 2], probe[rel_pos + 3]
    ver = (b1 >> 3) & 0x03
    layer = (b1 >> 1) & 0x03
    br_idx = (b2 >> 4) & 0x0f
    sr_idx = (b2 >> 2) & 0x03
    sr = _MP3_SR.get(ver, (0, 0, 0, 0))[sr_idx]
    if not sr:
        return 0.0
    spf = 384 if layer == 3 else (1152 if (ver == 3 or layer == 2) else 576)
    mono = ((b3 >> 6) & 0x03) == 3
    side = (17 if mono else 32) if ver == 3 else (9 if mono else 17)
    xing_at = rel_pos + 4 + side
    if xing_at + 12 <= len(probe) and probe[xing_at:xing_at + 4] in (b'Xing', b'Info'):
        flags = struct.unpack('>I', probe[xing_at + 4:xing_at + 8])[0]
        if flags & 0x01:
            frames = struct.unpack('>I', probe[xing_at + 8:xing_at + 12])[0]
            if frames > 0:
                return round(frames * spf / sr, 2)
    vbri_at = rel_pos + 36
    if vbri_at + 18 <= len(probe) and probe[vbri_at:vbri_at + 4] == b'VBRI':
        frames = struct.unpack('>I', probe[vbri_at + 14:vbri_at + 18])[0]
        if frames > 0:
            return round(frames * spf / sr, 2)
    br = (_MP3_BR_V1_L3 if ver == 3 else _MP3_BR_V2_L3)[br_idx] if layer == 1 else 0
    if not br:
        return 0.0
    audio_bytes = max(0, size - frame_offset)
    if size >= 128:
        stream.seek(size - 128)
        if stream.read(3) == b'TAG':
            audio_bytes = max(0, audio_bytes - 128)
    return round(audio_bytes * 8.0 / (br * 1000.0), 2)


def _ogg_duration(stream, size):
    stream.seek(0)
    head = stream.read(256)
    sr = 0
    v_idx = head.find(b'\x01vorbis')
    if v_idx >= 0 and v_idx + 16 <= len(head):
        sr = struct.unpack('<I', head[v_idx + 12:v_idx + 16])[0]
    elif b'OpusHead' in head:
        sr = 48000
    if sr <= 0:
        return 0.0
    tail_len = min(size, 65536)
    stream.seek(size - tail_len)
    tail = stream.read(tail_len)
    cursor = len(tail)
    while cursor > 14:
        pos = tail.rfind(b'OggS', 0, cursor)
        if pos < 0:
            break
        if pos + 14 <= len(tail):
            granule = struct.unpack('<q', tail[pos + 6:pos + 14])[0]
            if granule > 0:
                return round(granule / sr, 2)
        cursor = pos
    return 0.0


def _adts_header(probe, available):
    # AAC ADTS has a 12-bit sync word, zero layer bits and a bounded frame length.
    if len(probe) < 7 or probe[0] != 0xff or probe[1] & 0xf6 != 0xf0:
        return False
    size = ((probe[3] & 3) << 11) | (probe[4] << 3) | (probe[5] >> 5)
    return (probe[2] >> 2) & 15 < 13 and 7 < size and (available is None or size <= available)


def detect_stream_mime(stream, total_size=None):
    stream.seek(0)
    header = stream.read(16)
    if len(header) < 12:
        return None
    if header.startswith(b'OggS'):
        return 'audio/ogg'
    if header.startswith(b'fLaC'):
        return 'audio/flac'
    if header[:4] == b'RIFF' and header[8:12] == b'WAVE':
        return 'audio/wav'
    if header[4:8] == b'ftyp':
        return 'audio/mp4'
    offset = _id3v2_end(header)
    if offset < 0:
        return None
    if total_size is not None and offset + 4 > total_size:
        return None
    stream.seek(offset)
    probe = stream.read(4096)
    if _adts_header(probe, total_size-offset if total_size is not None else None):
        return 'audio/aac'
    if _has_mp3_frame(probe):
        return 'audio/mpeg'
    return None


@lru_cache(maxsize=256)
def _cached_audio_info(path_str, mtime_ns, size):
    path = Path(path_str)
    info = {'mime': 'audio/mpeg', 'offset': 0, 'duration': 0.0}
    try:
        with path.open('rb') as stream:
            header = stream.read(16)
            if len(header) < 12:
                return info
            if header.startswith(b'OggS'):
                info['mime'] = 'audio/ogg'
                info['duration'] = _ogg_duration(stream, size)
                return info
            if header.startswith(b'fLaC'):
                info['mime'] = 'audio/flac'
                return info
            if header[:4] == b'RIFF' and header[8:12] == b'WAVE':
                info['mime'] = 'audio/wav'
                return info
            if header[4:8] == b'ftyp':
                info['mime'] = 'audio/mp4'
                return info
            id3_end = _id3v2_end(header)
            if id3_end < 0 or id3_end + 4 > size:
                return info
            stream.seek(id3_end)
            probe = stream.read(4096)
            if _adts_header(probe, size-id3_end):
                info['mime'] = 'audio/aac'
                return info
            rel = _find_mp3_frame(probe)
            if rel < 0:
                return info
            frame_offset = id3_end + rel
            info['mime'] = 'audio/mpeg'
            # Large ID3v2 headers (e.g. embedded album cover art) force Chromium/FFmpeg
            # to probe multi-MB before playback. Skip >=1KB tags dynamically on stream.
            if id3_end >= _ID3_SKIP_THRESHOLD and frame_offset < size:
                info['offset'] = frame_offset
            info['duration'] = _mp3_duration(stream, size, frame_offset, probe, rel)
            return info
    except OSError:
        return info


def audio_stream_info(path):
    try:
        st = path.stat()
    except OSError:
        return {'mime': 'audio/mpeg', 'offset': 0, 'duration': 0.0}
    return dict(_cached_audio_info(str(path), st.st_mtime_ns, st.st_size))


def detect_file_mime(path):
    return audio_stream_info(path)['mime']


def validate_mp3(upload):
    filename = upload_filename(upload)
    if Path(filename).suffix.lower() not in ALLOWED_AUDIO_EXTS or not 128 <= upload.size <= MAX_BYTES:
        raise ValidationError({'file': '请选择有效的音频文件（支持 MP3 / OGG / M4A / AAC / WAV / FLAC），单份最多 20 MB'})
    mime = detect_stream_mime(upload, upload.size)
    upload.seek(0)
    if not mime:
        raise ValidationError({'file': '文件中找不到有效的音频数据，请核对文件是否完整'})
    return filename


def remove_file(key):
    try:
        music_path(key).unlink(missing_ok=True)
    except OSError:
        logger.warning('Could not remove retired music file %s', key)


def save_track(fields, upload, actor, identity=None):
    creates = identity is None
    if creates and upload is None:
        raise ValidationError({'file': '新增曲目需要上传音频文件'})
    uploaded_name = validate_mp3(upload) if upload is not None else None
    raw_name = str(fields.get('name', '') or '').strip()
    if not raw_name and uploaded_name:
        fields = {**fields, 'name': Path(uploaded_name).stem.strip()[:80]}
    updates = {'name': services.text(fields, 'name', 80),
               'description': services.text(fields, 'description', 160, False),
               'position': services.position(fields), 'enabled': services.flag(fields, 'enabled')}
    identity = uuid4().hex if creates else identity
    if upload is not None:
        updates.update(filename=uploaded_name, file_key=uuid4().hex, uploader=actor.get_username())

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
    tracks = row.data.setdefault('tracks', {})
    if entry['builtin']:
        removed = list(row.data.get('removed', ()))
        if identity not in removed:
            removed.append(identity)
        row.data['removed'] = removed
        tracks.pop(identity, None)
    else:
        tracks.pop(identity, None)
    row.save(update_fields=['data'])
    AuditEvent.objects.create(actor=actor, action='music.delete', target=identity)
    if entry.get('file_key'):
        old_key = entry['file_key']
        transaction.on_commit(lambda: remove_file(old_key))


@transaction.atomic
def batch_tracks(ids, action, actor):
    if action not in ('delete', 'enable', 'disable', 'reorder'):
        raise ValidationError('请选择有效的批量操作')
    if not isinstance(ids, list) or not 1 <= len(ids) <= 200:
        raise ValidationError('请选择 1 至 200 首曲目')
    picked = []
    seen = set()
    for raw in ids:
        ident = str(raw or '').strip()
        if ident and ident not in seen:
            seen.add(ident)
            picked.append(ident)
    if not picked:
        raise ValidationError('请选择至少一首曲目')
    row, _ = SiteSettings.objects.select_for_update().get_or_create(key=KEY)
    current = music_entries(row.data)
    by_id = {entry['id']: entry for entry in current}
    targets = [by_id[ident] for ident in picked if ident in by_id]
    if not targets:
        raise ValidationError('所选曲目已不存在，请刷新后重试')
    tracks = row.data.setdefault('tracks', {})
    removed = list(row.data.get('removed', ()))
    old_files = []
    if action == 'reorder':
        ordered = list(targets) + [entry for entry in current if entry['id'] not in seen]
        for index, entry in enumerate(ordered, 1):
            tracks[entry['id']] = dict(entry, position=index * 10)
        targets = ordered
    elif action == 'delete':
        for entry in targets:
            ident = entry['id']
            if entry['builtin']:
                if ident not in removed:
                    removed.append(ident)
                tracks.pop(ident, None)
            else:
                tracks.pop(ident, None)
            if entry.get('file_key'):
                old_files.append(entry['file_key'])
        row.data['removed'] = removed
    else:
        flag = action == 'enable'
        for entry in targets:
            ident = entry['id']
            tracks[ident] = dict(entry, enabled=flag)
    row.save(update_fields=['data'])
    AuditEvent.objects.create(actor=actor, action='music.reorder' if action == 'reorder' else 'music.batch_' + action,
                              target=f'selected:{len(targets)}')
    if old_files:
        transaction.on_commit(lambda: [remove_file(key) for key in old_files])
    return {'count': len(targets), 'action': action, 'items': music_entries(row.data)}
