"""Revision cache, embedded installer reads and byte-range media delivery."""
import base64
from dataclasses import dataclass
from functools import lru_cache
import hashlib
from pathlib import Path
import re

from django.http import FileResponse, Http404, HttpResponse, StreamingHttpResponse
from site_core import ASSET_PATTERN, installer_assets

from .site_startup import online_snapshot


@dataclass(frozen=True)
class Payload:
    path: Path
    start: int
    size: int
    digest: bytes

    def load(self):
        with self.path.open('rb') as f:
            f.seek(self.start)
            data = f.read(self.size)
        if hashlib.sha256(data).digest() != self.digest:
            raise Http404('Installer revision changed')
        return data


def installer_bytes(entry):
    encoded = entry['base64']
    if isinstance(encoded, Payload):
        encoded = encoded.load()
    data = base64.b64decode(encoded, validate=True)
    if entry.get('sha256') and hashlib.sha256(data).hexdigest() != entry['sha256']:
        raise Http404('Unexpected installer digest')
    return data


@lru_cache(maxsize=1)
def read_site_delivery(path, modified_at, size):
    raw = path.read_bytes()
    text = raw.decode('utf-8').replace('\r\n', '\n')
    packages = installer_assets(text)['packages']
    # Use offsets into the original bytes, including on CRLF releases. Small
    # legacy fixtures and escaped JSON strings keep the normal string path.
    for entry in packages.values():
        encoded = entry.get('base64')
        if isinstance(encoded, str) and len(encoded) >= 4096:
            payload = encoded.encode('ascii')
            start = raw.find(payload)
            if start >= 0:
                entry['base64'] = Payload(path, start, len(payload), hashlib.sha256(payload).digest())
    # Store one online snapshot per revision. Discard the original inline media.
    page = re.sub(ASSET_PATTERN, lambda m: m[1] + '{"packages":{}}' + m[3], text, flags=re.S)
    if '<script id="site-data" type="application/json">' not in page:
        return page, packages, {}, {}
    page, media, labels = online_snapshot(page)
    return page, packages, media, labels


def media_response(request, path, content_type, base_offset=0):
    try:
        raw_size = path.stat().st_size
    except FileNotFoundError:
        raise Http404() from None
    offset = base_offset if 0 < base_offset < raw_size else 0
    size = raw_size - offset
    interval = re.fullmatch(r'bytes=(\d{0,20})-(\d{0,20})', request.headers.get('Range', ''))
    if interval and any(interval.groups()):
        first, last = interval.groups()
        if first:
            start, end = int(first), min(int(last), size - 1) if last else size - 1
        else:
            start, end = max(0, size - int(last)), size - 1
        if start > end or start >= size:
            return HttpResponse(status=416, headers={'Content-Range': f'bytes */{size}', 'Accept-Ranges': 'bytes'})

        def read_interval():
            remaining = end - start + 1
            with path.open('rb') as stream:
                stream.seek(offset + start)
                while remaining:
                    chunk = stream.read(min(32768, remaining))
                    if not chunk:
                        break
                    remaining -= len(chunk)
                    yield chunk

        response = StreamingHttpResponse(
            read_interval(), status=206, content_type=content_type,
            headers={'Content-Range': f'bytes {start}-{end}/{size}', 'Content-Length': str(end - start + 1)},
        )
    elif offset > 0:
        def read_from_offset():
            remaining = size
            with path.open('rb') as stream:
                stream.seek(offset)
                while remaining:
                    chunk = stream.read(min(32768, remaining))
                    if not chunk:
                        break
                    remaining -= len(chunk)
                    yield chunk

        response = StreamingHttpResponse(
            read_from_offset(), status=200, content_type=content_type,
            headers={'Content-Length': str(size)},
        )
    else:
        response = FileResponse(path.open('rb'), content_type=content_type)
    response['Accept-Ranges'] = 'bytes'
    response['Cache-Control'] = 'private, no-store'
    response['X-Accel-Buffering'] = 'no'
    return response
