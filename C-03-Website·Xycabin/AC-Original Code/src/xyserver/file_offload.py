"""Opt-in, authenticated internal delivery of complete, named files only."""
import hmac
import os
from pathlib import Path
import re

from django.conf import settings
from django.http import FileResponse

# No generic alias for the runtime root, invoices, account data or temporary files.
ROOTS = {
    'learning': r'[a-f0-9]{32}\.blob',
    'submissions': r'[a-f0-9]{32}\.blob',
    'submission-tutorials': r'[a-f0-9]{32}\.blob',
    'music': r'[a-f0-9-]{32,36}\.mp3',
    'release-downloads': r'[a-z0-9_-]+/[a-f0-9]{64}/[A-Za-z0-9._-]+\.exe',
}
PREFIX = '/_auditcabin/files/'


def offload(request, response):
    if not isinstance(response, FileResponse) or response.status_code != 200:
        return
    token = os.environ.get('XYCABIN_ACCEL_TOKEN', '')
    if not re.fullmatch('[a-f0-9]{64}', token) or not hmac.compare_digest(
            token.encode(), request.headers.get('X-Cabin-Proxy', '').encode()):
        return
    if (request.method not in ('GET', 'HEAD') or not request.user.is_authenticated
            or 'Content-Range' in response or 'Content-Encoding' in response):
        return
    stream = response.file_to_stream
    name = getattr(stream, 'name', None)
    if not isinstance(name, str):
        return
    path = Path(name)
    try:
        relative = path.relative_to(settings.RUNTIME_ROOT)
        folder, tail = relative.parts[0], relative.as_posix().partition('/')[2]
        if folder not in ROOTS or not re.fullmatch(ROOTS[folder], tail):
            return
        if (path.resolve(strict=True) != path or stream.tell() or
                not os.path.samestat(path.stat(), os.fstat(stream.fileno())) or
                response.get('Content-Length') != str(path.stat().st_size)):
            return
    except (OSError, ValueError, IndexError, RuntimeError):
        return
    # The FileResponse keeps its original close callback. Clearing the stream
    # also disables the WSGI file wrapper. Nginx computes its own byte count.
    response.streaming_content = ()
    del response['Content-Length']
    response['Cache-Control'] = 'private, no-store'
    response['X-Accel-Redirect'] = PREFIX + relative.as_posix()
