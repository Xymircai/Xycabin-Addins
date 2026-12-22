"""Build ZIP downloads without staging a second copy on the server."""
import re
from contextlib import closing
from io import BytesIO
from time import monotonic
from zipfile import ZIP64_LIMIT, ZIP_FILECOUNT_LIMIT
from collections import deque
from pathlib import PurePosixPath
from shutil import COPY_BUFSIZE
from zipfile import ZIP_STORED, ZipFile


class ZipOutput:
    def __init__(self):
        self.chunks = deque()

    def write(self, data):
        if data:
            self.chunks.append(data)
        return len(data)

    def flush(self):
        pass

    def read_chunks(self):
        while self.chunks:
            yield self.chunks.popleft()


def zip_name(name):
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', name).strip(' .') or '文件'
    if re.fullmatch(r'CON|PRN|AUX|NUL|COM[0-9¹²³]|LPT[0-9¹²³]', name.split('.')[0], re.I):
        name = '_' + name
    return name


def unique_name(name, names):
    original = zip_name(name)
    suffix = PurePosixPath(original).suffix
    base = original[:-len(suffix)] if suffix else original
    candidate = original
    number = 2
    while candidate.casefold() in names:
        candidate = f'{base} ({number}){suffix}'
        number += 1
    names.add(candidate.casefold())
    return candidate


def zip_size(entries):
    """Count the on-wire bytes of the unseekable, stored ZIP emitted below."""
    offset = directory = 0
    for name, path in entries:
        folder = path is None
        length = len(name.encode('utf-8')) + int(folder)
        if length > 65535:
            raise ValueError('压缩包内的文件路径过长')
        size = 0
        if not folder:
            size = len(path) if isinstance(path, bytes) else path.stat().st_size
        # Central directory: fixed header, name and optional ZIP64 fields.
        extra = (16 if size > ZIP64_LIMIT else 0) + (8 if offset > ZIP64_LIMIT else 0)
        directory += 46 + length + (4 + extra if extra else 0)
        # File headers use force_zip64, folders use a normal data descriptor.
        offset += 30 + length + (16 if folder else 20 + size + 24)
    zip64 = len(entries) > ZIP_FILECOUNT_LIMIT or max(offset, directory) > ZIP64_LIMIT
    return offset + directory + 22 + (76 if zip64 else 0)


def tracked_stream(entries, total, report):
    sent = 0
    start = last = monotonic()
    report(0, 0, 'sending')
    try:
        for chunk in zip_stream(entries):
            yield chunk
            sent += len(chunk)
            now = monotonic()
            if now - last >= 0.6:
                report(sent, now - start, 'sending')
                last = now
    finally:
        report(sent, monotonic() - start, 'sent' if sent == total else 'interrupted')


def zip_stream(entries):
    output = ZipOutput()
    with ZipFile(output, mode='w', compression=ZIP_STORED) as archive:
        for name, path in entries:
            if path is None:
                archive.writestr(name + '/', b'')
            else:
                source = BytesIO(path) if isinstance(path, bytes) else path.open('rb')
                with closing(source), archive.open(name, 'w', force_zip64=True) as target:
                    while chunk := source.read(COPY_BUFSIZE):
                        target.write(chunk)
                        yield from output.read_chunks()
            yield from output.read_chunks()
    yield from output.read_chunks()
