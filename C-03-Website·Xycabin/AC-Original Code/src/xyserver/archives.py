"""Build ZIP downloads without staging a second copy on the server."""
import re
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


def zip_stream(entries):
    output = ZipOutput()
    with ZipFile(output, mode='w', compression=ZIP_STORED) as archive:
        for name, path in entries:
            if path is None:
                archive.writestr(name + '/', b'')
            else:
                with path.open('rb') as source, archive.open(name, 'w', force_zip64=True) as target:
                    while chunk := source.read(COPY_BUFSIZE):
                        target.write(chunk)
                        yield from output.read_chunks()
            yield from output.read_chunks()
    yield from output.read_chunks()
