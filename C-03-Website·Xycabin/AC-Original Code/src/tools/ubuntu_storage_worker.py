"""Socket-activated host accounting. All paths and retention rules are local constants."""
from contextlib import ExitStack
import fcntl
import gzip
import hashlib
import json
import os
from pathlib import Path, PurePosixPath
import re
import shutil
import stat
import subprocess
import sys
import tarfile
import time
import zlib

BACKUPS = Path('/var/backups')
BACKUP_PATTERN = re.compile(r'auditcabin-website-before\.[A-Za-z0-9]{6}')
ALLOWED = {'runtime.tar.gz', 'website.tar.gz', 'new-source-files.txt'}
LOCK = Path('/run/lock/auditcabin-website-update.lock')
DEPLOY_TMP = Path('/tmp')
DEPLOY_ARCHIVE = re.compile(r'auditcabin-site-update-[0-9]{8}-[a-z0-9][a-z0-9-]{0,90}\.tar\.gz')
DEPLOY_STAGE = re.compile(r'auditcabin-site-update\.[A-Za-z0-9]{6}')
SUDOERS_STAGE = re.compile(r'sudoers-[A-Za-z0-9]{6}')
HOST_ID = re.compile(r'(?:history|deployment|sudoers_empty):[a-f0-9]{64}')
LEGACY_STAGE_ROOT = {'apply-update.sh', 'SHA256SUMS', 'SOURCE-FILES.txt', 'AA-Program', 'src', 'support'}
SOURCE_ONLY_ROOTS = {'AA-Program', 'src', 'support'}
EMPTY_STAGE_DIRS = SOURCE_ONLY_ROOTS | {
    'src/xyserver', 'src/xyserver/migrations', 'src/xyserver/management',
    'src/xyserver/management/commands', 'support/wheels',
}
SOURCE_ONLY_REQUIRED = {
    'AA-Program/C3-XycabinSite_Configure.py', 'src/run_server.py', 'src/site_core.py',
    'src/xyserver/settings.py', 'src/xyserver/urls.py', 'src/xyserver/views.py',
}
SOURCE_ONLY_AUXILIARY = {
    'AA-Program/XyCabin.html', 'src/configurators.py', 'src/requirements-server.txt',
    'support/preserve_installers.py',
}
SOURCE_ONLY_CODE = re.compile(
    r'src/(?:site_[a-z0-9_]+\.(?:py|js|css|html|ico)|xyserver/(?:[a-z0-9_]+\.py|'
    r'migrations/(?:__init__|[0-9]{4}_[a-z0-9_]+)\.py|'
    r'management/(?:__init__\.py|commands/[a-z0-9_]+\.py)))'
)
SOURCE_ONLY_WHEEL = re.compile(
    r'support/(?:wheels/[A-Za-z0-9_.+]+-[A-Za-z0-9_.+!-]+\.whl|pypinyin-[A-Za-z0-9_.+-]+\.whl)'
)
RELEASE_MARKERS = {'apply-update.sh', 'SHA256SUMS', 'SOURCE-FILES.txt', 'src/run_server.py'}
TEMP_MIN_AGE = 2 * 86400
KEEP_ARCHIVES = 2
STAGE_ENTRY_LIMIT = 2000
GROUPS = {
    '/', '/boot', '/etc', '/usr', '/opt', '/home', '/root', '/srv', '/snap', '/tmp', '/var',
    '/var/tmp', '/var/log', '/var/cache', '/var/backups', '/var/lib', '/var/www',
    '/var/lib/docker', '/var/lib/containerd', '/var/lib/mysql', '/var/lib/postgresql',
    '/var/lib/snapd', '/var/lib/apt', '/var/log/journal', '/var/cache/apt',
    '/opt/auditcabin', '/opt/auditcabin/site', '/opt/auditcabin/venv',
    '/var/backups/auditcabin-site-update',
}


def signature(info):
    return info.st_dev, info.st_ino, info.st_size, info.st_mtime_ns, info.st_ctime_ns


def inspect_folder(path):
    folder = path.lstat()
    if (not stat.S_ISDIR(folder.st_mode) or folder.st_uid != 0 or stat.S_IMODE(folder.st_mode) != 0o700
            or folder.st_dev != BACKUPS.stat().st_dev or os.path.ismount(path)):
        return
    names = {entry.name for entry in path.iterdir()}
    if not {'runtime.tar.gz', 'website.tar.gz'} <= names <= ALLOWED:
        return
    size, modified = 0, folder.st_mtime
    stamps = [signature(folder)]
    for name in sorted(names):
        info = (path / name).lstat()
        if (not stat.S_ISREG(info.st_mode) or info.st_uid != 0 or info.st_nlink != 1
                or info.st_mode & 0o022 or info.st_dev != folder.st_dev
                or (name.endswith('.gz') and not info.st_size)):
            return
        modified = max(modified, info.st_mtime)
        stamps.append((name, signature(info)))
        size += info.st_blocks * 512
    digest = hashlib.sha256(repr((path.name, stamps)).encode()).hexdigest()
    return {'id': 'history:' + digest, 'name': path.name, 'kind': 'history',
            'size': size, 'modified': modified}


def candidates():
    found = []
    for path in BACKUPS.iterdir():
        if not BACKUP_PATTERN.fullmatch(path.name):
            continue
        try:
            entry = inspect_folder(path)
        except OSError:
            continue
        if entry:
            found.append(entry)
    found.sort(key=lambda item: item['modified'], reverse=True)
    return [item for item in found[3:] if item['modified'] < time.time() - 7 * 86400]


def safe_stage_node(info, device):
    return (info.st_uid == 0 and not info.st_mode & 0o022 and info.st_dev == device
            and (stat.S_ISDIR(info.st_mode) or (stat.S_ISREG(info.st_mode) and info.st_nlink == 1)))


def mount_points():
    def decode(value):
        return re.sub(r'\\([0-7]{3})', lambda match: chr(int(match[1], 8)), value)

    return [decode(line.split()[4]) for line in Path('/proc/self/mountinfo').read_text().splitlines()]


def archive_marker(path):
    # Inspect only the beginning. Never extract or execute an uploaded archive.
    with path.open('rb') as raw, gzip.GzipFile(fileobj=raw) as compressed:
        start = compressed.read(1024 * 1024)
    offset = 0
    while offset + tarfile.BLOCKSIZE <= len(start):
        try:
            member = tarfile.TarInfo.frombuf(start[offset:offset + tarfile.BLOCKSIZE], 'utf-8', 'strict')
        except (tarfile.HeaderError, UnicodeError):
            return False
        if member.size < 0:
            return False
        if member.isfile() and member.name.removeprefix('./') in ('deploy.py', 'apply-update.sh'):
            return member.size > 0
        offset += tarfile.BLOCKSIZE * (1 + (member.size + 511) // 512)
    return False


def legacy_manifest(path):
    with (path / 'SHA256SUMS').open('r', encoding='utf-8') as checksum_list:
        data = checksum_list.read(512 * 1024 + 1)
    if len(data) > 512 * 1024:
        return None
    names = {'SHA256SUMS'}
    for line in data.splitlines():
        match = re.fullmatch(r'[a-f0-9]{64} [ *](.+)', line)
        if not match:
            return None
        member = PurePosixPath(match[1])
        if (not member.parts or member.is_absolute() or '..' in member.parts
                or member.parts[0] not in LEGACY_STAGE_ROOT):
            return None
        names.add(member.as_posix())
    return names


def known_stage_payload(path, files, directories):
    if not directories and files == {'deploy.py', 'update.tar.gz'}:
        return archive_marker(path / 'update.tar.gz')

    parents = {parent.as_posix() for name in files for parent in PurePosixPath(name).parents}
    if not directories <= (parents | EMPTY_STAGE_DIRS):
        return False
    if RELEASE_MARKERS <= files:
        manifest_files = legacy_manifest(path)
        # A previous manual cleanup may have removed files named in the release manifest.
        if manifest_files is None or not files <= manifest_files:
            return False
        files = files - RELEASE_MARKERS
        return ('AA-Program/C3-XycabinSite_Configure.py' in files
                and all(is_release_file(name) for name in files))

    # Some early releases left only their extracted program, source and offline dependencies.
    top_level = {name for name in directories if '/' not in name}
    if top_level != SOURCE_ONLY_ROOTS or not SOURCE_ONLY_REQUIRED <= files:
        return False
    return all(is_release_file(name) for name in files)


def is_release_file(name):
    return (name in SOURCE_ONLY_REQUIRED or name in SOURCE_ONLY_AUXILIARY
            or SOURCE_ONLY_CODE.fullmatch(name) or SOURCE_ONLY_WHEEL.fullmatch(name))


def inspect_empty_stage(path, device, cutoff, *, sudoers=False, remove=None):
    """Recognize an empty deployment tree and use rmdir exclusively when removing it."""
    flags = os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW
    with ExitStack() as handles:
        def open_directory(name, parent=None):
            fd = os.open(name, flags, dir_fd=parent)
            handles.callback(os.close, fd)
            return fd

        parent = open_directory(path.parent)
        root = open_directory(path.name, parent)
        top = os.fstat(root)
        if (stat.S_IMODE(top.st_mode) != 0o700 or top.st_dev != device
                or (top.st_uid != 0 and (sudoers or not 1000 <= top.st_uid < 60000))
                or (sudoers and top.st_gid != 0)):
            return None
        entries = {}
        allowed = {'0'} if sudoers else EMPTY_STAGE_DIRS

        def collect(directory, owner_fd, name, relative):
            info = os.fstat(directory)
            owner_ok = (info.st_uid == top.st_uid or (sudoers and relative == '0'
                        and 1000 <= info.st_uid < 60000))
            modified = max(info.st_mtime, info.st_ctime) if sudoers else info.st_mtime
            if (not owner_ok or info.st_dev != device or info.st_mode & 0o022 or modified > cutoff):
                return False
            entries[relative] = (owner_fd, name, info)
            with os.scandir(directory) as children:
                for child in children:
                    subpath = f'{relative}/{child.name}' if relative else child.name
                    if subpath not in allowed or not child.is_dir(follow_symlinks=False):
                        return False
                    child_fd = open_directory(child.name, directory)
                    if not collect(child_fd, directory, child.name, subpath):
                        return False
            return True

        if not collect(root, parent, path.name, ''):
            return None
        stamps = sorted((name, signature(info)) for name, (_, _, info) in entries.items())
        digest = hashlib.sha256(repr((path.name, stamps)).encode()).hexdigest()
        kind = 'sudoers_empty' if sudoers else 'deployment'
        item = {'id': kind + ':' + digest, 'name': path.name, 'kind': kind,
                'location': '/tmp',
                'size': sum(info.st_blocks * 512 for _, _, info in entries.values()),
                'modified': max(info.st_mtime for _, _, info in entries.values())}
        if not sudoers:
            item.update(deployment_type='stage', empty_stage=True)
        if remove is not None:
            if remove != item:
                return None
            # Each parent stays open. Recheck identities before touching any directory.
            for parent_fd, name, info in entries.values():
                if signature(os.stat(name, dir_fd=parent_fd, follow_symlinks=False)) != signature(info):
                    return None
            for parent_fd, name, info in reversed(list(entries.values())):
                current = os.stat(name, dir_fd=parent_fd, follow_symlinks=False)
                if (current.st_dev, current.st_ino) != (info.st_dev, info.st_ino):
                    raise OSError('deployment directory changed')
                os.rmdir(name, dir_fd=parent_fd)
        return item


def inspect_empty_sudoers(path, device, mounts, cutoff, *, remove=None):
    absolute = path.as_posix()
    if (not SUDOERS_STAGE.fullmatch(path.name)
            or any(mount == absolute or mount.startswith(absolute + '/') for mount in mounts)):
        return None
    return inspect_empty_stage(path, device, cutoff, sudoers=True, remove=remove)


def sudoers_candidates():
    root = DEPLOY_TMP.lstat()
    if (not stat.S_ISDIR(root.st_mode) or root.st_uid != 0
            or (root.st_mode & 0o022 and not root.st_mode & stat.S_ISVTX)):
        return []
    cutoff = time.time() - TEMP_MIN_AGE
    mounts = mount_points()
    found = []
    for path in sorted(DEPLOY_TMP.iterdir()):
        if not SUDOERS_STAGE.fullmatch(path.name):
            continue
        try:
            item = inspect_empty_sudoers(path, root.st_dev, mounts, cutoff)
        except OSError:
            continue
        if item:
            found.append(item)
    return found


def inspect_deployment(path, device, mounts, cutoff, held=None):
    def preserve(reason, ready=None, where=None):
        if held is not None:
            held.update(reason=reason, ready=ready, where=where)

    absolute = path.as_posix()
    if any(mount == absolute or mount.startswith(absolute + '/') for mount in mounts):
        preserve('mount')
        return None
    info = path.lstat()
    if DEPLOY_STAGE.fullmatch(path.name) and stat.S_ISDIR(info.st_mode):
        if empty := inspect_empty_stage(path, device, cutoff):
            return empty
    if not safe_stage_node(info, device):
        preserve('ownership_or_type')
        return None
    if (ready := max(info.st_mtime, info.st_ctime)) > cutoff:
        preserve('recent_metadata' if info.st_mtime <= cutoff else 'recent', ready + TEMP_MIN_AGE)
        return None
    is_archive = bool(DEPLOY_ARCHIVE.fullmatch(path.name))
    stamps = [('', signature(info))]
    size = info.st_blocks * 512
    modified = info.st_mtime
    if is_archive:
        if not stat.S_ISREG(info.st_mode) or not archive_marker(path):
            return None
    else:
        if (not DEPLOY_STAGE.fullmatch(path.name) or not stat.S_ISDIR(info.st_mode)
                or stat.S_IMODE(info.st_mode) != 0o700):
            preserve('ownership_or_type')
            return None
        files, directories = set(), set()
        directories_to_scan = [path]
        recent = (0, None, 'recent')
        while directories_to_scan:
            directory = directories_to_scan.pop()
            with os.scandir(directory) as children:
                for child in children:
                    if len(stamps) >= STAGE_ENTRY_LIMIT:
                        preserve('entry_limit')
                        return None
                    details = child.stat(follow_symlinks=False)
                    entry = Path(child.path)
                    relative = entry.relative_to(path).as_posix()
                    if not safe_stage_node(details, device):
                        preserve('ownership_or_type', where=relative)
                        return None
                    timestamp = max(details.st_mtime, details.st_ctime)
                    if timestamp > recent[0]:
                        reason = 'recent_metadata' if details.st_mtime <= cutoff else 'recent'
                        recent = (timestamp, relative, reason)
                    stamps.append((relative, signature(details)))
                    modified = max(modified, details.st_mtime)
                    size += details.st_blocks * 512
                    if stat.S_ISDIR(details.st_mode):
                        directories.add(relative)
                        directories_to_scan.append(entry)
                    else:
                        files.add(relative)
        if recent[0] > cutoff:
            preserve(recent[2], recent[0] + TEMP_MIN_AGE, recent[1])
            return None
        if not known_stage_payload(path, files, directories):
            preserve('unrecognized_contents')
            return None
    digest = hashlib.sha256(repr((path.name, sorted(stamps))).encode()).hexdigest()
    return {'id': 'deployment:' + digest, 'name': path.name, 'kind': 'deployment',
            'location': '/tmp', 'deployment_type': 'archive' if is_archive else 'stage',
            'size': size, 'modified': modified}


def deployment_candidates(held=None):
    root = DEPLOY_TMP.lstat()
    if (not stat.S_ISDIR(root.st_mode) or root.st_uid != 0
            or (root.st_mode & 0o022 and not root.st_mode & stat.S_ISVTX)):
        return []
    mounts = mount_points()
    cutoff = time.time() - TEMP_MIN_AGE
    archives, stages = [], []
    paths = sorted(DEPLOY_TMP.iterdir())
    retained = []
    for path in paths:
        if not DEPLOY_ARCHIVE.fullmatch(path.name):
            continue
        try:
            info = path.lstat()
        except OSError:
            continue
        if stat.S_ISREG(info.st_mode) and safe_stage_node(info, root.st_dev):
            retained.append((info.st_mtime_ns, path.name))
    keep = {name for _, name in sorted(retained, reverse=True)[:KEEP_ARCHIVES]}
    for path in paths:
        is_archive = bool(DEPLOY_ARCHIVE.fullmatch(path.name))
        if path.name in keep or (not is_archive and not DEPLOY_STAGE.fullmatch(path.name)):
            continue
        status = {'name': path.name} if held is not None and not is_archive else None
        try:
            item = inspect_deployment(path, root.st_dev, mounts, cutoff, status)
        except (OSError, EOFError, ValueError, zlib.error):
            item = None
            if status is not None:
                status['reason'] = 'unreadable'
        if item:
            (archives if is_archive else stages).append(item)
        elif status is not None:
            held.append(status)
    return sorted(archives + stages, key=lambda item: (-item['size'], item['name']))


def in_use(paths):
    # Older deployments use the same lock. Also preserve entries a process still has open.
    active = set()
    if not paths:
        return active
    prefix = str(DEPLOY_TMP) + '/'
    for process in Path('/proc').iterdir():
        if not process.name.isdigit():
            continue
        links = [process / name for name in ('cwd', 'root', 'exe')]
        try:
            links.extend((process / 'fd').iterdir())
        except OSError:
            pass
        for link in links:
            try:
                location = os.readlink(link)
            except OSError:
                continue
            if location.startswith(prefix):
                name = location.removeprefix(prefix).split('/', 1)[0]
                if name in paths:
                    active.add(name)
    return active


def cleanup(selected):
    removed = failed = size = 0
    descriptor = os.open(LOCK, os.O_RDONLY | os.O_CREAT | os.O_NOFOLLOW | os.O_NONBLOCK, 0o600)
    with os.fdopen(descriptor, 'rb') as lock:
        info = os.fstat(lock.fileno())
        if not stat.S_ISREG(info.st_mode) or info.st_uid != 0:
            raise ValueError('unexpected deployment lock')
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        found = candidates() if any(key.startswith('history:') for key in selected) else []
        if any(key.startswith('deployment:') for key in selected):
            found.extend(deployment_candidates())
        if any(key.startswith('sudoers_empty:') for key in selected):
            found.extend(sudoers_candidates())
        busy = in_use({item['name'] for item in found
                       if item['kind'] in ('deployment', 'sudoers_empty') and item['id'] in selected})
        for item in found:
            if item['id'] not in selected:
                continue
            if item['kind'] == 'sudoers_empty':
                if item['name'] in busy:
                    continue
                try:
                    if not inspect_empty_sudoers(DEPLOY_TMP / item['name'], DEPLOY_TMP.stat().st_dev,
                                                 mount_points(), time.time() - TEMP_MIN_AGE, remove=item):
                        continue
                except OSError:
                    failed += 1
                else:
                    removed += 1
                    size += item['size']
                continue
            if item['kind'] == 'deployment':
                if item['name'] in busy:
                    continue
                path = DEPLOY_TMP / item['name']
                try:
                    if inspect_deployment(path, DEPLOY_TMP.stat().st_dev, mount_points(),
                                          time.time() - TEMP_MIN_AGE) != item:
                        continue
                    if item.get('empty_stage'):
                        if not inspect_empty_stage(path, DEPLOY_TMP.stat().st_dev,
                                                   time.time() - TEMP_MIN_AGE, remove=item):
                            continue
                    elif item['deployment_type'] == 'stage':
                        if not shutil.rmtree.avoids_symlink_attacks:
                            raise ValueError('safe directory removal unavailable')
                        shutil.rmtree(path)
                    else:
                        path.unlink()
                except OSError:
                    failed += 1
                else:
                    removed += 1
                    size += item['size']
                continue
            path = BACKUPS / item['name']
            try:
                if inspect_folder(path) != item:
                    continue
                for name in ('runtime.tar.gz', 'website.tar.gz', 'new-source-files.txt'):
                    (path / name).unlink(missing_ok=True)
                path.rmdir()
            except OSError:
                failed += 1
            else:
                removed += 1
                size += item['size']
    return {'removed': removed, 'skipped': len(selected) - removed - failed, 'failed': failed, 'bytes': size}


def deleted_open(device):
    files = {}
    for process in Path('/proc').iterdir():
        if not process.name.isdigit():
            continue
        try:
            with os.scandir(process / 'fd') as handles:
                for handle in handles:
                    try:
                        info = handle.stat()
                    except OSError:
                        continue
                    if info.st_dev == device and not info.st_nlink and stat.S_ISREG(info.st_mode):
                        files[info.st_ino] = info.st_blocks * 512
        except OSError:
            continue
    return sum(files.values())


def classify(raw):
    # du includes descendants in all parent totals. Deduct each named subtree once.
    sizes = {}
    history = stages = 0
    for record in raw.split(b'\0'):
        size, _, name = record.partition(b'\t')
        if not size.isdigit():
            continue
        name = os.fsdecode(name)
        if name in GROUPS:
            sizes[name] = int(size)
        elif name.startswith('/var/backups/') and BACKUP_PATTERN.fullmatch(name.removeprefix('/var/backups/')):
            history += int(size)
        elif re.fullmatch(r'/tmp/auditcabin-site-update\.[A-Za-z0-9]{6}', name):
            stages += int(size)
    if '/' not in sizes:
        raise ValueError('incomplete host inventory')
    result = sizes.copy()
    for path, size in sizes.items():
        if path != '/':
            parent = next(str(p) for p in Path(path).parents if str(p) in sizes)
            result[parent] -= size
    for parent, key, amount in (('/var/backups', '/var/backups/auditcabin-website-before.*', history),
                                ('/tmp', '/tmp/auditcabin-site-update.*', stages)):
        if parent in result and amount:
            result[key] = amount
            result[parent] -= amount
    return result


def inventory():
    data = subprocess.run(['/usr/bin/du', '-x', '-B1', '--max-depth=3', '--null', '--', '/'],
                          capture_output=True, timeout=14)
    device = Path('/').stat().st_dev
    groups = classify(data.stdout)
    groups['(deleted)'] = deleted_open(device)
    return {'groups': groups, 'device': device, 'partial': bool(data.returncode)}


def main():
    command = json.loads(sys.stdin.buffer.readline(80000))
    if command == 'inventory':
        return inventory()
    if command == 'candidates':
        held = []
        deployments = deployment_candidates(held)
        empty_sudoers = sudoers_candidates()
        busy = in_use({item['name'] for item in deployments + empty_sudoers})
        held.extend({'name': item['name'], 'reason': 'in_use'} for item in deployments
                    if item['name'] in busy and item['deployment_type'] == 'stage')
        return {'items': candidates() + [item for item in deployments + empty_sudoers if item['name'] not in busy],
                'held_stages': sorted(held, key=lambda item: item['name'])[:100],
                'held_stage_count': len(held),
                'deployment_available': True,
                'source_only_stages': True, 'empty_stages': True, 'empty_sudoers_available': True}
    if isinstance(command, list) and 0 < len(command) <= 1000 and all(
            isinstance(key, str) and HOST_ID.fullmatch(key) for key in command):
        return cleanup(set(command))
    raise ValueError('unsupported storage request')


if __name__ == '__main__':
    try:
        print(json.dumps(main()), flush=True)
    except (OSError, ValueError, subprocess.SubprocessError):
        print('{"error":true}', flush=True)
