"""Serve with one web process and supervised, service-bound job processes."""
from contextlib import contextmanager
import logging
import os
from pathlib import Path
import signal
import subprocess
import sys
from threading import Event, Thread

from django.conf import settings

log = logging.getLogger(__name__)
_managed = False


def managed():
    return _managed


def _production_pg():
    return settings.PRODUCTION and settings.DATABASES['default']['ENGINE'].endswith('postgresql')


def web_threads():
    value = int(os.environ.get('XYCABIN_WEB_THREADS', '6' if _production_pg() else '4'))
    if not 2 <= value <= 32:
        raise ValueError('XYCABIN_WEB_THREADS must be between 2 and 32')
    return value


def job_mode():
    default = 'process' if _production_pg() and os.name == 'posix' else 'thread'
    mode = os.environ.get('XYCABIN_JOB_MODE', default)
    if mode not in ('thread', 'process'):
        raise ValueError('Invalid XYCABIN_JOB_MODE')
    return mode


def _start(role):
    # The read end hits EOF even on a sudden web-process exit. Never pass
    # secrets on the command line or inherit listening sockets.
    return subprocess.Popen([sys.executable, '-B', '-m', 'xyserver.runtime_workers', role],
                            cwd=Path(__file__).resolve().parents[1], stdin=subprocess.PIPE,
                            close_fds=True)


def _watch(children, stop):
    while not stop.wait(3):
        for role, proc in children.items():
            if proc.poll() is not None:
                log.error('%s worker exited (%s), restarting', role, proc.returncode)
                proc.stdin.close()
                try:
                    children[role] = _start(role)
                except OSError:
                    log.exception('Cannot start %s worker', role)


@contextmanager
def background():
    global _managed
    if job_mode() == 'thread':
        from .recycle import start_cleanup
        stop = start_cleanup()
        try:
            yield
        finally:
            stop.set()
        return
    stop = Event()
    children = {}
    watcher = Thread(target=_watch, args=(children, stop), name='job-monitor', daemon=True)
    try:
        for role in ('invoice', 'cleanup'):
            children[role] = _start(role)
        watcher.start()
        _managed = True
        yield
    finally:
        _managed = False
        stop.set()
        if watcher.ident:
            watcher.join()
        for proc in children.values():
            proc.stdin.close()
        for proc in children.values():
            try:
                proc.wait(timeout=30)
            except subprocess.TimeoutExpired:
                proc.kill()
                proc.wait()


def worker(role):
    import django
    django.setup()
    from django.db import connections
    from .invoice_jobs import work_loop
    from .recycle import cleanup_once
    stop = Event()
    signal.signal(signal.SIGTERM, lambda *_: stop.set())

    def watch_parent():
        os.read(0, 1)
        stop.set()

    Thread(target=watch_parent, daemon=True).start()
    with (settings.RUNTIME_ROOT / (role + '.worker.lock')).open('a') as lock:
        if os.name == 'posix':
            import fcntl
            # Serialise overlapping restarts and avoid two maintenance scans.
            while not stop.is_set():
                try:
                    fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
                    break
                except BlockingIOError:
                    stop.wait(2)
        try:
            if role == 'invoice':
                work_loop(stop)
            else:
                while not stop.is_set():
                    cleanup_once()
                    stop.wait(300)
        finally:
            connections.close_all()


if __name__ == '__main__':
    if sys.argv[1:] not in (['invoice'], ['cleanup']):
        sys.exit('Expected invoice or cleanup')
    os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'xyserver.settings')
    worker(sys.argv[1])
