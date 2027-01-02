"""Benchmark a packaged Cabin page in a disposable local SQLite database."""
import argparse
from collections import Counter
import gzip
import hashlib
import io
import json
import math
import os
from pathlib import Path
import re
import shutil
import statistics
import sys
from tempfile import TemporaryDirectory
from time import perf_counter
from unittest.mock import patch

SRC = Path(__file__).resolve().parents[1]
SITE = SRC.parents[1]
BUILD = SITE / 'AD-Temporary Space/build'


def sample(client, path, n):
    from django.db import connection
    from django.test.utils import CaptureQueriesContext

    def get():
        response = client.get(path)
        if response.status_code != 200:
            raise RuntimeError(f'{path} failed ({response.status_code})')
        return response

    def queries():
        with CaptureQueriesContext(connection) as log:
            response = get()
        counts = Counter()
        for record in log:
            table = re.search(r'(?:FROM|INTO|UPDATE) "([^"]+)"', record['sql'])
            counts[table[1] if table else record['sql'].split()[0]] += 1
        return response.content, {'sql_count': len(log), 'breakdown': counts}

    _, first = queries()
    content, repeat = queries()
    times = []
    for _ in range(n):
        start = perf_counter()
        get()
        times.append((perf_counter() - start) * 1000)
    return {
        'path': path, 'first': first, 'repeat': repeat,
        'payload': {'bytes': len(content), 'gzip6_bytes': len(gzip.compress(content, compresslevel=6))},
        'warm': {'n': n, 'median_ms': round(statistics.median(times), 2),
                 'p95_ms': round(sorted(times)[math.ceil(n * .95) - 1], 2)},
    }


def benchmark(page, n, events):
    import django
    import site_core
    from django.core.management import call_command
    from django.test import Client
    from xyserver.models import AuditEvent, Category, Resource, User

    call_command('migrate', interactive=False, verbosity=0)
    call_command('bootstrap_site', stdout=io.StringIO())
    client = Client()
    result = {
        'method': 'Django Client, temporary SQLite, single client, no network, gzip simulated. SQL includes transaction statements.',
        'html_sha256': hashlib.sha256(page.read_bytes()).hexdigest(),
        'django': django.get_version(), 'python': sys.version.split()[0],
        'seed': {'categories': Category.objects.count(), 'resources': Resource.objects.count()},
        'guest': sample(client, '/', n),
    }
    client.force_login(User.objects.create_user('perf_sample'))
    result['inline'] = sample(client, '/?cabin_inline=1', n)
    result['home'] = sample(client, '/', n)
    from xyserver.site_bundles import bundles
    from xyserver.views import delivery_parts
    assets = bundles(delivery_parts()[0])[1]
    if not assets:
        raise RuntimeError('Unsupported snapshot used the inline fallback')
    result['assets'] = {key: {'bytes': len(asset.content), 'gzip6_bytes': len(asset.compressed)}
                        for key, asset in assets.items()}
    prior = result['inline']['payload']['gzip6_bytes']
    warm = result['home']['payload']['gzip6_bytes']
    cold = warm + sum(len(assets[key].compressed) for key in ('core', 'style'))
    result['page_and_code'] = {
        'inline_gzip': prior, 'first_gzip': cold, 'repeat_gzip': warm,
        'first_saved_percent': round(100 * (1 - cold / prior), 2),
        'repeat_saved_percent': round(100 * (1 - warm / prior), 2),
    }
    with patch.object(site_core, 'tutorial_files', wraps=site_core.tutorial_files) as lookup:
        client.get('/')
        result['tutorial_lookups'] = lookup.call_count
    result['combined'] = sample(client, '/api/auth/session/?music=1', n)
    if events:
        for start in range(0, events, 500):
            AuditEvent.objects.bulk_create([AuditEvent(action='other.action', target=str(i))
                                            for i in range(start, min(events, start + 500))])
        result[f'synthetic_{events}_unrelated_events'] = sample(client, '/', n)
    print(json.dumps(result, indent=2, ensure_ascii=False))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--html', type=Path, default=SITE / 'AA-Program/XyCabin.html')
    parser.add_argument('--samples', type=int, default=30)
    parser.add_argument('--events', type=int, default=50000)
    args = parser.parse_args()
    if args.samples < 1 or args.events < 0:
        parser.error('Use positive samples and a non-negative event count')
    sys.path.insert(0, str(SRC))
    BUILD.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=BUILD, prefix='home-benchmark-') as tmp:
        root = Path(tmp) / 'site'
        # Keep version resolution independent of any in-progress sibling add-in build.
        program = root / 'AA-Program'
        program.mkdir(parents=True)
        shutil.copyfile(args.html, program / 'XyCabin.html')
        config = 'C3-XycabinSite_Configure.py'
        shutil.copyfile(SITE / 'AA-Program' / config, program / config)
        shutil.copytree(SITE / 'AB-Resource', root / 'AB-Resource', symlinks=True,
                        ignore=shutil.ignore_patterns('*.zip'))
        scripts = root / 'AC-Original Code/src'
        scripts.mkdir(parents=True)
        for name in ('site_motion.js', 'site_api.js', 'site_auth.js', 'site_gate.js'):
            shutil.copyfile(SRC / name, scripts / name)
        os.environ.update(XYCABIN_ENV='test', XYCABIN_DB_ENGINE='sqlite', XYCABIN_RUNTIME=tmp,
                          DJANGO_SETTINGS_MODULE='xyserver.settings', XYCABIN_ALLOWED_HOSTS='testserver')
        import django
        django.setup()
        from django.conf import settings
        from django.db import connections
        settings.SITE_ROOT = root
        db = settings.DATABASES['default']
        if db['ENGINE'] != 'django.db.backends.sqlite3' or db['NAME'] != Path(tmp) / 'xycabin.sqlite3':
            raise RuntimeError('Refusing to benchmark a non-isolated database')
        try:
            benchmark(program / 'XyCabin.html', args.samples, args.events)
        finally:
            connections.close_all()


if __name__ == '__main__':
    main()
