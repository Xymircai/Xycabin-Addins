"""Site maintenance package for the catalog migration, run as the existing service user."""
import hashlib
import json
import os
from pathlib import Path
import sys


def require(ok, message):
    if not ok:
        raise RuntimeError(message)


SITE = Path('/opt/auditcabin/repo/C-03-Website·Xycabin')
DATABASE = Path('/var/lib/auditcabin/xycabin.sqlite3')
EXPECTED = '9720e087c8487e2b2f6fa2739929aa05920e58129eae4d5b8609267e069abce8'
PREVIOUS = '0025_audit_target_action'
TARGET = '0026_category_navigation_remove_resource_groups'
phase = sys.argv[1]
require(phase in ('before', 'offline', 'migrate', 'after'), 'unexpected phase')
require(Path.cwd() == SITE/'src' and DATABASE.is_file() and DATABASE.resolve() == DATABASE, 'unexpected paths')
sys.path.insert(0, str(Path.cwd()))
os.environ['DJANGO_SETTINGS_MODULE'] = 'xyserver.settings'
import django
django.setup()
from django.conf import settings
from django.core.management import call_command
from django.db import connection
from django.db.migrations.executor import MigrationExecutor
from django.urls import Resolver404, resolve

cfg = connection.settings_dict
fp = hashlib.sha256(json.dumps([str(cfg[k]) for k in ('ENGINE','HOST','PORT','NAME')]).encode()).hexdigest()
require(settings.PRODUCTION and settings.SITE_ROOT == SITE and fp == EXPECTED, 'wrong production settings')
require(connection.vendor == 'sqlite' and Path(cfg['NAME']) == DATABASE, 'wrong database')
if phase in ('before', 'after'):
    with connection.cursor() as cursor:
        cursor.execute('PRAGMA query_only = ON')


def query(sql):
    with connection.cursor() as cursor:
        cursor.execute(sql)
        return cursor.fetchall()


def schema(updated):
    names = [r[0] for r in query("SELECT name FROM django_migrations WHERE app='xycabin' ORDER BY name")]
    require(PREVIOUS in names and names[-1] == (TARGET if updated else PREVIOUS), 'migration baseline')
    require(('xycabin_resourcegroup' in connection.introspection.table_names()) != updated, 'legacy table')
    require(('group_id' in [c[1] for c in query('PRAGMA table_info(xycabin_resource)')]) != updated, 'legacy column')
    require(('show_in_nav' in [c[1] for c in query('PRAGMA table_info(xycabin_category)')]) == updated, 'navigation')
    require(query('SELECT COUNT(*) FROM xycabin_sitesettings WHERE key=\'main\'') == [(1,)], 'wrong site')
    print('PASS schema', names[-1], fp, flush=True)


def preserved_data():
    # Check all existing rows (including unpublished and recycled files) without logging row contents.
    result = {}
    for table in ('xycabin_category', 'xycabin_resource', 'xycabin_resource_permitted_users'):
        cols = sorted(c[1] for c in query('PRAGMA table_info(' + table + ')') if c[1] not in ('group_id', 'show_in_nav'))
        require('id' in cols and all(k.replace('_','').isalnum() for k in cols), 'unexpected table schema')
        sql = 'SELECT ' + ','.join('"' + k + '"' for k in cols) + ' FROM ' + table + ' ORDER BY id'
        h = hashlib.sha256()
        with connection.cursor() as cur:
            cur.execute(sql)
            for row in cur:
                h.update(repr(row).encode('utf8') + b'\n')
        result[table] = h.digest()
    return result


def integrity():
    require(query('PRAGMA quick_check') == [('ok',)] and not query('PRAGMA foreign_key_check'),
            'database integrity or foreign key failure')


def check_page(updated):
    from xyserver import views, site_gate, services
    from xyserver.site_bundles import compile_snapshot
    page, packages = views.site_delivery()
    require('id="login-gate"' in site_gate.login_page(page), 'login template')
    _, assets = compile_snapshot(page)
    require(set(assets) == {'core','style','library','food','travel','admin'}, 'missing asset')
    print('bundles', json.dumps({kind: asset.url for kind, asset in assets.items()}))
    if not updated:
        print('legacy counts', query('SELECT COUNT(*) FROM xycabin_resourcegroup')[0][0],
              query('SELECT COUNT(*) FROM xycabin_resource WHERE group_id IS NOT NULL')[0][0])
        return
    require(all(token in page for token in ('履职行稳致远，栖心自在圆满', '生活本身，即是馈赠', 'show_in_nav',
                                            'startHomeWeather', 'learning-group-toggle')), 'frontend marker')
    require('learning-resource-group-filter' not in page and 'renderResourceGroups' not in page, 'legacy frontend')
    for url in ('/api/admin/categories/skills/groups/', '/api/admin/resources/ppt-master/group/'):
        try:
            resolve(url)
        except Resolver404:
            continue
        raise RuntimeError('legacy API remains')
    from django.contrib.auth.models import AnonymousUser
    from django.http import QueryDict
    from xyserver.catalog_library import list_catalog
    from xyserver.models import Category
    from xyserver.learning import GROUPS
    guest = AnonymousUser()
    categories = services.public_site(packages, user=guest)['categories']
    require(all('show_in_nav' in row and 'groups' not in row for row in categories), 'category data')
    for cat in Category.objects.filter(visible=True).exclude(slug__in=services.NON_CATALOG_CATEGORIES):
        params = QueryDict('', mutable=True)
        params.setlist('group', list(GROUPS))
        result = list_catalog(cat, None, guest, params)
        require(sum(g['count'] for g in result['groups']) == result['total'], 'group count')
        require(all(len(row['group_path']) == 6 for row in result['items']), 'grouping depth')
    print('PASS public categories', len(categories), 'top', sum(1 for c in categories if c['show_in_nav']),
          'configuration backup directory', services.config_backup_root().is_dir())


try:
    schema(phase == 'after')
    if phase == 'offline':
        if query('PRAGMA journal_mode')[0][0].lower() == 'wal':
            require(query('PRAGMA wal_checkpoint(TRUNCATE)')[0][0] == 0, 'database has active writers')
        integrity()
    elif phase == 'migrate':
        executor = MigrationExecutor(connection)
        plan = executor.migration_plan([('xycabin', TARGET)])
        require([(m.app_label, m.name, reverse) for m, reverse in plan] == [('xycabin', TARGET, False)],
                'unexpected migration plan')
        original = preserved_data()
        call_command('migrate', 'xycabin', TARGET, interactive=False, verbosity=1)
        schema(True)
        integrity()
        require(preserved_data() == original, 'catalog content changed')
        require(not query('SELECT id FROM xycabin_category WHERE show_in_nav != 0 OR show_in_nav IS NULL LIMIT 1'),
                'incorrect migration default')
        print('PASS catalog contents, permissions and references unchanged')
    else:
        call_command('check', verbosity=0)
        check_page(phase == 'after')
    print('PASS phase', phase, flush=True)
finally:
    connection.close()
