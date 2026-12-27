"""File desk release, schema pinned to 0026, run as the existing service user."""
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

    if updated:
        from xyserver import server_files
        require(resolve('/api/admin/server-files/').func == server_files.desk, 'file bridge not wired')
        require(all(token in page for token in ('服务器文件', 'function serverFilesPage(', '隔离区与未展开',
                "if(has('invoice_cost'))section('调用API'", 'const canList=[')), 'missing r31 features')
        from django.test import RequestFactory
        from xyserver.models import User
        req = RequestFactory().post('/api/admin/server-files/',data={},content_type='application/json')
        req.user = User(is_staff=True,is_active=True,grants=['site','cleanup'])
        require(server_files.desk(req).status_code==403, 'owner-only guard')
        print('PASS invoice tabs and server-files guard')
    import socket
    if hasattr(socket, 'AF_UNIX') and Path('/run/auditcabin-desk/files.sock').is_socket():
        with socket.socket(socket.AF_UNIX,socket.SOCK_STREAM) as client:
            client.settimeout(5)
            client.connect('/run/auditcabin-desk/files.sock')
            client.sendall(b'{"op":"list","path":"/"}\n')
            meta=json.loads(client.makefile('rb').readline())
            require(meta.get('protected') and meta.get('count',0)>0, 'desk connection failed')
            print('PASS desk socket connected',meta['count'])
    else:
        print('Desk socket not initialized')


try:
    schema(True)
    if phase == 'offline':
        if query('PRAGMA journal_mode')[0][0].lower() == 'wal':
            require(query('PRAGMA wal_checkpoint(TRUNCATE)')[0][0] == 0, 'database has active writers')
        integrity()
    elif phase == 'migrate':
        executor = MigrationExecutor(connection)
        require(not executor.migration_plan(executor.loader.graph.leaf_nodes()), 'unexpected migrations')
        integrity()
        print('PASS no schema changes')
    else:
        call_command('check', verbosity=0)
        check_page(phase == 'after')
    print('PASS phase', phase, flush=True)
finally:
    connection.close()
