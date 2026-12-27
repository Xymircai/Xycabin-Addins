"""Run in the service environment, never use a workstation database."""
import hashlib, json, os, sys
from pathlib import Path
os.environ['DJANGO_SETTINGS_MODULE'] = 'xyserver.settings'
import django
django.setup()
from django.conf import settings
from django.db import connection
from xyserver import models

root, phase, expected = sys.argv[1:]
if Path(settings.SITE_ROOT).resolve() != Path(root) or Path(models.__file__).resolve() != Path.cwd()/'xyserver/models.py':
    raise RuntimeError('Django SITE_ROOT or imported module mismatch')
cfg = connection.settings_dict
fingerprint = hashlib.sha256(json.dumps([str(cfg[k]) for k in ('ENGINE','HOST','PORT','NAME')]).encode()).hexdigest()
if expected and fingerprint != expected:
    raise RuntimeError('database changed')
before = ('xycabin','0024_invoice_center')
after = ('xycabin','0025_audit_target_action')
catalog = '0026_category_navigation_remove_resource_groups'
def state():
    with connection.cursor() as cur:
        cur.execute("SELECT name FROM django_migrations WHERE app=%s", ['xycabin'])
        names = {r[0] for r in cur.fetchall()}
        if before[1] not in names or any(n>before[1] and n not in (after[1], catalog) for n in names):
            raise RuntimeError('unexpected migrations or missing 0024_invoice_center')
        if catalog in names:
            tables = connection.introspection.table_names(cur)
            def columns(table):
                return {c.name for c in connection.introspection.get_table_description(cur, table)}
            if ('xycabin_resourcegroup' in tables or 'group_id' in columns('xycabin_resource')
                    or 'show_in_nav' not in columns('xycabin_category')):
                raise RuntimeError('catalog migration mismatch')
        index = connection.introspection.get_constraints(cur, models.AuditEvent._meta.db_table).get('audit_target_action')
        if after[1] in names:
            if not index or not index['index'] or index['columns']!=['target','action']:
                raise RuntimeError('index differs from migration')
            return 'after'
        if index:
            raise RuntimeError('unmanaged index exists')
        return 'before'

if connection.vendor not in ('postgresql','sqlite'):
    raise RuntimeError('unsupported database')
if state()!='after':
    raise RuntimeError('r22 audit index missing')
from django.urls import resolve, Resolver404
from django.test import RequestFactory
from types import SimpleNamespace
from xyserver import services, site_gate, views
if not all((hasattr(services,'catalog_edits'),hasattr(site_gate,'gate_styles'))):
    raise RuntimeError('unexpected r22 backend')
page,*_ = views.delivery_parts()
gate = site_gate.login_page(page)
if 'id="login-gate"' not in gate or 'id="site-data"' in gate:
    raise RuntimeError('unexpected guest page')
from xyserver import invoice_api
from openpyxl import Workbook
if resolve('/api/invoices/list/').func != invoice_api.api:
    raise RuntimeError('unexpected invoice API')
active='function invoiceHeaderFilters(' in page
if phase=='after' and not active:
    raise RuntimeError('incorrect invoice frontend')
if hasattr(views,'bundles'):
    from xyserver.site_bundles import compile_snapshot
    shell,assets=compile_snapshot(page)
    key='library' if phase=='after' else 'core'
    if (b'function invoiceHeaderFilters(' in assets[key].content)!=active:
        raise RuntimeError('unexpected cached script')
    print('bundles',json.dumps({k:a.url for k,a in assets.items()}))
elif phase=='after':
    raise RuntimeError('missing bundles')
if active:
    from xyserver import invoice_columns
    if len(invoice_columns.COLUMNS)!=12 or 'operation' not in invoice_api.report.__code__.co_varnames:
        raise RuntimeError('invoice backend not installed')
    for field in invoice_columns.COLUMNS:
        list(invoice_columns.choices(models.InvoiceRecord.objects.none(),field))
if phase=='after':
    from xyserver import runtime_workers, file_offload, site_delivery
    if views.read_site_delivery!=site_delivery.read_site_delivery:
        raise RuntimeError('unexpected delivery module')
    print('runtime',runtime_workers.web_threads(),'threads',runtime_workers.job_mode(),'jobs')
    print('DELIVERY',json.dumps({'root':str(settings.RUNTIME_ROOT),'folders':list(file_offload.ROOTS),
                                 'prefix':file_offload.PREFIX},ensure_ascii=False))
    if set(assets)!={'core','style','library','food','travel','admin'}:
        raise RuntimeError('incorrect bundle manifest')
print('Django OK' ,django.get_version(),connection.vendor,phase,Path.cwd())
print('DBID',fingerprint)
