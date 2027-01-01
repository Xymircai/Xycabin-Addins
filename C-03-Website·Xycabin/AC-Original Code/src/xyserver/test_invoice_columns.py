"""End-to-end report filters, all-page exports and folder boundaries."""
import io
from datetime import timedelta
from decimal import Decimal

from django.core.management import call_command
from django.test import TestCase
from django.utils import timezone
from openpyxl import load_workbook

from .models import FolderInvoicePolicy, InvoiceDocument, InvoiceRecord, LearningItem, User
from .invoice_columns import COLUMNS


class InvoiceColumnsTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        call_command('bootstrap_site', stdout=io.StringIO())
        cls.admin = User.objects.create_user('iv_admin', is_staff=True, is_superuser=True)
        cls.member = User.objects.create_user('iv_member')
        cls.staff = User.objects.create_user('iv_stats', is_staff=True, grants=['invoice_stats', 'invoice_original'])
        cls.folder = LearningItem.objects.create(name='Folder', name_key='folder', kind='folder', owner=cls.admin)
        cls.secret = LearningItem.objects.create(name='Private', name_key='private', audience='admin', kind='folder', owner=cls.admin)
        cls.config = FolderInvoicePolicy.objects.create(folder=cls.folder, grants={str(cls.staff.pk): {'invoice_stats': True}})

        def make(name, folder, owner, **kwargs):
            doc = InvoiceDocument.objects.create(filename=name, original=name, folder=folder, owner=owner, stage='released')
            return InvoiceRecord.objects.create(document=doc, page=1, **kwargs)
        now = timezone.now()
        cls.first = make('=1+2.pdf', cls.folder, cls.member, state='accepted', amount=Decimal('120.20'),
                         effective=Decimal('100.00'), fields={'number':'001234567890123456789','date':'20260203'},
                         checked=now, due=now+timedelta(days=2))
        make('receipt.pdf', cls.folder, cls.member, state='linked', kind='attachment',
             fields={'matched_invoice_id': 'rec:'+str(cls.first.pk)})
        make('second.pdf', cls.folder, cls.member, state='review', amount=Decimal('35.00'),
             fields={'number':'123','date':'20260204'})
        make('third.pdf', cls.folder, cls.staff, state='accepted', amount=Decimal('35.00'), effective=Decimal('35.00'))
        make('private-only.pdf', cls.secret, cls.admin, state='accepted', amount=Decimal('999.00'))

    def setUp(self):
        self.client.force_login(self.staff)

    def call(self, op, **data):
        return self.client.post('/api/invoices/'+op+'/', data, content_type='application/json')

    def sheet(self, **params):
        response = self.call('report_export', **params)
        self.assertEqual(response.status_code, 200)
        self.assertEqual(response['Cache-Control'], 'no-store')
        wb = load_workbook(io.BytesIO(b''.join(response.streaming_content)))
        self.addCleanup(wb.close)
        return wb.active

    def test_facets_count_across_pages_and_compose(self):
        columns = {'owner':{'values':['iv_member']},'state':{'values':['accepted']}}
        data = self.call('list', columns=columns, limit=1).json()
        self.assertEqual(data['stats']['total'], 1)
        self.assertEqual(data['stats']['attachments'], 1)
        self.assertEqual(data['items'][0]['id'], self.first.pk)
        owners = self.call('column_values', column='owner', columns=columns, limit=1).json()['items']
        self.assertEqual({i['value'] for i in owners}, {'iv_member','iv_stats'})
        counts = self.call('column_values', column='face', limit=1).json()['items']
        self.assertEqual([(x['value'], x['count']) for x in counts], [('35.00',2),('120.20',1)])
        for key in COLUMNS:
            with self.subTest(key=key):
                items = self.call('column_values', column=key).json()['items']
                self.assertEqual(sum(i['count'] for i in items), 3)
                for item in items:
                    for invert in (False, True):
                        response = self.call('list',columns={key:{'values':[item['value']],'exclude':invert}})
                        self.assertEqual(response.status_code, 200)
                        self.assertEqual(response.json()['stats']['total'], 3-item['count'] if invert else item['count'])

    def test_export_uses_report_order_and_plain_text(self):
        sheet = self.sheet(page=2, limit=1, sort='face', direction='desc',columns={'owner':{'values':['iv_member']}})
        self.assertEqual(sheet.max_row, 4)
        self.assertEqual(sheet['A2'].value, '=1+2.pdf')
        self.assertEqual(sheet['A2'].data_type, 's')
        self.assertEqual(sheet['D2'].value, '001234567890123456789')
        self.assertEqual(sheet['I2'].value, 120.2)
        self.assertEqual(sheet['J2'].value, 100)
        self.assertEqual(sheet['M2'].value, 1)
        self.assertEqual(sheet['A3'].value, 'receipt.pdf')
        self.assertEqual(sheet['H3'].value, '关联附件')
        self.assertIsNone(sheet['J3'].value)
        self.assertEqual(sheet['A4'].value, 'second.pdf')
        self.assertEqual(sheet.auto_filter.ref, 'A1:M4')
        stats = self.sheet(column='state', state='accepted', min='40')
        self.assertEqual(list(stats.values), [('状态','记录数'),('已入库',1)])
        self.assertEqual(self.call('report_export', q='nonexistent').status_code, 400)

    def test_export_rechecks_permissions_and_rejects_injection(self):
        self.assertEqual(self.call('column_values',column='document__owner__email').status_code,400)
        self.assertEqual(self.call('list',columns={'owner__email':{'values':['x']}}).status_code,400)
        self.assertEqual(self.call('list',columns={'face':{'values':['nan']}}).status_code,400)
        self.assertEqual(self.call('list',columns={'due':{'values':['n/a']}}).status_code,400)
        self.assertEqual(self.call('column_values', column='name', folder=str(self.secret.pk)).json()['items'],[])
        self.staff.grants=['invoice_original']
        self.staff.save()
        self.assertFalse(self.call('list').json()['can_export'])
        self.assertEqual(self.call('report_export').status_code,403)
        self.client.force_login(self.member)
        self.assertEqual(self.call('report_export', mine=True).status_code,403)
        self.assertEqual(self.call('column_values',column='name').status_code,403)
        self.client.logout()
        self.assertEqual(self.call('report_export').status_code,401)

    def test_account_caps_and_cost_only(self):
        from unittest.mock import patch
        self.config.grants={str(self.staff.pk):{'invoice_stats':False}}
        self.config.save()
        self.assertTrue(self.call('list').json()['can_export'])
        self.assertEqual(self.call('usage').status_code,403)
        self.staff.grants=['invoice_cost']
        self.staff.save()
        self.assertEqual(self.call('usage').json()['unverified_count'],1)
        items=self.call('verify',list_unverified=True).json()['items']
        self.assertEqual(len(items),1)
        self.assertEqual(items[0]['name'],'third.pdf')
        self.assertEqual(self.call('verify',id=self.first.pk).status_code,403)
        self.assertEqual(self.call('policy',folder=str(self.folder.pk),inherit=True).status_code,403)
        with patch('xyserver.invoice_api.jobs.queue_verify') as queue, patch('xyserver.invoice_api.jobs.wake'):
            self.assertEqual(self.call('verify',all_unverified=True).json()['queued'],1)
            queue.assert_called_once_with(self.staff,items[0]['id'])
        self.folder.download_password='locked'
        self.folder.save()
        self.assertEqual(self.call('usage').json()['unverified_count'],0)
        self.assertEqual(self.call('folders').json()['folders'],[])
        self.staff.grants=['invoice_stats']
        self.staff.save()
        self.assertEqual(self.call('list').status_code,200)

    def test_account_inherit(self):
        self.config.options={'ocr':True}
        self.config.save()
        self.staff.grants=['invoice_verify']
        self.staff.save()
        response=self.call('policy',folder=str(self.folder.pk),inherit=True)
        self.assertEqual(response.status_code,200)
        self.config.refresh_from_db()
        self.assertEqual(self.config.options,{})
