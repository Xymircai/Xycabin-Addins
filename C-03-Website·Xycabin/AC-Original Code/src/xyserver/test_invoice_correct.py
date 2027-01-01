"""Tests for invoice_correct permission, owner reassignment, and invoice/attachment correction."""
import hashlib
import io
import json
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from django.core.files.uploadedfile import SimpleUploadedFile
from django.core.management import call_command
from django.test import Client, TestCase, override_settings
from django.utils import timezone
from openpyxl import load_workbook

from . import (
    authority, folder_export, folder_rules, invoice_api,
    invoice_jobs as jobs, invoice_ocr as ocr, invoice_policy as policy,
)
from .models import (
    AuditEvent, Category, FolderInvoicePolicy, FolderRule, InvoiceDocument,
    InvoiceEvent, InvoiceRecord, LearningItem, Resource, SiteSettings,
    UploadFieldSnapshot, UploadSubmission, User,
)


class InvoiceCorrectTests(TestCase):
    @classmethod
    def setUpTestData(cls):
        call_command('bootstrap_site', stdout=io.StringIO())
        cls.superuser = User.objects.create_user(
            'sup_admin', email='sup@example.test', first_name='超管小王', is_superuser=True, is_staff=True
        )
        cls.other_super = User.objects.create_user(
            'sup_two', email='sup2@example.test', first_name='第二超管', is_superuser=True, is_staff=True
        )
        cls.corrector = User.objects.create_user(
            'corr_admin', email='corr@example.test', first_name='纠错专员',
            is_staff=True, grants=['invoice_correct'],
        )
        cls.reviewer = User.objects.create_user(
            'rev_admin', email='rev@example.test', first_name='复核员',
            is_staff=True, grants=['invoice_review', 'resources'],
        )
        cls.member_a = User.objects.create_user('alice', email='a@example.test', first_name='张爱丽')
        cls.member_b = User.objects.create_user('bob', email='b@example.test', first_name='李博')
        cls.disabled_user = User.objects.create_user(
            'old_staff', email='old@example.test', first_name='离职员工', is_active=False
        )
        cls.disabled_super = User.objects.create_user(
            'old_super', email='oldsup@example.test', first_name='停用超管',
            is_superuser=True, is_staff=True, is_active=False,
        )
        cls.pending_user = User.objects.create_user(
            'pending_u', email='p@example.test', registration_status=User.RegistrationStatus.PENDING
        )
        cls.removed_user = User.objects.create_user(
            'removed_u', email='r@example.test', removed_at=timezone.now(), is_active=False
        )

    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        ctx = override_settings(RUNTIME_ROOT=self.root)
        ctx.enable()
        self.addCleanup(ctx.disable)
        self.rule_num_only = FolderRule.objects.create(
            name='仅票号规则',
            separator='—',
            allowed_extensions=['pdf'],
            fields=[{'key': 'f1', 'label': '发票号码', 'field_type': 'text', 'required': True, 'placeholder': ''}],
        )
        self.rule_full = FolderRule.objects.create(
            name='票号加金额规则',
            separator='—',
            allowed_extensions=['pdf'],
            fields=[
                {'key': 'f1', 'label': '发票号码', 'field_type': 'text', 'required': True, 'placeholder': ''},
                {'key': 'f2', 'label': '金额', 'field_type': 'number', 'required': True, 'placeholder': ''},
            ],
        )
        self.folder = LearningItem.objects.create(
            name='报销发票', name_key='报销发票', kind='folder', owner=self.superuser,
            library='learning', rule_mode='custom', folder_rule=self.rule_full,
        )
        self.num_folder = LearningItem.objects.create(
            name='仅票号目录', name_key='仅票号目录', kind='folder', owner=self.superuser,
            library='learning', rule_mode='custom', folder_rule=self.rule_num_only,
        )
        FolderInvoicePolicy.objects.create(
            folder=self.folder,
            options=dict(policy.DEFAULT, ocr=True, verify=True, mode='strict', scope='folder', manual=False),
            grants={'publication': 'direct'},
        )
        FolderInvoicePolicy.objects.create(
            folder=self.num_folder,
            options=dict(policy.DEFAULT, ocr=True, verify=False, scope='folder', manual=False),
            grants={'publication': 'direct'},
        )

    def _post(self, client, path, data):
        return client.post(path, json.dumps(data), content_type='application/json')

    def _create_ocr_invoice(self, folder, owner, *, number='26347000000309816944', total='154.70',
                            date='20261224', state='accepted', published=True, checked=None, pages=1,
                            seller='某出行科技公司', buyer='某审计公司'):
        raw = f'%PDF-1.4 {number} {total}'.encode()
        rule = folder.folder_rule
        opts = policy.option(folder)
        fname = f'{number}—{total}.pdf' if rule == self.rule_full else f'{number}.pdf'
        pub_key = ''
        item = None
        if published:
            if folder.library == 'learning':
                item = LearningItem.objects.create(
                    parent=folder, library='learning', owner=owner, kind='file',
                    name=fname, name_key=fname.casefold(), size=len(raw), review_status='approved',
                )
                pub_key = policy.key(item)
            else:
                cat = Category.objects.get(slug=folder.library)
                res = Resource.objects.create(
                    category=cat, slug=f'inv-{number[-6:]}-{pages}',
                    library_folder=folder, visible=True,
                    data={'name': Path(fname).stem, 'filename': fname, 'author': owner.username, 'owner_id': owner.pk},
                )
                UploadSubmission.objects.create(
                    uploader=owner, uploader_name=owner.username, category=cat, category_name=cat.name,
                    target_folder=folder.pk, title=Path(fname).stem, description='', filename=fname,
                    size=len(raw), status='approved', resource=res,
                )
                item = res
                pub_key = policy.key(res)
        doc = InvoiceDocument.objects.create(
            owner=owner, folder=folder, original='orig.pdf', filename=fname,
            published=pub_key, options=dict(opts, rule=jobs.rule_token(rule)),
            schema=rule.fields if rule else [], stage='released' if published else 'pending',
            digest=hashlib.sha256(raw).hexdigest(),
        )
        policy.original(doc).write_bytes(raw)
        recs = []
        for idx in range(1, pages + 1):
            pnum = number if idx == 1 else number[:-1] + str((int(number[-1]) + idx) % 10)
            net_val, tax_val = ('150.19', '4.51') if total == '154.70' else (total, '0.00')
            fields = {
                'type': 'elec_invoice_normal', 'number': pnum, 'code': '', 'check': '',
                'date': date, 'total': total, 'net': net_val, 'tax': tax_val,
                'buyer': buyer, 'buyer_tax': '91340100111111111A',
                'seller': seller, 'seller_tax': '91340100222222222B',
            }
            values = {'f1': pnum, 'f2': total} if rule == self.rule_full else {'f1': pnum}
            rec = InvoiceRecord.objects.create(
                document=doc, page=idx, kind='invoice',
                initial={'kind': 'invoice', 'data': dict(fields, number='00000000000000000000')},
                fields=fields, values=values, identity=pnum, name=fname,
                state=state, reason='核验通过' if checked else '测试状态',
                amount=Decimal(total),
                booked=Decimal(total) if state == 'accepted' else None,
                effective=Decimal(total) if state == 'accepted' else None,
                checked=checked,
            )
            recs.append(rec)
        return doc, recs, item

    def _create_linked_attachment(self, folder, owner, parent_id, parent_number, parent_name,
                                  *, tag='行程单', amount='154.70', date='20261224', rule_vals=None):
        rule = folder.folder_rule
        vals = rule_vals or ({'f1': parent_number, 'f2': amount} if rule == self.rule_full else {'f1': parent_number})
        fname = folder_rules.allocate_attachment_filename(rule, 'trip.pdf', vals, (), tag=tag)
        raw = b'%PDF-1.4 attachment'
        item = LearningItem.objects.create(
            parent=folder, library='learning', owner=owner, kind='file',
            name=fname, name_key=fname.casefold(), size=len(raw), review_status='approved',
        )
        doc = InvoiceDocument.objects.create(
            owner=owner, folder=folder, original='trip.pdf', filename=fname,
            published=policy.key(item), options=dict(policy.option(folder), mode='attachment'),
            schema=rule.fields, stage='released', digest=hashlib.sha256(raw).hexdigest(),
        )
        policy.original(doc).write_bytes(raw)
        rec = InvoiceRecord.objects.create(
            document=doc, page=1, kind='attachment', name=fname,
            fields={
                'number': parent_number, 'date': date, 'total': amount,
                'matched_invoice_id': parent_id, 'matched_invoice_name': parent_name, 'tag': tag,
            },
            values=vals, amount=Decimal(amount), booked=None, effective=None,
            state='accepted', reason=f'关联发票：{parent_number}（{parent_name}）',
        )
        policy.capture(item, rule, vals, 'trip.pdf')
        return doc, rec, item

    def test_permission_matrix_templates_and_independent_scope(self):
        # 1. Capability registered in INVOICE_CAPS, CAPS, and console matrix + templates
        self.assertIn('invoice_correct', authority.INVOICE_CAPS)
        self.assertIn('invoice_correct', authority.CAPS)
        sup_client = Client()
        sup_client.force_login(self.superuser)
        matrix = sup_client.get('/api/admin/accounts/').json()
        self.assertIn('invoice_correct', matrix['labels'])
        tpl_res = self._post(sup_client, '/api/admin/accounts/', {
            'action': 'template', 'name': '发票纠错模板', 'permissions': ['invoice_correct'], 'base': None,
        })
        self.assertEqual(tpl_res.status_code, 200)
        self.assertEqual(tpl_res.json()['templates']['发票纠错模板'], ['invoice_correct'])

        # 2. Regular admin with ONLY invoice_correct (no resources / invoice_review / invoice_stats)
        doc, [rec], item = self._create_ocr_invoice(self.folder, self.superuser)
        locked_folder = LearningItem.objects.create(
            name='加密目录', name_key='加密目录', kind='folder', owner=self.superuser,
            library='learning', rule_mode='custom', folder_rule=self.rule_full,
        )
        from django.contrib.auth.hashers import make_password
        locked_folder.download_password = make_password('secret123')
        locked_folder.save(update_fields=['download_password'])
        FolderInvoicePolicy.objects.create(folder=locked_folder, options=dict(policy.DEFAULT, ocr=True))
        _, [locked_rec], locked_item = self._create_ocr_invoice(
            locked_folder, self.superuser, number='26347000000309819999'
        )
        hidden_folder = LearningItem.objects.create(
            name='仅超管目录', name_key='仅超管目录', kind='folder', owner=self.superuser,
            library='learning', audience=LearningItem.Audience.ADMIN,
        )
        hidden_file = LearningItem.objects.create(
            parent=hidden_folder, name='secret.pdf', name_key='secret.pdf', kind='file', owner=self.superuser
        )

        c = Client()
        c.force_login(self.corrector)
        # Can access invoice report for visible unlocked folder, excludes password-locked folder
        rep = self._post(c, '/api/invoices/list/', {})
        self.assertEqual(rep.status_code, 200, rep.content)
        rows = rep.json()['items']
        self.assertEqual([r['id'] for r in rows], [rec.pk])
        self.assertTrue(rows[0]['can_correct'])
        self.assertTrue(rows[0]['detail'])
        self.assertFalse(rows[0]['review'])
        self.assertFalse(rows[0]['can_delete'])
        self.assertFalse(rows[0]['original'])
        self.assertFalse(rep.json()['can_export'])
        # Can open detail of visible invoice
        self.assertEqual(self._post(c, '/api/invoices/detail/', {'id': rec.pk}).status_code, 200)
        # Blocked by password on locked folder file (423) and invisible hidden file (404)
        self.assertEqual(self._post(c, '/api/invoices/change_owner/', {
            'owner_id': self.member_a.pk, 'targets': [{'type': 'learning', 'id': str(locked_item.pk)}],
        }).status_code, 423)
        self.assertEqual(self._post(c, '/api/invoices/change_owner/', {
            'owner_id': self.member_a.pk, 'targets': [{'type': 'learning', 'id': str(hidden_file.pk)}],
        }).status_code, 404)
        # Admin WITHOUT invoice_correct (even with resources + invoice_review) gets 403
        rev_client = Client()
        rev_client.force_login(self.reviewer)
        self.assertEqual(self._post(rev_client, '/api/invoices/uploader_candidates/', {}).status_code, 403)
        self.assertEqual(self._post(rev_client, '/api/invoices/change_owner/', {
            'owner_id': self.member_a.pk, 'targets': [{'type': 'learning', 'id': str(item.pk)}],
        }).status_code, 403)
        self.assertEqual(self._post(rev_client, '/api/invoices/correct_load/', {'record_id': rec.pk}).status_code, 403)

    def test_uploader_candidate_scope_and_superuser_guard(self):
        doc, [rec], item = self._create_ocr_invoice(self.folder, self.superuser)
        sup_client = Client()
        sup_client.force_login(self.superuser)
        sup_cands = self._post(sup_client, '/api/invoices/uploader_candidates/', {}).json()
        sup_ids = {u['id'] for u in sup_cands['items']}
        # Superuser sees active/disabled superusers, admins, users; excludes pending & removed
        for expected in (self.superuser.pk, self.other_super.pk, self.disabled_super.pk,
                         self.corrector.pk, self.member_a.pk, self.disabled_user.pk):
            self.assertIn(expected, sup_ids)
        self.assertNotIn(self.pending_user.pk, sup_ids)
        self.assertNotIn(self.removed_user.pk, sup_ids)
        # Search by nickname works
        nick_res = self._post(sup_client, '/api/invoices/uploader_candidates/', {'q': '离职员工'}).json()
        self.assertEqual([u['id'] for u in nick_res['items']], [self.disabled_user.pk])
        self.assertFalse(nick_res['items'][0]['active'])

        # Regular admin with invoice_correct: strictly excludes ALL superusers
        corr_client = Client()
        corr_client.force_login(self.corrector)
        corr_cands = self._post(corr_client, '/api/invoices/uploader_candidates/', {}).json()
        corr_ids = {u['id'] for u in corr_cands['items']}
        self.assertFalse(corr_cands['can_pick_superuser'])
        for excluded in (self.superuser.pk, self.other_super.pk, self.disabled_super.pk,
                         self.pending_user.pk, self.removed_user.pk):
            self.assertNotIn(excluded, corr_ids)
        for included in (self.corrector.pk, self.reviewer.pk, self.member_a.pk, self.disabled_user.pk):
            self.assertIn(included, corr_ids)

        # Regular admin trying to POST superuser owner_id directly is rejected with 403
        for sup_id in (self.superuser.pk, self.disabled_super.pk):
            res = self._post(corr_client, '/api/invoices/change_owner/', {
                'owner_id': sup_id, 'targets': [{'type': 'learning', 'id': str(item.pk)}],
            })
            self.assertEqual(res.status_code, 403)
        # Regular admin CAN modify a file currently owned by superuser to a non-superuser
        ok = self._post(corr_client, '/api/invoices/change_owner/', {
            'owner_id': self.member_a.pk, 'reason': '代传归属修正',
            'targets': [{'type': 'learning', 'id': str(item.pk)}],
        })
        self.assertEqual(ok.status_code, 200, ok.content)
        item.refresh_from_db()
        doc.refresh_from_db()
        self.assertEqual(item.owner_id, self.member_a.pk)
        self.assertEqual(doc.owner_id, self.member_a.pk)

    def test_change_owner_bidirectional_cascades_attachments_folder_and_disabled_release(self):
        # Setup OCR invoice + linked attachment + catalog resource + file attachment subrow + folder tree
        doc, [rec], item = self._create_ocr_invoice(self.folder, self.member_a)
        att_doc, att_rec, att_item = self._create_linked_attachment(
            self.folder, self.member_a, f'rec:{rec.pk}', '26347000000309816944', doc.filename
        )
        # Also create an ordinary file attachment subrow on `item`
        sup_client = Client()
        sup_client.force_login(self.superuser)
        up = sup_client.post(
            f'/api/file-attachments/learning/{item.pk}/',
            {'file': SimpleUploadedFile('note.txt', b'hello'), 'tag': '说明', 'note': '附注'},
        )
        self.assertEqual(up.status_code, 201, up.content)
        sub_att_id = up.json()['item']['id']

        # 1. Change main invoice owner from invoice management with sync_attachments=True (default)
        corr = Client()
        corr.force_login(self.corrector)
        res = self._post(corr, '/api/invoices/change_owner/', {
            'owner_id': self.member_b.pk, 'reason': '转交李博',
            'sync_attachments': True,
            'targets': [{'type': 'invoice', 'id': rec.pk}],
        })
        self.assertEqual(res.status_code, 200, res.content)
        self.assertEqual(res.json()['synced_attachments'], 1)
        doc.refresh_from_db()
        item.refresh_from_db()
        att_doc.refresh_from_db()
        att_item.refresh_from_db()
        self.assertEqual(doc.owner_id, self.member_b.pk)
        self.assertEqual(item.owner_id, self.member_b.pk)
        self.assertEqual(att_doc.owner_id, self.member_b.pk)
        self.assertEqual(att_item.owner_id, self.member_b.pk)
        # Verify "我的发票" reflects new owner
        bob_client = Client()
        bob_client.force_login(self.member_b)
        mine = self._post(bob_client, '/api/invoices/list/', {'mine': True}).json()['items']
        self.assertTrue(any(r['id'] == rec.pk for r in mine))
        # Verify Excel batch export reflects new owner; supplementary rows stay separate and labeled 补充附件
        _, sheets = folder_export.collect(self.superuser, {'ids': [str(self.folder.pk)]})
        export_rows = [r for _, gs in sheets for g in gs for r in g['rows']]
        inv_rows = [r for r in export_rows if r.get('核验状态') != '补充附件']
        sup_rows = [r for r in export_rows if r.get('核验状态') == '补充附件']
        self.assertEqual([r['上传人'] for r in inv_rows], ['bob', 'bob'])
        self.assertEqual(len(sup_rows), 1)
        self.assertEqual(sup_rows[0]['上传人'], 'sup_admin')
        # Verify InvoiceEvent logged on both main invoice and cascaded attachment
        ev_main = InvoiceEvent.objects.filter(record=rec, details__action='change_owner').latest('pk')
        self.assertEqual(ev_main.actor_id, self.corrector.pk)
        self.assertEqual(ev_main.details['reason'], '转交李博')
        self.assertEqual(ev_main.details['changes'][0]['field'], 'owner')
        self.assertTrue(InvoiceEvent.objects.filter(record=att_rec, details__action='change_owner', details__cascade=True).exists())

        # 2. Change main invoice owner with sync_attachments=False keeps attachment untouched
        res2 = self._post(corr, '/api/invoices/change_owner/', {
            'owner_id': self.member_a.pk, 'sync_attachments': False,
            'targets': [{'type': 'learning', 'id': str(item.pk)}],
        })
        self.assertEqual(res2.status_code, 200)
        self.assertEqual(res2.json()['synced_attachments'], 0)
        att_doc.refresh_from_db()
        self.assertEqual(att_doc.owner_id, self.member_b.pk)

        # 3. Change ordinary file_attachment subrow owner
        res_sub = self._post(corr, '/api/invoices/change_owner/', {
            'owner_id': self.disabled_user.pk,
            'targets': [{'type': 'file_attachment', 'parent_type': 'learning', 'parent_id': str(item.pk), 'attachment_id': sub_att_id}],
        })
        self.assertEqual(res_sub.status_code, 200, res_sub.content)
        listing = corr.get(f'/api/learning/?parent={self.folder.pk}').json()['items']
        target_row = next(x for x in listing if x['id'] == str(item.pk))
        sup_entry = next(a for a in target_row['attachments'] if a['id'] == sub_att_id)
        self.assertEqual(sup_entry['owner_id'], self.disabled_user.pk)

        # 4. Folder owner change: default does not touch children; include_children=True cascades
        sub_folder = LearningItem.objects.create(
            parent=self.folder, name='子夹', name_key='子夹', kind='folder', owner=self.member_a, library='learning'
        )
        sub_file = LearningItem.objects.create(
            parent=sub_folder, name='sub.txt', name_key='sub.txt', kind='file', owner=self.member_a, library='learning'
        )
        self._post(corr, '/api/invoices/change_owner/', {
            'owner_id': self.member_b.pk, 'include_children': False,
            'targets': [{'type': 'learning', 'id': str(sub_folder.pk)}],
        })
        sub_folder.refresh_from_db()
        sub_file.refresh_from_db()
        self.assertEqual(sub_folder.owner_id, self.member_b.pk)
        self.assertEqual(sub_file.owner_id, self.member_a.pk)

        res_casc = self._post(corr, '/api/invoices/change_owner/', {
            'owner_id': self.disabled_user.pk, 'include_children': True,
            'targets': [{'type': 'learning', 'id': str(sub_folder.pk)}],
        })
        self.assertEqual(res_casc.status_code, 200)
        self.assertEqual(res_casc.json()['synced_children'], 1)
        sub_file.refresh_from_db()
        self.assertEqual(sub_file.owner_id, self.disabled_user.pk)

        # 5. Unpublished invoice reassigned to DISABLED account can subsequently be released without '上传账号已停用'
        unpub_doc, [unpub_rec], _ = self._create_ocr_invoice(
            self.folder, self.member_a, number='26347000000309818888', total='88.00',
            state='review', published=False,
        )
        res_dis = self._post(corr, '/api/invoices/change_owner/', {
            'owner_id': self.disabled_user.pk,
            'targets': [{'type': 'invoice', 'id': unpub_rec.pk}],
        })
        self.assertEqual(res_dis.status_code, 200, res_dis.content)
        jobs.review(self.reviewer, unpub_rec.pk, 'pass', '核对原件放行入库')
        unpub_doc.refresh_from_db()
        self.assertEqual(unpub_doc.stage, 'released')
        self.assertTrue(unpub_doc.published.startswith('file:'))
        pub_item = LearningItem.objects.get(pk=unpub_doc.published.split(':', 1)[1])
        self.assertEqual(pub_item.owner_id, self.disabled_user.pk)

        # 6. Catalog Resource owner syncs Resource.data + UploadSubmission + InvoiceDocument
        skills_folder = LearningItem.objects.create(
            name='技能发票', name_key='技能发票', kind='folder', owner=self.superuser,
            library='skills', rule_mode='custom', folder_rule=self.rule_full,
        )
        FolderInvoicePolicy.objects.create(folder=skills_folder, options=dict(policy.DEFAULT, ocr=True))
        cat_doc, [cat_rec], cat_res = self._create_ocr_invoice(
            skills_folder, self.member_a, number='26347000000309817777', total='66.00'
        )
        res_cat = self._post(corr, '/api/invoices/change_owner/', {
            'owner_id': self.member_b.pk,
            'targets': [{'type': 'resource', 'id': cat_res.slug}],
        })
        self.assertEqual(res_cat.status_code, 200, res_cat.content)
        cat_res.refresh_from_db()
        cat_doc.refresh_from_db()
        self.assertEqual(cat_res.data['author'], 'bob')
        self.assertEqual(cat_res.data['owner_id'], self.member_b.pk)
        self.assertEqual(cat_res.submission.uploader_id, self.member_b.pk)
        self.assertEqual(cat_doc.owner_id, self.member_b.pk)

    def test_correct_ocr_invoice_rename_duplicate_verify_reset_reverify_and_multipage(self):
        # Verified OCR invoice + linked attachment
        checked_at = timezone.now()
        doc, [rec], item = self._create_ocr_invoice(
            self.folder, self.member_a, number='26347000000309816944', total='154.70',
            state='accepted', published=True, checked=checked_at,
        )
        att_doc, att_rec, att_item = self._create_linked_attachment(
            self.folder, self.member_a, f'rec:{rec.pk}', '26347000000309816944', doc.filename, amount='154.70'
        )
        # Another valid invoice to test duplicate blocking
        other_doc, [other_rec], _ = self._create_ocr_invoice(
            self.folder, self.member_b, number='26347000000309816955', total='200.00',
            state='accepted', published=True,
        )
        c = Client()
        c.force_login(self.corrector)

        # Load OCR invoice via foreground file target
        loaded = self._post(c, '/api/invoices/correct_load/', {
            'target_type': 'learning', 'target_id': str(item.pk),
        }).json()
        self.assertEqual(loaded['mode'], 'ocr_invoice')
        self.assertEqual(len(loaded['linked_attachments']), 1)

        # 1. Duplicate collision blocks save!
        bad_fields = dict(loaded['pages'][0]['fields'], number='26347000000309816955')
        dup_res = self._post(c, '/api/invoices/correct_save/', {
            'mode': 'ocr_invoice', 'doc_id': str(doc.pk),
            'pages': [{'id': rec.pk, 'fields': bad_fields, 'values': loaded['pages'][0]['values']}],
            'sync_attachments': True, 'reverify': False, 'reason': '误改撞号',
        })
        self.assertEqual(dup_res.status_code, 400)
        self.assertIn('重复', dup_res.json()['message'])

        # 2. Edit non-core field (seller name) -> preserves verified status (checked remains set)
        non_core_fields = dict(loaded['pages'][0]['fields'], seller='更新后的销售方公司')
        ok_nc = self._post(c, '/api/invoices/correct_save/', {
            'mode': 'ocr_invoice', 'doc_id': str(doc.pk),
            'pages': [{'id': rec.pk, 'fields': non_core_fields, 'values': loaded['pages'][0]['values']}],
            'sync_attachments': False, 'reverify': False,
        })
        self.assertEqual(ok_nc.status_code, 200, ok_nc.content)
        rec.refresh_from_db()
        self.assertIsNotNone(rec.checked)
        self.assertEqual(rec.fields['seller'], '更新后的销售方公司')

        # 3. Edit core verification fields (number + total) with reverify=False -> clears checked, renames main & attachment!
        new_fields = dict(non_core_fields, number='26347000000309816999', total='199.50', net='193.69', tax='5.81')
        ok_core = self._post(c, '/api/invoices/correct_save/', {
            'mode': 'ocr_invoice', 'doc_id': str(doc.pk),
            'pages': [{'id': rec.pk, 'fields': new_fields, 'values': loaded['pages'][0]['values']}],
            'sync_attachments': True, 'reverify': False, 'reason': 'OCR识别金额与票号有误',
        })
        self.assertEqual(ok_core.status_code, 200, ok_core.content)
        rec.refresh_from_db()
        doc.refresh_from_db()
        item.refresh_from_db()
        att_rec.refresh_from_db()
        att_doc.refresh_from_db()
        att_item.refresh_from_db()
        self.assertIsNone(rec.checked)
        self.assertEqual(rec.amount, Decimal('199.50'))
        self.assertEqual(rec.booked, Decimal('199.50'))
        self.assertEqual(rec.effective, Decimal('199.50'))
        self.assertEqual(doc.filename, '26347000000309816999—199.50.pdf')
        self.assertEqual(item.name, '26347000000309816999—199.50.pdf')
        self.assertEqual(att_rec.fields['number'], '26347000000309816999')
        self.assertEqual(att_doc.filename, '26347000000309816999—199.50—行程单.pdf')
        self.assertEqual(att_item.name, '26347000000309816999—199.50—行程单.pdf')
        # Check InvoiceEvent recorded actor, reason, and before->after diffs
        ev = InvoiceEvent.objects.filter(record=rec, details__action='correct').latest('pk')
        self.assertEqual(ev.actor_id, self.corrector.pk)
        self.assertEqual(ev.details['reason'], 'OCR识别金额与票号有误')
        diff_map = {ch['field']: (ch['before'], ch['after']) for ch in ev.details['changes']}
        self.assertEqual(diff_map['number'], ('26347000000309816944', '26347000000309816999'))
        self.assertEqual(diff_map['total'], ('154.70', '199.50'))
        self.assertIn('checked', diff_map)
        self.assertTrue(AuditEvent.objects.filter(actor=self.corrector, action='invoice.correct', target=str(doc.pk)).exists())

        # 4. Abnormal mismatch record -> edit & reverify=True succeeds even in strict mode!
        bad_doc, [bad_rec], _ = self._create_ocr_invoice(
            self.folder, self.member_a, number='26347000000309816111', total='50.00',
            state='mismatch', published=False,
        )
        fixed_fields = dict(bad_rec.fields, number='26347000000309816222', total='55.00', net='53.40', tax='1.60')
        with patch.object(ocr, 'verify', return_value=('ok', {'code': '0001', 'sign': 'N', 'message': '查验一致'})):
            res_rv = self._post(c, '/api/invoices/correct_save/', {
                'mode': 'ocr_invoice', 'doc_id': str(bad_doc.pk),
                'pages': [{'id': bad_rec.pk, 'fields': fixed_fields, 'values': bad_rec.values}],
                'sync_attachments': True, 'reverify': True, 'reason': '修正后重新验真',
            })
        self.assertEqual(res_rv.status_code, 200, res_rv.content)
        self.assertEqual(res_rv.json()['verify_results'][0]['state'], 'accepted')
        bad_rec.refresh_from_db()
        bad_doc.refresh_from_db()
        self.assertEqual(bad_rec.state, 'accepted')
        self.assertIsNotNone(bad_rec.checked)
        self.assertEqual(bad_doc.stage, 'released')

        # 5. Multi-page PDF editing: edit both pages in one save
        mp_doc, [mp1, mp2], _ = self._create_ocr_invoice(
            self.folder, self.member_a, number='26347000000309817001', total='100.00',
            state='accepted', published=True, pages=2,
        )
        f1 = dict(mp1.fields, total='110.00', net='106.80', tax='3.20')
        f2 = dict(mp2.fields, total='120.00', net='116.50', tax='3.50')
        res_mp = self._post(c, '/api/invoices/correct_save/', {
            'mode': 'ocr_invoice', 'doc_id': str(mp_doc.pk),
            'pages': [
                {'id': mp1.pk, 'fields': f1, 'values': mp1.values},
                {'id': mp2.pk, 'fields': f2, 'values': mp2.values},
            ],
            'sync_attachments': False, 'reverify': False,
        })
        self.assertEqual(res_mp.status_code, 200, res_mp.content)
        mp1.refresh_from_db()
        mp2.refresh_from_db()
        self.assertEqual(mp1.amount, Decimal('110.00'))
        self.assertEqual(mp2.amount, Decimal('120.00'))

    def test_correct_manual_invoice_snapshot_export_and_attachment_match(self):
        # Rule ONLY has 发票号码 (NO amount field!)
        manual_file = LearningItem.objects.create(
            parent=self.num_folder, library='learning', owner=self.member_a, kind='file',
            name='26347000000309815001.pdf', name_key='26347000000309815001.pdf',
            size=1024, review_status='approved',
        )
        policy.capture(manual_file, self.rule_num_only, {'f1': '26347000000309815001'}, 'manual.pdf')
        att_doc, att_rec, att_item = self._create_linked_attachment(
            self.num_folder, self.member_a, policy.key(manual_file),
            '26347000000309815001', manual_file.name, amount='320.00', rule_vals={'f1': '26347000000309815001'},
        )
        c = Client()
        c.force_login(self.corrector)

        loaded = self._post(c, '/api/invoices/correct_load/', {
            'target_type': 'learning', 'target_id': str(manual_file.pk),
        }).json()
        self.assertEqual(loaded['mode'], 'manual_invoice')
        self.assertEqual(loaded['fields']['number'], '26347000000309815001')

        # Save corrected number, amount (not in naming rule!), date, net, tax, seller
        saved = self._post(c, '/api/invoices/correct_save/', {
            'mode': 'manual_invoice',
            'target_type': 'learning',
            'target_id': str(manual_file.pk),
            'fields': {
                'number': '26347000000309815002',
                'total': '320.50',
                'date': '20261225',
                'net': '311.17',
                'tax': '9.33',
                'seller': '手工销方公司',
                'type': 'elec_invoice_normal',
            },
            'values': {'f1': '26347000000309815002'},
            'sync_attachments': True,
            'reason': '补录手工发票金额与新票号',
        })
        self.assertEqual(saved.status_code, 200, saved.content)
        manual_file.refresh_from_db()
        att_doc.refresh_from_db()
        att_item.refresh_from_db()
        self.assertEqual(manual_file.name, '26347000000309815002.pdf')
        self.assertEqual(att_doc.filename, '26347000000309815002—行程单.pdf')
        self.assertEqual(att_item.name, '26347000000309815002—行程单.pdf')

        # 1. Verify snapshot stores corrected amount even though rule has only number
        snap = UploadFieldSnapshot.objects.get(identity=policy.key(manual_file))
        self.assertEqual(snap.values['__invoice__']['total'], '320.50')

        # 2. Verify attachment amount matching sees this manual invoice's corrected amount!
        candidates = invoice_api._folder_invoice_candidates(self.num_folder)
        status, matched = invoice_api._match_folder_invoices({'amount': '320.50'}, ['amount'], candidates)
        self.assertEqual(status, 'unique')
        self.assertEqual(matched, [policy.key(manual_file)])

        # 3. Verify Excel batch export outputs corrected 价税合计 & 不含税金额 for manual invoice!
        dest = self.root / 'manual_export.xlsx'
        folder_export.generate(self.superuser, {'ids': [str(self.num_folder.pk)], 'flat': True}, dest)
        wb = load_workbook(dest)
        ws = wb.active
        headers = [ws.cell(2, col).value for col in range(1, ws.max_column + 1)]
        row3 = [ws.cell(3, col).value for col in range(1, ws.max_column + 1)]
        row_dict = dict(zip(headers, row3))
        self.assertEqual(row_dict['文件名称'], '26347000000309815002.pdf')
        self.assertEqual(Decimal(str(row_dict['价税合计'])), Decimal('320.50'))
        self.assertEqual(Decimal(str(row_dict['不含税金额'])), Decimal('311.17'))
        self.assertEqual(row_dict['开票日期'], '20261225')
        self.assertEqual(row_dict['销售方名称'], '手工销方公司')
        wb.close()

    def test_correct_attachment_fields_tag_and_switch_parent_invoice(self):
        doc1, [rec1], _ = self._create_ocr_invoice(
            self.folder, self.member_a, number='26347000000309811111', total='100.00'
        )
        doc2, [rec2], _ = self._create_ocr_invoice(
            self.folder, self.member_b, number='26347000000309822222', total='250.00'
        )
        other_doc, [other_rec], _ = self._create_ocr_invoice(
            self.num_folder, self.member_a, number='26347000000309833333', total='300.00'
        )
        att_doc, att_rec, att_item = self._create_linked_attachment(
            self.folder, self.member_a, f'rec:{rec1.pk}', '26347000000309811111', doc1.filename,
            tag='行程单', amount='100.00', date='20261220',
        )
        c = Client()
        c.force_login(self.corrector)

        loaded = self._post(c, '/api/invoices/correct_load/', {'record_id': att_rec.pk}).json()
        self.assertEqual(loaded['mode'], 'attachment')
        self.assertEqual(len(loaded['folder_invoices']), 2)

        # Reject switching to invoice from a different folder
        bad = self._post(c, '/api/invoices/correct_save/', {
            'mode': 'attachment', 'record_id': att_rec.pk,
            'amount': '250.00', 'date': '20261226', 'tag': '水单',
            'matched_invoice_id': f'rec:{other_rec.pk}',
            'values': {'f1': '26347000000309833333', 'f2': '250.00'},
        })
        self.assertEqual(bad.status_code, 400)

        # Valid edit: switch to rec2, update amount/date/tag/values
        ok = self._post(c, '/api/invoices/correct_save/', {
            'mode': 'attachment', 'record_id': att_rec.pk,
            'amount': '250.00', 'date': '20261226', 'tag': '水单',
            'matched_invoice_id': f'rec:{rec2.pk}',
            'values': {'f1': '26347000000309822222', 'f2': '250.00'},
            'reason': '改挂到正确主发票',
        })
        self.assertEqual(ok.status_code, 200, ok.content)
        att_rec.refresh_from_db()
        att_doc.refresh_from_db()
        att_item.refresh_from_db()
        self.assertEqual(att_rec.amount, Decimal('250.00'))
        self.assertEqual(att_rec.fields['date'], '20261226')
        self.assertEqual(att_rec.fields['tag'], '水单')
        self.assertEqual(att_rec.fields['matched_invoice_id'], f'rec:{rec2.pk}')
        self.assertEqual(att_rec.fields['number'], '26347000000309822222')
        self.assertEqual(att_doc.filename, '26347000000309822222—250.00—水单.pdf')
        self.assertEqual(att_item.name, '26347000000309822222—250.00—水单.pdf')
        ev = InvoiceEvent.objects.filter(record=att_rec, details__action='correct').latest('pk')
        self.assertEqual(ev.actor_id, self.corrector.pk)
        self.assertEqual(ev.details['reason'], '改挂到正确主发票')
        fields_changed = {ch['field'] for ch in ev.details['changes']}
        self.assertTrue({'amount', 'date', 'tag', 'matched_invoice', 'filename'} <= fields_changed)

    def test_collision_rename_missing_state_blank_reason_and_locked_correct(self):
        # 1. Sibling filename collision during rename resolves cleanly with timestamp suffix
        doc, [rec], item = self._create_ocr_invoice(
            self.folder, self.member_a, number='26347000000309814001', total='99.00',
        )
        # Pre-create sibling file occupying target filename '26347000000309814002—99.00.pdf'
        LearningItem.objects.create(
            parent=self.folder, library='learning', owner=self.member_b, kind='file',
            name='26347000000309814002—99.00.pdf', name_key='26347000000309814002—99.00.pdf',
            size=100, review_status='approved',
        )
        c = Client()
        c.force_login(self.corrector)
        res = self._post(c, '/api/invoices/correct_save/', {
            'mode': 'ocr_invoice', 'doc_id': str(doc.pk),
            'pages': [{'id': rec.pk, 'fields': dict(rec.fields, number='26347000000309814002'), 'values': rec.values}],
            'sync_attachments': False, 'reverify': False, 'reason': '',
        })
        self.assertEqual(res.status_code, 200, res.content)
        doc.refresh_from_db()
        item.refresh_from_db()
        self.assertTrue(doc.filename.startswith('26347000000309814002—99.00'))
        self.assertTrue(doc.filename.endswith('.pdf'))
        self.assertNotEqual(doc.filename, '26347000000309814002—99.00.pdf')
        self.assertEqual(item.name, doc.filename)

        # 2. Missing ("查无此票") record transitions to review after correction, then can be approved
        miss_doc, [miss_rec], _ = self._create_ocr_invoice(
            self.folder, self.member_a, number='26347000000309814099', total='42.00',
            state='missing', published=False,
        )
        res_m = self._post(c, '/api/invoices/correct_save/', {
            'mode': 'ocr_invoice', 'doc_id': str(miss_doc.pk),
            'pages': [{'id': miss_rec.pk, 'fields': dict(miss_rec.fields, number='26347000000309814088'), 'values': miss_rec.values}],
            'sync_attachments': False, 'reverify': False,
        })
        self.assertEqual(res_m.status_code, 200, res_m.content)
        miss_rec.refresh_from_db()
        self.assertEqual(miss_rec.state, 'review')

        # 3. Password-locked folder blocks correct_load & correct_save with 423 for regular admin
        locked = LearningItem.objects.create(
            name='加密发票夹', name_key='加密发票夹', kind='folder', owner=self.superuser,
            library='learning', rule_mode='custom', folder_rule=self.rule_full,
        )
        from django.contrib.auth.hashers import make_password
        locked.download_password = make_password('pw123456')
        locked.save(update_fields=['download_password'])
        FolderInvoicePolicy.objects.create(folder=locked, options=dict(policy.DEFAULT, ocr=True))
        ldoc, [lrec], litem = self._create_ocr_invoice(locked, self.superuser, number='26347000000309814777')
        self.assertEqual(self._post(c, '/api/invoices/correct_load/', {'record_id': lrec.pk}).status_code, 423)
        self.assertEqual(self._post(c, '/api/invoices/correct_save/', {
            'mode': 'ocr_invoice', 'doc_id': str(ldoc.pk),
            'pages': [{'id': lrec.pk, 'fields': dict(lrec.fields, total='120.00'), 'values': lrec.values}],
        }).status_code, 423)
        # Superuser can still access locked folder
        sup = Client()
        sup.force_login(self.superuser)
        self.assertEqual(self._post(sup, '/api/invoices/correct_load/', {'record_id': lrec.pk}).status_code, 200)
