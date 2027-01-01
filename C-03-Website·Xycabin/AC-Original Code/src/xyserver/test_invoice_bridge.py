"""Unified invoice attachments, library folding, merged PDF download and exports."""
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile
import io
import json

import pypdfium2 as pdfium
from django.core.files.uploadedfile import SimpleUploadedFile
from django.core.management import call_command
from django.test import TestCase
from openpyxl import load_workbook
from PIL import Image

from . import file_attachments as fa, invoice_policy as p, learning as lmod
from .models import Category, InvoiceDocument, InvoiceRecord, LearningItem, Resource, UploadSubmission, User


def make_pdf_bytes(pages=1):
    imgs = [Image.new('RGB', (160, 80), color=(30 * i + 20, 60, 90)) for i in range(max(1, pages))]
    buf = BytesIO()
    imgs[0].save(buf, format='PDF', save_all=True, append_images=imgs[1:], resolution=100.0)
    return buf.getvalue()


def pdf_pages_of(raw):
    doc = pdfium.PdfDocument(raw)
    try:
        return len(doc)
    finally:
        doc.close()


def make_png_bytes(color=(200, 50, 40)):
    buf = BytesIO()
    Image.new('RGB', (120, 60), color=color).save(buf, format='PNG')
    return buf.getvalue()


def write_original(doc, raw):
    path = p.original(doc)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(raw)
    return path


class InvoiceBridgeTests(TestCase):
    def setUp(self):
        call_command('bootstrap_site', stdout=io.StringIO())
        self.admin = User.objects.create_superuser('ib_admin', 'ib_admin@x.test', 'Pass1234!', email_verified=True)
        self.staff = User.objects.create_user(
            'ib_staff', 'ib_staff@x.test', 'Pass1234!', is_staff=True, email_verified=True,
            grants=['invoice_review', 'invoice_stats', 'invoice_original', 'invoice_correct', 'folder_export'],
        )
        self.uploader = User.objects.create_user('ib_uploader', 'ib_uploader@x.test', 'Pass1234!', email_verified=True)
        self.other = User.objects.create_user('ib_other', 'ib_other@x.test', 'Pass1234!', email_verified=True)
        self.folder = LearningItem.objects.create(name='发票桥接目录', name_key='发票桥接目录', kind='folder',
                                                  library='learning', owner=self.admin, review_status='approved')
        self.folder2 = LearningItem.objects.create(name='另一目录', name_key='另一目录', kind='folder',
                                                   library='learning', owner=self.admin, review_status='approved')

    def login(self, user):
        self.client.force_login(user)

    def make_invoice(self, name='26347000000309816944.pdf', pages=2, owner=None, folder=None, number='26347000000309816944',
                     state='accepted', published=True):
        owner = owner or self.uploader
        folder = folder or self.folder
        raw = make_pdf_bytes(pages)
        stage = 'released' if state in ('accepted', 'linked') else 'pending'
        d = InvoiceDocument.objects.create(owner=owner, folder=folder, original=name, filename=name, stage=stage,
                                           digest='a' * 64)
        write_original(d, raw)
        litem = None
        if published:
            litem = LearningItem.objects.create(
                owner=owner, parent=folder, library=folder.library, kind='file', name=name,
                name_key=name.casefold(), size=len(raw), review_status='approved',
            )
            lpath = lmod.learning_path(litem)
            lpath.parent.mkdir(parents=True, exist_ok=True)
            lpath.write_bytes(raw)
            d.published = p.key(litem)
            d.save(update_fields=['published'])
        rec = InvoiceRecord.objects.create(document=d, page=1, kind='invoice', state=state,
                                           fields={'number': number, 'date': '20261224'},
                                           amount=Decimal('100.00'), effective=Decimal('100.00'))
        return d, rec, litem, raw

    def add_channel_att(self, parent_rec, filename='26347000000309816944—行程单.pdf', ext='.pdf', tag='行程单',
                        matched=True, owner=None, folder=None):
        owner = owner or parent_rec.document.owner
        folder = folder or parent_rec.document.folder
        raw = make_pdf_bytes(1) if ext == '.pdf' else b'ofd-binary-payload-for-test'
        d = InvoiceDocument.objects.create(owner=owner, folder=folder, original=filename, filename=filename,
                                           stage='released', digest='b' * 64)
        write_original(d, raw)
        litem = LearningItem.objects.create(
            owner=owner, parent=folder, library=folder.library, kind='file', name=filename,
            name_key=filename.casefold(), size=len(raw), review_status='approved',
        )
        lpath = lmod.learning_path(litem)
        lpath.parent.mkdir(parents=True, exist_ok=True)
        lpath.write_bytes(raw)
        d.published = p.key(litem)
        d.save(update_fields=['published'])
        rec = InvoiceRecord.objects.create(
            document=d, page=1, kind='attachment', state='linked',
            fields={'matched_invoice_id': f'rec:{parent_rec.pk}' if matched else '', 'tag': tag, 'number': '26347000000309816944'},
        )
        return d, rec, litem, raw

    def upload_supp(self, user, parent_litem, filename, raw, tag='', note=''):
        self.login(user)
        resp = self.client.post(f'/api/file-attachments/learning/{parent_litem.pk}/', {
            'file': SimpleUploadedFile(filename, raw), 'tag': tag, 'note': note,
        })
        self.assertEqual(resp.status_code, 201, resp.content)
        return resp.json()['item']

    def test_library_fold_dropdown_and_isolated_attachment(self):
        d, rec, litem, raw = self.make_invoice()
        ad, arec, alitem, _ = self.add_channel_att(rec)
        s1 = self.upload_supp(self.uploader, litem, '额外说明.pdf', make_pdf_bytes(1), tag='说明')
        s2 = self.upload_supp(self.uploader, litem, '照片.png', make_png_bytes(), tag='截图', note='现场照片')
        iso_d, iso_rec, iso_litem, _ = self.add_channel_att(rec, filename='孤立水单.pdf', tag='', matched=False)

        self.login(self.uploader)
        res = self.client.get(f'/api/learning/?parent={self.folder.pk}')
        self.assertEqual(res.status_code, 200, res.content)
        data = res.json()
        ids = [x['id'] for x in data['items']]
        self.assertIn(str(litem.pk), ids)
        self.assertNotIn(str(alitem.pk), ids, 'linked channel attachment must fold under main invoice')
        self.assertIn(str(iso_litem.pk), ids, 'unmatched attachment must stay as an independent top-level row')
        # total counts only top-level rows (2 items here: main + isolated)
        self.assertEqual(data['total'], 2)

        inv_item = next(x for x in data['items'] if x['id'] == str(litem.pk))
        self.assertEqual(inv_item['channel_attachment_count'], 1)
        self.assertEqual(len(inv_item['attachments']), 3)  # 1 channel + 2 supplementary
        first_att = inv_item['attachments'][0]
        self.assertEqual(first_att['source'], 'invoice')
        self.assertEqual(first_att['tag'], '行程单')
        self.assertTrue(first_att['download_url'].startswith('/downloads/learning/'))
        self.assertEqual(first_att['preview'], 'pdf')
        self.assertTrue(first_att['can_manage_item'])
        supp_sources = [a.get('source') for a in inv_item['attachments'][1:]]
        self.assertEqual(supp_sources, [None, None])  # file_attachments.public_entry keeps default shape

        # Also check another user (non-owner): can_manage_item False, no canCorrect menu
        self.login(self.other)
        res_o = self.client.get(f'/api/learning/?parent={self.folder.pk}').json()
        o_item = next(x for x in res_o['items'] if x['id'] == str(litem.pk))
        self.assertEqual(len(o_item['attachments']), 3)
        ch_sub = next(a for a in o_item['attachments'] if a.get('source') == 'invoice')
        self.assertFalse(ch_sub['can_manage_item'])

    def test_library_search_auto_expand(self):
        d, rec, litem, _ = self.make_invoice(name='主发票A.pdf')
        ad, arec, alitem, _ = self.add_channel_att(rec, filename='特殊凭证附件XYZ.pdf', tag='行程单')
        self.login(self.uploader)
        data = self.client.get(f'/api/learning/?parent={self.folder.pk}&q=XYZ').json()
        self.assertEqual([x['id'] for x in data['items']], [str(litem.pk)])
        item = data['items'][0]
        self.assertTrue(item['auto_expand_attachments'])
        self.assertTrue(any(a.get('source') == 'invoice' and 'XYZ' in a['name'] for a in item['attachments']))

    def test_library_delete_cascade_and_zip_archive(self):
        d, rec, litem, raw = self.make_invoice(pages=1)
        ad, arec, alitem, _ = self.add_channel_att(rec)
        self.upload_supp(self.uploader, litem, '补充附件S.pdf', make_pdf_bytes(1), tag='S')
        # Isolated file in same folder must NOT be cascaded
        other_d, other_rec, other_litem, _ = self.make_invoice(name='无关发票.pdf', pages=1)

        # ZIP download of main invoice must include folded channel attachment and supplementary attachment
        self.login(self.uploader)
        zip_url = f'/downloads/library/learning/archive?item={litem.pk}&include_attachments=1'
        zres = self.client.get(zip_url)
        self.assertEqual(zres.status_code, 200, getattr(zres, 'content', b''))
        raw_zip = b''.join(zres.streaming_content); zres.close()
        with ZipFile(BytesIO(raw_zip)) as zf:
            names = zf.namelist()
            self.assertTrue(any('行程单' in n for n in names), f'channel attachment missing in ZIP: {names}')
            self.assertTrue(any('补充附件S' in n for n in names), f'supplementary missing in ZIP: {names}')
            self.assertTrue(any(n.endswith('26347000000309816944.pdf') for n in names))

        # Delete main invoice from library -> cascades channel attachment into recycle bin, leaves other invoice intact
        res = self.client.delete(f'/api/learning/{litem.pk}/')
        self.assertEqual(res.status_code, 200, res.content)
        self.assertIsNotNone(LearningItem.objects.get(pk=litem.pk).trashed_at)
        self.assertIsNotNone(LearningItem.objects.get(pk=alitem.pk).trashed_at)
        self.assertIsNone(LearningItem.objects.get(pk=other_litem.pk).trashed_at)
        self.assertEqual(InvoiceDocument.objects.get(pk=d.pk).stage, 'trashed')
        self.assertEqual(InvoiceDocument.objects.get(pk=ad.pk).stage, 'trashed')

        # Invoice management list no longer shows main or trashed attachment
        inv_list = self.client.post('/api/invoices/list/', {'mine': True}, content_type='application/json').json()
        self.assertNotIn(rec.pk, [x['id'] for x in inv_list['items']])
        self.assertNotIn(arec.pk, [x['id'] for x in inv_list['items']])

    def test_report_supplementary_merge_stats_search_and_sync_actions(self):
        d, rec, litem, _ = self.make_invoice()
        ad, arec, alitem, _ = self.add_channel_att(rec)
        s1 = self.upload_supp(self.uploader, litem, '现场凭证合并.pdf', make_pdf_bytes(1), tag='特殊标签S', note='补充说明N')

        # Uploader sees merged attachments in 我的发票 (mine=True) and read-only detail allowed on backend
        self.login(self.uploader)
        r_mine = self.client.post('/api/invoices/list/', {'mine': True, 'folder': str(self.folder.pk)}, content_type='application/json').json()
        row = next(x for x in r_mine['items'] if x['id'] == rec.pk)
        self.assertEqual(row['attachment_count'], 2)
        self.assertEqual(r_mine['stats']['attachments'], 2)
        supp_sub = next(a for a in row['attachments'] if a.get('source') == 'file')
        self.assertFalse(supp_sub['can_edit'])
        self.assertFalse(supp_sub['can_change_owner'])
        self.assertFalse(supp_sub['can_delete'])
        self.assertFalse(supp_sub['can_correct'])

        # Owner can read-only detail; stranger cannot read detail of other's invoice
        det_self = self.client.post('/api/invoices/detail/', {'id': rec.pk}, content_type='application/json')
        self.assertEqual(det_self.status_code, 200, det_self.content)
        self.login(self.other)
        det_other = self.client.post('/api/invoices/detail/', {'id': rec.pk}, content_type='application/json')
        self.assertEqual(det_other.status_code, 403)

        # Staff with invoice_correct / invoice_review sees edit & owner & delete permissions on supplementary rows
        self.login(self.staff)
        r_staff = self.client.post('/api/invoices/list/', {'folder': str(self.folder.pk)}, content_type='application/json').json()
        srow = next(x for x in r_staff['items'] if x['id'] == rec.pk)
        self.assertEqual(srow['attachment_count'], 2)
        ssub = next(a for a in srow['attachments'] if a.get('source') == 'file')
        self.assertTrue(ssub['can_edit'] and ssub['can_change_owner'] and ssub['can_delete'])
        self.assertFalse(ssub['can_correct'])  # never show 修改发票信息 for supplementary rows

        # Search matches supplementary tag -> parent invoice pulled in with auto_expand
        r_search = self.client.post('/api/invoices/list/', {'folder': str(self.folder.pk), 'q': '特殊标签S'}, content_type='application/json').json()
        self.assertIn(rec.pk, [x['id'] for x in r_search['items']])
        matched_row = next(x for x in r_search['items'] if x['id'] == rec.pk)
        self.assertTrue(matched_row['auto_expand'])
        self.assertEqual(r_search['stats']['attachments'], 2)

        # Edit supplementary via invoice endpoint -> syncs back to file library listing
        blob_path = fa.blob(s1['id'])
        self.assertTrue(blob_path.is_file())
        r_edit = self.client.post('/api/invoices/supp_edit/', {
            'parent_doc': str(d.pk), 'attachment_id': s1['id'],
            'fields': {'name': '改名后的补充附件.pdf', 'tag': '新标签', 'note': '新说明'},
        }, content_type='application/json')
        self.assertEqual(r_edit.status_code, 200, r_edit.content)
        lib_data = self.client.get(f'/api/learning/?parent={self.folder.pk}').json()
        lib_row = next(x for x in lib_data['items'] if x['id'] == str(litem.pk))
        sup_in_lib = next(a for a in lib_row['attachments'] if a['id'] == s1['id'])
        self.assertEqual(sup_in_lib['name'], '改名后的补充附件.pdf')
        self.assertEqual(sup_in_lib['tag'], '新标签')

        # Supplementary download & inline preview URLs work
        dl = self.client.get(ssub['download_url'])
        self.assertEqual(dl.status_code, 200)
        b''.join(dl.streaming_content); dl.close()
        pv = self.client.get(ssub['preview_url'])
        self.assertEqual(pv.status_code, 200)
        b''.join(pv.streaming_content); pv.close()

        # Other user without permissions cannot edit/delete supplementary via invoice endpoints
        self.login(self.other)
        self.assertEqual(self.client.post('/api/invoices/supp_edit/', {
            'parent_doc': str(d.pk), 'attachment_id': s1['id'], 'fields': {'name': 'hack.pdf'},
        }, content_type='application/json').status_code, 403)
        self.assertEqual(self.client.post('/api/invoices/supp_delete/', {
            'parent_doc': str(d.pk), 'attachment_id': s1['id'],
        }, content_type='application/json').status_code, 403)

        # Delete supplementary via invoice endpoint -> removed from library too and blob unlinked on commit
        self.login(self.staff)
        with self.captureOnCommitCallbacks(execute=True):
            r_del = self.client.post('/api/invoices/supp_delete/', {
                'parent_doc': str(d.pk), 'attachment_id': s1['id'],
            }, content_type='application/json')
        self.assertEqual(r_del.status_code, 200, r_del.content)
        self.assertFalse(blob_path.exists())
        lib_after = self.client.get(f'/api/learning/?parent={self.folder.pk}').json()
        lib_row_after = next(x for x in lib_after['items'] if x['id'] == str(litem.pk))
        self.assertFalse(any(a.get('id') == s1['id'] for a in lib_row_after['attachments']))

    def test_exports_include_and_mark_supplementary(self):
        d, rec, litem, _ = self.make_invoice(pages=1)
        ad, arec, alitem, _ = self.add_channel_att(rec)
        self.upload_supp(self.uploader, litem, '报表补充附件.pdf', make_pdf_bytes(1), tag='标注测试')
        self.login(self.staff)

        # invoice report_export workbook
        resp = self.client.post('/api/invoices/report_export/', {'folder': str(self.folder.pk), 'mine': False},
                                content_type='application/json')
        self.assertEqual(resp.status_code, 200, getattr(resp, 'content', b''))
        wb = load_workbook(BytesIO(b''.join(resp.streaming_content)))
        ws = wb.active
        rows_vals = list(ws.values)
        self.assertEqual(rows_vals[0][12], '关联附件数')
        statuses = [r[7] for r in rows_vals[1:]]
        self.assertIn('关联附件', statuses)
        self.assertIn('补充附件', statuses)
        main_idx = next(i for i, r in enumerate(rows_vals) if r[0] == d.filename)
        self.assertEqual(rows_vals[main_idx][12], 2)  # 1 channel + 1 supp
        # Effective amount (J, index 9) only counted on main invoice rows
        eff_sum = sum((r[9] or 0) for r in rows_vals[1:])
        self.assertAlmostEqual(eff_sum, 100.0)
        wb.close()

        # folder_export standard 21-column export also includes supplementary marked 补充附件 with empty G/H
        from . import folder_export as fe
        params = {'ids': [str(self.folder.pk)], 'flat': True, 'empty': True}
        preview, sheets = fe.collect(self.admin, dict(params))
        params['stamp'] = preview['stamp']
        buf = BytesIO()
        path = p.private('test_bridge_export.xlsx')
        fe.generate(self.admin, params, path)
        wb2 = load_workbook(path)
        ws2 = wb2.active
        found = False
        for row_cells in ws2.iter_rows(min_row=3):
            if row_cells[15].value == '补充附件':  # column P = 16th = 核验状态
                found = True
                self.assertIsNone(row_cells[6].value)  # G 价税合计
                self.assertIsNone(row_cells[7].value)  # H 不含税金额
                self.assertIn('报表补充附件.pdf', row_cells[0].value)
        self.assertTrue(found, '补充附件 row missing in folder_export standard sheet')
        wb2.close()
        path.unlink(missing_ok=True)

    def test_merged_pdf_download_and_zip_fallback_and_original_fallback(self):
        # Main 2-page PDF + 1-page PDF channel + 1-page PNG supp + 1-page PDF supp = 5 pages when all convertible
        d, rec, litem, raw_main = self.make_invoice(pages=2)
        ad, arec, alitem, _ = self.add_channel_att(rec)
        png_entry = self.upload_supp(self.uploader, litem, '附件图.png', make_png_bytes(), tag='图')
        pdf_entry = self.upload_supp(self.uploader, litem, '附件文.pdf', make_pdf_bytes(1), tag='文')

        self.login(self.uploader)
        r = self.client.get(f'/downloads/invoices/bundle/{d.pk}/')
        self.assertEqual(r.status_code, 200, getattr(r, 'content', b''))
        self.assertEqual(r['Content-Type'], 'application/pdf')
        self.assertIn('.pdf', r['Content-Disposition'])
        merged_raw = b''.join(r.streaming_content) if r.streaming_content else b''
        # FileResponse may not have streaming_content list consumed by b''.join if file-like: handle both
        self.assertEqual(pdf_pages_of(merged_raw), 5)
        r.close()

        # Staff holding invoice_original merges colleague-uploaded channel attachments in the bundle
        self.login(self.staff)
        rst0 = self.client.get(f'/downloads/invoices/bundle/{d.pk}/')
        self.assertEqual(rst0.status_code, 200)
        self.assertEqual(rst0['Content-Type'], 'application/pdf')
        self.assertEqual(pdf_pages_of(b''.join(rst0.streaming_content)), 5)
        rst0.close()

        self.login(self.uploader)
        # Add an unconvertible supplementary .zip -> fallback ZIP with merged PDF + original zip
        self.upload_supp(self.uploader, litem, '不可合并包.zip', b'PK\x05\x06' + b'0' * 18, tag='ZIP')
        rz = self.client.get(f'/downloads/invoices/bundle/{d.pk}/')
        self.assertEqual(rz.status_code, 200)
        self.assertEqual(rz['Content-Type'], 'application/zip')
        self.assertIn('.zip', rz['Content-Disposition'])
        zip_bytes = b''.join(rz.streaming_content)
        with ZipFile(BytesIO(zip_bytes)) as zf:
            names = zf.namelist()
            pdf_names = [n for n in names if n.endswith('-含附件.pdf')]
            self.assertEqual(len(pdf_names), 1, f'expected one merged PDF in fallback ZIP: {names}')
            self.assertIn('不可合并包.zip', names)
            inner_pdf = zf.read(pdf_names[0])
            self.assertEqual(pdf_pages_of(inner_pdf), 5)  # main 2 + ch 1 + png 1 + pdf supp 1
            self.assertEqual(zf.read('不可合并包.zip'), b'PK\x05\x06' + b'0' * 18)
        rz.close()

        # OFD channel attachment also triggers ZIP fallback
        ofd_d, ofd_r, ofd_l, _ = self.add_channel_att(rec, filename='票据附件.ofd', ext='.ofd', tag='OFD')
        rz2 = self.client.get(f'/downloads/invoices/bundle/{d.pk}/')
        self.assertEqual(rz2['Content-Type'], 'application/zip')
        with ZipFile(BytesIO(b''.join(rz2.streaming_content))) as zf:
            self.assertIn('票据附件.ofd', zf.namelist())
        rz2.close()

        # Single attachment row download ('original' kind) still returns that single attachment original
        rsingle = self.client.get(f'/downloads/invoices/original/{ad.pk}/')
        self.assertEqual(rsingle.status_code, 200)
        self.assertEqual(b''.join(rsingle.streaming_content), Path(p.original(ad)).read_bytes()); rsingle.close()

        # Released library-published invoice is bundle-downloadable by an authorized library viewer
        # (folder visibility + unlocked password); non-released/unpublished docs remain 403.
        self.login(self.other)
        rd = self.client.get(f'/downloads/invoices/bundle/{d.pk}/')
        self.assertEqual(rd.status_code, 200)
        self.assertEqual(rd['Content-Type'], 'application/zip')
        b''.join(rd.streaming_content)
        rd.close()
        unpub_d, _, _, _ = self.make_invoice(name='未发布票据.pdf', published=False, state='pending', number='26347000000309819999')
        rd2 = self.client.get(f'/downloads/invoices/bundle/{unpub_d.pk}/')
        self.assertEqual(rd2.status_code, 403)
        rd2.close()
        # Staff with invoice_original can download bundle and gets colleague-uploaded channel attachments too
        self.login(self.staff)
        rst = self.client.get(f'/downloads/invoices/bundle/{d.pk}/')
        self.assertEqual(rst.status_code, 200)
        rst.close()

        # Corrupted PDF inside convertible set falls back to ZIP of originals instead of HTTP 500
        from unittest.mock import patch
        with patch('xyserver.invoice_bridge.build_merged_pdf', side_effect=ValueError('boom')):
            rfail = self.client.get(f'/downloads/invoices/bundle/{d.pk}/')
            self.assertEqual(rfail.status_code, 200)
            self.assertEqual(rfail['Content-Type'], 'application/zip')
            with ZipFile(BytesIO(b''.join(rfail.streaming_content))) as zf:
                self.assertIn('票据附件.ofd', zf.namelist())
            rfail.close()

        # No attachments -> exact original bytes & original filename (no -含附件 suffix)
        d0, rec0, l0, raw0 = self.make_invoice(name='纯主票.pdf', pages=1, number='99999999999999999999')
        self.login(self.uploader)
        r0 = self.client.get(f'/downloads/invoices/bundle/{d0.pk}/')
        self.assertEqual(r0.status_code, 200)
        self.assertEqual(b''.join(r0.streaming_content), raw0)
        r0.close()
        self.assertIn('.pdf', r0['Content-Disposition'])
        self.assertNotIn('含附件', r0['Content-Disposition'])

        # Inline preview URL for channel attachment in file library
        pv = self.client.get(f'/downloads/invoices/inline/{ad.pk}/')
        self.assertEqual(pv.status_code, 200)
        self.assertEqual(pv['Content-Type'], 'application/pdf')
        self.assertIn('inline', pv['Content-Disposition'])
        b''.join(pv.streaming_content); pv.close()

    def _make_catalog_resource_invoice(self, cat, folder, slug, filename, kind='invoice', matched_id=''):
        raw = make_pdf_bytes(1)
        d = InvoiceDocument.objects.create(owner=self.uploader, folder=folder, original=filename, filename=filename,
                                           stage='released', digest='c' * 64)
        write_original(d, raw)
        r = Resource.objects.create(
            slug=slug, category=cat, library_folder=folder, visible=True,
            data={'name': filename, 'filename': filename, 'author': self.uploader.username, 'owner_id': self.uploader.pk,
                  'size': len(raw), 'direct_download_url': '', 'baidu_download_url': ''},
        )
        sub = UploadSubmission.objects.create(
            category=cat, category_name=cat.name, uploader=self.uploader, uploader_name=self.uploader.username,
            target_folder=folder.pk, title=filename[:100], status='approved', size=len(raw), filename=filename,
        )
        sub.resource = r
        sub.save(update_fields=['resource'])
        from .submissions import storage_path
        spath = storage_path(sub)
        spath.parent.mkdir(parents=True, exist_ok=True)
        spath.write_bytes(raw)
        d.published = p.key(r)
        d.save(update_fields=['published'])
        rec = InvoiceRecord.objects.create(
            document=d, page=1, kind=kind, state='linked' if kind == 'attachment' else 'accepted',
            fields={'number': '26347000000309816944', 'tag': '行程单' if kind == 'attachment' else '',
                    'matched_invoice_id': matched_id},
        )
        return d, rec, r, raw

    def test_catalog_resource_folding_search_and_delete_cascade(self):
        cat = Category.objects.get(slug='skills')
        cat.visible = True
        cat.save(update_fields=['visible'])
        folder = LearningItem.objects.create(name='技能发票目录', name_key='技能发票目录', kind='folder',
                                             library='skills', owner=self.admin, review_status='approved')
        main_d, main_rec, main_r, _ = self._make_catalog_resource_invoice(cat, folder, 'inv-main-pdf', '主发票M.pdf', kind='invoice')
        ch_d, ch_rec, ch_r, _ = self._make_catalog_resource_invoice(
            cat, folder, 'att-ticket-pdf', '主发票M—特殊行程附件.pdf', kind='attachment', matched_id=f'rec:{main_rec.pk}')

        # Supplementary attachment on Resource via API
        self.login(self.uploader)
        sup_res = self.client.post(f'/api/file-attachments/resource/{main_r.slug}/', {
            'file': SimpleUploadedFile('资源补充说明.pdf', make_pdf_bytes(1)), 'tag': '补充',
        })
        self.assertEqual(sup_res.status_code, 201, sup_res.content)

        for manage in (False, True):
            self.login(self.admin if manage else self.uploader)
            qs = f'?parent={folder.pk}&manage=1' if manage else f'?parent={folder.pk}'
            listing = self.client.get(f'/api/catalog/skills/{qs}').json()
            rids = [x['resource'] for x in listing['items']]
            self.assertIn(main_r.slug, rids)
            self.assertNotIn(ch_r.slug, rids, f'channel Resource must fold in manage={manage}')
            mitem = next(x for x in listing['items'] if x.get('resource') == main_r.slug)
            self.assertEqual(mitem['channel_attachment_count'], 1)
            self.assertEqual(len(mitem['attachments']), 2)
            self.assertEqual(mitem['attachments'][0]['source'], 'invoice')

        # Search channel attachment filename pulls main Resource and auto-expands
        search = self.client.get(f'/api/catalog/skills/?parent={folder.pk}&q=特殊行程附件').json()
        self.assertIn(main_r.slug, [x['resource'] for x in search['items']])
        mfound = next(x for x in search['items'] if x.get('resource') == main_r.slug)
        self.assertTrue(mfound['auto_expand_attachments'])

        # Admin delete main Resource via catalog_item -> cascades channel Resource to recycle
        self.login(self.admin)
        dele = self.client.delete(f'/api/catalog/skills/resource-{main_r.slug}/')
        self.assertEqual(dele.status_code, 200, dele.content)
        self.assertIsNotNone(Resource.objects.get(slug=main_r.slug).trashed_at)
        self.assertIsNotNone(Resource.objects.get(slug=ch_r.slug).trashed_at)
        self.assertEqual(InvoiceDocument.objects.get(pk=main_d.pk).stage, 'trashed')
        self.assertEqual(InvoiceDocument.objects.get(pk=ch_d.pk).stage, 'trashed')

    def test_library_invoice_bundle_for_ordinary_viewer_permissions_and_flags(self):
        d, rec, litem, raw_main = self.make_invoice(pages=2)
        self.add_channel_att(rec)  # 1-page pdf channel
        self.upload_supp(self.uploader, litem, '补充说明.pdf', make_pdf_bytes(1), tag='说明')

        # Ordinary logged-in user without invoice_original/invoice_correct flags
        self.login(self.other)
        listing = self.client.get(f'/api/learning/?parent={self.folder.pk}').json()
        item = next(x for x in listing['items'] if x['id'] == str(litem.pk))
        self.assertEqual(item['invoice_bundle_doc'], str(d.pk))
        self.assertTrue(item['has_invoice_doc'])
        self.assertFalse(item['bundle_fallback_hint'])
        self.assertEqual(item['attachment_count'], 2)

        rb = self.client.get(f'/downloads/invoices/bundle/{d.pk}/')
        self.assertEqual(rb.status_code, 200, getattr(rb, 'content', b''))
        self.assertEqual(rb['Content-Type'], 'application/pdf')
        self.assertEqual(pdf_pages_of(b''.join(rb.streaming_content)), 4)
        rb.close()

        ro = self.client.get(f'/downloads/invoices/original/{d.pk}/')
        self.assertEqual(ro.status_code, 200)
        self.assertEqual(b''.join(ro.streaming_content), raw_main)
        ro.close()

        # Invoice page rendering endpoint is still restricted for non-invoice-cap users
        rp = self.client.get(f'/downloads/invoices/page/{d.pk}/?page=1')
        self.assertEqual(rp.status_code, 403)
        rp.close()

        # Unconvertible supplementary triggers bundle_fallback_hint and ZIP output
        self.upload_supp(self.uploader, litem, '凭证压缩包.zip', b'PK\x05\x06' + b'0' * 18)
        self.login(self.other)
        item = next(x for x in self.client.get(f'/api/learning/?parent={self.folder.pk}').json()['items']
                    if x['id'] == str(litem.pk))
        self.assertTrue(item['bundle_fallback_hint'])
        rz = self.client.get(f'/downloads/invoices/bundle/{d.pk}/')
        self.assertEqual(rz['Content-Type'], 'application/zip')
        b''.join(rz.streaming_content)
        rz.close()

        # Folder download password: 423 until unlocked via download-access API, then 200
        folder = self.folder
        from django.contrib.auth.hashers import make_password
        folder.download_password = make_password('folder-pass-9')
        folder.save(update_fields=['download_password'])
        rl = self.client.get(f'/downloads/invoices/bundle/{d.pk}/')
        self.assertEqual(rl.status_code, 423)
        rl.close()
        ru = self.client.post(f'/api/download-access/learning/{litem.pk}/',
                              {'password': 'folder-pass-9'}, content_type='application/json')
        self.assertEqual(ru.status_code, 200, ru.content)
        ra = self.client.get(f'/downloads/invoices/original/{d.pk}/')
        self.assertEqual(ra.status_code, 200)
        ra.close()

        # Audience SELECTED excluding this user -> 403
        litem.audience = 'selected'
        litem.save(update_fields=['audience'])
        rr = self.client.get(f'/downloads/invoices/bundle/{d.pk}/')
        self.assertEqual(rr.status_code, 403)
        rr.close()
        litem.audience = 'all'
        litem.save(update_fields=['audience'])

        # Channel attachment with its own still-locked password is excluded from library merge
        _, _, ch2_l, _ = self.add_channel_att(rec, filename='加密行程附件.pdf', tag='加密行程')
        ch2_l.download_password = make_password('att-pass-8')
        ch2_l.save(update_fields=['download_password'])
        # Fresh session so only folder password (re-unlocked below) is present
        sess = self.client.session
        sess['cabin_download_unlocks'] = {}
        sess.save()
        self.assertEqual(self.client.post(f'/api/download-access/learning/{litem.pk}/',
                         {'password': 'folder-pass-9'}, content_type='application/json').status_code, 200)
        rf = self.client.get(f'/downloads/invoices/bundle/{d.pk}/')
        self.assertEqual(rf.status_code, 200, getattr(rf, 'content', b''))
        # Locked channel excluded -> merged inner PDF = main 2 + ch1 1 + supp pdf 1 = 4 pages, plus ZIP
        raw = b''.join(rf.streaming_content)
        rf.close()
        # zip supp is still present so result is ZIP containing merged pdf (4 pages) + zip
        with ZipFile(BytesIO(raw)) as zf:
            inner = next(n for n in zf.namelist() if n.endswith('-含附件.pdf'))
            self.assertEqual(pdf_pages_of(zf.read(inner)), 4)

        # Non-released document has no library bundle doc flag and cannot be bundled by library user
        pd, _, plitem, _ = self.make_invoice(name='待审发票.pdf', state='draft', number='26347000000309818888')
        pitem = next(x for x in self.client.get(f'/api/learning/?parent={self.folder.pk}').json()['items']
                     if x['id'] == str(plitem.pk))
        self.assertNotIn('invoice_bundle_doc', pitem)
        self.assertEqual(self.client.get(f'/downloads/invoices/bundle/{pd.pk}/').status_code, 403)

    def test_catalog_library_invoice_bundle_doc_for_ordinary_user(self):
        cat = Category.objects.get(slug='skills')
        cat.visible = True
        cat.save(update_fields=['visible'])
        folder = LearningItem.objects.create(name='技能发票目录2', name_key='技能发票目录2', kind='folder',
                                             library='skills', owner=self.admin, review_status='approved')
        main_d, main_rec, main_r, _ = self._make_catalog_resource_invoice(cat, folder, 'inv-cat-main', '目录主票.pdf')
        self._make_catalog_resource_invoice(
            cat, folder, 'att-cat-ch', '目录附件—行程.pdf', kind='attachment', matched_id=f'rec:{main_rec.pk}')
        self.login(self.uploader)
        self.client.post(f'/api/file-attachments/resource/{main_r.slug}/', {
            'file': SimpleUploadedFile('目录补充.pdf', make_pdf_bytes(1)), 'tag': '补充',
        })
        self.login(self.other)
        listing = self.client.get(f'/api/catalog/skills/?parent={folder.pk}').json()
        mitem = next(x for x in listing['items'] if x.get('resource') == main_r.slug)
        self.assertEqual(mitem['invoice_bundle_doc'], str(main_d.pk))
        self.assertEqual(mitem['attachment_count'], 2)
        self.assertFalse(mitem['bundle_fallback_hint'])
        rb = self.client.get(f'/downloads/invoices/bundle/{main_d.pk}/')
        self.assertEqual(rb.status_code, 200, getattr(rb, 'content', b''))
        self.assertEqual(rb['Content-Type'], 'application/pdf')
        self.assertEqual(pdf_pages_of(b''.join(rb.streaming_content)), 3)
        rb.close()
