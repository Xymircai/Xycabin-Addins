"""Real library/publication tests, with only external verification substituted."""
import base64
import hashlib
import io
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from django.core.exceptions import ValidationError
from django.core.files.uploadedfile import SimpleUploadedFile
from django.core.management import call_command
from django.test import Client, TestCase, override_settings
from openpyxl import load_workbook
from . import invoice_policy as policy, invoice_jobs as jobs, invoice_ocr as ocr, folder_export as export, recycle
from .models import (FolderRule, LearningItem, User, InvoiceDocument, InvoiceRecord,
                     FolderInvoicePolicy, UploadSubmission, InvoiceTask, SiteSettings)


class FileCenter(TestCase):
    @classmethod
    def setUpTestData(cls):
        call_command('bootstrap_site',stdout=io.StringIO())
        cls.admin=User.objects.create_user('invoice_admin',is_superuser=True,is_staff=True)
        cls.staff=User.objects.create_user('invoice_staff',is_staff=True,grants=['folder_export'])
        cls.user=User.objects.create_user('invoice_user')
        cls.reader=User.objects.create_user('invoice_reader')

    def setUp(self):
        temp=TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root=Path(temp.name)
        context=override_settings(RUNTIME_ROOT=self.root)
        context.enable()
        self.addCleanup(context.disable)
        self.client.force_login(self.user)
        self.viewer=Client()
        self.viewer.force_login(self.reader)
        self.parent=self.folder('A')
        self.child=self.folder('A1',self.parent)
        self.leaf=self.folder('A1.1',self.child)

    def folder(self,name,parent=None,library='learning'):
        return LearningItem.objects.create(name=name,name_key=name.casefold(),kind='folder',owner=self.admin,
                                           parent=parent,library=library)

    def config(self,folder,code):
        return self.client.post('/api/invoices/policy/',dict(folder=str(folder.pk),publication=code),
                                content_type='application/json')

    def file(self,name='file.md',parent=None,endpoint='/api/learning/'):
        return self.client.post(endpoint,dict(category='skills',file_type='md',title='测试',
            index_number='A-01',description='测试资料',version='1.0.0',parent=str(parent.pk) if parent else '',
            file=SimpleUploadedFile(name,b'# Test')))

    def test_publication_is_inherited_and_can_be_revoked(self):
        self.assertEqual(self.config(self.parent,'direct').status_code,403)
        self.client.force_login(self.admin)
        self.assertEqual(self.config(self.parent,'direct').status_code,200)
        self.client.force_login(self.user)
        self.assertEqual(self.file('readme.md',self.leaf).status_code,201)
        entry=LearningItem.objects.get(name='readme.md')
        response=self.viewer.get('/downloads/learning/'+str(entry.pk))
        response.close()
        self.assertEqual(response.status_code,200)
        self.client.force_login(self.admin)
        self.assertEqual(self.config(self.child,'manual').status_code,200)
        self.client.force_login(self.user)
        self.assertEqual(self.file('private.md',self.leaf).status_code,201)
        self.assertEqual(LearningItem.objects.get(name='private.md').review_status,'pending')
        self.client.force_login(self.staff)
        self.assertEqual(self.file('staff.md',self.leaf).status_code,201)
        self.assertEqual(LearningItem.objects.get(name='staff.md').review_status,'approved')

    def test_admin_submission_and_demo_visible_to_others(self):
        self.check_guide(self.staff,None)

    def test_direct_catalog_and_demo_visible_to_others(self):
        folder=self.folder('技术',library='skills')
        policy.update_config(self.admin,folder,{'publication':'direct'})
        self.check_guide(self.user,folder)

    def check_guide(self,user,folder):
        self.client.force_login(user)
        resp=self.file(parent=folder,endpoint='/api/catalog/skills/' if folder else '/api/uploads/')
        self.assertEqual(resp.status_code,201,resp.content)
        item=resp.json()['item']
        self.assertEqual(item['status'],'approved')
        sub=UploadSubmission.objects.get(pk=item['id'])
        self.assertEqual(sub.resource.library_folder,folder)
        self.assertIn(sub.resource.slug,self.viewer.get('/api/catalog/skills/',{'parent':str(folder.pk) if folder else ''}).content.decode())
        url='/api/uploads/'+item['id']+'/guide/'
        gid=self.client.get(url).json()['guides'][0]['id']
        gif=base64.b64decode('R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7')
        demo=self.client.post(url+gid+'/media/',{'file':SimpleUploadedFile('演示.gif',gif)})
        self.assertEqual(demo.status_code,201,demo.content)
        response=self.viewer.get('/media/submission-tutorials/'+demo.json()['id'])
        response.close()
        self.assertEqual(response.status_code,200)

    def test_workbook_tree_flat_and_preview_revocation(self):
        self.client.force_login(self.admin)
        for name in ['1111.pdf','2222.pdf']:
            self.assertEqual(self.file(name,self.leaf).status_code,201)
        folders=[self.parent,self.folder('B'),self.folder('C'),self.child]
        for f in folders[:3]:
            policy.update_config(self.admin,f,{'grants':{str(self.staff.pk):{'folder_export':True}}})
        for flat in [True,False]:
            data=dict(ids=[str(f.pk) for f in folders],flat=flat)
            summary,_=export.collect(self.staff,data)
            self.assertEqual(summary['rows'],2)
            data['stamp']=summary['stamp']
            dest=self.root/'test.xlsx'
            export.generate(self.staff,data,dest)
            book=load_workbook(dest)
            self.assertEqual(book.sheetnames,['A','B','C'])
            self.assertEqual(bool(book['A'].auto_filter.ref),flat)
            vals=[v for row in book['A'].values for v in row]
            for s in ('A1','A1.1','1111.pdf','2222.pdf'):
                self.assertIn(s,vals)
            book.close()
        policy.update_config(self.admin,self.leaf,{'grants':{str(self.staff.pk):{'folder_export':False}}})
        with self.assertRaises(ValidationError):
            export.collect(self.staff,data)
        del data['stamp']
        summary,_=export.collect(self.staff,data)
        self.assertTrue(summary['excluded'])
        self.assertEqual(summary['rows'],0)

    def bills(self):
        rule=FolderRule.objects.create(name='金额规则',separator='_',fields=[
            dict(key='amount',label='金额',field_type='text',required=True),
            dict(key='inv',label='发票号码',field_type='text',required=True)],allowed_extensions=['pdf'])
        f=self.leaf
        f.folder_rule=rule
        f.rule_mode='custom'
        f.save()
        opts=dict(policy.DEFAULT,verify=True,mode='strict')
        FolderInvoicePolicy.objects.create(folder=f,options=opts,grants={'publication':'direct'})
        raw=b'%PDF-1.4'
        d=InvoiceDocument.objects.create(folder=f,owner=self.user,stage='draft',original='票据.pdf',
            digest=hashlib.sha256(raw).hexdigest(),schema=rule.fields,options=dict(opts,rule=jobs.rule_token(rule)))
        policy.original(d).write_bytes(raw)
        pages=[]
        for n in (1,2):
            fields=dict(number='2634700000030981694'+str(n),total='154.70',buyer='购方',seller='销方',
                        type='elec_invoice_normal',date='20261224')
            pages.append(dict(kind='invoice',data=fields,values={}))
            InvoiceRecord.objects.create(document=d,page=n,initial=pages[-1])
        return d,pages

    def test_strict_partial_disallows_raw_upload_and_rolls_up_each_page(self):
        d,pages=self.bills()
        self.client.force_login(self.admin)
        self.assertEqual(self.file('draft.pdf',self.leaf).status_code,400)
        jobs.submit(self.user,d.pk,pages)
        jobs.submit(self.user,d.pk,pages)
        self.assertEqual(InvoiceTask.objects.count(),2)
        with patch.object(ocr,'verify',side_effect=[('ok',{}),ocr.Unavailable('服务维护')]):
            jobs.run_one()
            jobs.run_one()
        d.refresh_from_db()
        self.assertEqual(d.stage,'partial')
        self.assertFalse(d.published)
        row=d.pages.get(page=2)
        self.assertEqual(row.state,'retry')
        self.assertEqual(export.collect(self.admin,dict(ids=[str(self.leaf.pk)]))[0]['rows'],1)
        self.assertEqual(self.client.post('/api/invoices/list/',{},content_type='application/json').json()['stats']['ok'],1)
        jobs.review(self.admin,row.pk,'pass','人工核对原件')
        d.refresh_from_db()
        self.assertEqual(d.stage,'released')
        self.assertTrue(d.published)
        self.assertEqual(export.collect(self.admin,dict(ids=[str(self.leaf.pk)]))[0]['rows'],2)
        for row in d.pages.all():
            jobs.review(self.admin,row.pk,'reject','撤回无效票据')
        self.assertEqual(export.collect(self.admin,dict(ids=[str(self.leaf.pk)]))[0]['rows'],0)

    def test_verification_mismatch_and_duplicate(self):
        d,pages=self.bills()
        pages[0]['data']['buyer']='其他购方'
        pages[1]['data']=pages[0]['data']
        jobs.submit(self.user,d.pk,pages)
        with patch.object(ocr,'verify',return_value=('ok',{})),patch.object(ocr,'scan',return_value=dict(data={'buyer':'购方'})):
            jobs.run_one()
        self.assertEqual(d.pages.get(page=1).state,'review')
        self.assertEqual(d.pages.get(page=2).state,'duplicate')
        self.assertFalse(LearningItem.objects.filter(kind='file').exists())


    def test_new_cloud_codes_and_amounts(self):
        data=dict(number='26347000000309816944',date='20261224',type='elec_invoice_normal',total='154.70')
        for raw,expected in [({'InvalidSign':'N'},'ok'),({'InvalidSign':'Y'},'void'),
                             ({'InvalidSign':'H'},'void'),({'InvalidSign':'BH'},'partial'),
                             ({'InvalidSign':'N','AmountInFiguers':'151.00'},'mismatch'),
                             ({'InvalidSign':'N','InvoiceDate':'20261221'},'mismatch')]:
            with patch.object(ocr,'call',return_value=dict(VerifyResult='0001',**raw)) as cloud:
                self.assertEqual(ocr.verify(self.leaf,data)[0],expected)
                self.assertEqual(cloud.call_args.args[2],dict(invoice_type='elec_invoice_normal',
                    invoice_num=data['number'],invoice_date='20261224',invoice_code='',check_code='',total_amount='154.70'))

    def test_snapshot_and_legacy_data(self):
        d,pages=self.bills()
        rule=self.leaf.folder_rule
        _,values,note=export.parse_old(rule,'154.70_26347000000309816944.pdf')
        self.assertIn('历史',note)
        self.assertEqual(values['inv'],'26347000000309816944')
        self.assertIn('待核对',export.parse_old(rule,'缺少字段.pdf')[2])
        policy.update_config(self.admin,self.leaf,dict(options={'verify':False}))
        resp=self.client.post('/api/learning/',dict(parent=str(self.leaf.pk),
            file=SimpleUploadedFile('原件.pdf',b'%PDF-1.4'),rule_values='{"amount":"154.70","inv":"26347000000309816944"}'))
        self.assertEqual(resp.status_code,201,resp.content)
        rule.fields=[]
        rule.save()
        out=self.root/'snapshot.xlsx'
        export.generate(self.admin,{'ids':[str(self.leaf.pk)]},out)
        book=load_workbook(out)
        self.assertIn(values['inv'],[v for row in book.active.values for v in row])
        book.close()

    def test_default_manual_invoice_and_automatic_duplicate_link(self):
        d,pages=self.bills()
        f=d.folder
        opts=dict(policy.DEFAULT,ocr=True,duplicate='link')
        FolderInvoicePolicy.objects.filter(folder=f).update(options=opts,grants={'publication':'manual'})
        d.options=dict(opts,rule=jobs.rule_token(f.folder_rule))
        d.save()
        jobs.submit(self.user,d.pk,pages)
        self.assertEqual(d.pages.filter(state='approval').count(),2)
        for r in d.pages.all():
            jobs.review(self.admin,r.pk,'pass','确认提交')
        d.refresh_from_db()
        self.assertEqual(d.stage,'released')
        policy.update_config(self.admin,f,{'publication':'direct'})
        d2=InvoiceDocument.objects.create(folder=f,owner=self.user,stage='draft',original='票据.pdf',
            digest=d.digest,schema=d.schema,options=d.options)
        policy.original(d2).write_bytes(policy.original(d).read_bytes())
        InvoiceRecord.objects.create(document=d2,page=1,initial=pages[0])
        jobs.submit(self.user,d2.pk,pages[:1])
        self.assertEqual(d2.pages.get().state,'linked')
        self.assertIsNone(d2.pages.get().effective)

    def test_baidu_encrypted_config_multi_engine_ocr_and_free_quota(self):
        self.client.force_login(self.admin)
        resp=self.client.post('/api/invoices/baidu/',dict(
            ocr_engine='accurate',ak='TestApiKey123456',sk='TestSecretKey987654',
            separate_verify=True,verify_ak='VerifyApiKey1111',verify_sk='VerifySecret2222'),
            content_type='application/json')
        self.assertEqual(resp.status_code,200,resp.content)
        body=resp.json()['baidu']
        self.assertEqual(body['ocr_engine'],'accurate')
        self.assertTrue(body['has_credentials'])
        self.assertTrue(body['verify_configured'])
        self.assertNotIn('TestApiKey123456',resp.content.decode())
        self.assertNotIn('TestSecretKey987654',resp.content.decode())
        raw=SiteSettings.objects.get(key=ocr.BAIDU_SETTINGS_KEY).data
        self.assertNotIn('TestApiKey123456',str(raw))
        self.assertEqual(ocr.resolve_credentials('ocr'),('TestApiKey123456','TestSecretKey987654'))
        self.assertEqual(ocr.resolve_credentials('verify'),('VerifyApiKey1111','VerifySecret2222'))
        with patch.object(ocr,'remote',return_value={'access_token':'tok-1','expires_in':3600}):
            test_resp=self.client.post('/api/invoices/baidu_test/',{'service':'ocr'},content_type='application/json')
            self.assertEqual(test_resp.status_code,200,test_resp.content)
            self.assertTrue(test_resp.json()['ok'])
        # Free quota (daily=0, budget=0, price=0) must allow calls without raising Unavailable.
        SiteSettings.objects.update_or_create(key='invoice_budget',defaults={'data':{'daily':0,'budget':0,'ocrPrice':'0','verifyPrice':'0'}})
        words=[
            {'words':'电子发票（普通发票）','location':{'top':10,'left':100,'width':200,'height':24}},
            {'words':'发票号码：26347000000309816955','location':{'top':40,'left':100,'width':240,'height':20}},
            {'words':'开票日期：2026年12月24日','location':{'top':65,'left':100,'width':180,'height':20}},
            {'words':'名称：合肥高投有限公司','location':{'top':100,'left':20,'width':180,'height':20}},
            {'words':'名称：滴滴出行科技有限公司','location':{'top':100,'left':320,'width':180,'height':20}},
            {'words':'91340100MA1111111A','location':{'top':125,'left':20,'width':180,'height':20}},
            {'words':'91120116MA2222222B','location':{'top':125,'left':320,'width':180,'height':20}},
            {'words':'价税合计（小写）¥154.70','location':{'top':220,'left':200,'width':200,'height':20}},
        ]
        reconstructed=ocr.words_to_text(words)
        parsed,kind=ocr.parse(reconstructed)
        self.assertEqual(kind,'invoice')
        self.assertEqual(parsed['number'],'26347000000309816955')
        self.assertEqual(parsed['date'],'20261224')
        self.assertEqual(parsed['total'],'154.70')
        with patch.object(ocr,'remote',return_value={'words_result':words}):
            got=ocr.call(self.leaf,'ocr',{'image':'abc'},api_name='accurate')
            self.assertEqual(len(got),len(words))
        # Positive daily limit enforces quota cap.
        SiteSettings.objects.update_or_create(key='invoice_budget',defaults={'data':{'daily':1,'budget':0,'ocrPrice':'0','verifyPrice':'0'}})
        with patch.object(ocr,'remote',return_value={'words_result':words}):
            with self.assertRaises(ocr.Unavailable):
                ocr.call(self.leaf,'ocr',{'image':'abc'},api_name='accurate')

    def test_manual_and_batch_verify_on_unverified_accepted_invoices(self):
        d,pages=self.bills()
        f=d.folder
        opts=dict(policy.DEFAULT,ocr=True,verify=False)
        FolderInvoicePolicy.objects.filter(folder=f).update(options=opts,grants={'publication':'direct'})
        d.options=dict(opts,rule=jobs.rule_token(f.folder_rule))
        d.save()
        jobs.submit(self.user,d.pk,pages)
        r1,r2=list(d.pages.order_by('page'))
        self.assertEqual(r1.state,'accepted')
        self.assertEqual(r1.reason,'仅识别，未验真')
        self.assertIsNone(r1.checked)
        self.client.force_login(self.admin)
        usage=self.client.post('/api/invoices/usage/',{},content_type='application/json').json()
        self.assertEqual(usage['unverified_count'],2)
        with patch.object(ocr,'verify',return_value=('ok',{'code':'0001','sign':'N','message':'一致'})):
            res=self.client.post('/api/invoices/verify/',{'id':r1.pk},content_type='application/json')
            self.assertEqual(res.status_code,200,res.content)
            self.assertEqual(res.json()['state'],'accepted')
            self.assertEqual(res.json()['reason'],'核验通过')
        r1.refresh_from_db()
        self.assertIsNotNone(r1.checked)
        # Remaining unverified invoice can be queued via all_unverified.
        with patch.object(jobs,'wake'):
            batch=self.client.post('/api/invoices/verify/',{'all_unverified':True},content_type='application/json')
        self.assertEqual(batch.status_code,200,batch.content)
        self.assertEqual(batch.json()['queued'],1)
        with patch.object(ocr,'verify',return_value=('void',{'code':'0001','sign':'Y','message':'作废'})):
            jobs.run_one()
        r2.refresh_from_db()
        self.assertEqual(r2.state,'void')
        self.assertIsNone(r2.effective)

    def test_folder_trash_restore_purge_and_invoice_delete_sync(self):
        d,pages=self.bills()
        d.pages.filter(page=2).delete()
        f=d.folder
        opts=dict(policy.DEFAULT,ocr=True,verify=False)
        FolderInvoicePolicy.objects.filter(folder=f).update(options=opts,grants={'publication':'direct'})
        d.options=dict(opts,rule=jobs.rule_token(f.folder_rule))
        d.save()
        jobs.submit(self.user,d.pk,pages[:1])
        d.refresh_from_db()
        self.assertEqual(d.stage,'released')
        self.assertTrue(d.published.startswith('file:'))
        file_id=d.published.split(':',1)[1]
        # 1. Deleting file in folder moves it to recycle bin and removes invoice from list & dedupe.
        self.client.force_login(self.user)
        resp=self.client.delete('/api/learning/'+file_id+'/')
        self.assertEqual(resp.status_code,200,resp.content)
        d.refresh_from_db()
        self.assertEqual(d.stage,'trashed')
        self.client.force_login(self.admin)
        listed=self.client.post('/api/invoices/list/',{},content_type='application/json').json()
        self.assertEqual(listed['stats']['total'],0)
        # Re-uploading same invoice must NOT trigger duplicate!
        d2=InvoiceDocument.objects.create(folder=f,owner=self.user,stage='draft',original='重传.pdf',
            digest=d.digest,schema=d.schema,options=d.options)
        policy.original(d2).write_bytes(policy.original(d).read_bytes())
        InvoiceRecord.objects.create(document=d2,page=1,initial=pages[0])
        jobs.submit(self.user,d2.pk,pages[:1])
        d2.refresh_from_db()
        self.assertEqual(d2.stage,'released')
        self.assertEqual(d2.pages.get().state,'accepted')
        # Restoring old trashed file (after renaming active copy so path is free) safely marks duplicate instead of double counting.
        d2_file_id=d2.published.split(':',1)[1]
        LearningItem.objects.filter(pk=d2_file_id).update(name='重传副本.pdf',name_key='重传副本.pdf')
        restore_resp=self.client.post('/api/admin/recycle/learning/'+file_id+'/restore/')
        self.assertEqual(restore_resp.status_code,200,restore_resp.content)
        d.refresh_from_db()
        self.assertEqual(d.pages.get().state,'duplicate')
        self.assertIsNone(d.pages.get().effective)
        # 2. Deleting from Invoice Management removes BOTH folder file and invoice listing.
        del_resp=self.client.post('/api/invoices/delete/',{'id':d2.pages.get().pk},content_type='application/json')
        self.assertEqual(del_resp.status_code,200,del_resp.content)
        self.assertEqual(del_resp.json()['mode'],'trashed')
        self.assertIsNotNone(LearningItem.objects.get(pk=d2_file_id).trashed_at)
        d2.refresh_from_db()
        self.assertEqual(d2.stage,'trashed')
        # 3. Purging from recycle bin permanently deletes InvoiceDocument and private original.
        orig_path=policy.original(d2)
        self.assertTrue(orig_path.exists())
        LearningItem.objects.filter(pk=d2_file_id).update(purge_at=d2.created)
        self.assertTrue(recycle.purge_learning_item(d2_file_id,d2.created))
        self.assertFalse(InvoiceDocument.objects.filter(pk=d2.pk).exists())
        self.assertFalse(orig_path.exists())

    def test_scope_linked_removed_and_subfolder_without_naming_rule_uploadable(self):
        self.client.force_login(self.admin)
        FolderInvoicePolicy.objects.create(folder=self.parent,options=dict(policy.DEFAULT,verify=True,scope='linked',related=[str(self.child.pk)]))
        self.assertEqual(policy.option(self.parent)['scope'],'folder')
        self.assertNotIn('related',policy.option(self.parent))
        # Subfolder disables naming rule but inherits verify=True -> must still expose invoice_policy & allow scan/submit.
        self.leaf.rule_mode='none'
        self.leaf.save()
        listing=self.client.get('/api/learning/',{'parent':str(self.leaf.pk)}).json()
        self.assertIsNotNone(listing['invoice_policy'])
        self.assertTrue(listing['invoice_policy']['verify'])
        raw=b'%PDF-1.4'
        opts=policy.option(self.leaf)
        d=InvoiceDocument.objects.create(folder=self.leaf,owner=self.user,stage='draft',original='滴滴电子发票.pdf',
            digest=hashlib.sha256(raw).hexdigest(),schema=[],options=dict(opts,rule=jobs.rule_token(None)))
        policy.original(d).write_bytes(raw)
        page=dict(kind='invoice',data=dict(number='26347000000309816988',total='88.00',buyer='购方',seller='销方',
            type='elec_invoice_normal',date='20261224'),values={})
        InvoiceRecord.objects.create(document=d,page=1,initial=page)
        jobs.submit(self.user,d.pk,[page])
        self.assertEqual(d.pages.get().state,'pending')

    def test_verify_top_level_merged_with_words_result_list_unverified_and_batch_delete(self):
        # Verify Baidu response containing BOTH top-level VerifyResult and nested words_result does not lose VerifyResult.
        self.client.force_login(self.admin)
        SiteSettings.objects.update_or_create(key='invoice_budget',defaults={'data':{'daily':0,'budget':0,'ocrPrice':'0','verifyPrice':'0'}})
        self.client.post('/api/invoices/baidu/',dict(ocr_engine='vat_invoice',ak='KeyTopLevel1234',sk='SecretTopLevel56'),content_type='application/json')
        baidu_payload={
            'VerifyResult':'0001',
            'VerifyMessage':'查验成功发票一致',
            'InvalidSign':'',
            'words_result':{'InvoiceDate':'20261224','AmountWithTax':'154.70','InvoiceNum':'26347000000309816941'},
        }
        with patch.object(ocr,'remote',side_effect=[{'access_token':'tok-merge','expires_in':3600},baidu_payload]):
            state,detail=ocr.verify(self.leaf,dict(number='26347000000309816941',date='20261224',type='elec_invoice_normal',total='154.70'))
            self.assertEqual(state,'ok')
            self.assertEqual(detail['code'],'0001')
        # Verify list_unverified + failure reason update + batch delete deduplicating multi-page PDF.
        d,pages=self.bills()
        f=d.folder
        opts=dict(policy.DEFAULT,ocr=True,verify=False)
        FolderInvoicePolicy.objects.filter(folder=f).update(options=opts,grants={'publication':'direct'})
        d.options=dict(opts,rule=jobs.rule_token(f.folder_rule))
        d.save()
        jobs.submit(self.user,d.pk,pages)
        r1,r2=list(d.pages.order_by('page'))
        listed=self.client.post('/api/invoices/verify/',{'list_unverified':True},content_type='application/json').json()
        self.assertEqual(listed['total'],2)
        with patch.object(ocr,'verify',side_effect=ocr.Unavailable('百度应用未开通验真权限')):
            fail_resp=self.client.post('/api/invoices/verify/',{'id':r1.pk},content_type='application/json')
            self.assertEqual(fail_resp.status_code,400)
        r1.refresh_from_db()
        self.assertEqual(r1.state,'accepted')
        self.assertIn('验真失败',r1.reason)
        self.assertIn('未开通验真权限',r1.reason)
        # Batch delete both pages of same multi-page PDF -> cleanly trashes 1 published document.
        del_resp=self.client.post('/api/invoices/delete/',{'ids':[r1.pk,r2.pk]},content_type='application/json')
        self.assertEqual(del_resp.status_code,200,del_resp.content)
        body=del_resp.json()
        self.assertEqual(body['trashed'],1)
        self.assertEqual(body['total_docs'],1)
        self.assertEqual(body['total_pages'],2)
        d.refresh_from_db()
        self.assertEqual(d.stage,'trashed')

    def test_single_required_rule_batch_10_invoices_auto_timestamp_and_export(self):
        from datetime import datetime, timezone as dt_timezone
        rule=FolderRule.objects.create(
            name='单必填发票规则',separator='—',allowed_extensions=['pdf'],
            fields=[{'key':'f1','label':'姓名','field_type':'text','required':True,'placeholder':''}],
        )
        self.leaf.rule_mode='custom'
        self.leaf.folder_rule=rule
        self.leaf.save()
        opts=dict(policy.DEFAULT,ocr=True,verify=False)
        policy.update_config(self.admin,self.leaf,{'options':opts,'publication':'direct',
            'grants':{str(self.staff.pk):{'folder_export':True}}})
        fixed_utc=datetime(2026,12,24,15,11,0,tzinfo=dt_timezone.utc)
        published_names=[]
        with patch('django.utils.timezone.now',return_value=fixed_utc):
            for idx in range(1,11):
                raw=f'%PDF-1.4\n%%invoice-{idx}\n'.encode()
                d=InvoiceDocument.objects.create(
                    folder=self.leaf,owner=self.user,stage='draft',original=f'滴滴电子发票-{idx}.pdf',
                    digest=hashlib.sha256(raw).hexdigest(),schema=rule.fields,
                    options=dict(opts,rule=jobs.rule_token(rule)),
                )
                policy.original(d).write_bytes(raw)
                page=dict(
                    kind='invoice',
                    data=dict(number=f'2634700000030981{idx:04d}',total=f'{100+idx}.00',
                              buyer='购方',seller='销方',type='elec_invoice_normal',date='20261224'),
                    values={'f1':'向宇'},
                )
                InvoiceRecord.objects.create(document=d,page=1,initial=page)
                jobs.submit(self.user,d.pk,[page])
                d.refresh_from_db()
                self.assertEqual(d.stage,'released')
                published_names.append(d.filename)
            expected=[f'向宇—2026-12-24—23.11（{idx}）.pdf' for idx in range(1,11)]
            self.assertEqual(published_names,expected)
            # Trigger update_doc race-collision fallback -> must allocate timestamp（11）, never _hex.
            raw11=b'%PDF-1.4\n%%invoice-11\n'
            d11=InvoiceDocument.objects.create(
                folder=self.leaf,owner=self.user,stage='pending',original='race.pdf',
                filename='向宇—2026-12-24—23.11（1）.pdf',
                digest=hashlib.sha256(raw11).hexdigest(),schema=rule.fields,
                options=dict(opts,rule=jobs.rule_token(rule)),
            )
            policy.original(d11).write_bytes(raw11)
            InvoiceRecord.objects.create(
                document=d11,page=1,kind='invoice',state='accepted',
                fields={'number':'26347000000309810011','total':'111.00'},
                values={'f1':'向宇'},name=d11.filename,
            )
            jobs.update_doc(d11)
            d11.refresh_from_db()
            self.assertEqual(d11.stage,'released')
            self.assertEqual(d11.filename,'向宇—2026-12-24—23.11（11）.pdf')
            self.assertNotRegex(d11.filename,r'_[0-9a-f]{8}\.pdf$')
        # Export folder workbook and verify historical/parsed rule field strips auto-timestamp suffix cleanly.
        summary,_=export.collect(self.staff,{'ids':[str(self.leaf.pk)],'flat':True})
        self.assertEqual(summary['rows'],11)
        dest=self.root/'single_req_export.xlsx'
        export.generate(self.staff,{'ids':[str(self.leaf.pk)],'flat':True,'stamp':summary['stamp']},dest)
        book=load_workbook(dest)
        ws=book[book.sheetnames[0]]
        rows=list(ws.iter_rows(values_only=True))
        header=list(rows[1])
        name_col=header.index('姓名')
        parsed_names=[r[name_col] for r in rows[2:-1] if any(r)]
        self.assertEqual(parsed_names,['向宇']*11)
        book.close()
        # Direct parse_old verification for legacy/snapshot-free single-required timestamped filename.
        _,parsed_vals,parsed_note=export.parse_old(rule,'向宇—2026-12-24—23.11（99）.pdf')
        self.assertEqual(parsed_vals,{'f1':'向宇'})
        self.assertEqual(parsed_note,'历史文件名解析')
