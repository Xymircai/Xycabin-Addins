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
from django.test import Client, SimpleTestCase, TestCase, override_settings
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

    def test_upload_defaults_follow_folder_policy(self):
        rule=FolderRule.objects.create(name='预设',separator='—',allowed_extensions=[],
            fields=[{'key':'id','label':'姓名','field_type':'text','required':True,'placeholder':''}])
        self.parent.rule_mode='custom'
        self.parent.folder_rule=rule
        self.parent.save()
        self.client.force_login(self.admin)
        opts=dict(ocr=True,attachment_method='manual',invoice_method='manual',attachment_fields=['amount','seller'],
                  attachment_tag='—车票',attachment_keywords='实付，行程人')
        def save(options):
            return self.client.post('/api/invoices/policy/',dict(folder=str(self.parent.pk),options=options),content_type='application/json')
        self.assertEqual(save(opts).status_code,200)
        inherited=policy.public(LearningItem.objects.get(pk=self.leaf.pk))
        self.assertEqual(inherited['attachment_tag'],'车票')
        self.assertEqual(inherited['attachment_keywords'],'实付, 行程人')
        self.assertEqual(inherited['invoice_method'],'manual')
        self.assertEqual(inherited['attachment_fields'],['amount','seller'])
        for bad in [dict(attachment_method='html'),dict(attachment_fields=[]),dict(attachment_fields=['unknown']),dict(attachment_tag='a/b')]:
            self.assertEqual(save(bad).status_code,400)
        opts.update(attachment_tag='凭证',invoice_method='ocr')
        result=self.client.post('/api/invoices/apply_rules/',dict(apply_ids=[str(self.child.pk),str(self.leaf.pk)],options=opts),content_type='application/json')
        self.assertEqual(result.status_code,200,result.content)
        for f in [self.child,self.leaf]:
            self.assertEqual(policy.public(LearningItem.objects.get(pk=f.pk))['attachment_tag'],'凭证')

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

    def test_standard_export_matches_reference_and_preserves_pairs(self):
        from decimal import Decimal
        from uuid import UUID
        num = '00000000000012345678'
        def entry(order, name, amount, parent=None):
            doc=InvoiceDocument.objects.create(pk=UUID(int=order),folder=self.leaf,owner=self.user,
                 original=name,filename=name,stage='released',digest=str(order),
                 schema=[{'label':'发票号','key':'ref','field_type':'text'}])
            fields={'number':num, 'total':amount}
            if parent:
                fields.update(matched_invoice_id='rec:'+str(parent.pk))
            else:
                fields.update(net='100.00',tax='6.00',seller='卖方',seller_tax='000123456789012345',
                              buyer='买方',buyer_tax='000123456789012346',date='20260102')
            return InvoiceRecord.objects.create(document=doc,page=1,state='accepted',fields=fields,
                kind='attachment' if parent else 'invoice',amount=Decimal(amount),values={'ref':'00012'},
                reason='=2+2' if parent else '已核对')
        a=entry(3,'第一张.pdf','106.00')
        b=entry(4,'第二张.pdf','106.00')
        x=entry(1,'第二附件.pdf','106.00',b)
        entry(2,'第一附件.pdf','106.00',a)
        params={'ids':[str(self.leaf.pk)]}
        preview,_=export.collect(self.admin,params)
        self.assertEqual(preview['rows'],4)
        dest=self.root/'standard.xlsx'
        export.generate(self.admin,{**params,'stamp':preview['stamp']},dest)
        with self.enterContext(dest.open('rb')) as f:
            wb=load_workbook(f)
        ws=wb.active
        self.assertEqual(ws.dimensions,'A1:U6')
        self.assertFalse(ws.merged_cells.ranges)
        self.assertEqual(ws.freeze_panes,'B3')
        self.assertEqual(ws.sheet_view.zoomScale,85)
        self.assertFalse(ws.sheet_view.showGridLines)
        self.assertEqual(ws.auto_filter.ref,'A2:U6')
        self.assertEqual([c.value for c in ws[2]],'文件名称 原始文件名 上传人 发票号 发票号码 开票日期 价税合计 不含税金额 购买方名称 购买方税号 销售方名称 页码 销售方税号 税额 票种 核验状态 说明 票面金额 初次入库金额 当前有效金额 最近查验时间'.split())
        self.assertEqual([c.value for c in ws['A'][2:]],['第一张.pdf','第一附件.pdf','第二张.pdf','第二附件.pdf'])
        self.assertEqual([c.value for c in ws['G'][2:]],[106,None,106,None])
        self.assertEqual([c.value for c in ws['H'][2:]],[100,None,100,None])
        self.assertEqual((ws['D3'].value,ws['E3'].value,ws['M3'].value),('00012',num,'000123456789012345'))
        self.assertEqual((ws['K4'].value,ws['N4'].value,ws['P4'].value,ws['R4'].value),(None,None,'关联附件',106))
        self.assertEqual(ws['Q4'].data_type,'s')
        self.assertEqual(ws['H1'].value,'=SUBTOTAL(9,H3:H1048576)')
        self.assertEqual(ws['G3'].number_format,'#,##0.00_);[Red](#,##0.00)')
        self.assertEqual(ws['B2'].fill.fgColor.rgb[-6:],'255D93')
        self.assertTrue(ws['K3'].font.bold)
        self.assertEqual(ws['K3'].font.name,'宋体')
        self.assertEqual([ws.row_dimensions[n].height for n in [2,3]],[22,19])
        wb.close()
        x.fields['matched_invoice_id']='rec:'+str(a.pk)
        x.save()
        with self.assertRaises(ValidationError):
            export.collect(self.admin,{**params,'stamp':preview['stamp']})
        y=entry(5,'独立附件.pdf','106.00',b)
        b.state='rejected';b.save()
        z=entry(6,'关联留档.pdf','106.00')
        z.state='linked';z.save()
        export.generate(self.admin,params,dest)
        wb=load_workbook(dest)
        self.assertEqual([c.value for c in wb.active['A'][2:]],['第一张.pdf','第二附件.pdf','第一附件.pdf',y.document.filename,z.document.filename])
        self.assertEqual(sum(c.value or 0 for c in wb.active['G'][2:]),106)
        wb.close()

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
        rule=FolderRule.objects.create(
            name='基础规则',separator='—',allowed_extensions=[],
            fields=[{'key':'f1','label':'发票号','field_type':'text','required':True,'placeholder':''}],
        )
        self.parent.rule_mode='custom'
        self.parent.folder_rule=rule
        self.parent.save()
        FolderInvoicePolicy.objects.create(folder=self.parent,options=dict(policy.DEFAULT,verify=True,scope='linked',related=[str(self.child.pk)]))
        self.assertEqual(policy.option(self.parent)['scope'],'folder')
        self.assertNotIn('related',policy.option(self.parent))
        # Subfolder that disables naming rule loses effective invoice_policy (strong linkage).
        self.leaf.rule_mode='none'
        self.leaf.save()
        listing_none=self.client.get('/api/learning/',{'parent':str(self.leaf.pk)}).json()
        self.assertIsNone(listing_none['invoice_policy'])
        # Child that inherits naming rule & verify=True exposes invoice_policy and accepts invoice submit.
        listing_on=self.client.get('/api/learning/',{'parent':str(self.child.pk)}).json()
        self.assertIsNotNone(listing_on['invoice_policy'])
        self.assertTrue(listing_on['invoice_policy']['verify'])
        raw=b'%PDF-1.4'
        opts=policy.option(self.child)
        d=InvoiceDocument.objects.create(folder=self.child,owner=self.user,stage='draft',original='滴滴电子发票.pdf',
            digest=hashlib.sha256(raw).hexdigest(),schema=rule.fields,options=dict(opts,rule=jobs.rule_token(rule)))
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
            expected=['向宇.pdf']+[f'向宇—2026-12-24—23.11（{idx}）.pdf' for idx in range(1,10)]
            self.assertEqual(published_names,expected)
            # Trigger update_doc race-collision fallback -> must allocate timestamp（10）, never _hex.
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
                fields={'number':'26347000000309810011','total':'111.00','type':'elec_invoice_normal'},
                values={'f1':'向宇'},name=d11.filename,
            )
            jobs.update_doc(d11)
            d11.refresh_from_db()
            self.assertEqual(d11.stage,'released')
            self.assertEqual(d11.filename,'向宇—2026-12-24—23.11（10）.pdf')
            self.assertNotRegex(d11.filename,r'_[0-9a-f]{8}\.pdf$')
        # Export folder workbook and verify Chinese 票种, center alignment, and parsed rule fields.
        summary,_=export.collect(self.staff,{'ids':[str(self.leaf.pk)],'flat':True})
        self.assertEqual(summary['rows'],11)
        dest=self.root/'single_req_export.xlsx'
        export.generate(self.staff,{'ids':[str(self.leaf.pk)],'flat':True,'stamp':summary['stamp']},dest)
        book=load_workbook(dest)
        ws=book[book.sheetnames[0]]
        rows=list(ws.iter_rows(values_only=True))
        header=list(rows[1])
        name_col=header.index('姓名')
        type_col=header.index('票种')
        parsed_names=[r[name_col] for r in rows[2:] if any(r)]
        parsed_types=[r[type_col] for r in rows[2:] if any(r)]
        self.assertEqual(parsed_names,['向宇']*11)
        self.assertEqual(parsed_types,['数电普通发票']*11)
        for row_idx in range(2,ws.max_row+1):
            for col_idx in range(1,ws.max_column+1):
                c=ws.cell(row_idx,col_idx)
                if c.value is not None:
                    self.assertEqual(c.alignment.horizontal,'center',f'Cell ({row_idx},{col_idx}) not centered')
                    self.assertEqual(c.alignment.vertical,'center',f'Cell ({row_idx},{col_idx}) not vertically centered')
        book.close()
        # Direct parse_old verification for legacy/snapshot-free single-required timestamped filename.
        _,parsed_vals,parsed_note=export.parse_old(rule,'向宇—2026-12-24—23.11（99）.pdf')
        self.assertEqual(parsed_vals,{'f1':'向宇'})
        self.assertEqual(parsed_note,'历史文件名解析')

    def test_folders_tree_metadata_and_manual_upload_in_verify_folder(self):
        extra=self.folder('独立目录')
        cat_folder=self.folder('分类目录',library='skills')
        rule=FolderRule.objects.create(
            name='通用命名规则',separator='—',allowed_extensions=[],
            fields=[{'key':'f1','label':'姓名','field_type':'text','required':True,'placeholder':''}],
        )
        self.parent.rule_mode='custom'
        self.parent.folder_rule=rule
        self.parent.save()
        with self.assertRaises(ValidationError):
            policy.update_config(self.admin,extra,dict(options={'ocr':True}))
        policy.update_config(self.admin,self.parent,dict(options={'ocr':True,'verify':True}))
        policy.update_config(self.admin,self.leaf,dict(options={'ocr':False,'verify':False}))
        self.client.force_login(self.admin)
        self.assertEqual(self.client.post('/api/learning/',dict(parent=str(self.parent.pk),
            file=SimpleUploadedFile('manual-invoice.pdf',b'%PDF-1.4'),rule_values='{"f1":"张三"}')).status_code,201)
        self.assertEqual(self.client.post('/api/learning/',dict(parent=str(self.parent.pk),
            file=SimpleUploadedFile('attachment-note.docx',b'PK\x03\x04'),rule_values='{"f1":"李四"}')).status_code,201)
        res=self.client.post('/api/invoices/folders/',{},content_type='application/json')
        self.assertEqual(res.status_code,200,res.content)
        payload=res.json()
        by_id={row['id']:row for row in payload['folders']}
        self.assertTrue(by_id[str(self.parent.pk)]['has_folder_rule'])
        self.assertEqual(by_id[str(self.parent.pk)]['folder_rule_name'],'通用命名规则')
        self.assertEqual(by_id[str(self.parent.pk)]['policy_status'],'direct')
        self.assertTrue(by_id[str(self.parent.pk)]['effective_verify'])
        self.assertEqual(by_id[str(self.parent.pk)]['child_folder_count'],1)
        self.assertEqual(by_id[str(self.parent.pk)]['file_count'],2)
        self.assertEqual(by_id[str(self.child.pk)]['parent_id'],str(self.parent.pk))
        self.assertEqual(by_id[str(self.child.pk)]['depth'],2)
        self.assertEqual(by_id[str(self.child.pk)]['policy_status'],'inherited')
        self.assertEqual(by_id[str(self.child.pk)]['policy_source_name'],'A')
        self.assertEqual(by_id[str(self.leaf.pk)]['policy_status'],'disabled')
        self.assertFalse(by_id[str(self.leaf.pk)]['effective_active'])
        self.assertFalse(by_id[str(extra.pk)]['has_folder_rule'])
        self.assertEqual(by_id[str(extra.pk)]['policy_status'],'none')
        self.assertEqual(by_id[str(cat_folder.pk)]['library'],'skills')
        self.assertEqual(payload['summary']['direct_count'],1)
        self.assertEqual(payload['summary']['inherited_count'],1)
        self.assertEqual(payload['summary']['effective_count'],2)
        lib_ids=[item['id'] for item in payload['libraries']]
        self.assertIn('learning',lib_ids)
        self.assertIn('skills',lib_ids)
        # Ensure ordinary non-invoice folder listing omits invoice_policy while enabled folder exposes it.
        listing_none=self.client.get('/api/learning/',{'parent':str(extra.pk)}).json()
        self.assertIsNone(listing_none['invoice_policy'])
        listing_on=self.client.get('/api/learning/',{'parent':str(self.child.pk)}).json()
        self.assertIsNotNone(listing_on['invoice_policy'])
        self.assertTrue(listing_on['invoice_policy']['verify'])

    def test_r9_apply_rules_batch_unique_invoice_naming_and_export_types(self):
        rule_a=FolderRule.objects.create(
            name='发票号命名',separator='—',allowed_extensions=['pdf'],
            fields=[{'key':'f1','label':'发票号','field_type':'text','required':True,'placeholder':''}],
        )
        rule_b=FolderRule.objects.create(
            name='四字段命名',separator='—',allowed_extensions=['pdf'],
            fields=[
                {'key':'f1','label':'姓名','field_type':'text','required':True,'placeholder':''},
                {'key':'f2','label':'发票号','field_type':'text','required':True,'placeholder':''},
                {'key':'f3','label':'开票日期','field_type':'text','required':True,'placeholder':''},
                {'key':'f4','label':'价税合计','field_type':'text','required':True,'placeholder':''},
            ],
        )
        other=self.folder('B')
        unruled=self.folder('无规则夹')
        self.parent.rule_mode='custom';self.parent.folder_rule=rule_a;self.parent.save()
        other.rule_mode='custom';other.folder_rule=rule_b;other.save()
        self.client.force_login(self.admin)
        # Verify policy returns auto_mapping accurately for 4-field rule
        pol_b=self.client.post('/api/invoices/policy/',{'folder':str(other.pk)},content_type='application/json').json()
        self.assertEqual(pol_b['auto_mapping'],{'f1':'common','f2':'number','f3':'date','f4':'total'})
        # Batch apply to parent + other while excluding leaf -> auto-enables ocr even if ocr/verify omitted
        res=self.client.post('/api/invoices/apply_rules/',{
            'apply_ids':[str(self.parent.pk),str(other.pk)],
            'disable_ids':[str(self.leaf.pk)],
            'clear_ids':[],
            'options':{'ocr':False,'verify':False,'cloud':True,'manual':False,'mode':'strict'},
            'mapping':{'f1':'buyer'},
            'source_rule_id':str(rule_b.pk),
            'publication':'direct',
        },content_type='application/json')
        self.assertEqual(res.status_code,200,res.content)
        by_id={r['id']:r for r in res.json()['folders']}
        self.assertEqual(by_id[str(self.parent.pk)]['policy_status'],'direct')
        self.assertEqual(by_id[str(self.child.pk)]['policy_status'],'inherited')
        self.assertEqual(by_id[str(self.leaf.pk)]['policy_status'],'disabled')
        self.assertEqual(by_id[str(other.pk)]['policy_status'],'direct')
        # Same-rule folder (other) received mapping override; different-rule folder (parent) kept clean default
        self.assertEqual(policy.option(other)['mapping'],{'f1':'buyer'})
        self.assertEqual(policy.option(self.parent)['mapping'],{})
        # Unchecking unruled folder rejected if tried in apply_ids
        bad=self.client.post('/api/invoices/apply_rules/',{
            'apply_ids':[str(unruled.pk)],'disable_ids':[],'clear_ids':[],'options':{'ocr':True}
        },content_type='application/json')
        self.assertEqual(bad.status_code,400)
        # Uncheck other via clear_ids -> removes invoice rule cleanly while keeping parent active
        res2=self.client.post('/api/invoices/apply_rules/',{
            'apply_ids':[str(self.parent.pk)],'disable_ids':[],'clear_ids':[str(other.pk)],
            'options':{'ocr':True,'cloud':False,'verify':False,'manual':True},
        },content_type='application/json')
        self.assertEqual(res2.status_code,200,res2.content)
        by_id2={r['id']:r for r in res2.json()['folders']}
        self.assertEqual(by_id2[str(other.pk)]['policy_status'],'none')
        self.assertIsNone(self.client.get('/api/learning/',{'parent':str(other.pk)}).json()['invoice_policy'])
        # Unique single-field 发票号 invoices -> pure clean filenames with NO timestamp suffix, and Chinese 票种 export
        self.parent=LearningItem.objects.select_related('invoice_config','folder_rule').get(pk=self.parent.pk)
        opts=policy.option(self.parent)
        type_cases=[
            ('26347000000310457501','elec_invoice_normal','数电普通发票'),
            ('26347000000310457502','elec_invoice_special','数电专用发票'),
            ('12345678','elec_normal','增值税电子普通发票'),
        ]
        for num_str,code_type,_ in type_cases:
            raw=f'%PDF-1.4\n%%{num_str}\n'.encode()
            d=InvoiceDocument.objects.create(folder=self.parent,owner=self.user,stage='draft',original='raw.pdf',
                digest=hashlib.sha256(raw).hexdigest(),schema=rule_a.fields,
                options=dict(opts,rule=jobs.rule_token(rule_a)))
            policy.original(d).write_bytes(raw)
            fields=dict(number=num_str,total='70.20',buyer='购方',seller='销方',type=code_type,date='20261224',
                        code='034002300111' if len(num_str)==8 else '',check='123456' if len(num_str)==8 else '')
            page=dict(kind='invoice',data=fields,values={})
            InvoiceRecord.objects.create(document=d,page=1,initial=page)
            jobs.submit(self.user,d.pk,[page])
            d.refresh_from_db()
            self.assertEqual(d.filename,f'{num_str}.pdf')
        # Export in tree mode (flat=False) -> verify Chinese 票种 & centered headers/data
        summary,_=export.collect(self.admin,{'ids':[str(self.parent.pk)],'flat':False})
        dest=self.root/'tree_types.xlsx'
        export.generate(self.admin,{'ids':[str(self.parent.pk)],'flat':False,'stamp':summary['stamp']},dest)
        book=load_workbook(dest)
        ws=book[book.sheetnames[0]]
        all_vals=[v for row in ws.iter_rows(values_only=True) for v in row if v is not None]
        for _,raw_code,zh_label in type_cases:
            self.assertIn(zh_label,all_vals)
            self.assertNotIn(raw_code,all_vals)
        # Removing FolderRule from parent hides frontend invoice_policy while keeping historical records queryable
        self.parent.rule_mode='none';self.parent.folder_rule=None;self.parent.save()
        self.assertIsNone(self.client.get('/api/learning/',{'parent':str(self.parent.pk)}).json()['invoice_policy'])
        listed=self.client.post('/api/invoices/list/',{'folder':str(self.parent.pk)},content_type='application/json').json()
        self.assertEqual(listed['stats']['total'],3)
        book.close()

    def test_r10_attachment_ocr_custom_field_match_ambiguity_and_ledger(self):
        from . import folder_rules
        # 1. Verify parse_attachment extracts totals & keywords from Didi itinerary style text
        didi_txt='滴滴出行 行程报销单\n申请日期：2026-12-24\n行程人：向宇\n1 专车 42.20元\n2 快车 112.50元\n共 2 笔行程，合计 154.70 元\n'
        parsed=ocr.parse_attachment(didi_txt,keywords=['行程人'])
        self.assertEqual(parsed['amount'],'154.70')
        self.assertEqual(parsed['date'],'20261224')
        self.assertEqual(parsed['seller'],'滴滴出行')
        self.assertEqual(parsed['custom'].get('行程人'),'向宇')

        rule=FolderRule.objects.create(
            name='报销命名规则',separator='—',allowed_extensions=[],
            fields=[
                {'key':'f1','label':'姓名','field_type':'text','required':True,'placeholder':''},
                {'key':'f2','label':'发票号','field_type':'text','required':True,'placeholder':''},
                {'key':'f3','label':'开票日期','field_type':'text','required':True,'placeholder':''},
                {'key':'f4','label':'价税合计','field_type':'text','required':True,'placeholder':''},
            ],
        )
        self.parent.rule_mode='custom';self.parent.folder_rule=rule;self.parent.save()
        policy.update_config(self.admin,self.parent,{'options':{'ocr':True,'verify':False},'publication':'direct'})
        self.parent=LearningItem.objects.select_related('invoice_config','folder_rule').get(pk=self.parent.pk)
        opts=policy.option(self.parent)

        def seed_invoice(num_str,total_str,seller='合肥滴滴科技有限公司'):
            raw=f'%PDF-1.4\n%%{num_str}\n'.encode()
            d=InvoiceDocument.objects.create(
                folder=self.parent,owner=self.admin,stage='draft',original=f'{num_str}.pdf',
                digest=hashlib.sha256(raw).hexdigest(),schema=rule.fields,
                options=dict(opts,rule=jobs.rule_token(rule)),
            )
            policy.original(d).write_bytes(raw)
            page=dict(
                kind='invoice',
                data=dict(number=num_str,total=total_str,buyer='容诚会计师事务所',seller=seller,
                          type='elec_invoice_normal',date='20261224'),
                values={'f1':'向宇'},
            )
            InvoiceRecord.objects.create(document=d,page=1,initial=page)
            jobs.submit(self.admin,d.pk,[page])
            return d.pages.get()

        inv1=seed_invoice('26347000000309816944','154.70','合肥滴滴科技有限公司')
        inv2=seed_invoice('26347000000310457506','70.20','合肥滴滴科技有限公司')

        self.client.force_login(self.admin)
        # 2. Unique match by amount -> 154.70 matches inv1 -> submit with tag '行程单' -> zero double-count
        fake_scan={'extracted':{'amount':'154.70','amounts':['154.70'],'date':'20261224','dates':['20261224'],'number':'','seller':'滴滴出行','buyer':'','tax_id':'','tax_ids':[],'custom':{}},'text_preview':didi_txt,'cloud_used':False,'message':''}
        with patch.object(ocr,'scan_attachment',return_value=fake_scan):
            s_res=self.client.post('/api/invoices/attachment_scan/',{
                'folder':str(self.parent.pk),
                'file':SimpleUploadedFile('1、滴滴出行行程报销单.pdf',b'%PDF-1.4\n%%att1\n'),
                'match_fields':'["amount"]',
                'keywords':'[]',
            })
        self.assertEqual(s_res.status_code,200,s_res.content)
        sp=s_res.json()
        self.assertEqual(sp['match_status'],'unique')
        self.assertEqual(sp['matched_ids'],[f'rec:{inv1.pk}'])
        sub_res=self.client.post('/api/invoices/attachment_submit/',{
            'doc':sp['doc'],
            'matched_invoice_id':sp['matched_ids'][0],
            'values':{'f1':'向宇','f2':'26347000000309816944','f3':'20261224','f4':'154.70'},
            'tag':'行程单',
            'extracted':sp['extracted'],
        },content_type='application/json')
        self.assertEqual(sub_res.status_code,200,sub_res.content)
        final_name=sub_res.json()['filename']
        self.assertEqual(final_name,'向宇—26347000000309816944—20261224—154.70—行程单.pdf')
        # Attachment filename passes rule validation when allow_attachment_tag=True (and rejects non-attachment arbitrary extra segments)
        folder_rules.validate_filename_against_rule(rule,final_name,allow_attachment_tag=True)
        with self.assertRaises(folder_rules.ValidationError):
            folder_rules.validate_filename_against_rule(rule,final_name,allow_attachment_tag=False)
        # Historical —附件（行程单） format still passes rule validation cleanly
        folder_rules.validate_filename_against_rule(rule,'向宇—26347000000309816944—20261224—154.70—附件（行程单）.pdf')
        # Leading separator in custom tag is stripped automatically
        dedup_name=folder_rules.allocate_attachment_filename(
            rule,'test.pdf',{'f1':'向宇','f2':'26347000000309816944','f3':'20261224','f4':'154.70'},tag='—行程单'
        )
        self.assertEqual(dedup_name,'向宇—26347000000309816944—20261224—154.70—行程单.pdf')
        # Renaming a recorded attachment via learning_item preserves / validates custom tag
        att_item=LearningItem.objects.get(name=final_name)
        rn=self.client.patch(f'/api/learning/{att_item.pk}/',{'name':'向宇—26347000000309816944—20261224—154.70—滴滴行程单.pdf'},content_type='application/json')
        self.assertEqual(rn.status_code,200,rn.content)
        rn2=self.client.patch(f'/api/learning/{att_item.pk}/',{'name':final_name},content_type='application/json')
        self.assertEqual(rn2.status_code,200,rn2.content)
        # Ledger stats count invoices only (total=2) + attachments card (attachments=1); linked attachment nests under inv1
        listed=self.client.post('/api/invoices/list/',{'folder':str(self.parent.pk)},content_type='application/json').json()
        self.assertEqual(listed['stats']['total'],2)
        self.assertEqual(listed['stats']['attachments'],1)
        self.assertEqual(float(listed['stats']['amount']),224.90)
        self.assertEqual(len(listed['items']),2)
        inv1_row=next(x for x in listed['items'] if x['id']==inv1.pk)
        self.assertEqual(inv1_row['attachment_count'],1)
        self.assertEqual(len(inv1_row['attachments']),1)
        self.assertEqual(inv1_row['attachments'][0]['kind'],'attachment')
        self.assertIn('26347000000309816944',inv1_row['attachments'][0]['reason'])
        self.assertIsNone(inv1_row['attachments'][0]['effective'])
        # Searching an attachment tag/filename pulls in its parent invoice with auto_expand=True
        searched=self.client.post('/api/invoices/list/',{'folder':str(self.parent.pk),'q':'行程单'},content_type='application/json').json()
        self.assertEqual([x['id'] for x in searched['items']],[inv1.pk])
        self.assertTrue(searched['items'][0]['auto_expand'])
        self.assertEqual(searched['stats']['attachments'],1)
        # Export Excel does not double-count attachment amount either
        summary,_=export.collect(self.admin,{'ids':[str(self.parent.pk)],'flat':True})
        dest=self.root/'att_export.xlsx'
        export.generate(self.admin,{'ids':[str(self.parent.pk)],'flat':True,'stamp':summary['stamp']},dest)
        wb=load_workbook(dest)
        ws=wb.active
        self.assertEqual(ws['G1'].value,'=SUBTOTAL(9,G3:G1048576)')
        self.assertAlmostEqual(sum(c.value or 0 for c in ws['G'][2:]),224.90)
        att_row=next(c.row for c in ws['P'] if c.value=='关联附件')
        self.assertEqual(ws.cell(att_row-1,5).value,'26347000000309816944')
        self.assertIsNone(ws.cell(att_row,7).value)
        self.assertIsNone(ws.cell(att_row,8).value)
        self.assertEqual(ws.cell(att_row,18).value,154.70)
        wb.close()

        # 3. Ambiguous match: add another 154.70 invoice -> amount-only returns ambiguous (2 candidates); amount+seller narrows to unique
        inv3=seed_invoice('26347000000309819999','154.70','高德出行有限公司')
        with patch.object(ocr,'scan_attachment',return_value=fake_scan):
            a_res=self.client.post('/api/invoices/attachment_scan/',{
                'folder':str(self.parent.pk),
                'file':SimpleUploadedFile('冲突行程单.pdf',b'%PDF-1.4\n%%att2\n'),
                'match_fields':'["amount"]',
            })
        ap=a_res.json()
        self.assertEqual(ap['match_status'],'ambiguous')
        self.assertEqual(set(ap['matched_ids']),{f'rec:{inv1.pk}',f'rec:{inv3.pk}'})
        with patch.object(ocr,'scan_attachment',return_value=fake_scan):
            narrow=self.client.post('/api/invoices/attachment_scan/',{
                'folder':str(self.parent.pk),
                'file':SimpleUploadedFile('精准行程单.pdf',b'%PDF-1.4\n%%att3\n'),
                'match_fields':'["amount","seller"]',
            }).json()
        self.assertEqual(narrow['match_status'],'unique')
        self.assertEqual(narrow['matched_ids'],[f'rec:{inv1.pk}'])

        # 4. Zero match -> match_status='none', still submittable as standalone attachment
        zero_scan={'extracted':{'amount':'999.00','amounts':['999.00'],'date':'','dates':[],'number':'','seller':'','buyer':'','tax_id':'','tax_ids':[],'custom':{}},'text_preview':'','cloud_used':False,'message':''}
        with patch.object(ocr,'scan_attachment',return_value=zero_scan):
            z_res=self.client.post('/api/invoices/attachment_scan/',{
                'folder':str(self.parent.pk),
                'file':SimpleUploadedFile('未匹配水单.pdf',b'%PDF-1.4\n%%att4\n'),
                'match_fields':'["amount"]',
            }).json()
        self.assertEqual(z_res['match_status'],'none')
        self.assertEqual(z_res['matched_ids'],[])
        z_sub=self.client.post('/api/invoices/attachment_submit/',{
            'doc':z_res['doc'],'matched_invoice_id':'',
            'values':{'f1':'向宇','f2':'无','f3':'20261224','f4':'999.00'},
            'tag':'','extracted':z_res['extracted'],
        },content_type='application/json')
        self.assertEqual(z_sub.status_code,200,z_sub.content)
        self.assertEqual(z_sub.json()['filename'],'向宇—无—20261224—999.00—行程单.pdf')
        # Standalone attachment appears as top-level row; stats total stays 3 invoices, attachments=2
        after_standalone=self.client.post('/api/invoices/list/',{'folder':str(self.parent.pk)},content_type='application/json').json()
        self.assertEqual(after_standalone['stats']['total'],3)
        self.assertEqual(after_standalone['stats']['attachments'],2)
        self.assertEqual(len([x for x in after_standalone['items'] if x['kind']=='attachment']),1)
        # 5. Cascade delete: deleting inv1 trashes BOTH inv1 and its linked attachment (while keeping inv2, inv3 & standalone attachment)
        del_res=self.client.post('/api/invoices/delete/',{'id':inv1.pk},content_type='application/json')
        self.assertEqual(del_res.status_code,200,del_res.content)
        self.assertEqual(del_res.json()['attachments_removed'],1)
        self.assertIsNotNone(LearningItem.objects.get(pk=att_item.pk).trashed_at)
        after_del=self.client.post('/api/invoices/list/',{'folder':str(self.parent.pk)},content_type='application/json').json()
        self.assertEqual(after_del['stats']['total'],2)
        self.assertEqual(after_del['stats']['attachments'],1)
        self.assertNotIn(inv1.pk,[x['id'] for x in after_del['items']])


class AttachmentOcrRescanTests(SimpleTestCase):
    """Pure unit tests for attachment multi-PSM local rescan and empty-field messaging."""

    def setUp(self):
        tmp=TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root=Path(tmp.name)
        self.jpg=self.root/'pay.jpg'
        self.jpg.write_bytes(b'\xff\xd8\xff\xe0fake-jpeg-for-mocked-ocr')
        self.png=self.root/'page-1.png'
        self.png.write_bytes(b'\x89PNG\r\n\x1a\nfake-png')

    def run_rescan(self, script, *, opts=None, match_fields=None, keywords=None):
        calls=[]
        def fake_tess(image, psm='6'):
            calls.append(str(psm))
            val=script[psm]
            return val if isinstance(val, tuple) else (val, 'ok')
        with patch.object(ocr,'_run_tesseract',side_effect=fake_tess):
            res=ocr.scan_attachment(self.jpg,None,opts or {'cloud':False},match_fields=match_fields,keywords=keywords)
        return res, calls

    def test_psm6_drops_big_amount_then_psm11_recovers_and_saves_cloud_quota(self):
        script={
            '6':('青年公社天津万象城店\n当前状态 支付成功\n交易单号 4200003274\n', 'ok'),
            '11':('青年公社天津万象城店\n-840.00\n支付时间 2026年12月27日\n', 'ok'),
        }
        with patch.object(ocr,'option',return_value={'cloud':True}), patch.object(ocr,'call') as cloud_call:
            res, calls = self.run_rescan(script, opts={'cloud':True}, match_fields=['amount'])
            cloud_call.assert_not_called()
        self.assertEqual(calls, ['6', '11'])
        self.assertEqual(res['extracted']['amount'], '840.00')
        self.assertIn('840.00', res['extracted']['amounts'])
        self.assertEqual(res['message'], '')
        self.assertFalse(res['cloud_used'])
        self.assertIn('840.00', res['text_preview'])

    def test_psm11_only_runs_when_requested_fields_or_keywords_missing(self):
        res, calls = self.run_rescan({'6':'合计 154.70元\n日期 2026-12-24\n', '11':'unused'})
        self.assertEqual(calls, ['6'])
        self.assertEqual(res['extracted']['amount'], '154.70')
        self.assertEqual(res['message'], '')

        res2, calls2 = self.run_rescan(
            {'6':'合计 154.70元\n', '11':'交易日期 2026年12月27日\n99.00'},
            match_fields=['amount','date'],
        )
        self.assertEqual(calls2, ['6', '11'])
        self.assertEqual(res2['extracted']['amount'], '154.70', 'psm11 must not overwrite already-found amount')
        self.assertEqual(res2['extracted']['date'], '20261227')
        self.assertEqual(res2['message'], '')

    def test_local_engine_missing_or_timeout_messages_not_silent(self):
        res, _ = self.run_rescan({'6':('', 'error'), '11':('', 'error')})
        self.assertEqual(res['extracted']['amount'], '')
        self.assertIn('异常或超时', res['message'])
        self.assertIn('未识别到金额', res['message'])
        self.assertIn('按当前值重新匹配', res['message'])

        res2, _ = self.run_rescan({'6':('', 'missing'), '11':('', 'missing')})
        self.assertIn('Tesseract', res2['message'])
        self.assertIn('未安装或不可用', res2['message'])
        self.assertNotEqual(res2['message'], '')

        import subprocess as sp
        with patch('subprocess.run', side_effect=FileNotFoundError()):
            _, st = ocr._run_tesseract(self.jpg, psm='6')
            self.assertEqual(st, 'missing')
        with patch('subprocess.run', side_effect=sp.TimeoutExpired(cmd='tesseract', timeout=35)):
            _, st2 = ocr._run_tesseract(self.jpg, psm='6')
            self.assertEqual(st2, 'error')
        with patch('subprocess.run', return_value=type('R', (), {'returncode':1, 'stdout':b'partial'})()):
            txt3, st3 = ocr._run_tesseract(self.jpg, psm='6')
            self.assertEqual((txt3, st3), ('partial', 'error'))

    def test_nonempty_text_without_amount_gives_clear_hint(self):
        body='当前状态 支付成功\n支付时间 2026年12月27日 20:36:35\n'
        res, _ = self.run_rescan({'6':body, '11':body}, match_fields=['amount'])
        self.assertEqual(res['extracted']['amount'], '')
        self.assertTrue(res['message'].startswith('未识别到金额'), res['message'])
        self.assertNotIn('异常或超时', res['message'])
        self.assertIn('按当前值重新匹配', res['message'])

    def test_cloud_fallback_after_local_rescan_and_error_message(self):
        body={'6':'青年公社\n', '11':'支付成功\n'}
        with patch.object(ocr,'option',return_value={'cloud':True}), \
             patch.object(ocr,'active_ocr_engine',return_value='vat_invoice'), \
             patch.object(ocr,'call',return_value=[{'words':'-840.00'}]) as cloud_call:
            res, calls = self.run_rescan(body, opts={'cloud':True}, match_fields=['amount'])
            self.assertEqual(calls, ['6', '11'], 'local psm11 must run before cloud fallback')
            cloud_call.assert_called_once()
            self.assertEqual(cloud_call.call_args.kwargs['api_name'], 'general_basic')
        self.assertEqual(res['extracted']['amount'], '840.00')
        self.assertTrue(res['cloud_used'])
        self.assertEqual(res['message'], '')

        with patch.object(ocr,'option',return_value={'cloud':True}), \
             patch.object(ocr,'active_ocr_engine',return_value='general_basic'), \
             patch.object(ocr,'call',side_effect=ocr.Unavailable('服务端尚未配置百度接口凭证')):
            res2, _ = self.run_rescan(body, opts={'cloud':True}, match_fields=['amount'])
        self.assertEqual(res2['extracted']['amount'], '')
        self.assertIn('尚未配置百度接口凭证', res2['message'])

    def test_textless_pdf_rescan_uses_cached_render(self):
        pdf=self.root/'scan.pdf'
        pdf.write_bytes(b'%PDF-1.4\n')
        def fake_proc(args):
            return 'Pages: 1\n' if args[0]=='pdfinfo' else ''
        calls=[]
        def fake_tess(image, psm='6'):
            calls.append(psm)
            return ('', 'ok') if psm=='6' else ('实付金额：¥840.00\n', 'ok')
        with patch.object(ocr,'proc',side_effect=fake_proc), \
             patch.object(ocr,'_pdf_info',return_value={'text':''}), \
             patch.object(ocr,'render',return_value=self.png) as render_mock, \
             patch.object(ocr,'_run_tesseract',side_effect=fake_tess):
            res=ocr.scan_attachment(pdf,None,{'cloud':False},match_fields=['amount'])
        self.assertEqual(calls, ['6', '11'])
        self.assertEqual(render_mock.call_count, 1, 'pdf pages must be rendered once and reused for psm11')
        self.assertEqual(res['extracted']['amount'], '840.00')
        self.assertEqual(res['message'], '')
