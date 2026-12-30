"""Synthetic invoice fixtures only. Never store a user's PDF in the repository."""
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import patch

from django.core.exceptions import ValidationError
from django.test import SimpleTestCase
from PIL import Image, ImageDraw

from . import invoice_ocr as ocr


SAMPLE = """电子发票
发票号码:12345678901234567890
出行日期:2026-01-01
开票日期:2026年01月02日
名称:示例甲公司|名称:示例乙公司
识别号:12345678901234567A|识别号:12345678901234567B
¥10.00|¥1.00
价税合计(大写)|(小写)¥11.00"""


class InvoicePdfTests(SimpleTestCase):
    def setUp(self):
        tmp=TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmp=Path(tmp.name)
        self.path=self.tmp/'test.pdf'
        self.doc=SimpleNamespace(options={'verify':False,'cloud':True},folder=None)
        self.info=dict(text=SAMPLE,regions=[[(.1,.1,.4,.2)]*5,[(.5,.5,.8,.6)]*5])
        self.calls=[]
        self.fail=False
        self.layer=''
        for target,kw in [('original',dict(return_value=self.path)),('option',dict(return_value={'cloud':True})),
                          ('_pdf_info',dict(return_value=self.info)),('proc',dict(side_effect=self.proc))]:
            mock=patch.object(ocr,target,**kw)
            mock.start()
            self.addCleanup(mock.stop)

    def proc(self,args):
        if args[0]=='pdftotext':
            return self.layer
        if args[0]=='tesseract':
            return ''
        primary=args[0]=='pdftoppm'
        self.calls.append('poppler' if primary else 'pdfium')
        im=Image.new('RGB',(200,200),'white')
        draw=ImageDraw.Draw(im)
        draw.line((0,100,200,100),fill='#d00000',width=3)
        draw.text((21,21),'1234567890',fill='black')
        if not primary and not self.fail:
            draw.text((101,101),'11.00',fill='black')
        im.save(args[-1]+('.png' if primary else ''))
        return ''

    def test_native_and_retry(self):
        self.layer='发票号码:'
        with patch.object(ocr,'call') as cloud:
            result=ocr.scan(self.doc,1)
            cloud.assert_not_called()
        self.assertEqual(self.calls,['poppler','pdfium'])
        self.assertEqual(result['kind'],'invoice')
        fields=result['data']
        self.assertTrue(ocr.complete(fields))
        self.assertEqual([fields[k] for k in ('buyer','seller','date','net','tax','total')],
                         ['示例甲公司','示例乙公司','20260102','10.00','1.00','11.00'])

    def test_incomplete_never_sent(self):
        self.fail=True
        self.info['text']='发票号码:'
        with patch.object(ocr,'call') as cloud,self.assertRaisesMessage(ValidationError,'关键字段缺失'):
            ocr.scan(self.doc,1)
        cloud.assert_not_called()

    def test_split_preserved(self):
        self.layer=SAMPLE+'\n发票号码:12345678901234567899'
        self.assertEqual(ocr.scan(self.doc,1)['kind'],'split')
        self.assertFalse(self.calls)

    def test_visual_verification_stays_independent(self):
        self.doc.options['verify']=True
        self.assertEqual(ocr.scan(self.doc,1)['kind'],'unknown')
        self.assertEqual(self.calls,['poppler','pdfium'])

    def test_scan_only_and_page_isolation(self):
        self.info.update(text='',regions=[])
        first=ocr.render(self.path,1,self.tmp)
        self.assertEqual(first,ocr.render(self.path,1,self.tmp))
        self.assertNotEqual(first,ocr.render(self.path,2,self.tmp))
        self.assertEqual(self.calls,['poppler','poppler'])

    def test_blank_or_corrupt_png(self):
        path=self.tmp/'blank.png'
        Image.new('RGB',(120,120),'white').save(path)
        self.assertFalse(ocr._visible(path,[]))
        path.write_bytes(b'broken')
        self.assertFalse(ocr._visible(path,[]))

    def test_native_conflict_not_combined(self):
        self.assertNotIn('buyer',ocr._merge_native({'number':'1'},{'number':'2','buyer':'A'}))
