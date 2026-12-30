"""Synthetic in-memory workflow attachments, independent of credentials and network."""
from io import BytesIO
from pathlib import Path
import subprocess
from unittest import TestCase, skipUnless
from unittest.mock import patch
from zipfile import ZIP_DEFLATED, ZipFile

from django.core.exceptions import ValidationError
from django.core.files.uploadedfile import SimpleUploadedFile

from . import project_files as files


def _extract(name, data):
    return files.extract_document(SimpleUploadedFile(name, data))


def _archive(parts):
    result = BytesIO()
    with ZipFile(result, 'w', compression=ZIP_DEFLATED) as z:
        for name, content in parts.items():
            z.writestr(name, content)
    return result.getvalue()


def _document(body):
    return '<w:document xmlns:w="%s"><w:body>%s</w:body></w:document>' % (files._W[1:-1], body)


def _one_page_pdf(content):
    # A minimal PDF with standard Helvetica. Do not depend on a workstation's fonts.
    objects = [
        b'<< /Type /Catalog /Pages 2 0 R >>',
        b'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
        b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 250 200] '
        b'/Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>',
        b'<< /Length %d >>\nstream\n' % len(content) + content + b'\nendstream',
        b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
    ]
    data = b'%PDF-1.4\n'
    offsets = []
    for index, obj in enumerate(objects, 1):
        offsets.append(len(data))
        data += b'%d 0 obj\n' % index + obj + b'\nendobj\n'
    start = len(data)
    data += b'xref\n0 6\n0000000000 65535 f \n'
    data += b''.join(b'%010d 00000 n \n' % off for off in offsets)
    return data + b'trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF' % start


class ProjectFileTests(TestCase):
    def test_text_encodings_size_and_limit(self):
        for ext, text, encoding in [('md', '# 说明\n正文', 'utf-8-sig'), ('CSV', '甲,乙\n甲,12', 'gb18030'),
                                    ('txt', '文字', 'utf-16'), ('json', '{"金额":20}', 'utf-8')]:
            data = text.encode(encoding)
            name = '材料.' + ext
            self.assertEqual(_extract(name, data), {'name': name, 'text': text, 'size': len(data)})
        self.assertEqual(len(_extract('a.txt', b'a' * 30000)['text']), 30000)
        with self.assertRaisesRegex(ValidationError, '30000'):
            _extract('b.txt', b'a' * 30001)
        raw = b'x' * (files.MAX_BYTES + 1)
        file = SimpleUploadedFile('limit.txt', raw)
        with self.assertRaisesRegex(ValidationError, '5 MiB'):
            files.extract_document(file)
        file.size = 1
        with self.assertRaisesRegex(ValidationError, '5 MiB'):
            files.extract_document(file)

    def test_rejects_binary_unknown_empty_and_corrupt(self):
        for name, raw in [('a.txt', b'\0data'), ('b.md', b' \n\t'), ('c.xlsm', b'payload'),
                          ('bad.json', b'{oops'), ('d.xlsx', b'non-zip'), ('e.pdf', b'not PDF')]:
            with self.subTest(name=name), self.assertRaises(ValidationError):
                _extract(name, raw)

    def test_docx_ignores_hidden_deleted_fields_and_unlinked_parts(self):
        doc = _document('<w:p><w:r><w:t>一</w:t><w:tab/><w:t>二</w:t></w:r>'
                        '<w:r><w:rPr><w:vanish/></w:rPr><w:t>隐藏</w:t></w:r>'
                        '<w:r><w:instrText>外部链接</w:instrText></w:r></w:p>'
                        '<w:del><w:p><w:r><w:t>删除</w:t></w:r></w:p></w:del>'
                        '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>三</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')
        data = _archive({'word/document.xml': doc, 'word/comments.xml': '批注', 'docProps/core.xml': '作者'})
        self.assertEqual(_extract('文档.docx', data)['text'], '一\t二\n三')

    def test_rejects_untrusted_xml_and_oversized_packages(self):
        doc = _document('<w:p><w:r><w:t>可见</w:t></w:r></w:p>')
        for parts in [{'word/document.xml': '<!DOCTYPE doc>' + doc},
                      {'word/document.xml': _document('<x>' * 75 + '</x>' * 75)},
                      {'word/document.xml': doc, 'word/vbaProject.bin': b'ignored'},
                      {'word/document.xml': doc, '../part': b'x'},
                      {'word/document.xml': doc, **{str(i): b'' for i in range(512)}}]:
            with self.assertRaises(ValidationError):
                _extract('拒绝.docx', _archive(parts))
        long_doc = doc.replace('可见', '中' * 30001)
        with self.assertRaisesRegex(ValidationError, '30000'):
            _extract('过长.docx', _archive({'word/document.xml': long_doc}))

    def test_xlsx_skips_hidden_data_and_never_evaluates_formulas(self):
        from openpyxl import Workbook
        book = Workbook()
        sheet = book.active
        sheet.title = '报表'
        sheet.append(['金额', '隐藏列', 123, '=SUM(C1)', '隐藏值'])
        sheet.append(['隐藏行'])
        sheet.row_dimensions[2].hidden = True
        sheet.column_dimensions['B'].hidden = True
        sheet['E1'].number_format = ';;;'
        secret = book.create_sheet('隐藏表')
        secret.sheet_state = 'veryHidden'
        secret.append(['隐藏内容'])
        stream = BytesIO()
        book.save(stream)
        book.close()
        self.assertEqual(_extract('表格.xlsx', stream.getvalue())['text'], '报表\n金额\t123')

    def test_shared_strings_are_bounded_and_external_relationships_never_resolve(self):
        x, r, rel = (s[1:-1] for s in (files._X, files._R, files._REL))
        parts = {'xl/workbook.xml': f'<workbook xmlns="{x}" xmlns:r="{r}"><sheets>'
                 '<sheet name="表" r:id="a"/></sheets></workbook>',
                 'xl/_rels/workbook.xml.rels': f'<Relationships xmlns="{rel}">'
                 '<Relationship Id="a" Target="worksheets/sheet1.xml"/></Relationships>',
                 'xl/sharedStrings.xml': f'<sst xmlns="{x}"><si><t>项</t></si><si><t>unused</t></si></sst>',
                 'xl/worksheets/sheet1.xml': f'<worksheet xmlns="{x}"><sheetData><row>'
                 '<c t="s"><v>0</v></c><c t="s"><v>0</v></c><c><f>SUM(A1)</f><v>5</v></c>'
                 '</row></sheetData></worksheet>'}
        self.assertEqual(_extract('a.xlsx', _archive(parts))['text'], '表\n项\t项\t5')
        parts['xl/sharedStrings.xml'] = parts['xl/sharedStrings.xml'].replace('项', '项' * 16000)
        with self.assertRaisesRegex(ValidationError, '30000'):
            _extract('b.xlsx', _archive(parts))
        parts['xl/_rels/workbook.xml.rels'] = (f'<Relationships xmlns="{rel}">'
            '<Relationship Id="a" TargetMode="External" Target="https://example.invalid/x"/></Relationships>')
        with self.assertRaisesRegex(ValidationError, '损坏'):
            _extract('c.xlsx', _archive(parts))

    def test_pptx_follows_visible_slide_order_and_omits_notes(self):
        p, a, r, rel = (s[1:-1] for s in (files._P, files._A, files._R, files._REL))
        parts = {'ppt/presentation.xml': f'<p:presentation xmlns:p="{p}" xmlns:r="{r}"><p:sldIdLst>'
                 '<p:sldId r:id="2"/><p:sldId r:id="3"/><p:sldId r:id="1"/></p:sldIdLst></p:presentation>',
                 'ppt/_rels/presentation.xml.rels': f'<Relationships xmlns="{rel}">' + ''.join(
                     f'<Relationship Id="{i}" Target="slides/slide{i}.xml"/>' for i in range(1, 4)) + '</Relationships>',
                 'ppt/notesSlides/notesSlide1.xml': '备注'}
        for i in (1, 2, 3):
            parts[f'ppt/slides/slide{i}.xml'] = (
                f'<p:sld xmlns:p="{p}" xmlns:a="{a}" show="{int(i != 3)}"><p:cSld><p:spTree>'
                f'<p:sp><p:txBody><a:p><a:r><a:t>第{i}页</a:t></a:r></a:p></p:txBody></p:sp>'
                '<p:sp><p:nvSpPr><p:cNvPr hidden="1"/></p:nvSpPr>'
                '<a:p><a:r><a:t>隐藏</a:t></a:r></a:p></p:sp></p:spTree></p:cSld></p:sld>')
        self.assertEqual(_extract('演示.pptx', _archive(parts))['text'], '第2页\n第1页')

    def test_pdf_omits_invisible_and_off_page_text(self):
        data = _one_page_pdf(b'BT /F1 12 Tf 25 120 Td (Report) Tj 3 Tr 0 -20 Td (Private) Tj '
                             b'0 Tr 0 -800 Td (Outside) Tj ET')
        self.assertEqual(_extract('text.pdf', data)['text'], 'Report')
        with self.assertRaisesRegex(ValidationError, '文字'):
            _extract('empty.pdf', _one_page_pdf(b'q Q'))

    def test_worker_failure_never_includes_upload_or_host_details(self):
        with patch.object(files.subprocess, 'run', side_effect=subprocess.TimeoutExpired('path', 8)):
            with self.assertRaisesRegex(ValidationError, '拆分'):
                _extract('private.pdf', b'%PDF-')
        mock = subprocess.CompletedProcess([], 0, stdout=b'{"error":"component"}')
        with patch.object(files.subprocess, 'run', return_value=mock) as start:
            with self.assertRaisesRegex(ValidationError, '暂不支持'):
                _extract('private.docx', b'binary')
            self.assertNotIn('private.docx', start.call_args.args[0])
            self.assertNotIn('XYCABIN_SECRET_KEY', start.call_args.kwargs['env'])


class DeliveryFormatTests(TestCase):
    def generate(self, kind, raw=b'', **options):
        return files.process(raw, kind, {'action': 'render', **options})

    def test_structured_text_create_and_edit(self):
        for kind, source in [('csv', 'A,B\n一,二'), ('md', '# 项目一'), ('txt', '一'), ('json', '{"项目":"一"}')]:
            with self.subTest(kind=kind):
                initial = self.generate(kind, content=source)
                result = self.generate(kind, initial['data'], edits=[{'old': '一', 'new': '三'}])
                self.assertIn('三', result['text'])
                self.assertNotIn('三', initial['text'])
        self.assertIn("'=1+1", self.generate('csv', rows=[['=1+1']])['text'])
        with self.assertRaises(ValidationError):
            self.generate('json', content='{')

    def test_office_text_edits_and_slide_preview(self):
        for kind, spec in [('docx', {'content': '标题\n说明'}), ('pptx', {'slides': [
                {'title': '标题', 'body': '说明'}, {'title': '第二页', 'body': '结论'}]})]:
            with self.subTest(kind=kind):
                raw = self.generate(kind, **spec)['data']
                changed = self.generate(kind, raw, edits=[{'old': '说明', 'new': '已修订'}])
                self.assertIn('已修订', changed['text'])
                self.assertIn('说明', _extract('样例.'+kind, raw)['text'])
                if kind == 'pptx':
                    view = files.process(changed['data'], kind, {'action': 'preview'})
                    self.assertEqual(view['pages'], ['标题\n已修订', '第二页\n结论'])
                with self.assertRaisesRegex(ValidationError, '指定内容'):
                    self.generate(kind, raw, edits=[{'old': '未出现的段落', 'new': '目标'}])

    def test_preserve_spreadsheet_style_and_formula(self):
        from openpyxl import Workbook, load_workbook
        from openpyxl.styles import Font
        buf = BytesIO()
        book = Workbook()
        sheet = book.active
        sheet['A1'] = '初始'
        sheet['A1'].font = Font(bold=True)
        sheet['C1'] = '=SUM(B1:B3)'
        book.save(buf)
        result = self.generate('xlsx', buf.getvalue(), edits=[
            {'cell': 'A1', 'value': '修改后'}, {'cell': 'B3', 'value': '=6+6'}])
        updated = load_workbook(BytesIO(result['data'])).active
        self.assertEqual(updated['A1'].value, '修改后')
        self.assertTrue(updated['A1'].font.bold)
        self.assertEqual(updated['C1'].value, '=SUM(B1:B3)')
        self.assertEqual(updated['B3'].data_type, 's')
        with self.assertRaises(ValidationError):
            self.generate('xlsx', buf.getvalue(), edits=[{'cell': 'C1', 'value': 0}])

    def test_pdf_pages_notes_and_reflow(self):
        original = self.generate('pdf', content='第一阶段')
        two = self.generate('pdf', original['data'], append='交付验收')
        changed = self.generate('pdf', two['data'], pages=[2, 1], notes=[{'page': 1, 'text': '待确认'}])
        self.assertFalse(changed['reflow'])
        self.assertLess(changed['text'].index('验收'), changed['text'].index('阶段'))
        self.assertNotIn('验收', self.generate('pdf', two['data'], pages=[1])['text'])
        rewritten = self.generate('pdf', original['data'], content='替换后的新内容')
        self.assertTrue(rewritten['reflow'])
        self.assertEqual(rewritten['text'], '替换后的新内容')
