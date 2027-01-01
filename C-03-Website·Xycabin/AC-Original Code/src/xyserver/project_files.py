"""Bounded workflow attachments and isolated document processing. Never open an uploaded path or follow links."""
import base64
from contextlib import closing
from io import BytesIO
import json
import os
from pathlib import Path
import re
import subprocess
import sys
from threading import BoundedSemaphore
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile

DEFAULT_MIB = 5
MAX_INPUT_MIB = 20
MAX_BYTES = DEFAULT_MIB * 1024**2
OUTPUT_BYTES = 10 * 1024**2
# Saved originals stay readable when an administrator lowers the upload limit.
INPUT_CEILING = MAX_INPUT_MIB * 1024**2
MAX_CHARS = 30_000
_TEXT = {'txt', 'md', 'csv', 'json'}
_DOCUMENT = {'docx', 'xlsx', 'pptx', 'pdf'}
_SLOTS = BoundedSemaphore(2)
_ERRORS = {
    'type': '请选择 TXT、MD、CSV、JSON、DOCX、XLSX、PPTX 或文字版 PDF 文件。',
    'size': '每份附件不能超过 {mib} MiB，请先拆分文件。',
    'length': '附件文字超过 30000 个字符，请拆分后上传。',
    'empty': '没有可读取的文字。图片和扫描件请先转为文字。',
    'text': '文本编码或格式无效，请另存为 UTF-8 后上传。',
    'invalid': '附件格式不匹配、已加密或内容损坏，请检查文件后重试。',
    'complex': '附件页数、解压大小或结构超出处理上限，请拆分后上传。',
    'component': '服务器暂不支持解析此类文档，请另存为 TXT 后上传。',
    'output': '产出文件超过 10 MiB，请先拆分。',
    'edit': '没有找到指定内容或文件修改指令不完整。',
    'busy': '附件处理繁忙，请稍后再试。',
}


class _Rejected(Exception):
    pass


def _check(ok, error='invalid'):
    if not ok:
        raise _Rejected(error)


def _plain(raw, kind):
    try:
        if raw.startswith((b'\xff\xfe', b'\xfe\xff')):
            value = raw.decode('utf-16')
        else:
            try:
                value = raw.decode('utf-8-sig')
            except UnicodeDecodeError:
                value = raw.decode('gb18030')
        _check(len(value) <= MAX_CHARS, 'length')
        _check(not re.search(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]', value), 'text')
        if kind == 'json':
            json.loads(value)
        return value
    except (ValueError, RecursionError):
        raise _Rejected('text') from None


def validate_limit(value):
    from django.core.exceptions import ValidationError
    if type(value) is not int or not 1 <= value <= MAX_INPUT_MIB:
        raise ValidationError(f'请输入 1 到 {MAX_INPUT_MIB} 之间的整数，单位为 MiB。')
    return value


def extract_document(upload, *, output=False, limit_mib=DEFAULT_MIB):
    """Return the attachment's basename, visible text and actual byte count."""
    from django.core.exceptions import ValidationError
    try:
        name = getattr(upload, 'name', None)
        _check(isinstance(name, str) and 0 < len(name) <= 160 and name.isprintable()
               and not re.search(r'[\\/:*?"<>|]', name))
        kind = Path(name).suffix[1:].lower()
        _check(kind in _TEXT or kind in _DOCUMENT, 'type')
        limit = OUTPUT_BYTES if output else validate_limit(limit_mib) * 1024**2
        _check(upload.size <= limit, 'output' if output else 'size')
        upload.seek(0)
        raw = upload.read(limit + 1)
        _check(len(raw) <= limit, 'output' if output else 'size')
        _check(raw, 'empty')
        _check(len(raw) == upload.size)
        text = (_isolated(raw, kind, {'action': 'preview'})['text'] if output else
                _plain(raw, kind) if kind in _TEXT else _isolated(raw, kind))
        _check(len(text) <= MAX_CHARS, 'length')
        _check(text.strip(), 'empty')
        return {'name': name, 'size': len(raw), 'text': text}
    except _Rejected as error:
        raise ValidationError(_ERRORS[str(error)].format(mib=limit_mib)) from None
    except (AttributeError, OSError, ValueError, TypeError, subprocess.SubprocessError):
        raise ValidationError(_ERRORS['invalid']) from None


def process(raw, kind, spec):
    """Only declarative document data goes to the resource-limited child."""
    from django.core.exceptions import ValidationError
    try:
        result = _isolated(raw, kind, spec)
        if 'data' in result:
            result['data'] = base64.b64decode(result['data'], validate=True)
        return result
    except _Rejected as exc:
        raise ValidationError(_ERRORS[str(exc)].format(mib=MAX_INPUT_MIB)) from None
    except (OSError, ValueError, TypeError, subprocess.SubprocessError):
        raise ValidationError(_ERRORS['invalid']) from None


def _isolated(raw, kind, spec=None):
    # No inherited application settings or credentials. Use pipes, never temporary documents.
    if spec is not None:
        raw = json.dumps(spec).encode('ascii') + b'\n' + raw
        kind = 'document-' + kind
    _check(_SLOTS.acquire(timeout=15 if spec is not None else 0), 'busy')
    try:
        result = subprocess.run(
            [sys.executable, '-I', '-B', str(Path(__file__).resolve()), kind],
            input=raw, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, timeout=8,
            env={key: os.environ[key] for key in ('SYSTEMROOT', 'WINDIR', 'LANG') if key in os.environ},
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    except subprocess.TimeoutExpired:
        raise _Rejected('complex') from None
    finally:
        _SLOTS.release()
    _check(result.returncode == 0)
    data = json.loads(result.stdout)
    _check(isinstance(data, dict))
    if data.get('error') in _ERRORS:
        raise _Rejected(data['error'])
    _check(isinstance(data.get('text'), str))
    return data if spec is not None else data['text']


class _Output:
    """Cap the expanded result as we go, including repeated shared-string references."""
    def __init__(self):
        self.preview = []
        self.parts = []
        self.length = 0

    def add(self, value, separator='\n'):
        if value:
            part = (separator if self.parts else '') + value
            self.length += len(part)
            _check(self.length <= MAX_CHARS, 'length')
            self.parts.append(part)

    def text(self):
        return ''.join(self.parts)


_W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
_X = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
_P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
_A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
_R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
_REL = '{http://schemas.openxmlformats.org/package/2006/relationships}'
_TRUE = ('true', '1', 'on')
_FALSE = ('false', '0', 'off')


class _Package:
    def __init__(self, archive):
        self.archive = archive
        self.nodes = 0
        entries = archive.infolist()
        _check(len(entries) <= 512 and sum(i.file_size for i in entries) <= 24 * 1024**2, 'complex')
        _check(len({i.filename.casefold() for i in entries}) == len(entries))
        for i in entries:
            _check(i.compress_type in (ZIP_DEFLATED, ZIP_STORED) and not i.flag_bits & 1)
            _check(i.orig_filename == i.filename and '\\' not in i.filename and not i.filename.startswith('/')
                   and '..' not in i.filename.split('/') and not i.filename.lower().endswith('vbaproject.bin'))

    def xml(self, path, root):
        from defusedxml.ElementTree import iterparse
        info = self.archive.getinfo(path)
        _check(info.file_size <= 8 * 1024**2, 'complex')
        with self.archive.open(info) as stream:
            depth = 0
            parser = iterparse(stream, events=('start', 'end'), forbid_dtd=True,
                               forbid_entities=True, forbid_external=True)
            for event, _ in parser:
                if event == 'start':
                    depth += 1
                    self.nodes += 1
                    _check(depth <= 64 and self.nodes <= 150_000, 'complex')
                else:
                    depth -= 1
        _check(parser.root.tag == root)
        return parser.root

    def parts(self, folder, main, items, pattern):
        # Only internal worksheet/slide parts explicitly referenced in document order.
        rels = self.xml(f'{folder}/_rels/{main}.xml.rels', _REL + 'Relationships')
        links = {rel.get('Id'): rel.get('Target', '') for rel in rels.findall(_REL + 'Relationship')
                 if rel.get('TargetMode', 'Internal') == 'Internal'}
        visited = set()
        for entry in items:
            target = links[entry.attrib[_R + 'id']]
            path = target[1:] if target.startswith('/') else folder + '/' + target
            _check(re.fullmatch(pattern, path) and path not in visited)
            visited.add(path)
            yield entry, path


def _docx(package, out):
    def hidden(props):
        return props is not None and any(
            prop.tag in (_W + 'vanish', _W + 'specVanish', _W + 'webHidden')
            and prop.get(_W + 'val', '1') not in _FALSE for prop in props)

    def walk(node, line):
        if node.tag in (_W + 'del', _W + 'moveFrom', _W + 'drawing', _W + 'pict', _W + 'object'):
            return
        if node.tag == _W + 'p':
            line = _Output()
        elif node.tag == _W + 'r' and hidden(node.find(_W + 'rPr')):
            return
        elif node.tag == _W + 't':
            line.add(node.text, '')
        elif node.tag in (_W + 'br', _W + 'cr', _W + 'tab'):
            line.add('\t' if node.tag == _W + 'tab' else '\n', '')
        for child in node:
            walk(child, line)
        if node.tag == _W + 'p':
            out.add(line.text())

    doc = package.xml('word/document.xml', _W + 'document')
    walk(doc.find(_W + 'body'), None)


def _pptx(package, out):
    def walk(shape):
        if shape.tag in (_P + 'sp', _P + 'cxnSp', _P + 'grpSp', _P + 'graphicFrame'):
            props = shape.find('./*/' + _P + 'cNvPr')
            if props is not None and props.get('hidden') in _TRUE:
                return
        if shape.tag == _A + 'p':
            line = _Output()
            for run in shape:
                if run.tag == _A + 'br':
                    line.add('\n', '')
                elif run.tag in (_A + 'r', _A + 'fld') and run.find(_A + 'rPr/' + _A + 'noFill') is None:
                    line.add(run.findtext(_A + 't'), '')
            out.add(line.text())
            return
        for child in shape:
            walk(child)

    presentation = package.xml('ppt/presentation.xml', _P + 'presentation')
    slides = presentation.findall(_P + 'sldIdLst/' + _P + 'sldId')
    for _, path in package.parts('ppt', 'presentation', slides, r'ppt/slides/slide\d+\.xml'):
        slide = package.xml(path, _P + 'sld')
        if slide.get('show') not in _FALSE:
            start = len(out.parts)
            walk(slide.find(_P + 'cSld/' + _P + 'spTree'))
            out.preview.append(''.join(out.parts[start:]).strip())


def _string(node):
    # Exclude phonetic guides. Only use the rendered plain text and rich-text runs.
    return (node.findtext(_X + 't') or '') + ''.join(
        t.text or '' for t in node.findall(_X + 'r/' + _X + 't'))


def _xlsx(package, out):
    reader = getattr(out, 'capture', None)
    book = package.xml('xl/workbook.xml', _X + 'workbook')
    sheets = book.findall(_X + 'sheets/' + _X + 'sheet')
    shared = []
    if 'xl/sharedStrings.xml' in package.archive.namelist():
        shared = [_string(s) for s in package.xml('xl/sharedStrings.xml', _X + 'sst').findall(_X + 'si')]
    hidden_styles = set()
    if 'xl/styles.xml' in package.archive.namelist():
        styles = package.xml('xl/styles.xml', _X + 'styleSheet')
        hidden = {f.get('numFmtId') for f in styles.findall(_X + 'numFmts/' + _X + 'numFmt')
                  if f.get('formatCode', '').strip() == ';;;'}
        hidden_styles = {str(i) for i, fmt in enumerate(styles.findall(_X + 'cellXfs/' + _X + 'xf'))
                         if fmt.get('numFmtId') in hidden}
    for sheet, path in package.parts('xl', 'workbook', sheets, r'xl/worksheets/sheet\d+\.xml'):
        if sheet.get('state', 'visible') != 'visible':
            continue
        page = package.xml(path, _X + 'worksheet')
        hidden = bytearray(16385)
        for col in page.findall(_X + 'cols/' + _X + 'col'):
            if col.get('hidden') in _TRUE or col.get('width') == '0':
                a, b = int(col.attrib['min']), int(col.attrib['max'])
                _check(1 <= a <= b <= 16384)
                hidden[a:b+1] = b'\1' * (b-a+1)
        rows = []
        out.preview.append({'name': sheet.get('name'), 'rows': rows})
        heading = True
        for pos, row in enumerate(page.findall(_X + 'sheetData/' + _X + 'row'), 1):
            if row.get('hidden') in _TRUE or row.get('ht') == '0':
                continue
            values = []
            cells = {}
            column = 0
            line = _Output()
            for cell in row.findall(_X + 'c'):
                ref = cell.get('r')
                if ref:
                    letters = re.fullmatch(r'([A-Z]{1,3})[1-9]\d{0,6}', ref)[1]
                    column = 0
                    for letter in letters:
                        column = column * 26 + ord(letter) - 64
                else:
                    column += 1
                _check(1 <= column <= 16384)
                if hidden[column] or cell.get('s', '0') in hidden_styles:
                    continue
                # Read only literal or cached values. Never parse or evaluate <f>.
                kind = cell.get('t')
                value = cell.findtext(_X + 'v')
                if kind == 'inlineStr':
                    value = _string(cell.find(_X + 'is'))
                elif kind == 's' and value:
                    index = int(value)
                    _check(0 <= index < len(shared))
                    value = shared[index]
                elif kind == 'b' and value:
                    value = 'TRUE' if value == '1' else 'FALSE'
                if reader:
                    if value:
                        cells[column] = value
                    continue
                if column <= 100 and len(rows) < 500 and value:
                    values.extend([''] * (column - len(values)))
                    values[column - 1] = value
                line.add(value, '\t')
            if reader:
                reader(sheet.get('name'), int(row.get('r', pos)), cells)
                continue
            if values:
                rows.append(values)
            if line.parts:
                if heading:
                    out.add(sheet.get('name'))
                    heading = False
                out.add(line.text())


def _pdf(raw, out):
    import ctypes
    if sys.platform.startswith('linux'):
        sys.path.insert(0, str(Path(__file__).with_name('_pdfium20')))
    import pypdfium2 as pdf
    api = pdf.raw
    colors = [ctypes.c_uint() for _ in range(4)]

    def visible(text, i):
        obj = api.FPDFText_GetTextObject(text, i)
        mode = api.FPDFTextObj_GetTextRenderMode(obj) if obj else -1
        fill = mode in (0, 2, 4, 6) and api.FPDFText_GetFillColor(text, i, *colors) and colors[3].value
        stroke = mode in (1, 2, 5, 6) and api.FPDFText_GetStrokeColor(text, i, *colors) and colors[3].value
        return fill or stroke

    _check(raw.startswith(b'%PDF-'))
    with pdf.PdfDocument(raw) as doc:
        _check(api.FPDF_GetSecurityHandlerRevision(doc) == -1)
        _check(0 < len(doc) <= 150, 'complex')
        count = 0
        for index in range(len(doc)):
            with closing(doc[index]) as page, closing(page.get_textpage()) as text:
                left, bottom, right, top = page.get_bbox()
                chars = []
                count += text.count_chars()
                _check(count <= 100_000, 'complex')
                for i in range(text.count_chars()):
                    code = api.FPDFText_GetUnicode(text, i)
                    if code in (9, 10, 13, 32):
                        chars.append(chr(code))
                    elif code and chr(code).isprintable() and visible(text, i):
                        x, y, r, t = text.get_charbox(i, loose=True)
                        if r > x and t > y and left <= (x+r)/2 <= right and bottom <= (y+t)/2 <= top:
                            chars.append(chr(code))
                out.add(''.join(chars).replace('\r\n', '\n').strip())


def _worker(kind):
    if sys.platform.startswith('linux'):
        import resource
        for key, limit in ((resource.RLIMIT_AS, 256 * 1024**2), (resource.RLIMIT_CPU, 5),
                           (resource.RLIMIT_FSIZE, 0), (resource.RLIMIT_CORE, 0)):
            hard = resource.getrlimit(key)[1]
            value = min(limit, hard) if hard != resource.RLIM_INFINITY else limit
            resource.setrlimit(key, (value, value))
    base = Path(__file__).resolve().parent
    sys.path[:0] = [str(base), str(base / 'defusedxml-0.7.1-py2.py3-none-any.whl'), str(base / '_pdfium20')]
    if kind.startswith('document-'):
        from project_documents import render
        spec = json.loads(sys.stdin.buffer.readline(500000))
        raw = sys.stdin.buffer.read(INPUT_CEILING + 1)
        _check(len(raw) <= INPUT_CEILING, 'size')
        if kind == 'document-xlsx' and spec.get('action') == 'read':
            from project_table_read import VisibleRows
            reader = VisibleRows(spec.get('query'))
            with ZipFile(BytesIO(raw)) as archive:
                _xlsx(_Package(archive), reader)
            return reader.result()
        return render(raw, kind[9:], spec, sys.modules[__name__])
    raw = sys.stdin.buffer.read(INPUT_CEILING + 1)
    _check(len(raw) <= INPUT_CEILING, 'size')
    out = _Output()
    if kind == 'pdf':
        _pdf(raw, out)
    else:
        with ZipFile(BytesIO(raw)) as archive:
            {'docx': _docx, 'pptx': _pptx, 'xlsx': _xlsx}[kind](_Package(archive), out)
    return {'text': out.text()}


if __name__ == '__main__':
    try:
        reply = _worker(sys.argv[1])
    except _Rejected as exc:
        reply = {'error': str(exc)}
    except ImportError:
        reply = {'error': 'component'}
    except MemoryError:
        reply = {'error': 'complex'}
    except Exception:
        reply = {'error': 'invalid'}
    sys.stdout.buffer.write(json.dumps(reply).encode('ascii'))
