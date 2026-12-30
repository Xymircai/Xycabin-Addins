"""Office package creation and edits. Only run inside the isolated, bounded file worker."""
import base64
import csv
import json
import math
import re
from io import BytesIO, StringIO
from xml.sax.saxutils import escape, quoteattr
from zipfile import ZipFile, ZIP_DEFLATED

from defusedxml import minidom

DOC = 'http://schemas.openxmlformats.org/'
REL = DOC + 'officeDocument/2006/relationships'
W = DOC + 'wordprocessingml/2006/main'
P = DOC + 'presentationml/2006/main'
A = DOC + 'drawingml/2006/main'
X = DOC + 'spreadsheetml/2006/main'
MIME = 'application/vnd.openxmlformats-officedocument.'


def check(condition):
    if not condition:
        raise ValueError('invalid document instruction')


def string(value):
    check(isinstance(value, str) and value.strip() and not re.search(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', value))
    return value


def lines(value):
    if isinstance(value, list):
        value = '\n'.join(map(string, value))
    return string(value).splitlines()


def relationships(pairs):
    body = ''.join(f'<Relationship Id="rId{i}" Type="{REL}/{typ}" Target="{target}"/>'
                   for i, (typ, target) in enumerate(pairs, 1))
    return f'<Relationships xmlns="{DOC}package/2006/relationships">{body}</Relationships>'


def zipped(parts):
    stream = BytesIO()
    with ZipFile(stream, 'w', ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            archive.writestr(name, data)
    return stream.getvalue()


def office(main, parts, types):
    content = ''.join(f'<Override PartName="/{name}" ContentType="{MIME}{kind}+xml"/>'
                      for name, kind in types.items())
    parts['_rels/.rels'] = relationships([('officeDocument', main)])
    parts['[Content_Types].xml'] = (
        f'<Types xmlns="{DOC}package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        f'<Default Extension="xml" ContentType="application/xml"/>{content}</Types>')
    return zipped(parts)


def word(spec):
    body = []
    for i, line in enumerate(lines(spec.get('content'))):
        style = '<w:b/><w:color w:val="155E63"/><w:sz w:val="36"/>' if not i else '<w:sz w:val="23"/>'
        body.append('<w:p><w:pPr><w:spacing w:after="160" w:line="360"/></w:pPr><w:r><w:rPr>'
                    f'{style}</w:rPr><w:t xml:space="preserve">{escape(line)}</w:t></w:r></w:p>')
    main = 'word/document.xml'
    xml = f'<w:document xmlns:w="{W}"><w:body>{"".join(body)}<w:sectPr/></w:body></w:document>'
    return office(main, {main: xml}, {main: 'wordprocessingml.document.main'})


def slide_shape(index, content, top, height, size, color):
    paragraphs = ''.join(
        f'<a:p><a:pPr><a:spcAft><a:spcPts val="1400"/></a:spcAft></a:pPr><a:r><a:rPr lang="zh-CN" sz="{size}">'
        f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill><a:ea typeface="微软雅黑"/></a:rPr>'
        f'<a:t>{escape(line)}</a:t></a:r></a:p>' for line in lines(content))
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{index}" name="Text {index}"/><p:cNvSpPr txBox="1"/>'
            f'<p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="800000" y="{top}"/>'
            f'<a:ext cx="10600000" cy="{height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
            '</a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr><a:normAutofit/></a:bodyPr>'
            f'<a:lstStyle/>{paragraphs}</p:txBody></p:sp>')


def slides(spec):
    items = spec.get('slides')
    check(isinstance(items, list) and 1 <= len(items) <= 100)
    ns = f'xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{REL}"'
    main = 'ppt/presentation.xml'
    types = {main: 'presentationml.presentation.main', 'ppt/slideMasters/slideMaster1.xml': 'presentationml.slideMaster',
             'ppt/slideLayouts/slideLayout1.xml': 'presentationml.slideLayout', 'ppt/theme/theme1.xml': 'theme'}
    tree = '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
    empty = f'<p:cSld>{tree}</p:spTree></p:cSld>'
    colors = '142D39 FFFFFF 234052 F1F6F8 057A78 4673CB 8A56BB E68C31 3B9C73 BE5069 2563EB 7048AE'.split()
    palette = ''.join(f'<a:{k}><a:srgbClr val="{v}"/></a:{k}>' for k, v in
                      zip('dk1 lt1 dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink'.split(), colors))
    font = '<a:latin typeface="Arial"/><a:ea typeface="微软雅黑"/><a:cs typeface="Arial"/>'
    fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    parts = {
        'ppt/theme/theme1.xml': (
            f'<a:theme xmlns:a="{A}" name="FinAxis"><a:themeElements><a:clrScheme name="FinAxis">{palette}</a:clrScheme>'
            f'<a:fontScheme name="Office"><a:majorFont>{font}</a:majorFont><a:minorFont>{font}</a:minorFont></a:fontScheme>'
            f'<a:fmtScheme name="Office"><a:fillStyleLst>{fill*3}</a:fillStyleLst>'
            f'<a:lnStyleLst>{("<a:ln>"+fill+"</a:ln>")*3}</a:lnStyleLst>'
            f'<a:effectStyleLst>{"<a:effectStyle><a:effectLst/></a:effectStyle>"*3}</a:effectStyleLst>'
            f'<a:bgFillStyleLst>{fill*3}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>'),
        'ppt/slideMasters/slideMaster1.xml': (
            f'<p:sldMaster {ns}>{empty}<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" '
            'accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" '
            'accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst>'
            '<p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>'),
        'ppt/slideLayouts/slideLayout1.xml': f'<p:sldLayout {ns} type="blank">{empty}</p:sldLayout>',
        'ppt/slideMasters/_rels/slideMaster1.xml.rels': relationships([
            ('slideLayout', '../slideLayouts/slideLayout1.xml'), ('theme', '../theme/theme1.xml')]),
        'ppt/slideLayouts/_rels/slideLayout1.xml.rels': relationships([('slideMaster', '../slideMasters/slideMaster1.xml')]),
    }
    rels = [('slideMaster', 'slideMasters/slideMaster1.xml')]
    refs = []
    for i, slide in enumerate(items, 1):
        title = slide_shape(2, slide['title'], 600000, 1050000, 3200, '076964')
        body = slide_shape(3, slide['body'], 1950000, 4320000, 2100, '193443')
        path = f'ppt/slides/slide{i}.xml'
        parts[path] = f'<p:sld {ns}><p:cSld>{tree}{title}{body}</p:spTree></p:cSld></p:sld>'
        parts[f'ppt/slides/_rels/slide{i}.xml.rels'] = relationships([('slideLayout', '../slideLayouts/slideLayout1.xml')])
        types[path] = 'presentationml.slide'
        rels.append(('slide', f'slides/slide{i}.xml'))
        refs.append(f'<p:sldId id="{255+i}" r:id="rId{i+1}"/>')
    parts[main] = (f'<p:presentation {ns}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/>'
                   f'</p:sldMasterIdLst><p:sldIdLst>{"".join(refs)}</p:sldIdLst>'
                   '<p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>')
    parts['ppt/_rels/presentation.xml.rels'] = relationships(rels)
    return office(main, parts, types)


def column(index):
    result = ''
    while index:
        index, part = divmod(index - 1, 26)
        result = chr(65 + part) + result
    return result


def cell_body(value):
    if type(value) in (int, float):
        check(math.isfinite(value))
        return 'n', f'<v>{value}</v>'
    check(value is None or isinstance(value, (str, bool)))
    # Untrusted strings, including "=...", must stay literal in Excel.
    return 'inlineStr', '<is><t xml:space="preserve">' + escape('' if value is None else str(value)) + '</t></is>'


def workbook(spec):
    sheets = spec.get('sheets') or [{'name': 'Sheet1', 'rows': spec['rows']}]
    check(isinstance(sheets, list) and 1 <= len(sheets) <= 30)
    main = 'xl/workbook.xml'
    types = {main: 'spreadsheetml.sheet.main', 'xl/styles.xml': 'spreadsheetml.styles'}
    parts = {'xl/styles.xml': (
        f'<styleSheet xmlns="{X}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF116B69"/></patternFill></fill></fills>'
        '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">'
        '<alignment wrapText="1" vertical="center"/></xf><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" '
        'applyFont="1" applyFill="1" applyAlignment="1"><alignment wrapText="1" vertical="center"/></xf></cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')}
    refs, rels, names = [], [], set()
    for i, sheet in enumerate(sheets, 1):
        title = string(sheet.get('name', 'Sheet' + str(i)))
        check(len(title) <= 31 and not re.search(r'[\[\]:*?/\\]', title) and title.casefold() not in names)
        names.add(title.casefold())
        rows = sheet['rows']
        check(isinstance(rows, list) and 0 < len(rows) <= 5000)
        width = max(map(len, rows))
        check(0 < width <= 100)
        table = []
        for j, row in enumerate(rows, 1):
            check(isinstance(row, list))
            cells = []
            for k, value in enumerate(row, 1):
                kind, xml = cell_body(value)
                cells.append(f'<c r="{column(k)}{j}" s="{int(j==1)}" t="{kind}">{xml}</c>')
            table.append(f'<row r="{j}" ht="{26 if j==1 else 42}" customHeight="1">{"".join(cells)}</row>')
        path = f'xl/worksheets/sheet{i}.xml'
        types[path] = 'spreadsheetml.worksheet'
        parts[path] = (f'<worksheet xmlns="{X}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" '
                       'topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
                       f'<cols><col min="1" max="{width}" width="34" customWidth="1"/></cols>'
                       f'<sheetData>{"".join(table)}</sheetData></worksheet>')
        rels.append(('worksheet', path[3:]))
        refs.append(f'<sheet name={quoteattr(title)} sheetId="{i}" r:id="rId{i}"/>')
    parts[main] = f'<workbook xmlns="{X}" xmlns:r="{REL}"><sheets>{"".join(refs)}</sheets></workbook>'
    parts['xl/_rels/workbook.xml.rels'] = relationships(rels + [('styles', 'styles.xml')])
    return office(main, parts, types)

def replace_runs(elements, old, new):
    """Replace across styled runs, leaving text outside the match in its original run."""
    nodes = [e.firstChild for e in elements if e.firstChild and e.firstChild.nodeType == 3]
    text = ''.join(n.data for n in nodes)
    hits = list(re.finditer(re.escape(old), text))
    check(len(hits) <= 3000)
    for match in reversed(hits):
        offset = 0
        for node in nodes:
            end = offset + len(node.data)
            if offset < match.end() and end > match.start():
                keep = node.data[:max(0, match.start()-offset)]
                insert = new if offset <= match.start() else ''
                node.data = keep + insert + node.data[max(0, match.end()-offset):]
            offset = end
            if end >= match.end():
                break
    return len(hits)


def set_cell(doc, address, value):
    match = re.fullmatch(r'([A-Z]{1,3})([1-9][0-9]{0,6})', address)
    check(match and int(match[2]) <= 1048576 and (len(match[1]), match[1]) <= (3, 'XFD'))
    table = doc.getElementsByTagNameNS(X, 'sheetData')[0]
    def ensure(parent, tag, ref, order):
        target = order(ref)
        for c in parent.childNodes:
            if c.nodeType != 1 or c.localName != tag:
                continue
            val = order(c.getAttribute('r'))
            if val == target:
                return c
            if val > target:
                break
        else:
            c = None
        elem = doc.createElementNS(X, (parent.prefix + ':' if parent.prefix else '') + tag)
        elem.setAttribute('r', ref)
        parent.insertBefore(elem, c)
        return elem
    row = ensure(table, 'row', match[2], int)
    cell = ensure(row, 'c', address, lambda ref: (len(ref), ref))
    check(not cell.getElementsByTagNameNS(X, 'f'))  # avoid overwriting formulas
    kind, xml = cell_body(value)
    cell.setAttribute('t', kind)
    for child in list(cell.childNodes):
        cell.removeChild(child)
    parsed = minidom.parseString(f'<c xmlns="{X}">{xml}</c>', forbid_dtd=True)
    child = parsed.documentElement.firstChild
    child.setAttribute('xmlns', X)
    cell.appendChild(doc.importNode(child, True))
    for dimension in doc.getElementsByTagNameNS(X, 'dimension'):
        dimension.parentNode.removeChild(dimension)


def edit_office(raw, kind, spec, lib):
    with ZipFile(BytesIO(raw)) as archive:
        package = lib._Package(archive)
        if kind == 'xlsx':
            sheets = package.xml('xl/workbook.xml', lib._X+'workbook').findall(lib._X+'sheets/'+lib._X+'sheet')
            paths = {s.get('name'): path for s, path in package.parts('xl', 'workbook', sheets, r'xl/worksheets/sheet\d+\.xml')
                     if s.get('state', 'visible') == 'visible'}
        elif kind == 'docx':
            paths = {1: 'word/document.xml'}
        else:
            deck = package.xml('ppt/presentation.xml', lib._P+'presentation')
            refs = deck.findall(lib._P+'sldIdLst/'+lib._P+'sldId')
            paths = {i: path for i, (_, path) in enumerate(
                package.parts('ppt', 'presentation', refs, r'ppt/slides/slide\d+\.xml'), 1)}
        changes = spec['edits']
        check(isinstance(changes, list) and 1 <= len(changes) <= 500)
        docs = {}
        for change in changes:
            if kind == 'xlsx':
                targets = [paths[change.get('sheet') or next(iter(paths))]]
            else:
                targets = [paths[change['page']]] if change.get('page') else paths.values()
            count = 0
            for path in targets:
                if path not in docs:
                    docs[path] = minidom.parseString(archive.read(path), forbid_dtd=True)
                doc = docs[path]
                if kind == 'xlsx':
                    set_cell(doc, change['cell'], change['value'])
                    count += 1
                else:
                    ns = W if kind == 'docx' else A
                    for para in doc.getElementsByTagNameNS(ns, 'p'):
                        count += replace_runs(para.getElementsByTagNameNS(ns, 't'),
                                              string(change['old']), change['new'])
            lib._check(count, 'edit')
        return zipped({name: docs[name].toxml(encoding='UTF-8') if name in docs else archive.read(name)
                       for name in archive.namelist()})


def text_file(raw, kind, spec, lib):
    if raw and spec.get('edits'):
        text = lib._plain(raw, kind)
        for edit in spec['edits']:
            old = string(edit['old'])
            lib._check(old in text, 'edit')
            text = text.replace(old, edit['new'])
            check(len(text) <= lib.MAX_CHARS)
    elif kind == 'csv' and 'rows' in spec:
        buf = StringIO()
        writer = csv.writer(buf)
        for row in spec['rows']:
            check(isinstance(row, list))
            writer.writerow(row)
        text = buf.getvalue()
    elif kind == 'json' and not isinstance(spec.get('content'), str):
        text = json.dumps(spec['content'], ensure_ascii=False, indent=2, allow_nan=False)
    else:
        text = '\n'.join(lines(spec['content']))
    if kind == 'csv':
        out = StringIO()
        writer = csv.writer(out)
        for row in csv.reader(StringIO(text)):
            writer.writerow(["'" + v if v.lstrip().startswith(('=', '+', '-', '@'))
                             and not re.fullmatch(r'[+-]?\d+(?:\.\d+)?', v) else v for v in row])
        return out.getvalue().encode('utf-8-sig')
    return text.encode('utf8')


def render(raw, kind, spec, lib):
    check(kind in lib._DOCUMENT | lib._TEXT)
    preview = spec['action'] == 'preview'
    reply = {}
    if not preview:
        if kind == 'pdf':
            from project_pdf import pdf_file
            raw, reflow = pdf_file(raw, spec)
            reply['reflow'] = reflow
        elif kind in lib._TEXT:
            raw = text_file(raw, kind, spec, lib)
        elif raw:
            raw = edit_office(raw, kind, spec, lib)
        else:
            raw = {'docx': word, 'pptx': slides, 'xlsx': workbook}[kind](spec)
        lib._check(len(raw) <= lib.OUTPUT_BYTES, 'output')
        reply['data'] = base64.b64encode(raw).decode('ascii')
    out = lib._Output()
    if kind == 'pdf':
        lib._pdf(raw, out)
    elif kind in lib._TEXT:
        out.add(lib._plain(raw, kind))
        if kind == 'csv':
            rows = list(csv.reader(StringIO(out.text())))
            out.preview = [{'name': 'CSV', 'rows': [r[:100] for r in rows[:500]]}]
    else:
        with ZipFile(BytesIO(raw)) as archive:
            {'docx': lib._docx, 'pptx': lib._pptx, 'xlsx': lib._xlsx}[kind](lib._Package(archive), out)
    reply['text'] = out.text()
    lib._check(reply['text'].strip(), 'empty')
    if preview:
        reply['pages'] = out.preview
    return reply
