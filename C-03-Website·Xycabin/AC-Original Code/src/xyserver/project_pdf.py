"""Page assembly, annotations and Chinese text PDF generation in the isolated worker."""
from contextlib import closing
from io import BytesIO
import unicodedata

import pypdfium2 as pdf
from project_documents import check, string, lines


def layout(text):
    result = []
    for line in lines(text):
        current = ''
        width = 0
        for c in line.replace('\t', '    '):
            step = 2 if unicodedata.east_asian_width(c) in 'FW' else 1.5
            if width + step > 76:
                result.append(current)
                width, current = 0, ''
            current += c
            width += step
        result.append(current)
    check(len(result) <= 4800)
    return [result[i:i+32] for i in range(0, len(result), 32)]


def text_pdf(content):
    # Use the standard simplified Chinese CID collection. No untrusted PDF instructions.
    pages = layout(content)
    refs = ' '.join(f'{6+i*2} 0 R' for i in range(len(pages)))
    objects = [
        '<< /Type /Catalog /Pages 2 0 R >>',
        f'<< /Type /Pages /Count {len(pages)} /Kids [{refs}] >>',
        '<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light /Encoding /UniGB-UCS2-H /DescendantFonts [4 0 R] >>',
        '<< /Type /Font /Subtype /CIDFontType0 /BaseFont /STSong-Light /FontDescriptor 5 0 R '
        '/CIDSystemInfo << /Registry (Adobe) /Ordering (GB1) /Supplement 4 >> /DW 1000 >>',
        '<< /Type /FontDescriptor /FontName /STSong-Light /Flags 6 /FontBBox [-25 -254 1000 880] '
        '/ItalicAngle 0 /Ascent 880 /Descent -120 /CapHeight 700 /StemV 80 >>',
    ]
    for i, page in enumerate(pages):
        commands = ['0.05 0.42 0.42 rg 56 796 483 2 re f', '0.09 0.18 0.23 rg BT /F1 12 Tf 56 760 Td 22 TL']
        for line in page:
            commands.append('<' + line.encode('utf-16-be').hex() + '> Tj T*')
        body = '\n'.join(commands + ['ET', ''])
        objects.extend(['<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources '
                        f'<< /Font << /F1 3 0 R >> >> /Contents {7+i*2} 0 R >>',
                        f'<< /Length {len(body)} >>\nstream\n{body}endstream'])
    stream = BytesIO(b'')
    stream.write(b'%PDF-1.7\n%\xe2\xe3\xcf\xd3\n')
    offsets = []
    for i, obj in enumerate(objects, 1):
        offsets.append(stream.tell())
        stream.write(f'{i} 0 obj\n{obj}\nendobj\n'.encode('ascii'))
    offset = stream.tell()
    stream.write(f'xref\n0 {len(objects)+1}\n0000000000 65535 f \n'.encode())
    for pos in offsets:
        stream.write(f'{pos:010d} 00000 n \n'.encode())
    stream.write(f'trailer\n<< /Size {len(objects)+1} /Root 1 0 R >>\nstartxref\n{offset}\n%%EOF\n'.encode())
    return stream.getvalue()


def pdf_file(raw, spec):
    if not raw or spec.get('content'):
        return text_pdf(spec['content']), bool(raw)
    import ctypes
    api = pdf.raw
    with pdf.PdfDocument(raw) as src, pdf.PdfDocument.new() as dst:
        check(0 < len(src) <= 150 and api.FPDF_GetSecurityHandlerRevision(src) == -1)
        pages = spec.get('pages', list(range(1, len(src)+1)))
        check(isinstance(pages, list) and len(pages) <= 150)
        check(all(type(n) is int and 1 <= n <= len(src) for n in pages))
        check(spec.get('append') or spec.get('notes') or pages != list(range(1, len(src)+1)))
        if pages:
            dst.import_pages(src, pages=[p-1 for p in pages])
        if spec.get('append'):
            with pdf.PdfDocument(text_pdf(spec['append'])) as extra:
                dst.import_pages(extra)
        check(0 < len(dst) <= 150)
        for i, item in enumerate(spec.get('notes', [])):
            n = item['page']
            check(1 <= n <= len(dst) and i < 100)
            with closing(dst[n-1]) as page:
                annot = api.FPDFPage_CreateAnnot(page, api.FPDF_ANNOT_TEXT)
                check(annot)
                try:
                    left, _, _, top = page.get_bbox()
                    y = top - 24 - (i % 20)*22
                    rect = api.FS_RECTF(left+12, y, left+32, y-20)
                    check(api.FPDFAnnot_SetRect(annot, rect))
                    buf = string(item['text']).encode('utf-16-le') + b'\0\0'
                    check(api.FPDFAnnot_SetStringValue(annot, b'Contents', ctypes.cast(buf, api.FPDF_WIDESTRING)))
                finally:
                    api.FPDFPage_CloseAnnot(annot)
        out = BytesIO()
        dst.save(out)
        return out.getvalue(), False
