"""One PDFium process per operation. Do not import Django or share PDFium across threads."""
import json
import math
from pathlib import Path
import re
import sys
import unicodedata

if sys.platform.startswith('linux'):
    sys.path.insert(0, str(Path(__file__).resolve().with_name('_pdfium20')))
import pypdfium2 as pdf


def layout(page):
    text = page.get_textpage()
    count = text.count_chars()
    if count > 30000:
        raise ValueError('excessive text layer')
    left, bottom, right, top = page.get_bbox()
    width, height = right-left, top-bottom
    rotation = page.get_rotation()
    glyphs = []
    for index in range(count):
        value = pdf.raw.FPDFText_GetUnicode(text, index)
        if not 0 < value <= 0x10ffff:
            continue
        ch = unicodedata.normalize('NFKC', chr(value))
        if not ch.isprintable() or not ch.strip():
            continue
        x, y, r, b = text.get_charbox(index, loose=True)
        if not all(math.isfinite(v) for v in (x, y, r, b)) or r <= x or b <= y:
            continue
        if not (left <= (x+r)/2 <= right and bottom <= (y+b)/2 <= top):
            continue
        box = ((x-left)/width, (top-b)/height, (r-left)/width, (top-y)/height)
        for _ in range(rotation // 90):
            x1, y1, x2, y2 = box
            box = (1-y2, x1, 1-y1, x2)
        glyphs.append((-(y+b)/2, x, r, b-y, ch, box))
    rows = []
    for g in sorted(glyphs):
        if not rows or g[0]-rows[-1][0][0] > .50 * min(g[3], rows[-1][0][3]):
            rows.append([])
        rows[-1].append(g)
    lines, regions = [], []
    for row in rows:
        line, boxes = '', []
        for _, x, r, h, ch, box in sorted(row, key=lambda g: g[1]):
            if line and x-end > h*1.5:
                line += '|'
                boxes.append(None)
            line += ch
            boxes.extend([box]*len(ch))
            end = r
        lines.append(line)
        # Only use expected value positions, never the red form labels as evidence.
        for match in re.finditer(r'(?<!\d)\d{20}(?!\d)|(?<=发票号码:)\d{8}|20\d\d[年./-]\d{1,2}[月./-]\d{1,2}|'
                                 r'(?<=名称:)[^|:]{3,50}?(?=销[售方]?名称|名称|\||$)|'
                                 r'(?<![A-Z0-9])[A-Z0-9]{18}(?![A-Z0-9])|[¥￥]-?[\d,]+\.\d{2}', line):
            samples = [boxes[i] for i in range(*match.span()) if line[i].isalnum()]
            if len(samples) >= 3 and len(regions) < 48:
                regions.append(samples[:48])
    result = '\n'.join(lines)
    if not ('发票' in result or re.search(r'\d{20}', result)):
        regions = []
    return {'text': result, 'regions': regions}


IMAGE_EXTS = {'.png', '.jpg', '.jpeg', '.bmp', '.webp'}


def merge():
    # Runs only inside an isolated `-I -B` child process spawned by invoice_bridge.
    import io
    if sys.platform.startswith('linux'):
        import resource
        for key, limit in ((resource.RLIMIT_AS, 768 * 1024**2), (resource.RLIMIT_CPU, 45),
                           (resource.RLIMIT_CORE, 0)):
            hard = resource.getrlimit(key)[1]
            value = min(limit, hard) if hard != resource.RLIM_INFINITY else limit
            resource.setrlimit(key, (value, value))
    raw_spec = sys.stdin.buffer.read(2 * 1024**2 + 1)
    if len(raw_spec) > 2 * 1024**2:
        raise ValueError('merge spec too large')
    pairs = json.loads(raw_spec.decode('utf-8'))
    if not isinstance(pairs, list) or not (1 <= len(pairs) <= 200):
        raise ValueError('invalid merge list')
    paths = []
    total_bytes = 0
    for entry in pairs:
        if not isinstance(entry, list) or len(entry) != 2 or not isinstance(entry[1], str):
            raise ValueError('invalid merge entry')
        ext = Path(str(entry[0])).suffix.lower()
        if ext not in IMAGE_EXTS | {'.pdf'}:
            raise ValueError('unsupported extension')
        p = Path(entry[1])
        if not p.is_file():
            raise ValueError('missing input file')
        size = p.stat().st_size
        total_bytes += size
        if size <= 0 or total_bytes > 400 * 1024**2:
            raise ValueError('input size exceeds limit')
        paths.append((ext, p))

    from PIL import Image
    dst = pdf.PdfDocument.new()
    total_pages = 0
    try:
        for ext, p in paths:
            if ext == '.pdf':
                src = pdf.PdfDocument(str(p))
            elif ext in IMAGE_EXTS:
                with Image.open(p) as im:
                    if im.width < 1 or im.height < 1 or im.width * im.height > 30_000_000:
                        raise ValueError('image dimensions invalid')
                    buf = io.BytesIO()
                    im.convert('RGB').save(buf, format='PDF', resolution=150.0)
                src = pdf.PdfDocument(buf.getvalue())
            else:
                raise ValueError('unsupported extension')
            try:
                n = len(src)
                if n < 1:
                    raise ValueError('empty pdf')
                total_pages += n
                if total_pages > 1500:
                    raise ValueError('too many merged pages')
                dst.import_pages(src)
            finally:
                src.close()
        if len(dst) < 1:
            raise ValueError('merged pdf has no pages')
        out = io.BytesIO()
        dst.save(out)
    finally:
        dst.close()
    data = out.getvalue()
    if not data.startswith(b'%PDF-') or len(data) > 512 * 1024**2:
        raise ValueError('merged pdf output invalid')
    sys.stdout.buffer.write(data)
    sys.stdout.buffer.flush()


def main():
    mode, path, page_no = sys.argv[1:4]
    with pdf.PdfDocument(path) as doc:
        page = doc[int(page_no)-1]
        if mode == 'text':
            print(json.dumps(layout(page), allow_nan=False))
        elif mode == 'render':
            scale = 2400 / max(page.get_size())
            page.render(scale=scale).to_pil().save(sys.argv[4], 'PNG')
            print('ok')


if __name__ == '__main__':
    if len(sys.argv) > 1 and sys.argv[1] == 'merge':
        try:
            merge()
        except Exception:
            sys.exit(2)
    else:
        main()
