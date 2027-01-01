"""Column filters and XLSX output for the authorised top-level invoice report."""
from datetime import date, datetime
from decimal import Decimal
import re
from tempfile import SpooledTemporaryFile

from django.db.models import Case, CharField, Count, F, Q, Value, When
from django.db.models.fields.json import KT
from django.db.models.functions import NullIf, TruncDate
from django.http import FileResponse
from django.utils import timezone

from .invoice_policy import STATES, require


# UI keys are never used as ORM paths. The same expression supplies the options
# and the predicate, including the day in the site's configured timezone.
COLUMNS = {
    'name': ('原件', F('document__filename')),
    'page': ('页码', F('page')),
    'folder': ('所在目录', F('document__folder__name')),
    'number': ('票号', NullIf(KT('fields__number'), Value(''), output_field=CharField())),
    'date': ('开票日期', NullIf(KT('fields__date'), Value(''), output_field=CharField())),
    'owner': ('上传人', F('document__owner__username')),
    'created': ('上传日期', TruncDate('document__created')),
    'state': ('状态', Case(When(kind='attachment', then=Value('attachment')),
                        default=F('state'), output_field=CharField())),
    'face': ('票面金额', F('amount')),
    'amount': ('有效金额', F('effective')),
    'checked': ('最近核验', TruncDate('checked')),
    'due': ('复验日期', TruncDate('due')),
}


def _value(key, value):
    require(isinstance(value, str) and len(value) <= 512, '筛选项格式无效')
    if key in ('face', 'amount'):
        require(re.fullmatch(r'-?\d{1,15}(?:\.\d{1,2})?', value), '金额筛选项无效')
        return Decimal(value)
    if key == 'page':
        require(re.fullmatch(r'[0-9]{1,10}', value), '页码筛选项无效')
        return int(value)
    if key in ('created', 'checked', 'due'):
        try:
            return date.fromisoformat(value)
        except ValueError:
            require(False, '日期筛选项无效')
    return value


def filtered(rows, filters, skip=None):
    require(isinstance(filters, dict), '表头筛选格式无效')
    for key, spec in filters.items():
        require(key in COLUMNS and isinstance(spec, dict), '不支持的筛选字段')
        values = spec.get('values')
        require(isinstance(values, list) and 0 < len(values) <= 10000, '每个字段请选择 1 至 10000 项')
        require(type(spec.get('exclude', False)) is bool, '筛选方式无效')
        if key == skip:
            continue
        selected = [_value(key, x) for x in values if x is not None]
        alias = 'iv_filter_' + key
        rows = rows.alias(**{alias: COLUMNS[key][1]})
        matches = Q(**{alias + '__in': selected}) if selected else Q(**{alias + '__isnull': True})
        nulls = Q(**{alias + '__isnull': True})
        if None in values:
            matches |= nulls
        if spec.get('exclude'):
            matches = (~matches & ~nulls) if None in values else (~matches | nulls)
        rows = rows.filter(matches)
    return rows


def label(key, raw):
    if raw is None:
        return '（空白）'
    if key == 'state':
        return '独立附件' if raw == 'attachment' else STATES.get(raw, raw)
    if key == 'page':
        return 'P' + str(raw)
    if key == 'date' and re.fullmatch(r'[0-9]{8}', str(raw)):
        return f'{raw[:4]}-{raw[4:6]}-{raw[6:]}'
    if isinstance(raw, Decimal):
        return format(raw, '.2f')
    return str(raw)


def choices(rows, key):
    require(isinstance(key, str) and key in COLUMNS, '不支持的筛选字段')
    groups = (rows.order_by().values(iv_value=COLUMNS[key][1])
              .annotate(n=Count('pk')).order_by(F('iv_value').asc(nulls_last=True)))
    for group in groups.iterator(chunk_size=1000):
        raw = group['iv_value']
        value = None if raw is None else format(raw, '.2f') if isinstance(raw, Decimal) else str(raw)
        yield {'value': value, 'label': label(key, raw), 'count': group['n']}


def workbook(rows, key, linked, supp=None):
    """Export only the visible report columns. Never include OCR payloads or originals."""
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    title = '发票明细' if not key else COLUMNS[key][0] + '统计'
    book = Workbook(write_only=True)
    sheet = book.create_sheet(title)
    sheet.freeze_panes = 'B2'
    sheet.sheet_view.showGridLines = False
    if key:
        columns = [(COLUMNS[key][0], 42), ('记录数', 14)]
    else:
        columns = [('原件', 38), ('页码', 9), ('所在目录', 24), ('票号', 26), ('开票日期', 15),
                   ('上传人', 18), ('上传日期', 15), ('状态', 20), ('票面金额', 18), ('有效金额', 18),
                   ('最近核验', 15), ('复验日期', 15), ('关联附件数', 14)]
    for i, (_, width) in enumerate(columns, 1):
        sheet.column_dimensions[get_column_letter(i)].width = width
    heading = Font(name='微软雅黑', bold=True, color='FFFFFF')
    fill = PatternFill('solid', fgColor='215884')
    stripe = PatternFill('solid', fgColor='EFF5FA')

    def append(values, line):
        cells = []
        for value in values:
            if isinstance(value, str):
                value = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', value)
            cell = WriteOnlyCell(sheet, value=value)
            if isinstance(value, str):
                cell.data_type = 's'  # Also protects leading zeroes and formula-like filenames.
            elif isinstance(value, Decimal):
                cell.number_format = '#,##0.00;[Red]-#,##0.00;0.00'
            elif isinstance(value, date):
                cell.number_format = 'yyyy-mm-dd'
            if line == 1:
                cell.fill, cell.font = fill, heading
                cell.alignment = Alignment(horizontal='center', vertical='center')
            elif line % 2 == 0:
                cell.fill = stripe
            cells.append(cell)
        sheet.append(cells)

    def day(value):
        return timezone.localdate(value) if value else None

    sheet.row_dimensions[1].height = 25
    append([name for name, _ in columns], 1)
    count = 0
    if key:
        for count, item in enumerate(choices(rows, key), 1):
            append([item['label'], item['count']], count + 1)
    else:
        supp = supp or {}
        line_no = 1
        seen_supp_targets = set()

        def issued_day(raw):
            raw = str(raw or '')
            try:
                return datetime.strptime(raw, '%Y%m%d').date() if len(raw) == 8 else (raw or None)
            except ValueError:
                return raw or None

        def supp_created_day(value, fallback):
            if value:
                try:
                    return timezone.localdate(datetime.fromisoformat(value))
                except ValueError:
                    pass
            return fallback

        for record in rows.select_related('document__owner', 'document__folder').iterator(chunk_size=500):
            doc = record.document
            fields = record.fields or {}
            issued = issued_day(fields.get('date'))
            status = 'attachment' if record.kind == 'attachment' else record.state
            ch_children = linked.get(record.pk, ()) if record.kind == 'invoice' else ()
            supp_entries = ()
            if record.kind == 'invoice' and doc.published and doc.published not in seen_supp_targets:
                seen_supp_targets.add(doc.published)
                supp_entries = supp.get(doc.published, ())
            line_no += 1
            append([doc.filename, record.page, doc.folder.name, str(fields.get('number') or ''), issued,
                    doc.owner.username if doc.owner else '', day(doc.created), label('state', status),
                    record.amount, record.effective, day(record.checked), day(record.due),
                    len(ch_children) + len(supp_entries)], line_no)
            for a in ch_children:
                line_no += 1
                append([a.document.filename or a.document.original, a.page, doc.folder.name,
                        str((a.fields or {}).get('number') or ''), issued_day((a.fields or {}).get('date')),
                        a.document.owner.username if a.document.owner else '', day(a.document.created), '关联附件',
                        a.amount, None, day(a.checked), day(a.due), None], line_no)
            for se in supp_entries:
                line_no += 1
                append([se.get('name') or '', None, doc.folder.name, '', '',
                        se.get('owner') or '', supp_created_day(se.get('created_at'), day(doc.created)), '补充附件',
                        None, None, None, None, None], line_no)
        count = line_no - 1
    sheet.auto_filter.ref = f'A1:{get_column_letter(len(columns))}{count+1}'
    stream = SpooledTemporaryFile(max_size=4*1024*1024)
    try:
        book.save(stream)
        stream.seek(0)
        return FileResponse(stream, as_attachment=True, filename=title + '.xlsx',
                            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    except BaseException:
        stream.close()
        raise
