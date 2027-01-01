"""Locate two-year Notes summaries and emit native Word LINK fields, one per amount."""

import io
import re
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl.utils import column_index_from_string as num
from openpyxl.utils import get_column_letter as col

from .expense_book import ZERO, clean, key, money, require
from .expense_notes import dated, ischeck, normtitle
from .expense_spec import AREA as RANGE
from .expense_spec import directory, safe_leaf

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
TYPES = (
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    "</Types>"
)
RELS = (
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
)


def field_path(filename, folder=""):
    require(safe_leaf(filename) and filename.lower().endswith(".xlsx"), "过程表文件名无效，请重命名后再试。")
    value = directory(folder) + filename
    require(len(value) <= 245, "本机目录与文件名合计超过 245 字符，请使用更短的解压路径。")
    return value.replace("\\", "\\\\")


def candidates(notes, subject, year, area=""):
    """A candidate has one label column, both requested years and a bounded total."""
    selected = {}
    if area:
        match = RANGE.fullmatch(area)
        require(match, "区域请填写从标题到合计的矩形，例如 B1010:G1035。")
        a, start, z, end = match.groups()
        require(
            num(a) < num(z) <= 16384 and 2 <= int(end) - int(start) <= 201 and int(end) <= 1048576,
            "范围需包含项目、两个年度、明细和合计，最多 200 条明细。",
        )
        selected[int(start), a] = (int(end), num(z))
    else:
        for r in sorted(notes.rows):
            for label, v in notes.coords(r).items():
                if key(v) not in ("披露明细", "项目", "科目", "科目名称", "费用项目"):
                    continue
                if key(v) == "项目" and "披露明细" in map(clean, notes.coords(r).values()):
                    continue
                for j in range(r + 2, min(notes.maxrow, r + 201) + 1):
                    nm = key(notes.read(label + str(j)))
                    if nm in ("总计", "合计"):
                        selected[r, label] = (j, 16384)
                        break
                    if nm in ("披露明细", "项目", "科目", "费用项目") or ischeck(nm):
                        break
    choices = []
    for (start, label), (end, last) in selected.items():
        columns = []
        for y in (year, year - 1):
            matches = [
                c for c, v in notes.coords(start).items() if num(label) < num(c) <= last and dated(v) == y
            ]
            if len(matches) != 1:
                break
            columns.append(matches[0])
        if len(columns) != 2 or key(notes.read(label + str(end))) not in ("合计", "总计"):
            continue
        title = subject if area else ""
        if not area:
            # In the supplied format the summary is below the detail block, which starts at the subject title.
            for j in range(start - 1, max(0, start - 210), -1):
                values = notes.coords(j)
                text = clean(values.get(label))
                if not text:
                    continue
                if ischeck(text) or key(text) in ("项目", "科目", "总计", "合计", "披露明细", "费用项目"):
                    continue
                if any(clean(values.get(c)) for c in columns):
                    continue
                if "率" in text[-1:] or len(text) > 80:
                    continue
                title = normtitle(text)
                break
        if not title:
            continue
        choices.append(
            dict(
                title=title,
                label=label,
                columns=columns,
                start=start,
                end=end,
                address=f"{label}{start}:{col(max(map(num, columns)))}{end}",
            )
        )
    if not area:
        # Prefer the summary (披露明细) rather than a project detail whose header also contains 披露明细.
        def summary(c):
            row = notes.coords(c["start"])
            return key(row[c["label"]]) == "披露明细" and "项目" not in map(clean, row.values())

        expected = [c for c in choices if key(c["title"]) == key(subject)]
        if expected:
            choices = [c for c in expected if summary(c)] or expected
        else:
            choices = [c for c in choices if summary(c)]
    require(len(choices) <= 80, "可选区域过多，请指定 Notes 区域。")
    return choices


def read_section(notes, section, *, check_detail=True):
    label = section["label"]
    cols = section["columns"]
    first, last = section["start"], section["end"]
    sums = [ZERO, ZERO]
    rows = []
    warnings = []
    for r in range(first + 1, last + 1):
        name = clean(notes.read(label + str(r)))
        items = []
        for j, c in enumerate(cols):
            ref = c + str(r)
            raw = notes.read(ref)
            if not name and not clean(raw):
                continue
            value = money(raw, "Notes!" + ref, False)
            if not name:
                require(not value, "Notes!" + ref + " 含金额但未标明披露项目。")
                continue
            if r != last:
                sums[j] += value
            elif sums[j] != value:
                warnings.append(f"Notes!{ref} 与分项合计差 {sums[j] - value:,.2f} 元")
            items.append((f"R{r}C{num(c)}", value))
        if name:
            require(
                len(name) <= 120 and len(items) == 2 and not ischeck(name),
                "请核对 Notes 披露项目及取数范围。",
            )
            rows.append((name, items))
    require(len(rows) > 1, "Notes 披露区域没有可链接的金额明细。")
    # A direct upload can balance within Notes while the detail still disagrees
    # with PL. Linked management-expense runs have already gated that Check.
    checks = [(last + 1, "汇总")]
    if check_detail and first > 1:
        checks.insert(0, (first - 1, "明细"))
    for row, kind in checks:
        if ischeck(notes.read(label + str(row))):
            for c in cols:
                addr = c + str(row)
                n = money(notes.read(addr), "Notes!" + addr, False)
                if n:
                    warnings.append(f"Notes!{addr} {kind} Check 为 {n:,.2f} 元")
    return rows, warnings


def _run(text, bold=False, font="宋体", size=20):
    return (
        '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="'
        + font
        + '"/>'
        + ("<w:b/>" if bold else "")
        + f'<w:sz w:val="{size}"/></w:rPr><w:t xml:space="preserve">'
        + escape(text)
        + "</w:t></w:r>"
    )


def _link(path, rc, amount):
    require(re.fullmatch(r"R[1-9]\d{0,6}C[1-9]\d{0,4}", rc), "链接单元格坐标无效。")
    display = " " + format(amount, ",.2f") + " " if amount else " -   "
    return (
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> LINK Excel.Sheet.12 &quot;'
        + escape(path)
        + "&quot; &quot;Notes!"
        + rc
        + "&quot; \\t \\a </w:instrText></w:r>"
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        + _run(display, size=21)
        + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def _cell(body, pos, align):
    return (
        f'<w:tc><w:tcPr><w:tcW w:w="{(2840, 2841, 2841)[pos]}" w:type="dxa"/>'
        '<w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr>'
        f'<w:spacing w:before="0" w:after="0" w:line="312" w:lineRule="atLeast"/><w:jc w:val="{align}"/>'
        "</w:pPr>" + body + "</w:p></w:tc>"
    )


def document(subject, year, filename, rows, folder=""):
    path = field_path(filename, folder)
    borders = "".join(
        f'<w:{k} w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        for k in ("top", "left", "bottom", "right", "insideH", "insideV")
    )
    pieces = [
        f'<w:document xmlns:w="{W}"><w:body><w:p><w:pPr><w:keepNext/><w:spacing w:after="0"/></w:pPr>',
        _run("一、" + subject, True, "黑体"),
        '</w:p><w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>',
        "<w:tblBorders>"
        + borders
        + '</w:tblBorders><w:tblLayout w:type="autofit"/><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>',
        '<w:tblGrid><w:gridCol w:w="2840"/><w:gridCol w:w="2841"/><w:gridCol w:w="2841"/></w:tblGrid>',
        "<w:tr><w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>",
    ]
    for i, text in enumerate(["披露明细", f" {year}年度 ", f" {year - 1}年度 "]):
        pieces.append(_cell(_run(text, i != 0), i, "center"))
    pieces.append("</w:tr>")
    for name, amounts in rows:
        pieces.append("<w:tr><w:trPr><w:cantSplit/></w:trPr>" + _cell(_run(name), 0, "left"))
        for i, (addr, amount) in enumerate(amounts, 1):
            pieces.append(_cell(_link(path, addr, amount), i, "right"))
        pieces.append("</w:tr>")
    pieces.append(
        '</w:tbl><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>'
        '<w:docGrid w:type="lines" w:linePitch="312"/></w:sectPr></w:body></w:document>'
    )
    return pack("".join(pieces).encode("utf8"))


def pack(body):
    out = io.BytesIO()
    with ZipFile(out, "w", ZIP_DEFLATED) as dst:
        dst.writestr("[Content_Types].xml", TYPES)
        dst.writestr("_rels/.rels", RELS)
        dst.writestr("word/document.xml", body)
    return out.getvalue()
