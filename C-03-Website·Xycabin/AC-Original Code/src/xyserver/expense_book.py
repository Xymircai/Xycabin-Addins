"""Typed, selective OOXML I/O. Workbook formulas are never executed as code."""

import hashlib
import io
import math
import posixpath
import re
import unicodedata
import zipfile
from copy import deepcopy
from decimal import ROUND_HALF_UP
from decimal import Decimal as D
from pathlib import Path
from weakref import WeakKeyDictionary
from xml.etree import ElementTree as X
from xml.sax.saxutils import quoteattr

from defusedxml import ElementTree as safe_xml
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string as num

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
S = "{" + NS + "}"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PK = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
WP = "xl/workbook.xml"
RP = "xl/_rels/workbook.xml.rels"
CP = "[Content_Types].xml"
CENTS = D("0.01")
ZERO = D("0.00")


class Problem(ValueError):
    pass


def require(ok, message):
    if not ok:
        raise Problem(message)


def clean(v):
    return "" if v is None else str(v).strip()


def key(v):
    return re.sub(r"[\s\u200b\ufeff]+", "", unicodedata.normalize("NFKC", clean(v))).casefold()


def short(x):
    return str(x).split("}")[-1]


def rounded(n):
    return D(str(n)).quantize(CENTS, rounding=ROUND_HALF_UP)


def money(v, ref="金额", allow_blank=True):
    if clean(v) in ("", "-", "—", "–"):
        require(allow_blank, ref + " 为空或公式未保存计算值")
        return ZERO
    t = (
        unicodedata.normalize("NFKC", clean(v))
        .replace(",", "")
        .replace("¥", "")
        .replace("￥", "")
        .replace(" ", "")
        .replace("−", "-")
    )
    if t.startswith("(") and t.endswith(")"):
        t = "-" + t[1:-1]
    try:
        d = D(t)
        require(d.is_finite() and abs(d) < D("1e13"), ref + " 超出可精确到分的金额范围")
        return rounded(d)
    except Problem:
        raise
    except Exception:
        raise Problem(ref + " 不能解析为金额。请在表格软件中重算并另存。")


def sha(p):
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for b in iter(lambda: f.read(1024 * 1024), b""):
            h.update(b)
    return h.hexdigest()


_prefixes = WeakKeyDictionary()


def xml(data):
    """Parse without DTDs or entities, retaining namespace aliases referenced by mc:Ignorable."""
    require(len(data) <= 48 * 1024**2, "工作表 XML 超出处理范围，请拆分文件。")
    ns = {}
    it = safe_xml.iterparse(
        io.BytesIO(data),
        events=("start-ns", "start", "end"),
        forbid_dtd=True,
        forbid_entities=True,
        forbid_external=True,
    )
    depth = rows = 0
    for event, value in it:
        if event == "start-ns":
            prefix, uri = value
            if uri and prefix not in ("xml", "xmlns") and not re.fullmatch(r"ns\d+", prefix):
                ns.setdefault(prefix, uri)
                require(len(ns) <= 96, "表格包含过多命名空间。")
        elif event == "start":
            depth += 1
            rows += 1
            if depth > 96 or rows > 1800000:
                raise Problem("表格结构过大，请拆分处理。")
        else:
            depth -= 1
    _prefixes[it.root] = ns
    return it.root


def dump(el):
    # Always called in the isolated one-job worker. Keep original WPS/Excel extension prefixes.
    original = _prefixes.get(el, {})
    ns = el.tag[1:].partition("}")[0]
    X.register_namespace("r", R)
    for k, v in original.items():
        if k and v != ns:
            X.register_namespace(k, v)
    X.register_namespace("", ns)
    data = X.tostring(el, encoding="utf-8", xml_declaration=True)
    head = data.index(b">", data.index(b"<", data.index(b"?>") + 2))
    extra = []
    for k, v in original.items():
        if k and not re.search(rb"\sxmlns:" + re.escape(k.encode()) + rb"=", data[:head]):
            extra.append((" xmlns:" + k + "=" + quoteattr(v)).encode())
    if extra:
        if data[head - 1 : head] == b"/":
            head -= 1
        data = data[:head] + b"".join(extra) + data[head:]
    return data


def letters(addr):
    return re.match("[A-Z]+", addr).group()


def rn(addr):
    return int(re.search("[0-9]+", addr)[0])


def strings(root):
    return "".join(
        x.text or ""
        for part in root
        for x in ([part] if part.tag == S + "t" else part.findall(S + "t") if part.tag == S + "r" else [])
    )


def nodeval(c, ss):
    t = c.get("t", "n")
    if t == "inlineStr":
        return "".join(strings(item) for item in c.findall(S + "is"))
    v = c.findtext(S + "v")
    if v is None or v == "":
        return None
    if t == "s":
        return ss[int(v)]
    if t == "n":
        try:
            return D(v)
        except Exception:
            raise Problem(f"{c.get('r')} 无效数值")
    if t == "b":
        return v == "1"
    return v


def emit(c, value, formula=None, cache=False):
    old = c.find(S + "f")
    if cache:
        require(old is not None, "需要更新公式结果，但模板中没有公式 " + c.get("r", ""))
    elif old is not None:
        c.remove(old)
    for tag in ("v", "is"):
        node = c.find(S + tag)
        if node is not None:
            c.remove(node)
    c.attrib.pop("t", None)
    if formula is not None:
        X.SubElement(c, S + "f").text = formula.removeprefix("=")
    if value is None:
        return
    if type(value) == bool:
        c.set("t", "b")
        X.SubElement(c, S + "v").text = "1" if value else "0"
    elif isinstance(value, str):
        require(
            len(value) <= 32767 and not re.search(r"[\0-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff]", value),
            "文本过长或包含无效字符。",
        )
        if cache or formula is not None:
            c.set("t", "str")
            X.SubElement(c, S + "v").text = value
        else:
            c.set("t", "inlineStr")
            item = X.SubElement(X.SubElement(c, S + "is"), S + "t")
            item.text = value
            if value != value.strip():
                item.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    else:
        require(isinstance(value, (float, int, D)) and math.isfinite(value), "工作簿中存在无效的数值")
        X.SubElement(c, S + "v").text = format(value, "f") if isinstance(value, D) else str(value)


def validate_archive(z):
    parts = z.infolist()
    require(0 < len(parts) <= 1600, "工作簿压缩条目过多。")
    require(len({p.filename.casefold() for p in parts}) == len(parts), "工作簿含重复组件。")
    require(sum(p.file_size for p in parts) <= 128 * 1024**2, "工作簿解压后超过 128 MiB，请拆分处理。")
    for item in parts:
        name = item.filename.lower()
        require(
            item.compress_type in (zipfile.ZIP_DEFLATED, zipfile.ZIP_STORED)
            and not item.flag_bits & 1
            and item.orig_filename == item.filename
            and not name.startswith("/")
            and "\\" not in name
            and ":" not in name
            and ".." not in name.split("/"),
            "不支持加密文件或无效工作簿路径。",
        )
        require(
            not (
                name.endswith(("vbaproject.bin", "vbadata.xml"))
                or name.startswith(("_xmlsignatures/", "xl/activex/", "xl/embeddings/", "xl/macrosheets/"))
            ),
            "不处理含宏、嵌入对象或数字签名的工作簿。",
        )
        require(item.file_size <= 48 * 1024**2, "单张工作表过大，请拆分处理。")
    require(
        "[Content_Types].xml" in z.namelist() and WP in z.namelist() and RP in z.namelist(),
        "不是有效的 XLSX 工作簿。",
    )
    types = xml(z.read(CP))
    main = [i.get("ContentType") for i in types if i.get("PartName") == "/" + WP]
    require(
        main == ["application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"]
        and not any(
            "vba" in i.get("ContentType", "").lower() or "macroenabled" in i.get("ContentType", "").lower()
            for i in types
        ),
        "请另存为不含宏的 .xlsx 文件。",
    )


class Packet:
    def __init__(self, path):
        self.path = Path(path)
        require(
            self.path.suffix.lower() == ".xlsx" and not self.path.name.startswith("~$"),
            "请输入完整的 .xlsx 文件",
        )
        self.parts = {}
        self.extra = {}
        self.drops = set()
        self.ss = []
        with zipfile.ZipFile(path) as z:
            ns = z.namelist()
            validate_archive(z)
            self.names = set(ns)
            base = xml(z.read(WP))
            rel = {x.get("Id"): x.get("Target") for x in xml(z.read(RP)) if x.get("TargetMode") != "External"}
            require(base.find(S + "sheets") is not None, "工作簿未使用标准 Excel XML 格式")
            self.sheets = {
                x.get("name"): posixpath.normpath(posixpath.join("xl", rel[x.get("{" + R + "}id")])).lstrip(
                    "/"
                )
                for x in base.find(S + "sheets")
            }
            require(
                len(self.sheets) <= 180
                and len(self.sheets) == len(base.find(S + "sheets"))
                and all(k in self.names and k.startswith("xl/worksheets/") for k in self.sheets.values()),
                "工作表数量超限或找不到工作表内容",
            )
            if "xl/sharedStrings.xml" in ns:
                self.ss = [strings(i) for i in xml(z.read("xl/sharedStrings.xml")) if i.tag == S + "si"]
            self.epoch1904 = base.find(S + "workbookPr") is not None and base.find(S + "workbookPr").get(
                "date1904"
            ) in ("1", "true")

    def find(self, *labels, optional=False):
        keys = set(key(x) for x in labels)
        hits = [k for k in self.sheets if key(k) in keys]
        if not hits and optional:
            return None
        require(len(hits) == 1, "未找到唯一的工作表 " + str(labels[0]))
        return hits[0]

    def part(self, path, touch=True):
        if path in self.parts:
            return self.parts[path]
        with zipfile.ZipFile(self.path) as z:
            el = xml(z.read(path))
        if touch:
            self.parts[path] = el
        return el

    def table(self, name, write=False):
        name = list(self.sheets)[name] if type(name) == int else name
        return Table(self, name, self.part(self.sheets[name], write))

    def recalc(self):
        el = self.part(WP)
        p = el.find(S + "calcPr")
        if p is None:
            p = X.Element(S + "calcPr")
            last = el.find(S + "definedNames")
            if last is None:
                last = el.find(S + "sheets")
            el.insert(list(el).index(last) + 1, p)
        p.set("fullCalcOnLoad", "1")
        p.set("calcMode", "auto")
        if "xl/calcChain.xml" in self.names:
            self.drops.add("xl/calcChain.xml")
            for root, attr in ((self.part(CP), "PartName"), (self.part(RP), "Target")):
                for x in list(root):
                    if x.get(attr, "").endswith("calcChain.xml"):
                        root.remove(x)

    def ranges(self, name, area=None, flt=None):
        idx = list(self.sheets).index(name)
        for x in self.part(WP).iter(S + "definedName"):
            if x.get("localSheetId") != str(idx):
                continue
            r = {"_xlnm.Print_Area": area, "_xlnm._FilterDatabase": flt}.get(x.get("name"))
            if r:
                x.text = (
                    "'"
                    + name.replace("'", "''")
                    + "'!"
                    + re.sub("([A-Z]+)([0-9]+)", lambda m: "$" + m[1] + "$" + m[2], r)
                )

    def save(self, dest):
        dest = Path(dest)
        require(not dest.exists(), "输出文件已存在，拒绝覆盖 " + dest.name)
        self.recalc()
        with (
            zipfile.ZipFile(self.path) as z,
            zipfile.ZipFile(dest, "x", compression=zipfile.ZIP_DEFLATED) as w,
        ):
            for meta in z.infolist():
                k = meta.filename
                if k not in self.drops:
                    w.writestr(k, dump(self.parts[k]) if k in self.parts else z.read(meta))
            for k, v in self.extra.items():
                require(k not in self.names, "重复的工作簿组件 " + k)
                w.writestr(k, v if isinstance(v, bytes) else dump(v))
        with zipfile.ZipFile(dest) as z:
            require(z.testzip() is None, "写入的文件未通过 ZIP 检查")
        require(set(self.sheets) <= set(Packet(dest).sheets), "丢失原有工作表")


class Table:
    def __init__(self, book, name, el):
        self.book = book
        self.name = name
        self.el = el
        self.body = el.find(S + "sheetData")
        require(self.body is not None, "无法读取工作表 " + name)
        self.rows = {int(r.get("r")): r for r in self.body}
        require(len(self.rows) == len(self.body), "表中行号重复。")
        self.cells = {}
        self.values = {}
        self.shared = {}
        self.formula_cells = set()
        for c in self.body.iter(S + "c"):
            a = c.get("r")
            require(
                a and a not in self.cells and re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]{0,6}", a),
                "工作表单元格坐标不合法或有重复。",
            )
            val = nodeval(c, book.ss)
            self.cells[a] = c
            if val is not None:
                self.values[a] = val
            f = c.find(S + "f")
            if f is not None:
                self.formula_cells.add(a)
                if f.get("t") == "shared" and f.text:
                    self.shared[f.get("si")] = (a, f.text)
        self.maxrow = max(self.rows, default=0)

    def formula(self, a):
        if a not in self.formula_cells:
            return ""
        f = self.cells[a].find(S + "f")
        if f.text:
            return f.text
        if f.get("t") == "shared":
            require(f.get("si") in self.shared, self.name + "!" + a + " 缺少共享公式起点")
            ori, s = self.shared[f.get("si")]
            return Translator("=" + s, origin=ori).translate_formula(a)[1:]
        return ""

    def read(self, a, default=None):
        return self.values.get(a, default)

    def coords(self, r):
        rr = self.rows.get(r)
        if rr is None:
            return {}
        return {
            letters(c.get("r")): self.values[c.get("r")]
            for c in rr.iter(S + "c")
            if c.get("r") in self.values
        }

    def ensure(self, a, style=None):
        if a not in self.cells:
            i = rn(a)
            r = self.rows.get(i)
            if r is None:
                r = X.Element(S + "row", r=str(i))
                self.rows[i] = r
                if i > self.maxrow:
                    self.body.append(r)
                    self.maxrow = i
                else:
                    self.body.insert(
                        next((j for j, x in enumerate(self.body) if int(x.get("r")) > i), len(self.body)), r
                    )
            n = num(letters(a))
            c = X.Element(S + "c", r=a)
            r.insert(
                next(
                    (j for j, v in enumerate(r) if v.tag == S + "c" and num(letters(v.get("r"))) > n), len(r)
                ),
                c,
            )
            self.cells[a] = c
        c = self.cells[a]
        if style is not None:
            c.set("s", str(style))
        return c

    def put(self, a, v):
        require(a not in self.formula_cells, f"{self.name}!{a} 含公式，停止覆盖")
        if self.read(a) == v:
            return
        emit(self.ensure(a), v)
        if v is None:
            self.values.pop(a, None)
        else:
            self.values[a] = v

    def result(self, a, v):
        require(a in self.formula_cells, f"{self.name}!{a} 缺少校验公式")
        emit(self.cells[a], v, cache=True)
        self.values[a] = v

    def focus(self, addr, top=None, zoom=80):
        v = self.el.find(S + "sheetViews/" + S + "sheetView")
        if v is None:
            return
        pane = v.find(S + "pane")
        if top:
            if pane is not None:
                pane.set("topLeftCell", top)
            else:
                v.set("topLeftCell", top)
        allsel = v.findall(S + "selection")
        if allsel:
            dest = allsel[-1]
            dest.set("activeCell", addr)
            dest.set("sqref", addr)
        v.set("zoomScale", str(zoom))

    def resize(self, extent, flt=None):
        node = self.el.find(S + "dimension")
        if node is not None:
            node.set("ref", extent)
        if flt:
            f = self.el.find(S + "autoFilter")
            if f is not None:
                f.set("ref", flt)
                for old in list(f):
                    f.remove(old)

    def source_rows(self):
        return {i: deepcopy(x) for i, x in self.rows.items()}

    def trim(self, start):
        for r in list(self.body):
            if int(r.get("r")) >= start:
                self.body.remove(r)
        self.rows = {i: x for i, x in self.rows.items() if i < start}
        self.maxrow = max(self.rows, default=0)
        self.cells = {a: c for a, c in self.cells.items() if rn(a) < start}
        self.values = {a: c for a, c in self.values.items() if rn(a) < start}
        self.formula_cells = {a for a in self.formula_cells if rn(a) < start}

    def addrow(self, base, index, values, formulas=None):
        require(index > self.maxrow and index <= 1048576, "表格行号重复或超出 Excel 上限")
        r = deepcopy(base) if base is not None else X.Element(S + "row")
        r.set("r", str(index))
        for prop in ("spans", "hidden", "collapsed"):
            r.attrib.pop(prop, None)
        cells = {letters(c.get("r")): c for c in r.findall(S + "c")}
        for c in list(r):
            r.remove(c)
        allkeys = set(cells) | set(values) | set(formulas or {})
        for k in sorted(allkeys, key=num):
            c = cells[k] if k in cells else X.Element(S + "c")
            a = k + str(index)
            c.set("r", a)
            v = values.get(k)
            f = (formulas or {}).get(k)
            emit(c, v, formula=f)
            r.append(c)
        self.body.append(r)
        self.maxrow = index
        return r


def assert_same(src, dst, names):
    with zipfile.ZipFile(src) as original, zipfile.ZipFile(dst) as written:
        for k in names:
            require(original.read(k) == written.read(k), "意外修改了 " + k)
