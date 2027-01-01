"""Append review, import log and conditional exception pages without rewriting legacy styles."""

import math
import unicodedata
from functools import lru_cache
from xml.etree import ElementTree as X

from openpyxl.utils import get_column_letter as col

from .expense_book import CP, CT, PK, RP, WP, R, S, emit, require
from .expense_paper import qname


class Decor:
    def __init__(self, book):
        self.b = book
        self.styles = book.part("xl/styles.xml")
        self.digits = {"money": "#,##0.00;[Red](#,##0.00);0.00;@", "int": "#,##0;[Red](#,##0);0;@"}
        fmts = self.styles.find(S + "numFmts")
        if fmts is None:
            fmts = X.Element(S + "numFmts")
            self.styles.insert(0, fmts)
        self.fmt = {"text": "0"}
        for name, pattern in self.digits.items():
            new = max([163] + [int(el.get("numFmtId")) for el in fmts]) + 1
            X.SubElement(fmts, S + "numFmt", numFmtId=str(new), formatCode=pattern)
            self.fmt[name] = str(new)
        fmts.set("count", str(len(fmts)))

    def add(self, container, name):
        dest = self.styles.find(S + container)
        n = len(dest)
        node = X.SubElement(dest, S + name)
        dest.set("count", str(n + 1))
        return node, str(n)

    @lru_cache(None)
    def font(self, color, strength, sz):
        parent, n = self.add("fonts", "font")
        X.SubElement(parent, S + "name", val="微软雅黑")
        X.SubElement(parent, S + "family", val="2")
        if strength:
            X.SubElement(parent, S + "b")
        X.SubElement(parent, S + "color", rgb="FF" + color)
        X.SubElement(parent, S + "sz", val=str(sz))
        return n

    @lru_cache(None)
    def fill(self, color):
        parent, n = self.add("fills", "fill")
        item = X.SubElement(parent, S + "patternFill", patternType="solid")
        X.SubElement(item, S + "fgColor", rgb="FF" + color)
        X.SubElement(item, S + "bgColor", indexed="64")
        return n

    @lru_cache(None)
    def style(self, variant="even", number="text", align="left", wrap=False):
        palette = {
            "title": ("102D45", "FFFFFF", True, 16),
            "headline": ("016D67", "FFFFFF", True, 11),
            "subtitle": ("EAF2F7", "2E536C", False, 10),
            "head": ("30536B", "FFFFFF", True, 10),
            "even": ("F4F8FB", "173248", False, 10),
            "odd": ("FFFFFF", "173248", False, 10),
            "amount": ("EAF5F6", "065F60", True, 10),
            "ok": ("DCF4ED", "006357", True, 10),
            "flag": ("FFF1D8", "934607", True, 10),
            "alert": ("FCE6DC", "963615", True, 10),
            "note": ("E6F0FB", "195985", True, 10),
            "link": ("EDF5FC", "115586", True, 10),
        }
        back, color, strength, sz = palette[variant]
        xf, n = self.add("cellXfs", "xf")
        xf.attrib.update(
            {
                "numFmtId": self.fmt[number],
                "fontId": self.font(color, strength, sz),
                "fillId": self.fill(back),
                "borderId": "0",
                "xfId": "0",
                "applyFill": "1",
                "applyNumberFormat": "1",
                "applyAlignment": "1",
                "applyFont": "1",
            }
        )
        al = X.SubElement(xf, S + "alignment", horizontal=align, vertical="center")
        if wrap:
            al.set("wrapText", "1")
        else:
            al.set("shrinkToFit", "1")
        if align != "center":
            al.set("indent", "1")
        return n

    def attach(self, root, name, active=False):
        b = self.b
        ws = b.part(WP)
        rels = b.part(RP)
        tabs = ws.find(S + "sheets")
        require(name not in b.sheets, "同名工作表已存在 " + name)
        id0 = max([int(i.get("sheetId")) for i in tabs] + [0]) + 1
        path = f"xl/worksheets/sheet{id0}.xml"
        while path in b.names or path in b.extra:
            id0 += 1
            path = f"xl/worksheets/sheet{id0}.xml"
        rels0 = {x.get("Id") for x in rels}
        rid = "rId" + str(len(rels0) + 1)
        while rid in rels0:
            rid = "rId" + str(int(rid[3:]) + 1)
        X.SubElement(rels, "{" + PK + "}Relationship", Id=rid, Target=path[3:], Type=R + "/worksheet")
        X.SubElement(
            b.part(CP),
            "{" + CT + "}Override",
            PartName="/" + path,
            ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
        )
        el = X.SubElement(tabs, S + "sheet", name=name, sheetId=str(id0))
        el.set("{" + R + "}id", rid)
        b.extra[path] = root
        if active:
            for vv in ws.iter(S + "workbookView"):
                vv.set("activeTab", str(len(tabs) - 1))
                vv.set("firstSheet", str(max(0, len(tabs) - 3)))
            for p in b.sheets.values():
                body = b.part(p, False)
                selected = body.findall(S + "sheetViews/" + S + "sheetView")
                if any(v.get("tabSelected") == "1" for v in selected):
                    for v in selected:
                        v.attrib.pop("tabSelected", None)
                    b.parts[p] = body


def measure(x):
    return sum(2 if unicodedata.east_asian_width(c) in ("F", "W") else 1 for c in str(x or ""))


class Page:
    def __init__(
        self, d, name, title, sub, widths, columns, bar, tone="087872", active=False, freeze=2, limit=None
    ):
        self.d = d
        self.label = name
        self.widths = widths
        self.merges = []
        self.links = []
        require(len(widths) == len(columns), "核对表列宽数量不符")
        self.n = len(widths)
        self.last = 0
        self.el = root = X.Element(S + "worksheet")
        props = X.SubElement(root, S + "sheetPr")
        X.SubElement(props, S + "tabColor", rgb="FF" + tone)
        X.SubElement(props, S + "pageSetUpPr", fitToPage="1")
        self.edge = X.SubElement(root, S + "dimension")
        view0 = X.SubElement(
            X.SubElement(root, S + "sheetViews"),
            S + "sheetView",
            showGridLines="0",
            workbookViewId="0",
            zoomScale="80",
        )
        if active:
            view0.set("tabSelected", "1")
        cell = col(freeze + 1) + "5"
        X.SubElement(
            view0,
            S + "pane",
            xSplit=str(freeze),
            ySplit="4",
            topLeftCell=cell,
            state="frozen",
            activePane="bottomRight",
        )
        for pane, a in [("topRight", col(freeze + 1) + "1"), ("bottomLeft", "A5"), ("bottomRight", cell)]:
            X.SubElement(view0, S + "selection", pane=pane, activeCell=a, sqref=a)
        X.SubElement(root, S + "sheetFormatPr", defaultRowHeight="23")
        cols = X.SubElement(root, S + "cols")
        for i, w in enumerate(widths, 1):
            X.SubElement(cols, S + "col", min=str(i), max=str(i), width=str(w), customWidth="1")
        self.body = X.SubElement(root, S + "sheetData")
        self.active = active
        # Keep captions within the first visible screen on wide sheets.
        stop = limit or next((j for j in range(2, self.n + 1) if sum(widths[:j]) >= 137), self.n)
        for j, text, style, ht in [
            (1, title, "title", 35),
            (2, sub, "subtitle", 36),
            (3, bar, "headline", 26),
        ]:
            self.add([text] + [None] * (self.n - 1), variant=style, ht=ht, wr={1} if j == 2 else set())
            self.merges.append(f"A{j}:{col(stop)}{j}")
        self.add(columns, variant="head", ht=34, ct=set(range(1, self.n + 1)), wr=set(range(1, self.n + 1)))

    def add(self, values, variant=None, ht=0, mn=(), ct=(), wr=(), ints=(), high=None, form=None, links=None):
        require(len(values) == self.n, "写入工作表列数不符 " + self.label)
        index = self.last + 1
        h = ht or max(
            [23] + [18 * math.ceil(measure(values[j - 1]) / max(self.widths[j - 1] - 4, 5)) + 8 for j in wr]
        )
        require(index <= 1048576, "明细超出 Excel 行数上限")
        r = X.SubElement(self.body, S + "row", r=str(index), ht=str(min(409, h)), customHeight="1")
        for j, v in enumerate(values, 1):
            address = col(j) + str(index)
            kind = (high or {}).get(j, variant or ("odd" if index % 2 else "even"))
            fmt = "money" if j in mn else ("int" if j in ints else "text")
            al = "center" if j in ct else "right" if j in mn or j in ints else "left"
            if links and links.get(j):
                self.links.append((address, links[j]))
                kind = "link"
            st = self.d.style(kind, fmt, al, j in wr)
            c = X.SubElement(r, S + "c", r=address, s=st)
            emit(c, v, formula=(form or {}).get(j))
        self.last = index
        return index

    def finish(self):
        self.edge.set("ref", f"A1:{col(self.n)}{self.last}")
        if self.last >= 5:
            X.SubElement(self.el, S + "autoFilter", ref=f"A4:{col(self.n)}{self.last}")
        merge = X.SubElement(self.el, S + "mergeCells", count=str(len(self.merges)))
        for ref in self.merges:
            X.SubElement(merge, S + "mergeCell", ref=ref)
        if self.links:
            box = X.SubElement(self.el, S + "hyperlinks")
            for addr, dest in self.links:
                X.SubElement(box, S + "hyperlink", ref=addr, location=dest)
        X.SubElement(
            self.el,
            S + "pageMargins",
            left="0.3",
            right="0.3",
            top="0.5",
            bottom="0.5",
            header="0.2",
            footer="0.2",
        )
        X.SubElement(
            self.el, S + "pageSetup", orientation="landscape", paperSize="8", fitToWidth="1", fitToHeight="0"
        )
        self.d.attach(self.el, self.label, self.active)


def report(ctx, sim=False):
    d = Decor(ctx.book)
    prefix = "【模拟】" if sim else ""
    stats = list(ctx.units.values())
    numok = sum(u.sealed for u in stats)
    year = ctx.year
    amount_rows = sum(len(u.states[year].lines) for u in stats)
    diff = len([u for u in stats if any(st.status == "有差异" for st in u.states.values())])
    pending = len([u for u in stats if any(st.check is None for st in u.states.values())])
    bar = f"共 {len(stats)} 家    /    已写回 {numok} 份过程表    /    本期 {amount_rows:,} 笔    /    金额有差异 {diff} 家    /    待核实 {pending} 家"
    status = bar + ("    /    请查看差异表" if ctx.issues else "    /    等待过程表" if getattr(ctx, "paper_only", False) else "    /    本次核对相符")
    summary = Page(
        d,
        "主体核对",
        prefix + f"管理费用   /   {year} 年 1—{ctx.end} 月与 {year - 1} 年比较期",
        "每行核对一家公司、一个年度。金额单位为元。蓝色单元格可跳转至原底稿。利润表和 Notes 以生成时的已保存值为准，修改数据后请重新运行。",
        [28, 11, 13, 18, 19, 19, 19, 19, 18, 18, 19, 33, 24, 21, 23, 19, 22, 23, 25],
        [
            "核算主体",
            "年度",
            "笔数",
            "核对结论",
            "底稿审定数",
            "PL 审定数",
            "Notes 明细",
            "明细 Check",
            "汇总 Check",
            "未审差异",
            "调整差异",
            "对应过程表",
            "Notes 范围",
            "明细 / 汇总校验",
            "PL 未审 / 审定",
            "报表核对",
            "披露表",
            "附注披露",
            "匹配依据",
        ],
        status,
        active=True,
        freeze=2,
        limit=9,
    )
    raw = Page(
        d,
        "处理明细",
        prefix + "纳入明细   /   源行与分类依据",
        "保留原借方符号。每笔的分类和金额均可追溯至序时账行或底稿比较期原行。点击底稿行号查看对应分录。原账摘要按文本写入。",
        [27, 11, 18, 23, 16, 17, 20, 20, 18, 18, 38, 30, 46],
        [
            "核算主体",
            "年度",
            "底稿行号",
            "来源位置",
            "月 / 日",
            "凭证号",
            "相关账户",
            "披露明细",
            "未审数",
            "审定数",
            "科目全称",
            "分类依据",
            "摘要",
        ],
        "按主体与年度筛选，核查分类、金额、来源位置和调整记录。",
        tone="235184",
    )
    exc = Page(
        d,
        "范围说明",
        prefix + "未纳入记录   /   截止期、方向和结转",
        "保留每条未纳入的记录，不以贷方结转冲减借方。来源中的非结转贷方、缺失主体和无效金额需要另行核实。金额单位为元。",
        [27, 10, 10, 22, 21, 18, 18, 22, 58],
        ["核算主体", "年度", "月份", "处理原因", "相关账户", "借方金额", "贷方金额", "来源位置", "原账摘要"],
        f"本期截止 {year} 年 {ctx.end} 月末    /    比较期不套用本期的截止月份    /    各主体分别核验",
        tone="587184",
    )
    trace = {}
    summary_rows = {}
    for idx, u in enumerate(stats):
        for yr, s in u.states.items():
            rr = summary.last + 1
            off = 0 if yr == year else 1
            pc = col(4 + off)
            rc = col(10 + off)
            pre = s.before - s.pl_raw if s.check is not None else None
            adj = s.adjustment - (s.pl_final - s.pl_raw) if s.check is not None else None
            verdict = s.status if s.check is not None else "待核实"
            if s.missing and s.lines and any(not l.cat for l in s.lines):
                verdict = "待分类"
            summary_row = summary.add(
                [
                    u.name,
                    yr,
                    len(s.lines),
                    verdict,
                    s.final if s.lines else None,
                    s.pl_final,
                    s.detail,
                    s.check,
                    s.check2,
                    pre,
                    adj,
                    u.ref() or "未关联",
                    getattr(u, "section", "未写入") if s.check is not None else "该年度未写入",
                    (s.chk1 + " / " + s.chk2) if s.check is not None else None,
                    (s.rawref + " / " + s.plref) if s.plref else None,
                    "第 " + str(u.recrow) + " 行",
                    f"{pc}{u.disc_head + 1}:{pc}{u.disc_head + 19}",
                    f"{pc}{u.tag_top + 3}:{pc}{u.tag_top + 21}",
                    u.match or "待确认",
                ],
                mn=set(range(5, 12)),
                ct={2, 3, 4, 13, 14, 15, 16, 17, 18},
                wr={1, 12, 13, 19},
                ht=max(
                    42, 17 * math.ceil(measure(u.name) / 23) + 9, 18 * math.ceil(measure(u.ref()) / 28) + 8
                ),
                high={
                    4: "ok" if verdict == "相符" else "alert" if verdict == "有差异" else "flag",
                    **{
                        k: "alert" if v else "ok"
                        for k, v in [(8, s.check), (9, s.check2), (10, pre), (11, adj)]
                        if v is not None
                    },
                },
                form=({5: qname(ctx.labels["05-报表核对"]) + rc + str(u.recrow)} if s.lines else {})
                | (
                    {
                        8: f"ROUND(G{rr}-F{rr},2)",
                        10: qname(ctx.labels["05-报表核对"]) + col(8 + off) + str(u.recrow),
                        11: f"ROUND(E{rr}-F{rr}-J{rr},2)",
                    }
                    if s.check is not None
                    else {}
                ),
                links={
                    16: qname(ctx.labels["05-报表核对"]) + "C" + str(u.recrow),
                    17: qname(ctx.labels["02-披露表"]) + pc + str(u.disc_head),
                    18: qname(ctx.labels["99-附注披露（勿动）"]) + pc + str(u.tag_top + 2),
                },
            )
            summary_rows[u.name, yr] = summary_row
            for ln in s.lines:
                trace[u.name, yr, ln.src] = qname("处理明细") + "D" + str(raw.last + 1)
                raw.add(
                    [
                        u.name,
                        yr,
                        ln.paper_row,
                        ln.src,
                        (
                            str(ln.month) + " 月 " + (str(ln.day) + " 日" if ln.day else "")
                            if ln.month
                            else "全年"
                        ),
                        ln.number,
                        ln.account,
                        ln.cat or "待确认",
                        ln.before,
                        ln.final,
                        ln.full,
                        ln.method,
                        ln.text,
                    ],
                    mn={9, 10},
                    ct={2, 3, 5},
                    wr={1, 4, 7, 8, 11, 12, 13},
                    high={8: "flag"} if not ln.cat else {},
                    links={3: qname(ctx.labels["03-序时账"]) + "B" + str(ln.paper_row)},
                )
        for y, src, note, desc, dr, cr, ac, m in u.rejected:
            trace[u.name, y, src] = qname("范围说明") + "H" + str(exc.last + 1)
            exc.add(
                [u.name, y, m or None, note, ac, dr, cr, src, desc],
                ct={2, 3, 4},
                mn={6, 7},
                wr={1, 5, 8, 9},
                high={4: "flag" if note != "结转贷方" else "note"},
            )
    if exc.last == 4:
        exc.add(["本次无排除行"] + [None] * 8, ht=26)
    summary.finish()
    raw.finish()
    exc.finish()
    if ctx.issues:
        tab = Page(
            d,
            "差异表",
            prefix + "差异表   /   管理费用勾稽复核",
            "差额按左侧减右侧计算。未审差额加调整差额等于审定差额。不同层次可能源自同一笔差异，不可累加。空白表示缺少可比数据。",
            [27, 11, 21, 18, 18, 18, 52, 41, 43, 47],
            [
                "核算主体",
                "年度",
                "核对环节",
                "左侧金额",
                "右侧金额",
                "差额",
                "来源说明",
                "文件与单元格",
                "核对依据或待查线索",
                "建议复核动作",
            ],
            "点击蓝色依据跳转复核。同额仅作线索。明细 Check = Notes 明细 − PL 审定数，汇总 Check = Notes 汇总 − Notes 明细。",
            tone="C46B2E",
            limit=7,
        )
        for issue in ctx.issues:
            rr = tab.last + 1
            item = issue.item
            ft = {6: f"ROUND(D{rr}-E{rr},2)"} if issue.left is not None and issue.right is not None else {}
            dest = trace.get((issue.company, issue.year, issue.source)) if issue.source else None
            if not dest and "Check" in item and (issue.company, issue.year) in summary_rows:
                dest = (
                    qname("主体核对")
                    + ("H" if item == "明细 Check" else "I")
                    + str(summary_rows[issue.company, issue.year])
                )
            tab.add(
                [
                    issue.company,
                    issue.year,
                    item,
                    issue.left,
                    issue.right,
                    issue.delta,
                    issue.reason,
                    issue.position,
                    issue.evidence,
                    issue.action,
                ],
                mn={4, 5, 6},
                ct={2, 3},
                wr={1, 3, 7, 8, 9, 10},
                high={3: "alert" if "Check" in item else "flag", 6: "alert" if issue.delta else "flag"},
                form=ft,
                links={9: dest} if dest else {},
            )
        tab.finish()

    if getattr(ctx, "suggestions", None):
        if getattr(ctx, "infer", False):
            ai = Page(
                d,
                "AI 分类建议",
                prefix + "管理费用分类草稿   /   待人工复核",
                "依据任务要求、底稿披露项目、可用的比较期记录及序时账摘要判断。重点复核项存在口径不清或资料不足。金额相符不代表分类正确。",
                [28, 23, 22, 12, 18, 17, 56, 38],
                ["核算主体", "相关账户", "建议披露明细", "笔数", "审定金额", "复核提示", "分类依据", "来源示例"],
                f"共 {len(ctx.suggestions)} 项，重点复核 {sum(r[5] == '重点复核' for r in ctx.suggestions)} 项。核对后可在任务要求中补充口径并重新执行，新增分录未签署审计结论。",
                tone="C47E2B",
            )
            for row in sorted(ctx.suggestions, key=lambda r: r[5] != "重点复核"):
                ai.add(list(row), wr={1, 2, 3, 7, 8}, mn={5}, ct={4, 6}, high={6: "flag"} if row[5] == "重点复核" else {})
            ai.finish()
            return
        ai = Page(
            d,
            "AI 分类建议",
            prefix + "DeepSeek 辅助分类   /   请逐项复核",
            "仅列示本次未匹配本地规则、尝试使用 deepseek-flash 的科目。已采用的分类仍需人工确认。无法确定的项目不写入对应过程表。",
            [28, 27, 24, 12, 64],
            ["核算主体", "相关账户", "建议披露明细", "笔数", "简要依据"],
            "金额对平不代表分类正确。请将确认后的口径补入本地规则，再用源文件重新运行。",
            tone="C47E2B",
        )
        for row in ctx.suggestions:
            ai.add(list(row), wr={1, 2, 3, 5}, ct={4}, high={3: "flag"})
        ai.finish()
