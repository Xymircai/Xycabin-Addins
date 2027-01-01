"""Match legal entities, locate expense disclosure blocks and validate their original formula contracts."""

from __future__ import annotations

import re
import unicodedata
import zipfile
from collections import Counter, defaultdict
from xml.etree import ElementTree as X

from openpyxl.utils import column_index_from_string as num
from openpyxl.utils import get_column_letter as col

from .expense_book import (
    CENTS,
    ZERO,
    D,
    Packet,
    Problem,
    S,
    assert_same,
    clean,
    key,
    letters,
    money,
    require,
    rn,
    rounded,
)
from .expense_ledger import Issue


def canonical(raw):
    label = key(raw)
    return re.sub(r"^([a-z])(?:公司|有限公司)$", r"\1", label)


def stripped(path):
    n = unicodedata.normalize("NFKC", clean(path.stem))
    n = re.sub(r"^!?\s*\d{1,4}[-._]\d{1,4}[-._\s]+", "", n)
    n = re.sub(r"(?:[-_ ·]*(?:修改前|填写前|未填写|待填写|模板|未填|过程表|模拟))+$", "", n).strip(" -_")
    return n


def head_identity(p):
    x = p.find("Lead", optional=True)
    if not x:
        return "", [], []
    lead = p.table(x)
    labels = defaultdict(list)
    for i in sorted(lead.rows)[:8]:
        for c, v in lead.coords(i).items():
            k = key(v)
            if k in ["公司全称", "公司简称", "核算主体", "单位名称", "序号", "索引号", "公司编码"]:
                value = clean(lead.read(c + str(i + 1)))
                if value and value[0] != "#":
                    labels[k].append(value)
        if labels.get("公司全称") or labels.get("公司简称") or labels.get("核算主体"):
            break
    return (
        next(iter(labels["序号"] + labels["索引号"] + labels["公司编码"]), ""),
        labels["公司全称"] + labels["核算主体"] + labels["单位名称"],
        labels["公司简称"],
    )


def codekey(v):
    return key(v).strip("!_- ").replace(".", "-")


def locate_files(ctx, files):
    bycode = defaultdict(set)
    lookup = defaultdict(set)
    for uid, u in ctx.units.items():
        if u.code:
            bycode[codekey(u.code)].add(uid)
        for s in [u.name] + [a for a, b in ctx.ids.items() if b == uid]:
            lookup[canonical(s)].add(uid)
    selected = defaultdict(set)
    for uid, entry in ctx.cfg.items():
        if entry.get("B"):
            selected[key(entry["B"])].add(uid)
    offered = defaultdict(list)

    def record(file, msg, advice, evid=""):
        ctx.extra.append(
            Issue("未关联过程表", "—", "文件对应待确认", file.name, None, None, None, msg, advice, evid)
        )

    names = Counter(key(f.name) for f in files)
    seen = set()
    for f in files:
        try:
            if names[key(f.name)] > 1:
                record(f, "重复的过程表文件名。", "保留唯一的文件名后再运行。")
                continue
            p = Packet(f)
            code, full, alias = head_identity(p)
            base = stripped(f)
            filelabels = {base}
            for s in ["本部单体", "本部", "单体"]:
                if base.endswith(s) and len(base) > len(s):
                    filelabels.add(base[: -len(s)])
            filehits = {k for s in filelabels for k in lookup.get(canonical(s), ())}
            headerhits = {k for s in full + alias for k in lookup.get(canonical(s), ())}
            idhits = bycode.get(codekey(code), set()) if code else set()
            configured = selected.get(key(f.name), set())
            probes = [x for x in [filehits, headerhits, idhits, configured] if x]
            matches = set.union(*probes) if probes else set()
            if len(matches) != 1:
                record(
                    f,
                    "文件名、内部主体、编号或指定关系不唯一。"
                    if matches
                    else "无法从文件名、内部主体或对应表唯一识别公司。",
                    "核对文件名与 Lead 页，请使用与序时账一致的公司名称。",
                    "内部主体 " + ("、".join(full + alias) or "无") + " / 文件主体 " + base,
                )
                continue
            uid = next(iter(matches))
            u = ctx.units[uid]
            target = ctx.cfg.get(uid, {}).get("B")
            if target and key(target) != key(f.name):
                record(f, "同一公司已指定其他过程表。", "每家公司只选择一份对应期间的过程表。", u.name)
                continue
            strong = [
                nm
                for nm in full
                if key(nm)
                not in ("本部", "本部单体", "公司全称", "公司", "单体", "集团", "公司名称", "单位名称", "-")
            ]
            if any(uid not in lookup.get(canonical(n), ()) for n in strong):
                record(
                    f,
                    "Lead 公司全称与已选主体不一致。",
                    "请确认 Lead 与序时账中的主体一致，核实名称或别名。",
                    " / ".join(strong) + " ≠ " + u.name,
                )
                continue
            if not (filehits or headerhits or configured):
                record(f, "仅编号相同，缺少名称依据。", "请使用包含准确公司名称的文件名。", code)
                continue
            if not (filehits or configured) and re.fullmatch(
                r"!?\d{1,4}[-._]\d{1,4}[-._\s]+.+", unicodedata.normalize("NFKC", clean(f.stem))
            ):
                record(f, "编号文件中的名称与主体不符。", "核对公司名称，修正文件名后重试。", base)
                continue
            if (
                code
                and u.code
                and codekey(code) != codekey(u.code)
                and re.fullmatch(r"\d+[-.]\d+", codekey(code))
                and re.fullmatch(r"\d+[-.]\d+", codekey(u.code))
            ):
                record(f, "Lead 中的单体编号与底稿或配置不一致。", "核实编号后重试。", code + " / " + u.code)
                continue
            ident = " + ".join(
                s
                for s, b in [
                    ("指定文件", configured),
                    ("文件名", filehits),
                    ("Lead 主体", headerhits),
                    ("主体编号", idhits),
                ]
                if b
            )
            offered[uid].append((f, ident, code))
        except (Problem, KeyError, OSError, zipfile.BadZipFile, X.ParseError) as err:
            record(f, "过程表无法读取。", "请提供可打开的未加密 .xlsx 工作簿。", str(err)[:180])
    for uid, u in ctx.units.items():
        options = offered.get(uid, [])
        if len(options) != 1:
            u.issue(
                "全部",
                "缺少匹配过程表" if not options else "多份过程表匹配同一主体",
                "主体对应",
                "没有可安全写入的唯一过程表。",
                "每家公司保留一份过程表，核实文件名、公司全称及别名。",
                "、".join(x[0].name for x in options),
            )
            continue
        path, reason, code = options[0]
        require(path.resolve() not in seen, "同一过程表不可复用给两家公司")
        seen.add(path.resolve())
        u.file = path
        u.match = reason
        if not u.code and code:
            u.code = "！" + codekey(code)
    ranks = {uid: i for i, uid in enumerate(ctx.cfg)}
    ctx.units = dict(
        sorted(
            ctx.units.items(),
            key=lambda pair: (ranks.get(pair[0], len(ranks)), not pair[1].code, key(pair[1].code), pair[0]),
        )
    )


def only(seq, where):
    seq = list(seq)
    require(len(seq) == 1, where + " 需要唯一匹配，实际 " + str(len(seq)) + " 处")
    return seq[0]


def expr(s):
    t = re.sub(r"[\s$']", "", s).upper().replace("_XLFN.", "")
    return t.removeprefix("=")


def verify_f(tab, addr, forms):
    raw = tab.formula(addr)
    ok = {expr(t) for t in forms}
    require(
        expr(raw) in ok,
        tab.name + "!" + addr + " 公式与该行标题或年度不一致。请复核 " + (raw[:90] if raw else "原公式缺失"),
    )


def ischeck(s):
    t = key(s).strip("【】()[]<>：: ")
    return t in ("check", "校验", "核对", "检查", "差额", "检查差额", "差异", "勾稽检查", "勾稽", "校验值")


def dated(v):
    a = re.fullmatch(r"((?:19|20)\d{2})(?:年度|年|年末|年度金额|年度发生额)?", key(v))
    return int(a[1]) if a else None


def normtitle(s):
    return (
        re.sub(r"^(?:[（(]?[一二三四五六七八九十百0-9]+[）)、.．\s]+|[加减]:)+", "", clean(s))
        .strip()
        .rstrip(":")
    )


class Section:
    def __init__(self, p, ctx):
        self.p = p
        self.t = t = p.table(p.find("Notes"), True)
        self.pl = pl = p.table(p.find("PL"))
        self.cats = ctx.cats
        require(
            t.el.find(S + "sheetProtection") is None, "Notes 有工作表保护，未写入。请提供允许填写的工作簿。"
        )
        heads = []
        for a, v in t.values.items():
            if normtitle(v) != "管理费用":
                continue
            r = rn(a)
            for i in range(r + 1, r + 5):
                d = t.coords(i)
                if "披露明细" in map(clean, d.values()) and "项目" in map(clean, d.values()):
                    heads.append((r, i, letters(a)))
        self.title, self.head, self.b = only(heads, "Notes 管理费用标题和明细列标题")
        hd = t.coords(self.head)
        self.a = only((c for c, v in hd.items() if clean(v) == "披露明细"), "Notes 披露明细列")
        self.project = only((c for c, v in hd.items() if clean(v) == "项目"), "Notes 项目列")
        self.b = self.project

        def at(r):
            return t.read(self.b + str(r))

        def nextone(start, lim, predicate, what):
            for i in range(start, min(t.maxrow + 1, start + lim)):
                if predicate(at(i)):
                    return i
            raise Problem("在 Notes 第 " + str(start) + " 行后未找到" + what)

        self.total = nextone(self.head + 1, 200, lambda s: key(s) in ("合计", "总计"), "明细合计")
        self.check = nextone(self.total + 1, 4, ischeck, "明细校验行")
        self.h2 = nextone(self.check + 1, 5, lambda s: key(s) == "披露明细", "汇总标题")
        self.sub = nextone(self.h2 + 1, 200, lambda s: key(s) in ("合计", "总计"), "汇总合计")
        self.check2 = nextone(self.sub + 1, 4, ischeck, "汇总校验行")
        self.end = self.check2 + 1 if key(at(self.check2 + 1)) == "管理费用率" else self.check2
        require(
            self.total - self.head - 1 >= len(ctx.cats) and self.sub - self.h2 - 1 >= len(ctx.cats),
            "Notes 管理费用可用行数不足",
        )
        self.columns = {}
        for y in ctx.year, ctx.year - 1:
            c = only((c for c, v in hd.items() if dated(v) == y), f"Notes 明细表头 {y} 年度")
            require(dated(t.read(c + str(self.h2))) == y, f"Notes 两段表头未对齐 {c}{self.h2}")
            self.columns[y] = c
        rows = {rn(a) for a, v in pl.values.items() if normtitle(v) == "管理费用"}
        self.plrow = only(rows, "PL 管理费用行")
        self.refs = {}
        for yr, c in self.columns.items():
            self.refs[yr] = {}
            for kind in ["未审数", "审定数"]:
                targets = {
                    letters(a)
                    for a, v in pl.values.items()
                    if rn(a) < self.plrow and re.fullmatch(str(yr) + "(?:年度|年)?" + kind, key(v))
                }
                pc = only(targets, "PL " + str(yr) + kind + "列")
                self.refs[yr][kind] = pc + str(self.plrow)
            pc = self.refs[yr]["审定数"]
            v1 = f"{c}{self.total}-PL!{pc}"
            v2 = f"{c}{self.sub}-{c}{self.total}"
            for i, expr0 in [(self.check, v1), (self.check2, v2)]:
                verify_f(t, c + str(i), [expr0, f"ROUND({expr0},2)"])
            for i, low in [(self.total, self.head + 1), (self.sub, self.h2 + 1)]:
                base = f"SUM({c}{low}:{c}{i - 1})"
                verify_f(t, c + str(i), [base, f"ROUND({base},2)"])
            rang = f"{c}{self.head + 1}:{c}{self.total - 1}"
            crit = f"{self.a}{self.head + 1}:{self.a}{self.total - 1}"
            for r in range(self.h2 + 1, self.sub):
                base = f"SUMIFS({rang},{crit},{self.b}{r})"
                other = f"SUMIF({crit},{self.b}{r},{rang})"
                verify_f(t, c + str(r), [base, other, f"ROUND({base},2)", f"ROUND({other},2)"])

    def getpl(self, yr, kind):
        a = self.refs[yr][kind]
        p = self.pl
        v = money(p.read(a), "PL!" + a, False)
        formula = expr(p.formula(a))
        match = re.fullmatch(r"([A-Z]+[0-9]+)([+-])([A-Z]+[0-9]+)([+-])([A-Z]+[0-9]+)", formula)
        if match and kind == "审定数":
            d, g, h, j, k = match.groups()
            l = money(p.read(d), "PL!" + d, False)
            for op, r in [(g, h), (j, k)]:
                l += money(p.read(r), "PL!" + r, False) * (1 if op == "+" else -1)
            require(abs(l - v) < CENTS, "PL!" + a + " 审定金额与本行未审数及借贷调整不符，请重算保存。")
        return v

    def apply(self, u):
        t = self.t
        for yr, state in u.states.items():
            c = self.columns[yr]
            state.plref = self.refs[yr]["审定数"]
            state.rawref = self.refs[yr]["未审数"]
            state.chk1 = c + str(self.check)
            state.chk2 = c + str(self.check2)
            state.target = f"{c}{self.head + 1}:{c}{self.total - 1}"
            state.detailref = c + str(self.total)
            state.recapref = c + str(self.sub)
            try:
                state.pl_raw = self.getpl(yr, "未审数")
                state.pl_final = self.getpl(yr, "审定数")
            except Problem as err:
                # A missing comparative balance must not stop writing the independently verified year.
                if not state.missing:
                    raise
                u.issue(
                    yr,
                    "未核年度的利润表待复核",
                    u.ref() + " / PL",
                    str(err),
                    "补齐该年度数据并重新计算过程表。",
                )
        # Reuse row labels only if another year with existing data must remain intact.
        active = [y for y, s in u.states.items() if not s.missing]
        if not active:
            return False
        other_cols = [c for c, v in t.coords(self.head).items() if dated(v) and dated(v) not in active]
        other_data = any(
            t.read(c + str(i)) not in (None, "", ZERO) or (c + str(i)) in t.formula_cells
            for c in other_cols
            for i in range(self.head + 1, self.total)
        )
        changes = {}

        def write(c, r, v):
            a = c + str(r)
            if t.read(a) == v:
                return
            t.put(a, v)
            changes[a] = v

        def cache(a, v):
            t.result(a, v)
            changes[a] = v

        detrows = list(range(self.head + 1, self.total))
        sumrows = list(range(self.h2 + 1, self.sub))
        if other_data:
            # Do not repurpose rows of a pre-existing period with more granular labels.
            # A nil category needs no extra Notes row when there is limited space.
            needed = [cat for cat in self.cats if any(u.states[yr].group[cat] for yr in active)]

            def reserve(rows, lab, detail):
                labels = defaultdict(list)
                for r in rows:
                    labels[clean(t.read(lab + str(r)))].append(r)
                unused = [
                    r
                    for r in labels[""]
                    if not detail
                    or (
                        not t.read(self.project + str(r))
                        and all(t.read(cc + str(r)) in (None, "", ZERO) for cc in other_cols)
                    )
                ]
                used = {}
                for cat in needed:
                    available = [r for r in labels[cat] if not detail or not t.read(self.project + str(r))]
                    if not detail:
                        require(len(available) <= 1, "汇总区重复的披露项目 " + cat)
                    if not available:
                        if not detail:
                            require(
                                not any(
                                    clean(t.read(self.a + str(row))) == cat
                                    and any(t.read(k + str(row)) not in (None, "", ZERO) for k in other_cols)
                                    for row in detrows
                                ),
                                "原年度含有未列入汇总的明细，不能改变原汇总口径 " + cat,
                            )
                        require(unused, "其他年度已有数据，保留历史行后无足够空行安放 " + cat)
                        available = [unused.pop(0)]
                    used[cat] = available[0]
                return used

            drows = reserve(detrows, self.a, True)
            srows = reserve(sumrows, self.b, False)
        else:
            drows = {k: detrows[ix] for ix, k in enumerate(self.cats)}
            srows = {k: sumrows[ix] for ix, k in enumerate(self.cats)}
        dra = {i: k for k, i in drows.items()}
        sra = {i: k for k, i in srows.items()}
        for i in detrows:
            if i in dra or not other_data:
                write(self.a, i, dra.get(i))
                write(self.project, i, None)
        for i in sumrows:
            if i in sra or not other_data:
                write(self.b, i, sra.get(i))
        for year in active:
            state = u.states[year]
            c = self.columns[year]
            stop = max([self.head, *dra] + [i for i in detrows if t.read(c + str(i)) not in (None, "", ZERO)])
            for i in detrows:
                if i in dra:
                    write(c, i, state.group[dra[i]])
                elif i <= stop:
                    write(c, i, None)
            sums = defaultdict(lambda: ZERO)
            for i in detrows:
                lab = clean(t.read(self.a + str(i)))
                v = money(t.read(c + str(i)), f"Notes!{c}{i}")
                sums[lab] += v
            detail = sum(sums.values(), ZERO)
            require(detail == state.final, "写入的明细不等于底稿审定数")
            recap = ZERO
            for i in sumrows:
                label = clean(t.read(self.b + str(i)))
                v = sums[label] if label else ZERO
                cache(c + str(i), v)
                recap += v
            check = rounded(detail - state.pl_final)
            check2 = rounded(recap - detail)
            state.detail = detail
            state.recap = recap
            state.check = check
            state.check2 = check2
            cache(state.detailref, detail)
            cache(state.recapref, recap)
            cache(state.chk1, check)
            cache(state.chk2, check2)
            state.status = "有差异" if (check or check2 or state.before != state.pl_raw) else "相符"
            if self.end != self.check2:
                dest = c + str(self.end)
                ref = re.search(r"/PL!([A-Z]+\d+)", expr(t.formula(dest)))
                if ref and c + str(self.sub) in expr(t.formula(dest)):
                    d = self.pl.read(ref[1])
                    if d is None or isinstance(d, D):
                        cache(dest, rounded(recap / d) if d else "")
            # Blank summary rows from the old template stay blank in the criterion column.
            # Recalculate standard, same-row comparisons for the affected years.
            for i in sumrows:
                for k in t.coords(self.h2):
                    a = k + str(i)
                    f = expr(t.formula(a))
                    pair = re.fullmatch(r'IFERROR\(\(([A-Z]+[0-9]+)-([A-Z]+[0-9]+)\)/\2,""\)', f)
                    if pair:
                        p0 = t.read(pair[1], ZERO)
                        p1 = t.read(pair[2], ZERO)
                        if isinstance(p0, D) and isinstance(p1, D):
                            cache(a, (p0 - p1) / p1 if p1 else "")
        for k in t.coords(self.title):
            a0 = k + str(self.title)
            reg = re.fullmatch(
                r"SUM\(([A-Z]+)"
                + str(self.check)
                + ":([A-Z]+)"
                + str(self.check)
                + r",(?:\1)"
                + str(self.check2)
                + r":(?:\2)"
                + str(self.check2)
                + r"\)",
                expr(t.formula(a0)),
            )
            if reg:
                cells = [
                    t.read(col(c) + str(r), ZERO)
                    for c in range(num(reg[1]), num(reg[2]) + 1)
                    for r in [self.check, self.check2]
                ]
                if all(isinstance(x, D) for x in cells):
                    cache(a0, sum(cells, ZERO))
        for nm in self.p.sheets:
            if key(nm).startswith("word附注"):
                mirror = self.p.table(nm, True)
                for a1, v in changes.items():
                    if expr(mirror.formula(a1)) == "NOTES!" + a1:
                        mirror.result(a1, ZERO if v is None else v)
        first = self.columns[active[0]]
        t.focus(
            first + str(min(drows.values(), default=self.head + 1)),
            col(num(self.b) + 1) + str(self.title),
            70,
        )
        self.changes = changes
        return True


def explain_gap(unit, st):
    yr = st.year
    if st.check is None:
        return
    place = lambda addr: unit.ref() + " / " + addr
    pre = rounded(st.before - st.pl_raw)
    post = rounded(st.final - st.pl_final)
    adj = rounded(st.adjustment - (st.pl_final - st.pl_raw))
    require(rounded(pre + adj) == post == st.check, "未审差异与调整差异不能还原审定差额")
    if pre:
        note = f"底稿未审数与 PL!{st.rawref} 相差 {pre:,.2f} 元。"
        outside = [(m, a, r) for y, r, w, d, a, b, k, m in unit.rejected if y == yr and w == "期外" and a]
        clues = []
        source = ""
        if outside and -pre == sum(a for m, a, r in outside):
            months = "、".join(str(m) for m in sorted({t[0] for t in outside}))
            clues.append(
                f"{months} 月期外借方合计 {-pre:,.2f} 元，与差额方向相反、金额一致。候选行 "
                + "、".join(v[2] for v in outside[:8])
            )
            source = outside[0][2]
        bymo = defaultdict(list)
        for m, a, r in outside:
            bymo[m].append((a, r))
        for m0, li in bymo.items():
            if len(bymo) > 1 and sum(a for a, r in li) == -pre:
                clues.append(f"{m0} 月排除金额相符，" + "、".join(r for a, r in li[:6]))
                if not source:
                    source = li[0][1]
        equal = [q.src for q in st.lines if q.before == pre]
        if equal:
            clues.append("同额借方行 " + "、".join(equal[:8]))
            if not source:
                source = equal[0]
        matches = [n for n, v in st.group.items() if v == pre]
        if matches:
            clues.append("同额披露项 " + "、".join(matches))
        if clues:
            note += "存在同额线索，不能仅凭金额确定凭证原因。"
        else:
            note += "现有材料只能定位至未审余额，无法据此确认具体凭证。"
        unit.issue(
            yr,
            "未审数核对",
            place("PL!" + st.rawref),
            note,
            "比对取数截止月、科目范围和未审余额，追查源凭证。",
            " / ".join(clues) or "未发现唯一同额线索。",
            st.before,
            st.pl_raw,
            source=source,
        )
    if adj:
        detail = [r.src for r in st.lines if r.adj]
        unit.issue(
            yr,
            "审计调整核对",
            place(f"PL!{st.plref} − PL!{st.rawref}"),
            f"底稿 R 列调整净额为 {st.adjustment:,.2f} 元，过程表调整净额为 {st.pl_final - st.pl_raw:,.2f} 元。",
            "核对 ADJ 及底稿审计调整的金额、方向和入账期间。",
            "底稿调整来源 " + ("、".join(detail[:8]) if detail else "无调整行"),
            st.adjustment,
            st.pl_final - st.pl_raw,
            source=detail[0] if detail else "",
        )
    if st.check:
        desc = f"审定差额 = 未审差额 {pre:,.2f} 元 + 调整差额 {adj:,.2f} 元。"
        if st.detail == st.final:
            desc += "附注明细与底稿一致，差额来自底稿与利润表。"
        unit.issue(
            yr,
            "明细 Check",
            place(f"Notes!{st.chk1}"),
            desc,
            "先核对上述未审与调整环节，复核后重跑。不会用平衡数覆盖利润表。",
            f"Notes!{st.detailref} − PL!{st.plref}",
            st.detail,
            st.pl_final,
        )
    if st.check2:
        unit.issue(
            yr,
            "汇总 Check",
            place("Notes!" + st.chk2),
            "附注汇总与明细合计不等。",
            "核对披露名称、重复汇总或 SUMIFS 取数范围。",
            f"Notes!{st.recapref} − Notes!{st.detailref}",
            st.recap,
            st.detail,
        )


def apply_process(ctx, unit, dest):
    if not unit.file or all(s.missing for s in unit.states.values()):
        return
    part = None
    try:
        p = Packet(unit.file)
        section = Section(p, ctx)
        if not section.apply(unit):
            return
        require(not (dest / unit.file.name).exists(), "过程表文件名重复")
        part = dest / unit.file.name
        p.save(part)
        check = Packet(part)
        assert_same(
            unit.file,
            part,
            [p.sheets[section.pl.name]] + [z for z in p.names if z.startswith("xl/externalLinks/")],
        )
        read = check.table(section.t.name)
        before = Packet(unit.file).table(section.t.name)
        require(
            set(before.formula_cells) == set(read.formula_cells)
            and all(before.formula(k) == read.formula(k) for k in before.formula_cells),
            "原 Notes 公式发生变化",
        )
        diff = {k for k in before.values.keys() | read.values.keys() if before.read(k) != read.read(k)}
        require(diff <= set(section.changes), "Notes 改动超出目标单元格")
        for yr, st in unit.states.items():
            if st.missing:
                continue
            c = section.columns[yr]
            detail = sum((money(read.read(c + str(i))) for i in range(section.head + 1, section.total)), ZERO)
            recap = sum((money(read.read(c + str(i))) for i in range(section.h2 + 1, section.sub)), ZERO)
            require(
                detail == st.final == read.read(st.detailref) and recap == read.read(st.recapref),
                "已写回的附注明细或汇总不符",
            )
            require(
                detail - st.pl_final == read.read(st.chk1) and recap - detail == read.read(st.chk2),
                "复核发现公式缓存错误",
            )
            explain_gap(unit, st)
        unit.result = part.name
        unit.section = f"Notes {section.head}—{section.end}"
        filled = [str(y) for y, s in unit.states.items() if s.check is not None]
        if len(filled) < len(unit.states):
            unit.section += "（仅 " + "、".join(filled) + " 年）"
        unit.sealed = True
    except (
        Problem,
        X.ParseError,
        KeyError,
        zipfile.BadZipFile,
        IndexError,
        TypeError,
        ValueError,
        ArithmeticError,
    ) as err:
        if part is not None and part.is_file() and part.parent == dest:
            part.unlink()
        for st in unit.states.values():
            st.check = st.check2 = st.detail = st.recap = None
            st.status = "未回写"
        unit.issue(
            "全部",
            "过程表未回写",
            unit.file.name,
            str(err)[:480],
            "请按提示修正该主体的模板或重算后另存，其他公司独立处理。",
        )
