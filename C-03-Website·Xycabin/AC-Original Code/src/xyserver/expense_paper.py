"""Selective OOXML updates for the management-expense audit working paper."""

from collections import defaultdict
from copy import deepcopy
from xml.etree import ElementTree as X

from openpyxl.utils import get_column_letter as col

from .expense_book import ZERO, D, S, clean, emit, money, require, rn, rounded
from .expense_ledger import year_value
from .expense_notes import expr


def qname(n):
    return "'" + n.replace("'", "''") + "'!"


def widen(tab, idx, width):
    container = tab.el.find(S + "cols")
    if container is None:
        container = X.Element(S + "cols")
        tab.el.insert(list(tab.el).index(tab.body), container)
    for x in container.findall(S + "col"):
        lo, hi = int(x.get("min")), int(x.get("max"))
        if lo <= idx <= hi:
            if lo < idx:
                a = deepcopy(x)
                a.set("max", str(idx - 1))
                container.insert(list(container).index(x), a)
            if hi > idx:
                z = deepcopy(x)
                z.set("min", str(idx + 1))
                container.insert(list(container).index(x) + 1, z)
            x.set("min", str(idx))
            x.set("max", str(idx))
            x.set("width", str(width))
            x.set("customWidth", "1")
            x.attrib.pop("hidden", None)
            return
    c0 = X.Element(S + "col", min=str(idx), max=str(idx), width=str(width), customWidth="1")
    container.insert(
        next((i for i, x in enumerate(container) if int(x.get("min")) > idx), len(container)), c0
    )


def view(tab, addr="A1", zoom=85):
    v = tab.el.find(S + "sheetViews/" + S + "sheetView")
    if v is None:
        return
    v.set("view", "normal")
    v.set("zoomScale", str(zoom))
    v.attrib.pop("tabSelected", None)
    pane = v.find(S + "pane")
    if pane is not None:
        x = int(float(pane.get("xSplit", "0"))) + 1
        y = int(float(pane.get("ySplit", "0"))) + 1
        pane.set("topLeftCell", col(x) + str(y))
    else:
        v.set("topLeftCell", "A1")
    selections = v.findall(S + "selection")
    if selections:
        selections[-1].set("activeCell", addr)
        selections[-1].set("sqref", addr)


def build_journal(ctx):
    b = ctx.book
    t = b.table(ctx.labels["03-序时账"], True)
    originals = t.source_rows()
    base = originals.get(3)
    if base is None:
        base = next((src for i, src in originals.items() if i >= 3), None)
    t.trim(3)
    group_totals = defaultdict(lambda: ZERO)
    r = 2
    for u in ctx.units.values():
        u.bounds = {}
        for year, st in u.states.items():
            lo = r + 1
            for l in st.lines:
                r += 1
                l.paper_row = r
                values = {
                    "A": u.code or None,
                    "B": u.name,
                    "C": u.tier or None,
                    "D": year,
                    "E": l.month,
                    "F": l.day,
                    "G": "A记" if l.word == "记" else l.word or None,
                    "H": l.number or None,
                    "I": l.text or None,
                    "K": l.full or None,
                    "L": l.cat or "待确认",
                    "M": l.account or None,
                    "N": l.other or None,
                    "O": l.amount,
                    "P": l.orig or None,
                    "Q": l.before,
                    "R": l.adj or None,
                    "S": l.final,
                    "Z": l.adjust_text or None,
                    "AI": u.parent or None,
                    "AJ": u.groupname or None,
                }
                if l.prior_row is not None:
                    prior = ctx.basis.coords(l.prior_row)
                    values.update(prior)
                    values.update({"B": u.name, "D": year, "Q": l.before, "S": l.final})
                    if u.code:
                        values["A"] = u.code
                    if u.parent:
                        values["AI"] = u.parent
                    if u.groupname:
                        values["AJ"] = u.groupname
                for c in "TVX":
                    values[chr(ord(c) + 1)] = l.final + money(values.get(c))
                frm = {
                    k: f"{x}{r}+{y}{r}"
                    for k, x, y in [
                        ("Q", "O", "P"),
                        ("S", "Q", "R"),
                        ("U", "S", "T"),
                        ("W", "S", "V"),
                        ("Y", "S", "X"),
                    ]
                }
                t.addrow(originals.get(l.prior_row, base), r, values, frm)
                for c in "OQRSUWY":
                    group_totals[c] += money(values.get(c))
            u.bounds[year] = (lo, r)
    last = max(3, r)
    ctx.last = last
    for k in "OQRSUWY":
        emit(t.ensure(k + "1"), group_totals[k], formula=f"SUBTOTAL(9,{k}3:{k}{last})")
    t.resize(f"A1:AJ{last}", f"A2:AJ{last}")
    b.ranges(t.name, f"A1:AH{last}", f"A2:AJ{last}")
    for p in b.names:
        if p.startswith("xl/pivotCache/pivotCacheDefinition") and p.endswith(".xml"):
            part = b.part(p, False)
            for v in part.iter(S + "worksheetSource"):
                if v.get("sheet") == t.name and v.get("ref", "").startswith("B2:Z"):
                    v.set("ref", f"B2:Z{last}")
                    b.parts[p] = part
    for c, d in [
        (1, 14),
        (2, 34),
        (8, 14),
        (9, 48),
        (11, 34),
        (12, 22),
        (13, 20),
        (15, 19),
        (17, 17),
        (18, 17),
        (19, 20),
    ]:
        widen(t, c, d)
    view(t, "L3", 80)
    ctx.sourcename = qname(t.name)


def sumif(ctx, source, tests, unit=None, year=None):
    lo, hi = 3, ctx.last

    # A user may sort the full ledger by date, so do not rely on contiguous company blocks.
    def rng(c):
        return ctx.sourcename + f"${c}${lo}:${c}${hi}"

    return "ROUND(SUMIFS(" + ",".join([rng(source)] + [f"{rng(k)},{v}" for k, v in tests]) + "),2)"


def build_disclosure(ctx):
    b = ctx.book
    cover = b.table(ctx.labels["02-披露表"], True)
    tag = b.table(ctx.labels["99-附注披露（勿动）"], True)
    old = cover.source_rows()
    tg = tag.source_rows()
    cover.trim(2)
    tag.trim(1)
    groups = list(ctx.units.values())
    byyear = [ctx.year, ctx.year - 1]

    def block(unit, h, combined=False):
        group = [unit] if unit else groups
        title = unit.name if unit else ("合计（按底稿 Y 列）" if combined else "本次主体合计（单体）")
        if h == 4:
            cover.addrow(old[2], 2, {"B": len(group), "C": title})
        cover.addrow(old[3], h - 1, {"B": title})
        cover.addrow(old[4], h, {"B": title, "C": "披露明细", "D": byyear[0], "E": byyear[1]})
        valid = {yr: all(not m.states[yr].missing for m in group) for yr in byyear}
        totals = defaultdict(lambda: ZERO)
        for i, cat in enumerate(ctx.cats, h + 1):
            vals = {"B": title, "C": cat}
            ff = {}
            for k, yr in zip("DE", byyear):
                if not valid[yr]:
                    continue
                tests = [("D", f"{k}${h}"), ("L", f"$C{i}")]
                if unit:
                    tests.append(("B", f"$B{i}"))
                vals[k] = sum((m.states[yr].group[cat] for m in group), ZERO)
                if combined:
                    vals[k] += sum(
                        (
                            money(ctx.basis.read("X" + str(l.prior_row)))
                            for u in group
                            for l in u.states[yr].lines
                            if l.prior_row and l.cat == cat
                        ),
                        ZERO,
                    )
                ff[k] = sumif(ctx, "Y" if combined else "S", tests, unit, yr)
                totals[k] += vals[k]
            cover.addrow(old.get(5), i, vals, ff)
        vals = {"B": title, "C": "总计"}
        ff = {}
        for k, yr in zip("DE", byyear):
            if valid[yr]:
                vals[k] = totals[k]
                ff[k] = f"ROUND(SUM({k}{h + 1}:{k}{h + len(ctx.cats)}),2)"
            else:
                vals[k] = "待核实"
        cover.addrow(old.get(24), h + len(ctx.cats) + 1, vals, ff)

    block(groups[0] if len(groups) == 1 else None, 4)
    block(None, 27, True)
    for i, u in enumerate(groups):
        h = 4 if len(groups) == 1 else 50 + 23 * i
        if len(groups) > 1:
            block(u, h)
        u.disc_head = h
        u.tag_top = i * 68 + 2
        top = u.tag_top
        tag.addrow(tg.get(2), top, {"B": u.name})
        tag.addrow(tg.get(4), top + 2, {"B": "披露明细", "C": "项目", "D": ctx.year, "E": ctx.year - 1})
        for offset, cat in enumerate(ctx.cats, 1):
            r = top + 2 + offset
            values = {"B": cat}
            ff = {}
            for k, y in zip("DE", byyear):
                if not u.states[y].missing:
                    values[k] = u.states[y].group[cat]
                    ff[k] = sumif(
                        ctx, "S", [("D", f"{k}${top + 2}"), ("B", f"$B${top}"), ("L", f"$B{r}")], u, y
                    )
            tag.addrow(tg.get(4 + offset), r, values, ff)
        values = {"C": "合计"}
        ff = {}
        for k, y in zip("DE", byyear):
            if not u.states[y].missing:
                values[k] = u.states[y].final
                ff[k] = f"ROUND(SUM({k}{top + 3}:{k}{top + 65}),2)"
            else:
                values[k] = "待核实"
        tag.addrow(tg.get(68), top + 66, values, ff)
    cover.resize(f"B2:F{cover.maxrow}")
    b.ranges(cover.name, f"B1:F{cover.maxrow}")
    tag.resize(f"B1:E{tag.maxrow}", f"B1:E{tag.maxrow}")
    b.ranges(tag.name, f"A1:G{tag.maxrow}", f"B1:E{tag.maxrow}")
    for tab in [cover, tag]:
        view(tab, "D5")
        widen(tab, 2, 38)
        widen(tab, 3, 28)
        widen(tab, 4, 20)
        widen(tab, 5, 20)
    name = b.find("01-审计说明", optional=True)
    if name:
        tab = b.table(name, True)
        for a in list(tab.formula_cells):
            f = expr(tab.formula(a))
            for k, y in zip("DE", byyear):
                if f == expr(qname(cover.name) + k + "24") and all(not u.states[y].missing for u in groups):
                    tab.result(a, sum((u.states[y].final for u in groups), ZERO))


def build_compare(ctx):
    b = ctx.book
    t = b.table(ctx.labels["05-报表核对"], True)
    old = t.source_rows()
    t.trim(5)
    for k in "DEFGHIJKLMNO":
        emit(t.ensure(k + "4"), ctx.year - ((ord(k) - ord("D")) % 2))
    for i, u in enumerate(ctx.units.values(), 5):
        u.recrow = i
        v = {"C": u.name}
        ff = {}
        for y, dk, fk, hk, jk, lk, nk in [
            (ctx.year, "D", "F", "H", "J", "L", "N"),
            (ctx.year - 1, "E", "G", "I", "K", "M", "O"),
        ]:
            st = u.states[y]
            if st.lines:
                v[dk] = st.before
                v[jk] = st.final
                for k, src in [(dk, "Q"), (jk, "S")]:
                    ff[k] = sumif(ctx, src, [("B", f"$C{i}"), ("D", f"{k}$4")], u, y)
            if st.pl_raw is not None:
                v[fk] = st.pl_raw
            if st.pl_final is not None:
                v[lk] = st.pl_final
            for k, a, c in [(hk, dk, fk), (nk, jk, lk)]:
                if st.missing or st.check is None:
                    v[k] = "待核实"
                else:
                    v[k] = v[a] - v[c]
                    ff[k] = f"ROUND({a}{i}-{c}{i},2)"
        t.addrow(old.get(5), i, v, ff)
    t.resize(f"B1:P{t.maxrow}")
    b.ranges(t.name, f"B1:P{max(t.maxrow, 8)}")
    view(t, "C5", 78)
    for j in range(3, 16):
        widen(t, j, 38 if j == 3 else 19)


def change(v, base):
    return (v - base) / base if base not in (None, 0, "") else ""


def build_monthly(ctx):
    b = ctx.book
    name = ctx.labels["04-项目月度分析记录"]
    tab = b.table(name, True)
    old = tab.source_rows()
    oldvals = {r: tab.coords(r) for r in range(4, 46)}
    tab.trim(4)
    merges = tab.el.find(S + "mergeCells")
    if merges is not None:
        for mc in list(merges):
            if rn(mc.get("ref")) >= 4:
                merges.remove(mc)
    base = 4
    for u in ctx.units.values():
        for yr in (ctx.year - 1, ctx.year):
            s = u.states[yr]
            prev = u.states[ctx.year - 1]
            pref = yr == ctx.year - 1
            mo = defaultdict(lambda: ZERO)
            groups = defaultdict(lambda: ZERO)
            unplaced = defaultdict(lambda: ZERO)
            for z in s.lines:
                if z.month:
                    mo[z.cat, z.month] += z.before
                else:
                    unplaced[z.cat] += z.before
                groups[z.cat] += z.adj
            keep_prior = bool(
                unplaced
                and pref
                and s.source == "底稿比较期"
                and all(
                    ctx.alias(clean(oldvals[i].get("A"))) == u.id
                    and year_value(oldvals[i].get("B")) == yr
                    and clean(oldvals[i].get("C")) == ctx.cats[i - 4]
                    and rounded(sum((D(str(oldvals[i].get(col(c)) or 0)) for c in range(4, 16)), ZERO))
                    == unplaced[ctx.cats[i - 4]]
                    for i in range(4, 23)
                )
            )
            months_ok = not s.missing and (not unplaced or keep_prior)
            prior_ok = (not pref and not prev.missing) or keep_prior
            sums = defaultdict(lambda: ZERO)
            for j, cat in enumerate(ctx.cats):
                i = base + j
                vals = {"A": u.name, "B": yr, "C": cat}
                ff = {}
                if not s.missing:
                    if months_ok:
                        for m in range(1, 13):
                            k = col(m + 3)
                            if keep_prior:
                                vals[k] = oldvals[j + 4].get(k, ZERO)
                            else:
                                vals[k] = mo[cat, m]
                                ff[k] = sumif(
                                    ctx,
                                    "Q",
                                    [("B", f"$A{i}"), ("D", f"$B{i}"), ("L", f"$C{i}"), ("E", f"{k}$3")],
                                    u,
                                    yr,
                                )
                        ff["P"] = f"ROUND(SUM(D{i}:O{i}),2)"
                        vals["P"] = rounded(sum((vals[col(c)] for c in range(4, 16)), ZERO))
                    else:
                        vals["P"] = s.group[cat] - groups[cat]
                        ff["P"] = sumif(ctx, "Q", [("B", f"$A{i}"), ("D", f"$B{i}"), ("L", f"$C{i}")], u, yr)
                    ff["Q"] = sumif(ctx, "R", [("B", f"$A{i}"), ("D", f"$B{i}"), ("L", f"$C{i}")], u, yr)
                    vals["Q"] = groups[cat]
                    ff["R"] = f"ROUND(P{i}+Q{i},2)"
                    vals["R"] = vals["P"] + vals["Q"]
                    require(vals["R"] == s.group[cat], u.name + " 月度分析与披露金额不符")
                    if prior_ok:
                        if pref:
                            vals["S"] = oldvals[j + 4].get("S", ZERO)
                        else:
                            vals["S"] = prev.group[cat]
                            ff["S"] = f"R{i - 21}"
                        ff["T"] = f'IFERROR((R{i}-S{i})/S{i},"")'
                        vals["T"] = change(vals["R"], vals["S"])
                    for c in range(4, 20):
                        k = col(c)
                        if k in vals:
                            sums[k] += vals[k] or ZERO
                if not j:
                    if s.missing:
                        vals["U"] = "该期间缺少已核定的明细，详见差异表。"
                    elif not months_ok:
                        vals["U"] = "仅有全年数，无逐月资料。未将全年数假摊到各月。"
                tab.addrow(old.get((4 if pref else 25) + j), i, vals, ff)
            total = base + 19
            vals = {"A": u.name, "B": yr, "C": "总计"}
            ff = {}
            for k, v in sums.items():
                vals[k] = rounded(v)
                ff[k] = f"ROUND(SUM({k}{base}:{k}{total - 1}),2)"
            if "S" in vals:
                vals["T"] = change(vals["R"], vals["S"])
                ff["T"] = f'IFERROR((R{total}-S{total})/S{total},"")'
            if s.missing:
                vals["R"] = "待核实"
            tab.addrow(old.get(23 if pref else 44), total, vals, ff)
            vals = {"A": u.name, "B": yr, "C": "波动率"}
            ff = {}
            r = total + 1
            if months_ok:
                for c in range(5, 16):
                    k = col(c)
                    k0 = col(c - 1)
                    vals[k] = change(rounded(sums[k]), rounded(sums[k0]))
                    ff[k] = f'IFERROR(({k}{total}-{k0}{total})/{k0}{total},"")'
            if not s.missing:
                for k, src, v in [("P", "Q", s.before), ("R", "S", s.final)]:
                    diff = rounded(sums[k] - v)
                    require(diff == 0, "月度分析汇总差异")
                    vals[k] = diff
                    ff[k] = (
                        f"ROUND({k}{total}-"
                        + sumif(ctx, src, [("B", f"$A{r}"), ("D", f"$B{r}")], u, yr)
                        + ",2)"
                    )
            tab.addrow(old.get(24 if pref else 45), r, vals, ff)
            if merges is not None:
                X.SubElement(merges, S + "mergeCell", ref=f"U{base}:W{r}")
            base += 21
    if merges is not None:
        merges.set("count", str(len(merges)))
    tab.resize("A1:W" + str(base - 1), "A3:W" + str(base - 1))
    b.ranges(name, "A1:W" + str(base - 1), "A3:W" + str(base - 1))
    view(tab, "C4", 72)
    widen(tab, 1, 32)
    widen(tab, 3, 23)
    for j in range(16, 20):
        widen(tab, j, 18)
