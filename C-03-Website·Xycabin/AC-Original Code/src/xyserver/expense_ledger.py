"""Account identification, source rules and independent ledger totals."""

from __future__ import annotations

import datetime as dt
import re
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, from_excel

from .expense_book import (
    ZERO,
    D,
    Packet,
    Problem,
    S,
    clean,
    key,
    money,
    require,
    rounded,
    sha,
)

CATEGORIES = [
    "职工薪酬",
    "折旧费与摊销费",
    "公司经费",
    "差旅费",
    "中介服务费",
    "委托管理费",
    "物业管理费",
    "广告宣传费",
    "招待费",
    "诉讼费",
    "办公费",
    "水电费",
    "维保费",
    "管理费（交集团）",
    "网络及固话",
    "垃圾处理费",
    "汽车费用",
    "租赁费",
    "其他",
]
RULES = {
    "会费": "办公费",
    "党建工作经费": "其他",
    "公积金": "职工薪酬",
    "公车费用": "汽车费用",
    "办公费": "办公费",
    "劳动保险费": "职工薪酬",
    "员工": "职工薪酬",
    "咨询评估费": "中介服务费",
    "培训费": "其他",
    "审计费": "中介服务费",
    "工会经费": "职工薪酬",
    "差旅费": "差旅费",
    "年金": "职工薪酬",
    "广告宣传费": "广告宣传费",
    "律师费": "公司经费",
    "折旧费": "折旧费与摊销费",
    "招待费": "招待费",
    "无形资产摊销": "折旧费与摊销费",
    "物业管理费": "物业管理费",
    "独生子女费": "其他",
    "福利费": "职工薪酬",
    "绿化费": "办公费",
    "诉讼费": "诉讼费",
    "高管": "职工薪酬",
}


def default_subject(ac):
    return "管理费用-" + ("职工薪酬-" if ac in ["高管", "员工"] else "") + ac


@dataclass
class Line:
    src: str
    year: int
    month: int | None
    day: int | None
    word: str
    number: str
    text: str
    account: str
    other: str
    amount: D
    orig: D = ZERO
    adj: D = ZERO
    full: str = ""
    cat: str = ""
    method: str = ""
    prior_row: int | None = None
    paper_row: int = 0
    adjust_text: str = ""

    @property
    def before(self):
        return self.amount + self.orig

    @property
    def final(self):
        return self.before + self.adj


@dataclass
class Issue:
    company: str
    year: int | str
    item: str
    position: str
    left: D | None
    right: D | None
    delta: D | None
    reason: str
    action: str
    evidence: str = ""
    source: str = ""


@dataclass
class State:
    year: int
    lines: list = field(default_factory=list)
    source: str = ""
    group: dict = field(default_factory=dict)
    pl_raw: object = None
    pl_final: object = None
    plref: str = ""
    rawref: str = ""
    target: str = ""
    chk1: str = ""
    chk2: str = ""
    chk3: str = ""
    detail: object = None
    recap: object = None
    check: object = None
    check2: object = None
    status: str = "未核对"
    missing: bool = False

    @property
    def before(self):
        return sum((r.before for r in self.lines), ZERO)

    @property
    def final(self):
        return sum((r.final for r in self.lines), ZERO)

    @property
    def adjustment(self):
        return self.final - self.before

    def groupby(self, cats):
        self.group = {k: ZERO for k in cats}
        for line in self.lines:
            if line.cat in self.group:
                self.group[line.cat] += line.final
        if not self.missing:
            require(sum(self.group.values(), ZERO) == self.final, "分类汇总未覆盖全部明细")


@dataclass
class Unit:
    name: str
    id: str
    year: int
    code: str = ""
    tier: str = ""
    parent: str = ""
    groupname: str = ""
    file: Path | None = None
    result: str = ""
    match: str = ""
    rejected: list = field(default_factory=list)
    issues: list = field(default_factory=list)
    states: dict = field(default_factory=dict)
    paper_row: int = 0
    recrow: int = 0
    sealed: bool = False

    def __post_init__(self):
        for year in [self.year, self.year - 1]:
            self.states[year] = State(year)

    def issue(
        self, year, item, pos, reason, action, evidence="", left=None, right=None, delta=None, source=""
    ):
        if left is not None and right is not None and delta is None:
            delta = rounded(left - right)
        self.issues.append(
            Issue(self.name, year, item, pos, left, right, delta, reason, action, evidence, source)
        )

    def adds(self, yr, src, reason, desc, a, b, account="", month=0):
        self.rejected.append((yr, src, reason, desc, a, b, account, month))

    def ref(self):
        return self.file.name if self.file else ""


class Setup:
    def __init__(self, template, year, end, config=None, *, infer=False):
        self.infer = infer
        self.year = year
        self.end = end
        require(2000 <= year <= 2099 and 1 <= end <= 12, "年度或截止月份超出范围")
        self.book = Packet(template)
        self.labels = {
            n: self.book.find(n)
            for n in ("02-披露表", "03-序时账", "04-项目月度分析记录", "05-报表核对", "99-附注披露（勿动）")
        }
        require(
            not any(
                key(t) in {key(x) for x in ("主体核对", "处理明细", "差异表", "范围说明")}
                for t in self.book.sheets
            ),
            "请选择空白或仅含上年底数的底稿模板，不要重复使用输出底稿",
        )
        disc = self.book.table(self.labels["02-披露表"])
        main = self.book.table(self.labels["03-序时账"])
        tags = self.book.table(self.labels["99-附注披露（勿动）"])
        self.cats = [clean(disc.read("C" + str(i))) for i in range(5, 24)]
        require(not any(re.search("[*?~]", c) for c in self.cats), "底稿分类不能包含 Excel 模糊匹配符。")
        require(
            len(set(self.cats)) == 19 and all(self.cats) and clean(disc.read("C24")) == "总计",
            "底稿披露明细需与提供的 19 行管理费用模板一致",
        )
        require(
            self.cats == [clean(tags.read("B" + str(i))) for i in range(5, 24)],
            "底稿的披露表与附注分类未对齐",
        )
        require(
            all(
                clean(main.read(k + "2")) == v
                for k, v in {
                    "A": "索引号",
                    "B": "核算主体",
                    "D": "年",
                    "L": "披露明细",
                    "O": "借方金额",
                    "S": "审定数",
                }.items()
            ),
            "不支持该底稿的序时账布局",
        )
        self.template_name = clean(tags.read("B2"))
        self.basis = main
        self.cfg = {}
        self.ids = {}
        self.rules = []
        self.unassigned = []
        self.units = {}
        self.extra = []
        self.matched = set()
        self.config = config
        if config:
            self.load(config)
        self.bases = defaultdict(list)
        self.meta = {}
        for i in sorted(main.rows):
            if i < 3:
                continue
            data = main.coords(i)
            nm = clean(data.get("B"))
            if not nm:
                require(
                    not any(clean(data.get(c)) for c in ("M", "O", "P", "R")),
                    f"03-序时账 第 {i} 行有金额但缺少主体",
                )
                continue
            yr = year_value(data.get("D"))
            if yr is None and not data.get("L") and data.get("O") is None:
                continue
            require(
                yr == year - 1,
                f"底稿第 {i} 行已有非比较期数据。请提供仅含 {year - 1} 年比较期数据的原模板，避免覆盖分录。",
            )
            uid = self.alias(nm)
            self.meta.setdefault(
                uid,
                (clean(data.get("A")), clean(data.get("C")), clean(data.get("AI")), clean(data.get("AJ"))),
            )
            self.bases[uid].append(i)

    def load(self, p):
        q = Packet(p)
        names = q.find("主体对应", optional=True)
        if names:
            t = q.table(names)
            require(key(t.read("A4")) == "核算主体", "对应表第 4 行标题不匹配")
            for i in sorted(t.rows):
                if i <= 4:
                    continue
                d = {k: clean(v) for k, v in t.coords(i).items()}
                if not d.get("A"):
                    continue
                n = d["A"]
                uid = key(n)
                require(uid not in self.cfg, f"主体对应有重复行 {n}")
                self.cfg[uid] = d
                for alias in [n] + re.split(r"[|;；\n]", d.get("C", "")):
                    if not key(alias):
                        continue
                    require(self.ids.setdefault(key(alias), uid) == uid, "多个主体共用了别名 " + alias)
                if d.get("B"):
                    require(
                        Path(d["B"]).name == d["B"] and d["B"].lower().endswith(".xlsx"),
                        "主体对应的过程表只填文件名（含 .xlsx）",
                    )
        rules = q.find("分类规则", optional=True)
        if rules:
            t = q.table(rules)
            require(key(t.read("B4")) == "相关账户", "分类规则第 4 行标题不匹配")
            for i in sorted(t.rows):
                if i <= 4:
                    continue
                a, b, c, d, e = [clean(t.read(k + str(i))) for k in "ABCDE"]
                if not b:
                    continue
                require(c in self.cats, f"分类规则第 {i} 行的披露明细不在模板内")
                require(len(self.rules) < 1000, "分类规则过多，请保留本次适用的规则。")
                self.rules.append(
                    ("" if a in ["", "通用", "*", "全部"] else self.alias(a), key(b), c, d, key(e), i)
                )
        require(names or rules, "未找到主体对应或分类规则工作表")

    def alias(self, name):
        return self.ids.get(key(name), key(name))

    def unit(self, name):
        uid = self.alias(name)
        require(uid, "空白的公司身份")
        require(
            len(uid) <= 160 and not re.search("[*?~]", uid),
            "主体名称过长或含 Excel 模糊匹配符，请在对应表中提供规范名称。",
        )
        if uid not in self.units:
            require(len(self.units) < 32, "每个管理费用任务最多处理 32 家公司，请按公司拆分。")
            cfg = self.cfg.get(uid, {})
            meta = self.meta.get(uid, ("", "", "", "")) if hasattr(self, "meta") else ("", "", "", "")
            unit = Unit(
                cfg.get("A") or clean(name), uid, self.year, *[cfg.get(k) or v for k, v in zip("DEFG", meta)]
            )
            self.units[uid] = unit
        return self.units[uid]

    def classify(self, u, l, explicit=""):
        if explicit:
            if explicit in self.cats:
                return explicit, l.full or default_subject(l.account), "原账披露明细"
            return "", l.full, "原表指定的披露分类不在模板"
        ac = key(l.account)
        cand = []
        for scope, col0, val, full, text, rule in self.rules:
            if (not scope or scope == u.id) and col0 == ac and (not text or text in key(l.text)):
                cand.append(((int(bool(scope)), int(bool(text)), len(text)), val, full, rule))
        if cand:
            win = [x for x in cand if x[0] == max(r[0] for r in cand)]
            if len({(v, f) for k, v, f, i in win}) != 1:
                return "", l.full, "同一优先级有多个分类规则"
            _, v, f, i = win[0]
            return v, l.full or f or default_subject(l.account), "分类规则第 " + str(i) + " 行"
        if self.infer:
            # Prompt-driven tasks must never import the assumptions of a sample business.
            return "", l.full, "按原始资料分类"
        if self.rules:
            return "", l.full, "配置中没有匹配规则"
        val = {key(k): v for k, v in RULES.items()}.get(ac, l.account if l.account in self.cats else "")
        return (
            (val if val in self.cats else ""),
            l.full or default_subject(l.account),
            "内置样本口径" if val else "未匹配相关账户",
        )

    def load_basis(self, unit):
        state = unit.states[self.year - 1]
        records = self.bases.get(unit.id, [])
        if state.lines:
            if records:
                old = {q: ZERO for q in self.cats}
                new = old.copy()
                for i in records:
                    d = self.basis.coords(i)
                    cat = clean(d.get("L"))
                    require(cat in old, "模板比较期缺少披露分类")
                    old[cat] += sum(money(d.get(c)) for c in "OPR")
                for x in state.lines:
                    if x.cat in new:
                        new[x.cat] += x.final
                if old != new:
                    state.missing = True
                    unit.issue(
                        state.year,
                        "比较期来源冲突",
                        "03-序时账",
                        "序时账和模板均有该公司比较期记录，按披露明细汇总的结果不一致。暂不回写该年度。",
                        "核实比较期采用哪个来源，保留一个可靠版本。",
                        " / ".join(k for k in old if old[k] != new[k]),
                        sum(new.values()),
                        sum(old.values()),
                    )
            return
        for i in records:
            d = self.basis.coords(i)
            cat = clean(d.get("L"))
            require(cat in self.cats, f"底稿第 {i} 行比较期分类未能识别")

            def num0(k):
                return (
                    money(d.get(k), f"03-序时账!{k}{i}", allow_blank=False)
                    if k + str(i) in self.basis.formula_cells
                    else money(d.get(k))
                )

            l = Line(
                "底稿原表!" + str(i),
                self.year - 1,
                int(d.get("E") or 0) or None,
                int(d.get("F") or 0) or None,
                clean(d.get("G")),
                clean(d.get("H")),
                clean(d.get("I")),
                clean(d.get("M")) or cat,
                clean(d.get("N")),
                num0("O"),
                num0("P"),
                num0("R"),
                clean(d.get("K")),
                cat,
                "模板比较期",
                i,
            )
            if d.get("S") is not None:
                require(num0("S") == l.final, f"底稿比较期 S{i} 与账面及调整不符，请先重算")
            state.lines.append(l)
            state.source = "底稿比较期"

    def finish(self):
        for uid, cfg in self.cfg.items():
            if uid not in self.units and cfg.get("B"):
                u = self.unit(cfg["A"])
                u.issue(
                    self.year,
                    "缺少该主体序时账",
                    "主体对应",
                    "已指定过程表，但未发现相符的本期流水。",
                    "核对主体全称与别名。",
                )
        for uid, rows in self.bases.items():
            if uid not in self.units:
                self.extra.append(
                    Issue(
                        clean(self.basis.read("B" + str(rows[0]))),
                        self.year - 1,
                        "未匹配的模板主体",
                        "03-序时账",
                        None,
                        None,
                        None,
                        "模板含有该主体的比较期，但本次来源中没有与之匹配的核算主体。未将其金额并入其他主体。",
                        "核实是否应纳入本次处理，或在配置中提供别名。",
                        f"原底稿第 {rows[0]}—{rows[-1]} 行",
                    )
                )
        require(self.units, "未识别到可处理的主体或序时账行。请使用原始 Excel 文件。")
        for unit in self.units.values():
            self.load_basis(unit)
            for y, s in unit.states.items():
                if not s.lines:
                    s.missing = True
                    unit.issue(
                        y,
                        "缺少比较期" if y != self.year else "缺少本期记录",
                        "03-序时账",
                        "缺少该主体这一年度的可用流水。保留过程表该年度原金额，不将缺数记成零。",
                        "提供该主体对应年度的序时账或包含比较期的底稿。",
                    )
                invalid = defaultdict(list)
                for l in s.lines:
                    if not l.cat:
                        invalid[l.account or "（空白）"].append(l)
                if invalid:
                    s.missing = True
                for k, ls in invalid.items():
                    unit.issue(
                        y,
                        "分类待核实",
                        "03-序时账 L 列",
                        k + " · " + ls[0].method + "。" + str(len(ls)) + " 笔未分类，该年度未写入过程表。",
                        "在任务要求中补充该公司的分类口径后重跑。" if self.infer else "在“分类规则”补齐该公司口径后重跑。",
                        "、".join(z.src for z in ls[:12]),
                        sum((z.final for z in ls), ZERO),
                        source=ls[0].src,
                    )
                if s.missing:
                    s.status = "待补资料"
                s.groupby(self.cats)

    @property
    def issues(self):
        return [p for u in self.units.values() for p in u.issues] + self.extra


def year_value(v):
    if isinstance(v, D) and v.is_finite() and v == int(v):
        v = int(v)
    m = re.fullmatch(r"\s*((?:19|20)\d{2})(?:年|年度)?\s*", clean(v))
    return int(m[1]) if m else None


def getdate(v, old):
    if type(v) in [int, float, D] and 1 <= v < 100000:
        res = from_excel(float(v), epoch=MAC_EPOCH if old else WINDOWS_EPOCH)
        if hasattr(res, "year"):
            return res
    raw = re.sub(r"[年./月]", "-", clean(v)).replace("日", "").strip().split(" ")[0]
    for fmt in ("%Y-%m-%d", "%Y%m%d"):
        try:
            return dt.datetime.strptime(raw, fmt)
        except ValueError:
            pass
    raise Problem("日期不完整，请使用真实日期或填写年、月、日。")


LABELS = {
    "unit": "核算主体|主体名称|核算单位|单位名称|公司简称|公司全称|所属公司|公司名称|公司|主体|组织名称|账套名称|企业名称|账套|核算组织|核算公司|单位",
    "year": "年|年度|会计年度|年份",
    "month": "月|月份|会计月份",
    "day": "日|日期（日）",
    "date": "日期|记账日期|制单日期|凭证日期|业务日期|入账日期",
    "word": "字|凭证字|凭证类型|凭证类别",
    "no": "号|凭证号码|凭证号|凭证编号|记账号",
    "desc": "摘要|业务摘要|凭证摘要|分录摘要",
    "acct": "相关账户|明细科目|末级科目|账户名称|明细科目名称|科目名称|一级明细|相关科目|二级科目",
    "other": "对方科目|对方账户|对方科目名称",
    "dr": "借方金额|借方|借方发生额|借方金额（本币）|本币借方金额",
    "cr": "贷方金额|贷方|贷方发生额|贷方金额（本币）|本币贷方金额",
    "full": "科目全称|科目全路径",
    "cat": "披露明细|附注分类",
    "orig": "原报调整|原报调整额",
    "adj": "审计调整|审计调整额",
    "why": "调整事项|调整摘要",
}
ALIASES = {key(n): k for k, v in LABELS.items() for n in v.split("|")}


def detect(vals):
    slots = defaultdict(list)
    for c, v in vals.items():
        name = ALIASES.get(key(v))
        if name:
            slots[name].append(c)
    if "dr" not in slots or not {"acct", "full", "cat"} & set(slots) or not {"date", "month"} & set(slots):
        return None
    multi = [k for k, v in slots.items() if len(v) > 1]
    require(
        not multi,
        "序时账标题有多种含义相同的列，请保留一列 " + ", ".join(LABELS[k].split("|")[0] for k in multi),
    )
    return {k: v[0] for k, v in slots.items()}


def segment(vals):
    vals = [clean(v).replace("：", ":") for v in vals.values() if clean(v)]
    if len(vals) > 4:
        return ""
    for i, v in enumerate(vals):
        m = re.fullmatch(
            r"(?:公司名称|公司|主体|企业名称|核算主体|核算单位|单位名称|核算组织|账套名称|单位|账套)\s*:\s*(.+)",
            v,
        )
        if m:
            return re.split(r"\s+(?:科目|币种|单位|期间|年度)[: ]", m[1])[0].strip()
        if (
            ALIASES.get(key(v.rstrip(":"))) == "unit"
            and len(vals) > i + 1
            and ALIASES.get(key(vals[i + 1])) is None
        ):
            return vals[i + 1]
    return ""


def source_name(sh):
    v = re.sub(r"[-_\s·]*(?:管理费用)?(?:明细账|序时账|管理费用)$", "", clean(sh)).strip("-_ ")
    if v != clean(sh):
        v = re.sub(r"^(?:20\d{2}年?)[-_ ·]+|[-_ ·]+20\d{2}年?$", "", v).strip("-_ ")
    return (
        ""
        if re.fullmatch(r"(?:sheet\d*|工作表\d*|管理费用|明细|账页|汇总|数据|流水|总账|20\d{2}年?)", key(v))
        else v
    )


def ingest(ctx, files, process_count):
    seen = set()
    nrows = 0
    total_headers = 0
    labels = [x for x in ctx.cfg if ctx.cfg[x].get("A")]
    for path in files:
        fingerprint = sha(path)
        require(fingerprint not in seen, "同一份序时账重复选择，将导致重复计算")
        seen.add(fingerprint)
        book = Packet(path)
        for name in book.sheets:
            tab = book.table(name)
            group = ""
            yrctx = None
            h = None
            found = False
            line_count = 0
            merged = {}
            for a in tab.el.iter(S + "mergeCell"):
                m = re.fullmatch(r"([A-Z]+)(\d+):\1(\d+)", a.get("ref", ""))
                if m:
                    merged.setdefault(m[1], []).append((int(m[2]), int(m[3]), tab.read(m[1] + m[2])))
            for i in sorted(tab.rows):
                data = tab.coords(i)
                if not data:
                    continue
                ref = (path.name + " / " if len(files) > 1 else "") + name + "!" + str(i)
                new = detect(data)
                if new:
                    h = new
                    found = True
                    total_headers += 1
                    y0 = year_value(data.get("A"))
                    if y0:
                        yrctx = y0
                    continue
                # Multi-company exports can repeat the original two-line journal header per year.
                # The preceding block's column offsets are not applicable to this year's title.
                annual = year_value(data.get("A"))
                if annual and any(ALIASES.get(key(x)) == "dr" for x in data.values()):
                    yrctx = annual
                    continue
                if not h or (h["dr"] not in data and h.get("cr") not in data and h.get("adj") not in data):
                    title = segment(data)
                    if title:
                        group = title
                        continue
                    y0 = year_value(data.get("A"))
                    if y0:
                        yrctx = y0
                    if not h:
                        continue

                def v(k):
                    if k not in h:
                        return None
                    cell = h[k] + str(i)
                    raw = data.get(h[k])
                    if k == "year" and not clean(raw):
                        raw = next((x for lo, hi, x in merged.get(h[k], []) if lo <= i <= hi), None)
                    require(
                        not (cell in tab.formula_cells and raw is None),
                        ref + " 的 " + cell + " 公式无已保存值，需先重算",
                    )
                    return raw

                desc = clean(v("desc"))
                active = clean(v("date")) or clean(v("month"))
                if not active and any(
                    re.fullmatch(
                        r"(本月|本期|本年|年度|累计|本年累计)?(合计|发生额|小计|累计|总计|期初余额|年初余额|期末余额|上年结转|承前页|转次页)",
                        key(t),
                    )
                    for t in data.values()
                ):
                    continue
                if all(clean(v(k)) == "" for k in ("dr", "cr", "orig", "adj")):
                    continue
                label = clean(v("unit"))
                if h.get("unit") and not label:
                    label = next((clean(x) for lo, hi, x in merged.get(h["unit"], []) if lo <= i <= hi), "")
                if label and group:
                    require(ctx.alias(label) == ctx.alias(group), ref + " 的主体列和分段名称冲突。")
                label = label or group
                if not h.get("unit") and not label:
                    label = source_name(name)
                    if (
                        not label
                        and len(book.sheets) == 1
                        and len(files) == 1
                        and len(labels) <= 1
                        and process_count <= 1
                    ):
                        label = ctx.cfg[labels[0]]["A"] if labels else ctx.template_name
                    if not label and len(files) > 1:
                        label = source_name(path.stem)
                require(
                    label and key(label) not in {"合计", "总计", "汇总", "小计"},
                    ref + " 缺少核算主体。请补齐公司列、分段公司标题或用各公司名称命名工作表。",
                )
                uid = ctx.unit(label)
                try:
                    yr0 = year_value(v("year"))
                    if clean(v("year")):
                        require(yr0 is not None, ref + " 的年度列格式无效")
                    if "year" in h and not yr0 and not clean(v("date")):
                        raise Problem(ref + " 的年度列缺失，请明确填写年度。")
                    y = yr0 or yrctx or ctx.year
                    if clean(v("date")):
                        dd = getdate(v("date"), book.epoch1904)
                        month = dd.month
                        day = dd.day
                        if yr0:
                            require(y == dd.year, ref + " 年度列与日期列不一致")
                        if clean(v("month")):
                            require(int(clean(v("month")).rstrip("月")) == month, ref + " 月份与日期列不一致")
                        if clean(v("day")):
                            require(int(clean(v("day")).rstrip("日")) == day, ref + " 日与日期列不一致")
                        y = dd.year
                    else:
                        month = int(clean(v("month")).rstrip("月"))
                        day = int(clean(v("day")).rstrip("日")) if clean(v("day")) else None
                        dt.date(y, month, day if day is not None else 1)
                except Problem:
                    raise
                except (ValueError, TypeError, OverflowError):
                    raise Problem(ref + " 的日期或月份无效")
                dr = money(v("dr"), ref + " 借方")
                cr = money(v("cr"), ref + " 贷方")
                p = money(v("orig"), ref + " 原报调整")
                adj = money(v("adj"), ref + " 审计调整")
                subj = clean(v("acct"))
                full = clean(v("full"))
                if not subj and full:
                    subj = re.split("[-/_.>—]", full)[-1].strip()
                if subj.startswith("管理费用") and re.search("[-/_.>—]", subj):
                    full = full or subj
                    subj = re.split("[-/_.>—]", subj)[-1].strip()
                nrows += 1
                line_count += 1
                require(nrows <= 30000, "序时账超过 30,000 行，请按公司拆分。")
                if y not in uid.states or (y == ctx.year and month > ctx.end):
                    uid.adds(y, ref, "期外", desc, dr, cr, subj, month)
                    continue
                if (
                    cr
                    and not dr
                    and not p
                    and not adj
                    and "结转" in desc
                    and ("损益" in desc or "本年利润" in desc)
                ):
                    uid.adds(y, ref, "结转贷方", desc, dr, cr, subj, month)
                    continue
                if cr:
                    uid.adds(y, ref, "方向待核实", desc, dr, cr, subj, month)
                    uid.states[y].missing = True
                    uid.issue(
                        y,
                        "发生额方向待核实",
                        ref,
                        "非结转贷方或同一行借贷均有金额，未自行冲减借方。",
                        "复核凭证方向和冲销口径。",
                        desc,
                        dr,
                        cr,
                        source=ref,
                    )
                    continue
                if not any((dr, p, adj)) and (not clean(v("dr")) or not subj):
                    uid.adds(y, ref, "无发生额", desc, dr, cr, subj, month)
                    continue
                no = clean(v("no"))
                wd = clean(v("word"))
                line = Line(
                    ref,
                    y,
                    month,
                    day,
                    wd,
                    no,
                    desc,
                    subj,
                    clean(v("other")),
                    dr,
                    p,
                    adj,
                    full,
                    adjust_text=clean(v("why")),
                )
                line.cat, line.full, line.method = ctx.classify(uid, line, clean(v("cat")))
                state = uid.states[y]
                state.lines.append(line)
                state.source = "序时账"
            if not found and len(tab.values) > 6:
                if any(ALIASES.get(key(k)) in ("dr", "cr") for k in tab.values.values()):
                    raise Problem(name + " 有金额列，但没有可识别的序时账表头。请核对列名。")
                ctx.unassigned.append(path.name + " / " + name)
        del book
    require(nrows > 0 and total_headers > 0, "没有读取到原始流水，请检查文件与序时账表头")
    return nrows
