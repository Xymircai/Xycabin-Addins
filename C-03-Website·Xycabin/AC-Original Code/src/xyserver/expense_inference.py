"""Evidence for prompt-driven classification. No template rules or provider code here."""

from collections import defaultdict

from .expense_book import ZERO, Packet, clean, key, money, require
from .expense_ledger import year_value


def evidence(ctx):
    history = defaultdict(set)
    for uid, indexes in ctx.bases.items():
        for i in indexes:
            row = ctx.basis.coords(i)
            cat = clean(row.get("L"))
            name = clean(row.get("M"))
            if name and cat in ctx.cats:
                history[uid, key(name)].add(cat)
    return history


def groups(ctx):
    """A sample number names an actual set of rows in this company, never an arbitrary address."""
    buckets = defaultdict(dict)
    for uid, unit in ctx.units.items():
        for state in unit.states.values():
            for line in state.lines:
                if not line.cat and line.method == "按原始资料分类":
                    groups = buckets[uid, line.account, line.full]
                    groups.setdefault((line.text, line.other), []).append(line)
    for (uid, account, full), bucket in buckets.items():
        samples = list(bucket.values())
        if getattr(ctx, "by_account", False) and account:
            yield uid, account, full, samples
        else:
            for start in range(0, len(samples), 48):
                yield uid, account, full, samples[start : start + 48]


def questions(ctx):
    history = evidence(ctx)
    batch = []
    requests = []
    size = 0
    for i, (uid, account, full, samples) in enumerate(groups(ctx), 1):
        item = {
            "id": i,
            "核算主体": ctx.units[uid].name,
            "相关账户": account[:160],
            "科目全称": full[:180],
            "比较期同名分类": sorted(history[uid, key(account)]),
            "摘要明细": [
                [
                    j,
                    lines[0].text[:220],
                    lines[0].other[:80],
                    len(lines),
                    str(sum((line.final for line in lines), ZERO)),
                ]
                for j, lines in enumerate(samples, 1)
            ],
        }
        if getattr(ctx, "by_account", False) and account:
            item.pop("摘要明细")
            item["摘要举例"] = list(dict.fromkeys(lines[0].text[:130] for lines in samples if lines[0].text))[
                :4
            ]
            item["笔数"] = sum(map(len, samples))
            item["审定金额合计"] = str(sum((l.final for lines in samples for l in lines), ZERO))
        length = len(str(item))
        if batch and (size + length > 36000 or len(batch) == 32):
            requests.append({"类别": ctx.cats, "items": batch})
            batch, size = [], 0
        batch.append(item)
        size += length
    if batch:
        requests.append({"类别": ctx.cats, "items": batch})
    if getattr(ctx, "by_account", False):
        for req in requests:
            req["按账户"] = True
    require(len(requests) <= 48, "本次分类的不同摘要过多，请按公司拆分任务，未省略任何科目。")
    return requests


def record(ctx, unit, account, lines, cat, why, flagged):
    ctx.suggestions.append(
        (
            unit.name,
            account or "（未列账户）",
            cat or "待确认",
            len(lines),
            sum((l.final for l in lines), ZERO),
            "重点复核" if flagged or not cat else "待复核",
            why,
            "、".join(l.src for l in lines[:3]),
        )
    )


def apply(ctx, answers):
    ctx.suggestions = []
    for i, (uid, account, full, samples) in enumerate(groups(ctx), 1):
        entry = answers.get(str(i), {})
        changes = {e["sample"]: e for e in entry.get("exceptions", [])}
        groups_out = defaultdict(list)
        for j, lines in enumerate(samples, 1):
            decision = changes.get(j, entry)
            cat = decision.get("category") or ""
            require(not cat or cat in ctx.cats, "模型选择了底稿中不存在的类别。")
            why = clean(decision.get("why"))[:180] or "未得到可核实的分类依据，请在任务要求中补充说明。"
            flagged = bool(decision.get("review", True)) or key(cat) != key(account)
            for line in lines:
                line.cat = cat
                line.full = full or ("管理费用-" + account if account else "")
                line.method = "AI 分类草稿" if cat else "模型未能确定分类"
            groups_out[cat, why, flagged].extend(lines)
        for (cat, why, flagged), lines in groups_out.items():
            record(ctx, ctx.units[uid], account, lines, cat, why, flagged)


def replay(ctx, accepted):
    """Reuse approved workbook categories without sending the upstream journal to a second model."""
    book = Packet(accepted)
    sheet = book.table(book.find("03-序时账"))
    grouped = defaultdict(list)
    for i in sorted(sheet.rows):
        if i < 3:
            continue
        row = sheet.coords(i)
        if clean(row.get("B")):
            grouped[ctx.alias(row["B"]), year_value(row.get("D"))].append((i, row))
    ctx.suggestions = []
    for uid, unit in ctx.units.items():
        for year, state in unit.states.items():
            if not state.lines:
                continue
            accepted_rows = grouped.get((uid, year), [])
            require(len(state.lines) == len(accepted_rows), "前置底稿行数与来源不符，请重新执行前置任务。")
            categories = defaultdict(list)
            for line, (i, row) in zip(state.lines, accepted_rows):
                cat = clean(row.get("L"))
                require(
                    cat in ctx.cats
                    and clean(row.get("M")) == line.account
                    and money(row.get("S"), allow_blank=False) == line.final,
                    f"前置底稿第 {i} 行的科目、金额或分类未通过核对，请先完成底稿复核。",
                )
                line.cat = cat
                line.full = clean(row.get("K"))
                line.method = f"前置底稿 L{i}"
                categories[line.account, cat].append(line)
            for (account, cat), lines in categories.items():
                record(
                    ctx, unit, account, lines, cat, "沿用已确认的前置底稿分类，原始依据见前置任务。", False
                )
