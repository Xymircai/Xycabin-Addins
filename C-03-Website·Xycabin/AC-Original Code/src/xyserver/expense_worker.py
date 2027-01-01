"""Isolated XLSX/Word worker. Receives staged local copies and declarative options, never API credentials."""

import json
import sys
import zipfile
from collections import defaultdict
from pathlib import Path


def limits():
    if sys.platform.startswith("linux"):
        import resource

        for resource_key, value in [
            (resource.RLIMIT_AS, 512 * 1024**2),
            (resource.RLIMIT_CPU, 95),
            (resource.RLIMIT_FSIZE, 96 * 1024**2),
            (resource.RLIMIT_CORE, 0),
        ]:
            hard = resource.getrlimit(resource_key)[1]
            cap = min(hard, value) if hard != resource.RLIM_INFINITY else value
            resource.setrlimit(resource_key, (cap, cap))


if __name__ == "__main__":
    limits()
    base = Path(__file__).resolve().parent
    sys.path.insert(0, str(base.parent))
    from xyserver.expense_spec import office_runtime

    office_runtime()

from xyserver import expense_inference as inference
from xyserver.expense_batch import batch
from xyserver.expense_book import (
    WP,
    Packet,
    Problem,
    S,
    clean,
    key,
    require,
    validate_archive,
    xml,
)
from xyserver.expense_ledger import Setup, ingest
from xyserver.expense_spec import EXPENSE, MAX_OUTPUT, ROLES, WORD, safe_leaf, safe_xlsx
from xyserver.expense_word import candidates, document, read_section


def source(raw):
    require(safe_xlsx(raw["name"]), "请检查工作簿名称。")
    p = Path("in") / str(int(raw["index"])) / raw["name"]
    require(p.is_file() and not p.is_symlink(), "未找到附件，请重新上传。")
    return p


def inspect(items):
    result = []
    for raw in items:
        path = source(raw)
        with zipfile.ZipFile(path) as z:
            validate_archive(z)
            sheets = xml(z.read(WP)).find(S + "sheets")
            require(sheets is not None and 1 <= len(sheets) <= 180, "请上传包含有效工作表的文件。")
            names = {key(s.get("name")) for s in sheets}
            role = raw["role"]
            if role == "auto":
                from xyserver.expense_profiles import identify

                visible = [s.get("name") for s in sheets if s.get("state", "visible") == "visible"]
                require(visible, "请保留至少一张可见工作表。")
                result.append(identify(path, visible))
                continue
            if role == "paper":
                require({"02-披露表", "03-序时账"} <= names, "底稿模板需包含 02-披露表和 03-序时账。")
            if role == "rules":
                require({"主体对应", "分类规则"} & names, "请使用下载的主体对应与分类规则模板。")
            if role == "process":
                require("notes" in names, "公司过程表必须包含 Notes 工作表。")
            result.append(f"{ROLES[role][0]} · {len(sheets)} 张表 · 保留原件")
    return {"meta": result}


def preview(item):
    """Read only a bounded part of the original, not the text of the whole workbook."""
    from openpyxl.utils import column_index_from_string

    path = source(item)
    pkg = Packet(path)
    order = [
        "主体核对",
        "差异表",
        "Notes",
        "PL",
        "02-披露表",
        "03-序时账",
        "主体对应",
        "分类规则",
        "范围说明",
    ]
    with zipfile.ZipFile(path) as z:
        root = xml(z.read(WP))
        visible = {s.get("name") for s in root.find(S + "sheets") if s.get("state", "visible") == "visible"}
    names = list(dict.fromkeys(n for n in order + list(pkg.sheets) if n in visible))[:10]
    result = []
    budget = 42000
    for title in names:
        tab = pkg.table(title)
        hidden = set()
        for e in tab.el.iter(S + "col"):
            if e.get("hidden") in ("1", "true"):
                hidden.update(range(int(e.get("min")), min(32, int(e.get("max"))) + 1))
        rows, numbers = [], []
        start = 1
        if title == "Notes":
            for r in sorted(tab.rows):
                if clean(tab.read("B" + str(r))) == "管理费用":
                    start = r
                    break
        for i in sorted(tab.rows):
            if i < start or tab.rows[i].get("hidden") in ("1", "true"):
                continue
            data = {column_index_from_string(k): clean(v)[:240] for k, v in tab.coords(i).items() if clean(v)}
            data = {k: v for k, v in data.items() if k <= 32 and k not in hidden}
            if not data:
                continue
            row = [data.get(j, "") for j in range(1, max(data) + 1)]
            size = sum(map(len, row)) + len(row)
            if size >= budget:
                break
            rows.append(row)
            numbers.append(i)
            budget -= size
            if len(rows) >= 110:
                break
        if rows:
            result.append({"name": title, "rows": rows, "numbers": numbers})
        if budget < 512:
            break
    return {"text": "工作簿内容预览", "pages": result, "limited": True}


def groups(ctx):
    accounts = defaultdict(list)
    for uid, u in ctx.units.items():
        for state in u.states.values():
            for line in state.lines:
                if not line.cat and line.account and line.method in ("未匹配相关账户", "配置中没有匹配规则"):
                    accounts[uid, line.account].append(line)
    return accounts


def suggest(ctx):
    accounts = groups(ctx)
    ids = {uid: i for i, uid in enumerate(ctx.units, 1)}
    rows = []
    for i, ((uid, account), lines) in enumerate(accounts.items(), 1):
        if i > 40:
            break
        samples = list(dict.fromkeys(l.text[:180] for l in lines if l.text))[:3]
        rows.append({"id": i, "公司代号": ids[uid], "相关账户": account[:120], "抽样摘要": samples})
    return [{"类别": ctx.cats, "items": rows[j : j + 20]} for j in range(0, len(rows), 20)]


def apply_suggestions(ctx, answer):
    ctx.suggestions = []
    for i, ((uid, account), lines) in enumerate(groups(ctx).items(), 1):
        value = answer.get(str(i), {})
        cat = value.get("category", "")
        if not isinstance(cat, str) or cat not in ctx.cats:
            cat = ""
        note = clean(value.get("why"))[:90] or (
            "本次仅辅助前 40 组未匹配科目" if i > 40 else "没有可核实的模型建议"
        )
        for line in lines:
            if cat:
                line.cat = cat
                line.full = line.full or "管理费用-" + line.account
                line.method = "DeepSeek 建议，需复核"
            else:
                line.method = "模型未能确定分类"
        ctx.suggestions.append((ctx.units[uid].name, account, cat or "未识别", len(lines), note))


def amounts(value):
    return None if value is None else f"{value:,.2f}"


def output(path, label):
    require(path.is_file() and safe_leaf(path.name), "输出文件名不受支持，请缩短过程表文件名。")
    return {"name": path.name, "path": path.as_posix(), "text": label}


def expense(items, opts, phase, answers):
    sources = defaultdict(list)
    for f in items:
        sources[f["role"]].append(source(f))
    paper = sources["paper"][0]
    ledgers = sources["ledger"]
    processes = sources["process"]
    config = next(iter(sources["rules"]), None)
    year, month = opts["year"], opts["month"]
    infer = opts.get("infer", False)
    accepted = next(iter(sources["accepted"]), None)
    if phase == "ask":
        if accepted:
            return {"questions": []}
        ctx = Setup(paper, year, month, config, infer=infer)
        ctx.by_account = opts.get("by_account", False)
        ingest(ctx, ledgers, len(processes))
        return {"questions": inference.questions(ctx) if infer else suggest(ctx)}

    def classify(ctx):
        ctx.by_account = opts.get("by_account", False)
        if accepted:
            inference.replay(ctx, accepted)
        elif infer:
            inference.apply(ctx, answers)
        else:
            apply_suggestions(ctx, answers)
    target, ctx = batch(
        ledgers,
        paper,
        processes,
        Path.cwd(),
        year,
        month,
        config,
        classify=classify if opts["ai"] else None,
        infer=infer,
        run_name="results",
    )
    main = next(target.glob("*.xlsx"))
    outputs = [output(main, "管理费用多主体底稿，含主体核对及分类依据")]
    rows = []
    eligible = []
    for u in ctx.units.values():
        if u.sealed:
            require(u.result != main.name, "请避免过程表与结果底稿重名。")
            outputs.append(output(target / "过程表" / u.result, "公司过程表 · " + u.section))
            if all(st.check is not None for st in u.states.values()):
                eligible.append(u.result)
        for y, st in u.states.items():
            rows.append(
                {
                    "company": u.name,
                    "year": y,
                    "amount": amounts(st.final) if st.lines else None,
                    "detail": amounts(st.check),
                    "sum": amounts(st.check2),
                    "status": st.status,
                    "file": u.result,
                    "range": getattr(u, "section", ""),
                }
            )
    for file in ["核对结果.txt", "文件清单.txt"]:
        outputs.append(output(target / file, file[:-4]))
    done = len(outputs) - 3
    bad = sum(any(s.status == "有差异" for s in u.states.values()) for u in ctx.units.values())
    pending = sum(any(s.check is None for s in u.states.values()) for u in ctx.units.values())
    count = sum(len(u.states[year].lines) for u in ctx.units.values())
    review = []
    if ctx.issues:
        review.append(
            f"请查看底稿「差异表」的 {len(ctx.issues)} 条记录。不同核对环节的同一差额不能重复累加。"
        )
    if ctx.unassigned:
        review.append("存在未导入的非流水表，请核对结果说明。")
    if getattr(ctx, "suggestions", None):
        review.append("请复核底稿中的「AI 分类建议」。")
    summary = f"{year} 年 1—{month} 月及 {year - 1} 年比较期，共 {len(ctx.units)} 家公司，本期 {count:,} 笔。已生成 1 份底稿和 {done} 份过程表。"
    summary += (
        f"金额有差异 {bad} 家，待补资料或未回写 {pending} 家。" if ctx.issues else "各公司两期金额均相符。"
    )
    if pending:
        summary += f"仅 {len(eligible)} 份两年均已回写的过程表可继续生成 Word。"
    extra = {}
    if infer:
        suggestions = getattr(ctx, "suggestions", [])
        flagged = sum(r[5] == "重点复核" for r in suggestions)
        extra = {"year": year, "month": month, "stage": "paper" if ctx.paper_only else "expense",
                 "groups": len(suggestions), "review": flagged, "transactions": count,
                 "focus": [dict(company=r[0], account=r[1], category=r[2], count=r[3], why=r[6])
                           for r in suggestions if r[5] == "重点复核"][:12]}
        if ctx.paper_only:
            summary = f"已生成 {len(ctx.units)} 家公司的底稿草稿，{year} 年 1—{month} 月共 {count:,} 笔。未进行过程表核对。"
        if suggestions:
            summary += f" 分类依据共 {len(suggestions)} 项，其中 {flagged} 项需重点复核。"
        review.append("这是草稿。金额相符不代表分类正确，新增分录未签署审计结论。")
    return {
        "outputs": outputs,
        "text": summary,
        "audit": dict(
            **extra,
            companies=len(ctx.units),
            eligible=eligible,
            differences=bad,
            pending=pending,
            issues=len(ctx.issues),
            rows=rows,
        ),
        "warning": " ".join(review),
    }


def word(items, opts, phase, answers, skipped=0, reviewed=False):
    dest = Path("results")
    dest.mkdir(exist_ok=True)
    outputs = []
    messages = []
    rows = []
    requests = []
    subject = opts["subject"].strip()
    year = opts["year"]
    area = opts["area"]
    for ident, raw in enumerate(items, 1):
        path = source(raw)
        try:
            pkg = Packet(path)
            require("Notes" in pkg.sheets, "请保留名为 Notes 的工作表。")
            sheet = pkg.table("Notes")
            options = candidates(sheet, subject, year, area)
            require(options, "未找到匹配年度的披露汇总，请手动填写 Notes 范围。")
            if opts["ai"] and not area and phase == "ask":
                requests.append(
                    {
                        "id": ident,
                        "候选区域": [
                            {"index": i, "标题": c["title"], "区域": c["address"]}
                            for i, c in enumerate(options[:16], 1)
                        ],
                    }
                )
                continue
            if phase == "ask":
                continue
            exact = [c for c in options if key(c["title"]) == key(subject)]
            if len(exact) == 1:
                section = exact[0]
                if opts["ai"] and not area:
                    selected = answers.get(str(ident), {}).get("index")
                    if selected != options.index(section) + 1:
                        messages.append(f"{path.name} 未获一致的模型建议，采用经校验的唯一同名区域。")
            elif opts["ai"] and not area:
                index = answers.get(str(ident), {}).get("index")
                require(
                    type(index) is int and 1 <= index <= min(len(options), 16),
                    "区域无法唯一确认，请手动指定带表头和合计的范围。",
                )
                section = options[index - 1]
                require(
                    key(section["title"]) == key(subject), "模型建议的科目与指定科目不一致，请手动确认区域。"
                )
            else:
                raise Problem("未找到唯一的同名科目，请填写 Notes 区域。")
            values, checks = read_section(
                sheet, section, check_detail=not reviewed or subject != "管理费用" or bool(area)
            )
            label = path.stem + "-附注.docx"
            if not safe_leaf(label):
                label = f"公司{ident:02d}-附注.docx"
            require(safe_leaf(label) and not (dest / label).exists(), "报告文件名重复。")
            stream = document(subject, year, path.name, values, opts["folder"])
            (dest / label).write_bytes(stream)
            outputs.append(output(dest / label, "Notes 附注 · Excel 链接报告"))
            rows.append(
                dict(
                    source=raw["id"],
                    file=path.name,
                    document=label,
                    range=section["address"],
                    fields=len(values) * 2,
                    year=year,
                    columns=section["columns"],
                    issues=checks,
                )
            )
            messages.extend(path.name + " " + v for v in checks)
            del sheet, pkg
        except (Problem, ValueError, OSError, zipfile.BadZipFile, KeyError, IndexError) as exc:
            messages.append(
                path.name
                + " · "
                + (str(exc)[:160] if isinstance(exc, Problem) else "工作表结构异常，请重算并保存。")
            )
    if phase == "ask":
        return {
            "questions": [
                {"科目": subject, "年度": year, "items": requests[i : i + 16]}
                for i in range(0, len(requests), 16)
            ]
        }
    require(outputs, "没有生成 Word 报告。" + (" ".join(messages[:2]) or "请先完成上游两年数据核对。"))
    if skipped:
        messages.insert(0, f"上游有 {skipped} 家未完成两期核对，未生成对应报告。")
    count = sum(r["fields"] for r in rows)
    scope = "已使用指定解压目录。" if opts["folder"] else "请将 Word 与对应 Excel 一起解压到同一目录。"
    return {
        "text": f"已生成 {len(rows)} 份「{subject}」Word 报告，共 {count} 个 Excel 链接域。" + scope,
        "outputs": outputs,
        "audit": {"rows": rows, "issues": len(messages), "notes": messages[:64]},
        "warning": " ".join(messages)[:1200]
        or ("请核对 AI 辅助定位的范围与年度。" if requests or opts["ai"] and not area else ""),
    }


def main():
    data = json.loads(sys.stdin.buffer.read(1024 * 1024))
    mode = data["mode"]
    items = data["items"]
    if mode == "inspect":
        return inspect(items)
    if mode == "preview":
        return preview(items[0])
    require(data["provider"] in (WORD, EXPENSE), "任务类型不正确。")
    args = items, data["options"], mode, data.get("answers", {})
    result = (
        expense(*args)
        if data["provider"] == EXPENSE
        else word(*args, data.get("skipped", 0), data.get("reviewed", False))
    )
    if "outputs" in result:
        require(
            sum(Path(o["path"]).stat().st_size for o in result["outputs"]) <= MAX_OUTPUT,
            "输出合计超过 96 MiB，请按公司拆分。",
        )
    return result


if __name__ == "__main__":
    try:
        response = main()
    except Problem as e:
        response = {"error": str(e)[:600]}
    except MemoryError:
        response = {"error": "表格展开后超出本次处理内存，请按公司拆分或移除无用格式。"}
    except Exception:
        response = {"error": "工作簿结构不受支持或文件损坏。请重算保存为 .xlsx 后重试。"}
    sys.stdout.buffer.write(json.dumps(response, ensure_ascii=True, allow_nan=False).encode("ascii"))
