"""Batch orchestration and read-back validation. Inputs are read-only; outputs are published as one fresh directory."""

import datetime as dt
import tempfile
import uuid
from collections import defaultdict
from pathlib import Path

from .expense_book import ZERO, Packet, assert_same, key, money, require, sha
from .expense_ledger import Setup, ingest
from .expense_notes import apply_process, locate_files
from .expense_paper import build_compare, build_disclosure, build_journal, build_monthly
from .expense_reports import report


def naming_list(ledger_paths, template, process_paths, config):
    led = [Path(p).resolve() for p in ledger_paths]
    tpl = Path(template).resolve()
    proc = [Path(p).resolve() for p in process_paths]
    cfg = Path(config).resolve() if config else None
    require(led and tpl, "请提供序时账与底稿模板。")
    allfiles = led + [tpl] + proc + ([cfg] if cfg else [])
    require(len(set(allfiles)) == len(allfiles), "同一个文件被当作不同输入或被重复选择。")
    for p in allfiles:
        require(
            p.is_file() and p.suffix.lower() == ".xlsx" and not p.name.startswith("~$"),
            "未找到有效工作簿 " + p.name,
        )
    require(len(set(key(p.name) for p in led)) == len(led), "多份序时账需要不同的文件名以便追溯。")
    return led, tpl, proc, cfg, allfiles


def verify_paper(ctx, b):
    ledger = b.table(ctx.labels["03-序时账"])
    display = b.table(ctx.labels["02-披露表"])
    tag = b.table(ctx.labels["99-附注披露（勿动）"])
    monthly = b.table(ctx.labels["04-项目月度分析记录"])
    lines = 0
    for idx, u in enumerate(ctx.units.values()):
        require(
            tag.read("B" + str(u.tag_top)) == u.name and display.read("B" + str(u.disc_head)) == u.name,
            "附注披露或底稿核算主体不一致",
        )
        for yr, st in u.states.items():
            sums = defaultdict(lambda: ZERO)
            for line in st.lines:
                a = str(line.paper_row)
                lines += 1
                require(
                    ledger.read("B" + a) == u.name
                    and ledger.read("D" + a) == yr
                    and ledger.read("L" + a) == (line.cat or "待确认"),
                    "底稿分录主体、年度或披露分类不匹配。",
                )
                current = money(ledger.read("S" + a), "序时账 S" + a, False)
                require(
                    current == line.final == sum(money(ledger.read(k + a)) for k in "OPR"),
                    "序时账金额未能对上原始分录。",
                )
                if not line.prior_row:
                    require(
                        not any(ledger.read(k + a) for k in ("AA", "AB", "AC", "AD", "AE", "AF", "AG", "AH")),
                        "新增分录不能填写审计结论。",
                    )
                sums[line.cat] += current
            if st.missing:
                continue
            cc = "D" if yr == ctx.year else "E"
            values = {}
            for n, cat in enumerate(ctx.cats, 1):
                i = str(u.tag_top + 2 + n)
                r = str(u.disc_head + n)
                require(tag.read("B" + i) == display.read("C" + r) == cat, "披露明细表头不匹配。")
                value = money(tag.read(cc + i), "99-附注披露 " + cc + i, False)
                require(
                    value == sums[cat] == money(display.read(cc + r), "02-披露表 " + cc + r, False),
                    "底稿披露分项未对平 " + cat,
                )
                values[cat] = value
            monrow = 23 + idx * 42 + (21 if yr == ctx.year else 0)
            require(
                sum(values.values(), ZERO)
                == st.final
                == tag.read(cc + str(u.tag_top + 66))
                == display.read(cc + str(u.disc_head + 20))
                == monthly.read("R" + str(monrow)),
                "底稿两年披露合计与序时账或月度分析不符。",
            )
            # Notes is filled from the verified company's 99-附注披露 block.
            st.group = values
    require(lines == len([i for i in ledger.rows if i >= 3]), "底稿有未归属的明细行")
    return lines


def verify_result(ctx, path):
    p = Packet(path)
    verify_paper(ctx, p)
    require(("差异表" in p.sheets) == bool(ctx.issues), "差异表与核对结论不一致。")
    s = p.table("主体核对")
    recon = p.table(ctx.labels["05-报表核对"])
    n = 4
    for u in ctx.units.values():
        for yr, st in u.states.items():
            n += 1
            require(s.read("A" + str(n)) == u.name and s.read("B" + str(n)) == yr, "主体核对表错误")
            k = str(u.recrow)
            raw = "H" if yr == ctx.year else "I"
            aud = "N" if yr == ctx.year else "O"
            if st.check is None:
                require(
                    s.read("D" + str(n)) != "相符" and recon.read(aud + k) == "待核实",
                    "不能把未核实数据作为 0",
                )
            else:
                require(
                    s.read("H" + str(n)) == st.check == recon.read(aud + k) == st.detail - st.pl_final,
                    "明细差额不一致",
                )
                require(s.read("I" + str(n)) == st.check2 == st.recap - st.detail, "汇总差额不一致")
                require(recon.read(raw + k) == st.before - st.pl_raw, "未审数核对错误")
                if st.check or st.check2 or st.before != st.pl_raw:
                    require(any(e.year == yr for e in u.issues), "未登记差异")
    if ctx.issues:
        d = p.table("差异表")
        require(d.maxrow == len(ctx.issues) + 4, "差异记录数不一致")
        for i, x in enumerate(ctx.issues, 5):
            require(
                d.read("A" + str(i)) == x.company and d.read("F" + str(i)) == x.delta,
                "差异说明与表内金额不一致",
            )
    assert_same(ctx.book.path, path, [k for k in ctx.book.names if k.startswith("xl/externalLinks/")])
    # Independent Excel reader checks sheet relationships, dimensions and cell styles.
    import openpyxl

    w = openpyxl.load_workbook(path, read_only=True, data_only=True, keep_links=False)
    require(
        w.active.title == "主体核对"
        and len(w.sheetnames)
        == len(ctx.book.sheets) + 3 + int(bool(ctx.issues)) + int(bool(getattr(ctx, "suggestions", None))),
        "底稿页签顺序或数量有误",
    )
    w.close()


def summary_text(ctx, sim, source_rows, results):
    allst = [s for u in ctx.units.values() for s in u.states.values()]
    rows = [
        "管理费用多主体批处理" + ("  ·  模拟演练，请勿作为实际审计结果" if sim else ""),
        "",
        f"范围  {ctx.year} 年 1—{ctx.end} 月及 {ctx.year - 1} 年比较期，金额单位为元。",
        f"识别到 {len(ctx.units)} 家，原账读取 {source_rows:,} 行，已写回 {sum(u.sealed for u in ctx.units.values())} 份过程表。",
        f"按公司和年度核对，其中 {sum(s.status == '相符' for s in allst)} 项相符，{sum(s.status == '有差异' for s in allst)} 项金额不符，{sum(s.check is None for s in allst)} 项缺资料或未回写。",
        "核对结果以工作簿“主体核对”为准。"
        + (
            "发现未决事项，请查看底稿中的“差异表”。" if ctx.issues else
            "本次仅生成底稿，未与过程表核对。" if ctx.paper_only else "所有已选主体均对平，未创建“差异表”。"
        ),
        "查阅“处理明细”可追溯原始行号。查阅“范围说明”可核对期外记录和结转。",
        "",
    ]
    for u in ctx.units.values():
        rows += [u.name + "    " + (u.result or "未输出过程表") + "    " + getattr(u, "section", "")]
        for y, s in u.states.items():
            if s.check is None:
                rows.append(f"  {y}   未核对，{s.status}")
                continue
            rows.append(
                f"  {y}   底稿 {s.final:,.2f}    PL {s.pl_final:,.2f}    明细 Check {s.check:,.2f}    汇总 Check {s.check2:,.2f}    {s.status}"
            )
    if getattr(ctx, "suggestions", None):
        rows += ["", "本次使用了 AI 辅助分类，见“AI 分类建议”，请逐项复核。"]
    if ctx.unassigned:
        rows += ["", "以下非流水工作表未导入"] + ctx.unassigned
    if ctx.issues:
        rows += ["", "差异及待复核事项"] + [
            f"{x.company}  {x.year}  {x.item}    {x.reason}" for x in ctx.issues
        ]
    rows += [
        "",
        "复核范围",
        "本次比对底稿未审及审定金额、Notes 管理费用明细及汇总和各自的 PL。不同层次的差额不能直接累加。金额相符并不保证每个分项分类正确。",
        "保留原始工作簿的外部链接和既有审计说明。其他报表、原有外链错误和历史审计结论不在这次自动复核范围内。",
        "比较过程表时优先使用其已保存的 PL 结果。打开输出文件时建议不更新外部链接。变更任一源表后请重新运行。",
        "底稿来源金额和 Notes 为本次处理的快照，不会自动改写独立的过程表。",
        "系统未在新增记录上代填审计结论。请在对外使用前复核并签字。",
    ]
    return "\n".join(rows) + "\n"


def batch(
    ledger_paths,
    template,
    process_paths,
    folder,
    year=2026,
    end=10,
    config=None,
    sim=False,
    progress=None,
    classify=None,
    run_name=None,
    infer=False,
):
    say = progress or (lambda _: None)
    led, tpl, files, cfg, inputs = naming_list(ledger_paths, template, process_paths, config)
    folder = Path(folder).resolve()
    require(folder.is_dir(), "请选择现有输出目录")
    if any("模拟" in p.name for p in inputs):
        sim = True
    name = run_name or (("模拟-" if sim else "") + "管理费用-" + dt.datetime.now().strftime("%Y%m%d-%H%M%S"))
    require(Path(name).name == name and name not in ("", ".", ".."), "输出目录名不合法")
    result = folder / name
    if result.exists():
        result = folder / (name + "-" + uuid.uuid4().hex[:5])
    require(not result.exists(), "无法使用已有输出目录")
    say("读取输入并检查公司、年度和期间")
    stamps = {f: sha(f) for f in inputs}
    ctx = Setup(tpl, year, end, cfg, infer=infer)
    source_rows = ingest(ctx, led, len(files))
    if classify:
        classify(ctx)
    ctx.finish()
    say("核对主体与过程表的对应关系")
    ctx.paper_only = infer and not files
    if ctx.paper_only:
        for unit in ctx.units.values():
            for st in unit.states.values():
                if not st.missing:
                    st.status = "待接过程表"
    else:
        locate_files(ctx, files)
    say("按公司构建底稿、披露表与月度分析")
    build_journal(ctx)
    build_disclosure(ctx)
    build_monthly(ctx)
    verify_paper(ctx, ctx.book)
    with tempfile.TemporaryDirectory(prefix=".expense-", dir=folder) as tmp:
        stage = Path(tmp) / "result"
        stage.mkdir()
        procs = stage / "过程表"
        procs.mkdir()
        for idx, u in enumerate(ctx.units.values(), 1):
            say(f"写入并校验 {idx} / {len(ctx.units)}   {u.name}")
            apply_process(ctx, u, procs)
        say("编制主体核对表及差异来源，逐表复核")
        build_compare(ctx)
        report(ctx, sim)
        final = stage / (("模拟-" if sim else "") + "管理费用大表-已填写.xlsx")
        ctx.book.save(final)
        verify_result(ctx, final)
        require(
            all(sha(p) == sig for p, sig in stamps.items()),
            "运行期间有输入文件被修改，请关闭并重新选择输入文件。",
        )
        (stage / "核对结果.txt").write_text(summary_text(ctx, sim, source_rows, procs), "utf-8-sig")
        data = ["来源文件与校验值（SHA-256）"] + [
            f"{checksum}  {file.name}" for file, checksum in stamps.items()
        ]
        data += ["", "输出工作簿与校验值（SHA-256，按文件名匹配）"] + [
            f"{sha(z)}  {z.name}" for z in sorted(stage.rglob("*.xlsx"))
        ]
        (stage / "文件清单.txt").write_text("\n".join(data) + "\n", "utf-8-sig")
        require(not result.exists(), "目标目录已存在，请重新运行")
        stage.rename(result)
    return result, ctx
