"""Private tools for ordinary prompt-driven tasks. Files are resolved by the graph, never by an LLM."""

import json
import shutil
import subprocess
from tempfile import TemporaryDirectory

from django.core.exceptions import ValidationError

from . import expense_spec as spec
from . import project_agents as agents
from . import project_delivery, project_expenses, project_store
from .project_graph import require
from .project_planner import Planner


def parents(node, nodes, states, files):
    """Only completed, adjacent tasks (including through a join) can supply workbooks."""
    result = []
    seen = set()

    def visit(k):
        if k in seen or states.get(k, {}).get("status") != "done":
            return
        seen.add(k)
        parent = nodes[k]
        if parent["kind"] == "join":
            for p in parent["after"]:
                visit(p)
            return
        state = states[k]
        audit = state.get("audit", {})
        if "eligible" not in audit:
            return
        source = [
            files[f["id"]]
            for f in state.get("files", [])
            if f["id"] in files and files[f["id"]].node == k and files[f["id"]].output
        ]
        original = [
            (f["role"], files[f["id"]])
            for f in parent["files"]
            if f.get("role") in ("paper", "ledger", "rules")
            and f["id"] in files
            and files[f["id"]].node == k
            and not files[f["id"]].output
        ]
        options = parent.get("options", {})
        result.append(
            {
                "id": k,
                "name": parent["name"],
                "stage": audit.get("stage", "expense"),
                "year": audit.get("year", options.get("year")),
                "month": audit.get("month", options.get("month")),
                "companies": audit.get("companies", 0),
                "original": original,
                "paper": source[0] if source else None,
                "process": [s for s in source if s.name in audit["eligible"]],
            }
        )

    for dep in node["after"]:
        visit(dep)
    return result


def workbook_task(node):
    return bool(
        node.get("_parents")
        or any(
            f.get("role") in ("ledger", "paper", "process")
            or f["text"].startswith("按需读取 · ")
            and f.get("role")
            for f in node["files"]
        )
    )


def stage(folder, rows):
    items, names = [], set()
    for i, (role, source) in enumerate(rows):
        if isinstance(source, dict):
            name, identity = source["name"], ""
        else:
            name, identity = source.name, source.pk.hex
        normalized = spec.canonical(name)
        require(normalized not in names, "同名工作簿可能导致链接冲突，请检查文件名。")
        names.add(normalized)
        path, item = project_expenses.stage(folder, i, name, role, identity)
        if isinstance(source, dict):
            path.write_bytes(source["data"])
        else:
            shutil.copyfile(project_store.location(source.project_id, source.pk), path)
            require(path.stat().st_size == source.size, "工作簿缺失，请重新上传。")
        items.append(item)
    return items


def phase(planner, rows, opts, *, word=False, reviewed=False, skipped=0, guidance=""):
    n = planner.node
    cancel = n.get("_cancel")
    project_expenses.check_cancel(cancel)
    task = {
        "provider": spec.WORD if word else spec.EXPENSE,
        "options": {**opts, "ai": True, "infer": True},
        "_cancel": cancel,
        "_parent": reviewed,
        "_skipped": skipped,
    }
    with TemporaryDirectory(prefix="pm-tool-") as folder:
        items = stage(folder, rows)

        def invoke(mode, answers=None):
            require(project_expenses._RUN.acquire(timeout=60), "表格处理繁忙，请稍后重试。")
            try:
                return project_expenses.invoke(folder, mode, items, node=task, answers=answers)
            finally:
                project_expenses._RUN.release()

        answers = {}
        for req in invoke("ask")["questions"]:
            answers.update(planner.answer(req, word, guidance))
        reply = invoke("run", answers)
        return project_expenses.results(folder, reply)


def audit(planner, plan, previous):
    node = planner.node
    action = plan["action"]
    own = {f.pk.hex: f for f in node["_sources"] if not f.output and f.node == node["id"]}
    docs = []
    support = []
    for f in node["files"]:
        role = f.get("role")
        if role in ("ledger", "paper", "process", "rules"):
            src = own.get(f.get("id"))
            require(src and src.name == f["name"] and src.size == f["size"], "附件已变更，请重新上传。")
            docs.append((role, src))
        else:
            require(not f["text"].startswith("按需读取 · "), "补充资料过大，请将相关口径写入任务要求。")
            support.append(f["name"] + "\n" + f["text"])
    support.extend(t["结果"] for t in previous if t.get("结果"))
    guidance = "\n".join(support)
    require(len(guidance) <= 36000, "请精简参考资料，或把适用的分类口径直接写入任务要求。")
    process = [s for s in docs if s[0] == "process"]
    require(len(process) <= spec.MAX_COMPANIES, "每个节点最多处理 32 家公司的过程表。")
    base = [s for s in docs if s[0] != "process"]
    parents = node.get("_parents", [])
    parent = None
    if not base and (action != "word" or not process):
        require(len(parents) <= 1, "检测到多份上游底稿，请每个节点只连接一份底稿。")
        parent = parents[0] if parents else None
        if parent:
            require(plan["year"] == parent["year"], "本期年度与前置底稿不一致，请核对任务要求。")
    if action == "word":
        require(not base, "本次只生成 Word，请提供已填写的过程表，或在任务要求中说明先填底稿和 Notes。")
        if parent:
            process = [("process", f) for f in parent["process"]]
        require(process, "请上传已填写的 Notes 过程表，或连接已完成两期回写的任务。")
        skipped = parent["companies"] - len(process) if parent else 0
        result = phase(
            planner, process, plan, word=True, reviewed=bool(parent), skipped=skipped, guidance=guidance
        )
        result["audit"].update(stage="word", year=plan["year"], parent=parent["id"] if parent else "")
        return result

    if parent:
        require(
            parent["stage"] == "paper" and parent["paper"],
            "请连接只生成底稿的前置任务，或直接上传原始序时账和底稿。",
        )
        base = [*parent["original"], ("accepted", parent["paper"])]
        plan["month"] = parent["month"]
    require(sum(role == "paper" for role, _ in base) == 1, "请上传一份原始底稿模板，或连接已确认的底稿。")
    require(
        1 <= sum(role == "ledger" for role, _ in base) <= 32,
        "请添加 1 至 32 份包含借方和日期或月份的序时账。",
    )
    if action == "paper":
        require(not parent, "前置底稿已完成，请在本节点上传过程表并要求回写 Notes。")
        process = []
    else:
        require(process, "请上传各公司的 Notes 过程表，或在任务要求中指定只生成底稿。")

    result = phase(planner, base + process, plan, guidance=guidance)
    if action == "combined":
        stats = result["audit"]
        selected = [("process", f) for f in result["_outputs"] if f["name"] in stats["eligible"]]
        try:
            require(selected, "没有已完成两期回写的过程表。")
            report = phase(
                planner,
                selected,
                plan,
                word=True,
                reviewed=True,
                skipped=stats["companies"] - len(selected),
                guidance=guidance,
            )
            require(
                sum(len(f["data"]) for f in result["_outputs"] + report["_outputs"]) <= spec.MAX_OUTPUT,
                "打包文件过大，请单独运行生成 Word 的步骤。",
            )
            result["_outputs"].extend(report["_outputs"])
            result["text"] += "\n" + report["text"]
            stats.update(stage="combined", links=report["audit"]["rows"], notes=report["audit"]["notes"])
            result["warning"] = " ".join(filter(None, (result.get("warning"), report.get("warning"))))
        except (ValidationError, agents.AgentError) as exc:
            project_expenses.check_cancel(node.get("_cancel"))
            reason = exc.messages[0] if isinstance(exc, ValidationError) else str(exc)
            result["warning"] = result.get("warning", "") + " Word 未生成，已保留表格草稿。" + reason
            result["text"] += "\nWord 未完成，请复核已生成的工作簿。"
            stats["incomplete"] = True
    return result


def run(node, key, prompt):
    planner = Planner(node, key)
    try:
        delivery = node.get("delivery", "auto")
        relevant = any(f.get("role") in ("paper", "ledger", "process") for f in node["files"])
        if (relevant or node.get("_parents")) and delivery in ("auto", "xlsx", "docx"):
            require(node["prompt"].strip(), "请在任务要求中说明希望如何处理附件。")
            plan = planner.plan(node.get("_parents", []))
        else:
            plan = {"action": "general"}
        if plan["action"] == "general":
            from .project_tables import prepare

            result = project_delivery.run(node, key, prepare(planner, prompt))
        else:
            require(
                not (
                    delivery == "xlsx"
                    and plan["action"] in ("word", "combined")
                    or delivery == "docx"
                    and plan["action"] in ("paper", "expense")
                ),
                "任务要求与所选交付格式不一致，请将输出交付设为自动。",
            )
            result = audit(planner, plan, json.loads(prompt)["前置结果"])
            result["audit"]["calls"] = planner.calls
            if plan["folder"]:
                result["audit"]["folder"] = plan["folder"]
        result["tokens"] = result.get("tokens", 0) + planner.tokens
        return result
    except ValidationError as exc:
        return {"message": exc.messages[0][:600], "tokens": planner.tokens}
    except agents.AgentError as exc:
        return {"message": str(exc), "tokens": planner.tokens}
    except (OSError, subprocess.SubprocessError):
        return {"message": "附件读取或结果写入失败，请检查文件后重试。", "tokens": planner.tokens}
