"""Exercise ordinary AI nodes through the private projects API with isolated synthetic workbooks."""

import json
from io import BytesIO
from zipfile import ZipFile

from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import TestCase
from openpyxl import Workbook, load_workbook

from .models import ProjectFile
from .test_project_expenses import (
    ExpenseFixtures,
    field_codes,
    ledger,
    notes,
    paper,
    procedure,
    stream,
)
from .test_projects import FILES, KEY, completion, task


def reply(provider, key, payload):
    request = json.loads(payload["messages"][-1]["content"])
    if "当前任务" in request and "概况" in str(request) or "前置成果" in request:
        action = request["任务要求"].split()[0]
        data = {"action": action, "year": 2026, "month": 10, "subject": "管理费用", "area": ""}
    elif "类别" in request:
        data = {
            "items": [
                {
                    "id": i["id"],
                    "category": "差旅费" if i["核算主体"] == "甲公司" else "办公费",
                    "why": "根据任务中的明确分类口径",
                    "review": i["核算主体"] == "乙公司",
                }
                for i in request["items"]
            ]
        }
    elif "科目" in request:
        data = {"items": [{"id": i["id"], "index": 1} for i in request["items"]]}
    else:
        return completion("已根据输入回答")
    return completion(json.dumps(data, ensure_ascii=False))


def inputs():
    return [
        ("源.xlsx", ledger()),
        ("空表.xlsx", paper()),
        ("甲.xlsx", procedure("甲公司", 5)),
        ("乙.xlsx", procedure("乙公司", -5, True)),
    ]


class PromptWorkflowTests(ExpenseFixtures, TestCase):
    def setUp(self):
        super().setUp()
        self.mock.side_effect = reply

    def upload(self, items, node="n1", status=200, **extra):
        info = self.get()
        data = {"project": info["id"], "node": node, "intake": "auto", "revision": info["revision"]}
        data.update(extra)
        r = self.client.post(
            FILES, {**data, "file": [SimpleUploadedFile(filename, raw) for filename, raw in items]}
        )
        self.assertEqual(r.status_code, status, r.content[:500])
        return r.json()

    def execute(self, identity="n1", **extra):
        with self.captureOnCommitCallbacks(execute=True):
            self.act("start", node=identity, node_keys={identity: KEY}, **extra)
        info = self.get()
        self.assertNotIn(KEY, json.dumps(info))
        self.assertFalse(info["running"])
        state = info["progress"]["nodes"][identity]
        self.assertNotIn("message", state, state)
        return state

    def test_combined_uses_normal_model_no_rulebook_and_preserves_review(self):
        self.create(
            task("n1", provider="openai", model="gpt-4.1", prompt="combined 甲公司的办公费列作差旅费")
        )
        data = self.upload(list(reversed(inputs())) + [("说明.md", b"additional guidance")])
        self.assertEqual(
            [f.get("role") for f in data["graph"]["nodes"][0]["files"]],
            ["process", "process", "paper", "ledger", None],
        )
        s = self.execute()
        self.assertEqual(s["status"], "review")
        self.assertEqual(s["tokens"], 33)
        self.assertEqual(s["audit"]["groups"], 2)
        # Both a nonmatching account label and an explicit model flag require review.
        self.assertEqual(s["audit"]["review"], 2)
        self.assertEqual({r["company"] for r in s["audit"]["focus"]}, {"甲公司", "乙公司"})
        self.assertEqual(s["audit"]["differences"], 2)
        self.assertEqual(len(s["audit"]["links"]), 2)
        self.assertTrue(all(t["source"] for t in s["audit"]["links"]))
        for call in self.mock.call_args_list:
            provider, secret, payload = call.args
            self.assertEqual((provider, secret, payload["model"]), ("openai", KEY, "gpt-4.1"))
            self.assertNotIn("max_completion_tokens", payload)
            self.assertNotIn(KEY, str(payload))
            self.assertIn("甲公司的办公费列作差旅费", payload["messages"][-1]["content"])
        with ZipFile(BytesIO(self.download("bundle/?node=n1"))) as z:
            self.assertEqual(len(set(z.namelist())), 7)
            for name in ("甲", "乙"):
                self.assertTrue(all(name + ".xlsx" in f for f in field_codes(z.read(name + "-附注.docx"))))
            wb = load_workbook(BytesIO(z.read("管理费用大表-已填写.xlsx")), data_only=True)
            self.assertIn("差异表", wb.sheetnames)
            tab = wb["AI 分类建议"]
            self.assertEqual(tab["F5"].value, "重点复核")
            self.assertEqual(tab["G5"].value, "根据任务中的明确分类口径")
            self.assertEqual(
                {r[1]: r[11] for r in list(wb["03-序时账"].values)[2:] if r[1]},
                {"甲公司": "差旅费", "乙公司": "办公费"},
            )
            wb.close()
        self.act("remove_output", 400, node="n1", file=s["files"][0]["id"])
        self.upload([("extra.txt", b"text")], status=400, output="1")
        self.act("approve", node="n1", text=s["text"])
        self.assertEqual(self.get()["progress"]["tokens"], 33)
        self.assertEqual(self.get()["progress"]["nodes"]["n1"]["tokens"], 33)

    def test_three_steps_reuse_approved_paper_then_pair_word_with_notes(self):
        self.create(
            task("n1", prompt="paper"), task("n2", "n1", prompt="expense"), task("n3", "n2", prompt="word")
        )
        self.upload(inputs()[:2])
        self.upload(inputs()[2:], "n2")
        for identity, calls in (("n1", 2), ("n2", 1), ("n3", 2)):
            state = self.execute(identity)
            self.assertEqual(state["audit"]["calls"], calls)
            self.assertEqual(state["status"], "review")
            self.act("approve", node=identity, text=state["text"])
        with ZipFile(BytesIO(self.download("bundle/"))) as z:
            self.assertEqual(len(z.namelist()), len(set(z.namelist())))
            for name in z.namelist():
                if name.endswith("-附注.docx"):
                    self.assertIn(name.replace("-附注.docx", ".xlsx"), z.namelist())
        with ZipFile(BytesIO(self.download("bundle/?node=n3"))) as z:
            self.assertEqual(set(z.namelist()), {"甲.xlsx", "乙.xlsx", "甲-附注.docx", "乙-附注.docx"})

    def test_single_word_original_kept_with_report_and_explicit_options_used(self):
        self.create(task("n1", prompt="word", thinking="high", max_tokens=32000))
        self.upload([("已填.xlsx", notes())])
        s = self.execute()
        self.assertEqual(s["audit"]["stage"], "word")
        with ZipFile(BytesIO(self.download("bundle/"))) as z:
            self.assertEqual(set(z.namelist()), {"已填.xlsx", "已填-附注.docx"})
        for call in self.mock.call_args_list:
            payload = call.args[2]
            self.assertEqual(payload["max_tokens"], 32000)
            self.assertEqual(payload["reasoning_effort"], "high")

    def test_transactional_batched_files_and_graph_consistency(self):
        self.create(task("n1", prompt="word"))
        self.upload([("bad.xlsx", b"bad"), ("a.txt", b"ok")], status=400)
        self.upload([("a.xlsx", notes()), ("A.xlsx", notes())], status=400)
        self.upload([("a.xlsx", notes())], status=400, role="ledger")
        self.assertFalse(ProjectFile.objects.exists())
        result = self.upload([(f"{i}.xlsx", notes()) for i in range(6)])
        self.assertEqual(ProjectFile.objects.count(), 6)
        result["graph"]["nodes"][0]["files"][0]["role"] = "ledger"
        self.act("save", 400, graph=result["graph"], title="不允许修改文件用途")
        self.upload([("a.xlsx", notes())], status=409, revision=-1)
        self.assertEqual(ProjectFile.objects.count(), 6)
        self.mock.assert_not_called()

    def test_independent_keys_and_fallback_are_per_node(self):
        self.create(task("n1"), task("n2"), task("n3"))
        self.act("start", 400, node_keys={"n4": KEY})
        self.act("start", 400, node_keys={"n1": KEY, "n2": ""})
        with self.captureOnCommitCallbacks(execute=True):
            self.act("start", keys={"deepseek": KEY}, node_keys={"n1": KEY + "1", "n2": KEY + "2"})
        used = {
            json.loads(c.args[2]["messages"][-1]["content"])["当前任务"]: c.args[1]
            for c in self.mock.call_args_list
        }
        self.assertEqual(used, {"n1": KEY + "1", "n2": KEY + "2", "n3": KEY})
        self.assertNotIn(KEY, json.dumps(self.get()))

    def test_read_large_general_sheet_sums_visible_values_without_audit(self):
        self.create(task("n1", prompt="按部门统计数值总额，只需文字", delivery="text"))
        wb = Workbook()
        tab = wb.active
        tab.title = "营业汇总"
        tab.append(["部门", "金额", "说明"])
        for i in range(1, 1501):
            tab.append(["甲" if i % 2 else "乙", 0.1, "打样与加工费用已收到本月对账回函，需经办人确认"])
        tab.append(["甲", 3000, "隐藏的来源"])
        tab.row_dimensions[1502].hidden = True
        data = self.upload([("ordinary.xlsx", stream(wb))])
        self.assertIn("按需读取", data["graph"]["nodes"][0]["files"][0]["text"])
        responses = []

        def general(provider, key, payload):
            req = json.loads(payload["messages"][-1]["content"])
            responses.append(req)
            if "工作簿" in req:
                return completion(
                    json.dumps(
                        {
                            "reads": [
                                {
                                    "source": 1,
                                    "sheet": "营业汇总",
                                    "start": 2,
                                    "end": 1502,
                                    "group": "A",
                                    "sum": ["B"],
                                }
                            ]
                        }
                    )
                )
            return completion("甲、乙分别为 75")

        self.mock.side_effect = general
        state = self.execute()
        self.assertEqual(state["text"], "甲、乙分别为 75")
        figures = responses[-1]["表格查询"][0]["合计"]
        self.assertEqual(figures["甲"]["B"], ["75.0", 750, 0])
        self.assertEqual(figures["甲"], figures["乙"])
        self.assertNotIn("隐藏的来源", str(responses))
        self.assertNotIn("audit", state)
        self.assertEqual(state["tokens"], 22)

    def test_non_audit_general_prompt_with_notes_and_mixed_attachments(self):
        self.create(task("n1", prompt="general 请解释其中的两个数"))
        self.upload([("normal.xlsx", notes()), ("说明.txt", "请说明".encode())])
        result = self.execute()
        self.assertNotIn("audit", result)
        self.assertEqual(result["tokens"], 22)
        self.assertIn("办公费", self.mock.call_args.args[2]["messages"][-1]["content"])

    def test_invalid_categories_bounded_retry_and_no_silent_sample_rules(self):
        self.create(task("n1", prompt="paper"))
        self.upload(inputs()[:2])

        def invalid(provider, key, payload):
            req = json.loads(payload["messages"][-1]["content"])
            if "类别" not in req:
                return reply(provider, key, payload)
            return completion(
                json.dumps(
                    {
                        "items": [
                            {"id": i["id"], "category": "不存在的明细", "why": "无"} for i in req["items"]
                        ]
                    }
                )
            )

        self.mock.side_effect = invalid
        s = self.run_book()["n1"]
        self.assertEqual(s["status"], "error")
        self.assertEqual(self.mock.call_count, 3)
        self.assertIn("分类建议", s["message"])
        self.assertFalse(ProjectFile.objects.filter(output=True).exists())

    def test_retain_excel_drafts_if_word_selection_rejected(self):
        self.create(task("n1", prompt="combined"))
        self.upload(inputs())

        def invalid(provider, key, payload):
            req = json.loads(payload["messages"][-1]["content"])
            if "科目" not in req:
                return reply(provider, key, payload)
            return completion(json.dumps({"items": [{"id": i["id"], "index": 405} for i in req["items"]]}))

        self.mock.side_effect = invalid
        s = self.execute()
        self.assertEqual(s["status"], "review")
        self.assertTrue(s["audit"]["incomplete"])
        self.assertIn("Word 未生成", s["warning"])
        self.assertEqual(len(s["files"]), 5)
        self.assertFalse(any(f["name"].endswith(".docx") for f in s["files"]))
