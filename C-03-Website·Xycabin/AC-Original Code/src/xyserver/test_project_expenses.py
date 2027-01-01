"""Private multi-entity audit flow. All workbooks are synthetic and all AI calls are simulated."""

import hashlib
import json
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import patch
from xml.etree import ElementTree
from zipfile import ZipFile

from django.core.exceptions import ValidationError
from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import Client, SimpleTestCase, TestCase
from openpyxl import Workbook, load_workbook

from . import project_agents as agents
from . import project_graph as graph
from . import project_jobs as jobs
from .expense_batch import batch
from .expense_book import Packet, Problem
from .expense_ledger import CATEGORIES
from .expense_spec import directory, safe_xlsx
from .expense_word import W, candidates, document, read_section
from .models import Category, ProjectFile, User
from .test_projects import FILES, KEY, MAPS, completion, task


def book_node(identity="n2", *parents, word=True, **options):
    config = dict(year=2026, ai=False)
    config.update(dict(subject="管理费用", area="", folder="") if word else dict(month=10))
    return task(
        identity,
        *parents,
        provider="notes_word" if word else "expense",
        prompt="",
        model="",
        options={**config, **options},
    )


def stream(wb):
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def paper():
    wb = Workbook()
    d = wb.active
    d.title = "02-披露表"
    d["B2"], d["B3"], d["C4"] = "核算主体", "公司", "披露明细"
    s = wb.create_sheet("03-序时账")
    a = wb.create_sheet("04-项目月度分析记录")
    a["A2"] = "主体"
    c = wb.create_sheet("05-报表核对")
    c["C2"] = "核算主体"
    t = wb.create_sheet("99-附注披露（勿动）")
    for i, label in enumerate(CATEGORIES, 5):
        d[f"C{i}"] = label
        t[f"B{i}"] = label
    d["C24"] = "总计"
    for col, val in zip("ABDLOS", ["索引号", "核算主体", "年", "披露明细", "借方金额", "审定数"]):
        s[col + "2"] = val
    s["A3"] = "模板行"
    return stream(wb)


def ledger(unknown=False, comparative=True):
    wb = Workbook()
    s = wb.active
    s.title = "管理费用"
    s.append(
        ["核算主体", "年度", "月", "日", "字", "号", "摘要", "相关账户", "对方科目", "借方金额", "贷方金额"]
    )
    for name in ("甲公司", "乙公司"):
        for index, (year, month, amount) in enumerate(
            [(2026, 1, 32.01), (2026, 10, -2.01), (2026, 11, 6), (2025, 12, 12)]
        ):
            if not comparative and year == 2025 and name == "乙公司":
                continue
            account = "资料用品" if unknown and name == "甲公司" and index == 0 else "办公费"
            s.append([name, year, month, 2, "记", index + 1, "购入用品", account, "银行存款", amount, None])
        s.append([name, 2026, 10, 31, "记", 5, "结转损益", "办公费", "本年利润", None, 30])
    return stream(wb)


def procedure(name, gap=0, swap=False):
    wb = Workbook()
    lead = wb.active
    lead.title = "Lead"
    lead.append(["公司全称"])
    lead.append([name])
    pl = wb.create_sheet("PL")
    pl.append(["项目", "2026年未审数", "2026年审定数", "2025年未审数", "2025年审定数"])
    pl.append(["管理费用", 30 + gap, 30 + gap, 12, 12])
    s = wb.create_sheet("Notes")
    top = 9 if swap else 4
    total, check, summary, end = top + 20, top + 21, top + 22, top + 42
    s[f"B{top - 1}"] = "管理费用"
    s[f"A{top}"] = "披露明细"
    s[f"B{top}"] = "项目"
    s[f"B{summary}"] = "披露明细"
    s[f"B{total}"] = s[f"B{end}"] = "合计"
    s[f"B{check}"] = s[f"B{end + 1}"] = "【校验】"
    for col, year, ref in [("G" if swap else "F", 2026, "C2"), ("F" if swap else "G", 2025, "E2")]:
        s[col + str(top)] = s[col + str(summary)] = str(year) + "年度"
        for r in range(summary + 1, end):
            s[col + str(r)] = f"=SUMIFS({col}{top + 1}:{col}{total - 1},A{top + 1}:A{total - 1},B{r})"
        s[col + str(total)] = f"=SUM({col}{top + 1}:{col}{total - 1})"
        s[col + str(check)] = f"={col}{total}-PL!{ref}"
        s[col + str(end)] = f"=SUM({col}{summary + 1}:{col}{end - 1})"
        s[col + str(end + 1)] = f"={col}{end}-{col}{total}"
    return stream(wb)


def notes(total=10, repeat=False):
    wb = Workbook()
    s = wb.active
    s.title = "Notes"
    for i in [2, 12] if repeat else [2]:
        s[f"B{i}"] = "管理费用"
        for row, label, a, b in [
            (i + 1, "披露明细", "2025年度", "2026年度"),
            (i + 2, "办公费", 0, 11.2),
            (i + 3, "差旅费", 5, -1.2),
            (i + 4, "合计", 5, total),
            (i + 5, "Check", 0, 0),
        ]:
            s[f"B{row}"] = label
            s[f"D{row}"] = a
            s[f"E{row}"] = b
    return stream(wb)


def field_codes(raw):
    with ZipFile(BytesIO(raw)) as z:
        tree = ElementTree.fromstring(z.read("word/document.xml"))
        return [v.text for v in tree.iter("{" + W + "}instrText")]


class ExpenseEngineTests(SimpleTestCase):
    def test_offsetting_differences_are_not_netted(self):
        with TemporaryDirectory() as tmp:
            base = Path(tmp)

            def add(name, data):
                p = base / name
                p.write_bytes(data)
                return p

            sources = [add("乙.xlsx", procedure("乙公司", -2, True)), add("甲.xlsx", procedure("甲公司", 2))]
            result, ctx = batch(
                [add("ledger.xlsx", ledger())],
                add("template.xlsx", paper()),
                sources,
                base,
                year=2026,
                end=10,
            )
            self.assertEqual(sorted(u.states[2026].check for u in ctx.units.values()), [-2, 2])
            self.assertIn("差异表", Packet(next(result.glob("*大表*.xlsx"))).sheets)
            self.assertEqual(len(list((result / "过程表").glob("*.xlsx"))), 2)
            for unit in ctx.units.values():
                self.assertEqual(len(unit.states[2026].lines), 2)
                self.assertEqual(unit.states[2026].final, 30)
                self.assertEqual(unit.states[2025].final, 12)
                self.assertEqual(unit.states[2025].check, 0)
                self.assertEqual(unit.states[2026].check2, 0)
            self.assertEqual(load_workbook(sources[0])["PL"]["C2"].value, 28)

    def test_word_finds_years_and_updates_references_not_values_only(self):
        with TemporaryDirectory() as tmp:
            file = Path(tmp) / "甲.xlsx"
            file.write_bytes(notes())
            tab = Packet(file).table("Notes")
            [block] = candidates(tab, "管理费用", 2026)
            self.assertEqual(block["address"], "B3:E6")
            rows, warnings = read_section(tab, block)
            self.assertFalse(warnings)
            fields = field_codes(document("管理费用", 2026, file.name, rows))
            self.assertEqual(len(fields), 6)
            self.assertIn(r' LINK Excel.Sheet.12 ".\\甲.xlsx" "Notes!R4C5" \t \a ', fields[0])
            self.assertIn("Notes!R4C4", fields[1])
            self.assertIn("Notes!R6C4", fields[-1])
            self.assertNotIn("R7", "".join(fields))
            fields = field_codes(document("管理费用", 2026, file.name, rows, r"D:\报表"))
            self.assertIn(r"D:\\报表\\甲.xlsx", fields[0])
            with self.assertRaises(Problem):
                candidates(tab, "管理费用", 2026, "B3:B6")
            with self.assertRaises(Problem):
                document("管理费用", 2026, '测试"表.xlsx', rows)

    def test_graph_only_accepts_declarative_options_and_local_links(self):
        for name in ["a/b.xlsx", "..\\a.xlsx", "~$a.xlsx", "con.xlsx", "a.xlsm", "a\nb.xlsx"]:
            self.assertFalse(safe_xlsx(name))
        for path in ["..", r"\\intranet\files", "https://example.test", r"D:\..\表", r"C:\A\NUL", 'X:\\a"b']:
            with self.assertRaises(ValueError):
                directory(path)
        for opts in [dict(ai=1), dict(year=True), dict(area="B3"), dict(path="D:"), dict(subject=" ")]:
            with self.assertRaises(ValidationError):
                graph.definition(dict(mode="auto", nodes=[book_node(**opts)]))
        with self.assertRaises(ValidationError):
            graph.definition(dict(mode="auto", nodes=[book_node(word=False, month=13)]))


class ExpenseFixtures:
    def setUp(self):
        Category.objects.update_or_create(slug="tools", defaults={"name": "效率工具", "visible": True})
        self.owner = User.objects.create_user("process", project_access=True)
        self.client.force_login(self.owner)
        self.enterContext(patch("socket.create_connection", side_effect=AssertionError("unexpected network")))
        self.mock = self.enterContext(
            patch.object(agents, "_request", side_effect=AssertionError("unexpected model call"))
        )
        self.enterContext(
            patch.object(
                jobs,
                "Thread",
                side_effect=lambda target, args, **kw: SimpleNamespace(start=lambda: target(*args)),
            )
        )
        self.enterContext(patch.object(jobs, "close_old_connections"))
        self.enterContext(patch.object(jobs, "connections"))

    def post(self, url, payload, status=200):
        r = self.client.post(url, payload, content_type="application/json")
        self.assertEqual(r.status_code, status, r.content[:500])
        return r.json()

    def create(self, *nodes):
        reply = self.post(MAPS, {"title": "管理费用", "graph": {"mode": "auto", "nodes": nodes}}, 201)
        self.url = MAPS + reply["id"] + "/"
        return reply

    def get(self):
        return self.client.get(self.url).json()

    def act(self, action, status=200, **kw):
        return self.post(self.url, dict(action=action, revision=self.get()["revision"], **kw), status)

    def put(self, items, role="process", node="n2", status=200, **extra):
        info = self.get()
        data = dict(project=info["id"], node=node, role=role, revision=info["revision"])
        data.update(extra)
        r = self.client.post(
            FILES, {**data, "file": [SimpleUploadedFile(filename, raw) for filename, raw in items]}
        )
        self.assertEqual(r.status_code, status, r.content[:500])
        return r.json()

    def run_book(self):
        with self.captureOnCommitCallbacks(execute=True):
            self.act("start", keys={"deepseek": KEY})
        reply = self.get()
        self.assertFalse(reply["running"])
        self.assertNotIn(KEY, json.dumps(reply))
        return reply["progress"]["nodes"]

    def download(self, tail):
        response = self.client.get(self.url + tail)
        self.assertEqual(response.status_code, 200)
        self.assertIn("no-store", response["Cache-Control"])
        return b"".join(response.streaming_content)

    def pair(self, issues=False, ai=False, comparative=True):
        self.create(book_node("n1", word=False, ai=ai), book_node("n2", "n1", year=2030))
        self.put([("分录.xlsx", ledger(unknown=ai, comparative=comparative))], "ledger", "n1")
        self.put([("底稿.xlsx", paper())], "paper", "n1")
        self.put(
            [
                ("2.xlsx", procedure("乙公司", -2 if issues else 0, True)),
                ("1.xlsx", procedure("甲公司", 2 if issues else 0)),
            ],
            "process",
            "n1",
        )



class ExpenseAPITests(ExpenseFixtures, TestCase):
    def test_pair_runs_both_nodes_and_download_contains_one_copy_per_firm(self):
        self.pair()
        states = self.run_book()
        self.mock.assert_not_called()
        self.assertEqual(states["n1"]["status"], "done", states["n1"].get("message"))
        self.assertEqual(states["n2"]["status"], "done", states["n2"].get("message"))
        self.assertEqual(states["n2"]["audit"]["rows"][0]["year"], 2026)
        with (
            ZipFile(BytesIO(self.download("bundle/"))) as all_files,
            ZipFile(BytesIO(self.download("bundle/?node=n2"))) as pairs,
        ):
            self.assertEqual(len(all_files.namelist()), 7)
            self.assertEqual(len(set(all_files.namelist())), 7)
            checksums = all_files.read("文件清单.txt").decode("utf-8-sig").split("输出工作簿与校验值")[1]
            for line in checksums.splitlines()[1:]:
                if line.strip():
                    digest, filename = line.split("  ", 1)
                    self.assertEqual(hashlib.sha256(all_files.read(filename)).hexdigest(), digest)
            self.assertEqual(len(pairs.namelist()), 4)
            for name in ("1.xlsx", "2.xlsx"):
                self.assertEqual(all_files.read(name), pairs.read(name))
            for doc in [s for s in pairs.namelist() if s.endswith(".docx")]:
                codes = field_codes(pairs.read(doc))
                self.assertEqual(len(set(codes)), 40)
                self.assertTrue(all(doc[0] + ".xlsx" in k for k in codes))
            with BytesIO(all_files.read("管理费用大表-已填写.xlsx")) as content:
                self.assertNotIn("差异表", load_workbook(content, read_only=True).sheetnames)
        row = self.get()
        row["graph"]["nodes"][0]["options"]["month"] = 9
        self.act("save", title=row["title"], graph=row["graph"])
        self.assertFalse(self.get()["progress"]["nodes"])
        self.assertFalse(ProjectFile.objects.filter(output=True).exists())

    def test_review_is_required_and_keeps_workbook_refs_after_approval(self):
        self.pair(issues=True)
        states = self.run_book()
        self.assertNotIn("n2", states)
        s = states["n1"]
        self.assertEqual(s["status"], "review")
        self.assertEqual(s["audit"]["differences"], 2)
        self.act("remove_output", 400, node="n1", file=s["files"][0]["id"])
        self.act("approve", node="n1", text="差异已记录")
        states = self.run_book()
        self.assertEqual(len(states["n2"]["audit"]["rows"]), 2)
        self.assertEqual(states["n2"]["status"], "done")
        with ZipFile(BytesIO(self.download("bundle/?node=n2"))) as pairs:
            generated = pairs.read("1.xlsx")
        self.create(book_node())
        self.put([("1.xlsx", generated)])
        recheck = self.run_book()["n2"]
        self.assertEqual(recheck["status"], "review")
        self.assertIn("明细 Check", recheck["warning"])
        self.assertEqual(states["n1"]["audit"], s["audit"])

    def test_missing_prior_year_holds_only_the_affected_report(self):
        self.pair(comparative=False)
        s = self.run_book()["n1"]
        self.assertEqual(s["status"], "review")
        self.assertEqual(s["audit"]["eligible"], ["1.xlsx"])
        self.assertEqual(s["audit"]["pending"], 1)
        self.act("approve", node="n1", text=s["text"])
        result = self.run_book()["n2"]
        self.assertEqual(result["status"], "review")
        self.assertEqual([row["file"] for row in result["audit"]["rows"]], ["1.xlsx"])

    def test_private_bulk_inputs_copy_conflicts_and_attachments(self):
        self.create(book_node())
        self.act("start", 400)
        self.put([("a.xlsx", b"invalid")], status=400)
        self.put([("a.xlsx", notes()), ("b.xlsx", ledger())], status=400)
        self.assertEqual(ProjectFile.objects.count(), 0)
        self.put([("A.xlsx", notes()), ("a.xlsx", notes())], status=400)
        self.put([("a.xlsx", notes())], role="paper", status=400)
        self.put([("a.xlsx", notes())], status=409, revision=-1)
        self.put([("a.xlsx", notes())], status=400, output="1")
        files = [(f"{i}.xlsx", notes()) for i in range(6)]
        row = self.put(files)
        refs = row["graph"]["nodes"][0]["files"]
        self.assertEqual(len(refs), 6)
        file_url = self.url + "files/" + refs[0]["id"] + "/?preview=1"
        preview = self.client.get(file_url).json()
        self.assertTrue(preview["limited"])
        self.assertEqual(preview["pages"][0]["numbers"][0], 2)
        copy = self.post(MAPS, {"title": "副本", "graph": row["graph"]}, 201)
        cloned = copy["graph"]["nodes"][0]["files"]
        self.assertEqual(cloned[0]["role"], "process")
        self.assertNotEqual(cloned[0]["id"], refs[0]["id"])
        states = self.run_book()
        self.assertEqual(len(states["n2"]["files"]), 6)
        other = Client()
        other.force_login(User.objects.create_user("other", is_staff=True))
        for url in (file_url, self.url + "bundle/", self.url + "bundle/?node=n2"):
            self.assertEqual(other.get(url).status_code, 404)
        self.assertEqual(
            other.post(
                MAPS, {"title": "副本", "graph": row["graph"]}, content_type="application/json"
            ).status_code,
            400,
        )
        other.force_login(User.objects.create_user("ordinary"))
        self.assertEqual(other.get(MAPS + "expense-rules/").status_code, 403)
        self.assertEqual(other.get(self.url + "bundle/").status_code, 403)
        with BytesIO(b"".join(self.client.get(MAPS + "expense-rules/").streaming_content)) as b:
            self.assertIn("主体对应", load_workbook(b, read_only=True).sheetnames)

    def test_ambiguous_area_and_manual_override_with_unbalanced_total(self):
        self.create(book_node())
        self.put([("A.xlsx", notes(repeat=True))])
        self.assertEqual(self.run_book()["n2"]["status"], "error")
        self.create(book_node(area="B13:E16"))
        self.put([("B.xlsx", notes(total=8, repeat=True))])
        s = self.run_book()["n2"]
        self.assertEqual(s["status"], "review")
        self.assertIn("E16", s["warning"])
        self.assertIn("R14C5", field_codes(self.download("files/" + s["files"][0]["id"] + "/"))[0])

    def test_deepseek_can_only_select_a_supplied_candidate(self):
        self.create(book_node(ai=True))
        self.put([("A.xlsx", notes(repeat=True))])
        self.act("start", 400)
        self.mock.side_effect = None
        self.mock.return_value = completion('{"items":[{"id":1,"index":2}]}')
        s = self.run_book()["n2"]
        self.assertEqual(s["status"], "review", s.get("message"))
        self.assertEqual(s["audit"]["rows"][0]["range"], "B13:E16")
        self.assertEqual(s["tokens"], 11)
        provider, key, request = self.mock.call_args.args
        self.assertEqual(provider, "deepseek")
        self.assertEqual(request["model"], "deepseek-flash")
        self.assertNotIn("A.xlsx", str(request))
        self.assertNotIn("11.2", str(request))
        self.assertNotIn(KEY, str(request))
        self.create(book_node(ai=True))
        self.put([("A.xlsx", notes(repeat=True))])
        self.mock.return_value = completion('{"items":[{"id":1,"index":999}]}')
        self.assertEqual(self.run_book()["n2"]["status"], "error")

    def test_deepseek_classifies_only_unknown_accounts_then_requires_review(self):
        self.pair(ai=True)
        self.mock.side_effect = None
        self.mock.return_value = completion('{"items":[{"id":1,"category":"办公费","why":"文具"}]}')
        s = self.run_book()["n1"]
        self.assertEqual(s["status"], "review", s.get("message"))
        self.assertIn("AI 分类建议", s["warning"])
        self.assertEqual(s["audit"]["issues"], 0)
        payload = str(self.mock.call_args.args[2])
        self.assertIn("资料用品", payload)
        for value in ["甲公司", "32.01", "乙公司", "分录.xlsx", KEY]:
            self.assertNotIn(value, payload)
