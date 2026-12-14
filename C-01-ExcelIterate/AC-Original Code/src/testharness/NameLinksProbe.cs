using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml;
using Excel_Iterate;

partial class WorkbookToolsProbe
{
    private static string Esc(string text) { return System.Security.SecurityElement.Escape(text); }
    private static void NamePackage(string file, string a, string b, string formula, string extraNames = "", string objectFormula = null, bool missing = false, string firstSheet = "S1", string secondFormula = "Same", string validations = "")
    {
        const string s = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using (var output = File.Create(file)) using (var zip = new ZipArchive(output, ZipArchiveMode.Create))
        {
            Part(zip, "xl/workbook.xml", "<workbook xmlns='" + s + "' xmlns:r='" + r + "'><sheets><sheet name='" + Esc(firstSheet) + "' r:id='s1'/><sheet name='S2' r:id='s2'/></sheets>"
                + "<externalReferences><externalReference r:id='a'/><externalReference r:id='b'/></externalReferences><definedNames>"
                + "<definedName name='Unused'>[1]Data!#REF!</definedName><definedName name='Same' localSheetId='0'>[1]Data!$A$1</definedName>"
                + "<definedName name='Same' localSheetId='1'>[2]Data!$B$1</definedName><definedName name='Keep'>S1!$A$8</definedName>" + extraNames + "</definedNames></workbook>");
            Part(zip, "xl/_rels/workbook.xml.rels", "<Relationships><Relationship Id='a' Target='externalLinks/externalLink9.xml'/><Relationship Id='b' Target='externalLinks/externalLink4.xml'/>"
                + "<Relationship Id='s1' Target='worksheets/sheet1.xml'/><Relationship Id='s2' Target='worksheets/sheet2.xml'/></Relationships>");
            foreach (int part in new[] { 9, 4 })
            {
                Part(zip, "xl/externalLinks/externalLink" + part + ".xml", "<externalLink xmlns='" + s + "' xmlns:r='" + r + "'><externalBook r:id='p'/></externalLink>");
                Part(zip, "xl/externalLinks/_rels/externalLink" + part + ".xml.rels", "<Relationships><Relationship Id='p' Type='" + (missing && part == 4 ? "http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath/xlPathMissing" : r + "/externalLinkPath") + "' Target='" + Esc(part == 9 ? a : b) + "' TargetMode='External'/></Relationships>");
            }
            Part(zip, "xl/worksheets/sheet1.xml", "<worksheet xmlns='" + s + "'><sheetData><row r='1'><c r='A1'><f>" + Esc(formula) + "</f><v>17</v></c></row></sheetData>" + validations + "</worksheet>");
            Part(zip, "xl/worksheets/sheet2.xml", "<worksheet xmlns='" + s + "'><sheetData><row r='1'><c r='A1'><f>" + Esc(secondFormula) + "</f><v>9</v></c></row></sheetData></worksheet>");
            if (objectFormula != null) Part(zip, "xl/charts/chart1.xml", "<chart><f>" + Esc(objectFormula) + "</f></chart>");
        }
    }
    private static void NameLinkChecks(string folder, string a, string b, string report)
    {
        AddressNameChecks(folder, a, b, report);
        MissingPathReportChecks(folder, a, b, report);
        MissingPathBreakChecks(folder, a, b, report);
        ValidationLinkChecks(folder, a, b, report);
        LocalSheetQuotationChecks(folder, a, b);
        string target = Path.Combine(folder, "names.xlsx");
        NamePackage(target, a, b, "\"Unused\"&UnusedMore");
        var analysis = LinkNameAnalysis.Read(target); var plan = analysis.Plan(a);
        Check(plan.Count == 2 && plan.Single(n => n.Name == "Same").Sheet == "S1", "external-reference order resolves source even when part numbers are 9 and 4");
        Reject(() => analysis.Plan(b), "a local name used on S2 is not deleted");
        Check(plan.All(n => n.Sources.Count == 1 && n.Sources.Contains(a)), "only the exact selected source's scoped names are planned");
        var described = XlsxLinkPackage.Scan(target); LinkNameAnalysis.Describe(target, described);
        Check(described.First(n => n.SourcePath == a).Status == "仅名称管理器定义引用（2 个名称）", "scan explains name-only links and their count");
        Check(analysis.Semantic("='" + Path.GetDirectoryName(a) + Path.DirectorySeparatorChar + "[" + Path.GetFileName(a) + "]Data'!#REF!") == analysis.Semantic("[1]Data!#REF!"), "native full-path and package index forms identify the same source");
        string stage = Path.Combine(folder, "renamed-stage.xlsx");
        Check(analysis.CanReuseAt(stage) && !analysis.CanReuseAt(Path.Combine(folder, "other", "renamed-stage.xlsx")),
            "analysis can reuse the same verified bytes in a same-directory stage");
        NamePackage(target, a, b, "'[names.xlsx]S1'!A1");
        var selfQualified = LinkNameAnalysis.Read(target);
        Check(selfQualified.CanReuseAt(target) && !selfQualified.CanReuseAt(stage),
            "a self-qualified formula is reanalyzed when the staged workbook has a different name");
        foreach (string use in new[] { "Unused", "SUM(Unused)", "S1!Same", "'S1'!Same", "INDIRECT(\"Unused\")", "EVALUATE(A1)" })
        { NamePackage(target, a, b, use); var value = LinkNameAnalysis.Read(target); Reject(() => value.Plan(a), "used or dynamic name is refused: " + use); }
        NamePackage(target, a, b, "S2!Same"); Check(LinkNameAnalysis.Read(target).Plan(a).Count == 2, "explicit other-sheet scope does not use the selected sheet's same name");
        foreach (string value in new[] { "Table1[Unused]", "Table1[[#Headers],[Unused]]", "[2]!Unused" })
        { NamePackage(target, a, b, value); Check(LinkNameAnalysis.Read(target).Plan(a).Count == 2, "structured columns and another workbook's name are not local name uses: " + value); }
        NamePackage(target, a, b, "17", "<definedName name='Wrapper'>Unused</definedName>"); Reject(() => LinkNameAnalysis.Read(target).Plan(a), "other defined-name dependencies are protected");
        NamePackage(target, a, b, "17", "", "S1!Same"); Reject(() => LinkNameAnalysis.Read(target).Plan(a), "chart/object formula dependencies are protected");
        NamePackage(target, a, b, "17", "<definedName name='Mixed'>[1]Data!A1+[2]Data!A1</definedName>"); Reject(() => LinkNameAnalysis.Read(target).Plan(a), "mixed-source names are refused");
        NamePackage(target, a, b, "[1]Data!A1+[2]Data!B1"); Reject(() => LinkNameAnalysis.Read(target).Plan(a), "one cell using selected and other sources is refused before native conversion");
        NamePackage(target, a, b, "17", "<definedName name='Unused'>[1]Data!A2</definedName>"); Reject(() => LinkNameAnalysis.Read(target).Plan(a), "duplicate identity in the same scope is refused");
        NamePackage(target, a, b, "17", "", null, true);
        Check(LinkNameAnalysis.Read(target).Plan(a).Count == 2, "xlPathMissing metadata for another source does not hide valid names");
        NamePackage(target, a, b, "17");
        using (var stream = File.Open(target, FileMode.Open, FileAccess.ReadWrite)) using (var zip = new ZipArchive(stream, ZipArchiveMode.Update)) Part(zip, "xl/embeddings/opaque.bin", "unreadable object");
        Reject(() => LinkNameAnalysis.Read(target).Plan(a), "opaque embedded objects prevent unproven name cleanup");
        string sameA = Path.Combine(folder, "one", "same.xlsx"), sameB = Path.Combine(folder, "two", "same.xlsx");
        NamePackage(target, sameA, sameB, "17");
        Check(LinkNameAnalysis.Read(target).Plan(sameA).All(n => n.Sources.Contains(sameA) && !n.Sources.Contains(sameB)), "same leaf filename in another directory is not the selected source");
        NamePackage(target, a, b, "17");
        using (var stream = File.Open(target, FileMode.Open, FileAccess.ReadWrite)) using (var zip = new ZipArchive(stream, ZipArchiveMode.Update)) zip.GetEntry("xl/externalLinks/externalLink9.xml").Delete();
        Reject(() => LinkNameAnalysis.Read(target), "required package read failure never becomes an empty safe plan");
        NamePackage(target, a, b, "17", "<definedName name='Overflow'>[99999999999999999999]Data!A1</definedName>");
        Reject(() => LinkNameAnalysis.Read(target), "overflowing numeric source indices cannot masquerade as filenames");
        NamePackage(target, a, b, "17", "", null, false, "A'B");
        var quoted = LinkNameAnalysis.Read(target); var wrongScope = new NameAwareBook { FullName = target, StripScopeQuote = true };
        using (var refs = new ComBag()) Reject(() => quoted.NativeNames(wrongScope, quoted.Plan(a), refs), "a sheet named A-apostrophe-B never aliases a different sheet AB");

        foreach (string mode in new[] { "ok", "read", "identity", "formula", "delete", "save", "used", "edit" })
        {
            NamePackage(target, a, b, mode == "used" ? "Unused" : "17"); byte[] before = File.ReadAllBytes(target);
            var session = JournalSession(report, new[] { target }, a, "  断开链接  ", true);
            var app = (LinkFakeApp)session.App; var previous = app.Workbooks.Items[1];
            var book = new NameAwareBook { FullName = target, Owner = app.Workbooks, Sheet = previous.Sheet,
                FailNameRead = mode == "read", WrongNameIdentity = mode == "identity", WrongNameFormula = mode == "formula",
                FailNameDeleteAt = mode == "delete" ? 2 : 0, FailNameSave = mode == "save", EditOnNameRead = mode == "edit" };
            app.Workbooks.Items[1] = book; session.Execute(null);
            if (mode == "ok")
            {
                Check(book.NameDeletes == 2 && session.Batch.Changes[0].Applied, "production session deletes both unused scoped names and commits native break");
                Check(XlsxLinkPackage.Scan(target).Select(l => l.SourcePath).SequenceEqual(new[] { b }), "native model preserves the other source after index renumbering");
                Check(LinkNameAnalysis.Read(target).Names.Count == 2 && LinkNameAnalysis.Read(target).Names.Any(n => n.Name == "Same" && n.Sheet == "S2"), "other scope's same name and internal names survive");
            }
            else
            {
                Check(!session.Batch.Changes[0].Applied && File.ReadAllBytes(target).SequenceEqual(before), "name failure never falsely commits original bytes: " + mode);
                if (mode == "used") Check(session.Batch.Checkpoints.Count == 0 && book.NameDeletes == 0, "unsafe dependency is rejected before checkpoint or deletion");
                if (mode == "read" || mode == "identity" || mode == "formula") Check(book.NameDeletes == 0, "all native name handles are verified before first deletion: " + mode);
                if (mode == "edit") Check(book.NameDeletes == 0 && !book.Saved && book.SaveCount == 0, "new edits during native name reads are not saved or overwritten");
                if (mode == "delete" || mode == "save")
                    Check(session.Batch.State == "UndoFailed" && File.Exists(session.Batch.Checkpoints[0].Backup),
                        "unsafe automatic rollback retains its original copy: " + mode);
                Check(!session.Links[0].Status.Contains("原链接未改变"), "failure status makes no unsupported unchanged claim: " + mode);
            }
            if (mode == "ok" || session.Batch.State == "Undone")
                Check(session.Batch.Checkpoints.Count == 0, "successful save or automatic rollback clears the temporary protection: " + mode);
        }
        foreach (string command in new[] { "请断开该链接", "断开链接！", "请断开链接", "断开 链接" })
        {
            NamePackage(target, a, b, "17"); var session = JournalSession(report, new[] { target }, a, command, true); string hash = XlsxLinkPackage.Hash(target);
            Reject(() => session.ReadMappings(), "only the new exact command is accepted: " + command);
            Check(!session.Links[0].BreakRequested && XlsxLinkPackage.Hash(target) == hash, "rejected command never requests break or alters the workbook");
            if (command == "请断开该链接")
            { string message = null; try { session.ReadMappings(); } catch (InvalidOperationException error) { message = error.Message; } Check(message != null && message.Contains("断链指令已改为「断开链接」"), "old command gives a specific migration instruction before any write"); }
        }
        NamePackage(target, a, b, "17"); byte[] noopBefore = File.ReadAllBytes(target);
        var noop = JournalSession(report, new[] { target }, a, "断开链接", true); var noopApp = (LinkFakeApp)noop.App;
        var noopBook = new NameAwareBook { FullName = target, Owner = noopApp.Workbooks, Sheet = noopApp.Workbooks.Items[1].Sheet, NoNameDelete = true }; noopApp.Workbooks.Items[1] = noopBook;
        noop.Execute(null);
        Check(!noop.Batch.Changes[0].Applied && XlsxLinkPackage.Scan(target).Any(l => l.SourcePath == a) &&
            File.ReadAllBytes(target).SequenceEqual(noopBefore), "silent no-op name deletion is caught and leaves the original bytes");
    }

    private static void ValidationLinkChecks(string folder, string a, string b, string report)
    {
        string target = Path.Combine(folder, "validation-links.xlsx");
        const string broken = "<dataValidation type='list' sqref='C2:C3 C5'><formula1>[2]Data!#REF!</formula1></dataValidation>";
        const string preserved = "<dataValidation type='list' sqref='D2:D3'><formula1>yes,no</formula1></dataValidation>";
        foreach (string mode in new[] { "orphan", "open-broken", "closed-broken", "open-edit", "open-lock",
            "open-retry", "open-recovery-pending", "save-failure", "valid", "overlap" })
        {
            bool opened = mode != "closed-broken";
            string validation = mode == "valid" ? broken.Replace("#REF!", "$B$1:$B$2") :
                mode == "overlap" ? broken.Replace("C2:C3 C5", "C2:D3") :
                mode == "orphan" || mode == "save-failure" ? "" : broken;
            NamePackage(target, a, b, "[1]Data!A1", secondFormula: "17",
                validations: "<dataValidations>" + validation + preserved + "</dataValidations>");
            var engine = JournalSession(report, new[] { target }, b, "", opened);
            var app = (LinkFakeApp)engine.App;
            NameAwareBook book = null;
            if (opened)
            {
                book = new NameAwareBook { FullName = target, Owner = app.Workbooks, Sheet = app.Workbooks.Items[1].Sheet,
                    FailNameSave = mode == "save-failure", CleanAfterBreakLink = true };
                app.Workbooks.Items[1] = book;
            }
            var stagedBooks = new List<NameAwareBook>();
            var workerBooks = new LinkFakeBooks { Items = new LinkFakeBook[0], SupportReopen = true };
            workerBooks.OpenFixture = file =>
            {
                var staged = new NameAwareBook { FullName = file, Sheet = new LinkFakeSheet { Name = "S1" }, CleanAfterBreakLink = true };
                stagedBooks.Add(staged);
                return staged;
            };
            engine.StageApplicationForProbe = () => new LinkFakeApp { Workbooks = workerBooks };
            engine.Scan(new[] { target });
            var sheet = ((LinkFakeBook)app.ActiveWorkbook).Sheet;
            sheet.Values[engine.Links.FindIndex(link => link.SourcePath == b) + 1, 2] = LinkAssistantSession.BreakCommand;
            if (mode == "valid" || mode == "overlap")
                sheet.Values[engine.Links.FindIndex(link => link.SourcePath == a) + 1, 2] = LinkAssistantSession.BreakCommand;
            string before = XlsxLinkPackage.Hash(target);
            int reopenAttempts = 0;
            app.Workbooks.SupportReopen = true;
            app.Workbooks.OpenFixture = file =>
            {
                if (++reopenAttempts == 1 && mode == "open-retry" || mode == "open-recovery-pending")
                    throw new IOException("injected reopen failure");
                return new LinkFakeBook { FullName = file, Sheet = book.Sheet };
            };
            FileStream shareLock = null;
            bool retriedSharing = false;
            engine.Operations.DiagnosticLineAdded += line =>
            {
                if (mode != "open-lock") return;
                if (line.Contains("前台目标已关闭以重新载入"))
                    shareLock = File.Open(target, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                else if (shareLock != null && line.Contains("暂存提交失败"))
                { shareLock.Dispose(); shareLock = null; retriedSharing = true; }
            };
            try
            {
                foreach (string progress in engine.Steps(() => false))
                    if (mode == "open-edit" && progress.StartsWith("已处理暂存副本", StringComparison.Ordinal)) book.Saved = false;
            }
            finally { if (shareLock != null) shareLock.Dispose(); }
            string summary = engine.LastResult;
            if (mode == "save-failure")
                Check(summary.Contains("失败1条") && XlsxLinkPackage.Hash(target) == before &&
                    book.AccessModes.Count == 0 && !book.ReadOnly && book.CloseCount == 0 &&
                    stagedBooks.Count == 0 && app.Workbooks.Items.Contains(book),
                    "a failed explicit save leaves the original bytes and the open target in place");
            else if (mode == "closed-broken" || mode == "open-broken" || mode == "orphan")
            {
                Check(summary.Contains("成功1条，跳过1条，失败0条") && XlsxLinkPackage.ScanReportParts(target).Single().SourcePath == a,
                    "an external link retained by a broken validation can be disconnected");
                var remaining = SheetXml(target).SelectNodes("//*[local-name()='dataValidation']").Cast<XmlElement>().Single();
                Check(remaining.GetAttribute("sqref") == "D2:D3" && remaining.InnerText == "yes,no",
                    "the unrelated dropdown survives the selected break");
                if (mode == "orphan")
                    Check(book.CloseCount == 0 && book.SaveCount == 1 && book.AccessModes.Count == 0 &&
                        app.Workbooks.Items.Contains(book), "an orphaned link is explicitly saved while the original stays open");
                else
                {
                    Check(stagedBooks.Count == 2 && stagedBooks.Sum(staged => staged.ValidationDeletes) == 2 && workerBooks.Count == 0 &&
                        app.Workbooks.Count == (opened ? 2 : 1), "the invalid rule is removed on the isolated stage");
                    if (opened)
                        Check(book.CloseCount == 1 && book.AccessModes.Count == 0 && reopenAttempts == 1 &&
                            app.Workbooks.Added.CloseCount == 1 && app.Workbooks.Items.Any(item => item.FullName == target && !item.ReadOnly),
                            "the verified stage is installed and reopened in the same host with a temporary workbook");
                }
                Check(SheetXml(target).SelectSingleNode("//*[local-name()='f']").InnerText == "[1]Data!A1",
                    "the unselected source's cell formula remains");
            }
            else if (mode == "open-edit")
                Check(summary.Contains("失败1条") && !book.Saved && book.CloseCount == 0 && app.Workbooks.Added == null &&
                    XlsxLinkPackage.Hash(target) == before, "concurrent edits stop a staged commit before any foreground close");
            else if (mode == "open-lock" || mode == "open-retry")
                Check(summary.Contains("失败1条") && XlsxLinkPackage.Hash(target) == before && book.CloseCount == 1 &&
                    (mode == "open-lock" ? retriedSharing && reopenAttempts == 1 : reopenAttempts == 2) &&
                    app.Workbooks.Added.CloseCount == 1 && app.Workbooks.Items.Any(item => item.FullName == target),
                    "sharing or initial reload failure restores the prior bytes and reopens the same path");
            else if (mode == "open-recovery-pending")
                Check(engine.Batch.State == "UndoFailed" && File.Exists(engine.Batch.Checkpoints.Single().Backup) &&
                    engine.Batch.Checkpoints.Single().ReopenPending && XlsxLinkPackage.Hash(target) == before &&
                    reopenAttempts == 2 && app.Workbooks.Added.CloseCount == 0,
                    "failed recovery retains the checkpoint and keeps the temporary window available");
            else
                Check(stagedBooks.Count == 0 && book.CloseCount == 0 && book.ValidationDeletes == 0 && XlsxLinkPackage.Hash(target) == before &&
                    engine.Operations.Text.Contains(mode == "overlap" ? "数据验证区域重叠" : "仍被数据验证规则使用"),
                    "validation preflight blocks the workbook before any of its rows can write");
        }

        NamePackage(target, a, b, "17", secondFormula: "17");
        var failing = JournalSession(report, new[] { target }, a, "", true);
        var failingApp = (LinkFakeApp)failing.App;
        failingApp.Workbooks.Items[1] = new NameAwareBook { FullName = target, Owner = failingApp.Workbooks,
            Sheet = failingApp.Workbooks.Items[1].Sheet, FailNameRead = true };
        failing.Scan(new[] { target });
        var failingSheet = ((LinkFakeBook)failingApp.ActiveWorkbook).Sheet;
        failingSheet.Values[1, 2] = failingSheet.Values[2, 2] = LinkAssistantSession.BreakCommand;
        Check(failing.Execute(null).Contains("失败1条，未执行1条") && failing.Batch.Changes.Count(c => c.FailureReason == null) == 1,
            "a failed link does not mark the later unexecuted row as failed");
    }
    private static void MissingPathReportChecks(string folder, string source, string replacement, string report)
    {
        string workbook = Path.Combine(folder, "missing-path-report.xlsx");
        foreach (string target in new[] { XlsxLinkPackage.WpsFileUri(replacement), "未定位来源.xlsx" })
        {
            NamePackage(workbook, source, target, "[2]Data!A1", missing: true);
            var session = JournalSession(report, new[] { workbook }, source, replacement, true);
            Check(session.Scan(new[] { workbook }) == 2, "report includes ordinary and xlPathMissing relationships");
            var app = (LinkFakeApp)session.App;
            var reopened = new LinkAssistantSession(app);
            var missing = reopened.Links.Single(link => link.IsMissingPath);
            var sheet = ((LinkFakeBook)app.ActiveWorkbook).Sheet;
            int missingRow = reopened.Links.IndexOf(missing) + 1;
            int normalRow = reopened.Links.FindIndex(link => link.SourcePath == source) + 1;
            Check(missing.SourcePath == null && (string)sheet.Values[missingRow, 1] == target
                && ((string)sheet.Values[missingRow, 3]).Contains("可断开或填写新链接"), "missing source keeps its original target and report status after reopen");
            sheet.Values[normalRow, 2] = report;
            sheet.Values[missingRow, 2] = "";
            reopened.Execute(null);
            Check(XlsxLinkPackage.Scan(workbook).Single().SourcePath == report
                && XlsxLinkPackage.ScanReport(workbook).Single(link => link.IsMissingPath).RawTarget == target,
                "a blank missing-source row allows ordinary replacement and preserves the missing relationship");
            NamePackage(workbook, source, target, "[2]Data!A1", missing: true);
            reopened.Scan(new[] { workbook });
            session = reopened;
            missingRow = session.Links.FindIndex(link => link.IsMissingPath) + 1;
            sheet.Values[missingRow, 2] = Path.GetDirectoryName(replacement) + @"\\[" + Path.GetFileName(replacement) + "]";
            var book = app.Workbooks.Items[1];
            Check(session.Execute(null).Contains("成功1条") && book.CloseCount == 0,
                "native replacement accepts formula-style paths and keeps the open workbook open");
            Check(XlsxLinkPackage.Scan(workbook).Select(l => l.SourcePath).SequenceEqual(new[] { source, replacement })
                && !XlsxLinkPackage.ScanReport(workbook).Any(l => l.IsMissingPath),
                "only the selected missing path is rebound to an ordinary external source");
            Check(session.Batch.Checkpoints.Count == 0, "missing-source replacement clears the temporary protection after success");
        }
        string sibling = Path.Combine(folder, "另一目录", "同名.xlsx");
        NamePackage(workbook, sibling, "同名.xlsx", "[2]Data!A1", missing: true);
        var links = XlsxLinkPackage.ScanReportParts(workbook);
        var missingSource = links.Single(l => l.IsMissingPath);
        Reject(() => LinkAssistantSession.MatchMissingHostName(new[] { "同名.xlsx" }, missingSource, links),
            "a host basename cannot select a missing relationship when another saved source uses the same filename");
        Check(LinkAssistantSession.MatchMissingHostName(new[] { "同名.xlsx", XlsxLinkPackage.WpsFileUri(sibling) }, missingSource, links) == "同名.xlsx",
            "an exact missing filename is safe when the host separately identifies the same-named saved path");
        Reject(() => LinkAssistantSession.MatchMissingHostName(new[] { "同名.xlsx", "同名.xlsx", sibling }, missingSource, links),
            "duplicate unqualified host tokens remain ambiguous");
        var savedAfterBreak = links.Where(l => !l.IsMissingPath).ToList();
        var parsed = LinkAssistantSession.ParseHostSources(new[] { "同名.xlsx", sibling }, workbook, savedAfterBreak);
        Check(parsed.Single(token => token.Path == sibling).Name == sibling && parsed.Single(token => token.Name == "同名.xlsx").Path == null,
            "the host's stale short token stays unbound after the matching relationship was removed");
        var lastSource = new List<ExternalLinkInfo> { missingSource };
        string history = Path.Combine(folder, "第三目录", "同名.xlsx");
        Check(LinkAssistantSession.MatchMissingHostName(new[] { sibling, "同名.xlsx", history }, missingSource, lastSource) == "同名.xlsx",
            "the remaining short source takes precedence over two previously broken full paths");
        Check(LinkAssistantSession.MatchMissingHostName(new[] { sibling }, missingSource, lastSource,
                allowAbsent: true, verifiedName: "同名.xlsx") == null,
            "a removed short source never falls back to a previously broken full path");
        const string normalizedTarget = "保存后改写.xlsx";
        foreach (string target in new[] { XlsxLinkPackage.WpsFileUri(Path.Combine(folder, normalizedTarget)), normalizedTarget })
        {
            NamePackage(workbook, source, target, "[2]Data!A1", missing: true);
            var session = JournalSession(report, new[] { workbook }, source, replacement, true);
            session.Scan(new[] { workbook });
            var app = (LinkFakeApp)session.App;
            int row = session.Links.FindIndex(link => link.IsMissingPath) + 1;
            var sheet = ((LinkFakeBook)app.ActiveWorkbook).Sheet;
            sheet.Values[row, 2] = replacement;
            NamePackage(workbook, source, normalizedTarget, "[2]Data!A1");
            string before = XlsxLinkPackage.Hash(workbook);
            StopAfterSave(session, () =>
            {
                Check(session.Batch.Changes.Single().Applied,
                    "equivalent WPS save normalization preserves the report row and applies its replacement");
                app.Workbooks.Items[1].Close(false);
            });
            Check(XlsxLinkPackage.Hash(workbook) == before && session.Batch.Checkpoints.Count == 0,
                "automatic rollback restores the actual saved pre-replacement identity");
        }
    }
    private static void MissingPathBreakChecks(string folder, string source, string replacement, string report)
    {
        string workbook = Path.Combine(folder, "missing-path-break.xlsx");
        const string legacyName = "审核2.XLS";
        const string names = "<definedName name='Y'>[2]Data!#REF!</definedName>" +
            "<definedName name='Y' localSheetId='0'>[2]Data!#REF!</definedName>";
        foreach (string target in new[] { legacyName, XlsxLinkPackage.WpsFileUri(replacement) })
        {
            NamePackage(workbook, source, target, "[2]Data!A1", names, missing: true, secondFormula: "Y$5");
            var session = JournalSession(report, new[] { workbook }, source, "", true);
            var app = (LinkFakeApp)session.App;
            var book = new NameAwareBook { FullName = workbook, Owner = app.Workbooks, Sheet = app.Workbooks.Items[1].Sheet };
            app.Workbooks.Items[1] = book;
            session.Scan(new[] { workbook });
            var sheet = ((LinkFakeBook)app.ActiveWorkbook).Sheet;
            int row = session.Links.FindIndex(l => l.IsMissingPath) + 1;
            Check(row > 0, "missing-path break fixture has a real xlPathMissing report row");
            sheet.Values[row, 2] = "  " + LinkAssistantSession.BreakCommand + "  ";
            string result = session.Execute(null);
            Check(result.Contains("成功1条，跳过1条，失败0条") && ((string)sheet.Values[row, 3]).Contains("已断开"),
                "exact C-column command saves the missing-path break: " + result);
            Check(XlsxLinkPackage.ScanReportParts(workbook).Single().SourcePath == source && book.CloseCount == 0,
                "only the selected relationship is removed and the open workbook remains open");
            var remainingNames = LinkNameAnalysis.Read(workbook).Names;
            Check(book.NameDeletes == 3 && remainingNames.Count == 3 && remainingNames.All(n => n.Name != "Y"),
                "both scoped Y names and the selected source's Same are removed, other names survive");
            XmlDocument data = SheetXml(workbook);
            Check(data.SelectSingleNode("//*[local-name()='f']") == null &&
                  data.SelectSingleNode("//*[local-name()='v']").InnerText == "17",
                "direct external cell formula freezes its existing value");
            Check(session.Scan(new[] { workbook }) == 1 && !session.Links[0].IsMissingPath,
                "a fresh scan lists just the preserved link");
        }

        foreach (bool normalizeOnSave in new[] { false, true })
        {
            string target = normalizeOnSave ? XlsxLinkPackage.WpsFileUri(replacement) : legacyName;
            NamePackage(workbook, source, target, "[2]Data!A1", names, missing: true, secondFormula: "Y$5");
            var mixed = JournalSession(report, new[] { workbook }, source, "", true);
            var mixedApp = (LinkFakeApp)mixed.App;
            mixedApp.Workbooks.Items[1] = new NameAwareBook { FullName = workbook, Owner = mixedApp.Workbooks,
                Sheet = mixedApp.Workbooks.Items[1].Sheet, NormalizeMissingTarget = normalizeOnSave ? replacement : null };
            mixed.Scan(new[] { workbook });
            var mixedSheet = ((LinkFakeBook)mixedApp.ActiveWorkbook).Sheet;
            mixedSheet.Values[1, 2] = mixedSheet.Values[2, 2] = LinkAssistantSession.BreakCommand;
            Check(mixed.Execute(null).Contains("成功2条") && XlsxLinkPackage.ScanReportParts(workbook).Count == 0 &&
                LinkNameAnalysis.Read(workbook).Names.Single().Name == "Keep",
                normalizeOnSave ? "batch follows the same absolute source when a save reclassifies the pending link" :
                    "ordinary and missing-path break work together even when WPS renumbers relationships");
        }

        foreach (bool breakMissing in new[] { true, false })
        {
            string first = Path.Combine(folder, "另一目录", legacyName);
            NamePackage(workbook, first, legacyName, "[1]Data!A1", names, missing: true, secondFormula: "[2]Data!A1");
            var session = JournalSession(report, new[] { workbook }, first, "", true);
            var app = (LinkFakeApp)session.App;
            app.Workbooks.Items[1] = new NameAwareBook { FullName = workbook, Owner = app.Workbooks, Sheet = app.Workbooks.Items[1].Sheet };
            session.Scan(new[] { workbook });
            var sheet = ((LinkFakeBook)app.ActiveWorkbook).Sheet;
            sheet.Values[session.Links.FindIndex(l => l.IsMissingPath == breakMissing) + 1, 2] = LinkAssistantSession.BreakCommand;
            Check(session.Execute(null).Contains("成功1条") && XlsxLinkPackage.ScanReportParts(workbook).Single().IsMissingPath != breakMissing,
                "break only the selected saved relationship among two same-named sources");
            var remaining = LinkNameAnalysis.Read(workbook);
            Check(remaining.Names.Single(n => n.Name == "Same").Sheet == (breakMissing ? "S1" : "S2"),
                "the other same-named link keeps its scoped name");
            Check((SheetXml(workbook).SelectSingleNode("//*[local-name()='f']") != null) == breakMissing,
                "the selected cell formula freezes and the other source keeps its formula");
        }

        foreach (bool sameResolvedPath in new[] { false, true })
        {
            string fullSource = sameResolvedPath ? Path.Combine(folder, legacyName) : source;
            NamePackage(workbook, fullSource, legacyName, sameResolvedPath ? "17" : "Y", names, missing: true, secondFormula: "17");
            var session = JournalSession(report, new[] { workbook }, fullSource, "", true);
            var app = (LinkFakeApp)session.App;
            var book = new NameAwareBook { FullName = workbook, Owner = app.Workbooks, Sheet = app.Workbooks.Items[1].Sheet };
            app.Workbooks.Items[1] = book;
            session.Scan(new[] { workbook });
            var sheet = ((LinkFakeBook)app.ActiveWorkbook).Sheet;
            sheet.Values[session.Links.FindIndex(l => l.IsMissingPath) + 1, 2] = LinkAssistantSession.BreakCommand;
            string before = XlsxLinkPackage.Hash(workbook);
            session.Execute(null);
            Check(book.NameDeletes == 0 && XlsxLinkPackage.Hash(workbook) == before &&
                session.Operations.Text.Contains(sameResolvedPath ? "解析到同一路径" : "检测到名称引用"),
                "conflicting formula identities or a live name dependency stop the break before any edit");
        }
    }

    private static void LocalSheetQuotationChecks(string folder, string a, string b)
    {
        string original = Path.Combine(folder, "quoted-name.xlsx");
        string saved = Path.Combine(folder, "unquoted-name.xlsx");
        const string quoted = "'S1'!$A$1";
        const string unquoted = "S1!$A$1";
        const string format = "<definedName name='LocalAddress'>{0}</definedName>";
        NamePackage(original, a, b, quoted, string.Format(format, quoted));
        NamePackage(saved, a, b, unquoted, string.Format(format, unquoted));
        var before = LinkNameAnalysis.Read(original);
        var removed = new List<LinkDefinedName>();
        string differentSource = Path.Combine(folder, "unselected.xlsx");
        before.Verify(LinkNameAnalysis.Read(saved), differentSource, removed);
        Check(before.Semantic(quoted) == before.Semantic(unquoted), "WPS quote normalization preserves the known local sheet address");
        Check(before.Semantic("\"'S1'!$A$1\"") != before.Semantic("\"S1!$A$1\"") &&
              before.Semantic("'Missing'!$A$1") != before.Semantic("Missing!$A$1"),
              "literal strings and unknown sheet identifiers are not normalized as known local references");

        NamePackage(saved, a, b, unquoted, string.Format(format, "S2!$A$1"));
        Reject(() => before.Verify(LinkNameAnalysis.Read(saved), differentSource, removed),
            "redirecting an unrelated defined name to a different real sheet remains a verification failure");
        NamePackage(saved, a, b, unquoted, string.Format(format, "S1!$B$1"));
        Reject(() => before.Verify(LinkNameAnalysis.Read(saved), differentSource, removed),
            "changing an unrelated defined name's address remains a verification failure");
    }

    private static void AddressNameChecks(string folder, string a, string b, string report)
    {
        string target = Path.Combine(folder, "address-names.xlsx");
        string y = "<definedName name='Y' localSheetId='0'>[1]Data!#REF!</definedName>";
        foreach (string formula in new[] { "Y$5", "$Y$5", "$Y5", "Y5", "Y$5:AA$9", "$Y$5:$AA$9", "Y:Y", "$Y:$Y", "Y:$Y", "$Y:Y", "S1!Y$5", "'S1'!$Y$5", "SUM(S1!Y$5,'S1'!$Y:$Y)", "[2]Data!$Y$5" })
        {
            NamePackage(target, a, b, formula, y);
            Check(LinkNameAnalysis.Read(target).Plan(a).Count == 3, "A1 cell or whole-column reference is not a defined-name Y use: " + formula);
        }
        foreach (string formula in new[] { "Y", "SUM(Y)", "S1!Y", "'S1'!Y", "Y+Y$5", "$Y$5+Y" })
        { NamePackage(target, a, b, formula, y); Reject(() => LinkNameAnalysis.Read(target).Plan(a), "real defined-name Y references remain protected: " + formula); }
        foreach (string column in new[] { "A", "AB", "XFD" })
        {
            NamePackage(target, a, b, "$" + column + "$5", "<definedName name='" + column + "' localSheetId='0'>[1]Data!#REF!</definedName>");
            Check(LinkNameAnalysis.Read(target).Plan(a).Count == 3, "absolute A1 references do not use same-letter names: " + column);
        }
        foreach (string name in new[] { "Y0", "Y1048577", "XFE5" })
        {
            NamePackage(target, a, b, name, "<definedName name='" + name + "' localSheetId='0'>[1]Data!#REF!</definedName>");
            Reject(() => LinkNameAnalysis.Read(target).Plan(a), "names outside valid A1 bounds remain protected: " + name);
        }
        string filter = "<definedName name='Y'>[1]Data!#REF!</definedName><definedName name='_xlnm._FilterDatabase' localSheetId='1'>S2!$A$8:$Y$271</definedName>";
        NamePackage(target, a, b, "Y$5", y + filter);
        Check(LinkNameAnalysis.Read(target).Plan(a).Count == 4, "filter database absolute ranges do not use global or local Y names");
        var engine = JournalSession(report, new[] { target }, a, "断开链接", true);
        var app = (LinkFakeApp)engine.App; var book = new NameAwareBook { FullName = target, Owner = app.Workbooks, Sheet = app.Workbooks.Items[1].Sheet }; app.Workbooks.Items[1] = book;
        engine.Execute(null);
        Check(engine.Batch.Changes[0].Applied && book.NameDeletes == 4, "production session removes only unused names after excluding cell/range address spans");
        var after = LinkNameAnalysis.Read(target);
        Check(after.Names.Any(n => n.Name == "_xlnm._FilterDatabase" && n.Formula == "S2!$A$8:$Y$271"), "filter-name definition itself is preserved");
        Check(engine.Batch.Checkpoints.Count == 0 && book.CloseCount == 0,
            "address-name break saves without closing or leaving a protection copy");
    }
}
public partial class LinkFakeBook
{
    private IEnumerable<ExternalLinkInfo> MissingHostLinks()
    {
        return XlsxLinkPackage.ScanReportParts(FullName).Where(link => link.IsMissingPath);
    }
    private static string NativeMissingName(ExternalLinkInfo link)
    {
        return XlsxLinkPackage.AbsoluteFileTarget(link.RawTarget) ?? Uri.UnescapeDataString(link.RawTarget);
    }
    private bool MergeHostLink(string name, string replacement)
    {
        var links = XlsxLinkPackage.ScanReportParts(FullName);
        var source = links.SingleOrDefault(link =>
            link.IsMissingPath ? string.Equals(NativeMissingName(link), name, StringComparison.OrdinalIgnoreCase)
            : string.Equals(link.SourcePath, name, StringComparison.OrdinalIgnoreCase));
        var existingTarget = links.FirstOrDefault(link => link != source &&
            string.Equals(link.SourcePath ?? (link.IsMissingPath ? XlsxLinkPackage.AbsoluteFileTarget(link.RawTarget) : null), replacement, StringComparison.OrdinalIgnoreCase));
        if (source == null || existingTarget == null) return false;
        using (var stream = File.Open(FullName, FileMode.Open, FileAccess.ReadWrite))
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update))
        {
            XmlDocument wb, wbRels;
            using (var s = zip.GetEntry("xl/workbook.xml").Open()) wb = XlsxLinkPackage.Load(s);
            using (var s = zip.GetEntry("xl/_rels/workbook.xml.rels").Open()) wbRels = XlsxLinkPackage.Load(s);
            var relMap = wbRels.DocumentElement.ChildNodes.OfType<XmlElement>().ToDictionary(e => e.GetAttribute("Id"), StringComparer.Ordinal);
            var extRefsNode = wb.DocumentElement.ChildNodes.OfType<XmlElement>().Single(e => e.LocalName == "externalReferences");
            var extRefs = extRefsNode.ChildNodes.OfType<XmlElement>().Where(e => e.LocalName == "externalReference").ToList();
            int oldIdx = -1, targetIdx = -1;
            for (int i = 0; i < extRefs.Count; i++)
            {
                string rid = extRefs[i].Attributes.Cast<XmlAttribute>().Single(a => a.LocalName == "id").Value;
                string relPart = "xl/" + relMap[rid].GetAttribute("Target").TrimStart('/');
                int slash = relPart.LastIndexOf('/') + 1;
                string partRels = relPart.Substring(0, slash) + "_rels/" + relPart.Substring(slash) + ".rels";
                if (string.Equals(partRels, source.Part, StringComparison.OrdinalIgnoreCase)) oldIdx = i + 1;
                if (string.Equals(partRels, existingTarget.Part, StringComparison.OrdinalIgnoreCase)) targetIdx = i + 1;
            }
            if (oldIdx < 0 || targetIdx < 0 || oldIdx == targetIdx) return false;
            var oldRef = extRefs[oldIdx - 1];
            string oldRid = oldRef.Attributes.Cast<XmlAttribute>().Single(a => a.LocalName == "id").Value;
            string oldXmlPart = "xl/" + relMap[oldRid].GetAttribute("Target").TrimStart('/');
            extRefsNode.RemoveChild(oldRef);
            relMap[oldRid].ParentNode.RemoveChild(relMap[oldRid]);
            var e1 = zip.GetEntry(oldXmlPart); if (e1 != null) e1.Delete();
            var e2 = zip.GetEntry(source.Part); if (e2 != null) e2.Delete();
            int newTargetIdx = targetIdx > oldIdx ? targetIdx - 1 : targetIdx;
            foreach (var entry in zip.Entries.Where(e => e.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)).ToList())
            {
                string text;
                using (var reader = new StreamReader(entry.Open(), Encoding.UTF8)) text = reader.ReadToEnd();
                string updated = System.Text.RegularExpressions.Regex.Replace(text, @"\[([0-9]+)\]", m =>
                {
                    int idx = int.Parse(m.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
                    if (idx == oldIdx) return "[" + newTargetIdx + "]";
                    if (idx > oldIdx) return "[" + (idx - 1) + "]";
                    return m.Value;
                });
                if (updated != text)
                {
                    string entryName = entry.FullName; entry.Delete();
                    using (var writer = new StreamWriter(zip.CreateEntry(entryName).Open(), new UTF8Encoding(false))) writer.Write(updated);
                }
            }
            var wbEntry = zip.GetEntry("xl/workbook.xml"); wbEntry.Delete();
            using (var output = zip.CreateEntry("xl/workbook.xml").Open()) wb.Save(output);
            var relEntry = zip.GetEntry("xl/_rels/workbook.xml.rels"); relEntry.Delete();
            using (var output = zip.CreateEntry("xl/_rels/workbook.xml.rels").Open()) wbRels.Save(output);
        }
        return true;
    }
    private bool ChangeMissingHostLink(string name, string replacement)
    {
        bool missing = !File.Exists(replacement);
        var source = XlsxLinkPackage.ScanReportParts(FullName).SingleOrDefault(link =>
            link.IsMissingPath ? NativeMissingName(link) == name : missing && link.SourcePath == name);
        if (source == null) return false;
        using (var stream = File.Open(FullName, FileMode.Open, FileAccess.ReadWrite))
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update))
        {
            var entry = zip.GetEntry(source.Part);
            XmlDocument xml;
            using (var input = entry.Open()) xml = XlsxLinkPackage.Load(input);
            var relationship = xml.DocumentElement.ChildNodes.OfType<XmlElement>().Single(item => item.GetAttribute("Id") == source.Relationship);
            relationship.SetAttribute("Type", missing
                ? "http://schemas.microsoft.com/office/2006/relationships" + XlsxLinkPackage.MissingPathSuffix
                : "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath");
            relationship.SetAttribute("Target", XlsxLinkPackage.WpsFileUri(replacement));
            entry.Delete();
            using (var output = zip.CreateEntry(source.Part).Open()) xml.Save(output);
        }
        return true;
    }
}

// Native WPS model for named links: BreakLink retains a source while a name
// still points to it. XML rewriting below belongs only to the fake host.
public sealed class NameAwareBook : LinkFakeBook
{
    public byte[] Pending;
    public string NormalizeMissingTarget;
    public bool FailNameRead, FailNameSave, WrongNameIdentity, WrongNameFormula, NoNameDelete, EditOnNameRead, StripScopeQuote;
    // WPS breaks an orphaned source without marking the workbook dirty, so the host
    // still reports Saved=true and a save-on-dirty helper would skip the package.
    public bool CleanAfterBreakLink;
    public int FailNameDeleteAt, NameDeletes, ValidationDeletes;
    public new object Names { get { return new NameAwareNames { Book = this }; } }
    internal byte[] Bytes { get { return Pending ?? File.ReadAllBytes(FullName); } }
    internal static XmlDocument Doc(ZipArchive zip, string part)
    { var doc = new XmlDocument { XmlResolver = null }; using (var stream = zip.GetEntry(part).Open()) doc.Load(stream); return doc; }
    internal static void Put(ZipArchive zip, string part, XmlDocument document)
    { var old = zip.GetEntry(part); old.Delete(); using (var stream = zip.CreateEntry(part).Open()) document.Save(stream); }
    internal static string Identity(XmlElement name, XmlDocument workbook)
    {
        string scope = name.GetAttribute("localSheetId");
        var sheets = workbook.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']").Cast<XmlElement>().ToList();
        return scope.Length == 0 ? name.GetAttribute("name") : "'" + sheets[int.Parse(scope)].GetAttribute("name").Replace("'", "''") + "'!" + name.GetAttribute("name");
    }
    internal void Edit(Action<ZipArchive> action)
    {
        using (var memory = new MemoryStream())
        { byte[] bytes = Bytes; memory.Write(bytes, 0, bytes.Length); using (var zip = new ZipArchive(memory, ZipArchiveMode.Update, true)) action(zip); Pending = memory.ToArray(); }
        Saved = false;
    }
    public new void Save()
    {
        if (FailNameSave) throw new IOException("injected name Save failure");
        if (Pending != null && NormalizeMissingTarget != null)
        {
            string target = NormalizeMissingTarget;
            NormalizeMissingTarget = null;
            Edit(zip =>
            {
                foreach (string part in zip.Entries.Where(e => e.FullName.StartsWith("xl/externalLinks/_rels/", StringComparison.Ordinal))
                    .Select(e => e.FullName).ToList())
                {
                    var doc = Doc(zip, part);
                    var rel = doc.DocumentElement.ChildNodes.OfType<XmlElement>().Single();
                    if (!rel.GetAttribute("Type").EndsWith(XlsxLinkPackage.MissingPathSuffix, StringComparison.Ordinal) ||
                        XlsxLinkPackage.AbsoluteFileTarget(rel.GetAttribute("Target")) != target) continue;
                    rel.SetAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath");
                    rel.SetAttribute("Target", Path.GetFileName(target));
                    Put(zip, part, doc);
                }
            });
        }
        if (Pending != null) { File.WriteAllBytes(FullName, Pending); Pending = null; }
        base.Save();
    }
    public new void BreakLink(string source, int type)
    {
        Edit(zip =>
        {
            var workbook = Doc(zip, "xl/workbook.xml"); var rels = Doc(zip, "xl/_rels/workbook.xml.rels");
            var refs = workbook.SelectNodes("//*[local-name()='externalReference']").Cast<XmlElement>().ToList();
            int index = 0; string part = null, relPart = null, relationId = null;
            for (int i = 0; i < refs.Count; i++)
            {
                string id = refs[i].Attributes.Cast<XmlAttribute>().Single(x => x.LocalName == "id").Value;
                string relative = rels.DocumentElement.ChildNodes.OfType<XmlElement>().Single(r => r.GetAttribute("Id") == id).GetAttribute("Target");
                string full = "xl/" + relative, rp = "xl/externalLinks/_rels/" + Path.GetFileName(relative) + ".rels";
                var link = Doc(zip, rp).DocumentElement.ChildNodes.OfType<XmlElement>().Single();
                string target = link.GetAttribute("Target");
                string nativeName = link.GetAttribute("Type").EndsWith(XlsxLinkPackage.MissingPathSuffix, StringComparison.Ordinal)
                    ? XlsxLinkPackage.AbsoluteFileTarget(target) ?? Uri.UnescapeDataString(target)
                    : XlsxLinkPackage.Resolve(FullName, target);
                if (string.Equals(nativeName, source, StringComparison.OrdinalIgnoreCase)) { index = i + 1; part = full; relPart = rp; relationId = id; break; }
            }
            if (index == 0) throw new IOException("fake source missing");
            string token = "[" + index + "]";
            if (workbook.SelectNodes("//*[local-name()='definedName']").Cast<XmlElement>().Any(n => n.InnerText.Contains(token)) ||
                zip.Entries.Where(e => e.FullName.StartsWith("xl/worksheets/") && e.FullName.EndsWith(".xml"))
                    .Any(e => Doc(zip, e.FullName).SelectNodes("//*[local-name()='dataValidation']").Cast<XmlElement>().Any(rule => rule.InnerText.Contains(token)))) return;
            refs[index - 1].ParentNode.RemoveChild(refs[index - 1]);
            var relation = rels.DocumentElement.ChildNodes.OfType<XmlElement>().Single(r => r.GetAttribute("Id") == relationId); relation.ParentNode.RemoveChild(relation);
            foreach (XmlElement n in workbook.SelectNodes("//*[local-name()='definedName']")) n.InnerText = Shift(n.InnerText, index);
            Put(zip, "xl/workbook.xml", workbook); Put(zip, "xl/_rels/workbook.xml.rels", rels); zip.GetEntry(part).Delete(); zip.GetEntry(relPart).Delete();
            foreach (var entry in zip.Entries.Where(e => e.FullName.StartsWith("xl/worksheets/") && e.FullName.EndsWith(".xml")).ToArray())
            {
                var doc = Doc(zip, entry.FullName);
                foreach (XmlElement f in doc.SelectNodes("//*[local-name()='f']").Cast<XmlElement>().ToArray())
                    if (f.InnerText.Contains("[" + index + "]")) f.ParentNode.RemoveChild(f); else f.InnerText = Shift(f.InnerText, index);
                foreach (XmlElement f in doc.SelectNodes("//*[local-name()='dataValidation']/*[local-name()='formula1' or local-name()='formula2']"))
                    f.InnerText = Shift(f.InnerText, index);
                Put(zip, entry.FullName, doc);
            }
        });
        // Emulate WPS: the broken package stays in memory and the host still reports a clean book.
        if (CleanAfterBreakLink) Saved = true;
    }
    private static string Shift(string value, int removed)
    { return System.Text.RegularExpressions.Regex.Replace(value, @"\[([0-9]+)\]", m => "[" + (int.Parse(m.Groups[1].Value) > removed ? int.Parse(m.Groups[1].Value) - 1 : int.Parse(m.Groups[1].Value)) + "]"); }
}
public sealed class NameAwareValidation
{
    private const string SheetPart = "xl/worksheets/sheet1.xml";
    public NameAwareBook Book;
    public string Area;
    public int Type { get { return 3; } }
    private XmlElement Rule(XmlDocument doc)
    {
        return doc.SelectNodes("//*[local-name()='dataValidation']").Cast<XmlElement>()
            .Single(rule => rule.GetAttribute("sqref").Split(' ').Contains(Area));
    }
    public string Formula1
    {
        get { using (var memory = new MemoryStream(Book.Bytes)) using (var zip = new ZipArchive(memory, ZipArchiveMode.Read))
            return Rule(NameAwareBook.Doc(zip, SheetPart)).InnerText; }
    }
    public void Delete()
    {
        Book.ValidationDeletes++;
        Book.Edit(zip =>
        {
            var doc = NameAwareBook.Doc(zip, SheetPart);
            var rule = Rule(doc);
            var remaining = rule.GetAttribute("sqref").Split(' ').Where(area => area != Area).ToArray();
            if (remaining.Length > 0) rule.SetAttribute("sqref", string.Join(" ", remaining));
            else rule.ParentNode.RemoveChild(rule);
            NameAwareBook.Put(zip, SheetPart, doc);
        });
    }
}
public sealed class NameAwareNames
{
    public NameAwareBook Book;
    public object Item(string name) { return new NameAwareName { Book = Book, Lookup = name, Name = Book.WrongNameIdentity ? "wrong!" + name : Book.StripScopeQuote ? name.Replace("'", "") : name }; }
}
public sealed class NameAwareName
{
    public NameAwareBook Book;
    public string Name, Lookup;
    public string RefersTo
    {
        get
        {
            if (Book.FailNameRead) throw new IOException("injected name read failure");
            if (Book.EditOnNameRead) Book.Saved = false;
            using (var memory = new MemoryStream(Book.Bytes)) using (var zip = new ZipArchive(memory, ZipArchiveMode.Read))
            { var doc = NameAwareBook.Doc(zip, "xl/workbook.xml"); string value = doc.SelectNodes("//*[local-name()='definedName']").Cast<XmlElement>().Single(n => NameAwareBook.Identity(n, doc) == Lookup).InnerText; return Book.WrongNameFormula ? value + "+1" : value; }
        }
    }
    public void Delete()
    {
        if (++Book.NameDeletes == Book.FailNameDeleteAt) throw new IOException("injected name Delete failure");
        if (Book.NoNameDelete) return;
        Book.Edit(zip => { var doc = NameAwareBook.Doc(zip, "xl/workbook.xml"); var node = doc.SelectNodes("//*[local-name()='definedName']").Cast<XmlElement>().Single(n => NameAwareBook.Identity(n, doc) == Name); node.ParentNode.RemoveChild(node); NameAwareBook.Put(zip, "xl/workbook.xml", doc); });
    }
}
