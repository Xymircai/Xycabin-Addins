using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml;
using Excel_Iterate;

partial class WorkbookToolsProbe
{
    private const string CellLinkOld = "余额明细.xlsx";
    private const string CellLinkCut = "仅断开.xlsx";
    private const string CellLinkSheet = "xl/worksheets/sheet1.xml";
    private const string CellLinkRels = "xl/worksheets/_rels/sheet1.xml.rels";

    private static void CellLinkPackage(string path, bool withFormulaSource = false, string secondCell = "A2",
        bool extraInternalLink = false)
    {
        const string rs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string ss = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        Package(path, withFormulaSource ? new[] { CellLinkOld } : new string[0]);
        using (var output = File.Open(path, FileMode.Open, FileAccess.ReadWrite))
        using (var zip = new ZipArchive(output, ZipArchiveMode.Update))
        {
            zip.GetEntry("xl/workbook.xml").Delete();
            zip.GetEntry(CellLinkSheet).Delete();
            Part(zip, "xl/workbook.xml", "<workbook xmlns='" + ss + "' xmlns:r='" + rs +
                "'><sheets><sheet name='说明' sheetId='1' r:id='rId1'/>" +
                "<sheet name=\"复核'表\" sheetId='2' r:id='rId2'/></sheets></workbook>");
            Part(zip, "xl/_rels/workbook.xml.rels", "<Relationships><Relationship Id='rId1' Type='" + rs +
                "/worksheet' Target='worksheets/sheet1.xml'/><Relationship Id='rId2' Type='" + rs +
                "/worksheet' Target='worksheets/sheet2.xml'/></Relationships>");
            Part(zip, "xl/worksheets/sheet2.xml", "<worksheet xmlns='" + ss + "'><sheetData/>" +
                (extraInternalLink ? "<hyperlinks><hyperlink ref='B2' location='说明!D30'/></hyperlinks>" : "") +
                "</worksheet>");
            Part(zip, CellLinkSheet, "<worksheet xmlns='" + ss + "' xmlns:r='" + rs + "'>" +
                "<sheetData><row r='1'><c r='A1' s='2' t='inlineStr'><is><t>保留显示文字</t></is></c>" +
                "<c r='E1' s='3'><f>10+20</f><v>30</v></c>" +
                "<c r='F1'><f>HYPERLINK(\"https://example.com/formula\",\"附件\")</f></c></row></sheetData>" +
                "<hyperlinks><hyperlink ref='A1' r:id='rId1' location='Data!A1' tooltip='说明'/>" +
                "<hyperlink ref='" + secondCell + "' r:id='rId1'/><hyperlink ref='B1' r:id='rId2'/>" +
                "<hyperlink ref='C1' r:id='rId3'/><hyperlink ref='D1' location='说明!A1'/>" +
                "<hyperlink ref='E1' r:id='rId4'/></hyperlinks><extLst><ext uri='test' r:id='rId1'/></extLst></worksheet>");
            Part(zip, CellLinkRels, "<Relationships>" + string.Join("", new[] { CellLinkOld,
                "https://example.com/document.xlsx", "mailto:example@example.com", CellLinkCut }
                .Select((target, index) => "<Relationship Id='rId" + (index + 1) + "' Type='" + rs +
                    "/hyperlink' Target='" + target + "' TargetMode='External'/>")) + "</Relationships>");
        }
    }

    private static XmlDocument CellLinkXml(string file, string part)
    {
        using (var input = File.OpenRead(file))
        using (var zip = new ZipArchive(input, ZipArchiveMode.Read))
        using (var xml = zip.GetEntry(part).Open()) return XlsxLinkPackage.Load(xml);
    }

    private static void WorksheetHyperlinkChecks(string folder, string destination, string report)
    {
        string scope = Path.Combine(folder, "hl");
        Directory.CreateDirectory(scope);
        string target = Path.Combine(scope, "工作表超链接.xlsx");
        CellLinkPackage(target, withFormulaSource: true);
        var initial = CellLinkXml(target, CellLinkSheet);
        string sameSource = Path.Combine(scope, CellLinkOld);
        var session = JournalSession(report, new[] { target }, sameSource, "", false);
        session.ScanFolder = scope;
        Check(session.Scan(new[] { target }) == 4, "report lists file hyperlinks, the workbook location and the separate formula source");
        var app = (LinkFakeApp)session.App;
        var sheet = ((LinkFakeBook)app.ActiveWorkbook).Sheet;
        var cells = session.Links.Single(link => link.IsWorksheetHyperlink && link.SourceId == CellLinkOld).HyperlinkCells;
        Check(cells.SequenceEqual(new[] { "'说明'!A1", "'说明'!A2" }) && session.Operations.Text.Contains("'说明'!A2"),
            "shared worksheet hyperlink is reported with every cell");
        int internalRow = session.Links.FindIndex(link => link.SourceId == "#说明!A1") + 1;
        Check(Convert.ToString(sheet.Values[0, 1]) == "链接总览", "B header describes both internal and file hyperlinks");
        Check(internalRow > 0 && Convert.ToString(sheet.Values[internalRow, 1]).Contains("#说明!A1") &&
            Convert.ToString(sheet.Values[internalRow, 3]).Contains("#'工作表名'!A1"),
            "internal location appears in B and D explains how to enter a workbook jump");

        // Use the persisted report rows, including a formula source for the very same file.
        session = new LinkAssistantSession(app);
        var rows = session.Links;
        sheet.Values[rows.FindIndex(link => !link.IsWorksheetHyperlink) + 1, 2] = destination;
        sheet.Values[rows.FindIndex(link => link.SourceId == CellLinkOld) + 1, 2] = "备份/中文 #100%.xlsx";
        sheet.Values[rows.FindIndex(link => link.SourceId == CellLinkCut) + 1, 2] = LinkAssistantSession.BreakCommand;
        string summary = session.Execute(null);
        Check(summary.Contains("成功3条，跳过1条，失败0条"),
            "mixed formula and worksheet hyperlink edits commit together\r\n" + summary + "\r\n" + session.Operations.DiagnosticText);
        var saved = WorksheetHyperlinkPackage.Scan(target).Single(link => link.SourcePath != null);
        Check(saved.HyperlinkCells.SequenceEqual(cells) && saved.RawTarget == "备份/中文%20%23100%25.xlsx" &&
            saved.SourcePath == Path.Combine(scope, @"备份\中文 #100%.xlsx"), "relative hyperlink round-trips Unicode and reserved characters");
        Check(XlsxLinkPackage.Scan(target).Single().SourcePath == destination, "formula source uses its own replacement");
        var modified = CellLinkXml(target, CellLinkSheet);
        Check(initial.SelectSingleNode("//*[local-name()='sheetData']").OuterXml ==
            modified.SelectSingleNode("//*[local-name()='sheetData']").OuterXml, "worksheet hyperlink operations preserve text, formula, cached value and styles");
        Check(new[] { "C1", "D1" }.All(cell => initial.SelectSingleNode("//*[@ref='" + cell + "']").OuterXml ==
            modified.SelectSingleNode("//*[@ref='" + cell + "']").OuterXml) &&
            modified.SelectSingleNode("//*[@ref='E1']") == null, "web and internal anchors stay intact and selected anchor is removed");
        var replaced = (XmlElement)modified.SelectSingleNode("//*[@ref='A1']");
        var relations = CellLinkXml(target, CellLinkRels);
        Check(replaced.GetAttribute("location") == "Data!A1" && replaced.GetAttribute("tooltip") == "说明" &&
            ((XmlElement)relations.SelectSingleNode("//*[@Id='rId1']")).GetAttribute("Target") == CellLinkOld &&
            relations.SelectSingleNode("//*[@Id='rId4']") == null,
            "replacement keeps bookmark and tooltip, retains a shared object relationship and deletes the unused broken relationship");
        string brokenStatus = Convert.ToString(sheet.Values[rows.FindIndex(link => link.SourceId == CellLinkCut) + 1, 3]);
        Check(brokenStatus.Contains("已断开") && brokenStatus.Contains("#'工作表名'!A1"),
            "worksheet hyperlink outcome is written back without losing the D-column hint");

        CellLinkPackage(target);
        string hash = XlsxLinkPackage.Hash(target);
        session = JournalSession(report, new[] { target }, CellLinkOld, "", true);
        app = (LinkFakeApp)session.App;
        var openBook = app.Workbooks.Items[1];
        app.Workbooks.SupportReopen = true;
        Check(session.Scan(new[] { target }) == 3, "open workbook reports its two file hyperlinks and internal link");
        sheet = ((LinkFakeBook)app.ActiveWorkbook).Sheet;
        sheet.Values[session.Links.FindIndex(link => link.SourceId == CellLinkOld) + 1, 2] = destination;
        StopAfterSave(session, () => Check(WorksheetHyperlinkPackage.Scan(target).Any(link =>
            link.SourcePath == destination && link.RawTarget == "../" + Path.GetFileName(destination)),
            "complete path on the same drive is saved as the correct relative address before cancellation"));
        Check(XlsxLinkPackage.Hash(target) == hash && openBook.CloseCount == 1 &&
            app.Workbooks.Items.Any(book => book.FullName == target && !book.ReadOnly) &&
            session.Batch.State == "Undone", "cancel restores an open workbook and reopens it for editing");

        session = JournalSession(report, new[] { target }, CellLinkOld, "", false);
        Check(session.Scan(new[] { target }) == 3, "scan worksheet hyperlinks for stale report protection");
        sheet = ((LinkFakeBook)((LinkFakeApp)session.App).ActiveWorkbook).Sheet;
        sheet.Values[session.Links.FindIndex(link => link.SourceId == CellLinkOld) + 1, 2] = LinkAssistantSession.BreakCommand;
        CellLinkPackage(target, secondCell: "A3");
        hash = XlsxLinkPackage.Hash(target);
        Reject(() => session.Execute(null), "changing a selected hyperlink's cells after scanning invalidates the report");
        Check(XlsxLinkPackage.Hash(target) == hash, "stale hyperlink report leaves the workbook intact");

        CellLinkPackage(target);
        session = JournalSession(report, new[] { target }, CellLinkOld, "", false);
        Check(session.Scan(new[] { target }) == 3, "scan worksheet hyperlinks before converting one to a workbook location");
        sheet = ((LinkFakeBook)((LinkFakeApp)session.App).ActiveWorkbook).Sheet;
        int row = session.Links.FindIndex(link => link.SourceId == CellLinkOld) + 1;
        hash = XlsxLinkPackage.Hash(target);
        sheet.Values[row, 2] = "#'不存在的表'!A1";
        Reject(() => session.Execute(null), "missing workbook destination is rejected");
        sheet.Values[row, 2] = "#'复核''表'!XFE1";
        Reject(() => session.Execute(null), "out-of-bounds workbook destination is rejected");
        Check(XlsxLinkPackage.Hash(target) == hash, "invalid workbook destinations leave the source file intact");

        sheet.Values[row, 2] = "#'复核''表'!$B$7";
        summary = session.Execute(null);
        Check(summary.Contains("成功1条，跳过2条，失败0条"),
            "selected hyperlinks convert to a workbook location\r\n" + summary + "\r\n" + session.Operations.DiagnosticText);
        modified = CellLinkXml(target, CellLinkSheet);
        var internalAnchors = new[] { "A1", "A2" }.Select(cell =>
            (XmlElement)modified.SelectSingleNode("//*[@ref='" + cell + "']"));
        Check(internalAnchors.All(link => link.GetAttribute("location") == "'复核''表'!B7" &&
            !link.HasAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")),
            "all selected cells have the escaped sheet name, canonical cell and no external relationship ID");
        Check(modified.SelectSingleNode("//*[@ref='A1']/@tooltip").Value == "说明" &&
            modified.SelectSingleNode("//*[@ref='D1']/@location").Value == "说明!A1" &&
            WorksheetHyperlinkPackage.Scan(target).Single(link => link.SourcePath != null).SourceId == CellLinkCut,
            "existing internal anchor and remaining external hyperlink are preserved");
        Check(Convert.ToString(sheet.Values[row, 3]).Contains("已改为本簿跳转"), "status reports a workbook jump");

        Check(session.Scan(new[] { target }) == 3, "converted hyperlink remains in the report after rescanning");
        rows = session.Links;
        var converted = rows.Single(link => link.SourceId == "#'复核''表'!B7");
        Check(converted.HyperlinkCells.SequenceEqual(cells), "rescan groups the converted cells under their workbook destination");
        sheet.Values[rows.IndexOf(converted) + 1, 2] = "#'说明'!B9";
        sheet.Values[rows.FindIndex(link => link.SourceId == "#说明!A1") + 1, 2] = LinkAssistantSession.BreakCommand;
        summary = session.Execute(null);
        Check(summary.Contains("成功2条，跳过1条，失败0条"),
            "retargeting one internal hyperlink and removing another affects only those groups\r\n" + summary + "\r\n" + session.Operations.DiagnosticText);
        var retargeted = WorksheetHyperlinkPackage.Scan(target);
        Check(retargeted.Count == 2 && retargeted.Single(link => link.SourceId == "#'说明'!B9").HyperlinkCells.SequenceEqual(cells) &&
            retargeted.Any(link => link.SourceId == CellLinkCut), "retarget and break preserve the other target");

        CellLinkPackage(target, extraInternalLink: true);
        Check(session.Scan(new[] { target }) == 4, "internal hyperlink is detected on a sheet without a relationships part");
        row = session.Links.FindIndex(link => link.SourceId == "#说明!D30") + 1;
        sheet.Values[row, 2] = destination;
        summary = session.Execute(null);
        Check(summary.Contains("成功1条，跳过3条，失败0条"),
            "internal hyperlink can become a file hyperlink on a sheet with no relationships part\r\n" + summary + "\r\n" + session.Operations.DiagnosticText);
        var rels = CellLinkXml(target, "xl/worksheets/_rels/sheet2.xml.rels");
        var rewritten = CellLinkXml(target, "xl/worksheets/sheet2.xml");
        var external = WorksheetHyperlinkPackage.Scan(target).Single(link => link.SourcePath == destination);
        Check(rels.DocumentElement.NamespaceURI == "http://schemas.openxmlformats.org/package/2006/relationships" &&
            rewritten.SelectSingleNode("//*[@ref='B2']/@location") == null &&
            external.HyperlinkCells.SequenceEqual(new[] { "'复核''表'!B2" }),
            "file conversion creates the required relationship and clears the old workbook destination");
    }
}
