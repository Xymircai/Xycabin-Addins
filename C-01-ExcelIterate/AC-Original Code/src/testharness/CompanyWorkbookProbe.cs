using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Excel_Iterate;

internal static class CompanyWorkbookProbe
{
    private static int checks;
    private static void Check(bool value, string name) { checks++; if (!value) throw new Exception("FAIL: " + name); }
    private static void Reject(Action action, string name) { try { action(); } catch (InvalidOperationException) { checks++; return; } throw new Exception("FAIL reject: " + name); }

    private static void WriteWorksheetDirectory(string path, params string[] sheets)
    {
        using (var stream = File.Create(path))
        using (var package = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Create))
        using (var writer = new StreamWriter(package.CreateEntry("xl/workbook.xml").Open()))
        {
            writer.Write("<workbook xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'><sheets>");
            foreach (string name in sheets)
                writer.Write("<sheet name='" + System.Security.SecurityElement.Escape(name) + "'/>");
            writer.Write("</sheets></workbook>");
        }
    }

    private static void StructureSheetSelection(string folder)
    {
        string single = Path.Combine(folder, "单工作表架构.xlsx");
        string multiple = Path.Combine(folder, "多工作表架构.xlsx");
        WriteWorksheetDirectory(single, "股权架构");
        WriteWorksheetDirectory(multiple, "目录", "组织架构");
        const System.Reflection.BindingFlags flags = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
        using (var form = new ConsolidatedWorkbookForm())
        {
            var path = (System.Windows.Forms.TextBox)typeof(ConsolidatedWorkbookForm).GetField("structure", flags).GetValue(form);
            var sheets = (System.Windows.Forms.ComboBox)typeof(ConsolidatedWorkbookForm).GetField("sheet", flags).GetValue(form);
            var leave = typeof(System.Windows.Forms.Control).GetMethod("OnLeave", flags);
            var refresh = typeof(ConsolidatedWorkbookForm).GetMethod("RefreshStructureSheets", flags);
            path.Text = "\"" + single + "\"";
            leave.Invoke(path, new object[] { EventArgs.Empty });
            Check(sheets.Items.Count == 1 && sheets.Text == "股权架构", "sole architecture worksheet is selected by default");

            path.Text = multiple;
            Check(sheets.Items.Count == 0 && sheets.SelectedIndex == -1, "changing the workbook clears the old sheet selection");
            leave.Invoke(path, new object[] { EventArgs.Empty });
            Check(sheets.Items.Count == 2 && sheets.SelectedIndex == -1, "multiple architecture worksheets are listed without guessing");
            sheets.SelectedIndex = 1;
            refresh.Invoke(form, null);
            Check(sheets.Text == "组织架构", "preflight refresh retains the selected sheet in the same workbook");
        }
    }

    [STAThread] private static int Main()
    {
        string folder = Path.Combine(Path.GetTempPath(), "CompanyWorkbookProbe-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            BatchProgressChecks.Run(Check);
            StructureSheetSelection(folder);
            Check(ConsolidatedWorkbookForm.SequenceKey("！00-")=="0"&&ConsolidatedWorkbookForm.SequenceKey("!01-02-")=="1-2","report sequence prefix and hierarchy normalization");
            var mapping=typeof(ConsolidatedWorkbookForm).GetMethod("Areas",System.Reflection.BindingFlags.Static|System.Reflection.BindingFlags.NonPublic);
            var mapped=(MigrationArea[])mapping.Invoke(null,new object[]{"K3,L3,M3,N3",15,true});Check(mapped[0].Address=="K3:K17"&&mapped[3].Address=="N3:N17","report child row expansion");
            bool collision=false;try{mapping.Invoke(null,new object[]{"L3,L3,M3,N3",15,true});}catch(System.Reflection.TargetInvocationException e){collision=e.InnerException is InvalidOperationException;}Check(collision,"report overlapping identity destinations rejected");
            BatchPresetChecks.Run(folder, Check);
            var tree = new List<CompanyStructureTask> {
                new CompanyStructureTask{Row=3,Sequence="00-",Level="0级",FullName="总集团",FileName="00-总集团（合并）.xlsx"},
                new CompanyStructureTask{Row=4,Sequence="03-",Level="1级",FullName="甲集团",FileName="03-甲（合并）.xlsx"},
                new CompanyStructureTask{Row=5,Sequence="03-01-",Level="2级",FullName="甲本部",FileName="03-01-甲.xlsx"},
                new CompanyStructureTask{Row=6,Sequence="03-08-",Level="2级",FullName="乙集团",FileName="03-08-乙（合并）.xlsx"},
                new CompanyStructureTask{Row=7,Sequence="03-08-01-",Level="3级",FullName="乙子公司",FileName="03-08-01-乙.xlsx"},
                new CompanyStructureTask{Row=8,Sequence="030-",Level="1级",FullName="其他公司",FileName="030-其他.xlsx"}
            };
            CompanyStructureTasks.Classify(tree,false);
            Check(tree[0].Leaf&&!tree[1].Leaf&&tree[2].Leaf&&!tree[3].Leaf&&tree[4].Leaf&&tree[5].Leaf,"sequence segment hierarchy does not confuse 03 with 030");
            CompanyStructureTasks.Classify(tree,true);Check(!tree[0].Leaf,"optional level zero identifies total group");
            var parents=CompanyStructureTasks.DirectParentLinks(tree,new[]{tree[2],tree[4]});
            Check(parents.Count==2&&parents[0].Parent.Sequence=="03-"&&parents[1].Parent.Sequence=="03-08-"&&parents.All(g=>g.Children.Count==1),"selected leaves group only into direct parents without ancestor propagation");
            var top=CompanyStructureTasks.DirectParentLinks(tree,new[]{tree[5]});Check(top.Count==1&&top[0].Parent.Sequence=="00-","top-level leaf resolves to explicit zero-level total group");
            Reject(delegate{CompanyStructureTasks.DirectParentLinks(tree,new[]{tree[1]});},"non-leaf sources cannot enter leaf-only parent workflow");
            tree[2].ParentFullName="冲突父公司";Reject(delegate{CompanyStructureTasks.DirectParentLinks(tree,new[]{tree[2]});},"declared parent conflicts with sequence and blocks plan");tree[2].ParentFullName=null;
            var missingParent=new List<CompanyStructureTask>{tree[0],tree[1],new CompanyStructureTask{Row=9,Sequence="03-99-01-",Level="3级",FullName="孤立公司",FileName="孤立公司.xlsx"}};
            Reject(delegate{CompanyStructureTasks.DirectParentLinks(missingParent,new[]{missingParent[2]});},"missing direct parent never falls back to higher ancestor");
            var body=new CompanyStructureTask{Row=10,Sequence="01-",Level="1级",FullName=tree[0].FullName,ParentFullName="母公司本部",FileName="01-本部.xlsx"};
            Check(CompanyStructureTasks.DirectParentLinks(new[]{tree[0],body},new[]{body})[0].Parent.Sequence=="00-","parent-body special label resolves by explicit hierarchy rather than duplicate company names");
            Reject(delegate{CompanyStructureTasks.Classify(new[]{new CompanyStructureTask{Row=1,Sequence="03-"},new CompanyStructureTask{Row=2,Sequence="3"}},false);},"normalized duplicate sequences block");
            foreach(string text in new[]{"", "03--01", "公司03", "03/01"})Reject(delegate{CompanyStructureTasks.Key(text);},"invalid hierarchy "+text);
            Check(CompanyStructureTasks.Key("03-01-")=="3-1","hierarchy accepts trailing separator and leading zeroes");
            var files=CompanyStructureTasks.ResolveFiles(new[]{tree[4],tree[2]},folder);Check(Path.GetFileName(files[0])==tree[4].FileName&&Path.GetFileName(files[1])==tree[2].FileName,"architecture filename and selection order preserved");
            Reject(delegate{CompanyStructureTasks.ResolveFiles(new[]{tree[2],tree[2]},folder);},"duplicate architecture output blocks");
            using(var picker=new CompanyStructurePicker())
            {
                picker.SetTasks(tree);Check(picker.Selected().Count==3,"architecture picker defaults to leaves");
                picker.Tasks.Rows[1].Cells[0].Value=true;Check(picker.Selected().Count==4&&!(bool)picker.Tasks.Rows[3].Cells[0].Value,"manual parent selection does not cascade to other parent");
                var selected=picker.Selected();selected[0].FileName="changed";Check(picker.Selected()[0].FileName!="changed","architecture selection snapshots are detached");
                int changes=0;picker.Changed+=delegate{changes++;};picker.Report(5,"阻止：简称为空");Check(changes==0&&Convert.ToString(picker.Tasks.Rows[2].Cells["status"].Value).Contains("简称为空"),"status updates do not change task selection or invalidate plan");
                var configuration=picker.Configuration();configuration["structureFirst"]="8";configuration["structureShort"]="G";picker.ApplyConfiguration(configuration);Check(picker.Configuration()["structureFirst"]=="8"&&picker.Configuration()["structureShort"]=="G"&&picker.Selected().Count==0,"architecture mapping presets restore without retaining stale company data");
                picker.SimpleMode=true;configuration["structureShort"]="B";configuration["structureFull"]="D";configuration["structureLevel"]="C";configuration["structureFile"]="F";picker.ApplyConfiguration(configuration);
                var fixedColumns=picker.Configuration();Check(fixedColumns["structureShort"]=="B"&&fixedColumns["structureFull"]=="D"&&fixedColumns["structureLevel"]=="C"&&fixedColumns["structureFile"]=="E"&&fixedColumns["structureFirst"]=="2","simple architecture mode uses the five-column template before reading a workbook");
            }
            CompanyWorkbookSelectionRules.Validate("data", 3, 1, 8, 4, false, 2);
            Check(true, "data rectangle supplies row interval independent of chosen columns");
            Reject(delegate { CompanyWorkbookSelectionRules.Validate("data", 2, 1, 5, 4, false, 2); }, "data excludes header");
            Reject(delegate { CompanyWorkbookSelectionRules.Validate("data", 3, 1, 1048576, 1, false, 2); }, "whole columns refused");
            CompanyWorkbookSelectionRules.Validate("code", 3, 2, 1, 1, false, 2);
            Check(true, "field picker can replace previously entered header row");
            Reject(delegate { CompanyWorkbookSelectionRules.Validate("sourceHeader", 1, 1, 1, 2, false, 1); }, "header picker requires one cell");
            Reject(delegate { CompanyWorkbookSelectionRules.Validate("leadRow", 1, 1, 1, 1, false, 1); }, "write row below target header");
            Reject(delegate { CompanyWorkbookSelectionRules.Validate("code", 1, 1, 1, 1, DBNull.Value, 1); }, "mixed merge state refused");
            foreach (string invalid in new[] { "", " ", "A ", " A", "A.", "A/B", "A:B", "CON", "nul.txt", "COM1", "LPT²", ".." }) Reject(delegate { CompanyWorkbookRules.FileName(invalid); }, invalid);
            Check(CompanyWorkbookRules.FileName("Company（01）") == "Company（01）", "legal name");
            Check(CompanyWorkbookRules.NamingStem("Company.XLSX", 0) == "Company" && CompanyWorkbookRules.NamingStem("Company.xlsx.xlsx", 0) == "Company", "case-insensitive and repeated Excel suffixes removed");
            Check(CompanyWorkbookRules.NamingStem("Company_旧", 2) == "Company" && CompanyWorkbookRules.NamingStem("Company副本.XLS", 2) == "Company", "suffix cleanup precedes manual tail removal");
            Check(CompanyWorkbookRules.NamingStem("甲😀", 1) == "甲" && CompanyWorkbookRules.NamingStem("A.2026", 0) == "A.2026", "Unicode characters and meaningful dotted names preserved");
            Check(CompanyWorkbookRules.NamingStem("Company.xlsm", 0) == "Company.xlsm" && CompanyWorkbookRules.NamingStem("Company.xlsx.xls", 0) == "Company", "preserves other extensions and strips mixed spreadsheet suffixes");
            Reject(delegate { CompanyWorkbookRules.NamingStem("Company", 7); }, "manual trimming cannot empty a name");
            Reject(delegate { CompanyWorkbookRules.NamingStem("Company", -1); }, "negative trimming rejected");
            Reject(delegate { CompanyWorkbookRules.NamingStem(".xlsx", 0); }, "suffix-only name rejected");
            var suffixRows = new List<CompanyWorkbookRecord> { new CompanyWorkbookRecord { Row = 3, Name = "Company.xlsx", Code = "01", FullName = "Full" } };
            CompanyWorkbookRules.ValidateRecords(suffixRows, folder, ".xls");
            Check(Path.GetFileName(suffixRows[0].OutputPath) == "Company.xls" && suffixRows[0].Name == "Company.xlsx" && suffixRows[0].Code == "01", "template extension used once and source record unchanged");
            File.WriteAllText(suffixRows[0].OutputPath, "keep");
            Reject(delegate { CompanyWorkbookRules.ValidateRecords(suffixRows, folder, ".xls"); }, "normalized name cannot overwrite an existing file");
            Check(File.ReadAllText(suffixRows[0].OutputPath) == "keep", "normalized name collision preserves existing file bytes");
            File.Delete(suffixRows[0].OutputPath);
            suffixRows.Add(new CompanyWorkbookRecord { Row = 4, Name = "Company.XLS" });
            Reject(delegate { CompanyWorkbookRules.ValidateRecords(suffixRows, folder, ".xlsx"); }, "suffix cleanup collisions rejected");
            suffixRows[0].Name = "Company1"; suffixRows[1].Name = "Company2";
            Reject(delegate { CompanyWorkbookRules.ValidateRecords(suffixRows, folder, ".xlsx", 1); }, "manual trimming collisions rejected");
            var request = new CompanyWorkbookRequest { SourceSheet = "source", TargetSheet = "lead", NameField = "name", CodeField = "code", FullNameField = "full", TargetCodeField = "code", TargetNameField = "full", Output = folder, HeaderRow = 1, FirstRow = 3, LastRow = 5, TargetHeaderRow = 1, TargetRow = 8, UpdateLead = true };
            request.Validate(); request.FirstRow = 0; Reject(request.Validate, "explicit source rows"); request.FirstRow = 3;
            request.TargetRow = 0; Reject(request.Validate, "explicit lead row"); request.TargetRow = 8;
            request.LastRow = 2; Reject(request.Validate, "reversed source rows"); request.LastRow = 5;
            request.Output = Path.Combine(folder, "missing"); Reject(request.Validate, "missing output"); request.Output = folder;
            var headers = new Dictionary<string, int> { { "code", 3 }, { "full", 9 } };
            Check(CompanyWorkbookRules.Column(headers, "code") == 3, "field locates physical column");
            Reject(delegate { CompanyWorkbookRules.Column(headers, "missing"); }, "missing field");
            var rows = new List<CompanyWorkbookRecord> { new CompanyWorkbookRecord { Row = 3, Name = "CompanyA", Code = "01", FullName = "FullA" }, new CompanyWorkbookRecord { Row = 5, Name = "CompanyB", Code = "02", FullName = "FullB" }, new CompanyWorkbookRecord { Row = 8, Name = "CompanyC", Code = "03", FullName = "FullC" } };
            CompanyWorkbookRules.ValidateRecords(rows, folder, ".xls");
            Check(rows.Count == 3 && rows[2].OutputPath == Path.Combine(folder, "CompanyC.xls") && rows[1].Code == "02", "row association and extension");
            rows[1].Name = "companya"; Reject(delegate { CompanyWorkbookRules.ValidateRecords(rows, folder, ".xls"); }, "case insensitive duplicate"); rows[1].Name = "CompanyB";
            File.WriteAllText(rows[0].OutputPath, "original"); Reject(delegate { CompanyWorkbookRules.ValidateRecords(rows, folder, ".xls"); }, "existing file");
            Check(File.ReadAllText(rows[0].OutputPath) == "original", "existing bytes untouched"); File.Delete(rows[0].OutputPath);
            Directory.CreateDirectory(rows[0].OutputPath); Reject(delegate { CompanyWorkbookRules.ValidateRecords(rows, folder, ".xls"); }, "directory collision"); Directory.Delete(rows[0].OutputPath);
            rows[1].Name = ""; Reject(delegate { CompanyWorkbookRules.ValidateRecords(rows, folder, ".xls"); }, "blank name"); rows[1].Name = new string('x', 256);
            Reject(delegate { CompanyWorkbookRules.ValidateRecords(rows, folder, ".xlsx"); }, "long path");
            Reject(delegate { CompanyWorkbookRules.ValidateRecords(new List<CompanyWorkbookRecord>(), folder, ".xlsx"); }, "empty batch");
            Reject(delegate { CompanyWorkbookRules.Text(new System.Runtime.InteropServices.ErrorWrapper(1)); }, "Excel error variant");
            Check(CompanyWorkbookRules.Text("！literal") == "！literal", "literal exclamation preserved");
            request.UpdateLead = false; request.TargetRow = 0; request.TargetSheet = ""; request.Validate(); checks++;
            CompanyWorkbookHostChecks.Run(folder, Check, Reject);
            var progress = new CompanyWorkbookProgress(); progress.Reset(4);
            Check(progress.Completed == 0 && progress.Percent == 0 && progress.Timing(TimeSpan.Zero, true).Contains("首项完成后计算"), "first task has no invented speed or ETA");
            progress.Complete(true); progress.Complete(false);
            Check(progress.Completed == 2 && progress.Remaining == 2 && progress.Succeeded == 1 && progress.Failed == 1 && progress.Percent == 50, "failed tasks count as processed, not successful outputs");
            Check(progress.Timing(TimeSpan.FromSeconds(10), true).Contains("5.0 秒/项") && progress.Timing(TimeSpan.FromSeconds(10), true).Contains("预计剩余约 00:00:10"), "ETA derives from actual completed work and elapsed time");
            Check(progress.Percent == 50 && !progress.Timing(TimeSpan.FromSeconds(10), false).Contains("预计剩余"), "stopped batches retain partial progress and omit ETA");
            progress.Complete(true); progress.Complete(true);
            Check(progress.Percent == 100 && progress.Remaining == 0 && progress.Failed == 1, "completed processing preserves failure count");
            Reject(delegate { progress.Complete(true); }, "progress cannot overshoot task total");
            progress.Reset(10001); for (int i = 0; i < 10000; i++) progress.Complete(true);
            Check(progress.Percent < 100 && progress.Remaining == 1, "rounding cannot show 100 percent before final task");
            progress.Reset(3);
            Check(progress.Completed == 0 && progress.Failed == 0 && progress.Succeeded == 0 && progress.Percent == 0, "new batch clears old counts");
            progress.Complete(true);
            Check(progress.Timing(TimeSpan.FromHours(26), true).Contains("26:00:00") && progress.Timing(TimeSpan.FromMilliseconds(1), true).Contains("<0.1 秒/项"), "long and fast tasks remain readable");
            using (var form = new CompanyWorkbookForm())
            {
                Check(form.Controls.Find("companyPick_sourceHeader", true).Length == 1 && form.Controls.Find("companyPick_targetHeader", true).Length == 1 && form.Controls.Find("companyPick_data", true).Length == 1 && form.Controls.Find("companyPick_leadRow", true).Length == 1, "source, data, target and write-row selection buttons registered");
                form.ShowNamePreview(new List<CompanyWorkbookRecord> { new CompanyWorkbookRecord { Row = 3, Name = "sample", OutputPath = "sample.xlsx" } });
                form.ApplyPicked("data", new CompanyWorkbookSelection { Sheet = "source", Row = 3, LastRow = 8, Column = 2 });
                Check(form.NamePreview.Rows.Count == 0, "new selected range invalidates old name preview");
                Check(!form.Visible, "production form constructs offline");
                Check(form.Controls.Find("companyStripExcelSuffix", true).Length == 0 && form.RemoveTailCharacters.Value == 0, "safe naming defaults");
                form.ShowNamePreview(new List<CompanyWorkbookRecord> { new CompanyWorkbookRecord { Row = 3, Name = "Company.xlsx", OutputPath = Path.Combine(folder, "Company.xls") } });
                Check(form.NamePreview.Rows.Count == 1 && Equals(form.NamePreview.Rows[0].Cells["raw"].Value, "Company.xlsx") && Equals(form.NamePreview.Rows[0].Cells["file"].Value, "Company.xls"), "preview displays actual final filename alongside raw source");
                form.RemoveTailCharacters.Value = 1;
                Check(form.NamePreview.Rows.Count == 0, "changing naming rules invalidates the old preview");
                form.ResetProgress("新任务");
                Check(form.Progress.Value == 0 && form.ProgressCounts.Text.Contains("0 / 0") && !form.ProgressTiming.Text.Contains("预计剩余"), "production progress reset clears stale completion and ETA");
                var buildRequest = typeof(CompanyWorkbookForm).GetMethod("BuildRequest", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);
                form.StructureMode.Checked = true;
                var structureRequest = (CompanyWorkbookRequest)buildRequest.Invoke(form, new object[] { false });
                Check(structureRequest.UpdateLead && structureRequest.UpdateStructureFields, "architecture mode enables four-field Lead writing through the form entry point");
                form.StructureMode.Checked = false;
                Check(!((CompanyWorkbookRequest)buildRequest.Invoke(form, new object[] { false })).UpdateStructureFields,
                    "ordinary company-list mode keeps its configured Lead fields");
            }
            Console.WriteLine("PASS: " + checks + " offline validation checks; no Excel/VSTO runtime validation.");
            Directory.Delete(folder, true); return 0;
        }
        catch (Exception error) { Console.WriteLine(error); Console.WriteLine("Retained fixture: " + folder); return 1; }
    }
}
