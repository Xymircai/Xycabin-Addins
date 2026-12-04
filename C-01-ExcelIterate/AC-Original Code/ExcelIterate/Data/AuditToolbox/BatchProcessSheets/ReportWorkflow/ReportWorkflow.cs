using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Excel_Iterate
{
    internal sealed class ReportWorkflowSettings
    {
        internal BatchPreset Summary;
        internal NotesLinkConfig Notes;
    }

    // All workbook automation is dispatched through the existing host STA.
    // The only published file is the completed, closed workbook.
    internal sealed class ReportWorkflow
    {
        private readonly ConsolidatedWorkbookForm.Job job;
        private readonly ReportWorkflowSettings settings;
        private readonly string folder;
        private readonly Dictionary<string, string> existing = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly List<ConsolidatedWorkbookForm.Job> pendingSources = new List<ConsolidatedWorkbookForm.Job>();
        private readonly List<CompanyStructureTask> children;
        private readonly HashSet<string> templateFiles;

        internal ReportWorkflow(ConsolidatedWorkbookForm.Job job, ReportWorkflowSettings settings,
            string templateSnapshot, IDictionary<string, ConsolidatedWorkbookForm.Job> plannedOutputs,
            HashSet<string> templateFiles = null)
        {
            this.job = job;
            this.settings = settings;
            this.templateFiles = templateFiles ?? ReadTemplateLeadFiles(templateSnapshot, job.Sheet, job.Cleanup[3]);
            if (job.Areas.Select(area => area.Row).Distinct().Count() != 1 ||
                job.Areas.Select(area => area.Column).Distinct().Count() != 4)
                throw new InvalidOperationException("一键链接需要 Lead 四个字段在不同列、从同一行开始。");
            folder = Path.GetDirectoryName(job.Path);
            children = job.Rows.Select(row => new CompanyStructureTask
                { Sequence = row.Sequence, FileName = CompanyWorkbookRules.FileName(row.File) }).ToList();
            // Validate the exact job layout now, including newly added company rows.
            var preset = SummaryPreset(job.Path);
            var areaSettings = SummaryAreaSettings.Read(preset);
            var summaryTargets = SummaryAreaEngine.Targets(areaSettings.Template, areaSettings.Paste.Row, areaSettings.Paste.Column, children.Count);
            var notes = NotesConfig(templateSnapshot);
            var noteRange = notes.Validate();
            string targetSheet = NotesLinkRules.Resolve(DataMigrationHost.PackageSheets(templateSnapshot), notes.TargetSheet);
            if (!NotesLinkRules.ExactOrAlias(targetSheet, notes.TargetSheet))
                throw new InvalidOperationException("合并报表模板没有指定的 Notes 工作表：" + notes.TargetSheet);
            RejectOverlap(targetSheet, Enumerable.Range(0, children.Count)
                .Select(slot => NotesLinkRules.Target(noteRange, notes.FirstStart, notes.ColumnSpacing, slot)),
                summaryTargets.Concat(areaSettings.Template).Concat(LeadAreas()));

            if (children.Select(child => child.FileName).Distinct(StringComparer.OrdinalIgnoreCase).Count() != children.Count)
                throw new InvalidOperationException("直属公司使用了重复的明细文件名。");
            foreach (var child in children)
            {
                string file = Path.Combine(folder, child.FileName);
                if (string.Equals(file, job.Path, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("合并报表不能把自身作为明细来源：" + child.FileName);
                ConsolidatedWorkbookForm.Job pending;
                if (plannedOutputs.TryGetValue(file, out pending))
                {
                    NotesLinkRules.Resolve(pending.TemplateSheets, notes.SourceSheet, allowFuzzy: false);
                    pendingSources.Add(pending);
                    continue;
                }
                NotesLinkRules.RequireWorkbook(file);
                NotesLinkRules.Resolve(DataMigrationHost.PackageSheets(file), notes.SourceSheet, allowFuzzy: false);
                existing.Add(file, DataMigrationHost.Digest(file));
            }
        }

        internal static HashSet<string> ReadTemplateLeadFiles(string templateSnapshot, string sheet, MigrationArea fileArea)
        {
            var lead = MigrationSheetSnapshot.Load(templateSnapshot, sheet);
            var files = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int last = Math.Min(lead.MaxRow, fileArea.Row + fileArea.Rows - 1);
            for (int row = fileArea.Row; row <= last; row++)
            {
                string name = lead.Value(row, fileArea.Column).Trim();
                if (SummaryLinkRewriter.IsLinkFile(name) && name.IndexOfAny(Path.GetInvalidFileNameChars()) < 0)
                    files.Add(name);
            }
            return files;
        }

        private NotesLinkConfig NotesConfig(string workbook)
        {
            var config = settings.Notes.Copy();
            config.Parent = workbook;
            config.Folder = folder;
            config.LeadSheet = job.Sheet;
            config.ParentCodeCell = CellAddress.Name(2, job.Areas[0].Column);
            config.CodeColumn = CellAddress.ColumnLetters(job.Areas[0].Column);
            config.NameColumn = CellAddress.ColumnLetters(job.Areas[2].Column);
            config.FileColumn = CellAddress.ColumnLetters(job.Areas[3].Column);
            config.FirstRow = job.Areas[0].Row;
            config.LastRow = config.FirstRow + children.Count - 1;
            return config;
        }

        private BatchPreset SummaryPreset(string workbook)
        {
            var result = SummaryFileBatch.Rebind(settings.Summary, workbook, folder);
            result.Values["checkFiles"] = "True";
            SummaryAreaSettings.BindLeadRows(result, job.Sheet, job.Areas[0].Row, children.Count,
                new[] { job.Areas[1].Column }, job.Areas[3].Column, true);
            return result;
        }

        private Dictionary<string, string> RequireGeneratedSources()
        {
            var inputs = new Dictionary<string, string>(existing, StringComparer.OrdinalIgnoreCase);
            foreach (var pending in pendingSources)
            {
                if (!pending.Delivered || !File.Exists(pending.Path))
                    throw new IOException("明细尚未成功生成，请检查该公司任务：" + pending.Path);
                inputs.Add(pending.Path, DataMigrationHost.Digest(pending.Path));
            }
            return inputs;
        }

        private static void CheckInputs(Dictionary<string, string> inputs)
        {
            foreach (var input in inputs)
                if (!File.Exists(input.Key) || DataMigrationHost.Digest(input.Key) != input.Value)
                    throw new IOException("明细已变化，请重新预检：" + input.Key);
        }

        private List<NotesLinkTask> ReadNotesRoster(NotesLinkConfig config)
        {
            var rows = NotesLinkRules.ReadLead(config);
            if (rows.Count != children.Count) throw new InvalidOperationException("Notes 名单数量与生成的直属名单不一致。");
            for (int i = 0; i < rows.Count; i++)
            {
                if (CompanyStructureTasks.Key(rows[i].Code) != CompanyStructureTasks.Key(children[i].Sequence) ||
                    !string.Equals(Path.GetFileName(rows[i].File), children[i].FileName, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("Lead 第 " + rows[i].LeadRow + " 行的编码或文件名与生成任务不一致。");
            }
            return rows;
        }

        internal static void RejectOverlap(string notesSheet, IEnumerable<MigrationArea> notes,
            IEnumerable<SummaryAreaPlan> protectedAreas)
        {
            foreach (var area in notes.Where(area => area != null))
                foreach (var other in protectedAreas.Where(other => string.Equals(other.Sheet, notesSheet, StringComparison.OrdinalIgnoreCase)))
                    if (NotesLinkRules.Intersects(area, new MigrationArea
                    { Row = other.Row, Column = other.Column, Rows = other.Rows, Columns = other.Columns }))
                        throw new InvalidOperationException("Notes 写入或清理区域与报表链接区域重叠：" +
                            notesSheet + "!" + area.Address + " 与 " + SummaryAreaEngine.Address(other));
        }

        private IEnumerable<SummaryAreaPlan> LeadAreas()
        {
            return job.Cleanup.Concat(job.OwnerAreas).Select(area => new SummaryAreaPlan
            { Sheet = job.Sheet, Row = area.Row, Column = area.Column, Rows = area.Rows, Columns = area.Columns });
        }

        internal IEnumerable<string> Run(object application, Action<string> generate, Action<int, string> status,
            Action<string> log, Func<bool> cancelled, Action<double> progress = null)
        {
            // Rename at the same directory level so workbook-relative links do not move.
            string work = Path.Combine(folder, ".xy-report-" + Guid.NewGuid().ToString("N") + ".xlsx");
            string fallback = Path.Combine(folder, Path.GetFileNameWithoutExtension(work) + "-save.xlsx");
            try
            {
                if (File.Exists(job.Path) || Directory.Exists(job.Path))
                    throw new IOException("成品已存在，保留原文件：" + job.Path);
                var inputs = RequireGeneratedSources();
                CheckInputs(inputs);
                NotesLinkExecution.CheckOpenWorkbooks(application, inputs.Keys, work, false);
                status(0, "生成中");
                yield return "正在生成模板";
                if (cancelled()) throw new OperationCanceledException();
                generate(work);
                if (progress != null) progress(1.0 / 3);
                status(0, "已生成副本");
                var config = NotesConfig(work);
                var roster = ReadNotesRoster(config);
                string targetSheet = NotesLinkRules.Resolve(DataMigrationHost.PackageSheets(work), config.TargetSheet);
                var noteRange = config.Validate();
                var cleanup = NotesLinkPlanner.FindUnusedTemplate(NotesSheetFacts.Load(work, targetSheet), noteRange, config, roster);
                List<SummaryAreaPlan> guarded;
                status(1, "链接中");
                yield return "正在检查和生成合并链接";
                if (cancelled()) throw new OperationCanceledException();
                using (var owned = new HiddenWorkbookApplication(application))
                using (var references = new ComBag())
                {
                    dynamic books = references.Own(((dynamic)owned.Application).Workbooks);
                    dynamic book = references.Own(books.Open(work, 0, false));
                    if (book == null) throw new IOException("无法打开报表工作副本。");
                    HostCalculation calculation = null;
                    try
                    {
                        // Some hosts refuse to change calculation mode until a workbook is open.
                        try
                        {
                            calculation = new HostCalculation(owned.Application);
                            ((dynamic)owned.Application).CalculateBeforeSave = false;
                        }
                        catch (Exception error)
                        {
                            throw new InvalidOperationException("合并链接已打开报表副本，但无法切换后台计算模式：" + error.Message, error);
                        }
                        using (var form = new SingleSummaryForm(true))
                        {
                            var view = (SummaryAreaView)form.Controls[0];
                            view.LogSink = log;
                            using (var summary = new SummaryAreaHost(owned.Application, form, view, null, () => true))
                            {
                                summary.PrepareWorkflowFile(SummaryPreset(work), children, templateFiles);
                                guarded = summary.WorkflowProtectedAreas().Concat(LeadAreas()).ToList();
                                RejectOverlap(targetSheet, roster.Select(row => NotesLinkRules.Target(noteRange,
                                    config.FirstStart, config.ColumnSpacing, row.Slot)).Concat(new[] { cleanup }), guarded);
                                summary.StartBatchFile();
                                while (!summary.StepBatchFile())
                                {
                                    if (progress != null) progress((1 + summary.BatchWriteProgress) / 3);
                                    yield return "合并链接 " + summary.BatchProgressText;
                                    if (cancelled()) throw new OperationCanceledException();
                                }
                                summary.FinishBatchFile();
                            }
                        }
                        MigrationWindowScope.SetOwnedVisible(book, true);
                        NotesLinkExecution.SaveWithFallback(book, fallback, log);
                    }
                    finally
                    {
                        try { book.Close(false); }
                        finally { if (calculation != null) calculation.Dispose(); }
                    }
                }
                if (File.Exists(fallback)) File.Replace(fallback, work, null);
                if (progress != null) progress(2.0 / 3);
                status(1, "已写链接");
                status(2, "链接中");
                yield return "正在检查和生成 Notes 链接";
                if (cancelled()) throw new OperationCanceledException();
                var plan = NotesLinkPlanner.Build(config, ReadNotesRoster(config), log, cancelled, requireSourceConfirmation: false);
                if (plan.Tasks.Any(task => !task.Status.StartsWith("通过", StringComparison.Ordinal)))
                    throw new InvalidOperationException("Notes 预检未通过：" + string.Join("；", plan.Tasks
                        .Where(task => !task.Status.StartsWith("通过", StringComparison.Ordinal))
                        .Select(task => task.Code + " " + task.Status)));
                RejectOverlap(plan.TargetSheet, plan.Tasks.Select(task => task.Target).Concat(new[] { plan.Cleanup }), guarded);
                using (var worker = new NotesLinkExecution(application, plan, log, temporaryParent: true))
                using (var iterator = worker.Run().GetEnumerator())
                {
                    int cells = plan.Tasks.SelectMany(task => task.Blocks.Concat(task.Anchors)).Sum(area => area.Rows * area.Columns);
                    while (iterator.MoveNext())
                    {
                        if (progress != null)
                        {
                            // Reserve part of this stage for saving and verifying the workbook.
                            double pasted = 0.9 * worker.FormulaWrites / Math.Max(1, cells);
                            if (worker.Committed) pasted = 0.95;
                            progress((2 + pasted) / 3);
                        }
                        yield return iterator.Current;
                        if (cancelled()) { worker.Cancelled = true; throw new OperationCanceledException(); }
                    }
                    if (!worker.Committed) throw new IOException("Notes 副本尚未保存。");
                }
                CheckInputs(inputs);
                var links = new HashSet<string>(XlsxLinkPackage.Scan(work)
                    .Where(link => link.SourcePath != null).Select(link => link.SourcePath), StringComparer.OrdinalIgnoreCase);
                var missing = inputs.Keys.Where(file => !links.Contains(file)).ToArray();
                if (missing.Length != 0)
                    throw new IOException("保存后未找到应有的外链：" + string.Join("；", missing));
                if (links.Any(link => Path.GetFileName(link).StartsWith(".xy-report-", StringComparison.OrdinalIgnoreCase) ||
                    Path.GetFileName(link).StartsWith(".xy-notes-", StringComparison.OrdinalIgnoreCase)))
                    throw new IOException("保存后发现指向临时副本的链接，未交付。");
                if (cancelled()) throw new OperationCanceledException();
                File.Move(work, job.Path);
                job.Delivered = true;
                if (progress != null) progress(1);
                status(2, "已写链接");
                log("成品已发布，未主动更新外链或重算：" + job.Path);
            }
            finally
            {
                foreach (string path in new[] { work, fallback })
                    try { if (File.Exists(path)) File.Delete(path); }
                    catch (IOException error) { log("临时副本未清理：" + path + "；" + error.Message); }
                    catch (UnauthorizedAccessException error) { log("临时副本未清理：" + path + "；" + error.Message); }
            }
        }
    }
}
