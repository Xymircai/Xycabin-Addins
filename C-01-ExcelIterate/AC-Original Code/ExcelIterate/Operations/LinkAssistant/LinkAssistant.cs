using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Excel_Iterate
{
    internal sealed class HostLinkSource
    {
        internal string Name, Path;
    }
    // Foreground workbook calls stay on the Ribbon/WinForms STA. The background
    // STA owns its separate application and books. Report identity survives via a hidden name.
    internal sealed partial class LinkAssistantSession
    {
        internal static readonly string[] Headers = { "文档路径", "链接总览", "新链接（待填）", "处理状态" };
        internal readonly object App;
        internal readonly LinkOperationLog Operations = new LinkOperationLog();
        internal Action<string, IEnumerable<string>> StageValidation; // Offline probe seam; null always uses the real host.
        internal string ReportBookPath { get; private set; }
        internal Action<string, int, int, string> Progress;
        private void Report(string phase, int done, int count, string file)
        {
            if (Progress != null) Progress(phase, done, count, Path.GetFileName(file));
        }
        internal IntPtr WindowRoot { get; private set; }
        internal Func<IntPtr, IntPtr, uint, IntPtr> AssignReloadOwner;
        internal string ReportName, ReportAnchor;
        internal List<ExternalLinkInfo> Links = new List<ExternalLinkInfo>();
        internal LinkBatch Batch; internal string ScanFolder;
        internal bool ScanWindow;
        internal bool CanExecute { get { return ReportAnchor != null && (Batch == null || Batch.State == "Scanned"); } }
        private readonly Dictionary<string,int> diagnosticOffsets=new Dictionary<string,int>(StringComparer.OrdinalIgnoreCase);
        private int diagnosticStart;
        internal Action<string,string> DiagnosticWriter;
        private Exception reportedError;
        private string displayedOwner;
        private bool reportChanged, reportSaved, deferDiagnostics;
        // Timestamp of this assistant session. Historical temp files written
        // before it are eligible for recycling; anything written later may
        // belong to another live session and must be left alone.
        private readonly DateTime sessionStartUtc = DateTime.UtcNow;
        private LinkExecutionTiming timing;
        private LinkAssistantBackground background;
        private ConcurrentDictionary<string, bool> validatedTargets;
        internal Func<object> StageApplicationForProbe;
        private IDisposable Measure(string label) { return timing == null ? null : timing.Measure(label); }

        private Task BackgroundTask(Action action)
        {
            if (background != null) return background.Execute(action);
            var result = new TaskCompletionSource<object>();
            try { action(); result.SetResult(null); }
            catch (Exception error) { result.SetException(error); }
            return result.Task;
        }
        private void FlushDiagnostics()
        {
            if (Batch == null || deferDiagnostics || Operations.PersistenceError != null) return;
            string text=Operations.DiagnosticText;
            try {foreach(string dir in Batch.LogDirectories){string path=Batch.LogPath(dir);int offset;if(!diagnosticOffsets.TryGetValue(path,out offset))offset=diagnosticStart;if(offset>=text.Length)continue;
                if(DiagnosticWriter!=null)DiagnosticWriter(path,text.Substring(offset));else Batch.LogTo(dir,text.Substring(offset));diagnosticOffsets[path]=text.Length;}}
            catch(Exception ex){LogFailure=ex.Message;Operations.ReportPersistenceFailure(ex);}
        }
        private void Owner(string path)
        {if(!string.Equals(displayedOwner,path,StringComparison.OrdinalIgnoreCase)){Operations.Record("","工作簿：\r\n"+path);displayedOwner=path;}}
        private static string Reason(Exception error)
        {
            while(error.InnerException!=null && !(error is WpsBackgroundUnavailableException))error=error.InnerException;
            if(error is System.Runtime.InteropServices.COMException)return "宿主链接接口或保存调用失败，请检查WPS支持情况、工作簿保护及文件权限。";
            return error.Message.Split(new[]{"\r\n","\n"},StringSplitOptions.None)[0];
        }
        private void Pair(LinkChange c,bool reverse,bool success,Exception error)
        {
            Owner(c.Owner);
            if(c.Action==LinkAction.Break){Operations.Record("",(success?(reverse?"断链已还原：":"已断开："):(reverse?"断链还原失败：":"断链失败："))+c.Old+(error==null?"":"\r\n原因："+Reason(error)));return;}
            string destination = c.NewHyperlinkTarget ?? c.New;
            Operations.Record("",(success?(reverse?"已还原：":"成功："):(reverse?"还原失败：":"失败："))+(reverse?destination:c.Old)+"\r\n→ "+(reverse?c.Old:destination)+(error==null?"":"\r\n原因："+Reason(error)));
        }
        internal void ReportStopped(Exception error)
        {
            if(ReferenceEquals(reportedError,error))return;reportedError=error;
            Operations.Trace("操作异常",error.ToString());
            Operations.Record("操作停止", Reason(error) + "\r\n尚未开始本次链接处理。");
        }
        internal LinkAssistantSession(object app) : this(app, null) { }

        // Pin the originally selected book until the first paint. Do not switch
        // to a different workbook if the host focus changes while opening.
        internal LinkAssistantSession(object app, ComBag pending)
        {
            App = app;
            if (Marshal.IsComObject(app)) WindowRoot = LinkScanSelection.ActiveWindowRoot(app);
            using (var local = new ComBag())
            {
                object book = (pending ?? local).Own(((dynamic)app).ActiveWorkbook);
                if (book == null) throw new InvalidOperationException("请先打开并保存用于接收链接清单的 xlsx 工作簿。");
                ReportBookPath = Convert.ToString(((dynamic)book).FullName);
                if (pending == null) Initialize(book);
                else PendingBook = book;
            }
        }
        internal object PendingBook { get; private set; }
        internal void Initialize(object book)
        {
            PendingBook = null;
            if (!string.Equals(ReportBookPath, Convert.ToString(((dynamic)book).FullName), StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("工作簿路径已变化，请重新打开链接助手。");
            Connect.PrepareWorkbookSave(ReportBookPath);
            ReportBookPath = WorkbookSaving.Save(book, true);
            Batch=LinkBatch.Load(ReportBookPath);
            if(Batch!=null){ReportAnchor=Batch.Anchor;ReportName=Batch.ReportName;Links=Batch.Rows.Select(r=>r.Link()).ToList();ScanFolder=Batch.ScopeFolder;ScanWindow=Batch.ScopeWindow;}
            Operations.DiagnosticLineAdded+=delegate {FlushDiagnostics();};
            if (Batch != null)
            {
                LastResult = Batch.LastSummary;
                if (!string.IsNullOrEmpty(Batch.UserLog)) Operations.RestoreDisplay(Batch.UserLog);
                else if (!string.IsNullOrEmpty(LastResult)) Operations.Record("", LastResult);
                if (Batch.State == "Active")
                {
                    Operations.Record("上次处理已中断", "重新扫描前请核对工作簿和链接记录：" + Batch.Journal);
                    RecordUnresolvedCopies();
                }
            }
            Operations.Trace("打开助手", "清单接收工作簿：" + ReportBookPath);
        }
        internal string LogFailure;
        internal static object FindBook(object app, string path)
        {
            using (ComBag bag = new ComBag())
            {
                dynamic books = bag.Own(((dynamic)app).Workbooks);
                for (int i = 1; i <= Convert.ToInt32(books.Count); i++)
                {
                    object book = books.Item(i); bool keep = false;
                    try { keep = string.Equals(Path.GetFullPath((string)((dynamic)book).FullName), path, StringComparison.OrdinalIgnoreCase); if (keep) return book; }
                    finally { if (!keep) using (ComBag one = new ComBag()) one.Own(book); }
                }
            }
            return null;
        }
        private void RequireSaved(object book)
        {
            Connect.PrepareWorkbookSave(Convert.ToString(((dynamic)book).FullName));
            SaveWorkbook(book);
        }

        private void SaveWorkbook(object book)
        {
            using (Measure("保存检查及保存")) WorkbookSaving.Save(book, true);
        }
        internal int Scan(IEnumerable<string> files)
        {
            int result = 0;
            foreach (string step in ScanSteps(files, null, count => result = count)) { }
            return result;
        }

        internal IEnumerable<string> ScanSteps(IEnumerable<string> files, Func<bool> cancel, Action<int> result)
        {
            reportChanged = reportSaved = false;
            deferDiagnostics = Batch == null || Batch.State != "Scanned";
            if (deferDiagnostics) diagnosticStart = Operations.DiagnosticText.Length;
            try
            {
                using (var scan = ScanCore(files, cancel, result).GetEnumerator())
                {
                    while (true)
                    {
                        bool more;
                        try { more = scan.MoveNext(); }
                        catch (Exception ex)
                        {
                            reportedError = ex;
                            if (reportChanged) ReportAnchor = null;
                            Operations.Trace("扫描异常", ex.ToString());
                            Operations.Record("扫描中止", Reason(ex) + "\r\n" +
                                (reportSaved ? "清单已保存，链接记录未完整建立；请重新扫描。" :
                                reportChanged ? "清单已更新，但未完整保存；请重新扫描。" : "本次扫描未完成，尚未更新清单。"));
                            throw;
                        }
                        if (!more) break;
                        yield return scan.Current;
                    }
                }
            }
            finally { deferDiagnostics = false; }
        }
        private IEnumerable<string> ScanCore(IEnumerable<string> files, Func<bool> cancel, Action<int> result)
        {
            var previousBatch = Batch;
            if (previousBatch != null) previousBatch.PreserveUnresolvedRecord();
            List<ExternalLinkInfo> collected = new List<ExternalLinkInfo>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            string[] targets = files.Select(Path.GetFullPath).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            Operations.ClearDisplay();LogFailure=null;displayedOwner=null;reportedError=null;
            Operations.Record("开始扫描", (ScanWindow ? "当前窗口中的 " : "") + targets.Length + " 个工作簿。");
            if (targets.Length == 0) { Operations.Record("", "没有可扫描的工作簿。");LastResult="没有可扫描的工作簿。"; yield break; }
            using (ComBag receiver = new ComBag()) RequireSaved(receiver.Own(FindBook(App, ReportBookPath)));
            // Keep all COM workbook checks/saves on the host STA, then scan
            // packages in parallel when scanning multiple workbooks.
            int checkedBooks = 0;
            var slice = System.Diagnostics.Stopwatch.StartNew();
            foreach (string item in targets)
            {
                if (cancel != null && cancel()) throw new OperationCanceledException("已取消扫描，未改动清单。");
                Report("核对工作簿", checkedBooks++, targets.Length, item);
                if (cancel != null && slice.ElapsedMilliseconds >= 12)
                {
                    yield return "正在核对并保存已打开的工作簿…";
                    slice.Restart();
                }
                using (ComBag one = new ComBag())
                {
                    dynamic open = one.Own(FindBook(App, item));
                    if (open != null)
                    {
                        if (ScanWindow && ComFormulaHost.Boolean(open.ReadOnly, "ReadOnly") &&
                            ComFormulaHost.Boolean(open.Saved, "Saved") && File.Exists(item))
                            Operations.Trace("扫描已保存的只读工作簿", item);
                        else RequireSaved((object)open);
                    }
                }
            }
            var scannedResults = new List<ExternalLinkInfo>[targets.Length];
            var scannedErrors = new ExceptionDispatchInfo[targets.Length];
            // Only immutable file paths and package readers enter the worker.
            // The UI receives counts, then consumes results in selection order.
            int completed = 0, latest = 0, stop = 0;
            Action read = delegate
            {
                Parallel.For(0, targets.Length,
                    new ParallelOptions { MaxDegreeOfParallelism = Math.Min(4, Math.Max(1, Environment.ProcessorCount)) },
                    (i, loop) =>
                    {
                        if (System.Threading.Volatile.Read(ref stop) != 0) { loop.Stop(); return; }
                        try { scannedResults[i] = ScanReportLinks(targets[i], describe: true); }
                        catch (Exception ex) { scannedErrors[i] = ExceptionDispatchInfo.Capture(ex); }
                        System.Threading.Interlocked.Exchange(ref latest, i);
                        System.Threading.Interlocked.Increment(ref completed);
                    });
            };
            if (cancel == null) read();
            else
            {
                var task = Task.Run(read);
                while (!task.IsCompleted)
                {
                    if (cancel()) System.Threading.Interlocked.Exchange(ref stop, 1);
                    Report("扫描链接", System.Threading.Volatile.Read(ref completed), targets.Length,
                        targets[System.Threading.Volatile.Read(ref latest)]);
                    yield return stop == 0 ? "正在读取工作簿中的外部链接和超链接…" : "正在结束扫描…";
                }
                task.GetAwaiter().GetResult();
            }
            slice.Restart();
            for (int i = 0; i < targets.Length; i++)
            {
                if (cancel != null && cancel()) throw new OperationCanceledException("已取消扫描，未改动清单。");
                string item = targets[i];
                Report("整理清单", i, targets.Length, item);
                if (cancel != null && slice.ElapsedMilliseconds >= 12)
                {
                    yield return "正在按所选顺序整理扫描结果…";
                    slice.Restart();
                }
                Owner(item);
                if (scannedErrors[i] != null) scannedErrors[i].Throw();
                var found = scannedResults[i];
                int previous = collected.Count;
                foreach (ExternalLinkInfo link in found)
                    if (seen.Add(link.Key)) collected.Add(link);
                int added = collected.Count - previous;
                Operations.Record("",added==0?"未发现可替换链接。":"发现"+added+"条链接：\r\n"+string.Join("\r\n",collected.Skip(previous)
                    .Select((link, index) => (index + 1) + ". " + link.ReportTarget + (link.IsWorksheetHyperlink
                        ? "\r\n    " + string.Join("、", link.HyperlinkCells) : ""))));
            }
            if (cancel != null && cancel()) throw new OperationCanceledException("已取消扫描，未改动清单。");
            Report("保存清单", targets.Length, targets.Length, ReportBookPath);
            using (ComBag bag = new ComBag())
            {
                dynamic book = bag.Own(FindBook(App, ReportBookPath));
                if (book == null) throw new InvalidOperationException("接收清单的原工作簿已关闭，请重新打开链接助手。");
                RequireSaved((object)book);
                using (HostQuiet quiet = new HostQuiet(App))
                {
                    object sheet = null, anchor = null; bool success = false, created = false;
                    try
                    {
                        dynamic sheets=bag.Own(book.Worksheets);
                        try {sheet=bag.Own(sheets.Item("外部链接"));}catch {sheet=null;}
                        reportChanged=true;
                        if(sheet==null){sheet=WorkbookUi.NewSheet((object)book,"外部链接",bag,false);created=true;}
                        else WorkbookUi.ClearSheet(sheet);
                        // Hidden names prove ownership of historic numbered reports.
                        dynamic oldNames=bag.Own(book.Names);
                        for(int i=Convert.ToInt32(oldNames.Count);i>=1;i--)
                        {
                            dynamic old=bag.Own(oldNames.Item(i));string label=Convert.ToString(old.Name);
                            if(!label.Contains("_EI_LinkReport_"))continue;
                            try {dynamic oldRange=bag.Own(old.RefersToRange),oldSheet=bag.Own(oldRange.Worksheet);string oldTitle=Convert.ToString(oldSheet.Name);
                                if(oldTitle!="外部链接"&&System.Text.RegularExpressions.Regex.IsMatch(oldTitle,@"^外部链接[（(]\d+[）)]$"))WorkbookUi.DeleteSheet(App,(object)oldSheet);
                            }catch { /* Unowned or broken references are not deleted as sheets. */ }
                            old.Delete();
                        }
                        string token = "_EI_LinkReport_" + Guid.NewGuid().ToString("N");
                        dynamic names = bag.Own(book.Names);
                        anchor = bag.Own(names.Add(token, "=" + WorkbookUi.Quote((string)((dynamic)sheet).Name) + "!$A$1", false));
                        object[,] data = new object[collected.Count + 1, 4];
                        for (int c = 0; c < 4; c++) data[0, c] = Headers[c];
                        for (int r = 0; r < collected.Count; r++) { data[r + 1, 0] = collected[r].OwnerPath; data[r + 1, 1] = collected[r].ReportTarget; data[r + 1, 2] = ""; data[r + 1, 3] = collected[r].ReportStatus; }
                        dynamic range = bag.Own(((dynamic)sheet).Range["A1:D" + (collected.Count + 1)]); range.NumberFormat = "@"; range.Value2 = data;
                        WorkbookUi.StyleTable(sheet, 4, collected.Count + 1);
                        dynamic edits = bag.Own(((dynamic)sheet).Range["C2:C" + Math.Max(2, collected.Count + 1)]), fill = bag.Own(edits.Interior); fill.Color = 0xDCF4FF;
                        range.AutoFilter();
                        WorkbookUi.FitOutput(sheet, 1, 4, collected.Count + 1);
                        ((dynamic)sheet).Activate();
                        Links = collected; ReportName = (string)((dynamic)sheet).Name; ReportAnchor = token; success = true;
                    }
                    finally { if (!success) { if (anchor != null) ((dynamic)anchor).Delete(); if (sheet != null && created) WorkbookUi.DeleteSheet(App, sheet); } }
                }
                RequireSaved((object)book);
                reportSaved=true;
            }
            var scanned = new LinkBatch { ReportBook = ReportBookPath, Anchor = ReportAnchor, ReportName = ReportName, ScopeFolder = ScanFolder, ScopeWindow = ScanWindow,
                Owners = targets.ToList(), Rows = Links.Select(LinkRowRecord.FromLink).ToList() };
            scanned.LogDirectories = ScanFolder != null ? new List<string> { ScanFolder } : targets.Select(Path.GetDirectoryName).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (previousBatch != null && previousBatch.State == "Scanned")
            {
                scanned.Id = previousBatch.Id;
                scanned.LogDirectories = scanned.LogDirectories.Concat(previousBatch.LogDirectories).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            }
            scanned.Persist();
            Batch = scanned;
            deferDiagnostics = false;
            FlushDiagnostics();
            Operations.Trace("导出清单", ReportBookPath + "；工作表「" + ReportName + "」");
            LastResult=Links.Any(l=>l.UnavailableReason==null)?"扫描完成。在「外部链接」第三列填新路径或「断开链接」，再点击「执行替换」。工作表超链接也可填文件名、相对路径或 #'工作表名'!A1。":"扫描完成，未发现可处理链接。";
            SaveSummary();
            if (result != null) result(Links.Count);
        }
        private object ReportSheet(object book, ComBag bag)
        {
            if (ReportAnchor == null) throw new InvalidOperationException("请先扫描链接。");
            dynamic names = bag.Own(((dynamic)book).Names), name = bag.Own(names.Item(ReportAnchor)), range = bag.Own(name.RefersToRange);
            return bag.Own(range.Worksheet);
        }
        internal const string MissingStatus="链接已替换，目标文件当前缺失";
        internal const string BreakCommand="断开链接";
        internal static bool MissingTarget(string path) {
            try { if((File.GetAttributes(path)&FileAttributes.Directory)!=0)throw new IOException("新链接指向文件夹，请填写文件路径。");return false; }
            catch(FileNotFoundException){return true;}catch(DirectoryNotFoundException){return true;}
        }
        private bool ValidateReplacementTarget(string path)
        {
            if (MissingTarget(path)) return true;
            string cacheKey = null;
            var cache = validatedTargets;
            if (cache != null)
            {
                try
                {
                    var info = new FileInfo(path);
                    if (!info.Exists) return true;
                    cacheKey = Path.GetFullPath(path) + "|" + info.Length + "|" + info.LastWriteTimeUtc.Ticks;
                    if (cache.ContainsKey(cacheKey)) return false;
                }
                catch (FileNotFoundException) { return true; }
                catch (DirectoryNotFoundException) { return true; }
            }
            try { XlsxLinkPackage.Scan(path); }
            catch (FileNotFoundException) { return true; }
            catch (DirectoryNotFoundException) { return true; }
            if (cache != null && cacheKey != null) cache[cacheKey] = true;
            return false;
        }
        private static void RequireAvailableReplacementTarget(string path)
        {
            if (MissingTarget(path)) throw new IOException("目标文件于替换预检后变为缺失。请重新扫描并执行换链：" + path);
        }
        private static string ReplacementPath(string input)
        {
            string path = input.Replace('/', '\\');
            int start = path.LastIndexOf('\\') + 1;
            if (start > 0 && path.Length > start + 2 && path[start] == '[' && path[path.Length - 1] == ']')
                path = path.Substring(0, start) + path.Substring(start + 1, path.Length - start - 2);
            if (!XlsxLinkPackage.IsFullWindowsPath(path)) throw new InvalidOperationException("新链接请填写完整文件路径：" + input);
            path = Path.GetFullPath(path);
            if (!string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("新链接需要填写 xlsx 完整路径：" + input);
            return path;
        }
        private Array ReadReportTable(object sheet, ComBag bag)
        {
            int last = Links.Count + 1;
            dynamic range = bag.Own(((dynamic)sheet).Range["A1:D" + last]);
            Array values = range.Value2 as Array;
            if (values == null || values.Rank != 2 || values.GetLength(0) != last || values.GetLength(1) != Headers.Length)
                throw new InvalidOperationException("无法可靠读取链接清单。");
            int r0 = values.GetLowerBound(0), c0 = values.GetLowerBound(1);
            for (int c = 0; c < Headers.Length; c++)
            {
                string caption = Convert.ToString(values.GetValue(r0, c0 + c));
                if (caption != Headers[c] && !(c == 1 && caption == "外部链接"))
                    throw new InvalidOperationException("清单表头已变化，请重新扫描。");
            }

            // WPS can retain the old UsedRange after clearing and rewriting a sheet.
            if (last < FormulaRefRewriter.MaxRow)
            {
                dynamic extra = bag.Own(((dynamic)sheet).Range["A" + (last + 1) + ":D" + FormulaRefRewriter.MaxRow]);
                dynamic functions = bag.Own(((dynamic)App).WorksheetFunction);
                if (Convert.ToDouble(functions.CountA(extra)) > 0)
                    throw new InvalidOperationException("清单第 " + (last + 1) + " 行起的 A:D 列还有内容，请清除多余单元格或重新扫描。");
            }
            return values;
        }

        private Dictionary<string, string> ReadReportInputs(bool save)
        {
            using (var bag = new ComBag())
            {
                object book = bag.Own(FindBook(App, ReportBookPath));
                if (book == null) throw new InvalidOperationException("清单工作簿已关闭，请重新打开后再执行。");
                if (save) RequireSaved(book);
                object sheet = ReportSheet(book, bag);
                Array values = ReadReportTable(sheet, bag);
                int r0 = values.GetLowerBound(0), c0 = values.GetLowerBound(1);
                var known = new HashSet<string>(Links.Select(link => link.Key), StringComparer.OrdinalIgnoreCase);
                var inputs = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                for (int r = 1; r <= Links.Count; r++)
                {
                    string key = Convert.ToString(values.GetValue(r0 + r, c0)) + "\n" + Convert.ToString(values.GetValue(r0 + r, c0 + 1));
                    if (!known.Remove(key))
                        throw new InvalidOperationException("文档路径或外部链接已变化，或有重复行；请重新扫描。");
                    inputs.Add(key, Convert.ToString(values.GetValue(r0 + r, c0 + 2)).Trim());
                }
                return inputs;
            }
        }

        internal Dictionary<string, string> ReadMappings()
        {
            return ApplyMappings(ReadReportInputs(true), Operations.Trace, ReportMappingFailure);
        }

        private void ReportMappingFailure(LinkChange change, Exception error)
        {
            reportedError = error;
            Operations.Trace("映射预检异常", error.ToString());
            Pair(change, false, false, error);
            Operations.Record("", "预检未通过，尚未修改链接。");
        }

        private Dictionary<string, string> ApplyMappings(Dictionary<string, string> inputs,
            Action<string, string> trace, Action<LinkChange, Exception> rejected, HashSet<string> confirmedBreaks = null)
        {
            var known = Links.ToDictionary(link => link.Key, StringComparer.OrdinalIgnoreCase);
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var entry in inputs)
            {
                string input = entry.Value;
                var link = known[entry.Key];
                var source = link.ValidatedSource ?? link;
                link.NewPath = null;
                link.NewHyperlinkTarget = null;
                link.DestinationMissing = false;
                link.BreakRequested = false;
                if (confirmedBreaks != null && confirmedBreaks.Contains(entry.Key))
                {
                    link.Status = "执行前复核已断开";
                    continue;
                }
                if (input.Length == 0)
                {
                    link.Status = link.UnavailableReason ?? "未填新链接，跳过";
                    trace("跳过链接", link.Key + "；" + link.Status);
                    continue;
                }
                try
                {
                    if (link.UnavailableReason != null) throw new InvalidOperationException("不能替换非文件外部链接：" + link.RawTarget);
                    if (input == BreakCommand)
                    {
                        link.BreakRequested = true;
                        link.Status = link.IsWorksheetHyperlink ? "待断开，保留单元格内容和格式" : "待断开，将处理相关公式及未使用的名称引用";
                        trace("待断开链接", link.Key);
                        continue;
                    }
                    if (input == "请断开该链接") throw new InvalidOperationException("断链指令已改为「断开链接」，请修改清单后重试。");
                    string hyperlinkTarget = null;
                    if (link.IsWorksheetHyperlink &&
                        WorksheetHyperlinkPackage.TryWorkbookLocation(link.OwnerPath, input, out hyperlinkTarget))
                    {
                        if (string.Equals(hyperlinkTarget, source.RawTarget, StringComparison.OrdinalIgnoreCase))
                        {
                            link.Status = "链接相同，无需替换";
                            trace("路径已核对", link.Key + "；" + link.Status);
                            continue;
                        }
                        link.NewHyperlinkTarget = hyperlinkTarget;
                        link.Status = "待替换为本簿跳转";
                        result.Add(entry.Key, hyperlinkTarget);
                        trace("待替换链接", link.Key + "；新链接：" + hyperlinkTarget);
                        continue;
                    }
                    string path = link.IsWorksheetHyperlink
                        ? WorksheetHyperlinkPackage.ReplacementPath(source.HyperlinkDirectory, input, out hyperlinkTarget)
                        : ReplacementPath(input);
                    if (XlsxLinkPackage.SameFileIdentity(path, link.OwnerPath))
                        throw new InvalidOperationException("新链接不能指向目标工作簿自身。");
                    link.DestinationMissing = link.IsWorksheetHyperlink ? MissingTarget(path) : ValidateReplacementTarget(path);
                    string currentPath = source.SourcePath ?? (link.DestinationMissing ? XlsxLinkPackage.AbsoluteFileTarget(source.RawTarget) : null);
                    if (link.IsWorksheetHyperlink
                        ? string.Equals(hyperlinkTarget, source.RawTarget.Split('#')[0], StringComparison.Ordinal)
                        : string.Equals(path, currentPath, StringComparison.OrdinalIgnoreCase))
                    {
                        link.Status = link.DestinationMissing ? "链接路径已一致，目标文件当前缺失" : "链接相同，无需替换";
                        trace("路径已核对", link.Key + "；" + link.Status);
                        continue;
                    }
                    if (link.DestinationMissing) link.Status = "待替换，目标文件当前缺失";
                    link.NewPath = path;
                    link.NewHyperlinkTarget = hyperlinkTarget;
                    result.Add(entry.Key, path);
                    trace("待替换链接", link.Key + "；新链接：" + path);
                }
                catch (Exception error)
                {
                    rejected(new LinkChange { Owner = link.OwnerPath, Old = link.SourceId, New = input }, error);
                    throw;
                }
            }
            return result;
        }

        internal string Execute(Action<string> progress)
        {
            string previous = null;
            foreach (string step in Steps(() => false))
            {
                if (step == previous) System.Threading.Thread.Sleep(20);
                else if (progress != null) progress(step);
                previous = step;
            }
            return LastResult;
        }
        internal string LastResult;
        private static IEnumerable<string> HostLinkNames(object raw)
        {
            if(raw==null||raw==DBNull.Value)return Enumerable.Empty<string>();
            Array array=raw as Array;
            if(array!=null&&array.Rank!=1)throw new IOException("宿主链接来源不是一维数组，无法可靠匹配。");
            if(array==null&&!(raw is string))throw new IOException("无法识别宿主链接来源类型："+raw.GetType().FullName);
            IEnumerable<object> values=array==null?new object[]{raw}:array.Cast<object>();
            return values.Select(value => Convert.ToString(value)).Where(name => !string.IsNullOrWhiteSpace(name));
        }
        internal static List<HostLinkSource> ParseHostSources(object raw,string owner,IEnumerable<ExternalLinkInfo> package)
        {
            var parts=package.ToList();
            var known=parts.Where(l=>l.SourcePath!=null).ToList();var result=new List<HostLinkSource>();
            var missingNames = new HashSet<string>(parts.Select(MissingFileName).Where(name => name != null), StringComparer.OrdinalIgnoreCase);
            var hostNames = HostLinkNames(raw).ToList();
            var qualified = new HashSet<string>(hostNames.Select(XlsxLinkPackage.AbsoluteFileTarget).Where(p => p != null), StringComparer.OrdinalIgnoreCase);
            var knownPaths = known.Select(l => l.SourcePath).ToLookup(XlsxLinkPackage.SourceLeaf, StringComparer.OrdinalIgnoreCase);
            foreach(string name in hostNames)
            {
                string resolved=null;
                var sameName = knownPaths[name];
                if (missingNames.Contains(name) || (sameName.Any() && sameName.All(qualified.Contains)))
                {
                    // WPS may keep returning the short token after its saved
                    // relationship disappears. Fully matched paths stay distinct.
                    result.Add(new HostLinkSource { Name = name });
                    continue;
                }
                // Host names are Windows filenames, not OOXML URI references.
                // Preserve literal %20/%23 in filenames and the exact call token.
                resolved = XlsxLinkPackage.HostSource(owner, name);
                if (resolved != null && !known.Any(link => string.Equals(link.SourcePath, resolved, StringComparison.OrdinalIgnoreCase)))
                {
                    var alternatives = known.Where(link => link.AlternatePaths.Contains(resolved, StringComparer.OrdinalIgnoreCase))
                        .Select(link => link.SourcePath).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                    if (alternatives.Count > 1) throw new IOException("宿主备用路径对应多个来源：" + name);
                    if (alternatives.Count == 1) resolved = alternatives[0];
                }
                if (resolved != null && XlsxLinkPackage.AbsoluteFileTarget(name) == null)
                {
                    if(!known.Any(l=>string.Equals(l.SourcePath,resolved,StringComparison.OrdinalIgnoreCase)))
                    {
                        var exact=known.Where(l=>string.Equals(l.RawTarget,name,StringComparison.Ordinal)).Select(l=>l.SourcePath).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                        if(exact.Count>1)throw new IOException("宿主原始来源匹配不唯一："+name);
                        if(exact.Count==1)resolved=exact[0];
                        else if(name.IndexOfAny(new[]{'\\','/'})<0)
                        {
                            var leaf=sameName.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                            if(leaf.Count>1)throw new IOException("宿主仅返回文件名，来源匹配不唯一："+name);
                            if(leaf.Count==1)resolved=leaf[0];
                        }
                    }
                }
                result.Add(new HostLinkSource{Name=name,Path=resolved});
            }
            return result;
        }
        private static List<HostLinkSource> ActiveHostSources(object book, string owner, Action<string> trace,
            IEnumerable<ExternalLinkInfo> saved = null)
        {
            var package = (saved ?? XlsxLinkPackage.ScanReportParts(owner)).ToList();
            object raw=((dynamic)book).LinkSources(1);
            var host=ParseHostSources(raw,owner,package);var active=new List<HostLinkSource>();
            if(trace!=null)trace("返回类型："+(raw==null?"null":raw.GetType().FullName)+"；原始来源：\r\n"+string.Join("\r\n",host.Select(s=>s.Name)));
            foreach(string path in package.Where(l=>l.SourcePath!=null).Select(l=>l.SourcePath).Distinct(StringComparer.OrdinalIgnoreCase))
            {
                var matches=host.Where(s=>string.Equals(s.Path,path,StringComparison.OrdinalIgnoreCase)).GroupBy(s=>s.Name,StringComparer.Ordinal).Select(g=>g.First()).ToList();
                if(matches.Count!=1)throw new IOException("宿主来源与已保存工作簿无法唯一对应："+path+"；匹配 "+matches.Count+" 项。");
                active.Add(matches[0]);
            }
            // WPS 12.1 retains replaced names in its in-memory LinkSources list,
            // even after Save. Saved package relationships identify active links.
            if(trace!=null&&host.Count>active.Count)trace("宿主另返回 "+(host.Count-active.Count)+" 条待核对或历史来源；按已保存XLSX关系核对普通链接。");
            return active;
        }
        private static List<string> Sources(object book,string path)
        {return ActiveHostSources(book,path,null).Select(s=>s.Path).ToList();}
        private static string Failure(Exception error)
        {return error.GetType().Name+" (HRESULT:0x"+error.HResult.ToString("X8")+")："+error.Message;}
        private void SaveEnteredWorkbooks(Dictionary<string, string> inputs)
        {
            var targets = Links.Where(link => inputs[link.Key].Length != 0).Select(link => link.OwnerPath)
                .Distinct(StringComparer.OrdinalIgnoreCase);
            foreach (string target in targets)
            {
                if (string.Equals(target, ReportBookPath, StringComparison.OrdinalIgnoreCase)) continue;
                using (var bag = new ComBag())
                {
                    object book = bag.Own(FindBook(App, target));
                    if (book != null) RequireSaved(book);
                }
            }
        }
        private static bool SameReportSource(ExternalLinkInfo previous, ExternalLinkInfo current)
        {
            if (!string.Equals(previous.OwnerPath, current.OwnerPath, StringComparison.OrdinalIgnoreCase)) return false;
            if (previous.IsWorksheetHyperlink != current.IsWorksheetHyperlink) return false;
            if (previous.IsWorksheetHyperlink)
                return string.Equals(previous.RawTarget, current.RawTarget, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(previous.SourcePath, current.SourcePath, StringComparison.OrdinalIgnoreCase) &&
                    previous.HyperlinkCells.SequenceEqual(current.HyperlinkCells, StringComparer.Ordinal);
            if (previous.IsMissingPath == current.IsMissingPath && string.Equals(previous.SourceId, current.SourceId, StringComparison.OrdinalIgnoreCase)) return true;
            if (!previous.IsMissingPath && !current.IsMissingPath) return false;
            string previousPath = previous.SourcePath ?? XlsxLinkPackage.AbsoluteFileTarget(previous.RawTarget);
            string currentPath = current.SourcePath ?? XlsxLinkPackage.AbsoluteFileTarget(current.RawTarget);
            if (previousPath != null && currentPath != null) return string.Equals(previousPath, currentPath, StringComparison.OrdinalIgnoreCase);
            // Saving the report can turn an unqualified missing target into an
            // ordinary relative target. Only accept the same recorded filename.
            string filename = Uri.UnescapeDataString(previous.RawTarget ?? string.Empty);
            return filename.Length > 0 && filename.IndexOfAny(Path.GetInvalidFileNameChars()) < 0
                && string.Equals(filename, Uri.UnescapeDataString(current.RawTarget ?? string.Empty), StringComparison.OrdinalIgnoreCase);
        }
        private static List<ExternalLinkInfo> ScanReportLinks(string path, bool describe = false)
        {
            string owner = Path.GetFullPath(path);
            if (!string.Equals(Path.GetExtension(owner), ".xlsx", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("本轮仅支持 .xlsx 工作簿。");
            using (var stream = new FileStream(owner, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
            {
                var links = XlsxLinkPackage.ScanReport(zip, owner);
                if (describe && links.Count != 0) LinkNameAnalysis.Describe(zip, owner, links);
                links.AddRange(WorksheetHyperlinkPackage.Scan(zip, owner));
                return links;
            }
        }

        private List<ExternalLinkInfo> Rescan(Dictionary<string, string> inputs)
        {
            var alreadyAbsent = new List<ExternalLinkInfo>();
            if (Batch == null) return alreadyAbsent;
            var candidates = Batch.Candidates().Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            List<ExternalLinkInfo> fresh;
            if (candidates.Length <= 1)
            {
                fresh = candidates.SelectMany(path => ScanReportLinks(path)).ToList();
            }
            else
            {
                var perBook = new List<ExternalLinkInfo>[candidates.Length];
                var errors = new ExceptionDispatchInfo[candidates.Length];
                Parallel.For(0, candidates.Length,
                    new ParallelOptions { MaxDegreeOfParallelism = Math.Min(4, Math.Max(1, Environment.ProcessorCount)) },
                    i =>
                    {
                        try { perBook[i] = ScanReportLinks(candidates[i]); }
                        catch (Exception ex) { errors[i] = ExceptionDispatchInfo.Capture(ex); }
                    });
                for (int i = 0; i < errors.Length; i++) if (errors[i] != null) errors[i].Throw();
                fresh = perBook.SelectMany(list => list).ToList();
            }
            const string changed = "当前链接与原扫描清单不一致，暂停执行；请重新扫描。第三列输入未被覆盖。";
            var used = new HashSet<ExternalLinkInfo>();
            foreach (var link in Links)
            {
                var matches = fresh.Where(current => SameReportSource(link, current)).ToList();
                link.ValidatedSource = null;
                // Saving the report can remove an orphaned reference before execution.
                if (matches.Count == 0 && link.UnavailableReason == null && inputs[link.Key] == BreakCommand)
                {
                    alreadyAbsent.Add(link);
                    continue;
                }
                if (matches.Count != 1 || !used.Add(matches[0])) throw new InvalidOperationException(changed);
                link.ValidatedSource = matches[0];
            }
            if (used.Count != fresh.Count) throw new InvalidOperationException(changed);
            return alreadyAbsent;
        }
        private static LinkChange ToChange(ExternalLinkInfo link)
        {
            var source = link.ValidatedSource ?? link;
            bool reclassified = source.IsMissingPath != link.IsMissingPath
                || !string.Equals(source.SourceId, link.SourceId, StringComparison.OrdinalIgnoreCase);
            return new LinkChange
            {
                Owner = link.OwnerPath,
                Old = source.SourceId,
                ReportSource = reclassified ? link.SourceId : null,
                New = link.NewPath,
                DestinationMissing = link.DestinationMissing,
                IsMissingPath = source.IsMissingPath,
                HyperlinkCells = source.HyperlinkCells,
                NewHyperlinkTarget = link.NewHyperlinkTarget,
                Action = link.BreakRequested ? LinkAction.Break : LinkAction.Replace
            };
        }
        private void ClosedChange(string owner,List<LinkChange> changes,bool reverse)
        {
            string stage=null;string hash=XlsxLinkPackage.Hash(owner);
            var mapping=changes.ToDictionary(c=>reverse?c.New:c.Old,c=>reverse?c.Old:c.New,StringComparer.OrdinalIgnoreCase);
            if((File.GetAttributes(owner)&FileAttributes.ReadOnly)!=0)throw new IOException("工作簿为只读："+owner);
            try
            {
                stage=XlsxLinkPackage.Prepare(owner,mapping);
                if(StageValidation!=null)StageValidation(stage,XlsxLinkPackage.Scan(stage).Select(l=>l.SourcePath).Where(p=>p!=null));
                string prepared=XlsxLinkPackage.Hash(stage);
                if(XlsxLinkPackage.Hash(owner)!=hash)throw new IOException("验证期间目标文件已变化，未提交："+owner);
                foreach(var c in changes){c.Intent=true;c.IntentReverse=reverse;}Batch.Persist();
                File.Replace(stage,owner,null);stage=null;
                if(XlsxLinkPackage.Hash(owner)!=prepared)throw new IOException("已提交，但提交后摘要核对失败。");
                foreach(var c in changes){c.EverApplied=true;c.Applied=!reverse;c.Intent=false;}Batch.Persist();
            }
            finally {if(stage!=null&&File.Exists(stage))File.Delete(stage);}
        }
        private void ReconcileIntent(string owner)
        {
            var pending=Batch.Changes.Where(c=>c.Owner==owner&&c.Intent).ToList();if(pending.Count==0)return;
            List<string> sources;
            using(var bag=new ComBag()){object book=bag.Own(FindBook(App,owner));if(book!=null)RequireSaved(book);sources=book==null?XlsxLinkPackage.Scan(owner).Where(l=>l.SourcePath!=null).Select(l=>l.SourcePath).Distinct(StringComparer.OrdinalIgnoreCase).ToList():Sources(book,owner);}
            Func<bool,HashSet<string>> expected=completed=>new HashSet<string>(Batch.Rows.Where(r=>r.Owner==owner&&r.Source!=null&&r.HyperlinkCells==null).Select(r=>{
                var c=Batch.Changes.FirstOrDefault(x=>x.Owner==owner&&string.Equals(x.Old,r.Source,StringComparison.OrdinalIgnoreCase));
                bool applied=c!=null&&(c.Intent?(completed?!c.IntentReverse:c.IntentReverse):c.Applied);return applied?c.New:r.Source;
            }),StringComparer.OrdinalIgnoreCase);
            bool done=expected(true).SetEquals(sources),untouched=expected(false).SetEquals(sources);
            if(done==untouched)throw new IOException("链接中断状态不明确，已保留链接记录："+owner);
            foreach(var c in pending){c.Applied=done?!c.IntentReverse:c.IntentReverse;c.EverApplied|=c.Applied||c.IntentReverse;c.Intent=false;}
            Batch.Persist();
        }
        private sealed class ProcessingResult
        {
            internal readonly HashSet<LinkChange> Failures = new HashSet<LinkChange>();
            internal int Success;
            internal bool Cancelled;
            internal Exception Error;
        }

        internal IEnumerable<string> Steps(Func<bool> cancelled)
        {
            if (!CanExecute) throw new InvalidOperationException("请先扫描链接。");
            var execution = new LinkExecutionTiming();
            timing = execution;
            validatedTargets = new ConcurrentDictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            if (Marshal.IsComObject(App)) background = new LinkAssistantBackground();
            try
            {
                foreach (string step in ExecuteSteps(cancelled)) yield return step;
                if (background != null)
                {
                    background.Dispose();
                    while (!background.Stopped.IsCompleted) yield return "正在结束后台表格处理…";
                    if (background.Stopped.IsFaulted)
                        Operations.Trace("结束后台表格进程失败", background.Stopped.Exception.GetBaseException().ToString());
                }
            }
            finally
            {
                if (background != null) background.Dispose();
                background = null;
                validatedTargets = null;
                preReplaceSnapshots.Clear();
                timing = null;
                Operations.Trace("耗时", execution.Summary());
            }
        }

        private IEnumerable<string> ExecuteSteps(Func<bool> cancelled)
        {
            displayedOwner = null;
            reportedError = null;
            List<ExternalLinkInfo> alreadyAbsent = null;
            using (Measure("清单复核"))
            {
                Dictionary<string, string> inputs;
                try
                {
                    inputs = ReadReportInputs(true);
                    SaveEnteredWorkbooks(inputs);
                }
                catch (Exception error) { ReportStopped(error); throw; }
                var messages = new List<string>();
                LinkChange rejected = null;
                Task refresh = BackgroundTask(() =>
                {
                    alreadyAbsent = Rescan(inputs);
                    var confirmed = new HashSet<string>(alreadyAbsent.Select(link => link.Key), StringComparer.OrdinalIgnoreCase);
                    ApplyMappings(inputs, (kind, detail) => messages.Add(kind + "：" + detail),
                        (change, error) => rejected = change, confirmed);
                });
                while (!refresh.IsCompleted) yield return "正在后台复核外部链接…";
                if (messages.Count != 0) Operations.Trace("清单映射", string.Join("\r\n", messages));
                if (cancelled())
                {
                    LastResult = "已取消，未修改链接。";
                    yield break;
                }
                try
                {
                    refresh.GetAwaiter().GetResult();
                    if (background != null && ReadReportInputs(false).Any(entry => inputs[entry.Key] != entry.Value))
                        throw new InvalidOperationException("复核期间链接指令已变化，请核对清单后重新执行。");
                }
                catch (Exception error)
                {
                    if (rejected == null) ReportStopped(error);
                    else ReportMappingFailure(rejected, error);
                    throw;
                }
            }

            if (Batch == null) // Offline seam; production scans always have a persisted identity.
                Batch = new LinkBatch { ReportBook = ReportBookPath, Anchor = ReportAnchor, ReportName = ReportName,
                    Owners = Links.Select(l => l.OwnerPath).Distinct(StringComparer.OrdinalIgnoreCase).ToList(),
                    Rows = Links.Select(LinkRowRecord.FromLink).ToList(), LogDirectories = new List<string> { Path.GetDirectoryName(ReportBookPath) } };
            var scannedLinks = Links.ToDictionary(link => link.Key, StringComparer.OrdinalIgnoreCase);
            foreach (var row in Batch.Rows)
            {
                ExternalLinkInfo link;
                if (scannedLinks.TryGetValue(row.Link().Key, out link)) row.Status = link.Status;
            }
            Batch.Changes = Links.Where(l => l.NewPath != null || l.NewHyperlinkTarget != null || l.BreakRequested).Select(ToChange).ToList();
            Batch.Skipped = Links.Count - Batch.Changes.Count - alreadyAbsent.Count;
            Batch.State = "Active";
            try { Batch.Persist(); }
            catch { Batch.State = "Scanned"; Batch.Changes.Clear(); throw; }
            FlushDiagnostics();
            // Only the newest generation of recovery evidence may survive.
            // Historical residue is recycled before this batch creates its own
            // pre-replacement copies; the current Active files are excluded.
            PurgePreviousGeneration();
            CreatePreReplaceSnapshots();
            bool includesBreak = alreadyAbsent.Count != 0 || Batch.Changes.Any(c => c.Action == LinkAction.Break);
            Operations.Record(includesBreak ? "开始链接处理" : "开始替换", (Batch.Changes.Count + alreadyAbsent.Count) + "条链接。");
            foreach (var link in alreadyAbsent)
                Operations.Record("执行前复核已断开", link.OwnerPath + "\r\n" + link.SourceId);

            var forward = new ProcessingResult();
            foreach (string step in RunChanges(false, cancelled, forward)) yield return step;
            bool rollback = forward.Cancelled || forward.Failures.Count > 0 || forward.Error != null;
            if (rollback)
            {
                if (forward.Error != null)
                {
                    Operations.Trace("操作异常", forward.Error.ToString());
                    Operations.Record("链接处理异常", Reason(forward.Error));
                }
                Operations.Record("", forward.Cancelled ? "已停止后续处理，正在尝试回退本批改动。" : "链接处理失败，正在尝试回退本批改动。");
                var reverse = new ProcessingResult();
                foreach (string step in RunChanges(true, () => false, reverse)) yield return step;
                if (reverse.Error != null)
                {
                    Operations.Trace("回退异常", reverse.Error.ToString());
                    Operations.Record("自动回退中止", Reason(reverse.Error));
                }
                int remaining = PendingChanges();
                Batch.State = remaining > 0 ? "UndoFailed" : "Undone";
                int unprocessed = Batch.Changes.Count - forward.Success - forward.Failures.Count;
                LastResult = "链接处理停止：仍有" + remaining + "条改动或待核对步骤，跳过" + Batch.Skipped +
                    "条，失败" + forward.Failures.Count + "条，未执行" + unprocessed + "条。\r\n" +
                    (remaining > 0 ? "自动回退未完成，请按操作日志核对实际结果。" : "本批链接已恢复原状。");
            }
            else
            {
                Batch.State = "Completed";
                LastResult = (includesBreak ? "链接处理完成（替换/断开）：成功" : "替换完成：成功") + (forward.Success + alreadyAbsent.Count) +
                    "条，跳过" + Batch.Skipped + "条，失败0条。\r\n" +
                    (forward.Success + alreadyAbsent.Count > 0 ? "结果已自动保存。可扫描下一批。" : "没有修改链接。可扫描下一批。");
                int missing = Batch.Changes.Count(c => c.Applied && c.DestinationMissing);
                if (missing > 0) LastResult += "\r\n已替换的链接中，目标文件当前缺失" + missing + "条。";
            }

            Report(rollback ? "核对回退结果" : "保存处理结果", 0, 0, ReportBookPath);
            RefreshStatuses(rollback);
            try { using (Measure("清单回写")) UpdateReport(rollback); }
            catch (Exception ex)
            {
                Operations.Trace("清单回写异常", ex.ToString());
                Operations.Record("清单状态未完整保存", Reason(ex) + "\r\n链接处理结果以本日志为准。");
            }
            ClearTemporaryProtection(rollback);
            SaveSummary();
            // A clean batch (Completed, or Undone after a successful automatic
            // rollback) has no recovery need: every managed temp file is
            // recycled. UndoFailed keeps exactly one generation of evidence
            // and lets the user export a readable .xlsx copy.
            bool resolved = (Batch.State == "Completed" || Batch.State == "Undone")
                && reportedError == null
                && LogFailure == null
                && Operations.PersistenceError == null;
            if (Batch.State == "UndoFailed") ExportRecoveryCopy();
            CleanupTemporaryFiles(resolved ? LinkCleanupOutcome.Full : LinkCleanupOutcome.KeepRecoveryCopies, Operations);
        }

        private IEnumerable<string> RunChanges(bool rollback, Func<bool> cancelled, ProcessingResult outcome)
        {
            using (var steps = ChangeWorkbooks(rollback, cancelled, outcome).GetEnumerator())
            {
                while (true)
                {
                    bool more;
                    try { more = steps.MoveNext(); }
                    catch (Exception error) { outcome.Error = error; more = false; }
                    if (!more) yield break;
                    yield return steps.Current;
                }
            }
        }

        private bool HasMergingOwnerReplacements(string owner, List<LinkChange> ownerChanges)
        {
            var replaces = ownerChanges.Where(c => c.Action == LinkAction.Replace && !c.IsWorksheetHyperlink).ToList();
            if (replaces.Count == 0) return false;
            var comparer = XlsxLinkPackage.CanonicalPathComparer.Instance;
            if (replaces.Select(c => c.New).Distinct(comparer).Count() != replaces.Count) return true;
            var replaceOldKeys = new HashSet<string>(replaces.Select(c => c.Old), comparer);
            var ownerLinks = Links.Where(l => !l.IsWorksheetHyperlink &&
                string.Equals(l.OwnerPath, owner, StringComparison.OrdinalIgnoreCase)).ToList();
            IEnumerable<ExternalLinkInfo> savedParts = ownerLinks.Count > 0 && ownerLinks.All(l => l.ValidatedSource != null)
                ? ownerLinks.Select(l => l.ValidatedSource)
                : null;
            if (savedParts == null)
            {
                try { savedParts = XlsxLinkPackage.ScanReportParts(owner); }
                catch { return false; }
            }
            var untouchedSaved = new HashSet<string>(savedParts
                .Where(l => l.UnavailableReason == null && !replaceOldKeys.Contains(l.SourceId))
                .Select(SavedSourceIdentity), comparer);
            return replaces.Any(c => untouchedSaved.Contains(c.New));
        }

        private IEnumerable<string> ChangeWorkbooks(bool undo, Func<bool> cancelled, ProcessingResult outcome)
        {
            var failures = outcome.Failures;
            bool abort = false;
            var owners = Batch.Changes.Select(c => c.Owner).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            int ownerIndex = 0;
            foreach (string owner in owners)
            {
                if(!undo&&cancelled()){abort=true;break;}
                Report(undo ? "回退工作簿" : "处理工作簿", ownerIndex++, owners.Length, owner);
                var ownerChanges = Batch.Changes.Where(c => c.Owner == owner).ToList();
                if (!undo)
                {
                    var replacements = ownerChanges.Where(c => c.Action == LinkAction.Replace && !c.TargetsWorkbookLocation).ToArray();
                    if (replacements.Length != 0)
                    {
                        Task check = BackgroundTask(() =>
                        {
                            foreach (var replacement in replacements) replacement.DestinationMissing = MissingTarget(replacement.New);
                        });
                        while (!check.IsCompleted) yield return "正在后台核对目标路径：" + Path.GetFileName(owner);
                        if (cancelled()) { abort = true; break; }
                        if (check.IsFaulted)
                        {
                            Exception preflightError = check.Exception.GetBaseException();
                            foreach (var change in ownerChanges)
                            {
                                change.FailureReason = Reason(preflightError);
                                failures.Add(change);
                                Pair(change, false, false, preflightError);
                            }
                            continue;
                        }
                    }
                }
                if (Batch.ScopeFolder != null || Checkpoint(owner) != null || ownerChanges.Any(c => c.Action == LinkAction.Break || c.IsMissingPath ||
                    c.IsWorksheetHyperlink || c.ReportSource != null || c.DestinationMissing || XlsxLinkPackage.HasSheetRange(c.Old)) ||
                    (!undo && HasMergingOwnerReplacements(owner, ownerChanges)))
                {
                    var checkpointResult = new CheckpointOutcome();
                    foreach (string step in CheckpointSteps(owner, undo, cancelled, checkpointResult)) yield return step;
                    outcome.Success += checkpointResult.Success;
                    abort |= checkpointResult.Cancelled;
                    if (checkpointResult.Error != null)
                    {
                        var affected = ownerChanges.Where(c => undo ? c.Applied || c.Intent :
                            checkpointResult.FailedChange == null ? !c.Applied || c.Intent : c == checkpointResult.FailedChange).ToList();
                        if (affected.Count == 0) Operations.Record("整簿处理待核对", owner + "\r\n原因：" + Reason(checkpointResult.Error));
                        foreach (var change in affected)
                        {
                            failures.Add(change);
                            if (!undo) change.FailureReason = Reason(checkpointResult.Error);
                            Pair(change, undo, false, checkpointResult.Error);
                        }
                    }
                    if (!undo && checkpointResult.Success > 0)
                    {
                        yield return "已保存工作簿：" + Path.GetFileName(owner);
                        abort |= cancelled();
                    }
                    if (abort) break;
                    continue;
                }
                Exception error=null;List<LinkChange> ordered=null;
                try
                {
                    ReconcileIntent(owner);
                    var changes=Batch.Changes.Where(c=>c.Owner==owner&&(undo?c.Applied:!c.Applied)).ToList();
                    if(changes.Count==0)continue;
                    using(var bag=new ComBag())
                    {object book=bag.Own(FindBook(App,owner));if(book!=null)RequireSaved(book);
                        var actual=book==null?XlsxLinkPackage.Scan(owner).Where(l=>l.SourcePath!=null).Select(l=>l.SourcePath).Distinct(StringComparer.OrdinalIgnoreCase).ToList():Sources(book,owner);
                        foreach(var c in changes)if(!actual.Contains(undo?c.New:c.Old,StringComparer.OrdinalIgnoreCase))throw new IOException("链接来源已变化，暂停该工作簿："+owner);
                        ordered=LinkBatch.Order(changes,actual,undo);
                    }
                }catch(Exception ex){error=ex;}
                if(error!=null){Operations.Trace("工作簿预检异常",owner+"；"+error);foreach(var c in Batch.Changes.Where(c=>c.Owner==owner&&(undo?c.Applied||c.Intent:!c.Applied))){failures.Add(c);if(!undo)c.FailureReason=Reason(error);Pair(c,undo,false,error);}Operations.Record("",undo?"该工作簿未还原，恢复记录已保留。":"该工作簿预检未通过，尚未修改链接。");continue;}
                yield return (undo?"还原：":"替换：")+Path.GetFileName(owner);
                bool live;
                using(var bag=new ComBag())live=bag.Own(FindBook(App,owner))!=null;
                if(live)
                {
                    foreach(var c in ordered)
                    {
                        if(!undo&&cancelled()){abort=true;break;}
                        try
                        {
                            using(var bag=new ComBag())
                            {
                                object book=bag.Own(FindBook(App,owner));if(book==null)throw new IOException("目标工作簿已关闭；本步骤停止。");
                                if (!undo) RequireAvailableReplacementTarget(c.New);
                                RequireSaved(book);var sourceNames=ActiveHostSources(book,owner,s=>Operations.Trace("宿主来源",s));var before=sourceNames.Select(s=>s.Path).ToList();string from=undo?c.New:c.Old,to=undo?c.Old:c.New;
                                if(!before.Contains(from,StringComparer.OrdinalIgnoreCase)||before.Contains(to,XlsxLinkPackage.CanonicalPathComparer.Instance))throw new IOException("执行期间链接来源发生变化，暂停处理。");
                                c.Intent=true;c.IntentReverse=undo;Batch.Persist();
                                string rawName=sourceNames.Single(s=>string.Equals(s.Path,from,StringComparison.OrdinalIgnoreCase)).Name;
                                Operations.Trace("调用ChangeLink","Name="+rawName+"；NewName="+to+"；Type=1");
                                using (var quiet = new HostQuiet(App))
                                using (Measure("调用宿主")) ((dynamic)book).ChangeLink(rawName, to, 1);
                                // Intent survives Save failure. Do not treat WPS's stale
                                // cached old names as an unsuccessful replacement.
                                SaveWorkbook(book);
                                var expected=new HashSet<string>(before.Select(p=>string.Equals(p,from,StringComparison.OrdinalIgnoreCase)?to:p),StringComparer.OrdinalIgnoreCase);
                                using (Measure("结果核验"))
                                    if (!expected.SetEquals(ActiveHostSources(book, owner, s => Operations.Trace("保存后核对", s)).Select(s => s.Path)))
                                        throw new IOException("保存后实际链接核对失败；保留恢复记录。");
                                c.EverApplied=true;c.Applied=!undo;c.Intent=false;Batch.Persist();
                            }
                            outcome.Success++;Pair(c,undo,true,null);
                        }catch(Exception ex){error=ex;failures.Add(c);if(!undo)c.FailureReason=Reason(ex);Operations.Trace("链接处理异常",owner+"；"+Failure(ex)+"\r\n"+ex);Pair(c,undo,false,ex);break;}
                        yield return (undo?"已还原：":"已替换：")+Path.GetFileName(owner);
                    }
                }
                else
                {
                    // Closed package work stays off the host STA; the iterator
                    // yields while it runs so the UI can accept cancellation.
                    Exception workerError=null;var done=new System.Threading.ManualResetEvent(false);
                    var worker=new System.Threading.Thread(delegate(){try{if(ordered.Count>0)ClosedChange(owner,ordered,undo);}catch(Exception ex){workerError=ex;}finally{done.Set();}});
                    worker.SetApartmentState(System.Threading.ApartmentState.STA);worker.IsBackground=true;
                    using (Measure("文件换链"))
                    {
                        worker.Start();
                        while (!done.WaitOne(0)) yield return (undo ? "正在还原文件：" : "正在核对文件：") + Path.GetFileName(owner);
                    }
                    done.Dispose();error=workerError;
                    if(error==null){foreach(var c in ordered){outcome.Success++;Pair(c,undo,true,null);}}
                    else {Operations.Trace("文件处理异常",owner+"；"+error);foreach(var c in ordered){failures.Add(c);if(!undo)c.FailureReason=Reason(error);Pair(c,undo,false,error);}}
                }
                if(!undo&&cancelled())abort=true;
                if(abort)break;
            }
            outcome.Cancelled = abort;
        }

        private void ClearTemporaryProtection(bool rollback)
        {
            foreach (var checkpoint in Batch.Checkpoints.ToArray())
            {
                if (rollback && (checkpoint.NeedsRestore ||
                    Batch.Changes.Any(c => c.Owner == checkpoint.Owner && (c.Applied || c.Intent))))
                    continue;
                // Physical deletion is owned by CleanupTemporaryFiles (recycle
                // bin). Here we only release checkpoint state; the .xlsx copy
                // survives until the whole batch is proven resolved.
                try { Batch.ReleaseCheckpoint(checkpoint); }
                catch (Exception ex)
                {
                    Operations.Trace("临时副本核对异常", ex.ToString());
                    Operations.Record("临时保护副本未核对，已保留", checkpoint.Backup + "\r\n" + Reason(ex));
                }
            }
            if (rollback && Batch.State == "UndoFailed")
            {
                Operations.Record("保留待核对记录", Batch.Journal);
                RecordUnresolvedCopies();
            }
        }

        private void RecordUnresolvedCopies()
        {
            foreach (var checkpoint in Batch.Checkpoints.Where(c => c.NeedsRestore))
            {
                if (File.Exists(checkpoint.Backup))
                    Operations.Record("保留待核对副本", checkpoint.Owner + "\r\n" + checkpoint.Backup);
                else
                    Operations.Record("待核对工作簿", checkpoint.Owner);
            }
        }

        private void RefreshStatuses(bool rollback)
        {
            foreach (var link in Links)
            {
                var change = Batch.Changes.FirstOrDefault(c => string.Equals(c.Owner, link.OwnerPath, StringComparison.OrdinalIgnoreCase) &&
                    c.IsWorksheetHyperlink == link.IsWorksheetHyperlink &&
                    string.Equals(c.ReportSourceId, link.SourceId, StringComparison.OrdinalIgnoreCase));
                if (change == null) continue;

                if (change.Intent) link.Status = "处理结果待核对，请查看操作日志";
                else if (change.Applied)
                {
                    link.Status = change.Action == LinkAction.Break ? "链接已断开，结果已保存" :
                        change.TargetsWorkbookLocation ? "已改为本簿跳转，结果已保存" :
                        change.DestinationMissing ? MissingStatus : "链接已替换，结果已保存";
                    if (rollback) link.Status += "；自动回退未完成";
                }
                else if (rollback && change.EverApplied) link.Status = "本批处理已回退";
                else link.Status = change.FailureReason == null ? "未执行" : "未执行；失败：" + change.FailureReason;

                var row = Batch.Rows.FirstOrDefault(r => string.Equals(r.Link().Key, link.Key, StringComparison.OrdinalIgnoreCase));
                if (row != null) row.Status = link.Status;
            }
        }

        private void SaveSummary()
        {
            Operations.Record("", LastResult);
            Batch.LastSummary = LastResult;
            Batch.UserLog = Operations.Text;
            try { Batch.Persist(); }
            catch (Exception ex)
            {
                Operations.Trace("链接记录保存异常", ex.ToString());
                Operations.Record("链接记录未完整保存", Reason(ex) + "\r\n请复制窗口日志。");
                LogFailure = ex.Message;
            }
        }
        private void UpdateReport(bool rollback)
        {
            using (ComBag bag = new ComBag())
            {
                dynamic book = bag.Own(FindBook(App, ReportBookPath)); if (book == null) throw new InvalidOperationException("清单工作簿没有打开。");
                var checkpoint=Checkpoint(ReportBookPath);
                if (rollback && ((checkpoint != null && checkpoint.NeedsRestore) ||
                    Batch.Changes.Any(c => c.Owner == ReportBookPath && c.Intent)))
                    throw new IOException("清单工作簿的回退结果待核对，请查看操作日志。");
                if (rollback && !ComFormulaHost.Boolean(book.Saved, "Saved"))
                    throw new IOException("清单工作簿保留了未保存的编辑，结果见操作日志。");
                if (checkpoint != null && !checkpoint.Restored) GuardCheckpoint(checkpoint, (object)book);
                else RequireSaved((object)book);
                dynamic sheet = ReportSheet((object)book, bag);
                Array values = ReadReportTable((object)sheet, bag);
                var known = Links.ToDictionary(l => l.Key, StringComparer.OrdinalIgnoreCase); int r0 = values.GetLowerBound(0), c0 = values.GetLowerBound(1);
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var statuses = new object[Links.Count, 1];
                for (int i = 1; i <= Links.Count; i++)
                {
                    string key = Convert.ToString(values.GetValue(r0 + i, c0)) + "\n" + Convert.ToString(values.GetValue(r0 + i, c0 + 1));
                    ExternalLinkInfo link;
                    if (!seen.Add(key) || !known.TryGetValue(key, out link))
                        throw new InvalidOperationException("处理期间清单行身份变化，实际结果见日志。");
                    statuses[i - 1, 0] = link.ReportStatus;
                }
                if (checkpoint != null && !checkpoint.Restored) { checkpoint.Uncertain = true; Batch.Persist(); }
                if (Links.Count > 0)
                {
                    dynamic statusRange = bag.Own(sheet.Range["D2:D" + (Links.Count + 1)]);
                    statusRange.Value2 = statuses;
                }
                WorkbookUi.FitOutput((object)sheet, 4, 1, Links.Count + 1);
                SaveWorkbook((object)book);
                if(checkpoint!=null&&!checkpoint.Restored){checkpoint.LastHash=XlsxLinkPackage.Hash(ReportBookPath);checkpoint.Uncertain=false;Batch.Persist();}
            }
        }
    }

    internal sealed class LinkAssistantForm : Form
    {
        internal readonly RadioButton Current=new UiRadioOption {Text="当前工作簿",Checked=true,AutoSize=true},
            CurrentWindow=new UiRadioOption {Text=LinkScanSelection.CurrentWindowCaption,AutoSize=true},
            Other=new UiRadioOption {Text="自选其他工作簿",AutoSize=true},Folder=new UiRadioOption {Text="自选其他文件夹",AutoSize=true},
            PathList=new UiRadioOption {Text="单元格路径清单",AutoSize=true};
        internal readonly TextBox LocationBox=new TextBox {ReadOnly=true};
        internal readonly Label Status=Ui.Label("选择范围后扫描链接。",9,true),ScopeLabel=Ui.Label("扫描范围",10,false);
        internal readonly RichTextBox LogView=new RichTextBox {ReadOnly=true,WordWrap=true,ScrollBars=RichTextBoxScrollBars.Vertical,BorderStyle=BorderStyle.None,BackColor=Color.White,Dock=DockStyle.Fill};
        internal readonly RoundedButton CopyLog = Ui.Button("复制日志", 96), ScanButton = Ui.Button("扫描链接", 116),
            ExecuteButton = Ui.Button("执行替换", 116), Browse = Ui.Button("选择…", 96);
        internal readonly LinkOperationLog Operations;
        internal Action<string> CopyText=text=>Clipboard.SetDataObject(text,true);
        internal readonly string Guidance = "先扫描链接，在「外部链接」第三列填写完整新路径，或填写「断开链接」，再执行替换。\r\n" +
            "断链会将所选来源的公式转为当前值，并处理未使用的名称。名称仍被使用或无法安全核对时停止。结果自动保存，失败时会尝试回退。";
        private readonly UiCard scope=new UiCard(),logCard=new UiCard();
        private readonly Label logTitle=Ui.Label("操作日志",10,true),help=Ui.Label("",9,false);
        private readonly FlowLayoutPanel options=new FlowLayoutPanel {WrapContents=true},actions=new FlowLayoutPanel {WrapContents=true};
        private readonly TableLayoutPanel layout=new TableLayoutPanel {Dock=DockStyle.Fill,ColumnCount=1,RowCount=5,Padding=new Padding(16)};
        private LinkScanSelection selection;
        private readonly UiTaskProgress progress = new UiTaskProgress { Name = "linkTaskProgress" };
        private readonly RoundedButton stop = Ui.Button("停止", 82);
        private readonly System.Text.StringBuilder bufferedLines = new System.Text.StringBuilder();
        private readonly System.Diagnostics.Stopwatch logClock = new System.Diagnostics.Stopwatch();
        private bool initializing, executing;
        internal readonly LinkPathListView pathPanel;
        private readonly Panel work = new Panel { Dock = DockStyle.Fill, Margin = Padding.Empty };
        private readonly RoundedButton jump = Ui.Button("查看日志", 102);
        private bool panelShown;
        internal bool PathListPanelShown { get { return panelShown; } }
        private readonly LinkAssistantSession session;
        private readonly System.Windows.Forms.Timer stepTimer=new System.Windows.Forms.Timer {Interval=20};
        private IEnumerator<string> steps;
        private bool running,cancelRequested,closeAfter,scopeDirty;
        internal bool IsWorking {get{return running;}}
        internal LinkAssistantForm(LinkAssistantSession bound)
        {
            session=bound;Text="链接助手";DialogSizing.Prepare(this,"links.assistant","link",Ui.Blue);
            initializing = session != null && session.PendingBook != null;
            if (session != null)
            {
                session.AssignReloadOwner = AssignReloadOwner;
                session.Progress = progress.Report;
            }
            Operations=session==null?new LinkOperationLog():session.Operations;selection=new LinkScanSelection(session==null?"离线预览.xlsx":session.ReportBookPath,Operations);
            pathPanel=new LinkPathListView(
                delegate { return session==null?null:new LinkPathWorkbook(session.App,pathPanel.BookPath); },
                delegate { return session==null?null:session.App; });
            BackColor = ExcelTaskUi.Canvas;
            layout.SuspendLayout();
            pathPanel.Visible = false;
            work.Controls.Add(pathPanel);
            work.Controls.Add(logCard);
            work.ClientSizeChanged += delegate { FitWorkArea(); };
            work.Scroll += delegate { UpdateJump(); };
            work.MouseWheel += delegate { UpdateJump(); };
            jump.Name = "linkJumpLog";
            jump.Click += delegate
            {
                work.AutoScrollPosition = new Point(0, AtLog ? 0 : pathPanel.Height);
                UpdateJump();
            };
            // 选中「单元格路径清单」即常驻显示面板；导入后仍保留，方便改区域重导。
            pathPanel.Accepted+=delegate(string summary,string[] paths){SelectPathsFromList(paths,summary);};
            foreach (var opt in new[] { Current, CurrentWindow, Other, Folder, PathList })
            {
                opt.Appearance = Appearance.Button;
                opt.FlatStyle = FlatStyle.Flat;
                opt.AutoSize = true;
                opt.TextAlign = ContentAlignment.MiddleCenter;
                opt.Font = Ui.MakeFont(10, FontStyle.Bold, Font);
                opt.Padding = new Padding(9, 3, 9, 3);
                opt.Margin = new Padding(0, 0, 6, 4);
                opt.Cursor = Cursors.Hand;
                opt.AccessibleName = opt.Text;
                opt.CheckedChanged += delegate { StyleScope(opt); };
                opt.EnabledChanged += delegate { StyleScope(opt); };
                StyleScope(opt);
                options.Controls.Add(opt);
            }
            foreach (var action in new[] { CopyLog, Browse, jump }) ExcelTaskUi.Emphasize(action, false);
            help.ForeColor = ExcelTaskUi.Muted;
            Ui.SectionMark(logTitle, Ui.Blue);
            ScopeLabel.ForeColor = ExcelTaskUi.Header;
            LocationBox.BackColor = ExcelTaskUi.Tint;
            LocationBox.ForeColor = ExcelTaskUi.Header;
            LogView.ForeColor = ExcelTaskUi.Header;
            SetScopeHelp();
            foreach(var label in new[]{Status,ScopeLabel,help,logTitle}){label.AutoEllipsis=false;label.AutoSize=true;}Status.ForeColor=Ui.Blue;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var scopeRows=new TableLayoutPanel {Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=1,RowCount=3,Margin=Padding.Empty};
            scopeRows.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));for(int i=0;i<3;i++)scopeRows.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            options.Dock=DockStyle.Top;options.AutoSize=true;options.AutoSizeMode=AutoSizeMode.GrowAndShrink;options.Margin=new Padding(0,0,0,8);
            var pathRow=new TableLayoutPanel {Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=3,RowCount=1,Margin=new Padding(0,0,0,8)};
            pathRow.RowStyles.Add(new RowStyle(SizeType.AutoSize));pathRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));pathRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));pathRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            ScopeLabel.Dock=DockStyle.None;ScopeLabel.Anchor=AnchorStyles.Left;ScopeLabel.Margin=new Padding(0,0,8,0);LocationBox.Anchor=AnchorStyles.Left|AnchorStyles.Right;
            pathRow.Controls.Add(ScopeLabel,0,0);pathRow.Controls.Add(LocationBox,1,0);pathRow.Controls.Add(Browse,2,0);
            scopeRows.Controls.Add(options,0,0);scopeRows.Controls.Add(pathRow,0,1);scopeRows.Controls.Add(help,0,2);
            scope.Dock = DockStyle.Top;
            scope.Controls.Add(scopeRows);
            Action fitScope = delegate
            {
                int height = scopeRows.Height + scope.Padding.Vertical;
                if (scope.Height != height) scope.Height = height;
            };
            scopeRows.SizeChanged += delegate { fitScope(); };
            var logRows=new TableLayoutPanel {Dock=DockStyle.Fill,ColumnCount=1,RowCount=2,Margin=Padding.Empty};logRows.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));logRows.RowStyles.Add(new RowStyle(SizeType.AutoSize));logRows.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            var header=new TableLayoutPanel {Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=2,RowCount=1,Margin=new Padding(0,0,0,8)};header.RowStyles.Add(new RowStyle(SizeType.AutoSize));header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));header.Controls.Add(logTitle,0,0);header.Controls.Add(CopyLog,1,0);
            logRows.Controls.Add(header,0,0);logRows.Controls.Add(LogView,0,1);logCard.Controls.Add(logRows);
            Ui.StyleDanger(stop);
            stop.Name = "linkStop";
            stop.Click += delegate
            {
                cancelRequested = true;
                stop.Enabled = false;
                Status.Text = "正在结束当前步骤，已写入的改动将按原规则核对和回退。";
            };
            actions.Controls.AddRange(new Control[] { stop, ScanButton, ExecuteButton });
            actions.Dock=DockStyle.Top;actions.AutoSize=true;actions.AutoSizeMode=AutoSizeMode.GrowAndShrink;actions.Margin=Padding.Empty;
            foreach(Control button in actions.Controls)button.Margin=new Padding(0,0,8,4);
            Status.Margin=new Padding(0,0,0,8);Status.Dock=DockStyle.Top;
            jump.Visible = false;
            layout.Controls.Add(scope, 0, 0);
            layout.Controls.Add(work, 0, 1);
            layout.Controls.Add(Status, 0, 2);
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(progress, 0, 3);
            layout.Controls.Add(ExcelTaskUi.SplitBar(jump, actions), 0, 4);
            Controls.Add(layout);
            layout.ResumeLayout(true);
            Action fitWidth = delegate
            {
                int width = Math.Max(80, layout.ClientSize.Width - layout.Padding.Horizontal);
                int innerWidth = Math.Max(80, width - scope.Padding.Horizontal);
                actions.MaximumSize = new Size(width, 0);
                options.MaximumSize = new Size(innerWidth, 0);
                help.MaximumSize = new Size(innerWidth, 0);
                Status.MaximumSize = new Size(width, 0);
                fitScope();
            };
            Resize += delegate { fitWidth(); };
            fitWidth();
            if(Operations.Text.Length==0){LogView.SelectionFont=Ui.MakeFont(9,FontStyle.Bold,Font);LogView.AppendText(Guidance);}LogView.SelectionFont=Ui.MakeFont(9,FontStyle.Regular,Font);LogView.AppendText(Operations.Text);
            Operations.LineAdded+=AppendLog;
            Operations.DisplayReset+=ResetLog;
            CopyLog.Click+=delegate {try{FlushLog();CopyText(LogView.Text);Status.Text="已复制操作日志。";}catch(Exception ex){Status.Text="复制失败，可选择日志文字复制："+ex.Message;}};
            LocationBox.Text=session==null?"离线预览.xlsx":session.ReportBookPath;
            foreach(var opt in new[]{Current,CurrentWindow,Other,Folder,PathList}) opt.CheckedChanged+=delegate {UpdateScope();};
            Browse.Click+=delegate {
                if(Other.Checked){string[] selected=HostDialogService.OpenFiles(this);SelectPaths(selected,selected.Length>0);}
                else {string selected=HostDialogService.Folder(this,"选择仅扫描本层的文件夹",true);SelectPaths(selected==null?new string[0]:new[]{selected},selected!=null);}
            };
            ScanButton.Click+=delegate {Run(false);};ExecuteButton.Click+=delegate {Run(true);};
            stepTimer.Tick+=delegate {Advance();};
            FormClosing += delegate(object sender, FormClosingEventArgs e)
            {
                if (!running) return;
                cancelRequested = closeAfter = true;
                e.Cancel = true;
                Status.Text = "等待当前步骤结束并核对结果后关闭。";
            };
            FormClosed+=delegate {stepTimer.Stop();stepTimer.Dispose();if(steps!=null)steps.Dispose();Operations.LineAdded-=AppendLog;Operations.DisplayReset-=ResetLog;if(session!=null){session.AssignReloadOwner=null;session.Progress=null;}};
            if (initializing) Status.Text = "正在读取当前工作簿和上次扫描记录…";
            else RestoreScope();
            Shown += delegate
            {
                layout.PerformLayout();
                FitWorkArea();
                if (!initializing) InitializeView();
            };
            RefreshActions();
        }

        internal void InitializeSession()
        {
            if (!initializing || IsDisposed) return;
            session.Initialize(session.PendingBook);
            if (IsDisposed) return;
            selection = new LinkScanSelection(session.ReportBookPath, Operations);
            LocationBox.Text = session.ReportBookPath;
            Status.Text = "选择范围后扫描链接。";
            initializing = false;
            RestoreScope();
            InitializeView();
            RefreshActions();
        }

        private void InitializeView()
        {
            pathPanel.Initialize();
            LogView.SelectionStart = LogView.SelectionLength = 0;
            LogView.ScrollToCaret();
        }

        private void RestoreScope()
        {
            if(session!=null&&session.Batch!=null)
            {
                if(session.Batch.ScopeWindow)
                {
                    CurrentWindow.Checked = true;
                    ShowWindowScopeCount(session.Batch.Owners.Count);
                }
                else if(session.Batch.ScopeFolder!=null){Folder.Checked=true;SelectPaths(new[]{session.Batch.ScopeFolder},true);}
                else if(session.Batch.Owners.Count!=1||!string.Equals(session.Batch.Owners[0],session.ReportBookPath,StringComparison.OrdinalIgnoreCase)){Other.Checked=true;SelectPaths(session.Batch.Owners.ToArray(),true);}
                scopeDirty = false;
                Status.Text = session.CanExecute ? "已加载扫描清单，可核对后执行替换。" : "可扫描下一批，上一批结果见操作日志。";
            }
        }

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
        [DllImport("user32.dll")]
        private static extern IntPtr GetWindow(IntPtr window, uint command);
        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtrW")]
        private static extern IntPtr SetWindowOwner64(IntPtr window, int index, IntPtr value);
        [DllImport("user32.dll", EntryPoint = "SetWindowLongW")]
        private static extern int SetWindowOwner32(IntPtr window, int index, int value);

        private static bool IsHostWindow(IntPtr window, uint hostProcess)
        {
            uint process;
            return GetWindowThreadProcessId(window, out process) != 0 && process == hostProcess;
        }

        private IntPtr AssignReloadOwner(IntPtr activeRoot, IntPtr applicationWindow, uint hostProcess)
        {
            const uint getOwner = 4;
            const int ownerIndex = -8;
            // Some WPS builds expose a workbook root owned by the shell or no
            // ActiveWindow during a tab transition. The host frame is still usable.
            IntPtr owner = IsHostWindow(activeRoot, hostProcess) ? activeRoot : applicationWindow;
            if (!IsHandleCreated || !IsHostWindow(owner, hostProcess))
                throw new IOException("无法确认链接助手的新宿主窗口，已停止重载。");
            if (GetWindow(Handle, getOwner) == owner) return owner;
            if (IntPtr.Size == 8) SetWindowOwner64(Handle, ownerIndex, owner);
            else SetWindowOwner32(Handle, ownerIndex, owner.ToInt32());
            if (GetWindow(Handle, getOwner) != owner)
                throw new IOException("链接助手未能绑定到宿主窗口，已停止重载。");
            return owner;
        }
        protected override bool ProcessDialogKey(Keys keyData)
        {
            if (keyData != Keys.Escape) return base.ProcessDialogKey(keyData);
            Close();
            return true;
        }
        private static void StyleScope(RadioButton option)
        {
            option.FlatAppearance.BorderColor = option.Checked ? ExcelTaskUi.Header : ExcelTaskUi.Ice;
            option.FlatAppearance.MouseOverBackColor = option.Checked ? ExcelTaskUi.Header : ExcelTaskUi.Ice;
            option.FlatAppearance.MouseDownBackColor = option.Checked ? ExcelTaskUi.Accent : ExcelTaskUi.Ice;
            Color selected = option.Enabled ? ExcelTaskUi.Header : Ui.SelectBack;
            option.FlatAppearance.CheckedBackColor = selected;
            option.BackColor = option.Checked ? selected : ExcelTaskUi.Tint;
            option.ForeColor = option.Checked ? Color.White : ExcelTaskUi.Accent;
        }

        private void SetScopeHelp()
        {
            help.Text = Other.Checked ? "可一次选择多个工作簿，扫描结果写入当前工作簿。"
                : Folder.Checked ? "只扫描所选文件夹本层的 .xlsx 文件，跳过临时文件。"
                : CurrentWindow.Checked ? "扫描当前窗口中已保存的 .xlsx 工作簿，结果汇总到当前工作簿。"
                : PathList.Checked ? "逐格核对路径，可在预览中改正或跳过异常项。"
                : "扫描当前工作簿的外部链接，在「外部链接」工作表中核对替换路径。";
        }

        // Keep the list and log together in a scrollable area. The command bar stays
        // outside it so scanning remains accessible on short displays.
        private void FitWorkArea()
        {
            if (work.ClientSize.Width <= 0 || work.ClientSize.Height <= 0) return;
            int width = work.ClientSize.Width;
            int height = work.ClientSize.Height;
            int list = panelShown ? Math.Max(Ui.Px(work, 410), height - Ui.Px(work, 128)) : 0;
            int log = panelShown ? Math.Max(Ui.Px(work, 180), height / 2) : height;
            var offset = work.AutoScrollPosition;
            work.SuspendLayout();
            try
            {
                pathPanel.SetBounds(offset.X, offset.Y, width, list);
                logCard.SetBounds(offset.X, offset.Y + list, width, log);
                work.AutoScrollMinSize = panelShown ? new Size(0, list + log) : Size.Empty;
            }
            finally { work.ResumeLayout(true); }
            UpdateJump();
        }

        private bool AtLog
        {
            get { return work.VerticalScroll.Value > Math.Max(0, work.DisplayRectangle.Height - work.ClientSize.Height) / 2; }
        }

        private void UpdateJump()
        {
            jump.Text = AtLog ? "返回清单" : "查看日志";
        }

        private void ResetLog()
        {
            bufferedLines.Clear();
            LogView.Clear();
            LogView.SelectionFont = Ui.MakeFont(9, FontStyle.Regular, Font);
        }
        private void AppendLog(string line)
        {
            bufferedLines.Append(line);
            if (!running || logClock.ElapsedMilliseconds >= 150) FlushLog();
        }
        private void FlushLog()
        {
            if (bufferedLines.Length == 0 || LogView.IsDisposed) return;
            LogView.AppendText(bufferedLines.ToString());
            bufferedLines.Clear();
            LogView.SelectionStart = LogView.TextLength;
            LogView.ScrollToCaret();
            logClock.Restart();
        }
        internal void SelectPaths(string[] paths, bool accepted)
        {
            if (accepted) progress.Clear();
            selection.Choose(paths, accepted);
            if (!accepted)
            {
                Status.Text = selection.Picked.Length > 0 ? "已取消选择，保留原扫描范围。" : "已取消选择，请重新选择扫描范围。";
                return;
            }
            LocationBox.Text = string.Join("；", selection.Picked);
            scopeDirty = true;
            Status.Text = Folder.Checked ? "已选择文件夹，可以扫描链接。" : "已选择 " + selection.Picked.Length + " 个工作簿，可以扫描链接。";
            RefreshActions();
        }
        internal void SelectPathsFromList(string[] paths,string summary)
        {
            if(paths.Length==0){Status.Text="没有可导入的工作簿，请核对清单路径。";return;}
            SelectPaths(paths,true);
            LocationBox.Text=summary;scopeDirty=true;RefreshActions();
            Status.Text="已从单元格导入 "+selection.Picked.Length+" 个工作簿，点击「扫描链接」。";
        }
        // 「单元格路径清单」不需要「设置清单…」入口：选中该范围即常驻显示面板，
        // 扫描范围行右侧按钮隐藏；切回其他范围时再恢复，界面不再出现收起/设置按钮。
        private void SyncPathPanel()
        {
            bool show=PathList.Checked;
            work.AutoScrollPosition = Point.Empty;
            panelShown=show;
            work.AutoScroll = show;
            jump.Visible = show;
            SetScopeHelp();
            pathPanel.Visible=show;
            Browse.Visible=!show;
            Browse.Text="选择…";
            layout.PerformLayout();FitWorkArea();RefreshActions();
            Status.Text = show ? "先导入链接清单，再扫描链接。" : Other.Checked || Folder.Checked
                ? "请点击「选择…」指定扫描范围。" : "范围已选好，点击「扫描链接」生成清单。";
        }
        private void RefreshActions()
        {
            bool idle = !running && !initializing;
            stop.Visible = running;
            stop.Enabled = running && !cancelRequested;
            ScanButton.Enabled = idle;
            ExecuteButton.Enabled = idle && !scopeDirty && session != null && session.CanExecute;
            Browse.Enabled = idle && (Other.Checked || Folder.Checked);
            options.Enabled = pathPanel.Enabled = idle;
            bool choose = Browse.Enabled && selection.Picked.Length == 0;
            ExcelTaskUi.Emphasize(Browse, choose);
            ExcelTaskUi.Emphasize(ScanButton, !choose && !ExecuteButton.Enabled && (!panelShown || selection.Picked.Length > 0));
            ExcelTaskUi.Emphasize(ExecuteButton, ExecuteButton.Enabled);
        }
        private void UpdateScope()
        {
            if (running || (!Current.Checked && !CurrentWindow.Checked && !Other.Checked && !Folder.Checked && !PathList.Checked)) return;
            LinkScanScope value = Current.Checked ? LinkScanScope.Current : CurrentWindow.Checked ? LinkScanScope.CurrentWindow :
                Other.Checked ? LinkScanScope.Workbooks : PathList.Checked ? LinkScanScope.PathList : LinkScanScope.Folder;
            if (!selection.SetScope(value)) return;
            scopeDirty = true;
            progress.Clear();
            SyncPathPanel();
            LocationBox.Text = Current.Checked ? (session == null ? "离线预览.xlsx" : session.ReportBookPath) :
                CurrentWindow.Checked ? "扫描时识别此窗口内已保存的 .xlsx 工作簿" :
                PathList.Checked ? "在下方选择清单工作簿、工作表与路径区域" : "请点击右侧选择…";
            RefreshActions();
        }
        private void ShowWindowScopeCount(int count)
        {
            LocationBox.Text = "当前窗口已纳入 " + count + " 个工作簿";
        }
        private IEnumerable<string> ScanSteps()
        {
            yield return "正在扫描并更新固定清单…";
            if (cancelRequested) throw new OperationCanceledException("已取消扫描，未改动清单。");
            string[] files = selection.Candidates(session.App, session.WindowRoot);
            bool window = selection.Scope == LinkScanScope.CurrentWindow;
            if (files.Length == 0)
                throw new InvalidOperationException(window ? "此窗口没有可扫描的已保存 .xlsx 工作簿。" : "没有可扫描的工作簿。");
            session.ScanFolder = selection.Scope == LinkScanScope.Folder ? selection.Picked[0] : null;
            session.ScanWindow = window;
            foreach (string step in session.ScanSteps(files, () => cancelRequested, null)) yield return step;
            if (window) ShowWindowScopeCount(files.Length);
            scopeDirty = false;
        }
        private void Run(bool execute)
        {
            if (running || initializing || session == null) return;
            executing = execute;
            running = true;
            cancelRequested = false;
            steps = (execute ? session.Steps(() => cancelRequested) : ScanSteps()).GetEnumerator();
            RefreshActions();
            logClock.Restart();
            Status.Text = execute ? "正在复核链接指令…" : "正在准备扫描工作簿…";
            progress.Begin(execute ? "复核外部链接" : "准备扫描");
            stepTimer.Start();
        }
        private void Advance()
        {
            stepTimer.Stop();
            bool interrupted = false;
            try
            {
                if (steps.MoveNext())
                {
                    if (Status.Text != steps.Current) Status.Text = steps.Current;
                    if (logClock.ElapsedMilliseconds >= 150) FlushLog();
                    stepTimer.Start();
                    return;
                }
                Status.Text = session.LastResult ?? "操作结束。";
                interrupted = executing && (session.Batch == null || session.Batch.State != "Completed");
            }
            catch (OperationCanceledException ex)
            {
                interrupted = true;
                Status.Text = ex.Message;
            }
            catch (Exception ex)
            {
                interrupted = true;
                Status.Text = "已停止：" + ex.Message;
                session.ReportStopped(ex);
            }
            steps.Dispose();
            steps = null;
            running = false;
            FlushLog();
            logClock.Stop();
            string summary = interrupted ? "处理已停止，请核对结果" :
                executing ? "链接处理完成" : "扫描完成，共 " + session.Links.Count + " 条链接";
            progress.End(summary, interrupted);
            RefreshActions();
            if (session.LogFailure != null) Status.Text += "；诊断日志未完整写入，请复制窗口日志。";
            if (closeAfter) Close();
        }
    }
}
