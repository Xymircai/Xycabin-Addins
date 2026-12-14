using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;

namespace Excel_Iterate
{
    // User results and diagnostics are independent. Neither observer nor disk
    // failures may change the outcome of a workbook operation.
    internal sealed class LinkOperationLog
    {
        private readonly StringBuilder history = new StringBuilder(), diagnostic = new StringBuilder();
        private readonly Action<string, string> writer;
        internal event Action<string> LineAdded, DiagnosticLineAdded;
        internal event Action DisplayReset;
        internal string FilePath { get; private set; }
        internal string PersistenceError { get; private set; }
        internal string Text { get { return history.ToString(); } }
        internal string DiagnosticText { get { return diagnostic.ToString(); } }
        internal LinkOperationLog() : this((path, value) => File.AppendAllText(path, value, new UTF8Encoding(false))) { }
        internal LinkOperationLog(Action<string, string> append) { writer = append; }
        internal void ClearDisplay()
        {
            history.Clear(); PersistenceError = null;
            var handlers = DisplayReset;
            if (handlers != null) foreach (Action handler in handlers.GetInvocationList()) try { handler(); } catch { }
        }
        internal void RestoreDisplay(string text)
        {ClearDisplay();text=text.Replace("\r\n","\n").Replace("\r","\n").Replace("\n","\r\n");history.Append(text);Notify(LineAdded,text);}
        internal void EnablePersistence(string directory)
        {
            if (FilePath != null || PersistenceError != null) return;
            try
            {
                Directory.CreateDirectory(directory);
                FilePath = Path.Combine(directory, "session-" + DateTime.Now.ToString("yyyyMMdd-HHmmss-fff") + "-" + Guid.NewGuid().ToString("N") + ".log");
                writer(FilePath, DiagnosticText);
                Trace("日志文件", FilePath);
            }
            catch (Exception ex) { ReportPersistenceFailure(ex); }
        }
        internal void Record(string kind, string message)
        {
            string line = (string.IsNullOrEmpty(kind) ? "" : kind + "：") + message + "\r\n";
            history.Append(line); Notify(LineAdded, line);
            Trace(string.IsNullOrEmpty(kind) ? "用户结果" : kind, message);
        }
        internal void Trace(string kind, string message)
        {
            string line = DateTimeOffset.Now.ToString("yyyy-MM-dd HH:mm:ss.fff zzz") + "  " + kind + "：" + message + "\r\n";
            diagnostic.Append(line); Notify(DiagnosticLineAdded, line);
            if (FilePath != null && PersistenceError == null)
                try { writer(FilePath, line); } catch (Exception ex) { ReportPersistenceFailure(ex); }
        }
        internal void ReportPersistenceFailure(Exception ex)
        {
            if (PersistenceError != null) return;
            PersistenceError = ex.Message;
            diagnostic.Append(DateTimeOffset.Now.ToString("yyyy-MM-dd HH:mm:ss.fff zzz") + "  日志保存失败：" + ex + "\r\n");
            string line = "日志保存失败：诊断记录未完整写入；操作结果仍有效，请复制窗口日志。\r\n";
            history.Append(line); Notify(LineAdded, line);
        }
        private static void Notify(Action<string> handlers, string line)
        {
            if (handlers == null) return;
            foreach (Action<string> handler in handlers.GetInvocationList())
                try { handler(line); } catch { }
        }
    }

    internal sealed class LinkExecutionTiming
    {
        private readonly Stopwatch total = Stopwatch.StartNew();
        private readonly Dictionary<string, Phase> phases = new Dictionary<string, Phase>();
        private readonly List<string> order = new List<string>();

        private sealed class Phase
        {
            private long elapsedTicks;
            private int count;

            internal IDisposable Start()
            {
                return new Interval(this);
            }

            internal string Summary()
            {
                return (elapsedTicks * 1000.0 / Stopwatch.Frequency).ToString("F1", CultureInfo.InvariantCulture) +
                    "ms(" + count.ToString(CultureInfo.InvariantCulture) + "次)";
            }

            private sealed class Interval : IDisposable
            {
                private readonly Phase phase;
                private readonly long started = Stopwatch.GetTimestamp();

                internal Interval(Phase phase) { this.phase = phase; }

                public void Dispose()
                {
                    phase.elapsedTicks += Stopwatch.GetTimestamp() - started;
                    phase.count++;
                }
            }
        }

        internal IDisposable Measure(string label)
        {
            Phase phase;
            if (!phases.TryGetValue(label, out phase))
            {
                phase = new Phase();
                phases.Add(label, phase);
                order.Add(label);
            }
            return phase.Start();
        }

        internal string Summary()
        {
            total.Stop();
            return "总计=" + total.Elapsed.TotalMilliseconds.ToString("F1", CultureInfo.InvariantCulture) + "ms" +
                (order.Count == 0 ? "" : "；" + string.Join("；", order.Select(label => label + "=" + phases[label].Summary())));
        }
    }

    // PathList：不通过文件管理器逐个挑工作簿，而是读清单工作簿某工作表的
    // 单元格区域，把每格路径文本转换为具体工作簿（见 LinkPathList.cs）。
    internal enum LinkScanScope { Current, CurrentWindow, Workbooks, Folder, PathList }
    internal sealed class LinkScanSelection
    {
        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr window, uint flags);
        internal const string CurrentWindowCaption = "当前窗口活动工作簿";
        private readonly string current;
        private readonly LinkOperationLog log;
        internal LinkScanScope Scope { get; private set; }
        internal string[] Picked { get; private set; }
        internal LinkScanSelection(string path, LinkOperationLog journal)
        {
            current = path; log = journal; Picked = new string[0];
            log.Trace("扫描范围", "当前工作簿；" + path);
        }
        internal bool SetScope(LinkScanScope value)
        {
            if (Scope == value) return false;
            Scope = value; Picked = new string[0];
            log.Trace("切换范围", value == LinkScanScope.Current ? "当前工作簿；" + current : ScopeCaption());
            return true;
        }
        internal void Choose(string[] values, bool accepted)
        {
            string type = Scope == LinkScanScope.Folder ? "文件夹" : "工作簿";
            if (!accepted) { log.Trace("取消选择", type + "；保留原选择"); return; }
            Picked = values.Select(Path.GetFullPath).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            foreach (string path in Picked) log.Trace("选择" + type, path);
        }
        private string ScopeCaption()
        {
            switch (Scope)
            {
                case LinkScanScope.Current: return "当前工作簿";
                case LinkScanScope.CurrentWindow: return CurrentWindowCaption;
                case LinkScanScope.Workbooks: return "自选其他工作簿";
                case LinkScanScope.PathList: return "从单元格导入的工作簿清单";
                default: return "自选其他文件夹（仅本层）";
            }
        }
        internal string[] Candidates(object app = null, IntPtr windowRoot = default(IntPtr))
        {
            log.Trace("开始扫描", ScopeCaption());
            if (Scope == LinkScanScope.Current) return new[] { current };
            if (Scope == LinkScanScope.CurrentWindow) return WindowCandidates(app, windowRoot);
            if (Picked.Length == 0) throw new InvalidOperationException(Scope == LinkScanScope.PathList
                ? "请先从单元格导入工作簿清单。" : "请先选择工作簿或文件夹。");
            if (Scope == LinkScanScope.Workbooks || Scope == LinkScanScope.PathList) return (string[])Picked.Clone();
            int skipped;
            string[] files = FolderCandidates(Picked[0], out skipped);
            log.Trace("文件夹扫描", Picked[0] + "；纳入 " + files.Length + " 个工作簿；跳过临时文件 " + skipped + " 个；不扫描子文件夹");
            foreach (string path in files) log.Trace("纳入扫描", path);
            if (files.Length == 0) log.Trace("扫描未执行", "文件夹本层没有可扫描的 xlsx 工作簿，未导出清单");
            return files;
        }

        internal static string[] FolderCandidates(string folder, out int skipped)
        {
            string[] all = Directory.GetFiles(folder, "*.xlsx", SearchOption.TopDirectoryOnly);
            string[] files = all.Where(ScannableWorkbook)
                .OrderBy(p => p, StringComparer.OrdinalIgnoreCase).ToArray();
            skipped = all.Length - files.Length;
            return files;
        }
        private static bool ScannableWorkbook(string path)
        {
            string name = Path.GetFileName(path);
            return string.Equals(Path.GetExtension(name), ".xlsx", StringComparison.OrdinalIgnoreCase) &&
                !name.StartsWith("~$", StringComparison.Ordinal) &&
                !name.StartsWith(".EI_LinkStage_", StringComparison.OrdinalIgnoreCase) &&
                !OperationBatch.ManagedFile(path);
        }
        private static IntPtr WindowRoot(object window)
        {
            const uint Root = 2;
            if (window == null) return IntPtr.Zero;
            try { return GetAncestor(new IntPtr(Convert.ToInt64(((dynamic)window).Hwnd)), Root); }
            catch (COMException) { return IntPtr.Zero; }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { return IntPtr.Zero; }
        }
        internal static IntPtr ActiveWindowRoot(object app)
        {
            using (var bag = new ComBag())
            {
                try { return WindowRoot(bag.Own(((dynamic)app).ActiveWindow)); }
                catch (COMException) { return IntPtr.Zero; }
                catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { return IntPtr.Zero; }
            }
        }
        private static bool InWindow(object book, IntPtr root)
        {
            using (var bag = new ComBag())
            {
                dynamic windows = bag.Own(((dynamic)book).Windows);
                int count = Convert.ToInt32(windows.Count);
                for (int i = 1; i <= count; i++)
                    using (var one = new ComBag())
                    {
                        object window = one.Own(windows.Item(i));
                        if (WindowRoot(window) == root && ComFormulaHost.Boolean(((dynamic)window).Visible, "Visible"))
                            return true;
                    }
            }
            return false;
        }
        private string[] WindowCandidates(object app, IntPtr root)
        {
            if (app == null || root == IntPtr.Zero)
                throw new InvalidOperationException("无法识别打开链接助手时的表格窗口，请回到目标窗口重新打开链接助手。");
            var files = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (var bag = new ComBag())
            {
                dynamic books = bag.Own(((dynamic)app).Workbooks);
                int count = Convert.ToInt32(books.Count);
                for (int i = 1; i <= count; i++)
                    using (var one = new ComBag())
                    {
                        object workbook = one.Own(books.Item(i));
                        if (!InWindow(workbook, root)) continue;
                        dynamic book = workbook;
                        string path = Convert.ToString(book.FullName);
                        if (!XlsxLinkPackage.IsFullWindowsPath(path) || !ScannableWorkbook(path))
                        {
                            log.Trace("跳过工作簿", "没有完整路径或不是可扫描的 .xlsx：" + path);
                            continue;
                        }
                        if (ComFormulaHost.Boolean(book.ReadOnly, "ReadOnly") && !ComFormulaHost.Boolean(book.Saved, "Saved"))
                        {
                            log.Trace("跳过工作簿", "只读工作簿中有未保存的修改：" + path);
                            continue;
                        }
                        path = Path.GetFullPath(path);
                        if (seen.Add(path))
                        {
                            files.Add(path);
                            log.Trace("纳入扫描", path);
                        }
                    }
            }
            return files.ToArray();
        }
    }

    internal sealed class LinkFileOutcome
    {
        internal readonly string Path;
        internal bool Committed, Verified;
        internal string Backup, Error, ReopenError, CleanupError;
        internal LinkFileOutcome(string path) { Path = path; }
        internal bool HasWarning { get { return (Committed && !Verified) || ReopenError != null || CleanupError != null; } }
        internal void Record(LinkOperationLog log)
        {
            string result = !Committed ? "替换失败，原文件未提交" : !Verified ? "已提交，但后续核对失败" : ReopenError != null ? "已替换，但重新打开失败" : "替换成功，提交后核对通过";
            log.Record("文件结果", Path + "；" + result + (Backup == null ? "" : "；备份：" + Backup) + (Error == null ? "" : "；" + Error) + (ReopenError == null ? "" : "；重开错误：" + ReopenError) + (CleanupError == null ? "" : "；临时文件清理失败：" + CleanupError));
        }
    }
}
