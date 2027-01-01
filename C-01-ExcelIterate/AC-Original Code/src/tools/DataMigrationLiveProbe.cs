using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Excel_Iterate;

// Explicit integration test. All documents are created in ProbeSession's own
// directory. Never install the add-in, call Quit, or write an existing document.
internal static class DataMigrationLiveProbe
{
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr window);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
    private sealed class ProbeWindow : IWin32Window { internal IntPtr Value; public IntPtr Handle { get { return Value; } } }
    private static void InteractiveRun(object application, DataMigrationHost host, MigrationRequest request, Action<MigrationProgress> inspect)
    {
        Exception failure = null; int observations = 0, missed = 0; bool completed = false;
        using (var form = new DataMigrationForm()) using (var timeout = new Timer { Interval = 300000 })
        {
            form.Text += " · 焦点验证";
            LoadRequest(form, request);
            Action<MigrationProgress> observe = delegate(MigrationProgress step)
            {
                inspect(step); observations++;
                if (observations <= 3)
                {
                    uint process; GetWindowThreadProcessId(GetForegroundWindow(), out process);
                    using (var info = new MigrationWindowScope(application)) Console.WriteLine("FOCUS_SAMPLE: foreground=" + GetForegroundWindow() + " foregroundProcess=" + process + " dialog=" + form.Handle + " minimized=" + IsIconic(form.Handle) + " hostProcesses=" + info.HostIdentity);
                }
                if (GetForegroundWindow() != form.Handle || IsIconic(form.Handle)) missed++;
            };
            Action<Exception> failed = delegate(Exception error) { failure = error; form.Close(); };
            form.PreviewRequested += delegate
            {
                form.Run(Observed(host.Preview(request), observe), delegate
                {
                    form.RefreshResults(); Console.WriteLine("UI_PREVIEW_READY");
                }, failed);
            };
            form.ExecuteRequested += delegate { form.Run(Observed(host.Execute(), observe), delegate { completed = true; form.RefreshResults(); form.Close(); }, failed); };
            form.CancelRequested += delegate { host.Cancelled = true; };
            timeout.Tick += delegate { failure = new TimeoutException("焦点验证未在限时内完成。"); host.Cancelled = true; form.Close(); };
            IntPtr owner = new IntPtr(Convert.ToInt64(((dynamic)application).Hwnd));
            form.Activated += delegate { Console.WriteLine("UI_ACTIVATED: foreground=" + GetForegroundWindow() + " dialog=" + form.Handle); };
            uint ownerProcess; GetWindowThreadProcessId(owner, out ownerProcess);
            form.Show(new ProbeWindow { Value = owner }); timeout.Start(); Console.WriteLine("UI_FOCUS_TEST_READY: foreground=" + GetForegroundWindow() + " dialog=" + form.Handle + " host=" + owner + " hostProcess=" + ownerProcess); Application.Run(form);
        }
        if (failure != null) throw failure;
        Check(completed && observations > 0 && missed == 0, "迁移窗口在真实宿主读写全过程保持前台且未最小化；观测=" + observations + "，失焦=" + missed);
    }
    // Show the request as one row of the table (source -> every target).
    private static void LoadRequest(DataMigrationForm form, MigrationRequest request)
    {
        form.AddBook(false, request.SourcePath, new[] { request.SourceSheet });
        foreach (var target in request.Targets) form.AddBook(true, target.Path, new[] { target.Sheet });
        var pair = form.AddPair(new MigrationPair { ValuesOnly = request.ValuesOnly });
        pair.Source.Books.Clear(); pair.Source.Books.Add(Path.GetFullPath(request.SourcePath)); pair.Source.Sheet = request.SourceSheet; pair.Source.Range = request.SourceRange;
        pair.Target.Books.Clear(); pair.Target.Books.AddRange(request.Targets.Select(t => Path.GetFullPath(t.Path)));
        if (request.Targets.Count > 0) { pair.Target.Sheet = request.Targets[0].Sheet; pair.Target.Range = request.Targets[0].Start; }
        form.RefreshResults();
    }

    private static Form MigrationForm()
    { return Application.OpenForms.OfType<DataMigrationForm>().Single(); }

    private static Button ActionButton(Form form, string title)
    { return DialogFormatting.Walk(form).OfType<Button>().Single(button => button.Text == title); }

    private static void WaitForRun(DataMigrationForm form, Button start, Action whileRunning)
    {
        var clock = System.Diagnostics.Stopwatch.StartNew();
        int confirmations = 0;
        using (var consent = new Timer { Interval = 30 })
        {
            consent.Tick += delegate
            {
                var prompt = Application.OpenForms.OfType<UiMessageForm>().FirstOrDefault();
                if (prompt == null) return;
                confirmations++;
                prompt.Positive.PerformClick();
            };
            consent.Start();
            start.PerformClick();
            consent.Stop();
        }
        Check(form.Running, "生产按钮已启动任务 " + start.Text + "，确认次数=" + confirmations);
        whileRunning();
        int ticks = 0;
        while (form.Running)
        {
            if (clock.ElapsedMilliseconds > 180000) throw new TimeoutException("后台批量复制超时。");
            Application.DoEvents();
            ticks++;
            System.Threading.Thread.Sleep(12);
        }
        Check(ticks > 0, "后台阶段保持调用方消息泵响应，采样=" + ticks + "，耗时=" + clock.ElapsedMilliseconds + " ms");
    }

    private static IEnumerable<MigrationProgress> BackgroundButtons(object application, bool valuesOnly)
    {
        using (var session = new ProbeSession("data-migration-background-buttons"))
        {
            PrepareRibbonFixture(session);
            dynamic app = application;
            session.Override(() => (object)app.Visible, value => app.Visible = (dynamic)value, true, "Visible");
            session.Override(() => (object)app.DisplayAlerts, value => app.DisplayAlerts = (dynamic)value, false, "DisplayAlerts");
            session.Override(() => (object)app.ScreenUpdating, value => app.ScreenUpdating = (dynamic)value, true, "ScreenUpdating");
            session.Override(() => (object)app.EnableEvents, value => app.EnableEvents = (dynamic)value, true, "EnableEvents");
            DataMigrationHost.DiagnosticRootOverride = Path.Combine(session.DirectoryPath, "diagnostics");
            try
            {
                string source = session.Output("流程源.xlsx"), workspace = session.Output("同时工作的工作簿.xlsx");
                string sourceSheet = valuesOnly ? "Lead" : "源表", sourceRange = valuesOnly ? "J2:J6" : "A1:B1";
                string targetSheet = valuesOnly ? "Sheet1" : "目标表", targetRange = valuesOnly ? "F2:F6" : "C20";
                double[] sourceValues = { 17, 23, 41, 59, 83 };
                Make(session, application, source, 51, sourceSheet, delegate(object b, object s)
                {
                    if (valuesOnly)
                        for (int i = 0; i < sourceValues.Length; i++) Cell(session, s, "J" + (i + 2), sourceValues[i], false);
                    else
                    {
                        Cell(session, s, "A1", 21.0, false);
                        Cell(session, s, "B1", "=A1*2", true);
                    }
                });
                Make(session, application, workspace, 51, "其他工作表", delegate(object b, object s) { Cell(session, s, "A1", "工作中", false); });
                var formats = valuesOnly ? Enumerable.Repeat(Tuple.Create(".xlsx", 51), 5)
                    : new[] { Tuple.Create(".xlsx", 51), Tuple.Create(".xlsm", 52), Tuple.Create(".xls", 56), Tuple.Create(".et", -4143) };
                var targets = new List<MigrationTarget>();
                foreach (var format in formats)
                {
                    string path = session.Output("目标" + (targets.Count + 1) + format.Item1);
                    Make(session, application, path, format.Item2, targetSheet, delegate(object b, object s) { Cell(session, s, "A1", "保留", false); });
                    targets.Add(new MigrationTarget { Path = path, Sheet = targetSheet, Start = targetRange });
                }
                var original = targets.ToDictionary(t => t.Path, t => DataMigrationHost.Digest(t.Path), StringComparer.OrdinalIgnoreCase);
                string sourceHash = DataMigrationHost.Digest(source);
                using (var refs = session.References())
                {
                    dynamic books = refs.Take(app.Workbooks), other = books.Open(workspace, 0, false);
                    session.Own((object)other, delegate { other.Close(false); });
                    dynamic sheet = refs.Take(other.ActiveSheet), cell = refs.Take(sheet.Range["D9"]);
                    cell.Select();
                    int count = Convert.ToInt32(books.Count);
                    Connect.BindHostApplication(() => application);
                    foreach (bool replace in valuesOnly ? new[] { true } : new[] { true, false })
                    {
                        new Connect().OnDataMigration(null);
                        var form = (DataMigrationForm)MigrationForm();
                        var option = (CheckBox)form.Controls.Find("migrationReplaceTargets", true).Single();
                        option.Checked = replace;
                        LoadRequest(form, new MigrationRequest { SourcePath = source, SourceSheet = sourceSheet, SourceRange = sourceRange, ValuesOnly = valuesOnly, Targets = targets });
                        Action switchWorkbook = delegate
                        {
                            form.WindowState = FormWindowState.Minimized;
                            other.Activate(); cell.Select();
                        };
                        var preview = ActionButton(form, "开始预检");
                        var execute = ActionButton(form, "执行复制");
                        WaitForRun(form, preview, switchWorkbook);
                        var summary = typeof(DataMigrationForm).GetField("lastPlan", BindingFlags.NonPublic | BindingFlags.Instance);
                        var previewed = (MigrationPlan)summary.GetValue(form);
                        Check(execute.Enabled && form.WindowState == FormWindowState.Minimized && previewed != null
                            && previewed.Mappings.Count == targets.Count && previewed.Mappings.All(m => m.Result.Ready),
                            "全部目标通过后台预检，迁移窗口保持最小化");
                        Check(original.All(item => DataMigrationHost.Digest(item.Key) == item.Value), "后台预检保持全部目标原件");
                        CheckOtherWorkbook(session, application, count, workspace);
                        form.WindowState = FormWindowState.Normal;
                        WaitForRun(form, execute, switchWorkbook);
                        Check(form.WindowState == FormWindowState.Minimized, "复制和通知期间尊重最小化");
                        CheckOtherWorkbook(session, application, count, workspace);
                        var plan = (MigrationPlan)summary.GetValue(form);
                        Check(plan != null && plan.Executed && plan.Mappings.Count == targets.Count, "生产窗体收到全部目标的执行结果");
                        foreach (var mapping in plan.Mappings)
                        {
                            var result = mapping.Result;
                            Check(result.Status == "成功", "真实后台迁移 " + Path.GetExtension(mapping.TargetPath) + "：" + result.Error + " " + result.FailureDetails);
                            if (replace)
                            {
                                Check(result.Output == mapping.TargetPath && DataMigrationHost.Digest(result.Backup) == original[mapping.TargetPath],
                                    "原件提交及备份字节 " + Path.GetExtension(result.Output));
                            }
                            else
                            {
                                Check(result.Output != mapping.TargetPath && DataMigrationHost.Digest(mapping.TargetPath) == original[mapping.TargetPath],
                                    "另存副本保留原件字节 " + Path.GetExtension(result.Output));
                            }
                            using (var reopened = session.References())
                            {
                                dynamic book = reopened.Take(books.Open(result.Output, 0, true));
                                try
                                {
                                    dynamic outputSheet = reopened.Take(book.ActiveSheet);
                                    dynamic windows = reopened.Take(book.Windows), window = reopened.Take(windows.Item(1));
                                    Check((bool)window.Visible, "保存重开后目标视图可见 " + Path.GetFileName(result.Output));
                                    if (valuesOnly)
                                    {
                                        for (int i = 0; i < sourceValues.Length; i++)
                                        {
                                            dynamic value = reopened.Take(outputSheet.Range["F" + (i + 2)]);
                                            Check(!(bool)value.HasFormula && Convert.ToDouble(value.Value2) == sourceValues[i],
                                                Path.GetFileName(result.Output) + " Sheet1!F" + (i + 2) + " 数值正确");
                                        }
                                    }
                                    else
                                    {
                                        dynamic formula = reopened.Take(outputSheet.Range["D20"]);
                                        Check(Convert.ToString(formula.Formula).Contains("C20") && Convert.ToDouble(formula.Value2) == 42.0,
                                            "保存重开后公式正确 " + Path.GetExtension(result.Output));
                                    }
                                }
                                finally { book.Close(false); }
                            }
                            if (replace) original[mapping.TargetPath] = DataMigrationHost.Digest(mapping.TargetPath);
                        }
                        form.Close();
                    }
                    Check(DataMigrationHost.Digest(source) == sourceHash, "后台预检与执行未修改源文件");
                }
                foreach (string file in Directory.GetFiles(session.DirectoryPath, "*", SearchOption.AllDirectories)) session.TrackFile(file);
                if (session.Finish(0) != 0) throw new IOException("后台实机夹具释放失败。");
            }
            finally
            {
                Connect.CloseDataMigrationForm();
                Connect.BindHostApplication(null);
                DataMigrationHost.DiagnosticRootOverride = null;
            }
        }
        yield break;
    }
    private static void CheckOtherWorkbook(ProbeSession session, object application, int count, string workspace)
    {
        using (var refs = session.References())
        {
            dynamic app = application, books = refs.Take(app.Workbooks), active = refs.Take(app.ActiveWorkbook), selection = refs.Take(app.Selection);
            Check(Convert.ToInt32(books.Count) == count && Convert.ToString(active.FullName) == workspace
                && Convert.ToString(selection.Address).Replace("$", "") == "D9", "保留工作簿集合、活动工作簿和选区");
        }
    }
    private static int CheckWindowsNotification()
    {
        IntPtr foreground = GetForegroundWindow();
        if (foreground == IntPtr.Zero) { Console.WriteLine("SKIP: 当前桌面没有可观测的前台窗口。"); return 2; }
        var plan = new MigrationPlan();
        plan.Mappings.Add(new MigrationMapping { Result = new MigrationTarget { Status = "成功" } });
        const BindingFlags flags = BindingFlags.NonPublic | BindingFlags.Static;
        var show = typeof(Connect).GetMethod("NotifyMigration", flags);
        var dispose = typeof(Connect).GetMethod("CloseMigrationNotice", flags);
        try
        {
            show.Invoke(null, new object[] { plan, true, false, null });
            var icon = (NotifyIcon)typeof(Connect).GetField("_migrationNotice", flags).GetValue(null);
            Check(icon != null && icon.Visible, "生产代码已提交 Windows 通知");
            bool shown = false;
            icon.BalloonTipShown += delegate { shown = true; };
            var clock = System.Diagnostics.Stopwatch.StartNew();
            while (!shown && clock.ElapsedMilliseconds < 15000)
            {
                Application.DoEvents();
                CheckNotificationFocus();
                System.Threading.Thread.Sleep(40);
            }
            CheckNotificationFocus();
            if (!shown)
            {
                Console.WriteLine("SKIP: Windows 未反馈通知已显示，当前通知设置需要交互验证。");
                return 2;
            }
            Check(GetForegroundWindow() == foreground, "Windows 确认任务栏通知可见，通知期间前台窗口保持不变");
            return 0;
        }
        finally { dispose.Invoke(null, null); }
    }
    private static void CheckNotificationFocus()
    {
        uint process;
        GetWindowThreadProcessId(GetForegroundWindow(), out process);
        if (process == (uint)System.Diagnostics.Process.GetCurrentProcess().Id)
            throw new InvalidOperationException("通知夺取了前台焦点。");
    }
    private static void Check(bool passed, string message)
    { if (!passed) throw new InvalidOperationException(message); Console.WriteLine("PASS: " + message); }
    private static void Drain(IEnumerable<MigrationProgress> steps)
        { foreach (var step in steps) Console.WriteLine("STEP: " + step.Message); }
    private static void DrainPumped(IEnumerable<MigrationProgress> sequence, Action observe = null)
    {
        Exception failure = null; bool done = false, ticking = false;
        using (var context = new ApplicationContext()) using (var timer = new Timer { Interval = 15 }) using (var steps = sequence.GetEnumerator())
        {
            timer.Tick += delegate
            {
                if (ticking) return;
                ticking = true; timer.Stop();
                try
                {
                    if (observe != null) observe();
                    if (!steps.MoveNext()) { done = true; context.ExitThread(); }
                    else Console.WriteLine("PUMP: " + steps.Current.Message);
                }
                catch (Exception error) { failure = error; done = true; context.ExitThread(); }
                finally { ticking = false; if (!done) timer.Start(); }
            };
            timer.Start(); Application.Run(context);
        }
        if (failure != null) throw failure;
    }
    private static void Reproduce(ProbeSession session, object application, string[] args)
    {
        dynamic app = application;
        string source = session.Output("repro-source.xlsx"); File.Copy(args[1], source);
        var targets = new List<MigrationTarget>();
        for (int i = 2; i <= 3; i++)
        {
            string path = session.Output(Path.GetFileName(args[i])); File.Copy(args[i], path);
            targets.Add(new MigrationTarget { Path = path, Sheet = "Sheet1", Start = args[0] == "--repro" ? "A1" : "B2" });
            using (var refs = session.References())
            {
                dynamic books = refs.Take(app.Workbooks); object owned = books.Open(path, 0, false);
                session.Own(owned, delegate { ((dynamic)owned).Close(false); });
            }
        }
        session.Override(() => (object)app.EnableEvents, value => app.EnableEvents = (dynamic)value, true, "repro events");
        DataMigrationHost.DiagnosticRootOverride = Path.Combine(session.DirectoryPath, "diagnostics");
        using (var host = new DataMigrationHost(application))
        {
            if (args[0] != "--repro")
            {
                bool recalculated = false;
                var request = new MigrationRequest { SourcePath = source, SourceSheet = "迁移源", SourceRange = "B2:I22", Targets = targets };
                RunFormBatch(host, request, delegate(MigrationProgress step) {
                    if (args[0] != "--diagnose" || recalculated || !step.Message.StartsWith("写入 " + Path.GetFileName(targets[1].Path) + " ", StringComparison.Ordinal)) return;
                    recalculated = true;
                    var handle = (MergeWorkbookHandle)typeof(DataMigrationHost).GetField("source", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance).GetValue(host);
                    Console.WriteLine("DIAGNOSTIC: calculate source sheet without editing any values or formulas");
                    ((dynamic)handle.Sheet).Calculate();
                });
                Console.WriteLine("EVENT_TRACE:\n"+host.EventTrace);
            }
            else { DrainPumped(host.Preview(new MigrationRequest { SourcePath = source, SourceSheet = "迁移源", SourceRange = "A1", AllowEmptySource = true, Targets = targets })); DrainPumped(host.Execute()); }
            foreach (var target in targets) { Console.WriteLine("TARGET: " + target.Path + " " + target.Status + " " + target.Error + "\n" + target.FailureDetails); Check(target.Status == "成功", "two open target workbooks processed independently"); if (target.Output.Length > 0) session.TrackFile(target.Output); }
            if(args[0]=="--repair")foreach(var target in targets){string output=Path.Combine(Path.GetFullPath(args[4]),Path.GetFileNameWithoutExtension(target.Path)+"_复制修正结果.xlsx");session.Export(target.Output,output);Console.WriteLine("REPAIRED_OUTPUT: "+output);}
        }
        foreach (string file in Directory.GetFiles(session.DirectoryPath, "*", SearchOption.AllDirectories)) session.TrackFile(file);
    }
    private static IEnumerable<MigrationProgress> Observed(IEnumerable<MigrationProgress> steps, Action<MigrationProgress> progress)
    { foreach (var step in steps) { if (progress != null) progress(step); yield return step; } }
    private static void RunFormBatch(DataMigrationHost host, MigrationRequest request, Action<MigrationProgress> progress = null)
    {
        Exception failure = null;
        using (var context = new ApplicationContext()) using (var form = new DataMigrationForm())
        {
            LoadRequest(form, request);
            Action<Exception> failed = delegate(Exception error) { failure = error; context.ExitThread(); };
            form.Run(host.Preview(request), delegate {
                form.RefreshResults();
                form.Run(Observed(host.Execute(),progress), delegate { form.RefreshResults(); Console.WriteLine("FORM_SUMMARY: " + DataMigrationForm.Summary(request)); context.ExitThread(); }, failed);
            }, failed);
            Application.Run(context);
        }
        if (failure != null) throw failure;
    }
    private static void Make(ProbeSession session, object app, string path, int format, string sheetName, Action<object, object> populate)
    {
        using (var refs = session.References())
        {
            dynamic books = refs.Take(((dynamic)app).Workbooks); object created = null; bool closed = false;
            try
            {
                created = session.Own((object)books.Add(), delegate { if (!closed) { ((dynamic)created).Close(false); closed = true; } });
                dynamic book = created; dynamic sheets = refs.Take(book.Worksheets); object sheet = refs.Take(sheets.Item(1));
                ((dynamic)sheet).Name = sheetName; populate(created, sheet); book.SaveAs(path, format);
                book.Close(false); closed = true;
            }
            finally { if (!closed && created != null) { ((dynamic)created).Close(false); closed = true; } }
        }
    }
    private static void Cell(ProbeSession session, object sheet, string address, object value, bool formula)
    {
        using (var refs = session.References())
        {
            dynamic cell = refs.Take(((dynamic)sheet).Range[address]);
            if (formula) cell.Formula = value; else { if (value is string) cell.NumberFormat = "@"; cell.Value2 = value; }
        }
    }
    private static void PickerChecks(object application, string source)
    {
        string hash = DataMigrationHost.Digest(source);
        using (var host = new DataMigrationHost(application))
        {
            Check(host.PickSourceRange(source, "源表", "", s => ((dynamic)s).Range["B1:C3"]) == "B1:C3", "WPS source picker validates native range identity and returns coordinates");
        }
        using (var host = new DataMigrationHost(application)) Check(host.PickSourceRange(source, "源表", "B1:C3", s => false) == null, "WPS source picker cancellation returns no replacement");
        Check(DataMigrationHost.Digest(source) == hash, "source picker preserves original file bytes");
        Check(!Directory.GetFiles(Path.GetDirectoryName(source), ".xy-migration-read-*").Any(), "source picker and cancellation remove their disposable read copies");
    }

    private static void CheckInstalledBackgroundBuild()
    {
        string identity = typeof(Connect).Assembly.Location;
        string manifest;
        using (var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\Excel\Addins\Excel_Iterate"))
            manifest = key == null ? null : key.GetValue("Manifest") as string;
        Uri deployed = null;
        Check(manifest != null && Uri.TryCreate(manifest.Split('|')[0], UriKind.Absolute, out deployed) && deployed.IsFile,
            "真实后台探针使用当前登记的 Excel-Iterate 安装");
        string installed = Path.Combine(Path.GetDirectoryName(deployed.LocalPath), Path.GetFileName(identity));
        Check(File.Exists(installed) && DataMigrationHost.Digest(installed) == DataMigrationHost.Digest(identity),
            "已安装的加载项 DLL 与探针引用的本次构建逐字节一致");
    }

    private static T Named<T>(Control owner, string name) where T : Control
    { return (T)owner.Controls.Find(name, true).Single(); }

    private static void RunPathListCopy(DataMigrationForm form)
    {
        var flags = BindingFlags.Static | BindingFlags.NonPublic;
        // The foreground production route can be tested without replacing the user's installed add-in.
        typeof(Connect).GetMethod("PreviewPlan", flags).Invoke(null, new object[] { form, false });
        while (form.Running) { Application.DoEvents(); System.Threading.Thread.Sleep(12); }
        Check(ActionButton(form, "执行复制").Enabled, "实际工作簿预检通过");
        using (var consent = new Timer { Interval = 40 })
        {
            consent.Tick += delegate
            {
                var prompt = Application.OpenForms.OfType<UiMessageForm>().FirstOrDefault();
                if (prompt != null) prompt.Positive.PerformClick();
            };
            consent.Start();
            typeof(Connect).GetMethod("ExecutePlan", flags).Invoke(null, new object[] { form, false });
            while (form.Running) { Application.DoEvents(); System.Threading.Thread.Sleep(12); }
        }
    }

    private static void ImportPathRange(DataMigrationForm form, string manifest, string address, bool target, MigrationPair group, bool pool)
    {
        form.OpenPathList(target, group, pool);
        Named<ComboBox>(form, "pathListWorkbook").Text = manifest;
        Named<TextBox>(form, "pathListAddress").Text = address;
        Named<Button>(form, "pathListRetry").PerformClick();
        var accept = Named<Button>(form, "pathListAccept");
        Check(accept.Enabled, "可导入 " + address);
        accept.PerformClick();
    }

    // This standalone probe loads its own add-in assembly. Never read, set or
    // replace the host's signed-in user or touch the shared credential file.
    private static void PrepareRibbonFixture(ProbeSession session)
    {
        var field = typeof(AddinAccount).GetField("current", BindingFlags.Static | BindingFlags.NonPublic);
        if (field.GetValue(null) != null) throw new InvalidOperationException("Expected an isolated probe process.");
        session.OnClose(() => field.SetValue(null, null));
        field.SetValue(null, new AddinLocalState { Token = "local-fixture", VerifiedTicks = DateTime.UtcNow.Ticks });
    }

    private static void PathListRun(ProbeSession session, object application, string[] args)
    {
        PrepareRibbonFixture(session);
        if (args.Length == 5)
        {
            string before = DataMigrationHost.Digest(args[2]);
            using (var host = new DataMigrationHost(application))
            {
                var rows = host.ReadManifest(args[2], args[3], args[4]);
                MigrationPathList.Validate(rows, host.Sheets);
                Console.WriteLine("MANIFEST: " + args[3] + "!" + args[4] + " cells=" + rows.Count + " readable=" + rows.Count(c => c.Ready)
                    + " unavailable=" + rows.Count(c => !c.Ready));
                foreach (var row in rows.Where(c => !c.Ready)) Console.WriteLine("UNAVAILABLE: " + row.Address + " " + row.Error);
                Check(rows.Count > 0 && rows.Select(c => c.Address).Distinct().Count() == rows.Count, "清单全部源坐标保留且唯一");
            }
            Check(DataMigrationHost.Digest(args[2]) == before, "真实路径清单只读核对后摘要一致");
        }

        var sources = new[] { session.Output("！01-测试源.xlsx"), session.Output("缺失的源.xlsx"), session.Output("！03-测试源.xlsx") };
        var targets = Enumerable.Range(1, 3).Select(i => session.Output("目标 " + i + ".xlsx")).ToArray();
        Make(session, application, sources[0], 51, "明细", delegate(object book, object sh)
        {
            Cell(session, sh, "A1", 11.0, false);
            Cell(session, sh, "F1", 0.0, false);
            Cell(session, sh, "D1", "=F1*10", true);
            Cell(session, sh, "G2", 3.0, false); Cell(session, sh, "H2", Path.GetFileName(targets[2]), false);
            Cell(session, sh, "G3", 1.0, false); Cell(session, sh, "H3", Path.GetFileName(targets[0]), false);
        });
        Make(session, application, sources[2], 51, "明细", (b, sh) => Cell(session, sh, "A1", 33.0, false));
        foreach (string target in targets) Make(session, application, target, 51, "明细", (b, sh) => Cell(session, sh, "B2", 7.0, false));
        string manifest = session.Output("路径清单.xlsx");
        Make(session, application, manifest, 51, "外部链接", delegate(object book, object sh)
        {
            for (int i = 0; i < 3; i++)
            {
                Cell(session, sh, "A" + (3 + i), i == 0 ? "=\"" + sources[i] + "\"" : sources[i], i == 0);
                Cell(session, sh, "B" + (3 + i), targets[i], false);
                Cell(session, sh, "C" + (3 + i), sources[i == 1 ? 0 : i], false);
            }
        });
        var original = targets.Select(DataMigrationHost.Digest).ToArray();
        using (var refs = session.References())
        {
            dynamic books = refs.Take(((dynamic)application).Workbooks);
            object opened = books.Open(manifest, 0, true);
            session.Own(opened, delegate { ((dynamic)opened).Close(false); });
            dynamic sheet = refs.Take(((dynamic)opened).ActiveSheet);
            dynamic range = refs.Take(sheet.Range["A3:A5"]); range.Select();
            var previous = Connect.HostApplication;
            var previousBackupChoice = DataMigrationForm.BackupChoiceOverride;
            Connect.HostApplication = application;
            DataMigrationForm.BackupChoiceOverride = (f, p) => Path.Combine(session.DirectoryPath, "chosen-backups");
            try
            {
                new Connect().OnDataMigration(null);
                var form = (DataMigrationForm)MigrationForm();
                form.ShowPage(0);
                var addSource = Named<Button>(form, "migrationImportmigrationSources");
                addSource.PerformClick();
                Named<Button>(form,"pathListCurrent").PerformClick();
                var grid = Named<DataGridView>(form,"pathListPreview");
                Check(grid.Rows.Count == 3 && Equals(grid.Rows[0].Cells["path"].Value,sources[0]) &&
                    Convert.ToString(grid.Rows[1].Cells["state"].Value).Contains("找不到"), "当前选区读取公式路径并标出中间缺失文件");
                Check(!Named<Button>(form,"pathListAccept").Enabled, "异常需修正或明确跳过");
                grid.Rows[1].Cells["path"].Value = sources[0];
                grid.EndEdit();
                Check(Named<Button>(form,"pathListAccept").Enabled, "手工改正路径后即时核对通过");
                form.Close();
                Check(form.Sources.Rows.Count == 1 && form.SourceBooks.Count == 1 && form.SourceBooks[0].Path == manifest, "右上角 × 返回主界面并保留原配置");
                addSource.PerformClick(); Named<Button>(form,"pathListCurrent").PerformClick();
                Named<Button>(form,"pathListSkipErrors").PerformClick(); Named<Button>(form,"pathListAccept").PerformClick();
                Check(form.Sources.Rows.Count == 3 && form.SourceBooks.Count == 2, "正常源与跳过行保留，清单默认行已复用");
                form.ShowPage(1); Named<Button>(form,"migrationImportmigrationTargets").PerformClick();
                Named<ComboBox>(form,"pathListWorkbook").Text = manifest;
                Named<TextBox>(form,"pathListAddress").Text = "B3:B5";
                Named<Button>(form,"pathListRetry").PerformClick();
                Check(Named<DataGridView>(form,"pathListPreview").Rows.Count == 3, "指定清单、工作表与目标地址");
                Named<Button>(form,"pathListAccept").PerformClick();
                foreach (DataGridViewRow row in form.Sources.Rows) row.Cells["range"].Value = "A1";
                foreach (DataGridViewRow row in form.Targets.Rows) row.Cells["range"].Value = "B2";
                var planned = form.BuildPlan();
                Check(planned.Mappings.Count == 2 && planned.Mappings[0].TargetPath == targets[0] && planned.Mappings[1].TargetPath == targets[2], "缺失的第二对没有使第三家公司前移");
                RunPathListCopy(form);
                Check(form.RestorableCount == 2, "两个目标提交并留下备份");
                for (int i = 0; i < 3; i++)
                    Check(Convert.ToDouble(MigrationSheetSnapshot.Load(targets[i],"明细").Value(2,2)) == new double[] {11,7,33}[i],
                        "磁盘重开目标 " + (i + 1) + " 检查 B2");
                Check(DataMigrationHost.Digest(targets[1]) == original[1],"跳过的公司原件逐字节保留");
                form.RestoreTargets(false);
                Check(targets.Select(DataMigrationHost.Digest).SequenceEqual(original),"还原后所有目标与原始摘要相同");
                form.Close();

                ((dynamic)opened).Activate();
                new Connect().OnDataMigration(null);
                form = (DataMigrationForm)MigrationForm();
                var group = form.PairItems().Single();
                ImportPathRange(form, manifest, "C3:C5", false, group, false);
                ImportPathRange(form, manifest, "B3:B5", true, group, false);
                form.Sources.Rows[0].Cells["range"].Value = "A1";
                form.Targets.Rows[0].Cells["range"].Value = "B2";
                Check(form.PairItems().Count == 1 && form.SourceBooks.Count == 2 && group.Source.Books.Count == 3,
                    "行内清单使用两个不同源文件并保留三次引用");
                RunPathListCopy(form);
                Check(targets.Select(path => Convert.ToDouble(MigrationSheetSnapshot.Load(path, "明细").Value(2,2))).SequenceEqual(new double[] {11,11,33}),
                    "重复源路径分别写入第一和第二个目标");
                form.RestoreTargets(false);
                Check(targets.Select(DataMigrationHost.Digest).SequenceEqual(original), "重复路径复制后还原三个原件");
                form.Close();

                ((dynamic)opened).Activate();
                new Connect().OnDataMigration(null);
                form = (DataMigrationForm)MigrationForm();
                ImportPathRange(form, manifest, "A3", false, null, false);
                var source = form.PairItems().Single().Source;
                form.Sources.Rows[0].Cells["range"].Value = "D1";
                form.SetTrigger(source, new MigrationTrigger { Cell = "F1", Values = "G2:G3", NameColumn = "H" });
                ImportPathRange(form, manifest, "B3:B5", true, null, true);
                Check(source.Trigger.Rows.Select(row => row.Path).SequenceEqual(new[] { targets[2], targets[0] }),
                    "逐行重算从清单目标池按文件名逆序匹配");
                form.ApplySheet(form.PairItems().Single(), true, "明细");
                form.Targets.Rows[0].Cells["range"].Value = "B2";
                RunPathListCopy(form);
                Check(targets.Select(path => Convert.ToDouble(MigrationSheetSnapshot.Load(path, "明细").Value(2,2))).SequenceEqual(new double[] {10,7,30}),
                    "逐行重算公式结果写入对应公司，未匹配文件保留原值");
                form.RestoreTargets(false);
                Check(targets.Select(DataMigrationHost.Digest).SequenceEqual(original), "逐行重算后还原目标原件");
                form.Close();
            }
            finally { DataMigrationForm.BackupChoiceOverride = previousBackupChoice; Connect.CloseDataMigrationForm(); Connect.HostApplication = previous; }
        }
        foreach (string file in Directory.GetFiles(session.DirectoryPath,"*",SearchOption.AllDirectories)) session.TrackFile(file);
    }

    [STAThread] private static int Main(string[] args)
    {
        Console.OutputEncoding = new UTF8Encoding(false);
        if (args.Length == 1 && (args[0] == "--background-buttons" || args[0] == "--background-values"))
        {
            try
            {
                CheckInstalledBackgroundBuild();
                IntPtr foreground = GetForegroundWindow();
                bool valuesOnly = args[0] == "--background-values";
                int samples = 0, changed = 0;
                DrainPumped(MigrationBackgroundSession.Run(app => BackgroundButtons(app, valuesOnly), System.Threading.CancellationToken.None),
                    delegate { samples++; if (GetForegroundWindow() != foreground) changed++; });
                if (foreground != IntPtr.Zero)
                    Check(changed == 0 && GetForegroundWindow() == foreground,
                        "输入桌面在真实 WPS 预检与复制期间保持原前台窗口，采样=" + samples + "，变化=" + changed);
                return 0;
            }
            catch (Exception error) { Console.WriteLine("FAIL: " + error); return 1; }
        }
        if (args.Length == 1 && args[0] == "--background-notification")
        {
            try { return CheckWindowsNotification(); }
            catch (Exception error) { Console.WriteLine("FAIL: " + error); return 1; }
        }
        bool pathList = (args.Length == 2 || args.Length == 5) && args[0] == "--path-list";
        using (var session = pathList
            ? new ProbeSession("excel-iterate-path-list", Path.GetFullPath(args[1]), Console.WriteLine, Marshal.IsComObject, value => Marshal.ReleaseComObject(value))
            : new ProbeSession("data-migration-live"))
        {
            int code = 1;
            try
            {
                object application = session.Take(ProbeSession.Connect(new[] { "KET.Application", "et.Application" }, false));
                if (application == null) { Console.WriteLine("SKIP: WPS 表格 COM 不可用。"); return session.Finish(2); }
                dynamic app = application;
                Console.WriteLine("HOST: " + app.Name + " " + app.Version + " PATH=" + app.Path);
                object originalBook = null, originalSheet = null;
                try { originalBook = session.Take(app.ActiveWorkbook); originalSheet = session.Take(app.ActiveSheet); } catch { }
                session.OnClose(delegate { if (originalBook != null) ((dynamic)originalBook).Activate(); if (originalSheet != null) ((dynamic)originalSheet).Activate(); });
                object visible = app.Visible;
                session.Override(() => (object)app.Visible, value => app.Visible = (dynamic)value, visible, "Visible");
                session.Override(() => (object)app.DisplayAlerts, value => app.DisplayAlerts = (dynamic)value, false, "DisplayAlerts");
                session.Override(() => (object)app.ScreenUpdating, value => app.ScreenUpdating = (dynamic)value, false, "ScreenUpdating");
                session.Override(() => (object)app.EnableEvents, value => app.EnableEvents = (dynamic)value, false, "EnableEvents");
                if (pathList) { PathListRun(session, application, args); return session.Finish(0); }
                if (args.Length == 0 || (args.Length == 1 && (args[0] == "--quiet-replace" || args[0] == "--quiet-replace-ui")))
                {
                    // Represent the visible user workbook which owns the add-in
                    // dialog. No real user document is used as the test host.
                    string parking = session.Output("静默迁移_宿主测试.xlsx");
                    using (var focus = new MigrationWindowScope(application))
                    {
                        Make(session, application, parking, 51, "宿主", delegate(object b, object s) { Cell(session, s, "A1", "WPS 静默迁移测试宿主", false); });
                        using (var references = session.References())
                        {
                            dynamic books = references.Take(app.Workbooks); object opened = books.Open(parking, 0, true);
                            session.Own(opened, delegate { ((dynamic)opened).Close(false); });
                            MigrationWindowScope.SetOwnedVisible(opened, true);
                        }
                    }
                }
                if ((args.Length==4&&(args[0]=="--repro"||args[0]=="--diagnose"))||(args.Length==5&&args[0]=="--repair")) { Reproduce(session, application, args); return session.Finish(0); }
                string third = session.Output("第三方.xlsx"), source = session.Output("源.xlsx");
                Make(session, application, third, 51, "明细", delegate(object book, object sheet) { Cell(session, sheet, "A1", 37.0, false); });
                Make(session, application, source, 51, "源表", delegate(object book, object sheet)
                {
                    Cell(session, sheet, "A1", 10.0, false);
                    // Declare the name before its first formula use; WPS otherwise
                    // serializes the unresolved identifier as _xleta.Rate.
                    using (var refs = session.References())
                    {
                        dynamic names = refs.Take(((dynamic)book).Names); refs.Take(names.Add("Rate", "='源表'!$A$1", true));
                    }
                    string external = "'" + Path.Combine(Path.GetDirectoryName(third), "[" + Path.GetFileName(third) + "]明细").Replace("'", "''") + "'!A1";
                    Cell(session, sheet, "B1", "=A1+$A$1+" + external + "+Rate", true);
                    Cell(session, sheet, "C1", "=普通文本", false); Cell(session, sheet, "B2", 123.5, false);
                    using (var refs = session.References())
                    {
                        dynamic merge = refs.Take(((dynamic)sheet).Range["B3:C3"]); merge.Merge(); merge.Value2 = "合并标题";
                        dynamic font = refs.Take(merge.Font); font.Bold = true; font.Color = 255;
                        dynamic fill = refs.Take(merge.Interior); fill.Color = 15658734;
                    }
                });
                PickerChecks(application, source);
                if (args.Length == 1 && args[0] == "--picker") return session.Finish(0);
                if (args.Length == 1 && args[0] == "--picker-ui")
                {
                    session.Override(() => (object)app.Visible, value => app.Visible = (dynamic)value, true, "picker visibility");
                    session.Override(() => (object)app.ScreenUpdating, value => app.ScreenUpdating = (dynamic)value, true, "picker redraw");
                    string originalHash = DataMigrationHost.Digest(source);
                    using (var host = new DataMigrationHost(application))
                    {
                        string picked = host.PickSourceRange(source, "源表", "", null);
                        Console.WriteLine("MOUSE_SELECTION: " + picked);
                        Check(picked == "B1:C3", "native mouse drag and OK return B1:C3");
                        Check(host.PickSourceRange(source, "源表", picked, null) == null, "native cancel keeps the existing address available");
                    }
                    Check(DataMigrationHost.Digest(source) == originalHash && !Directory.GetFiles(session.DirectoryPath, ".xy-migration-read-*").Any(), "native mouse selection and cancel leave originals intact and remove own copies");
                    return session.Finish(0);
                }
                if (args.Length == 1 && args[0] == "--links")
                {
                    const int linkRows = 1453, linkColumns = 21;
                    string linkSource = session.Output("链接性能源.xlsx"), linkTarget = session.Output("链接性能目标.xlsx");
                    Make(session, application, linkSource, 51, "Notes", delegate(object b, object s)
                    {
                        using (var refs = session.References())
                        {
                            dynamic sheet = s;
                            var values = new object[linkRows, linkColumns];
                            for (int r = 0; r < linkRows; r++) for (int c = 0; c < linkColumns; c++) values[r, c] = c == 0 ? (object)(r + 1) : "v" + (r + 1) + "_" + (c + 1);
                            dynamic area = refs.Take(sheet.Range["A1:U" + linkRows]); area.Value2 = values;
                            Cell(session, s, "B2", "=A2*2", true);
                            Cell(session, s, "C3", "=普通文本", false);
                            dynamic merge = refs.Take(sheet.Range["D5:E6"]); merge.Merge(); merge.Value2 = "合并块";
                            // Contiguous horizontal merges as in real audit Notes sheets.
                            foreach (string adj in new[] { "A31:C31", "D31:F31", "G31:I31", "J31:L31" })
                            { dynamic m = refs.Take(sheet.Range[adj]); m.Merge(); m.Value2 = adj; }
                        }
                    });
                    Make(session, application, linkTarget, 51, "Notes", delegate(object b, object s)
                    {
                        Cell(session, s, "A1", "保留", false);
                        using (var refs = session.References())
                        {
                            dynamic sheet = s;
                            string[] formats = { "0.00", "#,##0", "0%", "General" };
                            for (int c = 0; c < 7; c++)
                            {
                                dynamic first = refs.Take(sheet.Range[CellAddress.Name(2, 48 + c * 22)]); first.NumberFormat = "@";
                                for (int col = 1; col < linkColumns; col++)
                                { dynamic colRange = refs.Take(sheet.Range[CellAddress.Name(2, 48 + c * 22 + col) + ":" + CellAddress.Name(20, 48 + c * 22 + col)]); colRange.NumberFormat = formats[col % formats.Length]; }
                            }
                        }
                    });
                    var linkTargets = new List<MigrationTarget>();
                    for (int c = 0; c < 7; c++) linkTargets.Add(new MigrationTarget { Path = linkTarget, Sheet = "Notes", Start = CellAddress.Name(2, 48 + c * 22) });
                    var linkRequest = new MigrationRequest { SourcePath = linkSource, SourceSheet = "Notes", SourceRange = "A1:U" + linkRows, PasteLinks = true, Targets = linkTargets };
                    var previewClock = System.Diagnostics.Stopwatch.StartNew();
                    using (var host = new DataMigrationHost(application))
                    {
                        Drain(host.Preview(linkRequest));
                        previewClock.Stop();
                        foreach (var target in linkTargets) Check(target.Ready, "整块粘贴链接预检通过：" + target.Error);
                        Console.WriteLine("LINKS_PREVIEW_MS=" + previewClock.ElapsedMilliseconds + " for 7×" + (linkRows * linkColumns) + " cells");
                        host.Keep();
                        var executeClock = System.Diagnostics.Stopwatch.StartNew();
                        Drain(host.ExecuteKept());
                        executeClock.Stop();
                        Console.WriteLine("LINKS_EXECUTE_MS=" + executeClock.ElapsedMilliseconds);
                    }
                    foreach (var target in linkTargets) { Check(target.Status == "成功", "整块粘贴链接执行成功：" + target.Error); if (target.Output.Length > 0) session.TrackFile(target.Output); }
                    using (var refs = session.References())
                    {
                        dynamic books = refs.Take(app.Workbooks), book = refs.Take(books.Open(linkTargets[0].Output, 0, true));
                        try
                        {
                            dynamic sheet = refs.Take(book.Worksheets.Item("Notes"));
                            dynamic anchor = refs.Take(sheet.Range["AV2"]), follower = refs.Take(sheet.Range["AY7"]), merged = refs.Take(sheet.Range["AY6"]), linked = refs.Take(sheet.Range["BP1454"]);
                            Check(Convert.ToString(anchor.Formula).EndsWith("!$A$1") && Convert.ToString(anchor.NumberFormat) == "General", "文本格式目标格写入真实链接并恢复常规格式");
                            Check(Convert.ToString(merged.Formula).EndsWith("!$D$5") && !(bool)follower.HasFormula && follower.Value2 == null, "合并区仅锚点有链接、从属格保持空白");
                            Check(Convert.ToString(linked.Formula).EndsWith("!$U$1453"), "链接覆盖整块右下角");
                        }
                        finally { book.Close(false); }
                    }
                    return session.Finish(0);
                }
                var targets = new List<MigrationTarget>();
                foreach (var pair in new[] { Tuple.Create(".xlsx", 51), Tuple.Create(".xlsm", 52), Tuple.Create(".xls", 56), Tuple.Create(".et", -4143) })
                {
                    string target = session.Output("目标" + pair.Item1);
                    Make(session, application, target, pair.Item2, "目标表", delegate(object book, object sheet)
                    {
                        Cell(session, sheet, "A1", 20.0, false); Cell(session, sheet, "A100", 30.0, false); Cell(session, sheet, "B100", "原内容", false);
                        using (var refs = session.References()) { dynamic cell = refs.Take(((dynamic)sheet).Range["B100"]); cell.ColumnWidth = 19; cell.RowHeight = 24; }
                    });
                    targets.Add(new MigrationTarget { Path = target, Sheet = "目标表", Start = "B100" });
                }
                var hashes = targets.Select(t => t.Path).Concat(new[] { source, third }).ToDictionary(p => p, DataMigrationHost.Digest);
                DataMigrationHost.DiagnosticRootOverride = Path.Combine(session.DirectoryPath, "diagnostics");
                using (var host = new DataMigrationHost(application))
                {
                    Drain(host.Preview(new MigrationRequest { SourcePath = source, SourceSheet = "源表", SourceRange = "B1:C3", Targets = targets }));
                    foreach (var target in targets) Check(target.Ready, "预检 " + Path.GetExtension(target.Path) + ": " + target.Error);
                    Drain(host.Execute());
                    foreach (var target in targets)
                    {
                        Check(target.Status == "成功" && File.Exists(target.Output), "迁移并重开校验 " + Path.GetExtension(target.Path) + ": " + target.Error);
                        session.TrackFile(target.Output);
                    }
                }
                foreach (var pair in hashes) Check(DataMigrationHost.Digest(pair.Key) == pair.Value, "原文件摘要不变：" + Path.GetFileName(pair.Key));
                if (args.Length == 1 && (args[0] == "--quiet-replace" || args[0] == "--quiet-replace-ui"))
                {
                    int baseline; using (var references = session.References()) { dynamic books = references.Take(app.Workbooks); baseline = Convert.ToInt32(books.Count); }
                    int peak = baseline; bool hidden = true;
                    Action<MigrationProgress> inspect = delegate(MigrationProgress step)
                    {
                        using (var references = session.References())
                        {
                            dynamic books = references.Take(app.Workbooks); int total = Convert.ToInt32(books.Count); peak = Math.Max(peak, total);
                            for (int i = 1; i <= total; i++)
                            {
                                dynamic book = references.Take(books.Item(i)); string path = Convert.ToString(book.FullName);
                                if (!path.StartsWith(session.DirectoryPath + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) || !Path.GetFileName(path).StartsWith(".xy-migration-")) continue;
                                dynamic windows = references.Take(book.Windows);
                                for (int j = 1; j <= Convert.ToInt32(windows.Count); j++) { dynamic window = references.Take(windows.Item(j)); hidden &= !(bool)window.Visible; }
                            }
                        }
                    };
                    var replacement = new MigrationRequest { SourcePath = source, SourceSheet = "源表", SourceRange = "B1:C3", Targets = targets, ReplaceTargets = true };
                    using (var host = new DataMigrationHost(application))
                    {
                        if (args[0] == "--quiet-replace-ui") InteractiveRun(application, host, replacement, inspect);
                        else
                        {
                        DrainPumped(Observed(host.Preview(replacement), inspect));
                        foreach (var target in targets) Check(target.Ready, "覆盖模式预检 " + Path.GetExtension(target.Path) + ": " + target.Error);
                        DrainPumped(Observed(host.Execute(), inspect));
                        }
                    }
                    Check(hidden && peak <= baseline + 2, "临时工作簿在每个消息泵让步点隐藏，数量不随目标数增长；峰值=" + peak);
                    foreach (var target in targets)
                    {
                        Check(target.Status == "成功" && target.Output == target.Path && File.Exists(target.Backup), "原文件已更新并保留恢复版本 " + Path.GetExtension(target.Path) + ": " + target.Error);
                        Check(DataMigrationHost.Digest(target.Backup) == hashes[target.Path], "恢复版本字节匹配迁移前目标 " + Path.GetExtension(target.Path));
                        session.TrackFile(target.Backup);
                        using (var references = session.References())
                        {
                            dynamic books = references.Take(app.Workbooks), book = references.Take(books.Open(target.Path, 0, true));
                            try
                            {
                                dynamic sheets = references.Take(book.Worksheets), sheet = references.Take(sheets.Item("目标表")), cell = references.Take(sheet.Range["B100"]);
                                dynamic windows = references.Take(book.Windows), window = references.Take(windows.Item(1));
                                Check((bool)window.Visible && Convert.ToString(cell.Formula).Contains("A100"), "目标原文件重开可见，公式已迁移 " + Path.GetExtension(target.Path));
                            }
                            finally { book.Close(false); }
                        }
                    }
                    Check(DataMigrationHost.Digest(source) == hashes[source] && DataMigrationHost.Digest(third) == hashes[third], "覆盖模式仍不修改源文件与第三方来源");
                    foreach (string file in Directory.GetFiles(session.DirectoryPath, "*", SearchOption.AllDirectories)) session.TrackFile(file);
                    return session.Finish(0);
                }
                if (args.Length == 1)
                {
                    string imported = session.Output("生成器测试源.xlsx"), targetPath = session.Output("生成器目标.xlsx");
                    File.Copy(Path.GetFullPath(args[0]), imported, false);
                    string importedHash = DataMigrationHost.Digest(imported); int bookCount;
                    using (var refs = session.References()) { dynamic books = refs.Take(app.Workbooks); bookCount = Convert.ToInt32(books.Count); }
                    using (var host = new DataMigrationHost(application)) Check(host.Sheets(imported).SequenceEqual(new[] { "迁移源", "辅助明细" }), "直接读取生成器测试源的表名");
                    using (var refs = session.References()) { dynamic books = refs.Take(app.Workbooks); Check(Convert.ToInt32(books.Count) == bookCount, "选择源文件不打开或关闭宿主工作簿"); }
                    var generatedTargets = new List<MigrationTarget>(); var generatedHashes = new Dictionary<string, string>();
                    foreach (string generatedPath in new[] { targetPath, session.Output("生成器目标 (2).xlsx") })
                    {
                        Make(session, application, generatedPath, 51, "目标表", delegate(object book, object sheet)
                        {
                            Cell(session, sheet, "C6", 10.0, false);
                            using (var refs = session.References()) { dynamic sheets = refs.Take(((dynamic)book).Worksheets); object auxiliary = refs.Take(sheets.Add()); ((dynamic)auxiliary).Name = "辅助明细"; Cell(session, auxiliary, "B2", 100.0, false); }
                        });
                        generatedHashes[generatedPath] = DataMigrationHost.Digest(generatedPath);
                        generatedTargets.Add(new MigrationTarget { Path = generatedPath, Sheet = "目标表", Start = "B100" });
                    }
                    session.Override(() => (object)app.EnableEvents, value => app.EnableEvents = (dynamic)value, true, "generated source form events");
                    using (var host = new DataMigrationHost(application))
                    {
                        RunFormBatch(host, new MigrationRequest { SourcePath = imported, SourceSheet = "迁移源", SourceRange = "B5:I22", Targets = generatedTargets });
                        foreach (var target in generatedTargets)
                        {
                            Check(target.Status == "成功", "正式窗口消息泵完成两个目标的 144 格迁移与重开校验：" + target.Error);
                            if (target.Output.Length > 0) session.TrackFile(target.Output);
                            using (var refs = session.References())
                            {
                                dynamic books = refs.Take(app.Workbooks); dynamic result = refs.Take(books.Open(target.Output, 0, true));
                                try
                                {
                                    dynamic outputSheet = refs.Take(result.ActiveSheet), header = refs.Take(outputSheet.Range["B100"]), formula = refs.Take(outputSheet.Range["D101"]), date = refs.Take(outputSheet.Range["D113"]);
                                    Check(Convert.ToString(outputSheet.Name) == "目标表" && Convert.ToString(header.Value2) == "测试项目" && Convert.ToString(formula.Formula) == "=C101", "重新打开结果显示目标表且包含标题和实际公式");
                                    Check(Convert.ToDouble(date.Value2) == new DateTime(2026, 10, 29).ToOADate() && Convert.ToString(date.Text) == "2026-10-29", "ISO 日期迁移后仍为正确日历日期而非 1905 年");
                                    Check(Path.GetFileName(target.Output).StartsWith(Path.GetFileNameWithoutExtension(target.Path) + "_复制结果", StringComparison.Ordinal), "中文正式结果文件名保留目标原名");
                                    dynamic windows = refs.Take(result.Windows), window = refs.Take(windows.Item(1));
                                    Check(Convert.ToInt32(window.ScrollRow) == 100, "重新打开结果直接显示迁移位置而非空白 A1");
                                }
                                finally { result.Close(false); }
                            }
                        }
                        Check(generatedTargets.Select(t => t.Output).Distinct().Count() == 2, "两个目标生成两个独立结果副本");
                    }
                    Check(DataMigrationHost.Digest(imported) == importedHash && generatedHashes.All(p => DataMigrationHost.Digest(p.Key) == p.Value), "生成器样本原文件摘要不变");
                    var circular = new MigrationTarget { Path = targetPath, Sheet = "目标表", Start = "A1" };
                    using (var host = new DataMigrationHost(application))
                    {
                        Drain(host.Preview(new MigrationRequest { SourcePath = imported, SourceSheet = "迁移源", SourceRange = "B5:I22", Targets = new List<MigrationTarget> { circular } }));
                        Check(!circular.Ready && circular.Error.Contains("C4") && circular.Error.Contains("自身") && circular.Output.Length == 0, "A1 起点引入直接自引用时预检明确阻止，未生成结果");
                    }
                    string reversedPath = session.Output("逆序范围目标.xlsx");
                    Make(session, application, reversedPath, 51, "目标表", delegate(object book, object sheet) { Cell(session, sheet, "C6", 100.0, false); Cell(session, sheet, "B5", 40.0, false); });
                    var reversed = new MigrationTarget { Path = reversedPath, Sheet = "目标表", Start = "C17" };
                    using (var host = new DataMigrationHost(application))
                    {
                        RunFormBatch(host, new MigrationRequest { SourcePath = imported, SourceSheet = "迁移源", SourceRange = "D21", Targets = new List<MigrationTarget> { reversed } });
                        Check(reversed.Status == "成功", "WPS 将逆序范围改为 B5:$C$6 后仍通过等价核验：" + reversed.Error);
                        if (reversed.Output.Length > 0) session.TrackFile(reversed.Output);
                    }
                }
                using (var form = new DataMigrationForm()) Check(!form.Visible, "真实宿主存在时构造窗口不自动运行迁移");
                // Every file under this unique fixture directory was generated by
                // this session; TrackFile still enforces the cleanup boundary.
                foreach (string file in Directory.GetFiles(session.DirectoryPath, "*", SearchOption.AllDirectories)) session.TrackFile(file);
                Console.WriteLine("PASS: four WPS file formats; UI focus and mouse interaction still require manual acceptance."); code = 0;
            }
            catch (Exception error) { Console.WriteLine("FAIL: " + error); }
            finally { DataMigrationHost.DiagnosticRootOverride = null; }
            return session.Finish(code);
        }
    }
}
