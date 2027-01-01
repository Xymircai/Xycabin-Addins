using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// 功能：Excel-Iterate → 数据 → 筛选增强 → 按列筛选
// 控件：btnFilterColumns
namespace Excel_Iterate
{
    public partial class Connect
    {
        private const string ColumnUndoSource = "column-filter";

        public void OnFilterColumns(object control)
        {
            if (!AddinAccount.IsLoggedIn) return;
            if (_columnForm != null && !_columnForm.IsDisposed) { Ui.Raise(_columnForm); return; }
            if (_busy) return;
            _busy = true;
            ComColumnVisibilityHost host = null;
            try
            {
                if (!EnsureApplication()) throw new InvalidOperationException("请先打开 WPS 表格。");
                host = new ComColumnVisibilityHost(_app);
                var form = new ColumnFilterForm(new ColumnChoice[0]);
                ComColumnVisibilityHost bound = host;
                object application = _app;
                var timer = new Timer { Interval = 15 };
                bool reading = false;
                Action finishRead = delegate
                {
                    timer.Stop(); reading = false;
                    form.Undo.SetState(UndoState(ColumnUndoSource));
                };
                Action slice = delegate
                {
                    if (form.IsDisposed || !reading) return;
                    try
                    {
                        var list = bound.ReadSlice(12);
                        if (list == null)
                        {
                            form.Hint.Text = "正在读取表头，已读取 " + bound.ReadCount + " 列…";
                            timer.Start(); return;
                        }
                        finishRead();
                        form.Populate(list, bound.RangeDescription);
                    }
                    catch (Exception error) { finishRead(); form.Loading(false, error.Message); }
                };
                timer.Tick += delegate { timer.Stop(); slice(); };
                Action<ColumnScope> read = delegate(ColumnScope scope)
                {
                    if (reading || form.IsDisposed) return;
                    reading = true;
                    form.Undo.Enabled = false;
                    form.Loading(true, "正在读取表头…");
                    try
                    {
                        form.SetScope(bound.StartRead(scope, scope == null));
                        slice();
                    }
                    catch (Exception error) { finishRead(); form.Loading(false, error.Message); }
                };
                form.ReadRequested += read;
                form.Loading(true, "正在识别选区…");
                Ui.AfterFirstPaint(form, delegate { read(null); });
                form.PickRequested += delegate
                {
                    if (_busy || reading) return null;
                    _busy = true;
                    try
                    {
                        form.Hide();
                        return bound.Pick(form.Address.Text);
                    }
                    finally
                    {
                        _busy = false;
                        if (!form.IsDisposed) { form.Show(); Ui.Raise(form); }
                    }
                };
                string recovery = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Excel_Iterate", "ColumnRecovery");
                Action refreshUndo = delegate { if (!reading) form.Undo.SetState(UndoState(ColumnUndoSource)); };
                WorksheetUndoChanged += refreshUndo;
                refreshUndo();
                form.Undo.Click += delegate
                {
                    var undo = form.Undo.State;
                    if (undo == null || reading || _busy) return;
                    try
                    {
                        form.Hint.Text = UndoWorksheetEdit(ColumnUndoSource, undo.Id, application, recovery);
                        if (bound.HasSnapshot) form.RefreshVisibility(bound.RefreshVisibility());
                    }
                    catch (Exception error) { form.Hint.Text = error.Message; }
                };
                form.ApplyRequested += delegate(System.Collections.Generic.IList<ColumnChoice> choices)
                {
                    if (_busy || reading || !bound.HasSnapshot) return;
                    _busy = true;
                    try
                    {
                        FormulaCommandResult result = ColumnVisibilityEngine.Apply(bound, choices, recovery, recordUndo: true);
                        RememberWorksheetEdit(ColumnUndoSource, result.Undo);
                        if (!result.Failed && result.Changed > 0) form.RefreshVisibility(bound.ApplySnapshot(choices));
                        else if (result.Changed > 0) form.RefreshVisibility(bound.RefreshVisibility());
                        form.Hint.Text = result.Details;
                    }
                    catch (Exception error) { form.Hint.Text = error.Message; Log(error.Message); }
                    finally { _busy = false; }
                };
                form.Disposed += delegate
                {
                    reading = false;
                    timer.Dispose();
                    WorksheetUndoChanged -= refreshUndo;
                    if (ReferenceEquals(_columnForm, form)) _columnForm = null;
                    try { if (bound != null) bound.Dispose(); } catch (Exception ex) { Log("列筛选引用释放：" + ex.Message); }
                };
                _columnForm = form;
                IntPtr owner = GetHostWindowHandle();
                host = null; // Disposing the non-modal form releases the snapshot, including a failed Show.
                try { Ui.Present(form, owner == IntPtr.Zero ? null : new WindowWrapper(owner)); }
                catch { form.Dispose(); throw; }
            }
            catch (Exception ex) { Log("按列筛选：" + ex); UiDialog.Show(ex.Message, "按列筛选", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
            finally { if (host != null) host.Dispose(); _busy = false; }
        }

        public IPictureDisp GetImage_btnFilterColumns(object control) { return GetButtonImageCore("btnFilterColumns"); }
    }
}
