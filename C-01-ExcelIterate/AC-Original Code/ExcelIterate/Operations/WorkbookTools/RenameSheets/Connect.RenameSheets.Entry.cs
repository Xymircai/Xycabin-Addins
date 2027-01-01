using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// 功能：Excel-Iterate → 操作 → 簿表工具 → 命名簿表
namespace Excel_Iterate
{
    public partial class Connect
    {
        private static RenameSheetsForm renameSheetsForm;

        public void OnRenameSheets(object control)
        {
            if (!AddinAccount.IsLoggedIn) return;
            if (renameSheetsForm != null && !renameSheetsForm.IsDisposed) { Ui.Raise(renameSheetsForm); return; }
            if (_busy) return;
            WorkbookToolSources sources = null;
            try
            {
                if (!EnsureApplication()) throw new InvalidOperationException("请先打开 WPS 表格。");
                sources = new WorkbookToolSources(_app);
                string recovery = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    typeof(Connect).Assembly.GetName().Name, "WorksheetNameRecovery");
                var form = new RenameSheetsForm(sources, new RenameSheetsHost(sources, recovery), BeginWorkbookTool, EndWorkbookTool);
                sources = null;
                renameSheetsForm = form;
                form.FormClosed += delegate { renameSheetsForm = null; };
                ShowFileForm(form);
            }
            catch (Exception error)
            {
                if (sources != null) sources.Dispose();
                if (renameSheetsForm != null) { renameSheetsForm.Dispose(); renameSheetsForm = null; }
                Log("命名簿表：" + error);
                UiDialog.Show(error.Message, "命名簿表", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private static void CloseRenameSheetsForm()
        { if (renameSheetsForm != null && !renameSheetsForm.IsDisposed) renameSheetsForm.Close(); }

        public IPictureDisp GetImage_btnRenameSheets(object control)
        { return GetButtonImageCore("btnRenameSheets"); }
    }
}
