using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// 功能：Excel-Iterate → 操作 → 簿表工具 → 另存簿表
namespace Excel_Iterate
{
    public partial class Connect
    {
        private static SaveSheetsAsForm saveSheetsAsForm;

        public void OnSaveSheetsAs(object control)
        {
            if (!AddinAccount.IsLoggedIn) return;
            if (saveSheetsAsForm != null && !saveSheetsAsForm.IsDisposed) { Ui.Raise(saveSheetsAsForm); return; }
            if (_busy) return;
            WorkbookToolSources sources = null;
            try
            {
                if (!EnsureApplication()) throw new InvalidOperationException("请先打开 WPS 表格。");
                sources = new WorkbookToolSources(_app);
                var form = new SaveSheetsAsForm(sources, BeginWorkbookTool, EndWorkbookTool);
                sources = null;
                saveSheetsAsForm = form;
                form.FormClosed += delegate { saveSheetsAsForm = null; };
                ShowFileForm(form);
            }
            catch (Exception error)
            {
                if (sources != null) sources.Dispose();
                if (saveSheetsAsForm != null) { saveSheetsAsForm.Dispose(); saveSheetsAsForm = null; }
                Log("另存簿表：" + error);
                UiDialog.Show(error.Message, "另存簿表", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private static void CloseSaveSheetsAsForm()
        { if (saveSheetsAsForm != null && !saveSheetsAsForm.IsDisposed) saveSheetsAsForm.Close(); }

        public IPictureDisp GetImage_btnSaveSheetsAs(object control)
        { return GetButtonImageCore("btnSaveSheetsAs"); }
    }
}
