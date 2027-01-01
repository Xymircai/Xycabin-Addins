using System;
using System.Windows.Forms;

namespace WordUpdater
{
    public partial class Connect
    {
        public void OnRemoveWhitespace(object control)
        {
            if (!AddinAccount.IsLoggedIn) return;
            if (_busy) return;
            _busy = true;
            object document = null, selection = null;
            try
            {
                if (!EnsureApplication()) throw new InvalidOperationException("请先打开需要处理的文档。");
                document = WordStories.CurrentDocument(_app);
                selection = ((dynamic)_app).Selection;
                ClearPendingFlash();
                WhitespaceReport result = WhitespaceEngine.Execute(_app, document, selection);
                string message = result.Summary();
                if (result.Changed && result.Failures == 0 && result.Protected == 0
                    && !DialogPopups.ShouldShow("btnRemoveWhitespace"))
                {
                    try { ((dynamic)_app).StatusBar = message; return; }
                    catch (Exception ex) { Log("StatusBar: " + ex.Message); }
                }
                UiDialog.Show(message, "去除空白", MessageBoxButtons.OK,
                    result.Failures > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Log("OnRemoveWhitespace: " + ex);
                UiDialog.Show("已停止处理，请核对文档。\r\n" + ex.Message, "去除空白", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally { _busy = false; WordEdit.Release(selection); WordEdit.Release(document); }
        }

        public IPictureDisp GetImage_btnRemoveWhitespace(object control) { return GetButtonImageCore("btnRemoveWhitespace"); }
    }
}
