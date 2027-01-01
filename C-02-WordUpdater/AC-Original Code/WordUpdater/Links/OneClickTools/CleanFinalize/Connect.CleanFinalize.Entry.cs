using System;
using System.Windows.Forms;

namespace WordUpdater
{
    public partial class Connect
    {
        public void OnCleanFinalize(object control)
        {
            if (!AddinAccount.IsLoggedIn) return;
            if (_busy) return;
            _busy = true;
            object document = null;
            try
            {
                if (!EnsureApplication()) throw new InvalidOperationException("请先打开需要定稿的文档。");
                document = WordStories.CurrentDocument(_app);
                FinalizeReport before = CleanFinalizeEngine.Inspect(document);
                if (before.Failures > 0)
                {
                    UiDialog.Show("无法完整检查文档，已停止定稿。" + before.Warnings,
                        "清洁定稿", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                bool? backup = HostDialogService.ShowIsolatedResult<bool?>(null,
                    () => new CleanFinalizeForm(before), form => ((CleanFinalizeForm)form).BackupRequested, null);
                if (!backup.HasValue) return;

                ClearPendingFlash();
                FinalizeReport result = CleanFinalizeEngine.Execute(_app, document, before, backup.Value);
                UiDialog.Show(result.Summary(), result.Failures == 0 ? "清洁定稿完成" : "请复核定稿结果",
                    MessageBoxButtons.OK, result.Failures == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            }
            catch (Exception ex)
            {
                Log("OnCleanFinalize: " + ex);
                UiDialog.Show("清洁定稿已停止。\r\n" + ex.Message, "清洁定稿", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally { _busy = false; WordEdit.Release(document); }
        }

        public IPictureDisp GetImage_btnCleanFinalize(object control) { return GetButtonImageCore("btnCleanFinalize"); }
    }
}
