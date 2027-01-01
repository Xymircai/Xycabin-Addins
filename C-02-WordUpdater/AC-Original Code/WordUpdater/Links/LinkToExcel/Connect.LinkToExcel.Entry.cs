using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

// 功能：WordUpdater → 链接 → 链接Excel
// 控件：btnLinkToExcel
namespace WordUpdater
{
    public partial class Connect
    {
        public void OnLinkToExcel(object control)
        {
            if (!AddinAccount.IsLoggedIn) return;
            if (_busy) return;
            _busy = true;
            try
            {
                if (!EnsureApplication())
                {
                    UiDialog.Show(
                        "未检测到正在运行的 WPS 文字。\r\n请先打开 WPS 文字文档，再点击「链接Excel」。",
                        "链接Excel", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                LinkPasteResult result = LinkPasteEngine.Execute(_app);
                Log(string.Format("OnLinkToExcel -> {0} linked={1} refreshed={2} rolledBack={3} src={4}",
                    result.Status, result.CellsLinked, result.Refreshed, result.RolledBack,
                    result.SourceDesc));
                bool pureSuccess = result.Status == LinkPasteStatus.Completed && result.Failures.Count == 0;
                if (!pureSuccess || DialogPopups.ShouldShow("btnLinkToExcel"))
                {
                    MessageBoxIcon icon = result.Status == LinkPasteStatus.Error
                        ? MessageBoxIcon.Error
                        : (pureSuccess ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
                    UiDialog.Show(FormatLinkResult(result), "链接Excel",
                        MessageBoxButtons.OK, icon);
                }
                else
                {
                    string status = string.Format("链接Excel · 已建立 {0} 个链接并全部刷新。", result.CellsLinked);
                    if (result.CleanedHiddenHosts > 0)
                        status += string.Format("（已释放 {0} 个后台表格进程）", result.CleanedHiddenHosts);
                    try { ((dynamic)_app).StatusBar = status; }
                    catch (Exception e) { Log("链接Excel 状态栏不可用：" + e.Message); }
                }
            }
            catch (Exception ex)
            {
                Log("OnLinkToExcel 异常：" + ex);
                try
                {
                    UiDialog.Show("发生未预期的错误：" + ex.Message, "链接Excel",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                catch { }
            }
            finally
            {
                _busy = false;
            }
        }

        public IPictureDisp GetImage_btnLinkToExcel(object control) { return GetButtonImageCore("btnLinkToExcel"); }
    }
}
