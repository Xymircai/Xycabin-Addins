using System;
using System.Windows.Forms;

namespace WordUpdater
{
    public partial class Connect
    {
        private void ApplyNumberFormat(NumberOperation operation, string title)
        {
            if (_busy) return;
            _busy = true;
            var result = new NumberFormatResult();
            try
            {
                if (!EnsureApplication())
                {
                    UiDialog.Show("请先打开 WPS 文字文档并选中数字。", title,
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                NumberFormatEngine.Apply(_app, operation, title, result);
                string message = result.NoSelection ? "请先选中需要处理的文字或表格单元格。" :
                    result.Changed > 0 ? String.Format("已处理 {0} 个数字。", result.Changed) :
                    result.Unchanged > 0 ? "选中的数字已符合该格式，无需修改。" :
                    "选区内没有可处理的完整数字。";
                if (result.Ignored != 0)
                    message += String.Format(" 已跳过 {0} 处日期、编号或不完整数值。", result.Ignored);
                if (result.Protected != 0)
                    message += String.Format("\r\n已保护 {0} 处 LINK 等域的代码和结果。", result.Protected);
                if (result.Changed == 0 || result.Protected != 0 || DialogPopups.ShouldShow(NumberCommandId(operation)))
                    UiDialog.Show(message, title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                else
                {
                    try { ((dynamic)_app).StatusBar = title + " · " + message; }
                    catch (Exception e) { Log(title + " " + message + " 状态栏不可用：" + e.Message); }
                }
            }
            catch (Exception ex)
            {
                Log(title + " 异常：" + ex);
                UiDialog.Show(String.Format("处理已停止，已完成 {0} 个数字。\r\n{1}\r\n请检查文档，必要时按 Ctrl+Z 撤销。",
                    result.Changed, ex.Message), title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally { _busy = false; }
        }

        private static string NumberCommandId(NumberOperation operation)
        {
            switch (operation)
            {
                case NumberOperation.AddThousands: return "btnAddThousands";
                case NumberOperation.Multiply100: return "btnMultiply100";
                case NumberOperation.Divide10000: return "btnDivide10000";
                case NumberOperation.AddPercent: return "btnAddPercent";
                case NumberOperation.AddWan: return "btnAddWan";
                default: return "";
            }
        }
    }
}
