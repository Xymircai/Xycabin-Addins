using System;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

namespace WordUpdater
{
    internal sealed class CleanFinalizeForm : Form
    {
        private readonly CheckBox backup;
        internal bool BackupRequested { get { return backup.Checked; } }

        internal CleanFinalizeForm() : this(new FinalizeReport {
            Name = "年度财务报表.docx", Links = 26, Formulas = 4, Revisions = 12,
            Comments = 3, HasPath = true, Saved = true
        }) { }

        internal CleanFinalizeForm(FinalizeReport snapshot)
        {
            SuspendLayout();
            Text = "清洁定稿";
            DialogSizing.Prepare(this, "word.cleanFinalize", "document", Ui.Blue);
            var root = new TableLayoutPanel {
                Dock = DockStyle.Fill, Padding = new Padding(20, 14, 20, 14),
                ColumnCount = 1, RowCount = 6, AutoScroll = true
            };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 64));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 35));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var title = Ui.Label(snapshot.Name, 12, true);
            title.UseMnemonic = false;
            root.Controls.Add(title, 0, 0);

            var strip = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 4, RowCount = 2 };
            strip.RowStyles.Add(new RowStyle(SizeType.Percent, 56));
            strip.RowStyles.Add(new RowStyle(SizeType.Percent, 44));
            string[] labels = { "外部链接", "表格公式", "修订", "批注" };
            int[] counts = { snapshot.Links, snapshot.Formulas, snapshot.Revisions, snapshot.Comments };
            for (int i = 0; i < counts.Length; ++i)
            {
                strip.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25));
                var count = Ui.Label(counts[i].ToString("N0", CultureInfo.InvariantCulture), 16, true);
                count.Name = "Count" + i;
                count.TextAlign = ContentAlignment.BottomCenter;
                count.ForeColor = Ui.Blue;
                var label = Ui.Label(labels[i], 10, false);
                label.TextAlign = ContentAlignment.MiddleCenter;
                label.ForeColor = Ui.InkDim;
                strip.Controls.Add(count, i, 0);
                strip.Controls.Add(label, i, 1);
            }
            var card = new UiCard { Dock = DockStyle.Fill, MinimumSize = new Size(0, 91), Margin = new Padding(0, 6, 0, 4) };
            card.Controls.Add(strip);
            root.Controls.Add(card, 0, 1);
            string summary = "断开外部链接，表格公式转为当前值。接受全部修订并关闭修订，删除批注。\r\n全文设为黑字，清除高亮和底纹。保留页码、目录、题注和交叉引用。";
            root.Controls.Add(Ui.Label(summary, 9.5f, false), 0, 2);

            backup = new CheckBox {
                Name = "MakeBackup", Text = "执行前在原目录保存一份定稿前备份",
                Checked = true, AutoSize = true, Anchor = AnchorStyles.Left, Margin = Padding.Empty
            };
            root.Controls.Add(backup, 0, 3);
            var note = Ui.Label("", 9, false);
            root.Controls.Add(note, 0, 4);
            var actions = Ui.ActionBar();
            actions.FlowDirection = FlowDirection.RightToLeft;
            var apply = Ui.Button("确认定稿", 116);
            apply.Name = "ConfirmFinalize";
            Ui.StyleFrostedGlass(apply, true);
            apply.DialogResult = DialogResult.OK;
            var cancel = Ui.Button("取消", 90);
            Ui.StyleFrostedGlass(cancel, false);
            cancel.DialogResult = DialogResult.Cancel;
            actions.Controls.Add(apply);
            actions.Controls.Add(cancel);
            root.Controls.Add(actions, 0, 5);
            Controls.Add(root);
            CancelButton = cancel;
            ActiveControl = cancel;
            EventHandler refresh = delegate
            {
                apply.Enabled = !backup.Checked || snapshot.HasPath;
                note.ForeColor = !apply.Enabled || !backup.Checked ? Ui.Danger : Ui.InkDim;
                if (!backup.Checked) note.Text = "未启用备份。断开的链接可能无法通过撤销恢复。";
                else if (!snapshot.HasPath) note.Text = "需要先保存到本地目录才能备份。可取消返回文档，或取消勾选。";
                else if (!snapshot.Saved) note.Text = "文档有未保存的修改。如无法生成完整副本，将停止定稿。";
                else note.Text = "备份文件名将附加时间。定稿后请核对文档，再自行保存。";
            };
            backup.CheckedChanged += refresh;
            refresh(null, EventArgs.Empty);
            ResumeLayout(true);
        }
    }
}
