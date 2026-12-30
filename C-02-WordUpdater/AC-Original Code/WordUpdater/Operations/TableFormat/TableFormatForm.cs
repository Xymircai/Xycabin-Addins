using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace WordUpdater
{
    internal sealed class TableFormatForm : Form
    {
        private readonly TableLibrary library;
        private readonly ListBox list = new ListBox();
        private readonly TextBox name = new TextBox();
        private readonly TablePreview preview = new TablePreview();
        private readonly List<Action> readers = new List<Action>();
        private readonly List<Control> pages = new List<Control>();
        private readonly List<Button> tabs = new List<Button>();
        private readonly Label pageTitle = Ui.Label("", 14, true);
        private readonly Label count = Ui.Label("", 9, false);
        private static readonly string[] Sections = { "边距与跨页", "边框线型", "字体与段落", "智能对齐", "合计与底色" };
        private TableTemplate Current { get { return library.Active; } }
        private const string Filter = "表格方案 (*.json)|*.json";
        private bool reading;
        internal bool ApplyAfterSave { get; private set; }

        internal TableFormatForm(TableLibrary initial, TableTemplate sample = null, string issue = null)
        {
            library = initial ?? TableLibrary.Defaults();
            Text = "管理与配置表格模板";
            DialogSizing.Prepare(this, "word.tableFormat", "table", Ui.Blue);
            SuspendLayout();
            var root = Grid(214, -55, -45);
            root.Padding = new Padding(12);
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 55));
            root.RowCount = 2;
            root.Controls.Add(Sidebar(sample, issue), 0, 0);
            root.Controls.Add(Editor(), 1, 0);
            var right = Ui.Card(preview, "实时预览", Ui.Blue);
            right.Margin = new Padding(6, 0, 0, 0);
            root.Controls.Add(right, 2, 0);

            var footer = Grid(-100, 86, 118, 134);
            footer.Padding = new Padding(0, 10, 0, 0);
            var note = Ui.Label("保存后，所选方案将成为默认方案。", 9, false);
            note.ForeColor = Ui.InkDim;
            footer.Controls.Add(note, 0, 0);
            var cancel = ActionButton("取消", Close);
            cancel.DialogResult = DialogResult.Cancel;
            CancelButton = cancel;
            footer.Controls.Add(cancel, 1, 0);
            footer.Controls.Add(ActionButton("仅保存方案", () => Commit(false)), 2, 0);
            var apply = ActionButton("保存并应用", () => Commit(true));
            Ui.StylePrimary(apply);
            footer.Controls.Add(apply, 3, 0);
            root.Controls.Add(footer, 0, 1);
            root.SetColumnSpan(footer, 3);
            Controls.Add(root);
            BindLibrary();
            Page(0);
            ResumeLayout(true);
        }

        private static TableLayoutPanel Grid(params int[] widths)
        {
            var grid = new TableLayoutPanel { ColumnCount = widths.Length, RowCount = 1,
                Dock = DockStyle.Fill, Margin = Padding.Empty, Padding = Padding.Empty };
            foreach (int width in widths)
                grid.ColumnStyles.Add(new ColumnStyle(width < 0 ? SizeType.Percent : SizeType.Absolute, Math.Abs(width)));
            return grid;
        }

        private static TableLayoutPanel Stack(params int[] heights)
        {
            var grid = Grid(-100);
            grid.RowCount = heights.Length;
            foreach (int height in heights)
                grid.RowStyles.Add(new RowStyle(height < 0 ? SizeType.Percent : SizeType.Absolute, Math.Abs(height)));
            return grid;
        }

        private RoundedButton ActionButton(string caption, Action run)
        {
            var button = Ui.Button(caption, 90);
            button.MinimumSize = Size.Empty;
            button.Dock = DockStyle.Fill;
            button.Margin = new Padding(2);
            button.Click += delegate
            {
                if (DialogPreviewFactory.IsPreview(this)) return;
                try { run(); }
                catch (Exception ex) { UiDialog.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
            };
            return button;
        }

        private Control Sidebar(TableTemplate sample, string issue)
        {
            var side = Stack(36, -100, 36, 36, 40, 17, 40, 40, 40, 40, 40);
            side.Margin = new Padding(0, 0, 10, 0);
            var header = Grid(-100, 55);
            header.Controls.Add(Ui.Label("我的方案", 12, true), 0, 0);
            count.TextAlign = ContentAlignment.MiddleRight;
            count.ForeColor = Ui.InkDim;
            header.Controls.Add(count, 1, 0);
            side.Controls.Add(header, 0, 0);
            list.Name = "templateList";
            list.BorderStyle = BorderStyle.None;
            list.BackColor = Ui.Canvas;
            list.Dock = DockStyle.Fill;
            list.DrawMode = DrawMode.OwnerDrawFixed;
            list.IntegralHeight = false;
            list.ItemHeight = Ui.Px(this, 42);
            list.DrawItem += DrawPlan;
            list.SelectedIndexChanged += delegate
            {
                if (reading || list.SelectedIndex < 0) return;
                library.ActiveId = library.Items[list.SelectedIndex].Id;
                RefreshFields();
            };
            side.Controls.Add(list, 0, 1);
            var create = Grid(-30, -30, -40);
            create.Controls.Add(ActionButton("新建", () => Add(new TableTemplate())), 0, 0);
            create.Controls.Add(ActionButton("复制", () => Add(Current.Copy())), 1, 0);
            create.Controls.Add(ActionButton("重命名", EditName), 2, 0);
            side.Controls.Add(create, 0, 2);
            var actions = Grid(-33, -33, -34);
            actions.Controls.Add(ActionButton("导入", Import), 0, 0);
            actions.Controls.Add(ActionButton("导出", Export), 1, 0);
            var delete = ActionButton("删除", Remove);
            delete.ForeColor = Ui.Danger;
            actions.Controls.Add(delete, 2, 0);
            side.Controls.Add(actions, 0, 3);
            side.Controls.Add(ActionButton("从当前表格吸取样式", () =>
            {
                if (sample == null) throw new InvalidOperationException(issue ?? "请先将光标置于表格内。");
                Add(sample.Copy());
            }), 0, 4);
            var icons = new[] { "document", "table", "paste", "filter", "settings" };
            for (int i = 0; i < Sections.Length; i++)
            {
                int index = i;
                var tab = new Button { Name = "module" + i, Text = "   " + Sections[i], Dock = DockStyle.Fill,
                    FlatStyle = FlatStyle.Flat, TextAlign = ContentAlignment.MiddleLeft, Margin = new Padding(0, 1, 0, 1),
                    Padding = new Padding(13, 0, 0, 0), Cursor = Cursors.Hand,
                    ImageAlign = ContentAlignment.MiddleLeft, TextImageRelation = TextImageRelation.ImageBeforeText,
                    Image = UiIcons.Create(icons[i], Ui.Blue, Ui.Px(this, 21)) };
                tab.FlatAppearance.BorderSize = 0;
                tab.FlatAppearance.MouseOverBackColor = Ui.GridHead;
                tab.Click += delegate { Page(index); };
                tab.Disposed += delegate { tab.Image.Dispose(); };
                tabs.Add(tab);
                side.Controls.Add(tab, 0, 6 + i);
            }
            return side;
        }

        private void DrawPlan(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0 || e.Index >= library.Items.Count) return;
            bool active = library.Items[e.Index].Id == library.ActiveId;
            var box = Rectangle.Inflate(e.Bounds, -2, -3);
            using (var path = Ui.RoundRect(box, Ui.Px(this, 7)))
            using (var brush = new SolidBrush(active ? Ui.Blue : Color.White))
            using (var pen = new Pen(active ? Ui.Blue : Ui.GridFrame))
            {
                e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                e.Graphics.FillPath(brush, path);
                e.Graphics.DrawPath(pen, path);
            }
            box.Inflate(-Ui.Px(this, 9), 0);
            TextRenderer.DrawText(e.Graphics, (active ? "✓  " : "     ") + library.Items[e.Index].Name,
                list.Font, box, active ? Color.White : Ui.Ink, TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine |
                TextFormatFlags.EndEllipsis | TextFormatFlags.VerticalCenter);
        }

        private void BindLibrary()
        {
            reading = true;
            list.BeginUpdate();
            list.Items.Clear();
            foreach (var t in library.Items) list.Items.Add(t.Name);
            list.SelectedIndex = library.Items.IndexOf(Current);
            count.Text = list.Items.Count + " 套";
            list.EndUpdate();
            RefreshFields();
        }

        private void RefreshFields()
        {
            reading = true;
            try
            {
                name.Text = Current.Name;
                foreach (var refresh in readers) refresh();
                preview.Template = Current;
                preview.Invalidate();
                list.Invalidate();
            }
            finally { reading = false; }
        }

        private void EditName() { name.Focus(); name.SelectAll(); }
        private void Add(TableTemplate item) { library.Add(item); BindLibrary(); EditName(); }

        private void Remove()
        {
            if (library.Items.Count == 1) throw new InvalidOperationException("请至少保留一套方案。");
            if (UiDialog.Show(this, "删除「" + Current.Name + "」？保存后生效。", Text, MessageBoxButtons.OKCancel,
                MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.OK) return;
            int index = list.SelectedIndex;
            library.Items.RemoveAt(index);
            library.ActiveId = library.Items[Math.Min(index, library.Items.Count - 1)].Id;
            BindLibrary();
        }

        private void Import()
        {
            string[] paths = HostDialogService.OpenFiles(this, Filter, "导入表格方案", false, "");
            if (paths.Length == 0) return;
            var item = TableJson.Read<TableTemplate>(paths[0]);
            Add(item);
        }

        private void Export()
        {
            string safe = string.Concat(Current.Name.Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c));
            string path = HostDialogService.SaveFile(this, "导出当前方案", Filter, safe + ".json");
            if (!string.IsNullOrEmpty(path)) TableFormatService.Export(path, Current);
        }

        private void Commit(bool apply)
        {
            TableFormatService.Save(library);
            ApplyAfterSave = apply;
            DialogResult = DialogResult.OK;
        }

        private void Page(int index)
        {
            pageTitle.Text = Sections[index];
            for (int i = 0; i < pages.Count; i++)
            {
                tabs[i].BackColor = i == index ? Ui.SelectBack : Ui.Canvas;
                tabs[i].ForeColor = i == index ? Ui.BlueDown : Ui.InkDim;
                pages[i].Visible = i == index;
            }
        }

        private Control Editor()
        {
            var body = Stack(50, -100);
            body.Margin = new Padding(0, 0, 6, 0);
            var top = Grid(155, 72, -100);
            top.Controls.Add(pageTitle, 0, 0);
            top.Controls.Add(Ui.Label("方案名称", 9, false), 1, 0);
            name.Name = "templateName";
            name.MaxLength = 48;
            name.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            name.TextChanged += delegate
            {
                if (reading) return;
                Current.Name = name.Text.Trim();
                list.Invalidate();
                preview.Invalidate();
            };
            top.Controls.Add(name, 2, 0);
            body.Controls.Add(top, 0, 0);
            var stage = new Panel { Dock = DockStyle.Fill, Margin = Padding.Empty };
            body.Controls.Add(stage, 0, 1);
            foreach (var sections in new[] { Dimensions(), Borders(), Fonts(), Alignment(), Special() })
            {
                var page = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Visible = false,
                    AutoScrollMinSize = new Size(324, 0) };
                var column = Stack(sections.Select(c => c.Height + 12).ToArray());
                column.Height = sections.Sum(c => c.Height + 12);
                column.Dock = DockStyle.Top;
                for (int i = 0; i < sections.Length; i++) column.Controls.Add(sections[i], 0, i);
                page.Controls.Add(column);
                stage.Controls.Add(page);
                pages.Add(page);
            }
            return body;
        }

        private static Control Card(string title, params Control[] rows)
        {
            var lines = Stack(rows.Select(r => 41).ToArray());
            for (int i = 0; i < rows.Length; i++) lines.Controls.Add(rows[i], 0, i);
            var card = Ui.Card(lines, title, Ui.Blue);
            card.Height = 60 + 41 * rows.Length;
            return card;
        }

        private static Control Row(string text, params Control[] fields)
        {
            var line = Grid(new[] { 109 }.Concat(fields.Select(f => -1)).ToArray());
            line.Controls.Add(Ui.Label(text, 9.5f, false), 0, 0);
            for (int i = 0; i < fields.Length; i++) line.Controls.Add(fields[i], i + 1, 0);
            return line;
        }
        private void Change(Action update)
        {
            if (reading) return;
            update();
            preview.Invalidate();
        }
        private UiNumber Number(Func<float> get, Action<float> set, decimal min, decimal max, int digits = 2)
        {
            var num = new UiNumber { Minimum = min, Maximum = max, DecimalPlaces = digits,
                Increment = digits == 0 ? 1 : .1m, Anchor = AnchorStyles.Left | AnchorStyles.Right };
            readers.Add(() => num.Value = (decimal)get());
            num.ValueChanged += delegate { Change(() => set((float)num.Value)); };
            return num;
        }

        private ComboBox Choice(string[] items, Func<int> get, Action<int> set)
        {
            var combo = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList,
                Anchor = AnchorStyles.Left | AnchorStyles.Right, DropDownWidth = 158 };
            combo.Items.AddRange(items);
            readers.Add(() => combo.SelectedIndex = get());
            combo.SelectedIndexChanged += delegate { Change(() => set(combo.SelectedIndex)); };
            return combo;
        }

        private UiToggleSwitch Toggle(string title, Func<bool> get, Action<bool> set)
        {
            var field = new UiToggleSwitch { Text = title, Dock = DockStyle.Fill };
            readers.Add(() => field.Checked = get());
            field.CheckedChanged += delegate { Change(() => set(field.Checked)); };
            return field;
        }

        private Control Input(Func<string> get, Action<string> set, string[] choices = null)
        {
            Control field;
            if (choices == null) field = new TextBox { MaxLength = 120 };
            else
            {
                var combo = new ComboBox { DropDownHeight = 250, MaxLength = 64, DropDownWidth = 220 };
                combo.Items.AddRange(choices);
                field = combo;
            }
            field.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            readers.Add(() => field.Text = get());
            field.TextChanged += delegate { Change(() => set(field.Text.Trim())); };
            return field;
        }

        private RoundedButton Swatch(Func<int> get, Action<int> set, bool compact = false)
        {
            var pick = ActionButton("", () =>
            {
                int? value = HostDialogService.PickColor(this, Math.Max(0, get()));
                if (value.HasValue) { set(value.Value); RefreshFields(); }
            });
            readers.Add(delegate
            {
                int value = get();
                Color c = value < 0 ? Color.White : TableTemplate.Rgb(value);
                pick.Text = value < 0 ? "无底色" : compact ? "" : "#" + value.ToString("X6");
                pick.BaseColor = pick.HoverColor = pick.DownColor = c;
                pick.ForeColor = c.GetBrightness() < .53f ? Color.White : Ui.Ink;
                pick.AccessibleName = "选色 #" + value.ToString("X6");
            });
            return pick;
        }


        private Control[] Dimensions()
        {
            var mode = Choice(new[] { "保持当前列宽", "按内容调整", "适应页面宽度", "按内容调整并限宽" },
                () => Current.WidthMode, v => Current.WidthMode = v);
            var cap = Number(() => Current.MaxWidth, v => Current.MaxWidth = v, .1m, 55);
            mode.SelectedIndexChanged += delegate { cap.Enabled = mode.SelectedIndex == 3; };
            return new[]
            {
                Card("单元格边距（厘米）",
                    Row("上边距", Number(() => Current.Top, v => Current.Top = v, 0, 5)),
                    Row("下边距", Number(() => Current.Bottom, v => Current.Bottom = v, 0, 5)),
                    Row("左边距", Number(() => Current.Left, v => Current.Left = v, 0, 5)),
                    Row("右边距", Number(() => Current.Right, v => Current.Right = v, 0, 5))),
                Card("表格尺寸",
                    Row("宽度模式", mode),
                    Row("最大列宽 (cm)", cap),
                    Row("最小行高 (cm)", Number(() => Current.MinHeight, v => Current.MinHeight = v, 0, 55))),
                Card("跨页排版",
                    Toggle("跨页重复表头", () => Current.Repeat, v => Current.Repeat = v),
                    Toggle("禁止同一行跨页断开", () => Current.KeepRows, v => Current.KeepRows = v))
            };
        }

        private Control[] Borders()
        {
            var chips = Grid(-1, -1, -1, -1);
            string[] captions = { "三线表", "全框线", "无竖线", "清空" };
            for (int i = 0; i < captions.Length; i++)
            {
                int index = i;
                chips.Controls.Add(ActionButton(captions[i], () => { Current.Preset(index); RefreshFields(); }), i, 0);
            }
            string[] titles = { "上框", "左框", "下框", "右框", "内部横线", "内部竖线",
                "表头下框", "首列右框", "合计上框", "合计下框", "小计上框", "小计下框" };
            string[] styles = { "无边框", "单实线", "双实线", "点线", "短虚线", "长虚线", "点划线", "双点划线" };
            string[] widths = TableBorder.Widths.Select(width => (width / 8m).ToString("0.##") + " 磅").ToArray();
            var rows = new List<Control>();
            for (int i = 0; i < titles.Length; i++)
            {
                int k = i;
                var row = Grid(82, -52, -48, 40);
                row.Controls.Add(Ui.Label(titles[i], 9, false), 0, 0);
                row.Controls.Add(Choice(styles, () => Array.IndexOf(TableBorder.Styles, Current.Edges[k].Style),
                    v => Current.Edges[k].Style = TableBorder.Styles[v]), 1, 0);
                row.Controls.Add(Choice(widths, () => Array.IndexOf(TableBorder.Widths, Current.Edges[k].Width),
                    v => Current.Edges[k].Width = TableBorder.Widths[v]), 2, 0);
                row.Controls.Add(Swatch(() => Current.Edges[k].Color, v => Current.Edges[k].Color = v, true), 3, 0);
                rows.Add(row);
            }
            return new[]
            {
                Card("边框预设", chips),
                Card("通用边框", rows.Take(6).ToArray()),
                Card("特殊行列（无边框时沿用通用边框）", rows.Skip(6).ToArray())
            };
        }

        private Control[] Fonts()
        {
            string[] fonts = { "宋体", "仿宋", "黑体", "楷体", "微软雅黑", "等线", "Times New Roman", "Arial", "Calibri", "Cambria" };
            float[] sizes = { 5, 5.5f, 6.5f, 7.5f, 9, 10.5f, 12, 14, 15, 16, 18, 22, 24, 26, 36, 42 };
            string[] names = { "八号", "七号", "小六", "六号", "小五", "五号", "小四", "四号", "小三", "三号", "小二", "二号", "小一", "一号", "小初", "初号" };
            var size = Number(() => Current.Size, v => Current.Size = v, 5, 96, 1);
            var preset = Choice(names, () => Array.IndexOf(sizes, Current.Size),
                v => { if (v >= 0) size.Value = (decimal)sizes[v]; });
            size.ValueChanged += delegate { preset.SelectedIndex = Array.IndexOf(sizes, (float)size.Value); };
            var spacing = Number(() => Current.Spacing, v => Current.Spacing = v, .1m, 200);
            var rule = Choice(new[] { "单倍行距", "1.5 倍行距", "双倍行距", "最小值（磅）", "固定值（磅）", "多倍行距（倍）" },
                () => Current.LineRule, v => {
                    if (v == 5 && Current.LineRule != 5) spacing.Value = 1.2m;
                    if ((v == 3 || v == 4) && Current.LineRule == 5) spacing.Value = 18;
                    Current.LineRule = v;
                });
            rule.SelectedIndexChanged += delegate { spacing.Enabled = rule.SelectedIndex >= 3; };
            return new[]
            {
                Card("字体设置",
                    Row("中文字体", Input(() => Current.Chinese, v => Current.Chinese = v, fonts)),
                    Row("西文字体", Input(() => Current.Latin, v => Current.Latin = v, fonts)),
                    Row("字号（磅）", preset, size),
                    Row("表头字色", Swatch(() => Current.HeadInk, v => Current.HeadInk = v)),
                    Toggle("表头加粗", () => Current.BoldHead, v => Current.BoldHead = v)),
                Card("表内段落",
                    Row("间距单位", Choice(new[] { "磅", "行" }, () => Current.Lines ? 1 : 0, v => Current.Lines = v == 1)),
                    Row("段前距", Number(() => Current.Before, v => Current.Before = v, 0, 100)),
                    Row("段后距", Number(() => Current.After, v => Current.After = v, 0, 100)),
                    Row("行距样式", rule),
                    Row("行距值", spacing))
            };
        }

        private Control[] Alignment()
        {
            string[] items = { "首列", "首行 / 表头", "文字", "数字", "合计 / 小计" };
            int[] vertical = { 0, 1, 3 };
            var rows = new List<Control>();
            for (int i = 0; i < items.Length; i++)
            {
                int k = i;
                rows.Add(Row(items[i],
                    Choice(new[] { "左对齐", "居中", "右对齐", "两端对齐" },
                        () => Current.Horizontal[k], v => Current.Horizontal[k] = v),
                    Choice(new[] { "顶部", "中部", "底部" }, () => Array.IndexOf(vertical, Current.Vertical[k]),
                        v => Current.Vertical[k] = vertical[v])));
            }
            return new[]
            {
                Card("水平与垂直对齐", rows.ToArray()),
                Card("优先级",
                    Row("首行与首列", Choice(new[] { "首行优先", "首列优先" },
                        () => Current.ColumnFirst ? 1 : 0, v => Current.ColumnFirst = v == 1)),
                    Toggle("序号列居中", () => Current.CenterIndex, v => Current.CenterIndex = v))
            };
        }

        private Control[] Special()
        {
            var mode = Choice(new[] { "单行表头", "自动识别合并表头", "手动指定行数" },
                () => Current.HeaderMode, v => Current.HeaderMode = v);
            var rows = Number(() => Current.HeaderRows, v => Current.HeaderRows = (int)v, 1, 50, 0);
            mode.SelectedIndexChanged += delegate { rows.Enabled = mode.SelectedIndex == 2; };
            string[] underline = { "无下划线", "单下划线", "双下划线" };
            return new[]
            {
                Card("表头与底色", Row("表头识别", mode), Row("表头行数", rows),
                    Row("表头底色", Swatch(() => Current.HeadFill, v => Current.HeadFill = v),
                        ActionButton("清除", () => { Current.HeadFill = -1; RefreshFields(); })),
                    Row("斑马纹底色", Swatch(() => Current.Stripe, v => Current.Stripe = v),
                        ActionButton("清除", () => { Current.Stripe = -1; RefreshFields(); }))),
                Card("关键词（多项用顿号分隔）",
                    Row("合计关键词", Input(() => Current.Totals, v => Current.Totals = v)),
                    Row("小计关键词", Input(() => Current.Subtotals, v => Current.Subtotals = v))),
                Card("合计与小计行",
                    Row("合计下划线", Choice(underline, () => Current.TotalLine, v => Current.TotalLine = v)),
                    Row("小计下划线", Choice(underline, () => Current.SubLine, v => Current.SubLine = v)),
                    Toggle("合计行加粗", () => Current.BoldTotal, v => Current.BoldTotal = v),
                    Toggle("小计行加粗", () => Current.BoldSub, v => Current.BoldSub = v),
                    Toggle("下划线包含合计与小计文字", () => Current.IncludeLine, v => Current.IncludeLine = v),
                    Toggle("加粗包含合计与小计文字", () => Current.IncludeBold, v => Current.IncludeBold = v))
            };
        }
    }
}
