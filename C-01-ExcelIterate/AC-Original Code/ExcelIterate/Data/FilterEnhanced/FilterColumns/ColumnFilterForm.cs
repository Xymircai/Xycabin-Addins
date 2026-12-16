using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace Excel_Iterate
{
    internal sealed class ColumnFilterForm : Form
    {
        internal readonly DataGridView Grid;
        internal readonly RoundedButton Apply, SelectAll, Reset;
        internal readonly WorksheetUndoButton Undo = new WorksheetUndoButton();
        internal readonly Label Hint;
        internal readonly TextBox Search;
        internal readonly Label SearchCount;
        private IList<ColumnChoice> original;
        internal readonly TextBox Address;
        internal readonly UiNumber HeaderRow;
        internal readonly ComboBox Mode;
        internal readonly RoundedButton ReadHeaders, PickRange, OnlyMatches;
        internal event Action<ColumnScope> ReadRequested;
        internal event Func<ColumnScope> PickRequested;
        private bool clearNext, updating, ready;
        private const string Instructions = "勾选要显示的列。只有点击“应用”后才会隐藏范围内未勾选的列。";
        internal event Action<IList<ColumnChoice>> ApplyRequested;
        internal ColumnFilterForm(IList<ColumnChoice> choices) : this(choices, null) { }
        internal ColumnFilterForm(IList<ColumnChoice> choices, string range)
        {
            original = choices;
            Text = "按列筛选";
            DialogSizing.Prepare(this, "columns.filter", "table", Ui.Blue);
            KeyPreview = true;
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 5, Padding = new Padding(14) };
            layout.SuspendLayout();
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            for (int i = 0; i < layout.RowCount; i++)
                layout.RowStyles.Add(i == 3 ? new RowStyle(SizeType.Percent, 100) : new RowStyle(SizeType.AutoSize));
            Address = new TextBox { Name = "filterColumns", AccessibleName = "列范围，例如 A:P 或 A3:P3", Anchor = AnchorStyles.Left | AnchorStyles.Right, MaxLength = 48 };
            HeaderRow = new UiNumber { Name = "filterHeaderRow", AccessibleName = "表头行", Minimum = 1, Maximum = 1048576, Width = 85, Anchor = AnchorStyles.Left };
            PickRange = Ui.Button("在表中选", 92);
            ReadHeaders = Ui.Button("读取表头", 92);
            Search = new TextBox { Name = "Search", AccessibleName = "搜索列名",
                BorderStyle = BorderStyle.FixedSingle, Width = 145, Anchor = AnchorStyles.Left };
            Mode = new ComboBox { Name = "filterMode", AccessibleName = "匹配方式", Width = 102, DropDownStyle = ComboBoxStyle.DropDownList, Anchor = AnchorStyles.Left };
            Mode.Items.AddRange(new object[] { "精确匹配", "包含" }); Mode.SelectedIndex = 0;
            OnlyMatches = Ui.Button("仅勾选匹配列", 120);
            var clear = Ui.Button("清除", 74);
            SearchCount = Ui.Label("", 9, true);
            SearchCount.AutoSize = true; SearchCount.Anchor = AnchorStyles.Left; SearchCount.ForeColor = Ui.Blue; SearchCount.Margin = new Padding(8, 2, 0, 8);
            var scopeRow = Fields(Caption("列范围"), Address, PickRange, Caption("表头行"), HeaderRow, ReadHeaders);
            var searchField = Ui.Grip(Search, (Control)null);
            var searchGrip = searchField.Controls[1];
            searchField.AutoSize = false;
            searchField.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            searchField.Margin = new Padding(0, 3, 0, 3);
            Action sizeSearchField = delegate
            {
                int width = Ui.Px(Search, 72) + Search.Margin.Horizontal + searchGrip.Width + searchGrip.Margin.Horizontal;
                int height = Search.PreferredHeight + Search.Margin.Vertical;
                searchField.MinimumSize = new Size(width, height);
                searchField.Height = height;
            };
            sizeSearchField();
            Search.FontChanged += delegate { sizeSearchField(); };
            searchField.ClientSizeChanged += delegate
            {
                int limit = Math.Max(1, searchField.ClientSize.Width - Search.Margin.Horizontal
                    - searchGrip.Width - searchGrip.Margin.Horizontal);
                bool fill = Search.MaximumSize.Width == 0 || Search.Width == Search.MaximumSize.Width;
                if (Search.MaximumSize.Width != limit) Search.MaximumSize = new Size(limit, 0);
                if (fill && !DialogControlSizing.HasWidth(Search)) Search.Width = limit;
            };
            var searchRow = Fields(Caption("搜索列名"), searchField, clear, Mode, OnlyMatches);
            Hint = Ui.Label("", 9, false);
            Hint.AutoSize = true; Hint.MaximumSize = new Size(710, 0); Hint.Margin = new Padding(0, 2, 0, 8); Hint.AutoEllipsis = false;
            var status = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 2, Margin = Padding.Empty };
            status.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); status.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            status.Controls.Add(Hint, 0, 0); status.Controls.Add(SearchCount, 1, 0);
            Grid = new DataGridView { Dock = DockStyle.Fill, AllowUserToAddRows = false, AllowUserToDeleteRows = false, AllowUserToResizeRows = false,
                RowHeadersVisible = false, MultiSelect = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect, AutoGenerateColumns = false, ScrollBars = ScrollBars.Both };
            Ui.StyleGrid(Grid);
            Grid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "Visible", HeaderText = "显示", Width = 70, MinimumWidth = 60 });
            Grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Letter", HeaderText = "列号", ReadOnly = true, Width = 80, MinimumWidth = 65 });
            Grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Header", HeaderText = "表头内容", ReadOnly = true, AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, MinimumWidth = 260 });
            Grid.ShowCellToolTips = true;
            UiCard card = new UiCard { Dock = DockStyle.Fill, Padding = new Padding(12), Margin = Padding.Empty };
            card.Controls.Add(Grid);
            Grid.CurrentCellDirtyStateChanged += delegate { if (Grid.IsCurrentCellDirty) Grid.CommitEdit(DataGridViewDataErrorContexts.Commit); };
            clear.Click += delegate { Search.Clear(); Search.Focus(); };
            Address.TextChanged += delegate
            {
                if (updating) return;
                try
                {
                    string address = Address.Text.TrimEnd();
                    if (address.IndexOf(':') >= 0 && char.IsDigit(address[address.Length - 1]))
                        HeaderRow.Value = ColumnScope.Parse(address, (int)HeaderRow.Value).Row;
                }
                catch (ArgumentException) { }
                catch (FormatException) { }
                InvalidateScope();
            };
            HeaderRow.ValueChanged += delegate { if (!updating) InvalidateScope(); };
            Address.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; ReadHeaders.PerformClick(); }
            };
            ReadHeaders.Click += delegate
            {
                try
                {
                    var parsed = ColumnScope.Parse(Address.Text, (int)HeaderRow.Value);
                    Read(new ColumnScope(parsed.First, parsed.Count, (int)HeaderRow.Value));
                }
                catch (Exception error) { Hint.Text = error.Message; Address.Focus(); }
            };
            PickRange.Click += delegate
            {
                if (PickRequested == null) return;
                try
                {
                    var picked = PickRequested();
                    if (picked != null && !IsDisposed) Read(picked);
                }
                catch (Exception error) { if (!IsDisposed) Hint.Text = error.Message; }
            };
            OnlyMatches.Click += delegate
            {
                if (!ready || Search.Text.Trim().Length == 0 || !OnlyMatches.Enabled) return;
                Grid.EndEdit();
                foreach (DataGridViewRow row in Grid.Rows) row.Cells[0].Value = row.Visible;
                clearNext = true; UpdateSelectLabel();
                Hint.Text = "已仅勾选匹配列。可清除搜索核对全表，点击“应用”后生效。";
            };
            FlowLayoutPanel actions = Ui.ActionBar(); actions.Dock = DockStyle.Fill; actions.Margin = new Padding(0, 12, 0, 0); actions.Padding = Padding.Empty;
            SelectAll = Ui.Button("全选", 88); Reset = Ui.Button("恢复原勾选", 128); Apply = Ui.Button("应用", 96); Ui.StylePrimary(Apply);
            actions.Controls.AddRange(new Control[] { SelectAll, Reset, Apply, Undo });
            SelectAll.Click += delegate { Grid.EndEdit(); foreach (DataGridViewRow row in Grid.Rows) if (row.Visible) row.Cells[0].Value = !clearNext; clearNext = !clearNext; UpdateSelectLabel(); };
            Reset.Click += delegate { Grid.EndEdit(); foreach (DataGridViewRow row in Grid.Rows) row.Cells[0].Value = !((ColumnChoice)row.Tag).OriginalHidden; clearNext = false; UpdateSelectLabel(); };
            Apply.Click += delegate
            {
                IList<ColumnChoice> pending = Pending(); bool any = false; foreach (ColumnChoice choice in pending) any |= choice.Visible;
                if (!any) { UiDialog.Show(this, "请至少保留一列勾选。", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                if (ApplyRequested != null) ApplyRequested(pending);
            };
            Search.TextChanged += delegate { FilterRows(); };
            Mode.SelectedIndexChanged += delegate { FilterRows(); };
            layout.Controls.Add(scopeRow, 0, 0); layout.Controls.Add(searchRow, 0, 1);
            layout.Controls.Add(status, 0, 2); layout.Controls.Add(card, 0, 3); layout.Controls.Add(actions, 0, 4);
            if (choices.Count > 0) SetScope(new ColumnScope(choices[0].Number, choices.Count, 1));
            Populate(choices, range);
            layout.ResumeLayout(false);
            Controls.Add(layout);
            AcceptButton = null;
            Resize += delegate { Hint.MaximumSize = new Size(Math.Max(200, ClientSize.Width - Ui.Px(this, 155)), 0); };
        }
        private static Label Caption(string text)
        {
            var label = Ui.Label(text, 10, true); label.AutoSize = true; label.Anchor = AnchorStyles.Left;
            label.Margin = new Padding(0, 0, 6, 0);
            return label;
        }
        private static TableLayoutPanel Fields(params Control[] fields)
        {
            var panel = new TableLayoutPanel { Dock = DockStyle.Top, ColumnCount = fields.Length, RowCount = 1, AutoSize = true, Margin = new Padding(0, 0, 0, 6) };
            panel.SuspendLayout();
            for (int i = 0; i < fields.Length; i++)
            {
                panel.ColumnStyles.Add(i == 1 ? new ColumnStyle(SizeType.Percent, 100) : new ColumnStyle(SizeType.AutoSize));
                if (fields[i] is Button) fields[i].Margin = new Padding(4, 3, i == fields.Length - 1 ? 0 : 10, 3);
                panel.Controls.Add(fields[i], i, 0);
            }
            Ui.AlignRow(panel);
            panel.ResumeLayout(false);
            return panel;
        }
        private void InvalidateScope()
        {
            ready = false;
            Grid.Enabled = Apply.Enabled = OnlyMatches.Enabled = SelectAll.Enabled = Reset.Enabled = false;
            SearchCount.Text = "";
            Hint.Text = "列范围或表头行已更改，请点击“读取表头”刷新列表。";
        }
        private void Read(ColumnScope scope)
        {
            SetScope(scope); InvalidateScope();
            if (ReadRequested != null) ReadRequested(scope);
        }
        internal void SetScope(ColumnScope scope)
        {
            updating = true;
            try { Address.Text = scope.Columns; HeaderRow.Value = scope.Row; }
            finally { updating = false; }
        }
        internal void Loading(bool busy, string message)
        {
            Address.Enabled = PickRange.Enabled = HeaderRow.Enabled = ReadHeaders.Enabled = !busy;
            if (busy) InvalidateScope();
            Hint.Text = message;
        }
        internal void Populate(IList<ColumnChoice> choices, string range)
        {
            original = choices;
            Grid.Rows.Clear();
            var rows = new DataGridViewRow[choices.Count];
            for (int i = 0; i < choices.Count; i++)
            {
                var choice = choices[i];
                var row = (DataGridViewRow)Grid.RowTemplate.Clone();
                row.Tag = choice;
                row.CreateCells(Grid, false, choice.Letter, choice.Header);
                row.Cells[2].ToolTipText = choice.Header;
                rows[i] = row;
            }
            if (rows.Length != 0) Grid.Rows.AddRange(rows);
            ready = Grid.Enabled = Apply.Enabled = Reset.Enabled = choices.Count > 0;
            Loading(false, (range == null ? "" : range + "    ") + (ready ? Instructions : "正在读取表头…"));
            FilterRows();
        }
        internal void RefreshVisibility(IList<ColumnChoice> choices)
        {
            original = choices;
            var byNumber = new Dictionary<int, ColumnChoice>();
            foreach (var choice in choices) byNumber.Add(choice.Number, choice);
            foreach (DataGridViewRow row in Grid.Rows)
            {
                var choice = byNumber[((ColumnChoice)row.Tag).Number];
                row.Tag = choice;
                row.Cells[0].Value = choice.Visible;
            }
            FilterRows();
        }
        private void FilterRows()
        {
            Grid.EndEdit(); Grid.CurrentCell = null;
            if (ready && Hint.Text.StartsWith("已仅勾选", StringComparison.Ordinal)) Hint.Text = Instructions;
            string term = Search.Text.Trim(); int count = 0;
            foreach (DataGridViewRow row in Grid.Rows)
            {
                row.Visible = ((ColumnChoice)row.Tag).Matches(term, Mode.SelectedIndex == 1);
                if (row.Visible) count++;
            }
            SearchCount.Text = ready ? count + " / " + original.Count + " 列" : "";
            OnlyMatches.Enabled = ready && term.Length > 0 && count > 0;
            SelectAll.Enabled = ready && count > 0;
            clearNext = false; UpdateSelectLabel();
        }
        private void UpdateSelectLabel() { SelectAll.Text = clearNext ? "取消全选" : "全选"; }
        internal IList<ColumnChoice> Pending()
        {
            if (!ready) throw new InvalidOperationException("请先读取表头。");
            Grid.EndEdit(); List<ColumnChoice> result = new List<ColumnChoice>();
            Dictionary<int, bool> pending = new Dictionary<int, bool>();
            foreach (DataGridViewRow row in Grid.Rows) pending.Add(((ColumnChoice)row.Tag).Number, Convert.ToBoolean(row.Cells[0].Value));
            foreach (ColumnChoice choice in original) result.Add(new ColumnChoice { Number = choice.Number, Letter = choice.Letter, Header = choice.Header, Display = choice.Display, OriginalHidden = choice.OriginalHidden, Visible = pending[choice.Number] });
            return result;
        }
        protected override void OnKeyDown(KeyEventArgs e)
        { if (e.KeyCode == Keys.Escape) { e.Handled = true; e.SuppressKeyPress = true; Close(); } base.OnKeyDown(e); }
    }
}
