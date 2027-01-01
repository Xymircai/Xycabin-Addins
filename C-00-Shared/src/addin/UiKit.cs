using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

#if WPS_WORD
namespace WordUpdater
#else
namespace Excel_Iterate
#endif
{
    // Shared WinForms UI, compiled into both the add-in and its standalone installer.
    // Both products compile this single implementation from C-00-Shared.
    internal interface IGridColumnFit { bool TryFitColumns(); }
    internal static class Ui
    {
        private sealed class ColumnMeasure
        {
            internal int Version,Measured=-1;
            internal string Signature;
            internal ColumnMeasure(DataGridView grid)
            {
                grid.CellValueChanged+=delegate{Version++;};grid.RowsAdded+=delegate{Version++;};grid.RowsRemoved+=delegate{Version++;};
                grid.ColumnAdded+=delegate{Version++;};grid.ColumnRemoved+=delegate{Version++;};grid.FontChanged+=delegate{Version++;};
                grid.CellStyleContentChanged+=delegate{Version++;};grid.DefaultCellStyleChanged+=delegate{Version++;};
                grid.ColumnDefaultCellStyleChanged+=delegate{Version++;};grid.ColumnHeadersDefaultCellStyleChanged+=delegate{Version++;};
            }
        }
        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<DataGridView,ColumnMeasure> columnMeasures=new System.Runtime.CompilerServices.ConditionalWeakTable<DataGridView,ColumnMeasure>();
        [ThreadStatic] private static HashSet<DataGridView> updatingGridHeaders;
        private const TextFormatFlags GridHeaderTextFlags = TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix;
        public static readonly Color Blue = Color.FromArgb(29, 88, 205);
        public static readonly Color BlueHover = Color.FromArgb(21, 73, 181);
        public static readonly Color BlueDown = Color.FromArgb(18, 56, 123);
        public static readonly Color Amber = Color.FromArgb(218, 138, 0);
        public static readonly Color Green = Color.FromArgb(0, 118, 98);
        public static readonly Color GreenHover = Color.FromArgb(0, 104, 84);
        public static readonly Color WarningInk = Color.FromArgb(141, 79, 3);
        public static readonly Color Lake = Color.FromArgb(0, 103, 147);
        public static readonly Color Violet = Color.FromArgb(106, 57, 167);
        public static readonly Color Indigo = Color.FromArgb(79, 66, 175);
        public static readonly Color GreenDown = Color.FromArgb(0, 83, 72);
        public static readonly Color Danger = Color.FromArgb(196, 32, 55);
        public static readonly Color DangerHover = Color.FromArgb(174, 50, 66);
        public static readonly Color DangerDown = Color.FromArgb(148, 39, 54);
        // Only the standalone Excel installer uses the green palette, including its
        // dialogs, native caption, focus cues and disabled controls. Keep add-ins blue.
#if WPS_INSTALLER && WPS_EXCEL
        internal static readonly Color Accent = Color.FromArgb(16, 119, 71);
        internal static readonly Color AccentHover = Color.FromArgb(12, 100, 59);
        internal static readonly Color AccentDown = Color.FromArgb(12, 81, 54);
        public static readonly Color Canvas = Color.FromArgb(242, 248, 245);
        public static readonly Color GridHead = Color.FromArgb(230, 245, 237);
        public static readonly Color GridFrame = Color.FromArgb(193, 222, 206);
        public static readonly Color SelectBack = Color.FromArgb(210, 239, 223);
        public static readonly Color Ink = Color.FromArgb(20, 57, 42);
        public static readonly Color InkDim = Color.FromArgb(55, 99, 78);
        public static readonly Color Btn2Hover = Color.FromArgb(239, 250, 244);
        public static readonly Color Btn2Down = Color.FromArgb(220, 241, 229);
        public static readonly Color Btn2Border = Color.FromArgb(154, 201, 176);
        internal static readonly Color DisabledBack = Color.FromArgb(228, 240, 233);
        internal static readonly Color DisabledInk = Color.FromArgb(85, 119, 102);
#else
        internal static readonly Color Accent = Blue;
        internal static readonly Color AccentHover = BlueHover;
        internal static readonly Color AccentDown = BlueDown;
        public static readonly Color Canvas = Color.FromArgb(243, 247, 255);
        public static readonly Color GridHead = Color.FromArgb(230, 239, 255);
        public static readonly Color GridFrame = Color.FromArgb(199, 217, 244);
        public static readonly Color SelectBack = Color.FromArgb(210, 228, 255);
        public static readonly Color Ink = Color.FromArgb(21, 48, 94);
        public static readonly Color InkDim = Color.FromArgb(63, 91, 139);
        public static readonly Color Btn2Hover = Color.FromArgb(242, 246, 255);
        public static readonly Color Btn2Down = Color.FromArgb(229, 237, 252);
        public static readonly Color Btn2Border = Color.FromArgb(177, 202, 243);
        internal static readonly Color DisabledBack = Color.FromArgb(232, 240, 253);
        internal static readonly Color DisabledInk = Color.FromArgb(85, 110, 155);
#endif
        public static readonly Color BarBack = Canvas;
        public static readonly Color GridHeadInk = Ink;
        public static readonly Color GridLine = Color.FromArgb(226, 235, 252);
        public static readonly Color SelectInk = Color.FromArgb(30, 64, 140);
        public static readonly Color ZebraBack = Color.FromArgb(252, 253, 255);
        public static readonly Color SelfRowBack = Color.FromArgb(238, 245, 255);
        public static readonly Color SelfRowSel = Color.FromArgb(203, 224, 255);
        public static readonly Color Btn2Back = Color.White;

        // Fonts on WinForms controls can be disposed by individual forms. Keep
        // only a bounded set of templates per STA, always hand out a clone.
        private static readonly string[] BodyFonts = { "Microsoft YaHei UI", "Microsoft YaHei", "微软雅黑", "Segoe UI" };
        private static readonly string[] CodeFonts = { "Consolas", "Cascadia Mono", "Microsoft YaHei UI" };
        [ThreadStatic] private static Dictionary<Tuple<float, FontStyle>,Font> templates;
        public static Font MakeFont(float size, FontStyle style, Font fallback)
        {
            if (templates == null) templates = new Dictionary<Tuple<float, FontStyle>,Font>();
            var key = Tuple.Create(size, style);
            Font cached;
            if (!templates.TryGetValue(key, out cached))
            {
                cached = FindFont(BodyFonts, size, style, fallback);
                if (templates.Count >= 32 || Array.IndexOf(BodyFonts, cached.Name) < 0) return cached;
                templates.Add(key, cached);
            }
            return (Font)cached.Clone();
        }

        public static Font MonoFont(float size, Font fallback)
        {
            return FindFont(CodeFonts, size, FontStyle.Regular, fallback);
        }

        private static Font FindFont(string[] names, float size, FontStyle style, Font fallback)
        {
            foreach (string name in names)
            {
                try
                {
                    using (FontFamily family = new FontFamily(name))
                        return new Font(family, size, family.IsStyleAvailable(style) ? style : FontStyle.Regular, GraphicsUnit.Point);
                }
                catch { }
            }
            return new Font((fallback ?? SystemFonts.MessageBoxFont).FontFamily, size, style, GraphicsUnit.Point);
        }

        private sealed class DpiScale
        {
            internal float Value;
            internal DpiScale(Control control)
            {
                control.HandleCreated += Reset;
                control.HandleDestroyed += Reset;
                control.DpiChangedAfterParent += Reset;
                var form = control as Form;
                if (form != null) form.DpiChanged += Reset;
            }
            private void Reset(object sender, EventArgs args) { Value = 0; }
        }
        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<Control,DpiScale> scales =
            new System.Runtime.CompilerServices.ConditionalWeakTable<Control,DpiScale>();
        internal static float ScaleOf(Control control)
        {
            var scale = scales.GetValue(control, c => new DpiScale(c));
            if (scale.Value <= 0)
                using (Graphics g = control.IsHandleCreated ? control.CreateGraphics() : Graphics.FromHwnd(IntPtr.Zero))
                    scale.Value = g.DpiX / 96f;
            return scale.Value;
        }
        public static int Px(Control control, int value)
        { return (int)Math.Round(value * ScaleOf(control)); }

        public static void PrepareForm(Form form, Size preferred, Size minimum)
        {
#if WPS_WORD
            PrepareForm(form, preferred, minimum, "document", Accent);
#else
            PrepareForm(form, preferred, minimum, "table", Accent);
#endif
        }

        internal static Func<Form, string, bool> DialogSizeApplier;
        internal static Action<Form,string> DialogFormatApplier;
        internal static Func<Form,bool> PreviewActivationGuard;
        internal static Func<IWin32Window,string,string,MessageBoxButtons,MessageBoxIcon,MessageBoxDefaultButton,DialogResult> HostDialogPresenter;
        // Runtime width drags persist through this injected callback; the installer (which
        // compiles UiKit but not DialogFormatting) leaves it null, so grips simply skip saving.
        internal static Action<Form,Control,int> SaveControlWidth;
        // Runtime row-height drags persist through this injected callback. The key is a
        // synthetic id (e.g. "row.sources") owned by the dialog's layout, not by a control.
        internal static Action<Form,string,int> SaveRowHeight;
        internal static bool IsInertPreview(Form form) {return PreviewActivationGuard!=null&&PreviewActivationGuard(form);}

        public static void PrepareForm(Form form, Size preferred, Size minimum, string iconKind, Color accent, string dialogId = null)
        {
            form.AutoScaleDimensions = new SizeF(96f, 96f);
            form.AutoScaleMode = AutoScaleMode.Dpi;
            form.Font = MakeFont(10f, FontStyle.Regular, null);
            form.BackColor = Canvas;
            form.ForeColor = Ink;
            form.Load += delegate { BindEditors(form); };
            form.ClientSize = preferred;
            if (dialogId == null || DialogSizeApplier == null) form.MinimumSize = minimum;
            form.StartPosition = FormStartPosition.CenterScreen;
            UiWindowChrome.Attach(form, iconKind, accent);
            if(dialogId!=null&&DialogFormatApplier!=null)DialogFormatApplier(form,dialogId);
            bool managed=dialogId!=null&&DialogSizeApplier!=null&&DialogSizeApplier(form,dialogId);
            if(!managed)form.Shown += delegate
            {
                Rectangle area = Screen.FromControl(form).WorkingArea;
                // Host process DPI awareness is owned by WPS; never change it globally.
                form.MinimumSize = new Size(Math.Min(form.MinimumSize.Width, area.Width - 24), Math.Min(form.MinimumSize.Height, area.Height - 24));
                form.Size = new Size(Math.Min(form.Width, area.Width - 24), Math.Min(form.Height, area.Height - 24));
                form.Location = new Point(area.Left + (area.Width - form.Width) / 2, area.Top + (area.Height - form.Height) / 2);
            };
        }

        // Only pair adjacent controls in a horizontal row. A toolbar, navigation
        // strip or footer without an editor retains its normal button sizes.
        internal static void AlignRow(Control row)
        {
            var table = row as TableLayoutPanel;
            var flow = row as FlowLayoutPanel;
            if (table == null && (flow == null || flow.FlowDirection != FlowDirection.LeftToRight)) return;
            Control field = null, cell = null;
            int lastRow = -1;
            foreach (Control item in row.Controls)
            {
                if (table != null)
                {
                    int index = table.GetRow(item);
                    if (index < 0) index = table.GetPositionFromControl(item).Row;
                    if (lastRow != index) field = null;
                    lastRow = index;
                }
                Control input = item;
                if (item.GetType() == typeof(Panel) && item.Controls.Count == 1)
                    input = item.Controls[0];
                else if (item is FlowLayoutPanel && item.Controls.Count >= 2 &&
                    item.Controls[item.Controls.Count - 1] is WidthGrip)
                    input = item.Controls[item.Controls.Count - 2];
                var button = input as RoundedButton;
                if (button != null)
                {
                    if (field != null && !button.InlineEditor)
                    {
                        row.SuspendLayout();
                        try { button.AlignWith(field, cell); }
                        finally { row.ResumeLayout(true); }
                    }
                    continue;
                }
                var text = input as TextBox;
                field = input is IInlineEditorFrame || (text != null && !text.Multiline) || input is ComboBox || input is NumericUpDown ? input : null;
                cell = item;
            }
        }

        // Install once, after controls are built. Preserve explicit custom colours and grid editors.
        private static void BindEditors(Control parent)
        {
            if (parent.Controls.Count == 0) return;
            AlignRow(parent);
            foreach (Control editor in parent.Controls)
            {
                if (editor is DataGridView || editor is NumericUpDown) continue;
                TextBox text = editor as TextBox;
                if ((text != null && !text.ReadOnly && !text.Multiline) || editor is ComboBox)
                {
                    Color previous = Color.Empty;
                    editor.Enter += delegate
                    {
                        if (SystemInformation.HighContrast || editor.BackColor.ToArgb() != Color.White.ToArgb()) return;
                        previous = editor.BackColor;
                        editor.BackColor = SelectBack;
                    };
                    editor.Leave += delegate
                    {
                        if (!previous.IsEmpty && editor.BackColor == SelectBack) editor.BackColor = previous;
                        previous = Color.Empty;
                    };
                }
                else if (editor.HasChildren) BindEditors(editor);
            }
        }

        // Called only for an explicit user command, on the form's own STA.
        // Windows restores the previous normal/maximized placement via SW_RESTORE.
        [DllImport("user32.dll", EntryPoint = "ShowWindow")]
        private static extern bool RestoreWindow(IntPtr hwnd, int command);
        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        internal static void Present(Form form, IWin32Window owner)
        {
            if (form.IsDisposed || form.Disposing) return;
            if (!form.TopLevel || IsInertPreview(form)) { form.Show(); return; }
            IntPtr handle = owner == null ? IntPtr.Zero : owner.Handle;
            PrepareActivation(form, owner);
            if (handle != IntPtr.Zero && form.StartPosition == FormStartPosition.CenterScreen)
            {
                var area = Screen.FromHandle(handle).WorkingArea;
                form.StartPosition = FormStartPosition.Manual;
                form.Location = new Point(area.Left + Math.Max(0, area.Width - form.Width) / 2,
                    area.Top + Math.Max(0, area.Height - form.Height) / 2);
            }
            if (handle == IntPtr.Zero) form.Show(); else form.Show(owner);
            Raise(form);
        }

        internal static void Raise(Form form)
        {
            if (form == null || form.IsDisposed || form.Disposing || !form.TopLevel || IsInertPreview(form)) return;
            // A picker can temporarily hide its parent. Never unhide a form from
            // another session or take focus away from a modal child.
            if (!form.Visible || !form.Enabled || !form.IsHandleCreated) return;
            if (form.WindowState == FormWindowState.Minimized)
                RestoreWindow(form.Handle, 9);
            if (form.IsDisposed || !form.IsHandleCreated) return;
            if (GetForegroundWindow() != form.Handle)
            {
                form.BringToFront();
                form.Activate();
            }
        }

        // If the Ribbon reclaims focus when dismissing a menu, retry once, and
        // only while the original owner is still the foreground window.
        internal static void PrepareActivation(Form form, IWin32Window owner)
        {
            if (owner == null || owner.Handle == IntPtr.Zero || !form.TopLevel || IsInertPreview(form)) return;
            IntPtr handle = owner.Handle;
            form.Shown += delegate {
                if (form.IsDisposed || !form.IsHandleCreated) return;
                form.BeginInvoke((MethodInvoker)delegate {
                    if (GetForegroundWindow() == handle) Raise(form);
                });
            };
        }

        // Delay expensive host work until the window has painted. Do not pump nested messages.
        internal static void AfterFirstPaint(Form form, Action action)
        {
            form.Shown += delegate
            {
                if (form.IsDisposed || !form.IsHandleCreated || IsInertPreview(form)) return;
                form.Update();
                form.BeginInvoke(new Action(delegate
                {
                    if (!form.IsDisposed && !form.Disposing && !IsInertPreview(form)) action();
                }));
            };
        }

        // Route Escape through FormClosing so that pending work and unsaved
        // changes have the same protection as the native caption button.
        internal static void CloseOnEscape(Form window)
        {
            window.KeyPreview = true;
            window.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.Handled || e.KeyData != Keys.Escape) return;
                var combo = window.ActiveControl as ComboBox;
                var grid = window.ActiveControl as DataGridView;
                if ((combo != null && combo.DroppedDown) || (grid != null && grid.IsCurrentCellInEditMode)) return;
                e.Handled = e.SuppressKeyPress = true;
                window.Close();
            };
        }

        public static Label Label(string text, float size, bool bold)
        {
            Label label = new Label();
            label.Text = text;
            label.Font = MakeFont(size, bold ? FontStyle.Bold : FontStyle.Regular, null);
            label.ForeColor = Ink;
            label.AutoSize = false;
            label.Dock = DockStyle.Fill;
            label.TextAlign = ContentAlignment.MiddleLeft;
            label.AutoEllipsis = true;
            label.Margin = Padding.Empty;
            return label;
        }

        internal static void SectionMark(Label label, Color tone)
        {
            label.Padding = new Padding(label.Padding.Left + 11, label.Padding.Top, label.Padding.Right, label.Padding.Bottom);
            label.ForeColor = tone;
            label.Paint += delegate(object sender, PaintEventArgs e)
            {
                int width = Math.Max(2, (int)Math.Round(3 * e.Graphics.DpiX / 96f));
                int height = Math.Min(label.Height, Math.Max(10, label.Font.Height - 3));
                using (var brush = new SolidBrush(SystemInformation.HighContrast ? SystemColors.WindowText : tone))
                    e.Graphics.FillRectangle(brush, 1, (label.Height - height) / 2, width, height);
            };
        }

        public static UiCard Card(Control content, string title, Color? mark = null)
        {
            UiCard card = new UiCard();
            card.Dock = DockStyle.Fill;
            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Fill;
            layout.ColumnCount = 1;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.RowCount = string.IsNullOrEmpty(title) ? 1 : 2;
            if (!string.IsNullOrEmpty(title))
            {
                layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
                var caption = Label(title, 10f, true);
                if (mark.HasValue) SectionMark(caption, mark.Value);
                layout.Controls.Add(caption, 0, 0);
            }
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            content.Dock = DockStyle.Fill;
            content.Margin = Padding.Empty;
            layout.Controls.Add(content, 0, layout.RowCount - 1);
            card.Controls.Add(layout);
            return card;
        }

        public static FlowLayoutPanel ActionBar()
        {
            FlowLayoutPanel bar = new FlowLayoutPanel();
            bar.Dock = DockStyle.Fill;
            bar.AutoSize = true;
            bar.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            bar.WrapContents = true;
            bar.Margin = Padding.Empty;
            bar.Padding = new Padding(0, 4, 0, 0);
            bar.BackColor = Canvas;
            return bar;
        }

        public static RoundedButton Button(string text, int width)
        {
            RoundedButton button = new RoundedButton();
            button.Text = text;
            button.Size = new Size(width, 38);
            StyleSecondary(button);
            return button;
        }

        public static void StylePrimary(RoundedButton button) { StylePrimary(button, false); }
        public static void StylePrimary(RoundedButton button, bool green)
        {
            button.BaseColor = green ? Green : Accent;
            button.HoverColor = green ? GreenHover : AccentHover;
            button.DownColor = green ? GreenDown : AccentDown;
            button.ForeColor = Color.White;
            button.BorderColor = Color.Empty;
            button.Font = MakeFont(10f, FontStyle.Regular, button.Font);
        }

        public static void StyleSecondary(RoundedButton button)
        {
            button.BaseColor = Btn2Back;
            button.HoverColor = Btn2Hover;
            button.DownColor = Btn2Down;
            button.ForeColor = Ink;
            button.BorderColor = Btn2Border;
            button.Font = MakeFont(10f, FontStyle.Regular, button.Font);
        }

        public static void StyleDanger(RoundedButton button)
        {
            button.BaseColor = Danger;
            button.HoverColor = DangerHover;
            button.DownColor = DangerDown;
            button.ForeColor = Color.White;
            button.BorderColor = Color.Empty;
            button.Font = MakeFont(10f, FontStyle.Regular, button.Font);
        }

        // Scheme D (Frosted Sky Minimal): subtle top sheen, crisp sky border, comfortable typography.
        public static void StyleFrostedGlass(RoundedButton button, bool primary)
        {
            button.LiquidGlass = true;
            button.Radius = 9;
            if (primary)
            {
                button.BaseColor = Color.FromArgb(36, 99, 223);
                button.HoverColor = Color.FromArgb(45, 110, 235);
                button.DownColor = Color.FromArgb(26, 77, 181);
                button.ForeColor = Color.White;
                button.BorderColor = Color.FromArgb(26, 77, 181);
                button.Font = MakeFont(10.5f, FontStyle.Bold, button.Font);
            }
            else
            {
                button.BaseColor = Color.White;
                button.HoverColor = Color.FromArgb(233, 242, 255);
                button.DownColor = Color.FromArgb(219, 233, 255);
                button.ForeColor = Color.FromArgb(30, 68, 132);
                button.BorderColor = Color.FromArgb(182, 206, 242);
                button.Font = MakeFont(10.5f, FontStyle.Bold, button.Font);
            }
            button.Invalidate();
        }

        internal static int MeasureTextWidth(Control control, string text, Font font = null)
        {
            return TextRenderer.MeasureText(text ?? "", font ?? control.Font, Size.Empty,
                TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix).Width;
        }

        internal static float EffectiveScale(Control control, float baseFontSize)
        {
            float dpi = ScaleOf(control);
            float fontScale = control != null && !control.IsDisposed && control.Font != null && baseFontSize > 0
                ? control.Font.Size / baseFontSize
                : 1f;
            return Math.Max(dpi, fontScale);
        }

        internal static void FitButtonWidth(Button button, int minLogicalWidth = 0, int horizontalPad = 24)
        {
            if (button == null || button.IsDisposed) return;
            float scale = EffectiveScale(button, 9.5f);
            int textWidth = MeasureTextWidth(button, button.Text);
            int pad = (int)Math.Round(horizontalPad * scale);
            int minRequired = textWidth + pad;
            int target = Math.Max((int)Math.Round(minLogicalWidth * scale), minRequired);
            if (button.MinimumSize.Width < minRequired)
                button.MinimumSize = new Size(minRequired, button.MinimumSize.Height);
            if (button.Width < target)
                button.Width = target;
        }

        internal static void FitComboWidth(ComboBox combo, int minLogicalWidth = 0, int horizontalPad = 22)
        {
            if (combo == null || combo.IsDisposed) return;
            float scale = EffectiveScale(combo, 10f);
            int maxText = MeasureTextWidth(combo, combo.Text);
            foreach (object item in combo.Items)
            {
                string label = combo.GetItemText(item);
                int w = MeasureTextWidth(combo, label);
                if (w > maxText) maxText = w;
            }
            int arrow = Math.Max(SystemInformation.VerticalScrollBarWidth, (int)Math.Round(20 * scale));
            int needed = maxText + arrow + (int)Math.Round(horizontalPad * scale);
            int target = Math.Max((int)Math.Round(minLogicalWidth * scale), needed);
            if (combo.MinimumSize.Width < needed)
                combo.MinimumSize = new Size(needed, combo.MinimumSize.Height);
            if (combo.Width < target)
                combo.Width = target;
            if (combo.DropDownWidth < target)
                combo.DropDownWidth = target;
        }

        internal static TableLayoutPanel TaskHeading(string title, Label note)
        {
            var caption = Label(title, 13f, true);
            caption.AutoSize = note.AutoSize = true;
            caption.ForeColor = Color.White;
            note.ForeColor = Color.FromArgb(216, 233, 255);
            caption.UseMnemonic = note.UseMnemonic = false;
            var bar = new TableLayoutPanel
            {
                Dock = DockStyle.Top, Margin = new Padding(0, 0, 0, 8),
                AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2, RowCount = 1, BackColor = BlueDown,
                Padding = new Padding(15, 10, 15, 10)
            };
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            caption.Dock = note.Dock = DockStyle.None;
            caption.Anchor = AnchorStyles.Left;
            note.Anchor = AnchorStyles.Right;
            bar.Controls.Add(caption, 0, 0);
            bar.Controls.Add(note, 1, 0);
            return bar;
        }

        [DllImport("user32.dll", EntryPoint = "SendMessageW", CharSet = CharSet.Unicode)]
        private static extern IntPtr SendCueBanner(IntPtr hwnd, int msg, IntPtr wParam, string lParam);

        internal static void SetCueBanner(TextBox box, string text)
        {
            if (box == null || box.IsDisposed) return;
            Action apply = delegate
            {
                if (!box.IsDisposed && box.IsHandleCreated)
                    SendCueBanner(box.Handle, 0x1501, new IntPtr(1), text ?? "");
            };
            box.HandleCreated += delegate { apply(); };
            apply();
        }

        internal static void EmphasizeTaskButton(RoundedButton button, bool primary)
        {
            button.BaseColor = primary ? Blue : Color.White;
            button.HoverColor = primary ? BlueHover : Color.FromArgb(237, 244, 255);
            button.DownColor = primary ? BlueDown : Color.FromArgb(214, 230, 255);
            button.ForeColor = primary ? Color.White : Blue;
            button.BorderColor = primary ? Color.Empty : Color.FromArgb(179, 205, 247);
            button.Invalidate();
        }

        public static void StyleGrid(DataGridView grid)
        {
            grid.BackgroundColor = Color.White;
            grid.BorderStyle = BorderStyle.None;
            grid.EnableHeadersVisualStyles = false;
            grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            grid.ColumnHeadersHeight = 38;
            grid.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None;
            grid.ColumnHeadersDefaultCellStyle.BackColor = GridHead;
            grid.ColumnHeadersDefaultCellStyle.ForeColor = GridHeadInk;
            grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = GridHead;
            grid.ColumnHeadersDefaultCellStyle.SelectionForeColor = GridHeadInk;
            grid.ColumnHeadersDefaultCellStyle.Font = MakeFont(9f, FontStyle.Bold, null);
            grid.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.False;
            grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            grid.ColumnHeadersDefaultCellStyle.Padding = new Padding(8, 0, 8, 0);
            grid.RowTemplate.Height = 34;
            grid.DefaultCellStyle.BackColor = Color.White;
            grid.DefaultCellStyle.ForeColor = Ink;
            grid.DefaultCellStyle.Font = MakeFont(10f, FontStyle.Regular, null);
            grid.DefaultCellStyle.Padding = new Padding(8, 0, 8, 0);
            grid.DefaultCellStyle.SelectionBackColor = SelectBack;
            grid.DefaultCellStyle.SelectionForeColor = SelectInk;
            grid.AlternatingRowsDefaultCellStyle.BackColor = ZebraBack;
            grid.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            grid.GridColor = GridLine;
            grid.HandleCreated += delegate
            {
                grid.ColumnHeadersHeight = Px(grid, 38);
                grid.RowTemplate.Height = Px(grid, 34);
                if (!grid.VirtualMode) foreach (DataGridViewRow row in grid.Rows) row.Height = grid.RowTemplate.Height;
                int padding = Px(grid, 8);
                grid.ColumnHeadersDefaultCellStyle.Padding = new Padding(padding, 0, padding, 0);
                grid.DefaultCellStyle.Padding = new Padding(padding, 0, padding, 0);
                AutoFitColumns(grid);
            };
        }

        public static void AutoFitColumns(DataGridView grid)
        {
            // Disposal clears the columns one by one and can raise layout and
            // row events on the way; a grid being torn down is never fitted.
            if (grid == null || grid.IsDisposed || grid.Disposing || grid.Columns.Count == 0) return;
            var local = grid as IGridColumnFit;
            if (local != null && local.TryFitColumns()) return;
            EnsureGridHeaders(grid);
            float scale;
            using (Graphics g = grid.CreateGraphics())
                scale = Math.Max(g.DpiX / 96f, (grid.DefaultCellStyle.Font ?? grid.Font).Size / 10f);
            var measure=columnMeasures.GetValue(grid,g=>new ColumnMeasure(g));
            var signature=new System.Text.StringBuilder(scale.ToString(System.Globalization.CultureInfo.InvariantCulture));
            foreach(DataGridViewColumn column in grid.Columns)signature.Append('|').Append(column.HeaderText).Append(':').Append(column.MinimumWidth).Append(':').Append(column.Tag).Append(':').Append(column.AutoSizeMode);
            string stamp=signature.ToString();
            if(measure.Measured==measure.Version&&measure.Signature==stamp)return;
            foreach (DataGridViewColumn col in Attached(grid))
            {
                int need = col.MinimumWidth;
                col.MinimumWidth = Math.Max((int)(50 * scale), need);
                if (col.AutoSizeMode == DataGridViewAutoSizeColumnMode.Fill) continue;
                grid.AutoResizeColumn(col.Index, DataGridViewAutoSizeColumnMode.AllCells);
                int cap = col.Tag is int ? Math.Max(need, (int)((int)col.Tag * scale)) : int.MaxValue;
                col.Width = Math.Max(col.MinimumWidth, Math.Min(col.Width, cap));
            }
            measure.Measured=measure.Version;
            // Minimum widths may grow during this pass; cache the resulting state.
            signature.Clear().Append(scale.ToString(System.Globalization.CultureInfo.InvariantCulture));
            foreach(DataGridViewColumn column in grid.Columns)signature.Append('|').Append(column.HeaderText).Append(':').Append(column.MinimumWidth).Append(':').Append(column.Tag).Append(':').Append(column.AutoSizeMode);
            measure.Signature=signature.ToString();
        }

        // Headers are single-line labels. Their font may be explicitly customized,
        // including regular weight; width caps apply to body text, never to a header.
        // This helper has no dependency on an add-in form or ResultGrid, since UiKit
        // is also compiled into the standalone installer.
        // A snapshot of the columns still attached to the grid: a column being
        // removed has no DataGridView and its inherited style cannot be read.
        private static List<DataGridViewColumn> Attached(DataGridView grid)
        {
            var result = new List<DataGridViewColumn>();
            foreach (DataGridViewColumn column in grid.Columns) if (column != null && column.DataGridView == grid) result.Add(column);
            return result;
        }
        internal static void EnsureGridHeaders(DataGridView grid)
        {
            if (grid == null || grid.IsDisposed || grid.Disposing) return;
            if (updatingGridHeaders == null) updatingGridHeaders = new HashSet<DataGridView>();
            if (!updatingGridHeaders.Add(grid)) return;
            try
            {
                grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                grid.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.False;
                int height = Px(grid, 38);
                using (Graphics graphics = grid.CreateGraphics())
                {
                    foreach (DataGridViewColumn column in Attached(grid))
                    {
                        // 释放期清列时列已脱离网格，此时读 InheritedStyle 会抛空引用；
                        // 未挂在本网格上的列一律跳过，正常布局路径不受影响。
                        if (column.DataGridView != grid) continue;
                        column.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter;
                        column.HeaderCell.Style.WrapMode = DataGridViewTriState.False;
                        var style = column.HeaderCell.InheritedStyle;
                        Font font = style.Font ?? grid.Font;
                        Size text = TextRenderer.MeasureText(graphics, column.HeaderText ?? "", font, Size.Empty, GridHeaderTextFlags);
                        int sorting = column.SortMode == DataGridViewColumnSortMode.NotSortable ? 0 : Px(grid, 18);
                        column.MinimumWidth = Math.Max(Px(grid, 50), text.Width + style.Padding.Horizontal + Px(grid, 12) + sorting);
                        height = Math.Max(height, text.Height + style.Padding.Vertical + Px(grid, 12));
                    }
                }
                grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
                if (grid.ColumnHeadersHeight != height) grid.ColumnHeadersHeight = height;
            }
            finally { updatingGridHeaders.Remove(grid); }
        }

        internal static GraphicsPath RoundRect(RectangleF rect, float radius)
        {
            GraphicsPath path = new GraphicsPath();
            float d = Math.Min(radius * 2, Math.Min(rect.Width, rect.Height));
            if (d <= 0) { path.AddRectangle(rect); return path; }
            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        // Wraps an input with an optional leading label and a trailing WidthGrip inside a
        // non-wrapping FlowLayoutPanel. Every interactive dialog uses this so dragged
        // widths persist through DialogFormatting. Path-selection boxes stay ungripped.
        public static FlowLayoutPanel Grip(Control input, Control leading)
        {
            var field = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0, 0, 12, 0) };
            // 按钮的 Margin.Bottom=8（RoundedButton 构造里设的）是为底部按钮栏准备的；
            // 放在行内会把这一格撑到 46px（同行的文本框格只有 34px），
            // 单行布局按最高格取高 → 每个输入组下方凭空多出约 12px 空白。这里清掉底边距。
            if (input is Button) input.Margin = new Padding(0, 0, 8, 0);
            else input.Margin = new Padding(3, 0, 3, 0);   // 收紧上下边距，行内不需要
            // 前导标签上边距原为 8，会把包装器撑得比输入框高出一截（输入框顶对齐后下方留白）
            if (leading != null) field.Controls.Add(leading);
            field.Controls.Add(input);
            field.Controls.Add(new WidthGrip(input));
            return field;
        }

        public static FlowLayoutPanel Grip(Control input, string label)
        {
            Label lead = string.IsNullOrEmpty(label) ? null : new Label { Text = label, AutoSize = true, Margin = new Padding(3, 6, 6, 2) };
            return Grip(input, lead);
        }
    }

    // A temporary child HWND above sibling controls. It is never inserted into
    // the WinForms layout tree, measured by AutoSize, or saved in user formats.
    internal sealed class ResizeGuide : IDisposable, IMessageFilter
    {
        private sealed class Strip : Control
        {
            private readonly Control surface;
            public Strip(Control owner)
            {
                surface = owner;
                TabStop = false;
                BackColor = SystemInformation.HighContrast ? SystemColors.Highlight : Ui.Blue;
                SetStyle(ControlStyles.UserPaint | ControlStyles.Opaque | ControlStyles.AllPaintingInWmPaint, true);
            }
            protected override CreateParams CreateParams
            {
                get
                {
                    var p = base.CreateParams;
                    p.Parent = surface.Handle;
                    p.Style |= 0x48000000; // WS_CHILD | WS_DISABLED
                    return p;
                }
            }
            protected override void OnPaint(PaintEventArgs e) { e.Graphics.Clear(BackColor); }
            [DllImport("user32.dll")]
            private static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int cx, int cy, int flags);
            private Rectangle last;
            internal void MoveTo(Rectangle rect)
            {
                if (rect == last) return;
                var old = last; last = rect;
                if (rect.IsEmpty) { Hide(); }
                else SetWindowPos(Handle, IntPtr.Zero, rect.Left, rect.Top, rect.Width, rect.Height, 0x0050); // NOACTIVATE | SHOWWINDOW
                if (!old.IsEmpty && !surface.IsDisposed) surface.Invalidate(old, true);
            }
        }
        private readonly Control surface;
        private readonly Action cancel;
        private readonly int thickness;
        private Strip vertical, horizontal;
        private bool disposed;
        internal ResizeGuide(Control source, Action cancelDrag)
        {
            surface = source.TopLevelControl ?? source;
            cancel = cancelDrag;
            thickness = Math.Max(2, Ui.Px(source, 2));
            Application.AddMessageFilter(this);
        }
        internal void Preview(Rectangle screenBounds, bool width, bool height)
        {
            if (disposed || !surface.Visible || !surface.IsHandleCreated || surface.IsDisposed) return;
            var rect = surface.RectangleToClient(screenBounds);
            var area = surface.ClientRectangle;
            if (width)
            {
                if (vertical == null) vertical = new Strip(surface);
                int x = Math.Max(0, Math.Min(rect.Right, area.Right - thickness));
                vertical.MoveTo(Rectangle.Intersect(area, new Rectangle(x, rect.Top, thickness, rect.Height)));
            }
            if (height)
            {
                if (horizontal == null) horizontal = new Strip(surface);
                int y = Math.Max(0, Math.Min(rect.Bottom, area.Bottom - thickness));
                horizontal.MoveTo(Rectangle.Intersect(area, new Rectangle(rect.Left, y, rect.Width, thickness)));
            }
        }
        public bool PreFilterMessage(ref Message m)
        {
            if (disposed || m.Msg != 0x100 || m.WParam != (IntPtr)Keys.Escape) return false;
            cancel(); return true;
        }
        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            Application.RemoveMessageFilter(this);
            if (vertical != null) { vertical.MoveTo(Rectangle.Empty); vertical.Dispose(); }
            if (horizontal != null) { horizontal.MoveTo(Rectangle.Empty); horizontal.Dispose(); }
        }
    }

    // The framework splitter normally draws a reversible screen rectangle.
    // Use the same local indicator as the custom grips for mouse resizing.
    internal sealed class GuidedSplitContainer : SplitContainer
    {
        private ResizeGuide guide;
        private Point origin;
        private int initial;
        private bool Vertical { get { return Orientation == Orientation.Vertical; } }
        private int Pending(Point point)
        {
            int delta = Vertical ? point.X - origin.X : point.Y - origin.Y;
            int limit = (Vertical ? ClientSize.Width : ClientSize.Height) - SplitterWidth - Panel2MinSize;
            return Math.Max(Panel1MinSize, Math.Min(limit, initial + delta));
        }
        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left || IsSplitterFixed || Panel1Collapsed || Panel2Collapsed || !SplitterRectangle.Contains(e.Location))
            { base.OnMouseDown(e); return; }
            CancelDrag();
            origin = e.Location; initial = SplitterDistance; Capture = true;
            if (Capture) guide = new ResizeGuide(this, CancelDrag);
        }
        protected override void OnMouseMove(MouseEventArgs e)
        {
            if (guide == null) { base.OnMouseMove(e); return; }
            if (!Capture || (e.Button & MouseButtons.Left) == 0) { CancelDrag(); return; }
            int next = Pending(e.Location);
            guide.Preview(RectangleToScreen(new Rectangle(0, 0, Vertical ? next : Width, Vertical ? Height : next)), Vertical, !Vertical);
        }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            if (guide == null) { base.OnMouseUp(e); return; }
            bool commit = Capture && e.Button == MouseButtons.Left;
            int next = Pending(e.Location);
            CancelDrag();
            if (commit && next != SplitterDistance) SplitterDistance = next;
        }
        private void CancelDrag()
        {
            if (guide == null) return;
            guide.Dispose(); guide = null; Capture = false;
        }
        protected override void OnMouseCaptureChanged(EventArgs e) { if (!Capture) CancelDrag(); base.OnMouseCaptureChanged(e); }
        protected override void OnVisibleChanged(EventArgs e) { if (!Visible) CancelDrag(); base.OnVisibleChanged(e); }
        protected override void OnHandleDestroyed(EventArgs e) { CancelDrag(); base.OnHandleDestroyed(e); }
    }

    // A thin drag handle placed after an input; dragging left/right resizes the input
    // so long values can be revealed without touching the saved dialog formats.
    // Committing writes through DialogFormatting so any registered form persists.
    // Two placement modes: embedded (target in a FlowLayoutPanel, grip flows after it)
    // and floating (target anywhere else, grip joins target.Parent and tracks its edge).
    // A drag is provisional until left-button release; capture/lifetime loss restores it.
    internal sealed class WidthGrip : Control
    {
        private const int MinimumWidth = 40;
        private readonly Control target;
        private int anchorX, anchorWidth;
        private ResizeGuide guide;
        internal int PendingWidth { get; private set; }
        private int WidthAt(Point location)
        {
            int minimum = Math.Max(MinimumWidth, target.MinimumSize.Width);
            int maximum = target.MaximumSize.Width > 0 ? target.MaximumSize.Width : Ui.Px(this,4096);
            return Math.Max(minimum, Math.Min(maximum, anchorWidth + PointToScreen(location).X - anchorX));
        }
        private bool dragging, floating, repositioning;
        internal WidthGrip(Control target)
        {
            this.target = target;
            Width = 7; Margin = new Padding(0); Cursor = Cursors.SizeWE;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.Opaque | ControlStyles.ResizeRedraw, true);
            target.SizeChanged += OnTargetBoundsChanged;
            target.LocationChanged += OnTargetBoundsChanged;
            target.ParentChanged += OnTargetParentChanged;
            target.VisibleChanged += OnTargetVisibilityChanged;
            target.Disposed += OnTargetDisposed;
            Height = target.Height;
            Visible = target.Visible;
            OnTargetParentChanged(null, null);
        }
        private void OnTargetVisibilityChanged(object sender, EventArgs e) { if (!target.Visible) CancelDrag(); Visible = target.Visible; }
        private void OnTargetDisposed(object sender, EventArgs e) { CancelDrag(); }
        private void OnTargetParentChanged(object sender, EventArgs e)
        {
            CancelDrag();
            floating = !(target.Parent is FlowLayoutPanel);
            if (floating)
            {
                var host = target.Parent;
                if (host != null && Parent != host)
                {
                    if (Parent != null) Parent.Controls.Remove(this);
                    host.Controls.Add(this);
                    BringToFront();
                }
            }
            OnTargetBoundsChanged(null, null);
        }
        private void OnTargetBoundsChanged(object sender, EventArgs e)
        {
            if (IsDisposed || target == null) return;
            Height = target.Height;
            if (floating && target.Parent != null && !repositioning)
            {
                repositioning = true;
                try
                {
                    int x = target.Right;
                    int y = target.Top + (target.Height - Height) / 2;
                    if (Left != x || Top != y) SetBounds(x, y, Width, target.Height);
                }
                finally { repositioning = false; }
            }
        }
        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left && !IsDisposed && !target.IsDisposed)
            {
                CancelDrag(); anchorX = PointToScreen(e.Location).X; anchorWidth = target.Width;
                PendingWidth = anchorWidth;
                dragging = true; Capture = true;
                if (!Capture) CancelDrag();
                else guide = new ResizeGuide(this, CancelDrag);
            }
            base.OnMouseDown(e);
        }
        protected override void OnMouseMove(MouseEventArgs e)
        {
            if (dragging)
            {
                if (!Capture || (e.Button & MouseButtons.Left) == 0 || target.IsDisposed) CancelDrag();
                else
                {
                    PendingWidth = WidthAt(e.Location);
                    guide.Preview(new Rectangle(target.PointToScreen(Point.Empty), new Size(PendingWidth, target.Height)), true, false);
                }
            }
            base.OnMouseMove(e);
        }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            if (dragging)
            {
                if (e.Button == MouseButtons.Left && Capture && !target.IsDisposed)
                {
                    int width = WidthAt(e.Location);
                    CancelDrag();
                    if (width != anchorWidth && !target.IsDisposed)
                    {
                        target.Width = width;
                        CommitWidth();
                    }
                }
                else CancelDrag();
            }
            base.OnMouseUp(e);
        }
        private void CommitWidth()
        {
            var form = FindForm();
            if (form == null || form.IsDisposed) return;
            if (Ui.SaveControlWidth == null) return;
            float scale;
            using (var g = form.CreateGraphics()) scale = g.DpiX / 96f;
            Ui.SaveControlWidth(form, target, (int)Math.Round(target.Width / scale));
        }
        private void CancelDrag()
        {
            if (!dragging) return;
            dragging = false;
            if (guide != null) { guide.Dispose(); guide = null; }
            Capture = false;
        }
        protected override void OnMouseCaptureChanged(EventArgs e) { if (dragging && !Capture) CancelDrag(); base.OnMouseCaptureChanged(e); }
        protected override void OnVisibleChanged(EventArgs e) { if (!Visible) CancelDrag(); base.OnVisibleChanged(e); }
        protected override void OnEnabledChanged(EventArgs e) { if (!Enabled) CancelDrag(); base.OnEnabledChanged(e); }
        protected override void OnParentChanged(EventArgs e) { CancelDrag(); base.OnParentChanged(e); }
        protected override void OnHandleDestroyed(EventArgs e) { CancelDrag(); base.OnHandleDestroyed(e); }
        protected override void OnPaint(PaintEventArgs e)
        {
            // 与 RowGrip 一致，先清画布再画装饰：本控件声明了 Opaque 且 OnPaintBackground 为空，
            // 表面完全自绘——「打开即最大化」会让拖柄随布局骤变整块重绘，
            // 不清底就会露出未初始化的 GDI 表面（实测整条变黑）。
            e.Graphics.Clear(Ui.Canvas);
            using (var brush = new SolidBrush(Color.FromArgb(150, SystemColors.ControlDark)))
                for (int i = 1; i <= 3; i++) e.Graphics.FillRectangle(brush, Width * i / 4, Height / 4, 1, Height / 2);
        }
        protected override void OnPaintBackground(PaintEventArgs e)
        {
            // 双保险：OnPaint 已清一次，这里再清一次，避免任何自绘时序差异露出未初始化表面。
            using (var brush = new SolidBrush(Ui.Canvas)) e.Graphics.FillRectangle(brush, ClientRectangle);
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing && target != null)
            {
                CancelDrag();
                target.SizeChanged -= OnTargetBoundsChanged;
                target.LocationChanged -= OnTargetBoundsChanged;
                target.ParentChanged -= OnTargetParentChanged;
                target.VisibleChanged -= OnTargetVisibilityChanged;
                target.Disposed -= OnTargetDisposed;
            }
            base.Dispose(disposing);
        }
    }

    // A horizontal drag strip placed under a section. Dragging up/down resizes the two
    // TableLayoutPanel rows it spans (the box above and the next content box below), so a
    // long list can be given more room. Heights are stored under synthetic keys that no
    // control owns, so the generic DialogControlSizing.Apply never re-lays them out; the
    // dialog itself reads them back on load.
    // Cancellation restores RowStyle types and values, not just measured pixel heights.
    internal sealed class RowGrip : Control
    {
        private const int GripHeight = 8;
        private readonly TableLayoutPanel host;
        private readonly int above, below, minAbove, minBelow; // Minimums are 96-DPI logical pixels.
        private readonly string saveKey;
        private readonly bool fixedBelow;   // true：只改 above 行高，below 行（如按钮栏 AutoSize）保持不动
        private int anchorY, aboveHeight, belowHeight;
        private ResizeGuide guide;
        private int upperLimit, lowerLimit;
        internal int PendingHeight { get; private set; }
        private int HeightAt(Point point)
        {
            int delta = PointToScreen(point).Y - anchorY;
            return Math.Max(lowerLimit, Math.Min(upperLimit, aboveHeight + delta));
        }
        private bool dragging;
        internal RowGrip(TableLayoutPanel layout, int aboveRow, int belowRow, string key, int minimumAbove, int minimumBelow)
            : this(layout, aboveRow, belowRow, key, minimumAbove, minimumBelow, false) { }
        internal RowGrip(TableLayoutPanel layout, int aboveRow, int belowRow, string key, int minimumAbove, int minimumBelow, bool fixedBelowRow)
        {
            host = layout; above = aboveRow; below = belowRow; saveKey = key;
            minAbove = minimumAbove; minBelow = minimumBelow; fixedBelow = fixedBelowRow;
            Height = GripHeight; Margin = new Padding(0); Dock = DockStyle.Fill; Cursor = Cursors.SizeNS;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.Opaque | ControlStyles.ResizeRedraw, true);
            host.Disposed += OnHostDisposed;
        }
        private void OnHostDisposed(object sender, EventArgs e) { CancelDrag(); }
        private void Fix(int row, float height)
        { host.RowStyles[row].SizeType = SizeType.Absolute; host.RowStyles[row].Height = height; }
        private bool Begin(Point location)
        {
            if (host.IsDisposed || above < 0 || below < 0 || above >= host.RowStyles.Count || below >= host.RowStyles.Count) return false;
            int[] heights = host.GetRowHeights();
            if (above >= heights.Length || below >= heights.Length) return false;
            anchorY = PointToScreen(location).Y; aboveHeight = heights[above]; belowHeight = heights[below];
            // A paired resize redistributes its original height; impossible
            // minimums must not expand the surrounding layout on mouse-down.
            lowerLimit = Ui.Px(this, minAbove);
            upperLimit = fixedBelow ? Ui.Px(this,4096) : aboveHeight + belowHeight - Ui.Px(this, minBelow);
            if (fixedBelow && host.Dock == DockStyle.Fill && !host.AutoScroll)
            {
                // Keep the progress row and footer reachable. Percent rows can
                // donate height down to the minimum declared by the other grips.
                int room = host.ClientSize.Height - host.Padding.Vertical;
                for (int i = 0; i < heights.Length; i++)
                {
                    if (i == above) continue;
                    if (i >= host.RowStyles.Count || host.RowStyles[i].SizeType != SizeType.Percent)
                    { room -= heights[i]; continue; }
                    int minimum = 0;
                    foreach (Control c in host.Controls)
                    {
                        var other = c as RowGrip;
                        if (other != null && other.above == i) minimum = Math.Max(minimum, Ui.Px(this,other.minAbove));
                    }
                    room -= Math.Min(heights[i], minimum);
                }
                upperLimit = Math.Min(upperLimit, room);
            }
            PendingHeight = aboveHeight;
            if (upperLimit < lowerLimit) return false;
            return true;
        }
        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left && !IsDisposed)
            {
                CancelDrag();
                if (Begin(e.Location))
                {
                    dragging = true; Capture = true;
                    if (!Capture) CancelDrag();
                    else guide = new ResizeGuide(this, CancelDrag);
                }
            }
            base.OnMouseDown(e);
        }
        protected override void OnMouseMove(MouseEventArgs e)
        {
            if (dragging)
            {
                if (!Capture || (e.Button & MouseButtons.Left) == 0 || host.IsDisposed) { CancelDrag(); base.OnMouseMove(e); return; }
                PendingHeight = HeightAt(e.Location);
                var point = PointToScreen(Point.Empty);
                int y = point.Y + Height / 2 + PendingHeight - aboveHeight;
                guide.Preview(new Rectangle(point.X, y - 1, Width, 1), false, true);
            }
            base.OnMouseMove(e);
        }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            if (dragging)
            {
                if (e.Button == MouseButtons.Left && Capture && !host.IsDisposed)
                {
                    int next = HeightAt(e.Location);
                    CancelDrag();
                    if (next != aboveHeight && !host.IsDisposed)
                    {
                        host.SuspendLayout();
                        try
                        {
                            Fix(above, next);
                            if (!fixedBelow) Fix(below, aboveHeight + belowHeight - next);
                        }
                        finally { host.ResumeLayout(true); }
                        host.Invalidate(true);
                        Commit();
                    }
                }
                else CancelDrag();
            }
            base.OnMouseUp(e);
        }
        private void Commit()
        {
            Form form = FindForm();
            if (form == null || form.IsDisposed || string.IsNullOrEmpty(saveKey) || Ui.SaveRowHeight == null) return;
            float scale;
            using (Graphics g = form.CreateGraphics()) scale = g.DpiX / 96f;
            Ui.SaveRowHeight(form, saveKey, (int)Math.Round(host.RowStyles[above].Height / scale));
        }
        private void CancelDrag()
        {
            if (!dragging) return;
            dragging = false;
            if (guide != null) { guide.Dispose(); guide = null; }
            Capture = false;
        }
        protected override void OnMouseCaptureChanged(EventArgs e) { if (dragging && !Capture) CancelDrag(); base.OnMouseCaptureChanged(e); }
        protected override void OnVisibleChanged(EventArgs e) { if (!Visible) CancelDrag(); base.OnVisibleChanged(e); }
        protected override void OnEnabledChanged(EventArgs e) { if (!Enabled) CancelDrag(); base.OnEnabledChanged(e); }
        protected override void OnParentChanged(EventArgs e) { CancelDrag(); base.OnParentChanged(e); }
        protected override void OnHandleDestroyed(EventArgs e) { CancelDrag(); base.OnHandleDestroyed(e); }
        protected override void Dispose(bool disposing)
        {
            if (disposing) { CancelDrag(); host.Disposed -= OnHostDisposed; }
            base.Dispose(disposing);
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.Clear(Ui.Canvas);
            using (Pen pen = new Pen(Ui.GridFrame)) e.Graphics.DrawLine(pen, 0, Height / 2 - 1, Width, Height / 2 - 1);
            using (SolidBrush brush = new SolidBrush(Color.FromArgb(150, SystemColors.ControlDark)))
                for (int i = 0; i < 3; i++) e.Graphics.FillRectangle(brush, Width / 2 - 6 + i * 5, Height / 2 - 1, 2, 2);
        }
        protected override void OnPaintBackground(PaintEventArgs e) { }
    }

    // Native caption buttons, resizing, system menu and snap remain owned by Windows.
    // This binding follows the form's handle and owns only its generated icon.
    internal sealed class UiWindowChrome : NativeWindow
    {
        private readonly Form _owner;
        private readonly Icon _icon;
        private static readonly Dictionary<IntPtr, Color> CaptionColors = new Dictionary<IntPtr, Color>();

        private UiWindowChrome(Form owner, string iconKind, Color accent)
        {
            _owner = owner;
            _icon = UiIcons.CreateWindowIcon(iconKind, accent);
            owner.Icon = _icon;
            owner.ShowIcon = true;
            owner.HandleCreated += delegate { BindHandle(); };
            owner.HandleDestroyed += delegate { if (Handle != IntPtr.Zero) ReleaseHandle(); };
            // DWM stores caption attributes for the life of the HWND.
            // Theme, DPI and composition changes are handled in WndProc.
            owner.Disposed += delegate {
                if (Handle != IntPtr.Zero) ReleaseHandle();
                if (owner.Icon == _icon) owner.Icon = null;
                _icon.Dispose();
            };
            if (owner.IsHandleCreated) BindHandle();
        }

        internal static void Attach(Form owner, string iconKind, Color accent)
        {
            if(Ui.IsInertPreview(owner))return;
            new UiWindowChrome(owner, iconKind, accent);
        }

        internal static void SetCaptionColor(Form owner, Color caption)
        {
            IntPtr bound = IntPtr.Zero;
            owner.HandleCreated += delegate {
                if (owner.IsHandleCreated)
                {
                    bound = owner.Handle;
                    lock (CaptionColors) CaptionColors[bound] = caption;
                }
                ApplyPaletteOf(owner);
            };
            owner.HandleDestroyed += delegate {
                lock (CaptionColors) CaptionColors.Remove(bound);
                bound = IntPtr.Zero;
            };
            owner.Disposed += delegate {
                lock (CaptionColors) CaptionColors.Remove(bound);
            };
            if (owner.IsHandleCreated)
            {
                bound = owner.Handle;
                lock (CaptionColors) CaptionColors[bound] = caption;
            }
        }

        private static void ApplyPaletteOf(Form owner)
        {
            if (owner.IsHandleCreated)
                TryApplyPalette(owner.Handle, SystemInformation.HighContrast);
        }

        private void BindHandle()
        {
            if (Handle != IntPtr.Zero) ReleaseHandle();
            AssignHandle(_owner.Handle);
            ApplyPalette();
        }

        private void ApplyPalette()
        {
            if (Handle != IntPtr.Zero) TryApplyPalette(Handle, SystemInformation.HighContrast);
        }

        protected override void WndProc(ref Message message)
        {
            base.WndProc(ref message);
            // WM_SETTINGCHANGE, WM_THEMECHANGED, WM_DWMCOMPOSITIONCHANGED, WM_DPICHANGED.
            if (message.Msg == 0x001A || message.Msg == 0x031A || message.Msg == 0x031E || message.Msg == 0x02E0)
                ApplyPalette();
        }

        internal static bool TryApplyPalette(IntPtr handle, bool highContrast)
        {
            if (handle == IntPtr.Zero) return false;
            // COLORREF is RGB, not the ARGB value returned by Color.ToArgb().
            int border = highContrast ? -1 : ColorRef(Ui.GridFrame);
            Color captionColor;
            lock (CaptionColors) if (!CaptionColors.TryGetValue(handle, out captionColor)) captionColor = Ui.Canvas;
            int caption = highContrast ? -1 : ColorRef(captionColor);
            int text = highContrast ? -1 : ColorRef(Ui.Ink);
            if (!highContrast) SetAttribute(handle, 20, 0); // Keep the light UI's native caption light.
            SetAttribute(handle, 33, highContrast ? 0 : 2); // Default / rounded native corners.
            bool borderSet = SetAttribute(handle, 34, border);
            bool captionSet = SetAttribute(handle, 35, caption);
            bool textSet = SetAttribute(handle, 36, text);
            return borderSet && captionSet && textSet;
        }

        private static int ColorRef(Color color) { return color.R | (color.G << 8) | (color.B << 16); }

        private static bool SetAttribute(IntPtr handle, int attribute, int value)
        {
            try { return DwmSetWindowAttribute(handle, attribute, ref value, sizeof(int)) == 0; }
            catch (DllNotFoundException) { return false; }
            catch (EntryPointNotFoundException) { return false; }
        }

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr handle, int attribute, ref int value, int size);
    }

    internal sealed class BufferedTableLayoutPanel : TableLayoutPanel
    {
        internal BufferedTableLayoutPanel() { DoubleBuffered = true; ResizeRedraw = true; }
    }

    internal sealed class BufferedFlowLayoutPanel : FlowLayoutPanel
    {
        internal BufferedFlowLayoutPanel() { DoubleBuffered = true; ResizeRedraw = true; }
    }

    internal class UiCard : Panel
    {
        public UiCard()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Color.White;
            Padding = new Padding(12);
            Margin = new Padding(0, 0, 0, 12);
        }
        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(Parent != null ? Parent.BackColor : Ui.Canvas);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using (GraphicsPath path = Ui.RoundRect(new RectangleF(.5f, .5f, Width - 1f, Height - 1f), 12f * e.Graphics.DpiX / 96f))
            using (SolidBrush brush = new SolidBrush(BackColor))
            using (Pen pen = new Pen(Ui.GridFrame))
            { e.Graphics.FillPath(brush, path); e.Graphics.DrawPath(pen, path); }
        }
    }

    // Keep the framework editor, acceleration, accessibility and keyboard handlers.
    // Only the two native spin faces are drawn here.
    // Nested Flow/Table layouts repeatedly ask native checkbox renderers for
    // the same text metrics. Share only within one control, invalidating on the
    // properties which can change the size of these single-line options.
    internal sealed class OptionMetrics
    {
        private Font font;
        private string text;
        private Padding padding;
        private Size preferred, minimum, maximum;
        internal Size Measure(ButtonBase control, Size proposal, Func<Size, Size> measure)
        {
            if (font != control.Font || text != control.Text || padding != control.Padding
                || minimum != control.MinimumSize || maximum != control.MaximumSize || preferred.IsEmpty)
            {
                font = control.Font; text = control.Text; padding = control.Padding;
                minimum = control.MinimumSize; maximum = control.MaximumSize;
                preferred = measure(Size.Empty);
            }
            if (proposal.Width > 1 && proposal.Width < preferred.Width) return measure(proposal);
            return preferred;
        }
        internal void Reset() { preferred = Size.Empty; }
    }
    internal sealed class UiCheckOption : CheckBox
    {
        private readonly OptionMetrics metrics = new OptionMetrics();
        public override Size GetPreferredSize(Size proposal) { return metrics.Measure(this, proposal, base.GetPreferredSize); }
        protected override void OnHandleCreated(EventArgs e) { metrics.Reset(); base.OnHandleCreated(e); }
        protected override void ScaleControl(SizeF factor, BoundsSpecified specified) { metrics.Reset(); base.ScaleControl(factor, specified); }
    }
    internal sealed class UiRadioOption : RadioButton
    {
        private readonly OptionMetrics metrics = new OptionMetrics();
        public override Size GetPreferredSize(Size proposal) { return metrics.Measure(this, proposal, base.GetPreferredSize); }
        protected override void OnHandleCreated(EventArgs e) { metrics.Reset(); base.OnHandleCreated(e); }
        protected override void ScaleControl(SizeF factor, BoundsSpecified specified) { metrics.Reset(); base.ScaleControl(factor, specified); }
    }

    internal sealed class UiToggleSwitch : CheckBox
    {
        private bool hover, keyboard;
        private int targetHeight;

        internal UiToggleSwitch()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            AutoSize = false;
            Cursor = Cursors.Hand;
            Font = Ui.MakeFont(10f, FontStyle.Regular, null);
            ForeColor = Ui.Ink;
        }

        internal void SyncMetrics(int alignedHeight)
        {
            targetHeight = alignedHeight;
            Size preferred = MeasureNatural();
            if (Width != preferred.Width || Height != preferred.Height)
                Size = preferred;
            Invalidate();
        }

        private Size MeasureNatural()
        {
            float scale = Ui.EffectiveScale(this, 10f);
            int trackW = Math.Max(36, (int)Math.Round(42 * scale));
            int trackH = Math.Max(20, (int)Math.Round(22 * scale));
            int gap = Math.Max(6, (int)Math.Round(8 * scale));
            int pad = Math.Max(4, (int)Math.Round(6 * scale));
            Size text = TextRenderer.MeasureText(Text ?? "", Font, Size.Empty,
                TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
            int width = pad + trackW + gap + text.Width + pad;
            int minH = Math.Max(trackH + (int)Math.Round(8 * scale), text.Height + (int)Math.Round(8 * scale));
            int height = Math.Max(minH, targetHeight);
            return new Size(width, height);
        }

        public override Size GetPreferredSize(Size proposal) { return MeasureNatural(); }
        protected override void OnTextChanged(EventArgs e) { base.OnTextChanged(e); SyncMetrics(targetHeight); }
        protected override void OnFontChanged(EventArgs e) { base.OnFontChanged(e); SyncMetrics(targetHeight); }
        protected override void OnHandleCreated(EventArgs e) { base.OnHandleCreated(e); SyncMetrics(targetHeight); }
        protected override void OnCheckedChanged(EventArgs e) { base.OnCheckedChanged(e); Invalidate(); }
        protected override void OnMouseEnter(EventArgs e) { hover = true; base.OnMouseEnter(e); Invalidate(); }
        protected override void OnMouseLeave(EventArgs e) { hover = false; base.OnMouseLeave(e); Invalidate(); }
        protected override void OnMouseDown(MouseEventArgs mevent) { keyboard = false; base.OnMouseDown(mevent); Invalidate(); }
        protected override void OnKeyDown(KeyEventArgs kevent) { keyboard = true; base.OnKeyDown(kevent); Invalidate(); }
        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
        protected override void OnLostFocus(EventArgs e) { keyboard = false; base.OnLostFocus(e); Invalidate(); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            bool contrast = SystemInformation.HighContrast;
            Color bg = contrast ? SystemColors.Window : (Parent != null ? Parent.BackColor : Ui.Canvas);
            g.Clear(bg);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float scale = Ui.EffectiveScale(this, 10f);
            float trackW = Math.Max(36f, 42f * scale);
            float trackH = Math.Max(20f, 22f * scale);
            float leftPad = Math.Max(3f, 4f * scale);
            float trackY = (Height - trackH) / 2f;
            var track = new RectangleF(leftPad, trackY, trackW, trackH);
            float radius = trackH / 2f;

            using (var path = Ui.RoundRect(track, radius))
            {
                if (contrast)
                {
                    using (var fill = new SolidBrush(Checked ? SystemColors.Highlight : SystemColors.Window))
                        g.FillPath(fill, path);
                    using (var pen = new Pen(SystemColors.WindowText, Math.Max(1f, scale)))
                        g.DrawPath(pen, path);
                }
                else if (Checked)
                {
                    Color top = Enabled ? (hover ? Color.FromArgb(46, 114, 232) : Color.FromArgb(56, 126, 242)) : Color.FromArgb(156, 184, 230);
                    Color bottom = Enabled ? (hover ? Ui.BlueHover : Ui.Blue) : Color.FromArgb(136, 168, 220);
                    using (var fill = new LinearGradientBrush(track, top, bottom, 90f))
                        g.FillPath(fill, path);
                    using (var pen = new Pen(Enabled ? Color.FromArgb(24, 74, 178) : Color.FromArgb(140, 170, 218), Math.Max(1f, scale * 0.85f)))
                        g.DrawPath(pen, path);
                }
                else
                {
                    Color fillColor = Enabled ? (hover ? Color.FromArgb(180, 198, 226) : Color.FromArgb(198, 212, 234)) : Color.FromArgb(218, 228, 242);
                    using (var fill = new SolidBrush(fillColor))
                        g.FillPath(fill, path);
                    using (var pen = new Pen(Color.FromArgb(170, 188, 216), Math.Max(1f, scale * 0.85f)))
                        g.DrawPath(pen, path);
                }
            }

            float knobPad = Math.Max(2.5f, 3f * scale);
            float knobD = Math.Max(10f, trackH - knobPad * 2f);
            float knobX = Checked ? (track.Right - knobPad - knobD) : (track.Left + knobPad);
            float knobY = track.Top + knobPad;
            if (!contrast)
            {
                using (var shadow = new SolidBrush(Color.FromArgb(36, 20, 48, 96)))
                    g.FillEllipse(shadow, knobX, knobY + Math.Max(0.8f, scale * 0.8f), knobD, knobD);
            }
            Color knobColor = contrast ? (Checked ? SystemColors.HighlightText : SystemColors.WindowText)
                : (Enabled ? Color.White : Color.FromArgb(245, 248, 253));
            using (var knobBrush = new SolidBrush(knobColor))
                g.FillEllipse(knobBrush, knobX, knobY, knobD, knobD);

            int gap = Math.Max(6, (int)Math.Round(8 * scale));
            int textX = (int)Math.Ceiling(track.Right) + gap;
            var textBounds = new Rectangle(textX, 0, Math.Max(1, Width - textX), Height);
            Color ink = contrast ? SystemColors.WindowText : (Enabled ? ForeColor : Ui.DisabledInk);
            TextRenderer.DrawText(g, Text ?? "", Font, textBounds, ink,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);

            if (Focused && (keyboard || contrast) && Width > 6 && Height > 6)
            {
                using (var focusPath = Ui.RoundRect(new RectangleF(1f, 1f, Width - 2f, Height - 2f), 6f * scale))
                using (var pen = new Pen(contrast ? SystemColors.Highlight : Ui.Blue, Math.Max(1f, scale)))
                    g.DrawPath(pen, focusPath);
            }
        }
    }

    internal sealed class UiNumber : NumericUpDown
    {
        private Control arrows, edit;
        private int hot = -1;
        private bool pressed;

        internal UiNumber()
        {
            ForeColor = Ui.Ink;
            BackColor = Color.White;
            BorderStyle = BorderStyle.FixedSingle;
            foreach (Control child in Controls)
            {
                if (child is TextBoxBase) edit = child;
                else arrows = child;
            }
            if (arrows == null || edit == null) return;
            arrows.Paint += PaintArrows;
            arrows.MouseMove += delegate(object sender, MouseEventArgs e)
            {
                int part = arrows.ClientRectangle.Contains(e.Location) ? (e.Y < arrows.Height / 2 ? 0 : 1) : -1;
                if (hot != part) { hot = part; arrows.Invalidate(); }
            };
            arrows.MouseLeave += delegate { hot = -1; arrows.Invalidate(); };
            arrows.MouseDown += delegate { pressed = true; arrows.Invalidate(); };
            arrows.MouseUp += delegate { pressed = false; arrows.Invalidate(); };
            arrows.MouseCaptureChanged += delegate { if (!arrows.Capture) { pressed = false; arrows.Invalidate(); } };
            Enter += delegate { Invalidate(); arrows.Invalidate(); };
            Leave += delegate { Invalidate(); arrows.Invalidate(); };
            EnabledChanged += delegate { arrows.Invalidate(); };
        }
        private void PaintArrows(object sender, PaintEventArgs e)
        {
            if (SystemInformation.HighContrast) return;
            int w = arrows.Width, h = arrows.Height;
            if (w < 6 || h < 8) return;
            var g = e.Graphics;
            g.Clear(Color.White);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            for (int i = 0; i < 2; i++)
            {
                Rectangle box = Rectangle.FromLTRB(0, i * (h / 2), w, i == 0 ? h / 2 : h);
                bool hover = Enabled && hot == i;
                Color bottom = hover ? (pressed ? Ui.BlueDown : Ui.Blue) : Color.FromArgb(206, 224, 255);
                Color top = hover ? Color.FromArgb(78, 138, 244) : Color.FromArgb(242, 249, 255);
                using (var fill = new LinearGradientBrush(box, top, bottom, 90f)) g.FillRectangle(fill, box);
                g.DrawLine(Pens.White, 1, box.Y + 1, w - 2, box.Y + 1);
                float x = (w - 1) / 2f, y = box.Top + (box.Height - 1) / 2f;
                float r = Math.Min(w / 5f, box.Height * .29f), k = (i == 0 ? 1 : -1) * r * .57f;
                using (var pen = new Pen(!Enabled ? Ui.InkDim : hover ? Color.White : Ui.BlueDown, Math.Max(1.35f, g.DpiX / 64f)))
                {
                    pen.StartCap = pen.EndCap = LineCap.Round;
                    pen.LineJoin = LineJoin.Round;
                    g.DrawLines(pen, new[] { new PointF(x-r,y+k), new PointF(x,y-k), new PointF(x+r,y+k) });
                }
            }
            using (var edge = new Pen(Ui.Btn2Border))
            { g.DrawLine(edge, 0, 0, 0, h); g.DrawLine(edge, 0, h/2, w, h/2); }
        }
    }

    // Workers publish one value, never a stream of posted delegates. The UI reads at most
    // one snapshot per tick. During synchronous STA work paint only this strip.
    internal sealed class UiTaskProgress : Control
    {
        private readonly Timer timer = new Timer { Interval = 150 };
        private readonly System.Diagnostics.Stopwatch watch = new System.Diagnostics.Stopwatch();
        private readonly int ownerThread = System.Threading.Thread.CurrentThread.ManagedThreadId;
        private readonly object gate = new object();
        private string phase = "", detail = "";
        private int done, total;
        private long lastPaint, phaseStart;
        private bool running, failed;
        private string line = "", time = "";
        private int position = -1;

        internal UiTaskProgress()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw, true);
            Dock = DockStyle.Top;
            Margin = new Padding(0, 2, 0, 4);
            Height = 36;
            TabStop = false;
            Visible = false;
            AccessibleRole = AccessibleRole.ProgressBar;
            timer.Tick += delegate { Render(false); };
        }
        protected override void OnFontChanged(EventArgs e)
        {
            base.OnFontChanged(e);
            Height = Math.Max(36, Font.Height + 19);
        }
        internal void Begin(string title)
        {
            if (IsDisposed) return;
            watch.Restart();
            lock (gate)
            {
                done = total = 0; phase = title; detail = "";
                phaseStart = 0; running = true; failed = false;
            }
            Visible = true;
            timer.Start();
            Render(true);
        }
        internal void Report(string title, int completed, int count, string current)
        {
            bool changed;
            lock (gate)
            {
                if (!running) return;
                changed = phase != title || count != total;
                if (changed) phaseStart = watch.ElapsedMilliseconds;
                phase = title; detail = current ?? "";
                total = Math.Max(0, count);
                done = Math.Max(changed ? 0 : done, Math.Min(total, completed));
            }
            if (System.Threading.Thread.CurrentThread.ManagedThreadId == ownerThread &&
                (changed || watch.ElapsedMilliseconds - lastPaint >= 150)) Render(true);
        }
        internal void End(string result, bool interrupted)
        {
            if (IsDisposed) return;
            timer.Stop();
            watch.Stop();
            lock (gate)
            {
                running = false; failed = interrupted; phase = result; detail = "";
                if (!interrupted) done = total;
            }
            Render(true);
        }
        internal void Clear()
        {
            if (IsDisposed) return;
            lock (gate) { if (running) return; }
            Visible = false;
        }
        private static string Duration(long ms)
        {
            var t = TimeSpan.FromMilliseconds(ms);
            return ((int)t.TotalHours).ToString("00") + t.ToString(@"\:mm\:ss");
        }
        private void Render(bool immediate)
        {
            if (IsDisposed || Disposing) return;
            long elapsed = watch.ElapsedMilliseconds;
            lastPaint = elapsed;
            lock (gate)
            {
                position = total > 0 ? (int)(1000L * done / total) : running ? -1 : failed ? 0 : 1000;
                if ((running || failed) && position >= 1000) position = 999;
                line = phase + (total > 0 ? "    " + done + " / " + total + "  ·  " + (position / 10d).ToString("0.#") + "%" : "");
                if (!string.IsNullOrEmpty(detail)) line += "    " + detail;
                time = "已用 " + Duration(elapsed);
                long measured = elapsed - phaseStart;
                if (running && done > 0 && done < total && measured >= 1000)
                    time += "    预计本阶段剩余 " + Duration(measured * (total - done) / done);
            }
            AccessibleName = line + " " + time;
            Invalidate();
            if (immediate && Visible && IsHandleCreated) Update();
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            float scale = g.DpiX / 96;
            int h = Math.Max(4, (int)(6 * scale)), y = Height - h - 2;
            if (Width < 8 || y <= 0) return;
            Color ink = failed ? Ui.Danger : running ? Ui.BlueDown : Ui.Green;
            if (SystemInformation.HighContrast) ink = SystemColors.WindowText;
            int right = Math.Min(Width / 2, TextRenderer.MeasureText(time, Font).Width + 4);
            var flags = TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis;
            TextRenderer.DrawText(g, line, Font, new Rectangle(0,0,Width-right,y), ink, flags);
            TextRenderer.DrawText(g, time, Font, new Rectangle(Width-right,0,right,y), SystemInformation.HighContrast ? ink : Ui.InkDim, flags | TextFormatFlags.Right);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var track = Ui.RoundRect(new RectangleF(0,y,Width,h), h/2f))
            using (var bg = new SolidBrush(SystemInformation.HighContrast ? SystemColors.ControlDark : Ui.GridFrame))
                g.FillPath(bg, track);
            if (position == 0) return;
            float width = position < 0 ? Width * .22f : Math.Max(h, Width * position / 1000f);
            float left = position < 0 && SystemInformation.IsMenuAnimationEnabled ?
                (float)((Width-width) * (1 - Math.Cos(watch.Elapsed.TotalSeconds * 3.2)) / 2) : 0;
            using (var fill = new SolidBrush(SystemInformation.HighContrast ? SystemColors.Highlight : failed ? Ui.Danger : running ? Ui.Blue : Ui.Green))
            using (var path = Ui.RoundRect(new RectangleF(left,y,width,h), h/2f)) g.FillPath(fill, path);
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing) { lock (gate) running = false; timer.Dispose(); }
            base.Dispose(disposing);
        }
    }

    internal class UiProgressBar : ProgressBar
    {
        public UiProgressBar()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            ForeColor = Ui.Blue;
        }
        protected override void WndProc(ref Message message)
        {
            base.WndProc(ref message);
            if (message.Msg == 0x0402) Invalidate(); // PBM_SETPOS
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(Parent != null ? Parent.BackColor : Ui.Canvas);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float height = Math.Min(8f * g.DpiX / 96f, Height);
            RectangleF track = new RectangleF(0, (Height - height) / 2f, Width, height);
            using (GraphicsPath path = Ui.RoundRect(track, height / 2))
            using (SolidBrush brush = new SolidBrush(Ui.GridFrame)) g.FillPath(brush, path);
            float fraction = Maximum > Minimum ? (float)(Value - Minimum) / (Maximum - Minimum) : 0;
            if (fraction > 0)
            {
                RectangleF fill = new RectangleF(track.X, track.Y, Math.Max(height, track.Width * fraction), height);
                using (GraphicsPath path = Ui.RoundRect(fill, height / 2))
                using (SolidBrush brush = new SolidBrush(ForeColor)) g.FillPath(brush, path);
            }
        }
    }

    internal interface IInlineEditorFrame { }

    internal class RoundedButton : Button
    {
        private bool _hover, _pressed;
        private int _radius = 8;
        public Color BaseColor { get; set; }
        public Color HoverColor { get; set; }
        public Color DownColor { get; set; }
        public Color BorderColor { get; set; }
        public Color DisabledBackColor { get; set; }
        public Color DisabledForeColor { get; set; }
        public bool ShowFocusRect { get; set; }
        public bool LiquidGlass { get; set; }
        public int Radius { get { return _radius; } set { _radius = Math.Max(0, value); Invalidate(); } }

        internal bool InlineEditor { get; private set; }

        // Use the actual single-line field bounds. WinForms measures these from
        // the host font and DPI, including the native combo's non-client border.
        internal void AlignWith(Control field, Control cell)
        {
            if (InlineEditor) return;
            InlineEditor = true;
            Radius = 5;
            AutoSize = false;
            MinimumSize = new Size(MinimumSize.Width, 0);
            AnchorStyles horizontal = Dock == DockStyle.Fill ? AnchorStyles.Left | AnchorStyles.Right :
                Anchor & (AnchorStyles.Left | AnchorStyles.Right);
            Dock = DockStyle.None;
            if (cell is IInlineEditorFrame && cell.Dock == DockStyle.Fill)
            {
                Margin = new Padding(Margin.Left, cell.Margin.Top, Margin.Right, cell.Margin.Bottom);
                Anchor = horizontal | AnchorStyles.Top | AnchorStyles.Bottom;
                return;
            }
            if (cell is ComboBox && cell.Parent is TableLayoutPanel)
                cell.Anchor = (cell.Anchor & ~AnchorStyles.Bottom) | AnchorStyles.Top;
            Anchor = horizontal | (cell.Anchor & (AnchorStyles.Top | AnchorStyles.Bottom));
            bool sizing = false;
            EventHandler sync = delegate
            {
                if (sizing || IsDisposed || field.IsDisposed || field.Height <= 0) return;
                sizing = true;
                try
                {
                    int top = cell.Margin.Top, bottom = cell.Margin.Bottom;
                    if (cell != field && Parent == cell.Parent)
                    {
                        top += field.Top;
                        bottom += Math.Max(0, cell.Height - field.Bottom);
                    }
                    Margin = new Padding(Margin.Left, top, Margin.Right, bottom);
                    if (Height != field.Height) Height = field.Height;
                }
                finally { sizing = false; }
            };
            field.SizeChanged += sync;
            cell.MarginChanged += sync;
            if (cell != field) { field.LocationChanged += sync; cell.SizeChanged += sync; }
            SizeChanged += sync;
            sync(this, EventArgs.Empty);
        }

        public RoundedButton()
        {
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            UseVisualStyleBackColor = false;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            SetStyle(ControlStyles.SupportsTransparentBackColor, false);
            BackColor = Ui.Canvas;
            BaseColor = Ui.Accent; HoverColor = Ui.AccentHover; DownColor = Ui.AccentDown;
            DisabledBackColor = Ui.DisabledBack;
            DisabledForeColor = Ui.DisabledInk;
            ForeColor = Color.White;
            Cursor = Cursors.Hand;
            MinimumSize = new Size(68, 34);
            Size = new Size(100, 38);
            Margin = new Padding(0, 0, 8, 8);
            ShowFocusRect = true;
        }
        protected override void OnCreateControl()
        {
            base.OnCreateControl();
            // Advanced panels and picker rows can be populated after Form.Load.
            if (!InlineEditor && Parent != null && Parent.Visible)
                Ui.AlignRow(Parent);
        }
        protected override void OnMouseEnter(EventArgs e) { _hover = true; base.OnMouseEnter(e); Invalidate(); }
        protected override void OnMouseLeave(EventArgs e) { _hover = _pressed = false; base.OnMouseLeave(e); Invalidate(); }
        protected override void OnMouseDown(MouseEventArgs e) { if (e.Button == MouseButtons.Left) _pressed = true; base.OnMouseDown(e); Invalidate(); }
        protected override void OnMouseUp(MouseEventArgs e) { _pressed = false; base.OnMouseUp(e); Invalidate(); }
        protected override void OnKeyDown(KeyEventArgs e) { if (e.KeyCode == Keys.Space) _pressed = true; base.OnKeyDown(e); Invalidate(); }
        protected override void OnKeyUp(KeyEventArgs e) { _pressed = false; base.OnKeyUp(e); Invalidate(); }
        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
        protected override void OnLostFocus(EventArgs e) { _pressed = false; base.OnLostFocus(e); Invalidate(); }
        protected override void OnEnabledChanged(EventArgs e) { _pressed = false; base.OnEnabledChanged(e); Invalidate(); }
        protected override void OnTextChanged(EventArgs e) { base.OnTextChanged(e); Invalidate(); }
        protected override void OnParentChanged(EventArgs e) { base.OnParentChanged(e); Invalidate(); }
        protected override void OnParentBackColorChanged(EventArgs e) { base.OnParentBackColorChanged(e); Invalidate(); }

        private void PaintOpaqueBackground(Graphics graphics)
        {
            Color background = Ui.Canvas;
            for (Control container = Parent; container != null; container = container.Parent)
            {
                if (container.BackColor.A == 255)
                {
                    background = container.BackColor;
                    break;
                }
            }
            using (SolidBrush brush = new SolidBrush(background))
                graphics.FillRectangle(brush, ClientRectangle);
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            // ButtonBase's transparent/double-buffered background can leave black corners.
            PaintOpaqueBackground(e.Graphics);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            // Do not call base.OnPaint: ButtonBase would draw a rectangular 3D surface.
            Graphics g = e.Graphics;
            // Also initialize the buffer when WM_PRINTCLIENT or a partial repaint skips
            // the background pass. Antialiased edges must always blend into opaque color.
            PaintOpaqueBackground(g);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Rectangle rect = InlineEditor ? new Rectangle(0, 0, Width - 1, Height - 1) : new Rectangle(1, 1, Width - 3, Height - 3);
            float scale = g.DpiX / 96f;
            float radius = _radius * scale;
            if (LiquidGlass && !SystemInformation.HighContrast && rect.Width > 4 && rect.Height > 4)
            {
                bool primary = BaseColor.GetBrightness() < 0.65f;
                if (Enabled && !_pressed && !InlineEditor && rect.Height > 6)
                {
                    var shadowRect = new RectangleF(rect.X, rect.Y + Math.Max(1f, scale), rect.Width, rect.Height);
                    using (GraphicsPath shadowPath = Ui.RoundRect(shadowRect, radius))
                    using (SolidBrush shadowBrush = new SolidBrush(Color.FromArgb(primary ? 42 : 18, 29, 88, 205)))
                        g.FillPath(shadowBrush, shadowPath);
                }
                using (GraphicsPath path = Ui.RoundRect(rect, radius))
                {
                    if (!Enabled)
                    {
                        using (var fill = new LinearGradientBrush(rect, Color.FromArgb(241, 246, 254), Color.FromArgb(230, 238, 251), 90f))
                            g.FillPath(fill, path);
                        using (var border = new Pen(Color.FromArgb(199, 216, 242)))
                            g.DrawPath(border, path);
                    }
                    else if (primary)
                    {
                        Color top = _pressed ? Color.FromArgb(35, 92, 201) : _hover ? Color.FromArgb(77, 143, 248) : Color.FromArgb(60, 130, 246);
                        Color mid = _pressed ? Color.FromArgb(29, 81, 184) : _hover ? Color.FromArgb(45, 110, 235) : Color.FromArgb(36, 99, 223);
                        Color bottom = _pressed ? Color.FromArgb(24, 71, 166) : _hover ? Color.FromArgb(35, 95, 214) : Color.FromArgb(29, 86, 201);
                        using (var fill = new LinearGradientBrush(rect, top, bottom, 90f))
                        {
                            fill.InterpolationColors = new ColorBlend
                            {
                                Colors = new[] { top, mid, bottom },
                                Positions = new[] { 0f, 0.6f, 1f }
                            };
                            g.FillPath(fill, path);
                        }
                        var saved = g.Save();
                        g.SetClip(path);
                        var sheen = new RectangleF(rect.X, rect.Y, rect.Width, Math.Max(4f, rect.Height * 0.46f));
                        using (var gloss = new LinearGradientBrush(sheen, Color.FromArgb(_pressed ? 24 : 58, 255, 255, 255), Color.FromArgb(0, 255, 255, 255), 90f))
                            g.FillRectangle(gloss, sheen);
                        g.Restore(saved);
                        var inner = new RectangleF(rect.X + 1f, rect.Y + 1f, rect.Width - 2f, rect.Height - 2f);
                        if (inner.Width > 2 && inner.Height > 2)
                            using (GraphicsPath innerPath = Ui.RoundRect(inner, Math.Max(1f, radius - 1f)))
                            using (Pen rim = new Pen(Color.FromArgb(95, 255, 255, 255)))
                                g.DrawPath(rim, innerPath);
                        using (Pen border = new Pen(Color.FromArgb(26, 77, 181)))
                            g.DrawPath(border, path);
                    }
                    else
                    {
                        Color top = _pressed ? Color.FromArgb(236, 244, 255) : Color.White;
                        Color bottom = _pressed ? Color.FromArgb(220, 235, 255) : _hover ? Color.FromArgb(233, 242, 255) : Color.FromArgb(244, 248, 255);
                        Color edge = _pressed ? Color.FromArgb(74, 131, 223) : _hover ? Color.FromArgb(107, 158, 235) : Color.FromArgb(182, 206, 242);
                        using (var fill = new LinearGradientBrush(rect, top, bottom, 90f))
                            g.FillPath(fill, path);
                        var inner = new RectangleF(rect.X + 1f, rect.Y + 1f, rect.Width - 2f, rect.Height - 2f);
                        if (inner.Width > 2 && inner.Height > 2)
                            using (GraphicsPath innerPath = Ui.RoundRect(inner, Math.Max(1f, radius - 1f)))
                            using (Pen rim = new Pen(Color.FromArgb(220, 255, 255, 255)))
                                g.DrawPath(rim, innerPath);
                        using (Pen border = new Pen(edge))
                            g.DrawPath(border, path);
                    }
                    if (ShowFocusRect && Focused && ShowFocusCues)
                        using (Pen pen = new Pen(primary ? Color.White : Ui.Accent, Math.Max(1.5f, 1.5f * scale)))
                        using (GraphicsPath focus = Ui.RoundRect(new Rectangle(4, 4, Width - 9, Height - 9), Math.Max(2, _radius - 3)))
                            g.DrawPath(pen, focus);
                }
                Color textColor = !Enabled ? DisabledForeColor : (!primary && _hover ? Color.FromArgb(22, 72, 178) : ForeColor);
                TextRenderer.DrawText(g, Text, Font, rect, textColor,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
                return;
            }
            using (GraphicsPath path = Ui.RoundRect(rect, radius))
            using (SolidBrush brush = new SolidBrush(!Enabled ? DisabledBackColor : _pressed ? DownColor : _hover ? HoverColor : BaseColor))
            {
                g.FillPath(brush, path);
                if (BorderColor != Color.Empty) using (Pen pen = new Pen(Enabled && _hover ? Ui.Accent : BorderColor)) g.DrawPath(pen, path);
                if (ShowFocusRect && Focused && ShowFocusCues)
                    using (Pen pen = new Pen(BaseColor.GetBrightness() > .8f ? Ui.Accent : ForeColor, 2))
                    using (GraphicsPath focus = Ui.RoundRect(new Rectangle(4, 4, Width - 9, Height - 9), Math.Max(2, _radius - 3)))
                        g.DrawPath(pen, focus);
            }
            TextRenderer.DrawText(g, Text, Font, rect, Enabled ? ForeColor : DisabledForeColor,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
        }
    }

    internal static class UiDialog
    {
        public static DialogResult Show(string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon,
            MessageBoxDefaultButton defaultButton = MessageBoxDefaultButton.Button1)
        { return Show(null, text, caption, buttons, icon, defaultButton); }

        public static DialogResult Show(IWin32Window owner, string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon,
            MessageBoxDefaultButton defaultButton = MessageBoxDefaultButton.Button1)
        {
            if (Ui.HostDialogPresenter != null) return Ui.HostDialogPresenter(owner,text,caption,buttons,icon,defaultButton);
            return ShowDirect(owner,text,caption,buttons,icon,defaultButton);
        }
        internal static DialogResult ShowDirect(IWin32Window owner, string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon, MessageBoxDefaultButton defaultButton)
        {
            if (buttons != MessageBoxButtons.OK && buttons != MessageBoxButtons.YesNo && buttons != MessageBoxButtons.OKCancel)
                return MessageBox.Show(owner, text, caption, buttons, icon, defaultButton);
            try
            {
                using (UiMessageForm form = new UiMessageForm(text, caption, buttons, icon, defaultButton))
                {
                    Ui.PrepareActivation(form, owner);
                    return owner == null ? form.ShowDialog() : form.ShowDialog(owner);
                }
            }
            catch { return MessageBox.Show(owner, text, caption, buttons, icon, defaultButton); }
        }
    }

    internal class UiMessageForm : Form
    {
        private readonly bool _confirm;
        private readonly bool _yesNo;
        internal readonly RoundedButton Positive;
        internal readonly RoundedButton Negative;
        internal DialogResult DismissResult { get { return _yesNo ? DialogResult.No : _confirm ? DialogResult.Cancel : DialogResult.OK; } }

        internal UiMessageForm(string text, string caption, MessageBoxButtons buttons, MessageBoxIcon icon, MessageBoxDefaultButton defaultButton)
        {
            _yesNo = buttons == MessageBoxButtons.YesNo;
            _confirm = _yesNo || buttons == MessageBoxButtons.OKCancel;
            Text = caption;
            bool warning = icon == MessageBoxIcon.Error || icon == MessageBoxIcon.Warning;
            Ui.PrepareForm(this, new Size(560, 360), new Size(440, 280),
                warning ? "alert" : icon == MessageBoxIcon.Question ? "question" : "info", warning ? Ui.Danger : Ui.Accent,
                _yesNo ? "message.yesno" : _confirm ? "message.okcancel" : "message.ok");
            ShowInTaskbar = false; MinimizeBox = false; MaximizeBox = false;
            KeyPreview = true;
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill; root.Padding = new Padding(20); root.ColumnCount = 1; root.RowCount = 3;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Label title = Ui.Label(caption, 16f, true);
            title.ForeColor = icon == MessageBoxIcon.Error ? Ui.Danger : icon == MessageBoxIcon.Warning ? Ui.WarningInk : Ui.Accent;
            TableLayoutPanel titleRow = new TableLayoutPanel(); titleRow.Dock = DockStyle.Fill;
            titleRow.ColumnCount = 2; titleRow.RowCount = 1; titleRow.Margin = Padding.Empty;
            titleRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); titleRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 72));
            Label severity = Ui.Label(icon == MessageBoxIcon.Error ? "错误" : icon == MessageBoxIcon.Warning ? "注意" : icon == MessageBoxIcon.Question ? "请确认" : "提示", 9f, false);
            severity.ForeColor = title.ForeColor; severity.TextAlign = ContentAlignment.MiddleCenter;
            severity.BackColor = Ui.SelectBack; severity.Margin = new Padding(0, 8, 0, 8);
            titleRow.Controls.Add(title, 0, 0); titleRow.Controls.Add(severity, 1, 0);
            root.Controls.Add(titleRow, 0, 0);
            TextBox body = new TextBox();
            body.Multiline = true; body.ReadOnly = true; body.BorderStyle = BorderStyle.None;
            body.ScrollBars = ScrollBars.Vertical; body.Text = text; body.BackColor = Color.White;
            body.ForeColor = Ui.Ink; body.Font = Ui.MakeFont(10f, FontStyle.Regular, null); body.TabStop = true;
            root.Controls.Add(Ui.Card(body, null), 0, 1);
            FlowLayoutPanel bar = Ui.ActionBar();
            RoundedButton copy = Ui.Button("复制详情", 104);
            copy.Click += delegate { try { Clipboard.SetDataObject(text ?? "", true); copy.Text = "已复制"; } catch { copy.Text = "复制失败"; } };
            bar.Controls.Add(copy);
            Positive = Ui.Button(_confirm ? "确认" : "确定", 100);
            Ui.StylePrimary(Positive);
            if (_confirm && (caption.IndexOf("中断", StringComparison.Ordinal) >= 0 || caption == "卸载")) Ui.StyleDanger(Positive);
            Positive.DialogResult = _yesNo ? DialogResult.Yes : DialogResult.OK;
            bar.Controls.Add(Positive);
            if (_confirm)
            {
                Negative = Ui.Button("取消", 100); Negative.DialogResult = DismissResult;
                bar.Controls.Add(Negative); CancelButton = Negative;
                // Never bind Enter to a potentially destructive confirmation.
                AcceptButton = null;
                Shown += delegate { if(Ui.IsInertPreview(this))return; if (defaultButton == MessageBoxDefaultButton.Button2) Negative.Focus(); else Positive.Focus(); };
            }
            else { AcceptButton = Positive; CancelButton = Positive; }
            KeyDown += delegate(object s, KeyEventArgs e)
            { if (e.KeyCode == Keys.Escape) { e.Handled = true; DialogResult = DismissResult; Close(); } };
            FormClosing += delegate { if (DialogResult == DialogResult.None || DialogResult == DialogResult.Cancel) DialogResult = DismissResult; };
            root.Controls.Add(bar, 0, 2); Controls.Add(root);
        }
    }

    internal static partial class UiIcons
    {
        private static readonly Dictionary<string,byte[]> captionImages = new Dictionary<string,byte[]>();
        public static Icon CreateWindowIcon(string kind, Color accent)
        {
            string key = kind + ":" + accent.ToArgb();
            byte[] bytes;
            lock (captionImages)
            {
                if (!captionImages.TryGetValue(key, out bytes))
                {
                    bytes = EncodeWindowIcon(kind, accent);
                    if (captionImages.Count < 48) captionImages.Add(key, bytes);
                }
            }
            using (var input = new MemoryStream(bytes, false))
            using (var icon = new Icon(input)) return (Icon)icon.Clone();
        }
        private static byte[] EncodeWindowIcon(string kind, Color accent)
        {
            // A managed ICO containing both PNG frames keeps small captions crisp and
            // larger task-switcher icons sharp without a white background or native HICON leaks.
            byte[][] frames = new byte[2][];
            int[] sizes = new int[] { 16, 32 };
            for (int i = 0; i < sizes.Length; i++)
            {
                using (Bitmap bitmap = Create(kind, accent, sizes[i], true))
                using (MemoryStream png = new MemoryStream())
                { bitmap.Save(png, ImageFormat.Png); frames[i] = png.ToArray(); }
            }
            using (MemoryStream data = new MemoryStream())
            using (BinaryWriter writer = new BinaryWriter(data))
            {
                writer.Write((ushort)0); writer.Write((ushort)1); writer.Write((ushort)2);
                int offset = 6 + 16 * frames.Length;
                for (int i = 0; i < frames.Length; i++)
                {
                    writer.Write((byte)sizes[i]); writer.Write((byte)sizes[i]);
                    writer.Write((byte)0); writer.Write((byte)0);
                    writer.Write((ushort)1); writer.Write((ushort)32);
                    writer.Write(frames[i].Length); writer.Write(offset); offset += frames[i].Length;
                }
                foreach (byte[] frame in frames) writer.Write(frame);
                writer.Flush();
                return data.ToArray();
            }
        }

        public static Bitmap Create(string kind, Color accent, int size)
        {
            return Create(kind, accent, size, false);
        }

        // Ribbon geometry is independent of the original 16/32 caption ICO layout.
        // Draw at the calibrated physical resolution, then let OLE expose 16/32 logical px.
        public static Bitmap CreateRibbon(string kind, Color accent, int width, int height)
        {
            Bitmap bitmap = new Bitmap(width, height, PixelFormat.Format24bppRgb);
            using (Graphics g = Graphics.FromImage(bitmap))
            {
                g.Clear(Color.White); g.SmoothingMode = SmoothingMode.AntiAlias;
                g.ScaleTransform(width / 32f, height / 32f);
                Color tint = Color.FromArgb(238 + (accent.R - 238) / 12, 242 + (accent.G - 242) / 12, 250 + (accent.B - 250) / 12);
                using (GraphicsPath tile = Ui.RoundRect(new RectangleF(1, 1, 30, 30), 8))
                using (SolidBrush fill = new SolidBrush(tint)) g.FillPath(fill, tile);
                using (Pen pen = new Pen(accent, 2f))
                {
                    pen.StartCap = pen.EndCap = LineCap.Round; pen.LineJoin = LineJoin.Round;
                    if (kind == "update")
                    { g.DrawArc(pen, 4, 4, 24, 24, 35, 280); g.DrawLines(pen, new PointF[] { new PointF(22, 3), new PointF(28, 7), new PointF(24, 13) }); }
                    else if (kind == "filter")
                    { g.DrawLines(pen, new PointF[] { new PointF(4, 5), new PointF(28, 5), new PointF(19, 16), new PointF(19, 25), new PointF(13, 28), new PointF(13, 16), new PointF(4, 5) }); }
                    else if (kind == "link")
                    { g.DrawArc(pen, 3, 3, 17, 14, 65, 275); g.DrawArc(pen, 12, 15, 17, 14, 245, 275); g.DrawLine(pen, 11, 13, 21, 22); }
                    else if (kind == "directory")
                    { using (GraphicsPath page = Ui.RoundRect(new RectangleF(4, 3, 24, 26), 3)) g.DrawPath(pen, page); for (int y=9;y<=23;y+=7) { g.DrawEllipse(pen,9,y,2,2); g.DrawLine(pen,15,y+1,23,y+1); } }
                    else if (kind == "settings")
                    { for (int i=0;i<3;i++) { int x=7+i*9, y=9+i*6; g.DrawLine(pen,x,4,x,28); g.DrawEllipse(pen,x-3,y-3,6,6); } }
                    else if (kind == "web")
                    { g.DrawEllipse(pen, 4, 4, 24, 24); g.DrawEllipse(pen, 10, 4, 12, 24); g.DrawLine(pen, 4, 16, 28, 16); g.DrawArc(pen, 5, 6, 22, 12, 5, 170); g.DrawArc(pen, 5, 14, 22, 12, 185, 170); }
                    else if (kind == "agent")
                    { using (GraphicsPath robot = Ui.RoundRect(new RectangleF(4, 8, 24, 20), 6)) g.DrawPath(pen, robot); g.DrawLine(pen, 16, 4, 16, 8); g.DrawEllipse(pen, 14, 2, 4, 4); g.DrawEllipse(pen, 9, 14, 3, 3); g.DrawEllipse(pen, 20, 14, 3, 3); g.DrawLine(pen, 11, 23, 21, 23); }
                    else if (kind == "document")
                    { g.DrawLines(pen, new PointF[] { new PointF(20, 3), new PointF(5, 3), new PointF(5, 29), new PointF(27, 29), new PointF(27, 10), new PointF(20, 3), new PointF(20, 10), new PointF(27, 10) }); g.DrawLine(pen, 10, 16, 22, 16); g.DrawLine(pen, 10, 22, 20, 22); }
                    else if (kind == "formula")
                    {
                        // Code-native rounded fx, independent of installed symbol fonts.
                        using (GraphicsPath f = new GraphicsPath())
                        { f.AddBezier(4, 28, 10, 31, 9, 6, 14, 4); f.AddBezier(14, 4, 16, 3, 17, 4, 18, 5); g.DrawPath(pen, f); }
                        g.DrawLine(pen, 5, 13, 17, 13);
                        g.DrawLine(pen, 18, 13, 28, 26); g.DrawLine(pen, 28, 13, 18, 26);
                    }
                    else if (kind == "mail")
                    { using (GraphicsPath box = Ui.RoundRect(new RectangleF(3, 5, 26, 22), 4)) g.DrawPath(pen, box); g.DrawLines(pen, new PointF[] { new PointF(4, 7), new PointF(16, 17), new PointF(28, 7) }); }
                    else if (kind == "paste")
                    { using (GraphicsPath box = Ui.RoundRect(new RectangleF(3, 3, 19, 19), 2)) g.DrawPath(pen, box); g.DrawLine(pen, 3, 12, 22, 12); g.DrawLine(pen, 12, 3, 12, 22); g.DrawEllipse(pen, 16, 22, 11, 6); g.DrawEllipse(pen, 22, 16, 6, 11); }
                    else if (kind == "table")
                    { using (GraphicsPath box = Ui.RoundRect(new RectangleF(4, 4, 24, 24), 2)) g.DrawPath(pen, box); g.DrawLine(pen, 4, 12, 28, 12); g.DrawLine(pen, 12, 4, 12, 28); g.DrawLines(pen, new PointF[] { new PointF(17, 22), new PointF(21, 26), new PointF(27, 18) }); }
                    else if (kind == "precedents" || kind == "dependents")
                    {
                        using (GraphicsPath source = Ui.RoundRect(new RectangleF(3.5f, 3.5f, 10, 10), 1.5f)) g.DrawPath(pen, source);
                        using (GraphicsPath target = Ui.RoundRect(new RectangleF(18.5f, 18.5f, 10, 10), 1.5f)) g.DrawPath(pen, target);
                        g.DrawLine(pen, 13.5f, 13.5f, 18.5f, 18.5f);
                        if (kind == "precedents") g.DrawLines(pen, new PointF[] { new PointF(21, 14.5f), new PointF(14.5f, 14.5f), new PointF(14.5f, 21) });
                        else g.DrawLines(pen, new PointF[] { new PointF(17, 17.5f), new PointF(23.5f, 17.5f), new PointF(23.5f, 11) });
                    }
                    else
                    { using (GraphicsPath page = Ui.RoundRect(new RectangleF(4, 3, 16, 23), 2)) g.DrawPath(pen, page); g.DrawLine(pen, 8, 9, 16, 9); g.DrawLine(pen, 8, 14, 14, 14); g.DrawEllipse(pen, 17, 17, 11, 11); g.DrawLine(pen, 26, 26, 29, 29); }
                }
            }
            return bitmap;
        }

        private static Bitmap Create(string kind, Color accent, int size, bool transparent)
        {
            Bitmap bitmap = new Bitmap(size, size, transparent ? PixelFormat.Format32bppArgb : PixelFormat.Format24bppRgb);
            using (Graphics g = Graphics.FromImage(bitmap))
            {
                g.Clear(transparent ? Color.Transparent : Color.White); g.SmoothingMode = SmoothingMode.AntiAlias;
                g.ScaleTransform(size / 32f, size / 32f);
                Color tint = Color.FromArgb(238 + (accent.R - 238) / 12, 242 + (accent.G - 242) / 12, 250 + (accent.B - 250) / 12);
                using (GraphicsPath path = Ui.RoundRect(new RectangleF(1, 1, 30, 30), 8))
                using (SolidBrush brush = new SolidBrush(tint)) g.FillPath(brush, path);
                using (Pen pen = new Pen(accent, 2f))
                {
                    pen.StartCap = pen.EndCap = LineCap.Round; pen.LineJoin = LineJoin.Round;
                    if (kind == "update")
                    { g.DrawArc(pen, 7, 7, 18, 18, 35, 280); g.DrawLines(pen, new PointF[] { new PointF(20, 6), new PointF(25, 9), new PointF(22, 14) }); }
                    else if (kind == "mail")
                    { using (GraphicsPath box = Ui.RoundRect(new RectangleF(6, 9, 20, 15), 3)) g.DrawPath(pen, box); g.DrawLines(pen, new PointF[] { new PointF(7, 10), new PointF(16, 17), new PointF(25, 10) }); }
                    else if (kind == "paste")
                    { g.DrawRectangle(pen, 6, 6, 14, 14); g.DrawLine(pen, 6, 13, 20, 13); g.DrawLine(pen, 13, 6, 13, 20); g.DrawEllipse(pen, 16, 20, 9, 6); g.DrawEllipse(pen, 21, 16, 6, 9); }
                    else if (kind == "table")
                    { g.DrawRectangle(pen, 6, 7, 20, 18); g.DrawLine(pen, 6, 13, 26, 13); g.DrawLine(pen, 13, 7, 13, 25); g.DrawLines(pen, new PointF[] { new PointF(17, 20), new PointF(20, 23), new PointF(26, 17) }); }
                    else if (kind == "link")
                    { g.DrawArc(pen, 5, 7, 14, 11, 65, 275); g.DrawArc(pen, 13, 15, 14, 11, 245, 275); g.DrawLine(pen, 12, 14, 20, 21); }
                    else if (kind == "directory")
                    { g.DrawRectangle(pen, 7, 5, 18, 22); for (int y=10;y<=22;y+=6) { g.DrawLine(pen,11,y,12,y); g.DrawLine(pen,16,y,22,y); } }
                    else if (kind == "document")
                    { g.DrawLines(pen, new PointF[] { new PointF(20, 5), new PointF(7, 5), new PointF(7, 27), new PointF(25, 27), new PointF(25, 10), new PointF(20, 5), new PointF(20, 10), new PointF(25, 10) }); g.DrawLine(pen, 11, 15, 21, 15); g.DrawLine(pen, 11, 20, 19, 20); }
                    else if (kind == "settings")
                    { for (int i=0;i<3;i++) { int x=8+i*8, y=10+i*5; g.DrawLine(pen,x,6,x,26); g.DrawEllipse(pen,x-2,y-2,4,4); } }
                    else if (kind == "alert" || kind == "info" || kind == "question")
                    {
                        g.DrawEllipse(pen, 6, 6, 20, 20);
                        if (kind == "question") { g.DrawArc(pen, 12, 10, 8, 8, 190, 230); g.DrawLine(pen, 16, 17, 16, 19); }
                        else g.DrawLine(pen, 16, kind == "info" ? 15 : 11, 16, kind == "info" ? 22 : 17);
                        using (SolidBrush dot = new SolidBrush(accent)) g.FillEllipse(dot, 15, kind == "info" ? 10 : 21, 2, 2);
                    }
                    else if (kind == "precedents" || kind == "dependents")
                    {
                        g.DrawRectangle(pen, 5, 5, 9, 9); g.DrawRectangle(pen, 19, 19, 8, 8);
                        if (kind == "precedents") g.DrawLines(pen, new PointF[] { new PointF(21, 15), new PointF(15, 15), new PointF(15, 21) });
                        else g.DrawLines(pen, new PointF[] { new PointF(17, 17), new PointF(23, 17), new PointF(23, 11) });
                        g.DrawLine(pen, 14, 14, 19, 19);
                    }
                    else
                    { g.DrawRectangle(pen, 7, 5, 13, 20); g.DrawLine(pen, 10, 10, 17, 10); g.DrawLine(pen, 10, 14, 15, 14); g.DrawEllipse(pen, 16, 17, 10, 10); g.DrawLine(pen, 24, 25, 28, 29); }
                }
            }
            return bitmap;
        }
    }
}
