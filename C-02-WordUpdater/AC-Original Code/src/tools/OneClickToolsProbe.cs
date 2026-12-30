using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace WordUpdater.Tools
{
    // Offline only. All public dynamic objects are in-memory substitutes.
    public static class OneClickToolsProbe
    {
        static int checks;
        static void Check(bool ok, string reason)
        {
            if (!ok) throw new InvalidOperationException(reason);
            ++checks;
        }

        public class Bag
        {
            public readonly List<object> Items = new List<object>();
            public int Count { get { return Items.Count; } }
            public object this[int i] { get { return Items[i - 1]; } }
            public void Add(object value) { Items.Add(value); }
            public void AcceptAll() { Items.Clear(); }
        }

        public class Shading
        {
            public int Texture = 7, BackgroundPatternColor = 123, ForegroundPatternColor = 456;
            public bool Clear { get { return Texture == 0 && BackgroundPatternColor == -16777216 && ForegroundPatternColor == -16777216; } }
        }

        public class Style
        {
            public int Color = 99;
            public Shading Shading = new Shading();
        }

        public class Story
        {
            public string Data;
            public int StoryType, Start, End, HighlightColorIndex = 7;
            public Story NextStoryRange;
            public Bag Fields = new Bag(), Tables = new Bag(), Revisions = new Bag(),
                InlineShapes = new Bag(), ShapeRange = new Bag(), Cells = new Bag();
            public Style Font = new Style(), ParagraphFormat = new Style();
            private Story owner;
            public Story(int kind, string text)
            {
                StoryType = kind; Data = text; End = text.Length; owner = this;
            }
            public bool InStory(Story other) { return owner == other.owner; }
            public void SetRange(int start, int end) { Start = start; End = end; }
            public void WholeStory() { SetRange(0, owner.Data.Length); }
            public Story Duplicate { get { return (Story)MemberwiseClone(); } }
            public string Text
            {
                get { return owner.Data.Substring(Start, End - Start); }
                set { owner.Data = owner.Data.Remove(Start, End - Start).Insert(Start, value); }
            }
        }

        public class Selection
        {
            public Story Range;
            public int Type;
            public Bag Cells = new Bag();
            public Selection(Story story, int start, int end)
            {
                Range = story.Duplicate;
                Range.SetRange(start, end);
                Type = start == end ? 1 : 2;
            }
        }

        public class Field
        {
            public int Type = -1;
            public Story Code, Result;
            private readonly Bag parent;
            public bool Locked;
            public Field(Story story, string code, int start = 1)
            {
                parent = story.Fields; parent.Add(this);
                Code = new Story(story.StoryType, new string(' ', start) + code);
                Code.Start = start;
                Result = new Story(story.StoryType, new string(' ', Code.End + 1) + "123");
                Result.Start = Code.End + 1;
            }
            public void Unlink()
            {
                if (Locked) throw new InvalidOperationException("locked");
                parent.Items.Remove(this);
            }
        }

        public class Shape
        {
            public int Type;
            public Story Anchor = new Story(1, "\r");
            public Story Range = new Story(1, "\u0001");
            public Frame TextFrame;
            public Shape LinkFormat { get { return Type == 11 || Type == 2 ? this : null; } }
            public void BreakLink() { Type = 1; }
        }

        public class Frame { public int HasText = -1; public Story ContainingRange; }
        public class Table { public Story Range = new Story(1, "x\r\a"); }
        public class Doc
        {
            public string Name = "probe.docx", Path = "", FullName = "";
            public int ProtectionType = -1;
            public bool TrackRevisions = true, Saved = true, ReadOnly;
            public Bag Shapes = new Bag(), Comments = new Bag();
            public Story Content = new Story(1, "正文\r");
            public Dictionary<int,Story> StoryRanges = new Dictionary<int,Story>();
            public void DeleteAllComments() { Comments.Items.Clear(); }
            public bool CanCopy;
            public void SaveCopyAs(string path)
            {
                if (!CanCopy) throw new NotSupportedException();
                File.WriteAllText(path, Content.Data);
            }
        }

        public class App
        {
            public Doc ActiveDocument = new Doc();
            public object DisplayAlerts = 3, ScreenUpdating = true;
            public int Started, Ended;
            public App UndoRecord { get { return this; } }
            public void StartCustomRecord(string name) { ++Started; }
            public void EndCustomRecord() { ++Ended; }
        }

        private static void Restored(App app)
        {
            Check((bool)app.ScreenUpdating && (int)app.DisplayAlerts == 3 && app.Started == 1 && app.Ended == 1,
                "one undo record and host state restoration");
        }

        static void FinalizeChecks()
        {
            var app = new App();
            var doc = app.ActiveDocument;
            var main = doc.Content;
            var header = doc.StoryRanges[7] = new Story(7, "页眉\r");
            var next = header.NextStoryRange = new Story(7, "第二节\r");
            var note = doc.StoryRanges[2] = new Story(2, "脚注\r");
            var frame = new Story(5, "文本框\r");
            header.ShapeRange.Add(new Shape { Type = 17, TextFrame = new Frame { ContainingRange = frame } });
            doc.Shapes.Add(new Shape { Type = 11 });
            next.InlineShapes.Add(new Shape { Type = 2 });
            main.Revisions.Add(new object()); next.Revisions.Add(new object());
            doc.Comments.Add(new object());
            var table = new Table();
            var cell = new Style();
            table.Range.Cells.Add(cell); main.Tables.Add(table);
            new Field(main, "LINK Excel.Sheet.12");
            new Field(main, "PAGE"); new Field(main, "REF A"); new Field(main, "=1+2");
            new Field(main, "=SUM(ABOVE)").Code.Tables.Add(table);
            new Field(header, "PAGE");
            new Field(next, "DDEAUTO x");
            new Field(frame, "INCLUDEPICTURE x"); new Field(note, "INCLUDETEXT x");
            var before = CleanFinalizeEngine.Inspect(doc);
            Check(before.Failures == 0, before.Warnings);
            Check(before.Links == 6 && before.Formulas == 1 && before.Comments == 1 && before.Revisions == 2, "preview counts");
            Check(doc.TrackRevisions && main.Fields.Count == 5 && cell.Color == 99, "inspection is read-only");
            var done = CleanFinalizeEngine.Execute(app, doc, before, false);
            Check(done.Failures == 0, done.Warnings);
            Check(done.Links == 6 && done.Formulas == 1 && done.Comments == 1 && done.Revisions == 2, done.Summary());
            Check(main.Fields.Count == 3 && header.Fields.Count == 1 && frame.Fields.Count == 0, "preserve structural fields");
            Check(!doc.TrackRevisions && doc.Comments.Count == 0 && next.Revisions.Count == 0, "revisions and comments");
            Check(done.Formatted == 5 && cell.Shading.Clear, "all stories and cell shading");
            foreach (Story part in new [] { main, header, next, note, frame })
                Check(part.Font.Color == 0 && part.HighlightColorIndex == 0 && part.Font.Shading.Clear &&
                    part.ParagraphFormat.Shading.Clear, "formatting in story " + part.StoryType);
            Restored(app);

            app = new App(); doc = app.ActiveDocument;
            new Field(doc.Content, "LINK x") { Locked = true };
            before = CleanFinalizeEngine.Inspect(doc);
            bool stopped = false;
            try { CleanFinalizeEngine.Execute(app, doc, before, true); }
            catch (InvalidOperationException) { stopped = true; }
            Check(stopped && doc.TrackRevisions && app.Started == 0, "missing backup must abort first");
            done = CleanFinalizeEngine.Execute(app, doc, before, false);
            Check(done.Failures > 0 && done.Links == 0 && done.Summary().Contains("locked"), "partial failure report");
            Restored(app);
            doc.ReadOnly = true; stopped = false;
            try { WordStories.CurrentDocument(app); }
            catch (InvalidOperationException) { stopped = true; }
            Check(stopped, "read-only document");
        }

        static void SpaceCheck(string input, string expected, int first = 0, int last = 0)
        {
            var app = new App();
            var doc = app.ActiveDocument;
            doc.Content = new Story(1, input);
            var result = WhitespaceEngine.Execute(app, doc, new Selection(doc.Content, first, last));
            Check(result.Failures == 0 && doc.Content.Data == expected, result.Summary() + " -> " + doc.Content.Data);
            Restored(app);
        }

        static void WhitespaceChecks()
        {
            SpaceCheck("中 \u3000文\t\u200b\u200c\u200d\u2060\ufeff\v。\u00a0\r", "中文。\r");
            SpaceCheck("Audit Report   for\u00a0FY\r", "Audit Report for FY\r");
            SpaceCheck("A B\r", "A B\r", 1, 2);
            SpaceCheck("甲 乙 丙 丁\r", "甲乙 丙 丁\r", 0, 3);
            SpaceCheck("甲\r  \r\r乙\r", "甲\r乙\r");
            SpaceCheck(" \r\a中 文\r\a\r", "\r\a中文\r\a\r");
            SpaceCheck(" \u0001 \r \f \r \u000e \r", "\u0001\r\f\r\u000e\r");
            SpaceCheck("甲  \r乙\r", "甲\r乙\r", 1, 4);
            var app = new App(); var doc = app.ActiveDocument;
            doc.Content = new Story(1, " \r甲 乙\r");
            doc.Shapes.Add(new Shape { Type = 1 });
            var footer = doc.StoryRanges[9] = new Story(9, "页 脚\r");
            var report = WhitespaceEngine.Execute(app, doc, new Selection(doc.Content, 0, 0));
            Check(report.Failures == 0 && doc.Content.Data == "\r甲乙\r" && footer.Data == "页脚\r",
                "protect anchored object and clean footer");
            Restored(app);
            app = new App(); doc = app.ActiveDocument;
            doc.Content = new Story(1, " 中 [LINK x|1 2] 文 \r");
            new Field(doc.Content, "LINK x", 4);
            report = WhitespaceEngine.Execute(app, doc, new Selection(doc.Content, 0, 0));
            Check(report.Protected == 1 && doc.Content.Data == "中[LINK x|1 2]文\r", "field code and result");
            Restored(app);
        }

        static void BackupChecks()
        {
            string directory = AppDomain.CurrentDomain.BaseDirectory;
            string source = Path.Combine(directory, "oneclick-" + Guid.NewGuid().ToString("N") + ".docx");
            File.WriteAllText(source, "first");
            var app = new App();
            var doc = app.ActiveDocument;
            doc.Path = directory; doc.FullName = source;
            string copy = CleanFinalizeEngine.Backup(doc);
            Check(Path.GetDirectoryName(copy) == Path.GetDirectoryName(source) && File.ReadAllText(copy) == "first",
                "saved backup in the original directory");
            doc.Saved = false;
            bool stopped = false;
            try { CleanFinalizeEngine.Execute(app, doc, CleanFinalizeEngine.Inspect(doc), true); }
            catch (IOException) { stopped = true; }
            Check(stopped && app.Started == 0 && doc.TrackRevisions, "do not copy stale content or start editing");
            doc.CanCopy = true;
            var done = CleanFinalizeEngine.Execute(app, doc, CleanFinalizeEngine.Inspect(doc), true);
            Check(done.Failures == 0 && done.Summary().Contains(done.BackupPath), "backup path in result");
            Check(done.BackupPath != copy && File.ReadAllText(done.BackupPath) == doc.Content.Data &&
                File.ReadAllText(source) == "first", "unsaved edits backed up without changing original file");
            Restored(app);
            File.Delete(done.BackupPath);
            File.Delete(copy);
            File.Delete(source);
        }

        static void DialogChecks()
        {
            using (var form = new CleanFinalizeForm(new FinalizeReport { Name = "新建文档" }))
            {
                Check(form.MinimizeBox && form.ShowInTaskbar && !form.TopMost, "window chrome");
                var backup = (CheckBox)form.Controls.Find("MakeBackup", true)[0];
                var apply = (Button)form.Controls.Find("ConfirmFinalize", true)[0];
                Check(form.BackupRequested && !apply.Enabled, "new document cannot be backed up without a path");
                backup.Checked = false;
                Check(!form.BackupRequested && apply.Enabled && form.CancelButton != null, "explicit backup opt-out");
            }
            foreach (Size size in new [] { new Size(620,410), new Size(550,370) })
            using (Form preview = DialogPreviewFactory.Create("word.cleanFinalize", size))
            {
                preview.PerformAutoScale();
                preview.PerformLayout();
                using (var bitmap = new Bitmap(preview.Width, preview.Height))
                    preview.DrawToBitmap(bitmap, new Rectangle(Point.Empty, preview.Size));
                Control confirm = preview.Controls.Find("ConfirmFinalize", true)[0];
                Check(!confirm.Enabled && confirm.Width > 0 && confirm.Height > 0 &&
                    confirm.Parent.ClientRectangle.Contains(confirm.Bounds), "inert preview and confirmation button layout");
                for (int i = 0; i < 4; ++i)
                {
                    Control counter = preview.Controls.Find("Count" + i, true)[0];
                    Size actual = TextRenderer.MeasureText(counter.Text, counter.Font);
                    Check(counter.Width >= actual.Width && counter.Height >= actual.Height, "counter layout " + size);
                }
            }
        }

        [STAThread]
        public static int Main()
        {
            try
            {
                foreach (string value in new [] { "LINK Excel.Sheet", "DDE app", "DDEAUTO\tapp", " INCLUDEPICTURE file", "includetext file" })
                    Check(CleanFinalizeEngine.IsExternal(-1, value), value);
                foreach (string value in new [] { "TOC", "PAGE", "SEQ", "PAGEREF", "REF", "HYPERLINK", "LINKED" })
                    Check(!CleanFinalizeEngine.IsExternal(-1, value), value);
                FinalizeChecks();
                WhitespaceChecks();
                BackupChecks();
                DialogChecks();
                Console.WriteLine("PASS: OneClickToolsProbe, " + checks + " checks");
                return 0;
            }
            catch (Exception error) { Console.Error.WriteLine(error); return 1; }
        }
    }
}
