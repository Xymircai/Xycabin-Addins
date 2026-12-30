using System;
using System.Collections.Generic;
using WordUpdater;

// In-memory story and COM-shaped ranges. This probe never connects to WPS.
public static class NumberFormatProbe
{
    public sealed class Series<T>
    {
        public List<T> Values = new List<T>();
        public int Count { get { return Values.Count; } }
        public T this[int index] { get { return Values[index - 1]; } }
    }

    public sealed class Cell { public Range Range; }
    public sealed class Field { public Range Code, Result; }
    public sealed class Face
    {
        public string Name = "Arial";
        public int Color, Bold, Italic, Underline;
        public float Size = 11;
        public Face Duplicate { get { return (Face)MemberwiseClone(); } }
    }

    public sealed class Story
    {
        public string Value;
        public List<int> Styles = new List<int>();
        public Series<Field> Fields = new Series<Field>();
        public bool Fail, ExpandCells;
        public Story(string value)
        {
            Value = value;
            foreach (char c in value) Styles.Add(42);
        }
    }

    public sealed class Range
    {
        public Story Story;
        public int Start, End;
        public Range(Story story, int start, int end) { Story = story; SetRange(start, end); }
        public Range Duplicate { get { return new Range(Story, Start, End); } }
        public void WholeStory() { SetRange(0, Story.Value.Length); }
        public void SetRange(int start, int end) { Start = start; End = end; }
        public Series<Field> Fields
        {
            get
            {
                return Start == 0 && End == Story.Value.Length ? Story.Fields : new Series<Field>();
            }
        }
        public Face Font
        {
            get
            {
                int color = Story.Styles[Start];
                for (int i = Start + 1; i < End; i++)
                    if (Story.Styles[i] != color) color = 9999999;
                return new Face { Color = color, Bold = -1 };
            }
            set
            {
                if (value.Color == 9999999 || value.Bold != -1) throw new Exception("Mixed font applied");
                for (int i = Start; i < End; i++) Story.Styles[i] = value.Color;
            }
        }
        public string Text
        {
            get
            {
                string value = Story.Value.Substring(Start, End - Start);
                return Story.ExpandCells ? value.Replace("\a", "\r\a") : value;
            }
            set
            {
                if (Story.Fail) throw new InvalidOperationException("read-only");
                Story.Value = Story.Value.Remove(Start, End - Start).Insert(Start, value);
                Story.Styles.RemoveRange(Start, End - Start);
                // Simulate a host that discards styles on assignment.
                Story.Styles.InsertRange(Start, new int[value.Length]);
                End = Start + value.Length;
            }
        }
    }

    public sealed class Selection
    {
        public Range Range;
        public int Type = 2;
        public Series<Cell> Cells = new Series<Cell>();
        public string Text { get { return Range.Text; } }
    }

    public sealed class Undo
    {
        public int Begins, Ends;
        public void StartCustomRecord(string name) { Begins++; }
        public void EndCustomRecord() { Ends++; }
    }

    public sealed class Host
    {
        public Undo UndoRecord = new Undo();
        public Story Story;
        public Selection Selection = new Selection();
        public Host(string value)
        {
            Story = new Story(value);
            Selection.Range = new Range(Story, 0, value.Length);
        }
    }

    private static int assertions;
    private static void Check(bool ok, string label)
    {
        if (!ok) throw new Exception(label);
        assertions++;
    }

    private static NumberFormatResult Run(Host host, NumberOperation operation)
    {
        var result = new NumberFormatResult();
        NumberFormatEngine.Apply(host, operation, "数字格式", result);
        return result;
    }

    private static void Case(NumberOperation operation, string input, string expected, int count)
    {
        var host = new Host(input);
        var result = Run(host, operation);
        Check(host.Story.Value == expected && count == result.Changed,
            operation + " expected " + expected + " but got " + host.Story.Value);
        Check(host.UndoRecord.Begins == (count > 0 ? 1 : 0) && host.UndoRecord.Ends == host.UndoRecord.Begins,
              "custom undo group");
        Check(host.Story.Styles.TrueForAll(style => style == 42), "numeric font");
    }

    private static void Conversions()
    {
        Case(NumberOperation.AddThousands, "本年金额为10017，-10017.50及(12345678.00)。",
            "本年金额为10,017.00，-10,017.50及(12,345,678.00)。", 3);
        Case(NumberOperation.AddThousands, "12345.1 100 0 .5 12345.126 999.999 1,000 1,234.1",
            "12,345.10 100.00 0.00 0.50 12,345.13 1,000.00 1,000.00 1,234.10", 8);
        Case(NumberOperation.AddThousands, "1,000.00 123.00", "1,000.00 123.00", 0);
        Case(NumberOperation.AddThousands, "1,000.00 123.0000", "1,000.00 123.00", 1);
        Case(NumberOperation.Multiply100, "0.1523 1,234.5 -.01595 (0.00005) 0",
            "15.23 123,450.00 -1.60 (0.01) 0.00", 5);
        Case(NumberOperation.Divide10000, "100,170 12,345,678 10017 50 49.999 -999950",
            "10.02 1,234.57 1.00 0.01 0.00 -100.00", 6);
        Case(NumberOperation.AddWan, "100170 12,345.1 12345678 (10017) −9999950 2万",
            "100170万 12,345.1万 12345678万 (10017万) −9999950万 2万", 5);
        Case(NumberOperation.AddPercent, "15.23 0.15 0.25% 42％ (123) %", "15.23% 0.15% 0.25% 42％ (123) %", 2);
        Case(NumberOperation.AddWan, "100,000,000,000,000,000,000,000,000,000", "100,000,000,000,000,000,000,000,000,000万", 1);
        Case(NumberOperation.AddPercent, "2026年 2026-12-29 2026年12月29日 2026/1/8 2026.12.29 12:30:45 A1001 V1.0 AB-003 20Q 1,23",
             "2026年 2026-12-29 2026年12月29日 2026/1/8 2026.12.29 12:30:45 A1001 V1.0 AB-003 20Q 1,23", 0);
        Case(NumberOperation.AddPercent, "截至2026年12月31日金额15，2026 年 6 月 3 日比例7.2，2026年10017元",
            "截至2026年12月31日金额15%，2026 年 6 月 3 日比例7.2%，2026年10017%元", 3);
        Case(NumberOperation.AddThousands, "2026-12-29 10017 A1001-01234 V1.0.10000 10017.00",
            "2026-12-29 10,017.00 A1001-01234 V1.0.10000 10,017.00", 2);
        Case(NumberOperation.AddWan, "－100170 0.5 100170 万元 100170萬元 100170万",
            "－100170万 0.5万 100170 万元 100170萬元 100170万", 2);
    }

    private static void SelectionSafety()
    {
        var host = new Host("10017 12000 13000");
        host.Selection.Range.SetRange(6, 11);
        Run(host, NumberOperation.AddThousands);
        Check(host.Story.Value == "10017 12,000.00 13000", "selected text only");
        host = new Host("A1234 123456 2026年 10017%");
        foreach (var span in new[] { new WordSpan(1, 5), new WordSpan(6, 10), new WordSpan(13, 17), new WordSpan(19, 24) })
        {
            host.Selection.Range.SetRange(span.Start, span.End);
            Check(Run(host, NumberOperation.AddPercent).Changed == 0, "selection context");
        }
        host.Selection.Range.SetRange(1, 1);
        Check(Run(host, NumberOperation.AddWan).NoSelection && host.UndoRecord.Begins == 0, "insertion point");
        host = new Host("截至2026-12-29金额10,017.00，编号V1.05");
        foreach (string partial in new[] { "2026", "12", "29", "10", "017", "10,017", "00", "1.05" })
        {
            int start = host.Story.Value.IndexOf(partial, StringComparison.Ordinal);
            host.Selection.Range.SetRange(start, start + partial.Length);
            Check(Run(host, NumberOperation.Multiply100).Changed == 0, "date or partial token " + partial);
        }

        host = new Host("10017 12345 55000\a");
        host.Selection.Cells.Values.Add(new Cell { Range = host.Selection.Range.Duplicate });
        host.Selection.Range.SetRange(6, 11);
        Check(Run(host, NumberOperation.AddThousands).Changed == 1 && host.Story.Value == "10017 12,345.00 55000\a",
              "partial cell selection");

        host = new Host("10017\r\a20017\r\a30017\r\a40017\r\a");
        host.Selection.Type = 4;
        foreach (int start in new[] { 14, 0, 14 })
            host.Selection.Cells.Values.Add(new Cell { Range = new Range(host.Story, start, start + 7) });
        var changed = Run(host, NumberOperation.AddThousands);
        Check(host.Story.Value == "10,017.00\r\a20017\r\a30,017.00\r\a40017\r\a" && changed.Changed == 2,
              "non-contiguous selected cells and duplicate entries");

        host = new Host("10017\a20017\a30017\a40017\a");
        host.Story.ExpandCells = true;
        host.Selection.Range.SetRange(0, 18);
        foreach (int start in new[] { 0, 12 })
            host.Selection.Cells.Values.Add(new Cell { Range = new Range(host.Story, start, start + 6) });
        changed = Run(host, NumberOperation.AddThousands);
        Check(host.Story.Value == "10,017.00\a20017\a30,017.00\a40017\a" && changed.Changed == 2,
              "rectangular cell selection with compact paragraph markers");

        host = new Host("10017\a20017\a30017\a40017\a");
        foreach (int start in new[] { 0, 12 })
            host.Selection.Cells.Values.Add(new Cell { Range = new Range(host.Story, start, start + 6) });
        changed = Run(host, NumberOperation.AddThousands);
        Check(host.Story.Value == "10,017.00\a20017\a30,017.00\a40017\a" && changed.Changed == 2,
              "bounding rectangle must not include unselected trailing cells");

        host = new Host("金额10017\r\a尾数20017");
        host.Selection.Cells.Values.Add(new Cell { Range = new Range(host.Story, 2, 9) });
        Check(Run(host, NumberOperation.AddThousands).Changed == 2 && host.Story.Value == "金额10,017.00\r\a尾数20,017.00",
              "text and table in one continuous selection");

        host = new Host("10017 \u0013LINK 50000\u001499999\u0015 30017");
        int begin = host.Story.Value.IndexOf('\u0013'), mid = host.Story.Value.IndexOf('\u0014');
        int end = host.Story.Value.IndexOf('\u0015');
        host.Story.Fields.Values.Add(new Field { Code = new Range(host.Story, begin + 1, mid),
            Result = new Range(host.Story, mid + 1, end) });
        host.Selection.Range.SetRange(mid + 2, end - 1);
        var inner = Run(host, NumberOperation.AddThousands);
        Check(inner.Changed == 0 && inner.Protected == 1, "selection inside a LINK result");
        host.Selection.Range.WholeStory();
        var all = Run(host, NumberOperation.AddThousands);
        Check(all.Changed == 2 && all.Protected == 1 && host.Story.Value == "10,017.00 \u0013LINK 50000\u001499999\u0015 30,017.00",
              "protect code, result and separators");
    }

    private static void FormattingAndUndo()
    {
        var host = new Host("甲12345乙");
        host.Story.Styles = new List<int> { 9, 1, 2, 3, 4, 5, 8 };
        Run(host, NumberOperation.AddThousands);
        Check(host.Story.Value == "甲12,345.00乙" && String.Join(",", host.Story.Styles) == "9,1,2,3,4,5,5,5,5,5,8",
              "mixed style add thousands with two decimals");
        host = new Host("甲12345乙");
        host.Story.Styles = new List<int> { 9, 1, 2, 3, 4, 5, 8 };
        Run(host, NumberOperation.AddWan);
        Check(host.Story.Value == "甲12345万乙" && String.Join(",", host.Story.Styles) == "9,1,2,3,4,5,5,8",
              "mixed style append wan suffix");
        host = new Host("甲12乙");
        host.Story.Styles = new List<int> { 9, 1, 2, 8 };
        host.UndoRecord = null;
        Run(host, NumberOperation.Multiply100);
        Check(host.Story.Value == "甲1200.00乙" && String.Join(",", host.Story.Styles) == "9,1,2,2,2,2,2,2,8",
              "mixed style extension with no UndoRecord");
        host = new Host("10017");
        host.Story.Fail = true;
        bool stopped = false;
        try { Run(host, NumberOperation.AddWan); }
        catch (InvalidOperationException) { stopped = true; }
        Check(stopped && host.UndoRecord.Begins == 1 && host.UndoRecord.Ends == 1, "close undo group on error");
    }

    public static int Main()
    {
        try
        {
            Conversions();
            SelectionSafety();
            FormattingAndUndo();
            Console.WriteLine("NumberFormatProbe PASS (" + assertions + " checks)");
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
    }
}
