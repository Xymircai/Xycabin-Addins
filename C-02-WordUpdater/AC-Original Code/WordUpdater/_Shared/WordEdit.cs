using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace WordUpdater
{
    // Half-open character offsets within one story. Document.Range would silently
    // switch header, footnote and text-box selections back to the main story.
    internal struct WordSpan
    {
        internal readonly int Start, End;
        internal WordSpan(int start, int end)
        {
            if (start < 0 || end < start) throw new ArgumentOutOfRangeException("start");
            Start = start;
            End = end;
        }
    }

    internal static class WordEdit
    {
        internal static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);
        }

        // Range.Text can expose a two-character end-of-cell marker for one
        // story position. Keep one character per position, including opaque
        // placeholders for hidden runs that cannot be safely edited.
        internal static string Read(object target, int start, int end)
        {
            if (end <= start) return "";
            dynamic range = target;
            range.SetRange(start, end);
            string text = (string)range.Text ?? "";
            if (text.Length == end - start) return text;
            string compact = text.Replace("\r\a", "\a");
            if (compact.Length == end - start) return compact;
            if (end - start == 1) return "\ufffc";
            int middle = start + (end - start) / 2;
            return Read(target, start, middle) + Read(target, middle, end);
        }

        private static List<WordSpan> Union(List<WordSpan> ranges)
        {
            ranges.Sort((a, b) => a.Start.CompareTo(b.Start));
            var result = new List<WordSpan>();
            foreach (WordSpan span in ranges)
            {
                if (span.End == span.Start) continue;
                int last = result.Count - 1;
                if (last >= 0 && result[last].End >= span.Start)
                    result[last] = new WordSpan(result[last].Start, Math.Max(result[last].End, span.End));
                else result.Add(span);
            }
            return result;
        }

        internal static List<WordSpan> SelectionRanges(object selection, object range)
        {
            dynamic selected = selection, source = range;
            var bounds = new WordSpan((int)source.Start, (int)source.End);
            var parts = new List<WordSpan>();
            if (bounds.Start == bounds.End) return parts;
            int type = (int)selected.Type;
            const int wdSelectionNormal = 2, wdSelectionColumn = 4, wdSelectionRow = 5;
            bool wholeCells = type == wdSelectionColumn || type == wdSelectionRow;
            if (!wholeCells && type != wdSelectionNormal)
                throw new InvalidOperationException("请选择连续文字或表格单元格。");

            // A rectangular selection's Range can enclose unrelated cells. Only
            // Selection.Cells identifies the individual cells in the rectangle.
            object cells = null;
            try
            {
                int count;
                try { cells = selected.Cells; count = (int)((dynamic)cells).Count; }
                catch
                {
                    if (wholeCells || ((string)source.Text ?? "").Contains("\a"))
                        throw new InvalidOperationException("无法核对选中的单元格，已停止处理。");
                    count = 0;
                }
                for (int i = 1; i <= count; i++)
                {
                    object cell = null, extent = null;
                    try
                    {
                        cell = WordComCollection.Item(cells, i);
                        extent = ((dynamic)cell).Range;
                        int start = (int)((dynamic)extent).Start, end = (int)((dynamic)extent).End;
                        if (!wholeCells)
                        {
                            start = Math.Max(bounds.Start, start);
                            end = Math.Min(bounds.End, end);
                        }
                        if (end > start) parts.Add(new WordSpan(start, end));
                    }
                    finally { Release(extent); Release(cell); }
                }
                if (parts.Count == 0)
                {
                    if (wholeCells || count != 0 || ((string)source.Text ?? "").Contains("\a"))
                        throw new InvalidOperationException("无法定位选中的单元格，已停止处理。");
                    return new List<WordSpan> { bounds };
                }
                parts = Union(parts);
                // A continuous selection can include prose before/after tables.
                // Never infer a continuous range for disjoint cell selections.
                if (!wholeCells && (parts[0].Start > bounds.Start || parts[parts.Count - 1].End < bounds.End))
                {
                    if (!String.Equals((string)selected.Text, (string)source.Text, StringComparison.Ordinal))
                        throw new InvalidOperationException("无法核对不连续选区，请分段选择后重试。");
                    object edge = null;
                    try
                    {
                        edge = source.Duplicate;
                        int last = parts.Count - 1;
                        if (!Read(edge, bounds.Start, parts[0].Start).Contains("\a"))
                            parts[0] = new WordSpan(bounds.Start, parts[0].End);
                        if (!Read(edge, parts[last].End, bounds.End).Contains("\a"))
                            parts[last] = new WordSpan(parts[last].Start, bounds.End);
                    }
                    finally { Release(edge); }
                }
                return parts;
            }
            finally { Release(cells); }
        }

        // Scan the entire story: a selection inside a LINK result typically has
        // Fields.Count == 0. Both field delimiters must be excluded as well.
        internal static List<WordSpan> Editable(object range, List<WordSpan> spans, out int protectedCount,
                                               List<WordSpan> context = null)
        {
            protectedCount = 0;
            if (context != null) context.Clear();
            var allowed = new List<WordSpan>();
            if (spans.Count == 0) return allowed;
            var selected = Union(new List<WordSpan>(spans));
            var blocked = new List<WordSpan>();
            object story = null, fields = null;
            int first, last;
            try
            {
                story = ((dynamic)range).Duplicate;
                dynamic all = story;
                try { all.WholeStory(); }
                catch { all.SetRange(0, (int)all.StoryLength); }
                first = (int)all.Start;
                last = (int)all.End;
                if (selected.Count == 0) return allowed;
                if (selected[0].Start < first || selected[selected.Count - 1].End > last)
                    throw new InvalidOperationException("选区超出当前文档范围，已停止处理。");
                fields = all.Fields;
                int count = (int)((dynamic)fields).Count;
                for (int i = 1; i <= count; i++)
                {
                    object field = null, code = null, result = null;
                    try
                    {
                        field = WordComCollection.Item(fields, i);
                        code = ((dynamic)field).Code;
                        result = ((dynamic)field).Result;
                        int start = Math.Min((int)((dynamic)code).Start, (int)((dynamic)result).Start) - 1;
                        int end = Math.Max((int)((dynamic)code).End, (int)((dynamic)result).End) + 1;
                        if (end <= start || start > last || end < first)
                            throw new InvalidOperationException("无法核对域边界，已停止处理。");
                        blocked.Add(new WordSpan(Math.Max(first, start), Math.Min(last, end)));
                    }
                    finally { Release(result); Release(code); Release(field); }
                }
            }
            finally { Release(fields); Release(story); }

            // Walk both sorted lists once. A field can cover several selected cells.
            blocked = Union(blocked);
            int index = 0, previous = -1;
            foreach (WordSpan span in selected)
            {
                int cursor = span.Start;
                while (index < blocked.Count && blocked[index].End <= cursor) index++;
                while (index < blocked.Count && blocked[index].Start < span.End)
                {
                    WordSpan skip = blocked[index];
                    if (previous != index) { protectedCount++; previous = index; }
                    if (cursor < skip.Start)
                    {
                        allowed.Add(new WordSpan(cursor, skip.Start));
                        if (context != null) context.Add(new WordSpan(index == 0 ? first : blocked[index - 1].End, skip.Start));
                    }
                    cursor = skip.End;
                    if (cursor >= span.End) break;
                    index++;
                }
                if (cursor < span.End)
                {
                    allowed.Add(new WordSpan(cursor, span.End));
                    if (context != null) context.Add(new WordSpan(index == 0 ? first : blocked[index - 1].End,
                        index == blocked.Count ? last : blocked[index].Start));
                }
            }
            return allowed;
        }

        internal static IDisposable BeginUndo(object app, string title)
        {
            return new UndoScope(app, title);
        }

        private sealed class UndoScope : IDisposable
        {
            private object record;
            internal UndoScope(object app, string title)
            {
                try
                {
                    record = ((dynamic)app).UndoRecord;
                    ((dynamic)record).StartCustomRecord(title);
                }
                catch
                {
                    // Older WPS versions have no custom undo support.
                    Release(record);
                    record = null;
                }
            }

            public void Dispose()
            {
                if (record == null) return;
                try { ((dynamic)record).EndCustomRecord(); }
                finally { Release(record); record = null; }
            }
        }
    }
}
