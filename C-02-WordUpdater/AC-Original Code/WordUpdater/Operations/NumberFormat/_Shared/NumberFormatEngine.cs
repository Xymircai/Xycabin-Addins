using System;
using System.Collections.Generic;

namespace WordUpdater
{
    internal static class NumberFormatEngine
    {
        internal static void Apply(object app, NumberOperation operation, string title, NumberFormatResult result)
        {
            object selection = null, range = null, cursor = null;
            try
            {
                selection = ((dynamic)app).Selection;
                range = ((dynamic)selection).Range;
                List<WordSpan> selected = WordEdit.SelectionRanges(selection, range);
                if (selected.Count == 0) { result.NoSelection = true; return; }
                var limits = new List<WordSpan>();
                List<WordSpan> spans = WordEdit.Editable(range, selected, out result.Protected, limits);
                var edits = new List<NumberEdit>();
                cursor = ((dynamic)range).Duplicate;
                for (int i = 0; i < spans.Count; i++)
                {
                    // Look just outside the selection for year suffixes, existing
                    // units and partial IDs. The context never crosses a field.
                    WordSpan span = spans[i];
                    int start = Math.Max(limits[i].Start, span.Start - 32);
                    int end = Math.Min(limits[i].End, span.End + 32);
                    string text = WordEdit.Read(cursor, start, end);
                    NumberFormatRules.Find(text, start, span, operation, result, edits);
                }
                if (edits.Count == 0) return;
                using (WordEdit.BeginUndo(app, title))
                {
                    // Reverse order keeps earlier absolute offsets valid, even
                    // when the replacement adds commas or removes several digits.
                    for (int i = edits.Count - 1; i >= 0; i--)
                    {
                        NumberEdit edit = edits[i];
                        if (operation == NumberOperation.AddThousands)
                        {
                            int point = edit.Original.IndexOf('.');
                            if (point < 0) point = edit.Original.Length;
                            for (int p = point - 3; p > 0; p -= 3)
                            {
                                string digit = edit.Original.Substring(p - 1, 1);
                                Replace(cursor, edit.Start + p - 1, digit, digit + ",");
                            }
                        }
                        else if (operation == NumberOperation.AddPercent)
                        {
                            int p = edit.Original.Length - 1;
                            string digit = edit.Original.Substring(p);
                            Replace(cursor, edit.Start + p, digit, digit + "%");
                        }
                        else Replace(cursor, edit.Start, edit.Original, edit.Replacement);
                        result.Changed++;
                    }
                }
            }
            finally
            {
                WordEdit.Release(cursor);
                WordEdit.Release(range);
                WordEdit.Release(selection);
            }
        }

        private static void Replace(object cursor, int start, string before, string after)
        {
            dynamic target = cursor;
            target.SetRange(start, start + before.Length);
            if (!String.Equals((string)target.Text, before, StringComparison.Ordinal))
                throw new InvalidOperationException("选区内容发生变化，已停止处理。");
            object font = null, saved = null;
            try
            {
                font = target.Font;
                if (before.Length > 1 && Mixed(font))
                {
                    // Preserve per-character formatting when a single amount
                    // contains multiple typefaces, weights or colours.
                    for (int i = before.Length - 1; i >= 0; i--)
                    {
                        string oldChar = before.Substring(i, 1);
                        string newChar = i >= after.Length ? "" :
                            (i == before.Length - 1 ? after.Substring(i) : after.Substring(i, 1));
                        if (newChar != oldChar) Replace(cursor, start + i, oldChar, newChar);
                    }
                    return;
                }
                if (after.Length != 0) saved = ((dynamic)font).Duplicate;
                target.Text = after;
                if (after.Length == 0) return;
                target.SetRange(start, start + after.Length);
                if (!String.Equals((string)target.Text, after, StringComparison.Ordinal))
                    throw new InvalidOperationException("无法核对替换后的数值，已停止处理。");
                target.Font = (dynamic)saved;
            }
            finally { WordEdit.Release(saved); WordEdit.Release(font); }
        }

        private static bool Mixed(dynamic font)
        {
            const int wdUndefined = 9999999;
            return String.IsNullOrEmpty((string)font.Name) ||
                (int)font.Bold == wdUndefined || (int)font.Color == wdUndefined ||
                (float)font.Size == wdUndefined || (int)font.Italic == wdUndefined ||
                (int)font.Underline == wdUndefined;
        }
    }
}
