using System;
using System.Collections.Generic;

namespace WordUpdater
{
    internal sealed class WhitespaceReport : WordEditReport
    {
        internal bool SelectionOnly;
        internal int Characters, Paragraphs, Protected;
        internal bool Changed { get { return Characters != 0 || Paragraphs != 0; } }
        internal string Summary()
        {
            return (SelectionOnly ? "选区" : "全文") + (Changed ?
                "已清理空白字符 " + Characters + " 个，空白段落 " + Paragraphs + " 个。" :
                "没有需要清理的空白。") +
                (Protected == 0 ? "" : "\r\n已保护域及其结果 " + Protected + " 处。") + Warnings;
        }
    }

    internal static class WhitespaceEngine
    {
        internal sealed class Change
        {
            internal int Start;
            internal string Original, Replacement;
            internal bool Paragraph;
        }

        private static bool Blank(char c)
        {
            switch (c)
            {
                case ' ': case '\u3000': case '\u00a0': case '\u202f':
                case '\u200b': case '\u200c': case '\u200d': case '\u2060': case '\ufeff':
                case '\t': case '\v': case '\n': return true;
                default: return false;
            }
        }

        private static bool Letter(char c)
        {
            return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z');
        }

        // A paragraph mark may be removed only if the complete blank line
        // belongs to this selection. Images and breaks are non-blank. A
        // floating shape is invisible in Range.Text, so protect its anchor.
        internal static List<Change> Plan(string text, int start, char left, char right, SortedSet<int> anchors)
        {
            var edits = new List<Change>();
            for (int i = 0; i < text.Length; )
            {
                if (!Blank(text[i]) && text[i] != '\r') { ++i; continue; }
                int begin = i;
                char prior = i > 0 ? text[i - 1] : left;
                bool gap = false;
                while (i < text.Length && Blank(text[i]))
                {
                    char c = text[i++];
                    gap |= c == ' ' || c == '\u00a0' || c == '\u3000' || c == '\u202f' ||
                           c == '\t' || c == '\v' || c == '\n';
                }
                char next = i < text.Length ? text[i] : right;
                bool paragraph = false;
                if (i < text.Length && text[i] == '\r' && (prior == '\0' || prior == '\r' || prior == '\a'))
                {
                    char after = i + 1 < text.Length ? text[i + 1] : right;
                    paragraph = after != '\0' && after != '\a' &&
                        (anchors.Count == 0 || anchors.GetViewBetween(start + begin, start + i).Count == 0);
                    if (paragraph) ++i;
                }
                if (begin == i) { ++i; continue; }
                string original = text.Substring(begin, i - begin);
                string replacement = gap && Letter(prior) && Letter(next) ? " " : "";
                if (original != replacement)
                    edits.Add(new Change { Start = start + begin, Original = original,
                        Replacement = replacement, Paragraph = paragraph });
            }
            return edits;
        }

        internal static WhitespaceReport Execute(object application, object document, object selection)
        {
            var result = new WhitespaceReport();
            using (var refs = new WordReferences())
            {
                dynamic range = refs.Take(((dynamic)selection).Range);
                int type = (int)((dynamic)selection).Type;
                result.SelectionOnly = (int)range.Start != (int)range.End;
                // An object selection or missing selection must never become
                // an implicit instruction to edit the entire document.
                if (!result.SelectionOnly && type != 1)
                    throw new InvalidOperationException("请选中文字，或将光标放入文档后重试。");
                using (WordHostStateScope.Enter(application))
                using (WordEdit.BeginUndo(application, "去除空白"))
                {
                    if (result.SelectionOnly)
                    {
                        var selected = WordEdit.SelectionRanges(selection, (object)range);
                        var shapes = WordStories.Floating(document, (object)range, refs, result);
                        Clean((object)range, selected, shapes, result);
                    }
                    else WordStories.Visit(document, result, delegate(object part, List<object> shapes)
                    {
                        dynamic story = part;
                        Clean(part, new List<WordSpan> { new WordSpan((int)story.Start, (int)story.End) }, shapes, result);
                    });
                }
            }
            return result;
        }

        private static void Clean(object part, List<WordSpan> selected, List<object> shapes, WhitespaceReport result)
        {
            var context = new List<WordSpan>();
            int protectedCount;
            List<WordSpan> areas = WordEdit.Editable(part, selected, out protectedCount, context);
            result.Protected += protectedCount;
            var anchors = new SortedSet<int>();
            foreach (dynamic shape in shapes)
            {
                using (var refs = new WordReferences())
                {
                    dynamic anchor = refs.Take(shape.Anchor);
                    anchors.Add((int)anchor.Start);
                }
            }
            using (var refs = new WordReferences())
            {
                dynamic target = refs.Take(((dynamic)part).Duplicate);
                // Descending writes preserve all earlier offsets. Do not rewrite
                // a whole paragraph, rich-text run, table or field result.
                for (int n = areas.Count - 1; n >= 0; --n)
                {
                    WordSpan area = areas[n], available = context[n];
                    string text = WordEdit.Read((object)target, area.Start, area.End);
                    char left = area.Start > available.Start ? WordEdit.Read((object)target, area.Start - 1, area.Start)[0] :
                        (area.Start == 0 ? '\0' : '\ufffc');
                    char right = area.End < available.End ? WordEdit.Read((object)target, area.End, area.End + 1)[0] : '\0';
                    List<Change> edits = Plan(text, area.Start, left, right, anchors);
                    for (int i = edits.Count - 1; i >= 0; --i)
                    {
                        Change edit = edits[i];
                        try
                        {
                            target.SetRange(edit.Start, edit.Start + edit.Original.Length);
                            if (!string.Equals((string)target.Text, edit.Original, StringComparison.Ordinal))
                            {
                                result.Warn("空白位置已变化，已跳过。");
                                continue;
                            }
                            target.Text = edit.Replacement;
                            result.Characters += edit.Original.Length - (edit.Paragraph ? 1 : 0);
                            if (edit.Paragraph) ++result.Paragraphs;
                        }
                        catch (Exception ex) { result.Warn("部分空白未能清除。" + ex.Message); }
                    }
                }
            }
        }

    }
}
