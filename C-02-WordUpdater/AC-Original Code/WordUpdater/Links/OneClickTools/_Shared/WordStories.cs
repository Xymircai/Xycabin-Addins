using System;
using System.Collections.Generic;

namespace WordUpdater
{
    // Only references obtained by this call belong here. The application and
    // the caller's document/selection remain borrowed on the host STA.
    internal sealed class WordReferences : IDisposable
    {
        private readonly List<object> owned = new List<object>();
        internal object Take(object value)
        {
            if (value != null) owned.Add(value);
            return value;
        }
        public void Dispose()
        {
            for (int i = owned.Count - 1; i >= 0; --i) WordEdit.Release(owned[i]);
            owned.Clear();
        }
    }

    internal class WordEditReport
    {
        private readonly List<string> warnings = new List<string>();
        internal int Failures { get; private set; }
        internal void Warn(string message)
        {
            ++Failures;
            if (warnings.Count < 3 && !warnings.Contains(message)) warnings.Add(message);
        }
        internal string Warnings
        {
            get { return Failures == 0 ? "" : "\r\n有 " + Failures + " 处需要复核。\r\n" + string.Join("\r\n", warnings); }
        }
    }

    internal static class WordStories
    {
        internal static object CurrentDocument(object application)
        {
            dynamic doc;
            try { doc = ((dynamic)application).ActiveDocument; }
            catch (Exception ex) { throw new InvalidOperationException("请先打开需要处理的文档。", ex); }
            if (doc == null) throw new InvalidOperationException("请先打开需要处理的文档。");
            try
            {
                if (Convert.ToBoolean(doc.ReadOnly) || Convert.ToInt32(doc.ProtectionType) != -1)
                    throw new InvalidOperationException("文档只读或受保护，请先确认编辑权限。");
                return doc;
            }
            catch { WordEdit.Release(doc); throw; }
        }

        // StoryRanges.Item takes a WdStoryType (sparse 1..17), not an ordinal.
        // Each header/footer or linked text-frame chain has its own coordinates.
        internal static void Visit(object document, WordEditReport report, Action<object, List<object>> visit)
        {
            dynamic doc = document;
            using (var owned = new WordReferences())
            {
                var stories = new List<object> { owned.Take(doc.Content) };
                object roots = null;
                try { roots = owned.Take(doc.StoryRanges); }
                catch (Exception ex) { report.Warn("未能枚举正文外的区域。" + ex.Message); }
                for (int kind = 2; roots != null && kind <= 17; ++kind)
                {
                    object current;
                    try { current = owned.Take(WordComCollection.Item(roots, kind)); }
                    catch { continue; } // No story of this kind in this document.
                    for (int i = 0; current != null; ++i)
                    {
                        if (i >= 65536) { report.Warn("文档区域链过长，请检查链接区域。"); break; }
                        stories.Add(current);
                        object next;
                        try { next = owned.Take(((dynamic)current).NextStoryRange); }
                        catch (Exception ex) { report.Warn("区域链读取中断。" + ex.Message); break; }
                        if (ReferenceEquals(next, current)) { report.Warn("文档区域链循环。"); break; }
                        current = next;
                    }
                }

                // Header text boxes are not always in wdTextFrameStory. Read
                // their containing stories while their anchor still exists.
                for (int i = 0; i < stories.Count; ++i)
                {
                    object range = stories[i];
                    using (var shapes = new WordReferences())
                    {
                        var floating = Floating(document, range, shapes, report);
                        foreach (object shape in floating)
                            AddTextStory(shape, stories, owned, report);
                        try { visit(range, floating); }
                        catch (Exception ex) { report.Warn("有文档区域未处理完整。" + ex.Message); }
                    }
                }
            }
        }

        internal static List<object> Floating(object document, object range, WordReferences owned, WordEditReport report)
        {
            var result = new List<object>();
            object shapes;
            if ((int)((dynamic)range).StoryType == 1)
                shapes = owned.Take(((dynamic)document).Shapes);
            else
            {
                try { shapes = owned.Take(((dynamic)range).ShapeRange); }
                catch { return result; } // Some hosts throw for a range with no shapes.
            }
            Collect(shapes, result, owned, report, 0);
            return result;
        }

        private static void Collect(object shapes, List<object> result, WordReferences owned, WordEditReport report, int depth)
        {
            if (shapes == null) return;
            if (depth > 32) { report.Warn("组合图形嵌套过深。"); return; }
            int count = (int)((dynamic)shapes).Count;
            for (int i = count; i >= 1; --i)
            {
                try
                {
                    dynamic shape = owned.Take(WordComCollection.Item(shapes, i));
                    result.Add(shape);
                    if ((int)shape.Type == 6) // msoGroup
                        Collect(owned.Take(shape.GroupItems), result, owned, report, depth + 1);
                }
                catch (Exception ex) { report.Warn("未能检查浮动图形。" + ex.Message); }
            }
        }

        private static void AddTextStory(object shape, List<object> stories, WordReferences owned, WordEditReport report)
        {
            dynamic item = shape;
            using (var refs = new WordReferences())
            {
                dynamic frame;
                try { frame = refs.Take(item.TextFrame); if (frame == null || (int)frame.HasText == 0) return; }
                catch { return; } // Pictures and non-text objects need no text traversal.
                try
                {
                    dynamic text;
                    try { text = owned.Take(frame.ContainingRange); }
                    catch { text = owned.Take(frame.TextRange); }
                    if (text == null) return;
                    foreach (dynamic known in stories)
                        if ((int)known.StoryType == (int)text.StoryType &&
                            (ReferenceEquals(known, text) || (bool)text.InStory(known))) return;
                    stories.Add(text);
                }
                catch (Exception ex) { report.Warn("未能检查文本框。" + ex.Message); }
            }
        }
    }
}
