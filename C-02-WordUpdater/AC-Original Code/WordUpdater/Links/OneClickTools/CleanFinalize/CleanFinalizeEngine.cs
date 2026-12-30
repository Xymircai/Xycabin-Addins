using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;

namespace WordUpdater
{
    // A value-only snapshot: the confirmation STA never receives a Word object.
    internal sealed class FinalizeReport : WordEditReport
    {
        internal string Name, BackupPath;
        internal bool HasPath, Saved;
        internal int Links, Formulas, Revisions, Comments, Formatted;
        internal string Summary()
        {
            return string.Format("断开外部链接 {0} 处，固定表格公式 {1} 处。\r\n接受修订 {2} 处，删除批注 {3} 条。\r\n完成黑字与清除底色的文档区域 {4} 个。",
                Links, Formulas, Revisions, Comments, Formatted) + Warnings +
                (string.IsNullOrEmpty(BackupPath) ? "" : "\r\n\r\n定稿前备份\r\n" + BackupPath);
        }
    }

    internal static class CleanFinalizeEngine
    {
        internal static FinalizeReport Inspect(object document)
        {
            dynamic doc = document;
            var result = new FinalizeReport { Name = (string)doc.Name, Saved = Convert.ToBoolean(doc.Saved) };
            result.HasPath = !string.IsNullOrEmpty((string)doc.Path) && File.Exists((string)doc.FullName);
            using (var refs = new WordReferences())
            {
                dynamic comments = refs.Take(doc.Comments);
                result.Comments = (int)comments.Count;
            }
            WordStories.Visit(document, result, delegate(object part, List<object> shapes)
            {
                using (var refs = new WordReferences())
                {
                    dynamic revisions = refs.Take(((dynamic)part).Revisions);
                    result.Revisions += (int)revisions.Count;
                }
                ProcessLinks(part, shapes, false, result);
            });
            return result;
        }

        // File.Copy is correct only for an already saved, unchanged document.
        // Never SaveAs the user's document or silently copy stale disk contents.
        internal static string Backup(object document)
        {
            dynamic doc = document;
            if (string.IsNullOrEmpty((string)doc.Path) || !File.Exists((string)doc.FullName))
                throw new InvalidOperationException("请先将文档保存到本地目录，再创建定稿前备份。");
            string source = (string)doc.FullName;
            string path = Path.Combine(Path.GetDirectoryName(source), Path.GetFileNameWithoutExtension(source) +
                "_定稿前备份_" + DateTime.Now.ToString("yyyyMMdd_HHmmss_fff", CultureInfo.InvariantCulture) +
                "_" + Guid.NewGuid().ToString("N").Substring(0, 6) + Path.GetExtension(source));
            if (Convert.ToBoolean(doc.Saved)) File.Copy(source, path, false);
            else
            {
                try { doc.SaveCopyAs(path); }
                catch (Exception ex) { throw new IOException("未能备份当前修改，请先保存文档再试。", ex); }
            }
            if (!File.Exists(path) || new FileInfo(path).Length == 0 ||
                !string.Equals((string)doc.FullName, source, StringComparison.OrdinalIgnoreCase))
                throw new IOException("备份校验失败，已停止定稿。请核对文档和备份文件。");
            return path;
        }

        internal static FinalizeReport Execute(object application, object document, FinalizeReport before, bool backup)
        {
            var done = new FinalizeReport();
            using (var refs = new WordReferences())
            {
                object active = refs.Take(WordStories.CurrentDocument(application));
                if (!ReferenceEquals(active, document) || !string.Equals((string)((dynamic)active).Name, before.Name, StringComparison.Ordinal))
                    throw new InvalidOperationException("当前文档已切换，请重新确认。");
            }
            if (backup) done.BackupPath = Backup(document);
            try
            {
                using (WordHostStateScope.Enter(application))
                using (WordEdit.BeginUndo(application, "清洁定稿"))
                {
                    dynamic doc = document;
                    // Stop tracking before unlinking. Otherwise the "old" links
                    // remain inside deletions and are counted a second time.
                    doc.TrackRevisions = false;
                    if (Convert.ToBoolean(doc.TrackRevisions))
                        throw new InvalidOperationException("当前文档不允许关闭修订，已停止定稿。");

                    WordStories.Visit(document, done, delegate(object part, List<object> shapes)
                    {
                        ProcessLinks(part, shapes, true, done);
                    });
                    AcceptRevisions(document, done);
                    DeleteComments(document, done);

                    // Accepting deletions and removing comments invalidates old
                    // ranges. Re-open every story and check remaining links.
                    var left = new FinalizeReport();
                    WordStories.Visit(document, done, delegate(object part, List<object> shapes)
                    {
                        FormatStory(part, done);
                        ProcessLinks(part, shapes, false, left);
                    });
                    if (left.Links + left.Formulas != 0)
                        done.Warn("仍有外部链接 " + left.Links + " 处、表格公式 " + left.Formulas + " 处。");
                    if (left.Failures != 0) done.Warn("未能完整复核链接。" + left.Warnings);
                    if (Convert.ToBoolean(doc.TrackRevisions)) done.Warn("修订模式仍开启。");
                }
            }
            catch (Exception ex) { done.Warn("定稿未全部完成，请检查文档后再保存。" + ex.Message); }
            return done;
        }

        private static void AcceptRevisions(object document, FinalizeReport done)
        {
            // Document.Revisions only represents the main story in Word.
            WordStories.Visit(document, done, delegate(object part, List<object> shapes)
            {
                using (var refs = new WordReferences())
                {
                    dynamic revisions = refs.Take(((dynamic)part).Revisions);
                    int count = (int)revisions.Count;
                    if (count == 0) return;
                    revisions.AcceptAll();
                    int pending = (int)revisions.Count;
                    done.Revisions += Math.Max(0, count - pending);
                    if (pending > 0) done.Warn("仍有未接受的修订。");
                }
            });
        }

        private static void DeleteComments(object document, FinalizeReport done)
        {
            dynamic doc = document;
            using (var refs = new WordReferences())
            {
                dynamic all = refs.Take(doc.Comments);
                int count = (int)all.Count;
                if (count == 0) return;
                try { doc.DeleteAllComments(); }
                catch { /* WPS versions without the bulk method use Comment.Delete below. */ }
                for (int i = (int)all.Count; i > 0; --i)
                {
                    try
                    {
                        using (var item = new WordReferences())
                        {
                            dynamic comment = item.Take(WordComCollection.Item(all, i));
                            comment.Delete();
                        }
                    }
                    catch (Exception ex) { done.Warn("批注未删除。" + ex.Message); }
                }
                int pending = (int)all.Count;
                done.Comments = Math.Max(0, count - pending);
                if (pending != 0) done.Warn("仍有批注 " + pending + " 条。");
            }
        }

        internal static bool IsExternal(int type, string code)
        {
            // wdFieldDDE, wdFieldDDEAuto, wdFieldLink, wdFieldIncludePicture, wdFieldIncludeText
            if (type == 45 || type == 46 || type == 56 || type == 67 || type == 68) return true;
            string head = (code ?? "").TrimStart().Split(new char[] { ' ', '\t', '\r', '\n' }, 2)[0];
            switch (head.ToUpperInvariant())
            {
                case "LINK": case "DDE": case "DDEAUTO": case "INCLUDEPICTURE": case "INCLUDETEXT": return true;
                default: return false;
            }
        }

        private static void ProcessLinks(object part, List<object> floating, bool apply, FinalizeReport result)
        {
            dynamic range = part;
            using (var refs = new WordReferences())
            {
                dynamic fields = refs.Take(range.Fields);
                var included = new List<WordSpan>();
                for (int i = (int)fields.Count; i > 0; --i)
                {
                    try
                    {
                        using (var item = new WordReferences())
                        {
                            dynamic field = item.Take(WordComCollection.Item(fields, i));
                            dynamic code = item.Take(field.Code);
                            string text = ((string)code.Text ?? "").TrimStart();
                            int type = (int)field.Type;
                            bool link = IsExternal(type, text);
                            if (!link)
                            {
                                if (type != 34 && !text.StartsWith("=", StringComparison.Ordinal)) continue;
                                dynamic tables = item.Take(code.Tables);
                                if ((int)tables.Count == 0) continue;
                            }
                            if (apply) field.Unlink(); // keep cached result; never refresh an external source
                            else if (link)
                            {
                                dynamic shown = item.Take(field.Result);
                                included.Add(new WordSpan((int)shown.Start, (int)shown.End));
                            }
                            if (link) ++result.Links;
                            else ++result.Formulas;
                        }
                    }
                    catch (Exception ex) { result.Warn("链接或公式域处理失败。" + ex.Message); }
                }
                // An INCLUDEPICTURE result can also appear as an InlineShape.
                // Inspect shapes after unlinking, as the object may now be static.
                dynamic inline = refs.Take(range.InlineShapes);
                for (int i = (int)inline.Count; i >= 1; --i)
                {
                    using (var item = new WordReferences())
                    {
                        object shape = item.Take(WordComCollection.Item(inline, i));
                        ProcessShape(shape, true, apply, included, result);
                    }
                }
                foreach (object shape in floating) ProcessShape(shape, false, apply, included, result);
            }
        }

        private static void ProcessShape(object shape, bool inline, bool apply, List<WordSpan> included, FinalizeReport result)
        {
            dynamic item = shape;
            using (var refs = new WordReferences())
            {
                try
                {
                    int type = (int)item.Type;
                    bool linked = inline ? type == 2 || type == 4 : type == 10 || type == 11;
                    dynamic format;
                    try { format = refs.Take(item.LinkFormat); }
                    catch { if (linked) throw; return; } // Embedded pictures do not expose LinkFormat.
                    if (format == null)
                    {
                        if (linked) result.Warn("链接对象无法访问。");
                        return;
                    }
                    if (!linked)
                    {
                        try { if (string.IsNullOrWhiteSpace((string)format.SourceFullName)) return; }
                        catch { return; }
                    }
                    if (!apply && inline && included.Count > 0)
                    {
                        dynamic anchor = refs.Take(item.Range);
                        int start = (int)anchor.Start;
                        if (included.Exists(s => s.Start <= start && start < s.End)) return;
                    }
                    if (apply) format.BreakLink();
                    ++result.Links;
                }
                catch (Exception ex) { result.Warn("链接对象处理失败。" + ex.Message); }
            }
        }

        private static void FormatStory(object part, FinalizeReport done)
        {
            dynamic range = part;
            int failures = done.Failures;
            using (var refs = new WordReferences())
            {
                dynamic font = refs.Take(range.Font);
                try { font.Color = 0; }
                catch (Exception ex) { done.Warn("文字未设为黑色。" + ex.Message); }
                try { range.HighlightColorIndex = 0; }
                catch (Exception ex) { done.Warn("高亮未清除。" + ex.Message); }
                try { ClearShading(refs.Take(font.Shading)); }
                catch (Exception ex) { done.Warn("文字底纹未清除。" + ex.Message); }
                try
                {
                    dynamic paragraph = refs.Take(range.ParagraphFormat);
                    ClearShading(refs.Take(paragraph.Shading));
                }
                catch (Exception ex) { done.Warn("段落底纹未清除。" + ex.Message); }

                dynamic tables = refs.Take(range.Tables);
                for (int i = 1, n = (int)tables.Count; i <= n; ++i)
                {
                    try
                    {
                        using (var tableRefs = new WordReferences())
                        {
                            dynamic table = tableRefs.Take(WordComCollection.Item(tables, i));
                            dynamic body = tableRefs.Take(table.Range);
                            dynamic cells = tableRefs.Take(body.Cells);
                            for (int j = 1, m = (int)cells.Count; j <= m; ++j)
                            {
                                try
                                {
                                    using (var item = new WordReferences())
                                    {
                                        dynamic cell = item.Take(WordComCollection.Item(cells, j));
                                        ClearShading(item.Take(cell.Shading));
                                    }
                                }
                                catch (Exception ex) { done.Warn("单元格底纹未清除。" + ex.Message); }
                            }
                        }
                    }
                    catch (Exception ex) { done.Warn("表格底纹未清除。" + ex.Message); }
                }
            }
            if (failures == done.Failures) ++done.Formatted;
        }

        private static void ClearShading(object shade)
        {
            dynamic shading = shade;
            const int automatic = -16777216; // wdColorAutomatic, no explicit white fill
            shading.Texture = 0;
            shading.ForegroundPatternColor = automatic;
            shading.BackgroundPatternColor = automatic;
        }
    }
}
