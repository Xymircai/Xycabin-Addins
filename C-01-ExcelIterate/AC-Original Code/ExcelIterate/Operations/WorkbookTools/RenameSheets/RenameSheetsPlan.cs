using System;
using System.Collections.Generic;
using System.Linq;

namespace Excel_Iterate
{
    internal sealed class RenameSheetSnapshot
    {
        internal readonly WorkbookToolBook Source;
        internal readonly string[] Worksheets, AllTabs;
        internal readonly string Digest, Blocked;
        internal readonly bool MacroWorkbook;

        internal RenameSheetSnapshot(WorkbookToolBook source, string[] worksheets, string[] allTabs, string digest,
            string blocked, bool macroWorkbook)
        {
            Source = source;
            Worksheets = worksheets;
            AllTabs = allTabs;
            Digest = digest;
            Blocked = blocked;
            MacroWorkbook = macroWorkbook;
        }
    }

    internal sealed class RenameSheetGroup
    {
        internal readonly string OldName;
        internal readonly WorkbookToolBook[] Books;

        internal RenameSheetGroup(string oldName, WorkbookToolBook[] books)
        { OldName = oldName; Books = books; }

        internal string Scope(int total)
        {
            if (total == 1) return "所选工作簿";
            string label = Books.Length == total ? "全部共有" : Books.Length == 1 ? "单簿独有" : "部分共有";
            return label + "（" + Books.Length + "/" + total + "）";
        }
    }

    internal sealed class RenameSheetChange
    {
        internal readonly string OldName, NewName;
        internal RenameSheetChange(string oldName, string newName) { OldName = oldName; NewName = newName; }
    }

    internal sealed class RenameSheetPlan
    {
        internal readonly RenameSheetSnapshot Snapshot;
        internal readonly RenameSheetChange[] Changes;
        internal string FirstSavePath;
        internal int FirstSaveFormat;

        private RenameSheetPlan(RenameSheetSnapshot snapshot, RenameSheetChange[] changes)
        { Snapshot = snapshot; Changes = changes; }

        internal static RenameSheetGroup[] Groups(IEnumerable<RenameSheetSnapshot> books)
        {
            return books.SelectMany(book => book.Worksheets.Select(name => new { Name = name, Book = book.Source }))
                .GroupBy(row => row.Name, StringComparer.OrdinalIgnoreCase).OrderBy(group => group.Key, StringComparer.OrdinalIgnoreCase)
                .Select(group => new RenameSheetGroup(group.Key, group.Select(row => row.Book).ToArray())).ToArray();
        }

        internal static RenameSheetPlan[] Build(IEnumerable<RenameSheetSnapshot> books, IDictionary<string, string> draft)
        {
            var result = new List<RenameSheetPlan>();
            foreach (var book in books)
            {
                var changes = new Dictionary<string, RenameSheetChange>(StringComparer.OrdinalIgnoreCase);
                foreach (string original in book.Worksheets)
                {
                    string next;
                    if (!draft.TryGetValue(original, out next) || string.IsNullOrWhiteSpace(next) || next == original) continue;
                    ValidateName(original, next);
                    changes.Add(original, new RenameSheetChange(original, next));
                }
                if (changes.Count == 0) continue;
                if (!string.IsNullOrEmpty(book.Blocked))
                    throw new InvalidOperationException(book.Source.FullName + "：" + book.Blocked);
                var finalNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (string original in book.AllTabs)
                {
                    RenameSheetChange change;
                    string next = changes.TryGetValue(original, out change) ? change.NewName : original;
                    if (!finalNames.Add(next))
                        throw new InvalidOperationException(book.Source.FullName + " 中会出现重复的表名「" + next + "」。");
                }
                result.Add(new RenameSheetPlan(book, book.Worksheets.Where(changes.ContainsKey).Select(name => changes[name]).ToArray()));
            }
            return result.ToArray();
        }

        private static void ValidateName(string original, string next)
        {
            if (next.Length > 31 || next.IndexOfAny(new[] { '/', '\\', '?', '*', ':', '[', ']' }) >= 0 ||
                next[0] == '\'' || next[next.Length - 1] == '\'' || next.Any(char.IsControl) ||
                WorkbookToolSources.SameText(next, "History"))
                throw new InvalidOperationException("「" + original + "」的新表名无效。请使用 31 个字符以内的有效工作表名称。");
        }
    }
}
