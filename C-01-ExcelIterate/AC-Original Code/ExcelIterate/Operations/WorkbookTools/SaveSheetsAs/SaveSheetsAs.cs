using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Excel_Iterate
{
    internal static class SaveSheetsAs
    {
        internal static string[] Matching(IEnumerable<string> names, string input)
        {
            string field = (input ?? "").Trim();
            return field.Length == 0 ? new string[0] :
                names.Where(name => name.IndexOf(field, StringComparison.OrdinalIgnoreCase) >= 0).ToArray();
        }

        internal static int Copy(WorkbookToolSources sources, WorkbookToolBook source, string[] snapshot, IEnumerable<string> requested)
        {
            var picked = new HashSet<string>(requested, StringComparer.OrdinalIgnoreCase);
            if (picked.Count == 0) throw new InvalidOperationException("请至少选择一张工作表。");
            object result = null;
            using (var outputRefs = new ComBag())
            {
                try
                {
                    int count = sources.Use(source, true, delegate(object original)
                    {
                        string[] current = WorkbookToolSources.Names(original, true);
                        if (!snapshot.SequenceEqual(current, StringComparer.Ordinal))
                            throw new InvalidOperationException("源工作表已变化，请刷新列表后重新选择。");
                        string[] selected = current.Where(picked.Contains).ToArray();
                        if (selected.Length != picked.Count)
                            throw new InvalidOperationException("部分工作表已不可用，请刷新列表。");
                        using (var refs = new ComBag())
                        {
                            dynamic host = sources.Application;
                            dynamic books = refs.Own((object)host.Workbooks);
                            dynamic worksheets = refs.Own((object)((dynamic)original).Worksheets);
                            result = outputRefs.Own((object)books.Add(-4167)); // xlWBATWorksheet
                            dynamic target = result;
                            dynamic sheets = refs.Own((object)target.Sheets);
                            dynamic placeholder = refs.Own((object)sheets.Item(1));
                            string temporaryName;
                            do { temporaryName = "_EI_" + Guid.NewGuid().ToString("N").Substring(0, 20); }
                            while (picked.Contains(temporaryName));
                            placeholder.Name = temporaryName;

                            // One native copy keeps references between selected sheets internal.
                            dynamic group = selected.Length == 1
                                ? refs.Own((object)worksheets.Item(selected[0]))
                                : refs.Own((object)worksheets.Item((object)selected.Cast<object>().ToArray()));
                            group.Copy(placeholder, Type.Missing);
                            if (!WorkbookToolSources.Names(result, false).SequenceEqual(selected.Concat(new[] { temporaryName }), StringComparer.Ordinal))
                                throw new IOException("新工作簿的工作表与选择结果不一致。");

                            bool visible = false;
                            for (int i = 1; i <= selected.Length; i++)
                            {
                                using (var item = new ComBag())
                                {
                                    dynamic sheet = item.Own((object)sheets.Item(i));
                                    visible |= Convert.ToInt32(sheet.Visible) == -1;
                                }
                            }
                            if (!visible)
                            {
                                dynamic first = refs.Own((object)sheets.Item(1));
                                first.Visible = -1; // A workbook needs at least one visible sheet.
                            }
                            bool alerts = (bool)host.DisplayAlerts;
                            try { host.DisplayAlerts = false; placeholder.Delete(); }
                            finally { host.DisplayAlerts = alerts; }
                        }
                        if (!WorkbookToolSources.Names(result, false).SequenceEqual(selected, StringComparer.Ordinal))
                            throw new IOException("无法核对新工作簿的全部工作表。");
                        return selected.Length;
                    });
                    ((dynamic)result).Activate();
                    return count;
                }
                catch
                {
                    if (result != null)
                        try { ((dynamic)result).Close(false); }
                        catch (Exception error) { UiDiagnostics.Record("save-sheets-cleanup", error); }
                    throw;
                }
            }
        }
    }
}
