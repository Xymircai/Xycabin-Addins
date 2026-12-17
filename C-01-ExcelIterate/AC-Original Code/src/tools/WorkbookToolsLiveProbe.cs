using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using Excel_Iterate;

internal static class WorkbookToolsLiveProbe
{
    private static int checks;

    private sealed class OwnedBook
    {
        internal readonly object Value;
        private bool closed;
        internal OwnedBook(ProbeSession session, object value) { Value = session.Own(value, Close); }
        internal void Close()
        {
            if (closed) return;
            ((dynamic)Value).Close(false);
            closed = true;
        }
    }

    private static void Check(bool condition, string label)
    {
        if (!condition) throw new InvalidOperationException(label);
        checks++;
        Console.WriteLine("PASS " + label);
    }

    private static string FileDigest(string path)
    {
        using (var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        using (var hash = SHA256.Create()) return Convert.ToBase64String(hash.ComputeHash(stream));
    }

    private static OwnedBook Create(ProbeSession session, dynamic books, string path, params string[] names)
    {
        var owned = new OwnedBook(session, (object)books.Add(-4167));
        dynamic book = owned.Value;
        using (var refs = session.References())
        {
            dynamic worksheets = refs.Take((object)book.Worksheets);
            dynamic sheet = refs.Take((object)worksheets.Item(1));
            sheet.Name = names[0];
            foreach (string name in names.Skip(1))
            {
                sheet = refs.Take((object)worksheets.Add(Type.Missing, sheet));
                sheet.Name = name;
            }
        }
        if (path != null) book.SaveAs(path, 51);
        return owned;
    }

    private static void VerifyNames(object book, params string[] expected)
    { Check(WorkbookToolSources.Names(book, false).SequenceEqual(expected), "sheet order " + string.Join(", ", expected)); }

    private static void VerifySaved(ProbeSession session, dynamic books, string path, params string[] expected)
    {
        var reopened = new OwnedBook(session, (object)books.Open(path, 0, true));
        VerifyNames(reopened.Value, expected);
        reopened.Close();
    }

    private static void VerifyCopy(ProbeSession session, object application, WorkbookToolSources sources,
        WorkbookToolBook source, string[] sourceNames, string[] selection, params string[] expected)
    {
        int count = SaveSheetsAs.Copy(sources, source, sourceNames, selection);
        dynamic app = application;
        var result = new OwnedBook(session, (object)app.ActiveWorkbook);
        VerifyNames(result.Value, expected);
        Check(count == expected.Length && string.IsNullOrEmpty((string)((dynamic)result.Value).Path), "copy opens a new unsaved workbook");
        if (expected.Length > 1)
        {
            using (var refs = session.References())
            {
                dynamic sheets = refs.Take((object)((dynamic)result.Value).Worksheets);
                dynamic first = refs.Take((object)sheets.Item("A1"));
                dynamic second = refs.Take((object)sheets.Item("A2"));
                dynamic value = refs.Take((object)first.Range["A1"]);
                dynamic formula = refs.Take((object)second.Range["A1"]);
                Check(Convert.ToDouble(value.Value2) == 7 && (string)value.NumberFormat == "0.00",
                    "selected sheet values and formatting persist");
                Check(Convert.ToDouble(formula.Value2) == 8 && !((string)formula.Formula).Contains("["),
                    "selected sheets still reference each other in the result");
            }
        }
        result.Close();
    }

    private static void Run(ProbeSession session, object application, object workbookCollection)
    {
        dynamic app = application;
        dynamic books = workbookCollection;
        string firstPath = session.Output("source.xlsx"), secondPath = session.Output("other.xlsx");
        string thirdPath = session.Output("third.xlsx");
        string[] names = { "A1", "A2", "A3", "B", "C", "D" };
        var source = Create(session, workbookCollection, firstPath, names);
        var other = Create(session, workbookCollection, secondPath, "A1", "A2", "D", "独有");
        other.Close();
        var third = Create(session, workbookCollection, thirdPath, "A1", "A2", "B");
        third.Close();
        dynamic original = source.Value;
        using (var refs = session.References())
        {
            dynamic sheets = refs.Take((object)original.Worksheets);
            dynamic first = refs.Take((object)sheets.Item("A1"));
            dynamic second = refs.Take((object)sheets.Item("A2"));
            dynamic hidden = refs.Take((object)sheets.Item("D"));
            dynamic value = refs.Take((object)first.Range["A1"]);
            dynamic formula = refs.Take((object)second.Range["A1"]);
            value.Value2 = 7;
            value.NumberFormat = "0.00";
            formula.Formula = "='A1'!A1+1";
            hidden.Visible = 0;
            original.Save();
            value.Value2 = 7; // Keep the saved source and the live source separately verifiable.
            bool wasSaved = (bool)original.Saved;
            string before = FileDigest(firstPath);
            original.Activate();
            using (var sources = new WorkbookToolSources(application))
            {
                VerifyCopy(session, application, sources, sources.Current, names, new[] { "A2", "A1" }, "A1", "A2");
                VerifyCopy(session, application, sources, sources.Current, names, SaveSheetsAs.Matching(names, "A"), "A1", "A2", "A3");
                VerifyCopy(session, application, sources, sources.Current, names, new[] { "D" }, "D");
                Check((int)hidden.Visible == 0 && (bool)original.Saved == wasSaved && FileDigest(firstPath) == before,
                    "copy preserves source visibility, save state and bytes");
                VerifyNames(source.Value, names);

                string otherBefore = FileDigest(secondPath);
                SaveSheetsAs.Copy(sources, sources.FromFile(secondPath), new[] { "A1", "A2", "D", "独有" }, new[] { "独有" });
                var fromFile = new OwnedBook(session, (object)app.ActiveWorkbook);
                VerifyNames(fromFile.Value, "独有");
                fromFile.Close();
                Check((int)books.Count == 1 && FileDigest(secondPath) == otherBefore, "file source is opened read-only and released");

                var host = new RenameSheetsHost(sources, session.DirectoryPath);
                var snapshots = new[] { host.Scan(sources.Current), host.Scan(sources.FromFile(secondPath)), host.Scan(sources.FromFile(thirdPath)) };
                var grouped = RenameSheetPlan.Groups(snapshots).ToDictionary(group => group.OldName);
                Check(grouped["A1"].Books.Length == 3 && grouped["B"].Books.Length == 2 && grouped["独有"].Books.Length == 1,
                    "read-only scan reports common, partial and unique sheet names");
                var plan = RenameSheetPlan.Build(snapshots, new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                {
                    { "A1", "A2" }, { "A2", "A1" }, { "A3", "" }, { "D", "d" }, { "独有", "独有结果" }
                });
                foreach (var entry in plan) host.Preflight(entry);
                value.Value2 = 12; // Existing source edits are included in the automatic save.
                foreach (var entry in plan) Check(host.Apply(entry) == null, "automatically saved " + entry.Snapshot.Source.Name);
                Check((int)books.Count == 1 && (bool)original.Saved, "open target remains open and file targets are closed");
                Check((string)formula.Formula == "='A2'!A1+1" || (string)formula.Formula == "=A2!A1+1",
                    "rename keeps formula bound to the original sheet through a swap");
                Check(Convert.ToDouble(formula.Value2) == 13, "saved edits and renamed references recalculate correctly");
            }
        }
        source.Close();
        VerifySaved(session, workbookCollection, firstPath, "A2", "A1", "A3", "B", "C", "d");
        VerifySaved(session, workbookCollection, secondPath, "A2", "A1", "d", "独有结果");
        VerifySaved(session, workbookCollection, thirdPath, "A2", "A1", "B");
        var unsaved = Create(session, workbookCollection, null, "待命名");
        string firstSave = session.Output("first-save.xlsx");
        using (var sources = new WorkbookToolSources(application))
        {
            var host = new RenameSheetsHost(sources, session.DirectoryPath);
            var job = RenameSheetPlan.Build(new[] { host.Scan(sources.Current) },
                new Dictionary<string, string> { { "待命名", "已命名" } }).Single();
            job.FirstSavePath = firstSave;
            job.FirstSaveFormat = 51;
            host.Preflight(job);
            Check(host.Apply(job) == null && (bool)((dynamic)unsaved.Value).Saved, "new workbook is saved automatically at the chosen path");
        }
        unsaved.Close();
        VerifySaved(session, workbookCollection, firstSave, "已命名");
    }

    [STAThread]
    private static int Main()
    {
        Console.OutputEncoding = new System.Text.UTF8Encoding(false);
        using (var session = new ProbeSession("workbook-tools-live", AppDomain.CurrentDomain.BaseDirectory, Console.WriteLine,
            Marshal.IsComObject, delegate(object value) { Marshal.ReleaseComObject(value); }))
        {
            try
            {
                object application = session.Take(ProbeSession.Connect(new[] { "ket.Application" }, false, id => null,
                    id => { var type = Type.GetTypeFromProgID(id); return type == null ? null : Activator.CreateInstance(type); }, Console.WriteLine));
                if (application == null) return session.Finish(2);
                dynamic app = application;
                object workbookCollection = session.Take((object)app.Workbooks);
                if ((int)((dynamic)workbookCollection).Count != 0)
                {
                    Console.WriteLine("SKIP: isolated empty WPS session unavailable.");
                    return session.Finish(2);
                }
                session.Override(() => (object)app.Visible, value => app.Visible = value, false, "Visible");
                session.Override(() => (object)app.DisplayAlerts, value => app.DisplayAlerts = value, false, "DisplayAlerts");
                session.Override(() => (object)app.ScreenUpdating, value => app.ScreenUpdating = value, false, "ScreenUpdating");
                session.Override(() => (object)app.EnableEvents, value => app.EnableEvents = value, false, "EnableEvents");
                Console.WriteLine("WPS_VERSION=" + Convert.ToString(app.Version));
                Run(session, application, workbookCollection);
                Console.WriteLine("WorkbookToolsLiveProbe: " + checks + " PASS");
                return session.Finish(0);
            }
            catch (Exception error) { session.Fail(error.ToString()); return session.Finish(1); }
        }
    }
}
