using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;

namespace Excel_Iterate
{
    internal sealed class RenameSheetsHost
    {
        private readonly WorkbookToolSources sources;
        private readonly string recoveryDirectory;

        internal RenameSheetsHost(WorkbookToolSources sources, string recoveryDirectory)
        { this.sources = sources; this.recoveryDirectory = recoveryDirectory; }

        internal RenameSheetSnapshot Scan(WorkbookToolBook source)
        {
            string digest = Digest(source.FilePath);
            var snapshot = sources.Use(source, true, value =>
            {
                dynamic book = value;
                string blocked = null;
                if ((bool)book.ProtectStructure) blocked = "工作簿结构受到保护。";
                else if (source.OpenIdentity != null && (bool)book.ReadOnly) blocked = "工作簿为只读。";
                else if (source.HasSavedLocation && source.FilePath == null) blocked = "工作簿需要一个可写的本地或网络文件路径。";
                else if (source.FilePath != null && (File.GetAttributes(source.FilePath) & FileAttributes.ReadOnly) != 0)
                    blocked = "工作簿文件为只读。";
                bool macroWorkbook = false;
                if (!source.HasSavedLocation)
                {
                    macroWorkbook = (int)book.FileFormat == 52;
                    try { macroWorkbook |= (bool)book.HasVBProject; }
                    catch (Exception error) { if (!ComFormulaHost.Missing(error)) throw; }
                }
                return new RenameSheetSnapshot(source, WorkbookToolSources.Names(value, true),
                    WorkbookToolSources.Names(value, false), digest, blocked, macroWorkbook);
            });
            CheckFile(snapshot);
            return snapshot;
        }

        internal void Preflight(RenameSheetPlan plan)
        {
            sources.Use(plan.Snapshot.Source, false, workbook =>
            {
                CheckTarget(plan, workbook);
                return true;
            });
        }

        private static void CheckTarget(RenameSheetPlan plan, object workbook)
        {
            var snapshot = plan.Snapshot;
            dynamic book = workbook;
            if ((bool)book.ReadOnly || (bool)book.ProtectStructure)
                throw new InvalidOperationException("工作簿只读、被占用或结构受保护。");
            if (!WorkbookToolSources.Names(workbook, false).SequenceEqual(snapshot.AllTabs, StringComparer.Ordinal) ||
                !WorkbookToolSources.Names(workbook, true).SequenceEqual(snapshot.Worksheets, StringComparer.Ordinal))
                throw new InvalidOperationException("工作表清单已变化，请重新扫描。");
            CheckFile(snapshot);
            if (!snapshot.Source.HasSavedLocation) CheckFirstSavePath(plan.FirstSavePath);
        }

        private static void CheckFile(RenameSheetSnapshot snapshot)
        {
            if (snapshot.Digest != Digest(snapshot.Source.FilePath))
                throw new IOException("工作簿文件已变化，请重新扫描：" + snapshot.Source.FullName);
        }

        internal static void CheckFirstSavePath(string path)
        {
            if (string.IsNullOrEmpty(path) || !Directory.Exists(Path.GetDirectoryName(path)) ||
                File.Exists(path) || Directory.Exists(path))
                throw new IOException("请选择一个可用且尚不存在的保存路径：" + path);
        }

        private static string Digest(string path)
        {
            if (path == null) return null;
            using (var file = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var sha = SHA256.Create())
                return Convert.ToBase64String(sha.ComputeHash(file));
        }

        internal string Apply(RenameSheetPlan plan)
        {
            bool saved = false;
            try
            {
                sources.Use(plan.Snapshot.Source, false, workbook =>
                {
                    ApplyToWorkbook(plan, workbook);
                    saved = true;
                    return true;
                });
                return null;
            }
            catch (Exception error)
            {
                if (!saved) throw;
                UiDiagnostics.Record("rename-sheets-finish", error);
                return error.Message;
            }
        }

        private void ApplyToWorkbook(RenameSheetPlan plan, object workbook)
        {
            CheckTarget(plan, workbook);
            var snapshot = plan.Snapshot;
            string backup = null;
            bool changed = false, saveStarted = false, saved = false;
            dynamic book = workbook;
            using (var refs = new ComBag())
            {
                dynamic worksheets = refs.Own((object)book.Worksheets);
                object[] sheets = plan.Changes.Select(change => refs.Own((object)worksheets.Item(change.OldName))).ToArray();
                string[] originals = plan.Changes.Select(change => change.OldName).ToArray();
                string[] names = plan.Changes.Select(change => change.NewName).ToArray();
                try
                {
                    if (snapshot.Source.FilePath != null)
                    {
                        Directory.CreateDirectory(recoveryDirectory);
                        backup = Path.Combine(recoveryDirectory, "workbook-" + Guid.NewGuid().ToString("N") + Path.GetExtension(snapshot.Source.FilePath));
                        File.Copy(snapshot.Source.FilePath, backup, false);
                        if (Digest(backup) != snapshot.Digest)
                            throw new IOException("文件在备份期间已变化，请重新扫描。");
                    }
                    changed = true;
                    SetNames(workbook, sheets, names);
                    CheckFile(snapshot);
                    string path = snapshot.Source.FilePath ?? plan.FirstSavePath;
                    if (!snapshot.Source.HasSavedLocation)
                    {
                        CheckFirstSavePath(path);
                        saveStarted = true;
                        book.SaveAs(path, plan.FirstSaveFormat);
                    }
                    else
                    {
                        saveStarted = true;
                        book.Save();
                    }
                    VerifyNames(sheets, names);
                    if (!(bool)book.Saved || !WorkbookToolSources.SameText(Convert.ToString(book.FullName), path) ||
                        !File.Exists(path) || new FileInfo(path).Length == 0)
                        throw new IOException("宿主未能确认工作簿已保存。");
                    saved = true;
                }
                catch (Exception error)
                {
                    string detail = error.Message;
                    bool restored = !changed;
                    if (changed)
                    {
                        try { SetNames(workbook, sheets, originals); restored = true; }
                        catch (Exception restoreError)
                        { detail += "；工作表名恢复失败：" + restoreError.Message; UiDiagnostics.Record("rename-sheets-restore", restoreError); }
                    }
                    if (saveStarted && snapshot.Source.FilePath != null)
                    {
                        try { CheckFile(snapshot); saveStarted = false; }
                        catch (Exception) { detail += "；请核对磁盘文件与备份。"; }
                    }
                    if (backup != null && File.Exists(backup) && (saveStarted || !restored))
                        detail += " 原文件备份：" + backup;
                    if (backup != null && restored && !saveStarted) DeleteBackup(backup);
                    throw new IOException(detail, error);
                }
                finally { if (saved && backup != null) DeleteBackup(backup); }
            }
        }

        private static void SetNames(object workbook, object[] sheets, string[] names)
        {
            var occupied = new HashSet<string>(WorkbookToolSources.Names(workbook, false), StringComparer.OrdinalIgnoreCase);
            occupied.UnionWith(names);
            for (int i = 0; i < sheets.Length; i++)
            {
                dynamic sheet = sheets[i];
                if ((string)sheet.Name == names[i]) continue;
                string temporary;
                do { temporary = "_EI_" + Guid.NewGuid().ToString("N").Substring(0, 20); }
                while (!occupied.Add(temporary));
                sheet.Name = temporary;
            }
            for (int i = 0; i < sheets.Length; i++)
            {
                dynamic sheet = sheets[i];
                if ((string)sheet.Name != names[i]) sheet.Name = names[i];
            }
            VerifyNames(sheets, names);
        }

        private static void VerifyNames(object[] sheets, string[] names)
        {
            for (int i = 0; i < sheets.Length; i++)
                if ((string)((dynamic)sheets[i]).Name != names[i])
                    throw new IOException("宿主返回的工作表名称与预览不一致：" + names[i]);
        }

        private static void DeleteBackup(string path)
        {
            try { File.Delete(path); }
            catch (Exception error) { UiDiagnostics.Record("rename-sheets-backup-cleanup", error); }
        }
    }
}
