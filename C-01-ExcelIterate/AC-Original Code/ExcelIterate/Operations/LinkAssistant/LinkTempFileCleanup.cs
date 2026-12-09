using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace Excel_Iterate
{
    internal enum LinkCleanupOutcome { Full, KeepRecoveryCopies }

    // Recycles link-assistant temporary files. The replacement transaction is
    // unchanged: a partial failure still rolls the whole batch back. Only the
    // cleanup rule changed. A batch that ended cleanly (Completed, or Undone
    // after a successful automatic rollback) loses every managed temp file in
    // scope, including historic residue from other reports. Only an automatic
    // rollback that failed (UndoFailed) keeps one generation of recovery
    // evidence, and a new replacement always retires the previous generation.
    // Historic batch state, timestamps and checkpoints no longer protect
    // anything; files are retained only when they belong to the newest
    // generation's evidence or the file system refuses the recycle operation.
    internal sealed class LinkTempFileCleanup
    {
        // Offline probe seams. Production always keeps both defaults.
        internal static bool Enabled = true;
        internal static Action<string> RecycleFile = RecycleFiles.Send;
        internal static Func<string, string> PickFolder = delegate(string description)
        { return HostDialogService.Folder(null, description, true); };
        internal static void ResetSeams()
        {
            Enabled = true;
            RecycleFile = RecycleFiles.Send;
            PickFolder = delegate(string description) { return HostDialogService.Folder(null, description, true); };
        }

        private static readonly Regex JournalPattern = new Regex(@"^\.EI_LinkBatch_([a-f0-9]{24})\.xml$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex ArchivePattern = new Regex(@"^\.EI_LinkBatch_([a-f0-9]{32})\.xml$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex LogPattern = new Regex(@"^\.EI_LinkBatch_([a-f0-9]{8,32})\.log$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex TmpPattern = new Regex(@"^\.EI_LinkBatch_([a-f0-9]{8,32})\.xml\.tmp$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex BackupPattern = new Regex(@"^\.EI_LinkBackup_([a-f0-9]{8,32})_[a-f0-9]{6,32}\.xlsx$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex StagePattern = new Regex(@"^\.EI_LinkStage_([a-f0-9]+)\.xlsx$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal static bool IsBackupForBatch(string fileName, string batchId)
        {
            if (string.IsNullOrEmpty(fileName) || string.IsNullOrEmpty(batchId)) return false;
            Match match = BackupPattern.Match(fileName);
            if (!match.Success) return false;
            string token = match.Groups[1].Value;
            return string.Equals(token, batchId, StringComparison.OrdinalIgnoreCase) ||
                (token.Length == 8 && batchId.StartsWith(token, StringComparison.OrdinalIgnoreCase));
        }

        internal static bool IsLogForBatch(string fileName, string batchId)
        {
            if (string.IsNullOrEmpty(fileName) || string.IsNullOrEmpty(batchId)) return false;
            Match match = LogPattern.Match(fileName);
            if (!match.Success) return false;
            string token = match.Groups[1].Value;
            return string.Equals(token, batchId, StringComparison.OrdinalIgnoreCase) ||
                (token.Length == 8 && batchId.StartsWith(token, StringComparison.OrdinalIgnoreCase));
        }

        internal static string BackupPath(string directory, string batchId)
        {
            string fullDir = Path.GetFullPath(directory);
            // Standard: .EI_LinkBackup_<32>_<8>.xlsx (61 chars, preserves Batch.Id prefix).
            // Compact for deep dirs (>190 chars): .EI_LinkBackup_<8>_<6>.xlsx (35 chars).
            bool compact = fullDir.Length + 1 + 61 > 252;
            string tag = compact && !string.IsNullOrEmpty(batchId) && batchId.Length > 8 ? batchId.Substring(0, 8) : (batchId ?? "");
            int suffixLen = compact ? 6 : 8;
            for (int attempt = 0; attempt < 16; attempt++)
            {
                string candidate = Path.Combine(fullDir, ".EI_LinkBackup_" + tag + "_" + Guid.NewGuid().ToString("N").Substring(0, suffixLen) + ".xlsx");
                if (!File.Exists(candidate)) return candidate;
            }
            throw new IOException("无法生成唯一的临时保护副本路径：" + fullDir);
        }

        internal static string StagePath(string directory)
        {
            string fullDir = Path.GetFullPath(directory);
            int suffixLen = fullDir.Length + 1 + 27 > 252 ? 6 : 8;
            for (int attempt = 0; attempt < 16; attempt++)
            {
                string candidate = Path.Combine(fullDir, ".EI_LinkStage_" + Guid.NewGuid().ToString("N").Substring(0, suffixLen) + ".xlsx");
                if (!File.Exists(candidate)) return candidate;
            }
            throw new IOException("无法生成唯一的暂存工作簿路径：" + fullDir);
        }

        internal sealed class Item
        {
            internal string Path, Name, Kind, BatchId;
            internal DateTime LastWriteUtc;
        }
        internal sealed class Report
        {
            internal readonly List<Item> Recycled = new List<Item>();
            internal readonly List<Item> Kept = new List<Item>();
            internal readonly List<Item> Recovery = new List<Item>();
        }

        internal static bool IsManaged(string path)
        {
            string name = Path.GetFileName(path);
            if (!(name.StartsWith(".EI_LinkBatch_", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith(".EI_LinkBackup_", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith(".EI_LinkStage_", StringComparison.OrdinalIgnoreCase))) return false;
            return OperationBatch.ManagedFile(path);
        }

        private static Item Classify(string path)
        {
            string name = Path.GetFileName(path);
            Item item = new Item { Path = path, Name = name };
            Match match;
            if ((match = TmpPattern.Match(name)).Success) { item.Kind = "Tmp"; item.BatchId = match.Groups[1].Value; }
            else if ((match = LogPattern.Match(name)).Success) { item.Kind = "Log"; item.BatchId = match.Groups[1].Value; }
            else if (JournalPattern.Match(name).Success) item.Kind = "Journal";
            else if ((match = ArchivePattern.Match(name)).Success) { item.Kind = "Archive"; item.BatchId = match.Groups[1].Value; }
            else if ((match = BackupPattern.Match(name)).Success) { item.Kind = "Backup"; item.BatchId = match.Groups[1].Value; }
            else if ((match = StagePattern.Match(name)).Success) { item.Kind = "Stage"; item.BatchId = match.Groups[1].Value; }
            else return null;
            try { item.LastWriteUtc = File.GetLastWriteTimeUtc(path); }
            catch { item.LastWriteUtc = DateTime.UtcNow; }
            return item;
        }

        private static int Rank(Item item)
        {
            switch (item.Kind)
            {
                case "Tmp": return 0;
                case "Log": return 1;
                case "Archive": return 2;
                case "Stage": return 3;
                case "Backup": return 4;
                default: return 5; // Journal last, so a failed cleanup stays discoverable
            }
        }

        internal static Report Run(
            IEnumerable<string> directories,
            Func<string, bool> keepEvidence,
            Func<string, bool> isCurrentBatchFile,
            Action<string> recycle,
            Action<string, string> record)
        {
            Report report = new Report();
            if (record == null) record = delegate(string kind, string message) { };
            if (recycle == null) recycle = RecycleFiles.Send;
            List<Item> items = new List<Item>();
            HashSet<string> seenDirectories = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (directories == null) directories = new string[0];
            foreach (string directory in directories)
            {
                if (string.IsNullOrEmpty(directory)) continue;
                string full;
                try { full = Path.GetFullPath(directory); } catch { continue; }
                if (!seenDirectories.Add(full) || !Directory.Exists(full)) continue;
                string[] files;
                try { files = Directory.GetFiles(full, "*", SearchOption.TopDirectoryOnly); }
                catch (Exception ex) { record("临时文件扫描失败", full + "；" + ex.Message); continue; }
                foreach (string file in files)
                {
                    if (!IsManaged(file)) continue;
                    Item item = Classify(file);
                    if (item != null) items.Add(item);
                }
            }

            foreach (Item item in items.OrderBy(Rank))
            {
                if (keepEvidence != null && keepEvidence(item.Path))
                { report.Recovery.Add(item); record("恢复副本已保留", item.Name); continue; }
                // Startup purge only: the new batch's own Active files are not
                // counted at all. End-of-batch cleanup passes null here.
                if (isCurrentBatchFile != null && isCurrentBatchFile(item.Path)) continue;
                if (!File.Exists(item.Path)) { record("已清理临时文件", item.Name + "（已不存在，跳过）"); continue; }
                try
                {
                    if ((File.GetAttributes(item.Path) & FileAttributes.ReparsePoint) != 0)
                    { report.Kept.Add(item); record("临时文件未清理", item.Name + "；原因：重解析点，避免跟随链接误删；已保留"); continue; }
                }
                catch (Exception ex)
                { report.Kept.Add(item); record("临时文件未清理", item.Name + "；原因：属性读取失败：" + ex.Message + "；已保留"); continue; }
                try
                {
                    recycle(item.Path);
                    report.Recycled.Add(item);
                    record("已清理临时文件", item.Name + "（已送入回收站）");
                }
                catch (Exception ex)
                {
                    report.Kept.Add(item);
                    record("临时文件未清理", item.Name + "；原因：" + ex.Message + "；已保留");
                }
            }
            record("临时文件清理完成", "共 " + items.Count + " 个，已送入回收站 " + report.Recycled.Count +
                " 个，回收失败保留 " + report.Kept.Count + " 个，恢复副本保留 " + report.Recovery.Count + " 个");
            return report;
        }
    }

    internal sealed partial class LinkAssistantSession
    {
        // The cleanup result is written to the log card only. It must never
        // persist after this point: SaveSummary has already written the journal.
        internal void CleanupTemporaryFiles(LinkCleanupOutcome outcome, LinkOperationLog log)
        {
            if (!LinkTempFileCleanup.Enabled) return;
            // No diagnostic may recreate the .EI_LinkBatch_<Id>.log after it
            // has been recycled. Scan() resets this flag in its finally block,
            // so the suppression deliberately lasts until the next batch.
            deferDiagnostics = true;
            try
            {
                Func<string, bool> keep = outcome == LinkCleanupOutcome.KeepRecoveryCopies
                    ? (Func<string, bool>)KeepRecoveryCopy : null;
                LinkTempFileCleanup.Run(BuildCleanupDirectories(), keep, null,
                    LinkTempFileCleanup.RecycleFile, log.Record);
            }
            catch (Exception ex)
            {
                log.Record("临时文件清理未完成", ex.Message + "；已保留原有文件。");
            }
        }

        // Exactly one generation survives: the failed batch's own pre-replace
        // .xlsx copies, its log/journal and any still-pending checkpoint
        // backups. Checkpoint backup names do not contain Batch.Id, so they
        // must be matched by path or the only usable recovery copy would be
        // recycled while claiming to keep recovery evidence.
        private bool KeepRecoveryCopy(string path)
        {
            if (Batch == null) return false;
            string name = Path.GetFileName(path);
            try
            {
                if (string.Equals(name, Path.GetFileName(Batch.Journal), StringComparison.OrdinalIgnoreCase)) return true;
                if (string.Equals(name, Path.GetFileName(LinkBatch.JournalPath(ReportBookPath, true)), StringComparison.OrdinalIgnoreCase)) return true;
            }
            catch { }
            if (MatchesCheckpointBackup(path)) return true;
            if (LinkTempFileCleanup.IsBackupForBatch(name, Batch.Id) || LinkTempFileCleanup.IsLogForBatch(name, Batch.Id)) return true;
            return !string.IsNullOrEmpty(Batch.Id) && name.IndexOf(Batch.Id, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private bool MatchesCheckpointBackup(string path)
        {
            if (Batch == null || Batch.Checkpoints == null) return false;
            foreach (LinkWorkbookCheckpoint checkpoint in Batch.Checkpoints)
            {
                if (checkpoint == null || string.IsNullOrEmpty(checkpoint.Backup)) continue;
                string full;
                try { full = Path.GetFullPath(checkpoint.Backup); } catch { continue; }
                if (string.Equals(path, full, StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }

        // Called right after a new batch is persisted. A new replacement always
        // retires the previous generation: at most one generation of recovery
        // evidence may exist and it must belong to the newest batch. Batch
        // state, age, checkpoints and parse failures are no longer protection
        // rules, so even an unresolved UndoFailed archive from the previous run
        // is recycled here. The new batch's own Active files are excluded.
        internal void PurgePreviousGeneration()
        {
            if (!LinkTempFileCleanup.Enabled || Batch == null) return;
            List<string> directories = BuildCleanupDirectories();
            int retired = 0;
            foreach (string directory in directories)
            {
                string[] backups;
                try { backups = Directory.GetFiles(directory, ".EI_LinkBackup_*.xlsx", SearchOption.TopDirectoryOnly); }
                catch { continue; }
                retired += backups.Count(p => !IsCurrentBatchFile(p));
            }
            LinkTempFileCleanup.Run(directories, null, IsCurrentBatchFile,
                LinkTempFileCleanup.RecycleFile, Operations.Record);
            if (retired > 0)
                Operations.Record("上一代备份已清理", "已将 " + retired + " 个上一代整簿副本送入回收站，可从回收站恢复；如需长期保留，请在本次回退失败时另存备份。");
        }

        private sealed class PreReplaceSnapshot
        {
            internal string Path, Hash;
        }
        private readonly Dictionary<string, PreReplaceSnapshot> preReplaceSnapshots =
            new Dictionary<string, PreReplaceSnapshot>(StringComparer.OrdinalIgnoreCase);

        // A full pre-replacement copy for every owner, so even a plain host
        // replacement (which has no checkpoint backup) can export a recoverable
        // .xlsx when automatic rollback fails. Owners that already have a live
        // checkpoint backup reuse it instead of copying the workbook twice, and
        // subsequent checkpoints reuse this verified copy directly.
        internal void CreatePreReplaceSnapshots()
        {
            preReplaceSnapshots.Clear();
            if (!LinkTempFileCleanup.Enabled || Batch == null || Batch.Changes == null) return;
            foreach (string owner in Batch.Changes.Select(c => c.Owner).Distinct(StringComparer.OrdinalIgnoreCase))
            {
                try
                {
                    if (!File.Exists(owner)) continue;
                    if (Batch.Checkpoints != null && Batch.Checkpoints.Any(c =>
                        string.Equals(c.Owner, owner, StringComparison.OrdinalIgnoreCase) && File.Exists(c.Backup))) continue;
                    string fullOwner = Path.GetFullPath(owner);
                    string directory = Path.GetDirectoryName(fullOwner);
                    string snapshot = LinkTempFileCleanup.BackupPath(directory, Batch.Id);
                    string hash = XlsxLinkPackage.CopyWithHash(fullOwner, snapshot);
                    preReplaceSnapshots[fullOwner] = new PreReplaceSnapshot { Path = snapshot, Hash = hash };
                }
                catch (Exception ex) { Operations.Trace("执行前快照未生成", owner + "；" + ex.Message); }
            }
        }

        // Only called when automatic rollback failed. Copies the current
        // generation's pre-replacement .xlsx files into a user-chosen folder.
        // Those copies are user assets: never tracked, never recycled.
        internal string ExportRecoveryCopy()
        {
            if (!LinkTempFileCleanup.Enabled || Batch == null) return null;
            List<string> copies = new List<string>();
            foreach (string directory in BuildCleanupDirectories())
            {
                try
                {
                    copies.AddRange(Directory.GetFiles(directory, ".EI_LinkBackup_*.xlsx", SearchOption.TopDirectoryOnly)
                        .Where(p => LinkTempFileCleanup.IsBackupForBatch(Path.GetFileName(p), Batch.Id)));
                }
                catch { }
            }
            if (Batch.Checkpoints != null)
                foreach (LinkWorkbookCheckpoint checkpoint in Batch.Checkpoints)
                {
                    if (checkpoint == null || string.IsNullOrEmpty(checkpoint.Backup) || !File.Exists(checkpoint.Backup)) continue;
                    string full;
                    try { full = Path.GetFullPath(checkpoint.Backup); } catch { continue; }
                    if (!copies.Any(p => string.Equals(p, full, StringComparison.OrdinalIgnoreCase))) copies.Add(full);
                }
            if (copies.Count == 0)
            {
                Operations.Record("无整簿备份可另存", "本批未生成执行前整簿副本；恢复依据保留在操作日志与批次记录中。");
                return null;
            }
            string folder;
            try { folder = LinkTempFileCleanup.PickFolder("选择保存替换前备份的文件夹"); }
            catch (Exception ex) { Operations.Record("备份保存位置未选择", Reason(ex)); return null; }
            if (string.IsNullOrEmpty(folder))
            {
                Operations.Record("未指定备份保存位置", "执行前整簿 xlsx 副本与本批日志保留在原目录，请查看操作日志。");
                return null;
            }
            int index = 0;
            foreach (string copy in copies)
            {
                string target = Path.Combine(folder, "替换前备份_" + Batch.Id.Substring(0, 8) + "_" + (++index).ToString("00") + ".xlsx");
                try { File.Copy(copy, target, false); Operations.Record("恢复副本已保存", target); }
                catch (Exception ex) { Operations.Record("恢复副本保存失败", copy + "；" + Reason(ex)); }
            }
            return folder;
        }

        private List<string> BuildCleanupDirectories()
        {
            List<string> candidates = new List<string>();
            if (Batch != null && Batch.LogDirectories != null) candidates.AddRange(Batch.LogDirectories);
            // Protection copies live next to their owner workbooks, which need
            // not be in a diagnostic directory.
            if (Batch != null && Batch.Owners != null)
                foreach (string owner in Batch.Owners)
                {
                    try { candidates.Add(Path.GetDirectoryName(Path.GetFullPath(owner))); }
                    catch { }
                }
            if (!string.IsNullOrEmpty(ReportBookPath)) candidates.Add(Path.GetDirectoryName(ReportBookPath));
            List<string> result = new List<string>();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string directory in candidates)
            {
                if (string.IsNullOrEmpty(directory)) continue;
                try
                {
                    string full = Path.GetFullPath(directory);
                    if (seen.Add(full) && Directory.Exists(full)) result.Add(full);
                }
                catch { }
            }
            return result;
        }

        private bool IsCurrentBatchFile(string path)
        {
            if (Batch == null) return false;
            string name = Path.GetFileName(path);
            try
            {
                if (string.Equals(name, Path.GetFileName(Batch.Journal), StringComparison.OrdinalIgnoreCase)) return true;
                if (string.Equals(name, Path.GetFileName(LinkBatch.JournalPath(ReportBookPath, true)), StringComparison.OrdinalIgnoreCase)) return true;
            }
            catch { }
            if (MatchesCheckpointBackup(path)) return true;
            if (LinkTempFileCleanup.IsBackupForBatch(name, Batch.Id) || LinkTempFileCleanup.IsLogForBatch(name, Batch.Id)) return true;
            return !string.IsNullOrEmpty(Batch.Id) && name.IndexOf(Batch.Id, StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }
}
