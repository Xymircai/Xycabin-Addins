using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Serialization;

namespace Excel_Iterate
{
    // Recycles link-assistant temporary files after a completed batch. Physical
    // deletion is concentrated here: ClearTemporaryProtection only releases
    // checkpoint state, so recovery evidence is never removed twice.
    internal sealed class LinkTempFileCleanup
    {
        // Offline probe seams. Production always keeps both defaults: cleanup
        // is on and every removal goes through the shell recycle bin.
        internal static bool Enabled = true;
        internal static Action<string> RecycleFile = RecycleFiles.Send;
        internal static void ResetSeams()
        {
            Enabled = true;
            RecycleFile = RecycleFiles.Send;
        }

        private static readonly Regex JournalPattern = new Regex(@"^\.EI_LinkBatch_([a-f0-9]{24})\.xml$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex ArchivePattern = new Regex(@"^\.EI_LinkBatch_([a-f0-9]{32})\.xml$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex LogPattern = new Regex(@"^\.EI_LinkBatch_([a-f0-9]{32})\.log$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex TmpPattern = new Regex(@"^\.EI_LinkBatch_([a-f0-9]{24,32})\.xml\.tmp$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex BackupPattern = new Regex(@"^\.EI_LinkBackup_([a-f0-9]{32})_[a-f0-9]{32}\.xlsx$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex StagePattern = new Regex(@"^\.EI_LinkStage_([a-f0-9]+)\.xlsx$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal sealed class Item
        {
            internal string Path, Name, Kind, BatchId, ProtectReason;
            internal LinkBatch Journal;
            internal DateTime LastWriteUtc;
        }
        internal sealed class Report
        {
            internal readonly List<Item> Recycled = new List<Item>();
            internal readonly List<Item> Kept = new List<Item>();
            internal readonly List<Item> Protected = new List<Item>();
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
            else if (StagePattern.IsMatch(name)) item.Kind = "Stage";
            else return null;
            try { item.LastWriteUtc = File.GetLastWriteTimeUtc(path); }
            catch { item.LastWriteUtc = DateTime.UtcNow; }
            return item;
        }

        internal static bool NeedsProtection(LinkBatch batch)
        {
            if (batch == null) return true;
            if (batch.State == "Active" || batch.State == "UndoFailed" || batch.State == "Scanned") return true;
            if (batch.Checkpoints != null && batch.Checkpoints.Count > 0) return true;
            return false;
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
            string currentBatchId,
            Func<string, bool> isCurrentBatchFile,
            Func<string, bool> isProtectedBatchId,
            DateTime sessionStartUtc,
            Action<string> recycle,
            Action<string, string> record)
        {
            Report report = new Report();
            if (record == null) record = delegate(string kind, string message) { };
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

            HashSet<string> protectedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Item item in items)
            {
                if (item.Kind != "Journal" && item.Kind != "Archive") continue;
                LinkBatch batch;
                try { batch = LinkBatch.Inspect(item.Path); }
                catch { batch = null; } // An unreadable record must never abort cleanup.
                item.Journal = batch;
                if (item.BatchId == null && batch != null) item.BatchId = batch.Id;
                if (batch == null)
                {
                    item.ProtectReason = "批次记录无法解析";
                    if (item.BatchId != null) protectedIds.Add(item.BatchId);
                }
                else if (NeedsProtection(batch)) protectedIds.Add(batch.Id);
            }

            foreach (Item item in items)
            {
                if (item.ProtectReason != null) { report.Protected.Add(item); continue; }
                // The session has already proven this batch fully resolved
                // (cleanupEligible), so its own files bypass the generic
                // protection set built from historic/interrupted records.
                bool current = (isCurrentBatchFile != null && isCurrentBatchFile(item.Path))
                    || (!string.IsNullOrEmpty(currentBatchId) && item.BatchId != null &&
                        string.Equals(item.BatchId, currentBatchId, StringComparison.OrdinalIgnoreCase));
                try
                {
                    if ((File.GetAttributes(item.Path) & FileAttributes.ReparsePoint) != 0)
                    { item.ProtectReason = "重解析点"; report.Protected.Add(item); continue; }
                }
                catch (Exception ex)
                { item.ProtectReason = "属性读取失败：" + ex.Message; report.Protected.Add(item); continue; }

                if (current) continue;

                if (isProtectedBatchId != null && item.BatchId != null && isProtectedBatchId(item.BatchId))
                { item.ProtectReason = "批次仍有待回退副本"; report.Protected.Add(item); continue; }
                if (item.BatchId != null && protectedIds.Contains(item.BatchId))
                { item.ProtectReason = "批次状态未结束"; report.Protected.Add(item); continue; }

                if (item.Kind == "Journal")
                {
                    LinkBatch batch = item.Journal;
                    if (batch == null || (batch.State != "Completed" && batch.State != "Undone")
                        || (batch.Checkpoints != null && batch.Checkpoints.Count > 0)
                        || item.LastWriteUtc >= sessionStartUtc)
                    {
                        item.ProtectReason = "其它报告簿的批次记录可能仍在使用";
                        report.Protected.Add(item); continue;
                    }
                }
                if ((item.Kind == "Tmp" || item.Kind == "Stage") && item.LastWriteUtc >= sessionStartUtc)
                {
                    item.ProtectReason = "近期写入的原子/暂存文件";
                    report.Protected.Add(item); continue;
                }
            }

            foreach (Item item in items.Where(i => i.ProtectReason == null).OrderBy(Rank))
            {
                if (!File.Exists(item.Path)) { record("已清理临时文件", item.Name + "（已不存在，跳过）"); continue; }
                try
                {
                    recycle(item.Path);
                    report.Recycled.Add(item);
                    record("已清理临时文件", item.Name + "（已送入回收站）");
                }
                catch (Exception ex)
                {
                    item.ProtectReason = ex.Message;
                    report.Kept.Add(item);
                    record("临时文件未清理", item.Name + "；原因：" + ex.Message + "；已保留");
                }
            }
            record("临时文件清理完成", "共 " + items.Count + " 个，成功 " + report.Recycled.Count +
                " 个，保留 " + report.Kept.Count + " 个；受保护未清理 " + report.Protected.Count + " 个");
            return report;
        }
    }

    internal sealed partial class LinkAssistantSession
    {
        // The cleanup result is written to the log card only. It must never
        // persist after this point: SaveSummary has already written the journal.
        internal void CleanupTemporaryFiles(bool eligible, LinkOperationLog log)
        {
            if (!eligible || !LinkTempFileCleanup.Enabled) return;
            deferDiagnostics = true; // first action: no diagnostic may recreate the .log
            try
            {
                LinkTempFileCleanup.Run(
                    BuildCleanupDirectories(),
                    Batch == null ? null : Batch.Id,
                    IsCurrentBatchFile,
                    IsProtectedBatchId,
                    sessionStartUtc,
                    LinkTempFileCleanup.RecycleFile,
                    log.Record);
            }
            catch (Exception ex)
            {
                log.Record("临时文件清理未完成", ex.Message + "；已保留原有文件。");
            }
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
            return name.IndexOf(Batch.Id, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private bool IsProtectedBatchId(string id)
        {
            if (Batch == null || string.IsNullOrEmpty(id)) return false;
            if (Batch.State == "UndoFailed" || Batch.State == "Active") return true;
            foreach (LinkWorkbookCheckpoint checkpoint in Batch.Checkpoints)
                if (checkpoint.NeedsRestore && checkpoint.Backup != null &&
                    checkpoint.Backup.IndexOf(id, StringComparison.OrdinalIgnoreCase) >= 0) return true;
            return false;
        }
    }
}
