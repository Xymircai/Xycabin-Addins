using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Xml;
using System.Xml.Serialization;

namespace Excel_Iterate
{
    public sealed class LinkRowRecord
    {
        public string Owner, Source, Raw, Status;
        public bool IsMissingPath;
        public string[] HyperlinkCells;
        internal static LinkRowRecord FromLink(ExternalLinkInfo link)
        {
            return new LinkRowRecord { Owner=link.OwnerPath, Source=link.SourcePath, Raw=link.RawTarget,
                Status=link.Status, IsMissingPath=link.IsMissingPath, HyperlinkCells=link.HyperlinkCells };
        }
        internal ExternalLinkInfo Link(){return new ExternalLinkInfo {OwnerPath=Owner,SourcePath=Source,RawTarget=Raw,
            Status=Status??"待填写新链接",IsMissingPath=IsMissingPath,HyperlinkCells=HyperlinkCells};}
    }
    public enum LinkAction { Replace = 0, Break = 1 }
    public sealed class LinkChange
    {
        public string Owner, Old, New;
        public string ReportSource;
        public string FailureReason;
        public string[] HyperlinkCells;
        public string NewHyperlinkTarget;
        public bool Applied, Intent, IntentReverse, EverApplied;
        public bool IsMissingPath, DestinationMissing;
        internal bool IsWorksheetHyperlink { get { return HyperlinkCells != null; } }
        internal bool TargetsWorkbookLocation
        { get { return NewHyperlinkTarget != null && NewHyperlinkTarget.StartsWith("#", StringComparison.Ordinal); } }
        internal string ReportSourceId { get { return ReportSource ?? Old; } }
        public LinkAction Action;
    }
    public sealed class LinkWorkbookCheckpoint
    {
        public string Owner, Backup, BeforeHash, LastHash, PreparedHash;
        public bool Applied, Uncertain, CommitIntent, Restored, ReopenPending, Reloaded;
        [XmlIgnore] internal bool NeedsRestore { get { return ReopenPending || (!Restored && (Applied || Uncertain || CommitIntent)); } }
    }
    public sealed class LinkBatch
    {
        public string ReportBook, Anchor, ReportName, ScopeFolder, State="Scanned", Id=Guid.NewGuid().ToString("N");
        public bool ScopeWindow;
        public string LastSummary, UserLog;
        public int Skipped;
        public List<string> Owners=new List<string>(),LogDirectories=new List<string>();
        public List<LinkRowRecord> Rows=new List<LinkRowRecord>();
        public List<LinkChange> Changes=new List<LinkChange>();
        public List<LinkWorkbookCheckpoint> Checkpoints=new List<LinkWorkbookCheckpoint>();
        private static readonly XmlSerializer Serializer = new XmlSerializer(typeof(LinkBatch));
        [XmlIgnore] private string lastJournalHash;
        [XmlIgnore] public string Journal { get { return JournalPath(ReportBook, false); } }

        internal static string JournalPath(string report, bool legacy)
        {
            string identity = Path.GetFullPath(report).ToUpperInvariant();
            if (!legacy) identity = "v2\n" + identity;
            using (var sha = System.Security.Cryptography.SHA256.Create())
            {
                string key = BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(identity))).Replace("-", "").Substring(0, 24);
                return Path.Combine(Path.GetDirectoryName(report), ".EI_LinkBatch_" + key + ".xml");
            }
        }

        internal static LinkBatch Load(string report)
        {
            string current = JournalPath(report, false);
            if (File.Exists(current)) return Read(current, report);

            // A pre-upgrade scan can be reused. Pending recovery records belong to the old workflow.
            string legacy = JournalPath(report, true);
            if (!File.Exists(legacy)) return null;
            try
            {
                var batch = Read(legacy, report);
                if (batch.State != "Scanned" || batch.Changes.Count != 0 || batch.Checkpoints.Count != 0) return null;
                batch.Id = Guid.NewGuid().ToString("N");
                return batch;
            }
            catch (IOException) { return null; }
            catch (UnauthorizedAccessException) { return null; }
            catch (InvalidOperationException) { return null; }
            catch (XmlException) { return null; }
        }

        private static LinkBatch Read(string path, string report)
        {
            LinkBatch batch;
            using (var reader = XmlReader.Create(path, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
                batch = (LinkBatch)Serializer.Deserialize(reader);
            Guid id;
            if (!string.Equals(batch.ReportBook, report, StringComparison.OrdinalIgnoreCase) ||
                !Guid.TryParseExact(batch.Id, "N", out id))
                throw new IOException("链接记录的工作簿身份或批次编号不符。");
            if (string.Equals(Path.GetFullPath(path), Path.GetFullPath(batch.Journal), StringComparison.OrdinalIgnoreCase))
                batch.lastJournalHash = XlsxLinkPackage.Hash(path);
            return batch;
        }

        internal void Persist()
        {
            ReplaceJournal(Journal);
        }

        private void ReplaceJournal(string path)
        {
            string temp = Path.Combine(Path.GetDirectoryName(path), ".EI_LinkBatch_" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".xml.tmp");
            byte[] data;
            using (var buffer = new MemoryStream())
            {
                using (var writer = XmlWriter.Create(buffer, new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = true }))
                    Serializer.Serialize(writer, this);
                data = buffer.ToArray();
            }
            string writtenHash;
            using (var sha = System.Security.Cryptography.SHA256.Create())
                writtenHash = BitConverter.ToString(sha.ComputeHash(data)).Replace("-", "");
            File.WriteAllBytes(temp, data);
            bool isPrimary = string.Equals(Path.GetFullPath(path), Path.GetFullPath(Journal), StringComparison.OrdinalIgnoreCase);
            try
            {
                if (!File.Exists(path))
                {
                    File.Move(temp, path);
                    if (isPrimary) lastJournalHash = writtenHash;
                    return;
                }

                string expected = isPrimary ? lastJournalHash : null;
                ReplaceWithRetry(temp, path, () =>
                {
                    if (expected == null) { expected = XlsxLinkPackage.Hash(path); return; }
                    if (XlsxLinkPackage.Hash(path) != expected)
                        throw new IOException("链接记录已被其他会话更新，已停止写入：" + path);
                });
                if (isPrimary) lastJournalHash = writtenHash;
            }
            catch
            {
                try { if (File.Exists(temp)) File.Delete(temp); } catch { }
                throw;
            }
        }

        internal static void ReplaceWithRetry(string source, string target, Action verify,
            Action<IOException, int, bool> report = null, string previousFile = null)
        {
            const int SharingViolation = unchecked((int)0x80070020);
            const int LockViolation = unchecked((int)0x80070021);
            const int UnableToRemoveReplaced = unchecked((int)0x80070497);
            const int MaxAttempts = 5;
            for (int attempt = 1; ; attempt++)
            {
                try
                {
                    verify();
                    File.Replace(source, target, previousFile);
                    return;
                }
                catch (IOException error)
                {
                    bool occupied = error.HResult == SharingViolation || error.HResult == LockViolation ||
                        error.HResult == UnableToRemoveReplaced;
                    bool retry = occupied && attempt < MaxAttempts && File.Exists(target) && File.Exists(source);
                    if (report != null) report(error, attempt, retry);
                    if (!retry) throw;
                    Thread.Sleep(50 << (attempt - 1));
                }
            }
        }

        internal void PreserveUnresolvedRecord()
        {
            if (State != "Active" && State != "UndoFailed" && Checkpoints.Count == 0) return;
            string archive = Path.Combine(Path.GetDirectoryName(ReportBook), ".EI_LinkBatch_" + Id + ".xml");
            if (!File.Exists(archive)) ReplaceJournal(archive);
        }

        internal string LogPath(string dir)
        {
            string fullDir = Path.GetFullPath(dir);
            bool compact = fullDir.Length + 1 + 50 > 252;
            string tag = compact && !string.IsNullOrEmpty(Id) && Id.Length > 8 ? Id.Substring(0, 8) : Id;
            return Path.Combine(fullDir, ".EI_LinkBatch_" + tag + ".log");
        }
        internal void LogTo(string dir,string text){File.AppendAllText(LogPath(dir),text,new UTF8Encoding(false));}
        internal string[] Candidates()
        {
            int skipped;
            return ScopeFolder == null ? Owners.ToArray() : LinkScanSelection.FolderCandidates(ScopeFolder, out skipped);
        }

        // Physical removal is owned by LinkTempFileCleanup (recycle bin). This
        // only releases checkpoint state after recovery is no longer needed.
        internal void ReleaseCheckpoint(LinkWorkbookCheckpoint checkpoint)
        {
            if (File.Exists(checkpoint.Backup)) ValidateBackup(checkpoint);
            Checkpoints.Remove(checkpoint);
        }
        internal static LinkBatch Inspect(string path)
        {
            try
            {
                using (var reader = XmlReader.Create(path, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
                    return (LinkBatch)Serializer.Deserialize(reader);
            }
            catch (IOException) { return null; }
            catch (UnauthorizedAccessException) { return null; }
            catch (InvalidOperationException) { return null; }
            catch (XmlException) { return null; }
        }
        internal void ValidateBackup(LinkWorkbookCheckpoint checkpoint)
        {
            string owner=Path.GetFullPath(checkpoint.Owner),backup=Path.GetFullPath(checkpoint.Backup);
            if(!string.Equals(Path.GetDirectoryName(owner),Path.GetDirectoryName(backup),StringComparison.OrdinalIgnoreCase)
                || !LinkTempFileCleanup.IsBackupForBatch(Path.GetFileName(backup), Id)
                || Path.GetExtension(backup)!=".xlsx" || (File.GetAttributes(backup)&FileAttributes.ReparsePoint)!=0
                || XlsxLinkPackage.Hash(backup)!=checkpoint.BeforeHash)throw new IOException("临时保护副本的身份或摘要不符，已保留原文件。");
        }
        internal static bool HasMergingReplacements(IEnumerable<LinkChange> entries, IEnumerable<string> existing)
        {
            var list = entries.Where(c => c.Action == LinkAction.Replace && !c.IsWorksheetHyperlink).ToList();
            if (list.Count == 0) return false;
            var comparer = XlsxLinkPackage.CanonicalPathComparer.Instance;
            var keys = new HashSet<string>(list.Select(c => c.Old), comparer);
            if (list.Select(c => c.New).Distinct(comparer).Count() != list.Count) return true;
            var untouched = new HashSet<string>(existing.Where(p => !keys.Contains(p)), comparer);
            return list.Any(c => untouched.Contains(c.New));
        }
        // ChangeLink is sequential. Reverse topological order avoids merging a
        // chain's intermediate source; cycles require aliases and are refused.
        // When backed by a whole-workbook checkpoint (allowMerge=true), forward
        // replacements may merge into an existing or shared target because rollback
        // restores the pre-execution .xlsx snapshot instead of reverse ChangeLink.
        internal static List<LinkChange> Order(IEnumerable<LinkChange> entries, IEnumerable<string> existing, bool reverse)
        {
            return Order(entries, existing, reverse, false);
        }
        internal static List<LinkChange> Order(IEnumerable<LinkChange> entries, IEnumerable<string> existing, bool reverse, bool allowMerge)
        {
            var list=entries.ToList();Func<LinkChange,string> from=c=>reverse?c.New:c.Old,to=c=>reverse?c.Old:c.New;
            var comparer = XlsxLinkPackage.CanonicalPathComparer.Instance;
            var keys=new HashSet<string>(list.Select(from),comparer);
            if(keys.Count!=list.Count)throw new InvalidOperationException("多个来源合并到同一链接，无法可靠还原；暂停该工作簿。");
            if(!allowMerge||reverse)
            {
                if(list.Select(to).Distinct(comparer).Count()!=list.Count)throw new InvalidOperationException("多个来源合并到同一链接，无法可靠还原；暂停该工作簿。");
                var untouched=new HashSet<string>(existing.Where(p=>!keys.Contains(p)),comparer);
                if(list.Any(c=>untouched.Contains(to(c))))throw new InvalidOperationException("新链接与未修改来源冲突，无法可靠还原；暂停该工作簿。");
            }
            var ordered=new List<LinkChange>();var remaining=new List<LinkChange>(list);
            while(remaining.Count>0)
            {
                var next=remaining.FirstOrDefault(c=>!remaining.Any(other=>!ReferenceEquals(other,c)&&XlsxLinkPackage.SameFileIdentity(from(other),to(c))));
                if(next==null)throw new InvalidOperationException("环形链接映射暂不支持；未修改该工作簿。");
                ordered.Add(next);remaining.Remove(next);
            }
            return ordered;
        }
    }
}
