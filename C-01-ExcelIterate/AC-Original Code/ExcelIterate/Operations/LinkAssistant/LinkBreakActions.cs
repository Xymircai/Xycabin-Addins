using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;

namespace Excel_Iterate
{
    internal sealed partial class LinkAssistantSession
    {
        private sealed class CheckpointOutcome
        {
            internal int Success;
            internal bool Cancelled;
            internal Exception Error;
            internal LinkChange FailedChange;
        }
        private int PendingChanges()
        {
            var pending = Batch.Changes.Where(c => c.Applied || c.Intent).ToList();
            var owners = new HashSet<string>(pending.Select(c => c.Owner), StringComparer.OrdinalIgnoreCase);
            return pending.Count + Batch.Checkpoints.Count(c => c.NeedsRestore && !owners.Contains(c.Owner));
        }
        private LinkWorkbookCheckpoint Checkpoint(string owner) { return Batch.Checkpoints.FirstOrDefault(c => string.Equals(c.Owner, owner, StringComparison.OrdinalIgnoreCase)); }
        private void GuardCheckpoint(LinkWorkbookCheckpoint checkpoint, object book)
        {
            if (book != null && !ComFormulaHost.Boolean(((dynamic)book).Saved, "Saved")) throw new IOException("建立临时保护后工作簿有新编辑，处理已停止。");
            if (XlsxLinkPackage.Hash(checkpoint.Owner) != checkpoint.LastHash) throw new IOException("建立临时保护后文件已变化，处理已停止。");
        }
        private LinkWorkbookCheckpoint CreateCheckpoint(string owner, string hash, bool open)
        {
            var checkpoint = Checkpoint(owner);
            if (checkpoint != null)
            {
                if (checkpoint.LastHash != hash) throw new IOException("工作簿已变化，暂存处理已停止：" + owner);
                if (checkpoint.NeedsRestore || File.Exists(checkpoint.Backup)) Batch.ValidateBackup(checkpoint);
                return checkpoint;
            }
            if ((File.GetAttributes(owner) & (FileAttributes.ReadOnly | FileAttributes.ReparsePoint)) != 0)
                throw new IOException("目标为只读文件或重解析点，未修改：" + owner);
            string fullOwner = Path.GetFullPath(owner);
            string ownerDir = Path.GetDirectoryName(fullOwner);
            PreReplaceSnapshot pre;
            string reusedBackup = null;
            if (preReplaceSnapshots.TryGetValue(fullOwner, out pre) && pre != null && pre.Hash == hash &&
                !string.IsNullOrEmpty(pre.Path) && File.Exists(pre.Path) &&
                string.Equals(ownerDir, Path.GetDirectoryName(Path.GetFullPath(pre.Path)), StringComparison.OrdinalIgnoreCase) &&
                LinkTempFileCleanup.IsBackupForBatch(Path.GetFileName(pre.Path), Batch.Id) &&
                (File.GetAttributes(pre.Path) & FileAttributes.ReparsePoint) == 0)
            {
                reusedBackup = pre.Path;
            }
            checkpoint = new LinkWorkbookCheckpoint { Owner = owner, BeforeHash = hash, LastHash = hash,
                Backup = reusedBackup ?? LinkTempFileCleanup.BackupPath(ownerDir, Batch.Id) };
            Batch.Checkpoints.Add(checkpoint);
            if (reusedBackup != null) Operations.Trace("复用执行前临时保护", checkpoint.Owner + "\r\n" + checkpoint.Backup);
            else if (open) CopyOpenWorkbook(checkpoint);
            Batch.Persist();
            GuardCheckpoint(checkpoint, null);
            return checkpoint;
        }

        private void CopyOpenWorkbook(LinkWorkbookCheckpoint checkpoint)
        {
            using (Measure("临时保护"))
            {
                string copiedHash = XlsxLinkPackage.CopyWithHash(checkpoint.Owner, checkpoint.Backup);
                if (copiedHash != checkpoint.BeforeHash || (File.GetAttributes(checkpoint.Backup) & FileAttributes.ReparsePoint) != 0)
                    throw new IOException("临时保护副本的身份或摘要不符，已保留原文件。");
            }
            Operations.Trace("建立临时保护", checkpoint.Owner + "\r\n" + checkpoint.Backup);
        }

        private LinkNameAnalysis AnalyzeNames(string path)
        {
            using (Measure("整簿分析")) return LinkNameAnalysis.Read(path);
        }

        private sealed class BreakPlan
        {
            internal List<LinkDefinedName> Names;
            internal List<LinkDataValidation> Validations;
        }

        private BreakPlan PlanBreak(LinkNameAnalysis analysis, string source)
        {
            using (Measure("断链依赖")) return new BreakPlan { Names = analysis.Plan(source), Validations = analysis.PlanValidations(source) };
        }

        private static ExternalLinkInfo MissingSource(List<ExternalLinkInfo> links, string raw, bool followSave = false)
        {
            // WPS can rewrite an absolute xlPathMissing target as an ordinary
            // file relationship while saving another command in this workbook.
            string absolute = followSave ? XlsxLinkPackage.AbsoluteFileTarget(raw) : null;
            var matches = links.Where(link => absolute != null
                ? string.Equals(SavedSourceIdentity(link), absolute, StringComparison.OrdinalIgnoreCase)
                : link.IsMissingPath && string.Equals(SavedSourceIdentity(link), MissingSourceIdentity(raw), StringComparison.OrdinalIgnoreCase)).ToList();
            if (matches.Count != 1) throw new IOException("已保存的来源无法唯一识别，请重新扫描或在 WPS 编辑链接中核对：" + raw);
            return matches[0];
        }
        private static string SavedSourceIdentity(ExternalLinkInfo link)
        {
            return link.SourcePath ?? (link.IsMissingPath ? MissingSourceIdentity(link.RawTarget) : link.RawTarget);
        }
        private static string MissingSourceIdentity(string raw)
        {
            // WPS may write a bare name using URI escapes, then write the
            // same name with literal spaces the next time it saves the book.
            return XlsxLinkPackage.AbsoluteFileTarget(raw) ?? Uri.UnescapeDataString(raw);
        }
        private static string MissingFileName(ExternalLinkInfo link)
        {
            if (!link.IsMissingPath) return null;
            string target = Uri.UnescapeDataString(link.RawTarget);
            return !string.IsNullOrWhiteSpace(target) && target.IndexOfAny(Path.GetInvalidFileNameChars()) < 0 ? target : null;
        }
        internal static string MatchMissingHostName(object rawNames, ExternalLinkInfo source, List<ExternalLinkInfo> links,
            bool allowAbsent = false, string verifiedName = null)
        {
            string absolute = source.SourcePath ?? XlsxLinkPackage.AbsoluteFileTarget(source.RawTarget);
            string recorded = MissingFileName(source);
            if (absolute == null && recorded == null)
                throw new IOException("来源缺少可核对的完整路径或文件名：" + source.RawTarget);
            if (absolute != null && links.Count(link => string.Equals(SavedSourceIdentity(link), absolute, StringComparison.OrdinalIgnoreCase)) != 1)
                throw new IOException("已保存工作簿含多个同路径来源，无法唯一匹配：" + source.RawTarget);
            string leaf = XlsxLinkPackage.SourceLeaf(absolute ?? recorded);
            var sameName = links.Where(link => string.Equals(LinkLeaf(link), leaf, StringComparison.OrdinalIgnoreCase)).ToList();
            bool uniqueLeaf = sameName.Count == 1;
            var hostNames = HostLinkNames(rawNames).ToList();
            if (absolute == null && !uniqueLeaf)
                return MatchUnqualifiedHostName(hostNames, source, sameName, recorded, allowAbsent);
            Func<string, bool> exactlyMatches = name => absolute == null
                ? string.Equals(recorded, name, StringComparison.OrdinalIgnoreCase)
                : string.Equals(absolute, XlsxLinkPackage.AbsoluteFileTarget(name), StringComparison.OrdinalIgnoreCase);
            var exact = hostNames.Where(exactlyMatches).ToList();
            if (absolute != null) exact = exact.Distinct(StringComparer.Ordinal).ToList();
            if (exact.Count == 1) return exact[0];
            if (exact.Count > 1) throw new IOException("WPS 返回了多个相同来源，无法唯一识别：" + source.RawTarget);
            // WPS can keep aliases from earlier commands after the confirmed source disappears.
            if (allowAbsent && verifiedName != null && exactlyMatches(verifiedName)) return null;
            var matches = hostNames.Distinct(StringComparer.Ordinal).Where(name =>
            {
                string nativePath = XlsxLinkPackage.AbsoluteFileTarget(name);
                if (absolute != null && nativePath != null) return string.Equals(absolute, nativePath, StringComparison.OrdinalIgnoreCase);
                return uniqueLeaf && string.Equals(leaf, nativePath == null ? name : XlsxLinkPackage.SourceLeaf(nativePath), StringComparison.OrdinalIgnoreCase);
            }).ToList();
            if (allowAbsent && matches.Count == 0) return null;
            if (matches.Count != 1) throw new IOException("WPS 没有提供唯一的来源，请在「编辑链接」中核对：" + source.RawTarget);
            return matches[0];
        }
        private static string MatchUnqualifiedHostName(List<string> names, ExternalLinkInfo source,
            List<ExternalLinkInfo> sameName, string recorded, bool allowAbsent)
        {
            var exact = names.Where(name => string.Equals(name, recorded, StringComparison.OrdinalIgnoreCase)).ToList();
            var paths = names.Select(XlsxLinkPackage.AbsoluteFileTarget).ToLookup(path => path, StringComparer.OrdinalIgnoreCase);
            var siblings = sameName.Where(link => link != source)
                .Select(link => link.SourcePath ?? XlsxLinkPackage.AbsoluteFileTarget(link.RawTarget)).ToList();
            // A short token is attributable only if every same-named sibling
            // has its own unambiguous full-path token in the host list.
            if ((exact.Count == 1 || (allowAbsent && exact.Count == 0)) &&
                siblings.Distinct(StringComparer.OrdinalIgnoreCase).Count() == siblings.Count &&
                siblings.All(path => path != null && paths[path].Count() == 1))
                return exact.SingleOrDefault();
            throw new IOException("工作簿内存在同名外链，无法唯一识别来源：" + source.RawTarget);
        }
        private static string LinkLeaf(ExternalLinkInfo link)
        {
            string decoded = (link.SourcePath ?? XlsxLinkPackage.AbsoluteFileTarget(link.RawTarget)
                ?? Uri.UnescapeDataString(link.RawTarget)).Replace('/', '\\');
            return XlsxLinkPackage.SourceLeaf(decoded);
        }
        private static string FormulaSource(ExternalLinkInfo link)
        {
            return link.SourcePath ?? (link.IsMissingPath ? XlsxLinkPackage.Resolve(link.OwnerPath, link.RawTarget) : null);
        }
        private static void VerifyDistinctBreakSource(List<ExternalLinkInfo> links, string source, bool missingPath)
        {
            if (links.Any(link => link.IsMissingPath != missingPath && string.Equals(FormulaSource(link), source, StringComparison.OrdinalIgnoreCase)))
                throw new IOException("同名外链解析到同一路径，无法安全区分其公式和名称：" + source);
        }
        private static List<ExternalLinkInfo> VerifySavedSources(string path, LinkChange change, HashSet<string> expected)
        {
            var saved = XlsxLinkPackage.ScanReportParts(path);
            if (change.Action == LinkAction.Replace && !saved.Any(link =>
                XlsxLinkPackage.SameFileIdentity(link.SourcePath ?? (change.DestinationMissing && link.IsMissingPath
                    ? XlsxLinkPackage.AbsoluteFileTarget(link.RawTarget) : null), change.New)))
                throw new IOException("保存后无法核对新路径。");
            if (!expected.SetEquals(saved.Select(SavedSourceIdentity)))
                throw new IOException(change.Action == LinkAction.Break
                    ? "保存后未能确认所选外链已断开且其他来源仍在。" : "保存后未能确认新路径及其余链接。");
            return saved;
        }
        private void ReplaceCheckpointFile(string stage, string stageHash, string owner, string ownerHash, string phase,
            string previousFile = null)
        {
            LinkBatch.ReplaceWithRetry(stage, owner, () =>
            {
                if (XlsxLinkPackage.Hash(owner) != ownerHash || XlsxLinkPackage.Hash(stage) != stageHash)
                    throw new IOException(phase + "前摘要变化，操作已停止。");
                if (previousFile != null && File.Exists(previousFile))
                    throw new IOException("用于保留原件的路径已被占用：" + previousFile);
            }, (error, attempt, retry) =>
                Operations.Trace(phase + (retry ? "暂时占用" : "失败"), owner + "，第 " + attempt +
                    " 次，HRESULT=0x" + error.HResult.ToString("X8") + "，" + error.Message), previousFile);
        }

        private void CommitStagedWorkbook(string stage, LinkWorkbookCheckpoint checkpoint, ref bool preserveStage)
        {
            const int ReplacedFileRenamed = unchecked((int)0x80070499);
            string previousFile = File.Exists(checkpoint.Backup) ? null : checkpoint.Backup;
            if (previousFile == null) Batch.ValidateBackup(checkpoint);
            try
            {
                using (Measure("暂存提交"))
                    ReplaceCheckpointFile(stage, checkpoint.PreparedHash, checkpoint.Owner, checkpoint.LastHash, "暂存提交", previousFile);
            }
            catch (IOException error)
            {
                // ReplaceFile can move the original to the recovery path before it fails
                // to install the new file. Move it back only into a still-vacant name.
                if (previousFile != null && error.HResult == ReplacedFileRenamed && !File.Exists(checkpoint.Owner))
                {
                    try
                    {
                        Batch.ValidateBackup(checkpoint);
                        File.Move(previousFile, checkpoint.Owner);
                        Operations.Trace("恢复原文件名", checkpoint.Owner);
                    }
                    catch (Exception recoveryError)
                    {
                        preserveStage = true;
                        Operations.Record("暂存副本已保留", stage);
                        Operations.Trace("恢复原文件名失败", recoveryError.ToString());
                    }
                }
                throw;
            }
            if (previousFile != null) Batch.ValidateBackup(checkpoint);
        }

        private void RecordAppliedChanges(IEnumerable<LinkChange> changes)
        {
            foreach (var change in changes)
            {
                change.Applied = change.EverApplied = true;
                change.Intent = false;
            }
            try { Batch.Persist(); }
            catch
            {
                foreach (var change in changes) change.Intent = true;
                throw;
            }
        }

        private void RestoreCheckpoint(LinkWorkbookCheckpoint checkpoint, bool recoveringReload = false)
        {
            if (checkpoint == null) return;
            if (checkpoint.ReopenPending && !recoveringReload)
                throw new IOException("工作簿的重新打开结果待核对，已保留恢复资料：" + checkpoint.Owner);
            if (!checkpoint.NeedsRestore && !Batch.Changes.Any(c => c.Owner == checkpoint.Owner && (c.Applied || c.Intent))) { checkpoint.Restored = true; Batch.Persist(); return; }
            string current = XlsxLinkPackage.Hash(checkpoint.Owner);
            using (var bag = new ComBag())
            {
                object book = bag.Own(FindBook(App, checkpoint.Owner));
                if (book != null && (!ComFormulaHost.Boolean(((dynamic)book).Saved, "Saved") || current != checkpoint.BeforeHash))
                    throw new IOException("工作簿仍打开，无法安全回退整簿改动：" + checkpoint.Owner);
            }
            if (checkpoint.CommitIntent && current == checkpoint.PreparedHash)
            { checkpoint.LastHash = current; checkpoint.Applied = true; foreach (var c in Batch.Changes.Where(c => c.Owner == checkpoint.Owner)) c.EverApplied = true; }
            if (current != checkpoint.BeforeHash && current != checkpoint.LastHash)
                throw new IOException("文件已变化或提交状态不明确，无法安全回退：" + checkpoint.Owner);
            if (current != checkpoint.BeforeHash)
            {
                Batch.ValidateBackup(checkpoint);
                string stage = LinkTempFileCleanup.StagePath(Path.GetDirectoryName(checkpoint.Owner));
                try
                {
                    if (XlsxLinkPackage.CopyWithHash(checkpoint.Backup, stage) != checkpoint.BeforeHash)
                        throw new IOException("临时保护副本复制后摘要核对失败。");
                    ReplaceCheckpointFile(stage, checkpoint.BeforeHash, checkpoint.Owner, current, "整簿恢复提交");
                    if (XlsxLinkPackage.Hash(checkpoint.Owner) != checkpoint.BeforeHash) throw new IOException("回退后摘要核对失败。");
                }
                finally { if (File.Exists(stage)) File.Delete(stage); }
            }
            foreach (var c in Batch.Changes.Where(c => c.Owner == checkpoint.Owner)) { c.Applied = c.Intent = false; }
            checkpoint.Applied = checkpoint.Uncertain = checkpoint.CommitIntent = checkpoint.Reloaded = false; checkpoint.Restored = true; checkpoint.LastHash = checkpoint.BeforeHash; Batch.Persist();
        }
        private sealed class CheckpointPlan
        {
            internal string Hash;
            internal bool HasMerge;
            internal List<LinkChange> Ordered;
            internal List<ExternalLinkInfo> Saved;
            internal LinkNameAnalysis Analysis;
            internal Dictionary<LinkChange, BreakPlan> FirstPlans;
            internal bool HasWorksheetHyperlinks { get { return Ordered.Any(change => change.IsWorksheetHyperlink); } }
        }

        private sealed class StagedWorkbook
        {
            internal string Path, Hash;
            internal bool Ready, Preserve, AllowInitialUnsaved;
            internal volatile bool CancelRequested;
            internal LinkChange CurrentChange;
        }

        private CheckpointPlan PlanCheckpoint(string owner)
        {
            var plan = new CheckpointPlan { Hash = XlsxLinkPackage.Hash(owner), Saved = XlsxLinkPackage.ScanReportParts(owner) };
            var actual = new HashSet<string>(plan.Saved.Where(link => link.UnavailableReason == null)
                .Select(link => link.SourceId), StringComparer.OrdinalIgnoreCase);
            var ownerChanges = Batch.Changes.Where(change => change.Owner == owner).ToList();
            var changes = ownerChanges.Where(change => !change.IsWorksheetHyperlink).ToList();
            foreach (var change in changes.Where(change => change.Action == LinkAction.Replace))
                change.DestinationMissing = ValidateReplacementTarget(change.New);
            foreach (var change in changes.Where(change => change.IsMissingPath))
                MissingSource(plan.Saved, change.Old);
            if (changes.Any(change => !actual.Contains(change.Old)))
                throw new IOException("链接来源已变化，请重新扫描：" + owner);
            var replaces = changes.Where(change => change.Action == LinkAction.Replace).ToList();
            var breaks = changes.Where(change => change.Action == LinkAction.Break).ToList();
            var comparer = XlsxLinkPackage.CanonicalPathComparer.Instance;
            var brokenTargets = new HashSet<string>(breaks.Select(change => change.Old), comparer);
            var conflictingBreak = replaces.FirstOrDefault(change => brokenTargets.Contains(change.New));
            if (conflictingBreak != null)
                throw new InvalidOperationException("新链接同时被设为断开链接，请调整后再执行：" + conflictingBreak.New);
            var replaceOldKeys = new HashSet<string>(replaces.Select(change => change.Old), comparer);
            var untouchedSaved = new HashSet<string>(plan.Saved
                .Where(link => link.UnavailableReason == null && !replaceOldKeys.Contains(link.SourceId))
                .Select(SavedSourceIdentity), comparer);
            plan.HasMerge = replaces.Select(change => change.New).Distinct(comparer).Count() != replaces.Count ||
                replaces.Any(change => untouchedSaved.Contains(change.New));
            plan.Ordered = LinkBatch.Order(replaces, actual, false, allowMerge: true);
            plan.Ordered.AddRange(breaks);
            plan.Ordered.AddRange(ownerChanges.Where(change => change.IsWorksheetHyperlink));
            if (breaks.Count == 0) return plan;
            plan.Analysis = AnalyzeNames(owner);
            plan.FirstPlans = new Dictionary<LinkChange, BreakPlan>();
            foreach (var change in breaks)
            {
                var source = change.IsMissingPath ? MissingSource(plan.Saved, change.Old) : null;
                string formulaSource = source == null ? change.Old : FormulaSource(source);
                VerifyDistinctBreakSource(plan.Saved, formulaSource, change.IsMissingPath);
                plan.FirstPlans.Add(change, PlanBreak(plan.Analysis, formulaSource));
            }
            return plan;
        }

        private static void GuardStage(StagedWorkbook stage, object work)
        {
            if (XlsxLinkPackage.Hash(stage.Path) != stage.Hash ||
                (!stage.AllowInitialUnsaved && !ComFormulaHost.Boolean(((dynamic)work).Saved, "Saved")))
            {
                stage.Preserve = true;
                throw new IOException("暂存副本有新增编辑，已保留副本且未提交原文件：" + stage.Path);
            }
        }

        private static void DiscardStage(StagedWorkbook stage, Action<string, string> trace)
        {
            if (stage.Preserve || stage.Path == null || !File.Exists(stage.Path)) return;
            try { File.Delete(stage.Path); stage.Path = null; }
            catch (Exception error) { trace("暂存副本保留", stage.Path + "；" + error.GetType().Name); }
        }

        private bool ApplyCheckpointChange(CheckpointPlan plan, LinkWorkbookCheckpoint snapshot, LinkChange change,
            object application, object work, StagedWorkbook stage, Action<string, string> trace, Func<object> reopenStage = null)
        {
            if (stage == null) GuardCheckpoint(snapshot, work);
            else GuardStage(stage, work);
            string path = stage == null ? snapshot.Owner : stage.Path;
            var saved = plan.Saved;
            var expected = new HashSet<string>(saved.Select(SavedSourceIdentity), XlsxLinkPackage.CanonicalPathComparer.Instance);
            string sourceName;
            string formulaSource = change.Old;
            var missingSource = change.IsMissingPath ? MissingSource(saved, change.Old, followSave: true) : null;
            if (missingSource != null)
            {
                sourceName = MatchMissingHostName((object)((dynamic)work).LinkSources(1), missingSource, saved);
                expected.Remove(SavedSourceIdentity(missingSource));
                formulaSource = FormulaSource(missingSource);
            }
            else
            {
                var sources = ActiveHostSources(work, path, value => trace("宿主来源", value), saved);
                var source = sources.SingleOrDefault(item => string.Equals(item.Path, change.Old, StringComparison.OrdinalIgnoreCase));
                if (source == null) throw new IOException("不能唯一定位待处理来源：" + change.Old);
                sourceName = source.Name;
                expected.Remove(change.Old);
            }
            bool breaking = change.Action == LinkAction.Break;
            bool mergingIntoExisting = false;
            if (breaking) VerifyDistinctBreakSource(saved, formulaSource, missingSource != null && missingSource.IsMissingPath);
            if (!breaking)
            {
                change.DestinationMissing = ValidateReplacementTarget(change.New);
                mergingIntoExisting = !expected.Add(change.New);
                if (mergingIntoExisting) trace("合并到已有外链", change.Old + " → " + change.New);
            }
            LinkNameAnalysis before = null;
            if (breaking || change.DestinationMissing || mergingIntoExisting)
            {
                if (plan.Analysis == null || !plan.Analysis.CanReuseAt(path))
                {
                    plan.Analysis = AnalyzeNames(path);
                    plan.FirstPlans = null;
                }
                before = plan.Analysis;
            }

            BreakPlan breakPlan = null;
            using (var dependencyReferences = new ComBag())
            {
                List<object> nativeNames = null, nativeValidations = null;
                if (breaking)
                {
                    if (plan.FirstPlans == null || !plan.FirstPlans.TryGetValue(change, out breakPlan))
                        breakPlan = PlanBreak(before, formulaSource);
                    if (breakPlan.Validations.Count != 0 && reopenStage == null)
                        throw new IOException("发现需要重载的失效下拉，暂未改动本步骤；请重新扫描。");
                    string nativePath = XlsxLinkPackage.AbsoluteFileTarget(sourceName);
                    using (Measure("核对宿主依赖"))
                    {
                        nativeNames = before.NativeNames(work, breakPlan.Names, dependencyReferences, nativePath, formulaSource);
                        nativeValidations = before.NativeValidations(work, breakPlan.Validations, dependencyReferences, nativePath, formulaSource);
                    }
                }
                if (stage == null)
                {
                    GuardCheckpoint(snapshot, work);
                    change.Intent = true;
                    snapshot.Uncertain = true;
                    Batch.Persist();
                }
                else GuardStage(stage, work);

                using (var quiet = new HostQuiet(application))
                {
                    if (breaking)
                    {
                        if (nativeNames.Count != 0)
                            using (Measure("删除宿主名称"))
                                foreach (object name in nativeNames) ((dynamic)name).Delete();
                        if (breakPlan.Names.Count > 0) trace("清理来源名称", change.Old + "；" + breakPlan.Names.Count + " 个未使用名称");
                        if (nativeValidations.Count != 0)
                            using (Measure("清理失效下拉验证"))
                            {
                                foreach (object validation in nativeValidations) ((dynamic)validation).Delete();
                                trace("清理失效下拉验证", string.Join("\r\n", breakPlan.Validations.Select(rule => rule.Location)));
                                SaveWorkbook(work);
                                stage.Hash = XlsxLinkPackage.Hash(path);
                                stage.AllowInitialUnsaved = false;
                                before.VerifyValidations(AnalyzeNames(path), breakPlan.Validations);
                                work = reopenStage();
                            }
                        // Removing the last dependency can remove the native link. Match fresh names
                        // independently of the on-disk package until after Save.
                        object current = ((dynamic)work).LinkSources(1);
                        string currentName;
                        if (missingSource != null)
                            currentName = MatchMissingHostName(current, missingSource, saved,
                                allowAbsent: nativeNames.Count + nativeValidations.Count > 0, verifiedName: sourceName);
                        else
                        {
                            var names = ParseHostSources(current, path, saved)
                                .Where(item => string.Equals(item.Path, formulaSource, StringComparison.OrdinalIgnoreCase))
                                .Select(item => item.Name).Distinct(StringComparer.Ordinal).ToList();
                            if (names.Count > 1) throw new IOException("清理依赖后宿主来源不唯一。");
                            currentName = names.SingleOrDefault();
                        }
                        if (currentName != null)
                        {
                            trace("调用BreakLink", "Name=" + currentName + "；Type=1");
                            using (Measure("调用宿主")) ((dynamic)work).BreakLink(currentName, 1);
                            // Even a successful native break of an orphaned source can leave Saved=true.
                            if (ComFormulaHost.Boolean(((dynamic)work).Saved, "Saved"))
                                using (Measure("显式保存断链结果")) ((dynamic)work).Save();
                        }
                    }
                    else
                    {
                        trace("调用ChangeLink", "Name=" + sourceName + "；NewName=" + change.New + "；Type=1");
                        using (Measure("调用宿主")) ((dynamic)work).ChangeLink(sourceName, change.New, 1);
                    }
                    SaveWorkbook(work);
                }
            }

            if (stage != null) stage.AllowInitialUnsaved = false;
            string hash = XlsxLinkPackage.Hash(path);
            if (stage != null) stage.Hash = hash;
            else
            {
                snapshot.LastHash = hash;
                snapshot.Applied = true;
                snapshot.Uncertain = false;
                change.EverApplied |= hash != snapshot.BeforeHash;
                Batch.Persist();
            }
            using (Measure("结果核验"))
            {
                plan.Saved = VerifySavedSources(path, change, expected);
                plan.Analysis = before == null ? null : AnalyzeNames(path);
                if (breakPlan != null)
                {
                    before.Verify(plan.Analysis, formulaSource, breakPlan.Names);
                    before.VerifyValidations(plan.Analysis, breakPlan.Validations);
                }
                else if (before != null) before.VerifyReplacement(plan.Analysis, formulaSource, change.New);
            }
            plan.FirstPlans = null;
            return mergingIntoExisting;
        }

        private object OpenCheckpointBook(object application, object books, string path, ComBag bag)
        {
            object book;
            using (var quiet = new HostQuiet(application))
            using (Measure("打开事务工作簿")) book = bag.Own(((dynamic)books).Open(path, 0, false));
            if (book == null || !string.Equals(Path.GetFullPath(Convert.ToString(((dynamic)book).FullName)), path, StringComparison.OrdinalIgnoreCase))
                throw new IOException("宿主返回的工作簿身份与本次事务路径不符：" + path);
            return book;
        }

        private IEnumerable<LinkChange> PrepareStage(CheckpointPlan plan, LinkWorkbookCheckpoint snapshot, object application,
            StagedWorkbook stage, Func<bool> cancelled, Action<string, string> trace)
        {
            using (var bag = new ComBag())
            {
                object work = null;
                bool owned = false;
                try
                {
                    if (cancelled()) yield break;
                    string owner = snapshot.Owner;
                    GuardCheckpoint(snapshot, null);
                    stage.Path = LinkTempFileCleanup.StagePath(Path.GetDirectoryName(owner));
                    if (XlsxLinkPackage.CopyWithHash(owner, stage.Path) != snapshot.BeforeHash)
                        throw new IOException("工作簿在暂存期间发生变化，未处理：" + owner);
                    object books = bag.Own(((dynamic)application).Workbooks);
                    stage.Hash = snapshot.BeforeHash;
                    Func<object> open = () =>
                    {
                        work = OpenCheckpointBook(application, books, stage.Path, bag);
                        owned = true;
                        if (XlsxLinkPackage.Hash(stage.Path) != stage.Hash)
                            throw new IOException("打开暂存工作簿后的摘要与预期不符：" + stage.Path);
                        // Only the owned hidden host may carry its initial dirty state into a save.
                        stage.AllowInitialUnsaved = StageApplicationForProbe == null && !ComFormulaHost.Boolean(((dynamic)work).Saved, "Saved");
                        if (stage.AllowInitialUnsaved) trace("宿主打开暂存簿后标记待保存", Path.GetFileName(owner));
                        return work;
                    };
                    open();
                    Func<object> reopen = () =>
                    {
                        GuardStage(stage, work);
                        ((dynamic)work).Close(false);
                        owned = false;
                        trace("重开暂存簿以刷新外链来源", Path.GetFileName(owner));
                        return open();
                    };
                    var fileChanges = plan.Ordered.Where(item => !item.IsWorksheetHyperlink).ToList();
                    for (int i = 0; i < fileChanges.Count; i++)
                    {
                        var change = fileChanges[i];
                        if (cancelled()) yield break;
                        stage.CurrentChange = change;
                        bool merged = ApplyCheckpointChange(plan, snapshot, change, application, work, stage, trace, reopen);
                        stage.CurrentChange = null;
                        if (merged && i + 1 < fileChanges.Count) work = reopen();
                        yield return change;
                    }
                    if (cancelled()) yield break;
                    GuardStage(stage, work);
                    ((dynamic)work).Close(false);
                    owned = false;
                    if (plan.HasWorksheetHyperlinks)
                    {
                        WorksheetHyperlinkPackage.Rewrite(stage.Path, owner, plan.Ordered.Where(change => change.IsWorksheetHyperlink));
                        stage.Hash = XlsxLinkPackage.Hash(stage.Path);
                        foreach (var change in plan.Ordered.Where(item => item.IsWorksheetHyperlink))
                            yield return change;
                    }
                    stage.Ready = true;
                }
                finally
                {
                    if (owned && !stage.Preserve)
                        try { GuardStage(stage, work); ((dynamic)work).Close(false); }
                        catch (Exception error)
                        {
                            stage.Preserve = true;
                            trace("暂存副本已保留", stage.Path + "；" + error.Message);
                        }
                    if (!stage.Ready) DiscardStage(stage, trace);
                }
            }
        }

        private void BeginStageCommit(CheckpointPlan plan, LinkWorkbookCheckpoint snapshot, StagedWorkbook stage, bool reopen)
        {
            snapshot.PreparedHash = stage.Hash;
            snapshot.CommitIntent = true;
            snapshot.ReopenPending = reopen;
            foreach (var change in plan.Ordered) change.Intent = true;
            Batch.Persist();
        }

        private void WritePreparedStage(LinkWorkbookCheckpoint snapshot, StagedWorkbook stage)
        {
            CommitStagedWorkbook(stage.Path, snapshot, ref stage.Preserve);
            stage.Path = null;
            if (XlsxLinkPackage.Hash(snapshot.Owner) != snapshot.PreparedHash)
                throw new IOException("暂存提交后摘要核对失败。");
            snapshot.LastHash = snapshot.PreparedHash;
            snapshot.CommitIntent = false;
            snapshot.Applied = true;
        }

        private void CommitReadyStage(CheckpointPlan plan, LinkWorkbookCheckpoint snapshot, StagedWorkbook stage, object original)
        {
            using (var bag = new ComBag())
            {
                object current = bag.Own(FindBook(App, snapshot.Owner));
                if (!ReferenceEquals(current, original))
                    throw new IOException((original == null ? "后台处理期间打开了目标工作簿，暂未提交：" :
                        "后台处理期间目标工作簿已关闭或重开，暂未提交：") + snapshot.Owner);
                GuardCheckpoint(snapshot, current);
                if (current == null)
                {
                    BeginStageCommit(plan, snapshot, stage, false);
                    WritePreparedStage(snapshot, stage);
                    RecordAppliedChanges(plan.Ordered);
                    return;
                }

                if (ComFormulaHost.Boolean(((dynamic)current).ReadOnly, "ReadOnly"))
                    throw new IOException("目标工作簿为只读，无法保存：" + snapshot.Owner);
                Batch.ValidateBackup(snapshot);
                ReloadOpenStage(plan, snapshot, stage, current, bag);
            }
        }

        private void ReloadOpenStage(CheckpointPlan plan, LinkWorkbookCheckpoint snapshot, StagedWorkbook stage,
            object current, ComBag bag, bool restore = false)
        {
            uint process = Marshal.IsComObject(App) ? HiddenWorkbookApplication.Identify(App).ProcessId : 0;
            object books = bag.Own(((dynamic)App).Workbooks);
            object active = bag.Own(((dynamic)App).ActiveWorkbook);
            bool targetWasActive = active == null || ReferenceEquals(active, current);
            object parking = null, reopened = null;
            bool reloadStarted = false;
            try
            {
                using (var quiet = new HostQuiet(App))
                {
                    parking = bag.Own(((dynamic)books).Add());
                    ((dynamic)parking).Activate();
                    MoveAssistantOwner(process);
                    GuardCheckpoint(snapshot, current);
                    if (!ReferenceEquals(bag.Own(FindBook(App, snapshot.Owner)), current))
                        throw new IOException("目标工作簿已重开，暂未提交：" + snapshot.Owner);
                    if (restore)
                    {
                        snapshot.ReopenPending = true;
                        Batch.Persist();
                    }
                    else BeginStageCommit(plan, snapshot, stage, true);
                    GuardCheckpoint(snapshot, current);
                    if (Convert.ToInt32(((dynamic)books).Count) < 2)
                        throw new IOException("临时空白工作簿已关闭，暂未重载：" + snapshot.Owner);
                    reloadStarted = true;
                    ((dynamic)current).Close(false);
                    Operations.Trace("前台目标已关闭以重新载入", snapshot.Owner);
                    if (bag.Own(FindBook(App, snapshot.Owner)) != null)
                        throw new IOException("目标仍在宿主中打开，暂未提交：" + snapshot.Owner);
                    if (restore) RestoreCheckpoint(snapshot, recoveringReload: true);
                    else WritePreparedStage(snapshot, stage);
                    reopened = OpenCheckpointBook(App, books, snapshot.Owner, bag);
                    if (!ReferenceEquals(bag.Own(FindBook(App, snapshot.Owner)), reopened))
                        throw new IOException("原宿主未载入已提交的目标工作簿：" + snapshot.Owner);
                    VerifyReloadedBook(snapshot, reopened, process);
                    snapshot.ReopenPending = false;
                    if (restore) Batch.Persist();
                    else
                    {
                        snapshot.Reloaded = true;
                        RecordAppliedChanges(plan.Ordered);
                    }
                    Operations.Trace("目标已在原宿主重新打开", snapshot.Owner);
                }
            }
            catch
            {
                if (reloadStarted) RecoverOpenStage(snapshot, reopened, books, process, bag);
                else snapshot.ReopenPending = false;
                throw;
            }
            finally
            {
                if (parking != null)
                    try
                    {
                        object loaded = bag.Own(FindBook(App, snapshot.Owner));
                        if (loaded == null)
                            Operations.Record("已保留临时空白簿", "目标工作簿待重新打开，请核对：" + snapshot.Owner);
                        else
                        {
                            ((dynamic)(targetWasActive ? loaded : active)).Activate();
                            MoveAssistantOwner(process);
                            ((dynamic)parking).Close(false);
                        }
                    }
                    catch (Exception error) { Operations.Trace("恢复前台窗口失败", error.ToString()); }
            }
        }

        private void MoveAssistantOwner(uint process)
        {
            if (process == 0) return;
            if (HiddenWorkbookApplication.Identify(App).ProcessId != process)
                throw new IOException("前台表格进程已变化，无法安全重载。");
            IntPtr root = LinkScanSelection.ActiveWindowRoot(App);
            IntPtr applicationWindow = new IntPtr(Convert.ToInt64(((dynamic)App).Hwnd));
            WindowRoot = AssignReloadOwner == null ? root : AssignReloadOwner(root, applicationWindow, process);
        }

        private void VerifyReloadedBook(LinkWorkbookCheckpoint snapshot, object book, uint process)
        {
            if ((process != 0 && HiddenWorkbookApplication.Identify(App).ProcessId != process) ||
                ComFormulaHost.Boolean(((dynamic)book).ReadOnly, "ReadOnly") ||
                XlsxLinkPackage.Hash(snapshot.Owner) != snapshot.LastHash)
                throw new IOException("重载后未能核对原宿主中可编辑的目标工作簿：" + snapshot.Owner);
        }

        private void RecoverOpenStage(LinkWorkbookCheckpoint snapshot, object reopened, object books, uint process, ComBag bag)
        {
            snapshot.ReopenPending = true;
            try
            {
                using (var quiet = new HostQuiet(App))
                {
                    if (reopened != null && ReferenceEquals(bag.Own(FindBook(App, snapshot.Owner)), reopened))
                    {
                        GuardCheckpoint(snapshot, reopened);
                        ((dynamic)reopened).Close(false);
                    }
                    RestoreCheckpoint(snapshot, recoveringReload: true);
                    object original = bag.Own(FindBook(App, snapshot.Owner)) ?? OpenCheckpointBook(App, books, snapshot.Owner, bag);
                    VerifyReloadedBook(snapshot, original, process);
                    snapshot.ReopenPending = false;
                    Batch.Persist();
                    Operations.Trace("已恢复并打开原工作簿", snapshot.Owner);
                }
            }
            catch (Exception error)
            {
                snapshot.ReopenPending = true;
                Operations.Trace("恢复或重开目标工作簿失败", error.ToString());
            }
        }

        private void RecordStagedChange(LinkChange change)
        {
            string detail = change.Action == LinkAction.Break ? "已断开 " + change.Old :
                "已替换 " + change.Old + " → " + (change.NewHyperlinkTarget ?? change.New);
            Operations.Record("暂存副本", detail + "（待提交）");
        }

        private void PrepareStagedPackage(CheckpointPlan plan, LinkWorkbookCheckpoint snapshot, StagedWorkbook stage,
            Action<string, string> trace)
        {
            if (plan.FirstPlans != null && plan.FirstPlans.Values.Any(step => step.Validations.Count != 0)) return;
            if (plan.HasMerge)
            {
                trace("改由宿主处理", snapshot.Owner + "；合并到已有或相同外链需要由宿主处理。");
                return;
            }
            string owner = snapshot.Owner;
            GuardCheckpoint(snapshot, null);
            stage.Path = LinkTempFileCleanup.StagePath(Path.GetDirectoryName(owner));
            try
            {
                if (XlsxLinkPackage.CopyWithHash(owner, stage.Path) != snapshot.BeforeHash)
                    throw new IOException("工作簿在暂存期间发生变化，未处理：" + owner);
                var fileLinks = plan.Ordered.Where(change => !change.IsWorksheetHyperlink).ToList();
                var replacements = fileLinks.Where(change => change.Action == LinkAction.Replace)
                    .ToDictionary(change => change.Old, change => change.New, StringComparer.OrdinalIgnoreCase);
                if (replacements.Count != 0)
                {
                    XlsxLinkPackage.Rewrite(stage.Path, owner, replacements, includeMissing: true);
                    XlsxLinkPackage.VerifyRewrite(owner, stage.Path, replacements, includeMissing: true);
                }
                var breaks = new HashSet<string>(fileLinks.Where(change => change.Action == LinkAction.Break)
                    .Select(change => change.Old), StringComparer.OrdinalIgnoreCase);
                if (breaks.Count != 0)
                {
                    var sources = new HashSet<string>(plan.Saved.Where(link => breaks.Contains(link.SourceId))
                        .Select(FormulaSource), StringComparer.OrdinalIgnoreCase);
                    LinkNameAnalysis.BreakPackage(stage.Path, owner, sources, plan.FirstPlans.Values.SelectMany(step => step.Names));
                }
                var expected = new HashSet<string>(plan.Saved.Where(link =>
                    !breaks.Contains(link.SourceId) && !replacements.ContainsKey(link.SourceId))
                    .Select(SavedSourceIdentity), XlsxLinkPackage.CanonicalPathComparer.Instance);
                expected.UnionWith(replacements.Values);
                if (!expected.SetEquals(XlsxLinkPackage.ScanReportParts(stage.Path).Select(SavedSourceIdentity)))
                    throw new IOException("暂存文件的外链清单与所选操作不一致。");
                WorksheetHyperlinkPackage.Rewrite(stage.Path, owner, plan.Ordered.Where(change => change.IsWorksheetHyperlink));
                stage.Hash = XlsxLinkPackage.Hash(stage.Path);
                stage.Ready = true;
            }
            catch (LinkPackageNeedsHostException error)
            {
                trace("改由宿主处理", owner + "；" + error.Message);
                DiscardStage(stage, trace);
            }
        }

        private IEnumerable<string> StagedCheckpointSteps(CheckpointPlan plan, LinkWorkbookCheckpoint snapshot,
            Func<bool> cancelled, CheckpointOutcome outcome, object original)
        {
            var stage = new StagedWorkbook();
            string progress = "已处理暂存副本：" + Path.GetFileName(snapshot.Owner);
            Task pending = null;
            LinkAssistantBackground worker = null;
            try
            {
                if (Batch.ScopeFolder != null || plan.Ordered.All(change => change.IsWorksheetHyperlink))
                {
                    var messages = new List<string>();
                    pending = BackgroundTask(() => PrepareStagedPackage(plan, snapshot, stage, (kind, detail) => messages.Add(kind + "：" + detail)));
                    while (!pending.IsCompleted)
                        yield return "正在核对暂存文件：" + Path.GetFileName(snapshot.Owner);
                    if (messages.Count != 0) Operations.Trace("暂存文件核对", string.Join("\r\n", messages));
                    if (pending.IsFaulted) outcome.Error = pending.Exception.GetBaseException();
                    if (cancelled()) { outcome.Cancelled = true; yield break; }
                }
                if (outcome.Error != null) { Operations.Trace("工作簿暂存异常", outcome.Error.ToString()); yield break; }
                if (stage.Ready)
                {
                    foreach (var change in plan.Ordered)
                    {
                        if (cancelled()) { outcome.Cancelled = true; yield break; }
                        RecordStagedChange(change);
                        yield return progress;
                    }
                }
                else if (StageApplicationForProbe != null)
                {
                    using (var steps = PrepareStage(plan, snapshot, StageApplicationForProbe(), stage, cancelled, Operations.Trace).GetEnumerator())
                    {
                        while (true)
                        {
                            bool more;
                            try { more = steps.MoveNext(); }
                            catch (Exception error) { outcome.Error = error; break; }
                            if (!more) break;
                            RecordStagedChange(steps.Current);
                            yield return progress;
                        }
                    }
                }
                else
                {
                    var messages = new ConcurrentQueue<string>();
                    var processed = new ConcurrentQueue<LinkChange>();
                    Action<string, string> trace = (kind, detail) => messages.Enqueue(kind + "：" + detail);
                    try
                    {
                        var identity = HiddenWorkbookApplication.Identify(App);
                        worker = background;
                        if (worker == null) throw new InvalidOperationException("无法启动独立后台表格处理。");
                        pending = worker.ExecuteStage(identity, (application, pump) =>
                        {
                            foreach (var change in PrepareStage(plan, snapshot, application, stage, () => stage.CancelRequested, trace))
                            {
                                processed.Enqueue(change);
                                if (pump != null) pump();
                            }
                        }, trace);
                    }
                    catch (Exception error) { outcome.Error = error; }
                    if (outcome.Error != null) yield break;
                    while (true)
                    {
                        bool completed = pending.IsCompleted;
                        if (!completed && !stage.CancelRequested && cancelled())
                        {
                            stage.CancelRequested = true;
                            worker.CancelWps();
                        }
                        LinkChange change;
                        if (processed.TryDequeue(out change))
                        {
                            RecordStagedChange(change);
                            yield return progress;
                        }
                        else if (completed) break;
                        else yield return "正在后台处理：" + Path.GetFileName(snapshot.Owner);
                    }
                    if (messages.Count != 0) Operations.Trace("后台工作簿记录", string.Join("\r\n", messages));
                    if (stage.CancelRequested) { outcome.Cancelled = true; yield break; }
                    if (pending.IsFaulted) outcome.Error = pending.Exception.GetBaseException();
                }

                if (outcome.Error != null)
                {
                    outcome.FailedChange = stage.CurrentChange;
                    Operations.Trace("工作簿链接处理异常", outcome.Error.ToString());
                    Operations.Record("原工作簿未提交", snapshot.Owner);
                    yield break;
                }
                if (!stage.Ready || cancelled() || stage.CancelRequested)
                {
                    outcome.Cancelled = true;
                    yield break;
                }
                try
                {
                    CommitReadyStage(plan, snapshot, stage, original);
                    outcome.Success = plan.Ordered.Count;
                    Operations.Record("工作簿已保存", snapshot.Owner);
                }
                catch (Exception error)
                {
                    outcome.Error = error;
                    Operations.Trace("工作簿暂存提交异常", error.ToString());
                }
            }
            finally
            {
                if (pending != null && !pending.IsCompleted)
                {
                    stage.CancelRequested = true;
                    if (worker != null) worker.CancelWps();
                    pending.ContinueWith(_ => DiscardStage(stage, (kind, detail) => { }), TaskScheduler.Default);
                }
                else DiscardStage(stage, Operations.Trace);
            }
        }

        private IEnumerable<string> CheckpointSteps(string owner, bool undo, Func<bool> cancelled, CheckpointOutcome outcome)
        {
            if (undo)
            {
                try
                {
                    var checkpoint = Checkpoint(owner);
                    if (checkpoint == null && Batch.Changes.Any(c => c.Owner == owner && (c.Applied || c.Intent))) throw new IOException("缺少整簿临时保护副本，无法安全回退。");
                    var restored = Batch.Changes.Where(c => c.Owner == owner && (c.Applied || c.Intent || c.EverApplied)).ToList();
                    using (var references = new ComBag())
                    {
                        object book = checkpoint != null && checkpoint.Applied && !checkpoint.ReopenPending &&
                            (checkpoint.Reloaded || restored.Any(change => change.IsWorksheetHyperlink)) ? references.Own(FindBook(App, owner)) : null;
                        if (book == null) RestoreCheckpoint(checkpoint);
                        else
                        {
                            GuardCheckpoint(checkpoint, book);
                            Batch.ValidateBackup(checkpoint);
                            ReloadOpenStage(null, checkpoint, null, book, references, restore: true);
                        }
                    }
                    foreach (var c in restored) Pair(c, true, true, null);
                    outcome.Success = restored.Count;
                }
                catch (Exception error) { outcome.Error = error; }
                yield return outcome.Error == null ? "已核对整簿回退：" + Path.GetFileName(owner) : "整簿回退待核对：" + Path.GetFileName(owner);
                yield break;
            }
            using (var bag = new ComBag())
            {
                object original = null;
                try
                {
                    original = bag.Own(FindBook(App, owner));
                    if (original != null) RequireSaved(original);
                }
                catch (Exception error) { outcome.Error = error; }
                if (outcome.Error != null) yield break;

                CheckpointPlan plan = null;
                Task preflight = BackgroundTask(() => plan = PlanCheckpoint(owner));
                while (!preflight.IsCompleted)
                {
                    if (cancelled()) outcome.Cancelled = true;
                    yield return "正在后台核对工作簿：" + Path.GetFileName(owner);
                }
                if (outcome.Cancelled || cancelled()) { outcome.Cancelled = true; yield break; }
                LinkWorkbookCheckpoint snapshot = null;
                try
                {
                    preflight.GetAwaiter().GetResult();
                    if (plan.Ordered.Count > 0) snapshot = CreateCheckpoint(owner, plan.Hash, original != null);
                }
                catch (Exception error) { outcome.Error = error; }
                if (outcome.Error != null || snapshot == null) yield break;
                yield return "链接预检完成：" + Path.GetFileName(owner);
                if (cancelled()) { outcome.Cancelled = true; yield break; }

                bool needsReload = (plan.FirstPlans != null && plan.FirstPlans.Values.Any(step => step.Validations.Count > 0)) || plan.HasMerge;
                if (Batch.ScopeFolder != null || original == null || needsReload || plan.HasWorksheetHyperlinks)
                {
                    foreach (string step in StagedCheckpointSteps(plan, snapshot, cancelled, outcome, original))
                        yield return step;
                    yield break;
                }
                try
                {
                    if (!ReferenceEquals(bag.Own(FindBook(App, owner)), original))
                        throw new IOException("目标工作簿已关闭或重开，暂未处理：" + owner);
                    GuardCheckpoint(snapshot, original);
                    if (!File.Exists(snapshot.Backup))
                    {
                        CopyOpenWorkbook(snapshot);
                        GuardCheckpoint(snapshot, original);
                    }
                }
                catch (Exception error) { outcome.Error = error; }
                if (outcome.Error != null) yield break;
                foreach (var change in plan.Ordered)
                {
                    if (cancelled()) { outcome.Cancelled = true; yield break; }
                    try
                    {
                        ApplyCheckpointChange(plan, snapshot, change, App, original, null, Operations.Trace);
                        RecordAppliedChanges(new[] { change });
                        outcome.Success++;
                        Pair(change, false, true, null);
                    }
                    catch (Exception error)
                    {
                        outcome.FailedChange = change;
                        outcome.Error = error;
                        Operations.Trace("工作簿链接处理异常", error.ToString());
                    }
                    if (outcome.Error != null) yield break;
                    yield return "已保存链接操作：" + Path.GetFileName(owner);
                }
            }
        }
    }
}
