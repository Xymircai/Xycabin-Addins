using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

namespace Excel_Iterate
{
    internal sealed partial class LinkAssistantSession
    {
        private sealed class CheckpointOutcome { internal int Success; internal bool Cancelled; internal Exception Error; }
        private int PendingChanges()
        {
            var owners = new HashSet<string>(Batch.Checkpoints.Where(c => c.NeedsRestore).Select(c => c.Owner), StringComparer.OrdinalIgnoreCase);
            return Batch.Changes.Count(c => c.Applied || c.Intent || owners.Contains(c.Owner));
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
            checkpoint = new LinkWorkbookCheckpoint { Owner = owner, BeforeHash = hash, LastHash = hash,
                Backup = Path.Combine(Path.GetDirectoryName(owner), ".EI_LinkBackup_" + Batch.Id + "_" + Guid.NewGuid().ToString("N") + ".xlsx") };
            Batch.Checkpoints.Add(checkpoint);
            if (open) CopyOpenWorkbook(checkpoint);
            Batch.Persist();
            GuardCheckpoint(checkpoint, null);
            return checkpoint;
        }

        private void CopyOpenWorkbook(LinkWorkbookCheckpoint checkpoint)
        {
            using (Measure("临时保护"))
            {
                File.Copy(checkpoint.Owner, checkpoint.Backup, false);
                Batch.ValidateBackup(checkpoint);
            }
            Operations.Trace("建立临时保护", checkpoint.Owner + "\r\n" + checkpoint.Backup);
        }

        private LinkNameAnalysis AnalyzeNames(string path)
        {
            using (Measure("整簿分析")) return LinkNameAnalysis.Read(path);
        }

        private List<LinkDefinedName> PlanBreak(LinkNameAnalysis analysis, string source)
        {
            using (Measure("名称依赖")) return analysis.Plan(source);
        }
        private static ExternalLinkInfo MissingSource(List<ExternalLinkInfo> links, string raw, bool followSave = false)
        {
            // WPS can rewrite an absolute xlPathMissing target as an ordinary
            // file relationship while saving another command in this workbook.
            string absolute = followSave ? XlsxLinkPackage.AbsoluteFileTarget(raw) : null;
            var matches = links.Where(link => absolute != null
                ? string.Equals(SavedSourceIdentity(link), absolute, StringComparison.OrdinalIgnoreCase)
                : link.IsMissingPath && string.Equals(link.RawTarget, raw, StringComparison.OrdinalIgnoreCase)).ToList();
            if (matches.Count != 1) throw new IOException("已保存的来源无法唯一识别，请重新扫描或在 WPS 编辑链接中核对：" + raw);
            return matches[0];
        }
        private static string SavedSourceIdentity(ExternalLinkInfo link)
        {
            return link.SourcePath ?? (link.IsMissingPath ? XlsxLinkPackage.AbsoluteFileTarget(link.RawTarget) : null) ?? link.RawTarget;
        }
        internal static string MatchMissingHostName(object rawNames, ExternalLinkInfo source, List<ExternalLinkInfo> links, bool allowAbsent = false)
        {
            string absolute = source.SourcePath ?? XlsxLinkPackage.AbsoluteFileTarget(source.RawTarget);
            string recorded = Uri.UnescapeDataString(source.RawTarget).Replace('/', '\\');
            if (absolute == null && (string.IsNullOrWhiteSpace(recorded) || recorded.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0))
                throw new IOException("来源缺少可核对的完整路径或文件名：" + source.RawTarget);
            if (absolute != null && links.Count(link => string.Equals(SavedSourceIdentity(link), absolute, StringComparison.OrdinalIgnoreCase)) != 1)
                throw new IOException("已保存工作簿含多个同路径来源，无法唯一匹配：" + source.RawTarget);
            string leaf = Path.GetFileName(absolute ?? recorded);
            bool uniqueLeaf = links.Count(link => string.Equals(LinkLeaf(link), leaf, StringComparison.OrdinalIgnoreCase)) == 1;
            if (absolute == null && !uniqueLeaf)
                throw new IOException("工作簿内存在同名外链，无法唯一识别来源：" + source.RawTarget);
            var matches = HostLinkNames(rawNames).Distinct(StringComparer.Ordinal).Where(name =>
            {
                string nativePath = XlsxLinkPackage.AbsoluteFileTarget(name);
                if (absolute != null && nativePath != null) return string.Equals(absolute, nativePath, StringComparison.OrdinalIgnoreCase);
                return uniqueLeaf && string.Equals(leaf, nativePath == null ? name : Path.GetFileName(nativePath), StringComparison.OrdinalIgnoreCase);
            }).ToList();
            if (allowAbsent && matches.Count == 0) return null;
            if (matches.Count != 1) throw new IOException("WPS 没有提供唯一的来源，请在「编辑链接」中核对：" + source.RawTarget);
            return matches[0];
        }
        private static string LinkLeaf(ExternalLinkInfo link)
        {
            string decoded = (link.SourcePath ?? XlsxLinkPackage.AbsoluteFileTarget(link.RawTarget)
                ?? Uri.UnescapeDataString(link.RawTarget)).Replace('/', '\\');
            return decoded.Substring(decoded.LastIndexOf('\\') + 1);
        }
        private static List<ExternalLinkInfo> VerifySavedSources(string path, LinkChange change, HashSet<string> expected)
        {
            var saved = XlsxLinkPackage.ScanReportParts(path);
            if (change.Action == LinkAction.Replace && !saved.Any(link =>
                string.Equals(link.SourcePath ?? (change.DestinationMissing && link.IsMissingPath
                    ? XlsxLinkPackage.AbsoluteFileTarget(link.RawTarget) : null), change.New, StringComparison.OrdinalIgnoreCase)))
                throw new IOException("保存后无法核对新路径。");
            if (!expected.SetEquals(saved.Select(SavedSourceIdentity)))
                throw new IOException("保存后未能确认新路径及其余链接。");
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

        private void RestoreCheckpoint(LinkWorkbookCheckpoint checkpoint)
        {
            if (checkpoint == null) return;
            if (!checkpoint.NeedsRestore && !Batch.Changes.Any(c => c.Owner == checkpoint.Owner && (c.Applied || c.Intent))) { checkpoint.Restored = true; Batch.Persist(); return; }
            string current = XlsxLinkPackage.Hash(checkpoint.Owner);
            using (var bag = new ComBag())
            {
                object book = bag.Own(FindBook(App, checkpoint.Owner));
                if (book != null && (current != checkpoint.BeforeHash || !ComFormulaHost.Boolean(((dynamic)book).Saved, "Saved")))
                    throw new IOException("工作簿仍打开，无法安全回退整簿改动：" + checkpoint.Owner);
            }
            if (checkpoint.CommitIntent && current == checkpoint.PreparedHash)
            { checkpoint.LastHash = current; checkpoint.Applied = true; foreach (var c in Batch.Changes.Where(c => c.Owner == checkpoint.Owner)) c.EverApplied = true; }
            if (current != checkpoint.BeforeHash && current != checkpoint.LastHash)
                throw new IOException("文件已变化或提交状态不明确，无法安全回退：" + checkpoint.Owner);
            if (current != checkpoint.BeforeHash)
            {
                Batch.ValidateBackup(checkpoint);
                string stage = Path.Combine(Path.GetDirectoryName(checkpoint.Owner), ".EI_LinkStage_" + Guid.NewGuid().ToString("N") + ".xlsx");
                try
                {
                    File.Copy(checkpoint.Backup, stage, false);
                    ReplaceCheckpointFile(stage, checkpoint.BeforeHash, checkpoint.Owner, current, "整簿恢复提交");
                    if (XlsxLinkPackage.Hash(checkpoint.Owner) != checkpoint.BeforeHash) throw new IOException("回退后摘要核对失败。");
                }
                finally { if (File.Exists(stage)) File.Delete(stage); }
            }
            foreach (var c in Batch.Changes.Where(c => c.Owner == checkpoint.Owner)) { c.Applied = c.Intent = false; }
            checkpoint.Applied = checkpoint.Uncertain = checkpoint.CommitIntent = false; checkpoint.Restored = true; checkpoint.LastHash = checkpoint.BeforeHash; Batch.Persist();
        }
        private sealed class CheckpointPlan
        {
            internal string Hash;
            internal List<LinkChange> Ordered;
            internal List<ExternalLinkInfo> Saved;
            internal LinkNameAnalysis Analysis;
            internal Dictionary<LinkChange, List<LinkDefinedName>> FirstPlans;
        }

        private sealed class StagedWorkbook
        {
            internal string Path, Hash;
            internal bool Ready, Preserve, AllowInitialUnsaved;
            internal volatile bool CancelRequested;
        }

        private CheckpointPlan PlanCheckpoint(string owner)
        {
            var plan = new CheckpointPlan { Hash = XlsxLinkPackage.Hash(owner), Saved = XlsxLinkPackage.ScanReportParts(owner) };
            var actual = new HashSet<string>(plan.Saved.Where(link => link.UnavailableReason == null)
                .Select(link => link.SourceId), StringComparer.OrdinalIgnoreCase);
            var changes = Batch.Changes.Where(change => change.Owner == owner).ToList();
            foreach (var change in changes.Where(change => change.Action == LinkAction.Replace))
                change.DestinationMissing = ValidateReplacementTarget(change.New);
            foreach (var change in changes.Where(change => change.IsMissingPath))
                MissingSource(plan.Saved, change.Old);
            if (changes.Any(change => !actual.Contains(change.Old)))
                throw new IOException("链接来源已变化，请重新扫描：" + owner);
            plan.Ordered = LinkBatch.Order(changes.Where(change => change.Action == LinkAction.Replace), actual, false);
            var breaks = changes.Where(change => change.Action == LinkAction.Break).ToList();
            plan.Ordered.AddRange(breaks);
            if (breaks.Count == 0) return plan;
            plan.Analysis = AnalyzeNames(owner);
            plan.FirstPlans = new Dictionary<LinkChange, List<LinkDefinedName>>();
            foreach (var change in breaks)
            {
                var source = change.IsMissingPath ? MissingSource(plan.Saved, change.Old) : null;
                plan.FirstPlans.Add(change, PlanBreak(plan.Analysis, source == null ? change.Old : XlsxLinkPackage.Resolve(owner, source.RawTarget)));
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

        private void ApplyCheckpointChange(CheckpointPlan plan, LinkWorkbookCheckpoint snapshot, LinkChange change,
            object application, object work, StagedWorkbook stage, Action<string, string> trace)
        {
            if (stage == null) GuardCheckpoint(snapshot, work);
            else GuardStage(stage, work);
            string path = stage == null ? snapshot.Owner : stage.Path;
            var saved = plan.Saved;
            var expected = new HashSet<string>(saved.Select(SavedSourceIdentity), StringComparer.OrdinalIgnoreCase);
            string sourceName;
            string formulaSource = change.Old;
            var missingSource = change.IsMissingPath ? MissingSource(saved, change.Old, followSave: true) : null;
            if (missingSource != null)
            {
                sourceName = MatchMissingHostName((object)((dynamic)work).LinkSources(1), missingSource, saved);
                expected.Remove(SavedSourceIdentity(missingSource));
                formulaSource = missingSource.SourcePath ?? XlsxLinkPackage.Resolve(path, missingSource.RawTarget);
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
            if (!breaking)
            {
                change.DestinationMissing = ValidateReplacementTarget(change.New);
                if (!expected.Add(change.New)) throw new IOException("新链接与另一来源冲突，已停止该工作簿：" + change.New);
            }
            LinkNameAnalysis before = null;
            if (breaking || change.DestinationMissing)
            {
                if (plan.Analysis == null || !plan.Analysis.CanReuseAt(path))
                {
                    plan.Analysis = AnalyzeNames(path);
                    plan.FirstPlans = null;
                }
                before = plan.Analysis;
            }

            List<LinkDefinedName> namePlan = null;
            using (var nameReferences = new ComBag())
            {
                List<object> nativeNames = null;
                if (breaking)
                {
                    if (plan.FirstPlans == null || !plan.FirstPlans.TryGetValue(change, out namePlan))
                        namePlan = PlanBreak(before, formulaSource);
                    string nativePath = missingSource == null ? null : XlsxLinkPackage.AbsoluteFileTarget(sourceName);
                    using (Measure("核对宿主名称"))
                        nativeNames = before.NativeNames(work, namePlan, nameReferences, nativePath, formulaSource);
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
                        if (namePlan.Count > 0) trace("清理来源名称", change.Old + "；" + namePlan.Count + " 个未使用名称");
                        // The last name can remove the native link. Match fresh names
                        // independently of the on-disk package until after Save.
                        object current = ((dynamic)work).LinkSources(1);
                        string currentName;
                        if (missingSource != null)
                            currentName = MatchMissingHostName(current, missingSource, saved, allowAbsent: namePlan.Count > 0);
                        else
                        {
                            var names = ParseHostSources(current, path, saved)
                                .Where(item => string.Equals(item.Path, formulaSource, StringComparison.OrdinalIgnoreCase))
                                .Select(item => item.Name).Distinct(StringComparer.Ordinal).ToList();
                            if (names.Count > 1) throw new IOException("清理名称后宿主来源不唯一。");
                            currentName = names.SingleOrDefault();
                        }
                        if (currentName != null)
                        {
                            trace("调用BreakLink", "Name=" + currentName + "；Type=1");
                            using (Measure("调用宿主")) ((dynamic)work).BreakLink(currentName, 1);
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
                if (namePlan != null) before.Verify(plan.Analysis, formulaSource, namePlan);
                else if (before != null) before.VerifyReplacement(plan.Analysis, formulaSource, change.New);
            }
            plan.FirstPlans = null;
        }

        private IEnumerable<string> PrepareStage(CheckpointPlan plan, LinkWorkbookCheckpoint snapshot, object application,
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
                    stage.Path = Path.Combine(Path.GetDirectoryName(owner), ".EI_LinkStage_" + Guid.NewGuid().ToString("N") + ".xlsx");
                    File.Copy(owner, stage.Path, false);
                    dynamic books = bag.Own(((dynamic)application).Workbooks);
                    using (var quiet = new HostQuiet(application))
                    using (Measure("打开暂存簿")) work = bag.Own(books.Open(stage.Path, 0, false));
                    if (work == null || !string.Equals(Path.GetFullPath(Convert.ToString(((dynamic)work).FullName)), stage.Path, StringComparison.OrdinalIgnoreCase))
                        throw new IOException("后台宿主返回的工作簿身份与本次暂存副本不符。");
                    owned = true;
                    stage.Hash = XlsxLinkPackage.Hash(stage.Path);
                    if (stage.Hash != snapshot.BeforeHash)
                        throw new IOException("暂存工作簿与预检时的原文件摘要不符：" + stage.Path);
                    // Some versions mark a freshly opened file dirty before any command.
                    // Only the owned hidden host may carry that initial state into its first save.
                    stage.AllowInitialUnsaved = StageApplicationForProbe == null &&
                        !ComFormulaHost.Boolean(((dynamic)work).Saved, "Saved");
                    if (stage.AllowInitialUnsaved)
                        trace("宿主打开暂存簿后标记待保存", Path.GetFileName(owner));
                    foreach (var change in plan.Ordered)
                    {
                        if (cancelled()) yield break;
                        ApplyCheckpointChange(plan, snapshot, change, application, work, stage, trace);
                        yield return "已处理暂存副本：" + Path.GetFileName(owner);
                    }
                    if (cancelled()) yield break;
                    GuardStage(stage, work);
                    ((dynamic)work).Close(false);
                    owned = false;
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

        private IEnumerable<string> ClosedCheckpointSteps(CheckpointPlan plan, LinkWorkbookCheckpoint snapshot,
            Func<bool> cancelled, CheckpointOutcome outcome)
        {
            var stage = new StagedWorkbook();
            Task pending = null;
            try
            {
                if (StageApplicationForProbe != null)
                {
                    using (var steps = PrepareStage(plan, snapshot, StageApplicationForProbe(), stage, cancelled, Operations.Trace).GetEnumerator())
                    {
                        while (true)
                        {
                            bool more;
                            try { more = steps.MoveNext(); }
                            catch (Exception error) { outcome.Error = error; break; }
                            if (!more) break;
                            yield return steps.Current;
                        }
                    }
                }
                else
                {
                    var messages = new List<string>();
                    Action<string, string> trace = (kind, detail) => messages.Add(kind + "：" + detail);
                    try
                    {
                        var identity = HiddenWorkbookApplication.Identify(App);
                        var worker = background;
                        if (worker == null) throw new InvalidOperationException("无法启动独立后台表格处理。");
                        pending = worker.Execute(() =>
                        {
                            object application = worker.StageApplication(identity, trace);
                            foreach (string step in PrepareStage(plan, snapshot, application, stage, () => stage.CancelRequested, trace)) { }
                        });
                    }
                    catch (Exception error) { outcome.Error = error; }
                    if (outcome.Error != null) yield break;
                    while (!pending.IsCompleted)
                    {
                        if (cancelled()) stage.CancelRequested = true;
                        yield return "正在后台处理：" + Path.GetFileName(snapshot.Owner);
                    }
                    if (messages.Count != 0) Operations.Trace("后台工作簿记录", string.Join("\r\n", messages));
                    if (pending.IsFaulted) outcome.Error = pending.Exception.GetBaseException();
                }

                if (outcome.Error != null)
                {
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
                    using (var bag = new ComBag())
                        if (bag.Own(FindBook(App, snapshot.Owner)) != null)
                            throw new IOException("后台处理期间打开了目标工作簿。请关闭该工作簿后重试：" + snapshot.Owner);
                    GuardCheckpoint(snapshot, null);
                    snapshot.PreparedHash = stage.Hash;
                    snapshot.CommitIntent = true;
                    foreach (var change in plan.Ordered) change.Intent = true;
                    Batch.Persist();
                    CommitStagedWorkbook(stage.Path, snapshot, ref stage.Preserve);
                    stage.Path = null;
                    if (XlsxLinkPackage.Hash(snapshot.Owner) != snapshot.PreparedHash)
                        throw new IOException("暂存提交后摘要核对失败。");
                    snapshot.LastHash = snapshot.PreparedHash;
                    snapshot.CommitIntent = false;
                    snapshot.Applied = true;
                    RecordAppliedChanges(plan.Ordered);
                    outcome.Success = plan.Ordered.Count;
                    foreach (var change in plan.Ordered) Pair(change, false, true, null);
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
                    RestoreCheckpoint(checkpoint);
                    foreach (var c in restored) Pair(c, true, true, null);
                    outcome.Success = restored.Count;
                }
                catch (Exception error) { outcome.Error = error; }
                yield return outcome.Error == null ? "已核对整簿回退：" + Path.GetFileName(owner) : "整簿回退待核对：" + Path.GetFileName(owner);
                yield break;
            }
            bool open = false;
            try
            {
                using (var bag = new ComBag())
                {
                    var book = bag.Own(FindBook(App, owner));
                    open = book != null;
                    if (open) RequireSaved(book);
                }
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
                if (plan.Ordered.Count > 0) snapshot = CreateCheckpoint(owner, plan.Hash, open);
            }
            catch (Exception error) { outcome.Error = error; }
            if (outcome.Error != null || snapshot == null) yield break;
            yield return "链接预检完成：" + Path.GetFileName(owner);
            if (cancelled()) { outcome.Cancelled = true; yield break; }

            using (var bag = new ComBag())
            {
                object original = bag.Own(FindBook(App, owner));
                if (original == null)
                {
                    foreach (string step in ClosedCheckpointSteps(plan, snapshot, cancelled, outcome))
                        yield return step;
                    yield break;
                }
                try
                {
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
