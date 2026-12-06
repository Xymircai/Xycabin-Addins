using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace Excel_Iterate
{
    internal enum OrganizeNameFilterMode
    {
        None = 0,
        KeepOnly = 1,
        DeleteOnly = 2
    }

    internal sealed class OrganizeCellReadResult
    {
        internal string WorkbookPath, SheetName, Address;
        internal int TotalCells, BlankCells, ErrorCells;
        internal List<string> OrderedNames = new List<string>();
        internal HashSet<string> NameSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        internal string SourceLabel
        {
            get
            {
                string bookName = string.IsNullOrEmpty(WorkbookPath) ? "工作簿" : Path.GetFileName(WorkbookPath);
                if (string.IsNullOrEmpty(bookName)) bookName = WorkbookPath;
                return bookName + "!" + SheetName + "!" + Address;
            }
        }

        internal string SummaryText
        {
            get
            {
                if (OrderedNames.Count == 0)
                    return "已读取 " + SheetName + "!" + Address + "（共 " + TotalCells + " 格）：未发现有效文件名称。";
                int sampleCount = Math.Min(6, OrderedNames.Count);
                string sample = string.Join("、", OrderedNames.Take(sampleCount).ToArray());
                if (OrderedNames.Count > sampleCount) sample += " 等";
                var extra = new List<string>();
                if (BlankCells > 0) extra.Add("空白 " + BlankCells + " 格");
                if (ErrorCells > 0) extra.Add("错误 " + ErrorCells + " 格");
                string note = extra.Count == 0 ? "" : "；已忽略" + string.Join("、", extra.ToArray());
                return "已读取 " + SheetName + "!" + Address + "：共 " + OrderedNames.Count + " 个名称（" + sample + "）" + note + "。";
            }
        }
    }

    internal sealed class OrganizeOptions
    {
        internal bool Replace, Classify, Filter;
        internal HashSet<string> Types = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        internal OrganizeNameFilterMode NameFilterMode;
        internal HashSet<string> CellNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        internal string CellSourceSummary, SourceWorkbookPath;
    }

    internal sealed class OrganizeGroup
    {
        internal string Target; internal FileSnapshot Winner;
        internal List<FileSnapshot> Backups = new List<FileSnapshot>();
    }

    internal sealed class OrganizePlan
    {
        internal string Root, BackupRoot, CellSourceSummary;
        internal OrganizeNameFilterMode NameFilterMode;
        internal List<OrganizeGroup> Groups = new List<OrganizeGroup>();
        internal List<FileSnapshot> Recycle = new List<FileSnapshot>();
        internal List<string> Notes = new List<string>();
        internal List<BatchDirectory> OriginalDirectories=new List<BatchDirectory>();
        internal List<string> ProtectedDirectories=new List<string>();
        internal string Confirmation
        {
            get
            {
                var lines=new StringBuilder();
                int moved = Groups.Count(g=>!string.Equals(g.Winner.Path,g.Target,StringComparison.OrdinalIgnoreCase));
                int backups = Groups.Sum(g=>g.Backups.Count);
                if (NameFilterMode == OrganizeNameFilterMode.KeepOnly)
                    lines.AppendLine("保留"+Groups.Count+"项；移动"+moved+"项；同名备份"+backups+"项；非名单暂存移除"+Recycle.Count+"项。");
                else if (NameFilterMode == OrganizeNameFilterMode.DeleteOnly)
                    lines.AppendLine("保留"+Groups.Count+"项；移动"+moved+"项；同名备份"+backups+"项；命中名单暂存删除"+Recycle.Count+"项。");
                else
                    lines.AppendLine("移动"+moved+"项；同名备份"+backups+"项；未选类型暂存"+Recycle.Count+"项。");
                lines.AppendLine("确认操作将回收以下原目录及剩余内容：");
                if(OriginalDirectories.Count==0)lines.AppendLine("无原目录需要回收");
                else foreach(var dir in OriginalDirectories)lines.AppendLine(dir.Path);
                return lines.ToString().TrimEnd('\r','\n');
            }
        }
        internal string Preview
        {
            get
            {
                var lines = new StringBuilder();
                int moved = Groups.Count(g => !string.Equals(g.Winner.Path, g.Target, StringComparison.OrdinalIgnoreCase));
                int backups = Groups.Sum(g => g.Backups.Count);
                if (NameFilterMode != OrganizeNameFilterMode.None)
                {
                    string modeText = NameFilterMode == OrganizeNameFilterMode.KeepOnly ? "仅保留匹配文件" : "仅删除匹配文件";
                    lines.AppendLine("单元格名称筛选（" + modeText + "）：" + (string.IsNullOrEmpty(CellSourceSummary) ? "" : CellSourceSummary));
                    lines.AppendLine("保留 " + Groups.Count + " 项；移动 " + moved + " 项；同名备份 " + backups + " 项；" + (NameFilterMode == OrganizeNameFilterMode.KeepOnly ? "非名单暂存移除 " : "命中名单暂存删除 ") + Recycle.Count + " 项。");
                }
                else
                {
                    lines.AppendLine("移动 " + moved + " 项；同名备份 " + backups + " 项；未选类型暂存 " + Recycle.Count + " 项。");
                }
                foreach (var group in Groups) { lines.AppendLine("保留/移动：" + group.Winner.Path + " → " + group.Target); foreach (var item in group.Backups) lines.AppendLine("同名备份：" + item.Path); }
                foreach (var item in Recycle) lines.AppendLine((NameFilterMode == OrganizeNameFilterMode.DeleteOnly ? "暂存待删（确认后回收）：" : NameFilterMode == OrganizeNameFilterMode.KeepOnly ? "暂存移除（确认后回收）：" : "暂存到备份：") + item.Path);
                foreach (string note in Notes) lines.AppendLine(note);
                if (Groups.Any(g => g.Backups.Count > 0) || Recycle.Count > 0) lines.AppendLine("备份目录：" + BackupRoot);
                lines.AppendLine("执行后原目录暂时保留；取消还原文件并移除新建分类目录。确认操作将回收以下原目录及剩余内容：");
                foreach(var dir in OriginalDirectories)lines.AppendLine(dir.Path);
                return lines.ToString();
            }
        }
    }

    internal static class FileOrganizer
    {
        internal static OrganizeCellReadResult ExtractCellNames(IEnumerable<LinkPathCell> cells, string workbookPath, string sheetName, string address)
        {
            string normalizedAddress = LinkPathArea.Parse(address).Address;
            var result = new OrganizeCellReadResult
            {
                WorkbookPath = workbookPath ?? "",
                SheetName = sheetName ?? "",
                Address = normalizedAddress
            };
            if (cells == null) return result;
            foreach (LinkPathCell cell in cells)
            {
                if (cell == null) continue;
                result.TotalCells++;
                if (cell.IsError) { result.ErrorCells++; continue; }
                string value = LinkPathList.Normalize(cell.Text);
                if (value.Length == 0) { result.BlankCells++; continue; }
                if (result.NameSet.Add(value)) result.OrderedNames.Add(value);
            }
            return result;
        }

        internal static OrganizeCellReadResult ReadCellNames(object application, string workbookPath, string sheetName, string address)
        {
            using (var host = new LinkPathWorkbook(application, workbookPath))
            {
                List<LinkPathCell> cells = host.ReadCells(sheetName, address);
                return ExtractCellNames(cells, host.FullPath, sheetName, address);
            }
        }

        internal static bool MatchesCellNames(FileSnapshot file, ICollection<string> cellNames)
        {
            if (file == null || cellNames == null || cellNames.Count == 0) return false;
            if (cellNames.Contains(file.Name)) return true;
            string stem = Path.GetFileNameWithoutExtension(file.Name);
            return !string.IsNullOrEmpty(stem) && cellNames.Contains(stem);
        }

        internal static OrganizePlan Plan(string folder, OrganizeOptions options)
        {
            options = options ?? new OrganizeOptions();
            var plan = new OrganizePlan
            {
                Root = FilePaths.Folder(folder),
                NameFilterMode = options.NameFilterMode,
                CellSourceSummary = options.CellSourceSummary
            };
            if (options.Filter && options.Types.Count == 0) throw new InvalidOperationException("启用类型筛选后，请至少勾选一种文件类型。");
            if (options.NameFilterMode != OrganizeNameFilterMode.None && (options.CellNames == null || options.CellNames.Count == 0))
                throw new InvalidOperationException("启用单元格名称筛选后，请先读取包含有效文件名称的单元格区域。");
            var files = FilePaths.Scan(plan.Root, true, plan.Notes);
            string protectedWorkbook = null;
            if (!string.IsNullOrWhiteSpace(options.SourceWorkbookPath))
            {
                try { if (Path.IsPathRooted(options.SourceWorkbookPath)) protectedWorkbook = Path.GetFullPath(options.SourceWorkbookPath); }
                catch { }
            }
            if (protectedWorkbook != null)
            {
                var sameBook = files.Where(f => string.Equals(f.Path, protectedWorkbook, StringComparison.OrdinalIgnoreCase)).ToList();
                if (sameBook.Count > 0)
                {
                    foreach (var own in sameBook) plan.Notes.Add("跳过当前名单工作簿：" + own.Path);
                    files = files.Except(sameBook).ToList();
                }
            }
            plan.Recycle = files.Where(delegate(FileSnapshot f)
            {
                if (options.Filter && !options.Types.Contains(FilePaths.Extension(f.Path))) return true;
                if (options.NameFilterMode == OrganizeNameFilterMode.KeepOnly) return !MatchesCellNames(f, options.CellNames);
                if (options.NameFilterMode == OrganizeNameFilterMode.DeleteOnly) return MatchesCellNames(f, options.CellNames);
                return false;
            }).ToList();
            files = files.Except(plan.Recycle).ToList();
            Func<FileSnapshot, string> target = f => Path.Combine(options.Classify ? Path.Combine(plan.Root, FilePaths.Extension(f.Path).Length == 0 ? "无扩展名" : FilePaths.Extension(f.Path)) : plan.Root, f.Name);
            var reserved = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            // Reserve all original names even when an earlier operation may move them away.
            foreach (var file in files) reserved.Add(file.Path);
            foreach (var file in plan.Recycle) reserved.Add(file.Path);
            if (!options.Replace)
            {
                foreach (var file in files.OrderBy(f => string.Equals(f.Path, target(f), StringComparison.OrdinalIgnoreCase) ? 0 : 1).ThenBy(f => f.Path, StringComparer.OrdinalIgnoreCase))
                {
                    string dest = target(file), basis = dest; int n = 0;
                    if (!string.Equals(file.Path, dest, StringComparison.OrdinalIgnoreCase))
                        while (reserved.Contains(dest) || File.Exists(dest) || Directory.Exists(dest)) dest = Path.Combine(Path.GetDirectoryName(basis), Path.GetFileNameWithoutExtension(basis) + "（" + (++n) + "）" + Path.GetExtension(basis));
                    reserved.Add(dest); plan.Groups.Add(new OrganizeGroup { Winner = file, Target = dest });
                }
            }
            else foreach (var group in files.GroupBy(target, StringComparer.OrdinalIgnoreCase))
            {
                var ordered = group.OrderByDescending(f => f.Modified).ThenBy(f => string.Equals(f.Path, group.Key, StringComparison.OrdinalIgnoreCase) ? 0 : 1).ThenBy(f => f.Path, StringComparer.OrdinalIgnoreCase).ToList();
                plan.Groups.Add(new OrganizeGroup { Target = group.Key, Winner = ordered[0], Backups = ordered.Skip(1).ToList() });
            }
            plan.BackupRoot = Path.Combine(plan.Root,"备份",".EI_Backup_"+Guid.NewGuid().ToString("N"));
            plan.ProtectedDirectories.Add(Path.Combine(plan.Root,"备份"));
            plan.ProtectedDirectories.AddRange(plan.Groups.Select(g=>Path.GetDirectoryName(g.Target)).Where(p=>!string.Equals(p,plan.Root,StringComparison.OrdinalIgnoreCase)).Distinct(StringComparer.OrdinalIgnoreCase));
            foreach(string dir in Directory.GetDirectories(plan.Root).OrderBy(p=>p,StringComparer.OrdinalIgnoreCase))
            {
                if(plan.ProtectedDirectories.Contains(dir,StringComparer.OrdinalIgnoreCase))continue;
                if((File.GetAttributes(dir)&FileAttributes.ReparsePoint)!=0){plan.Notes.Add("目录联接保留，不加入确认回收："+dir);continue;}
                plan.OriginalDirectories.Add(BatchDirectory.Read(dir));
            }
            return plan;
        }
        internal static FileOperationResult Execute(OrganizePlan plan, Action<string> recycle, Func<bool> cancelled, Action<string> progress, Action<string,string> move)
        {
            var result = new FileOperationResult(); move = move ?? FilePaths.Move;
            foreach(var dir in plan.OriginalDirectories)dir.Verify();
            var batch=OperationBatch.Create(plan.Root,"Organize");result.Batch=batch;result.RecoveryPath=batch.Journal;
            batch.OriginalDirectories=plan.OriginalDirectories;batch.ProtectedDirectories=plan.ProtectedDirectories;
            batch.BackupRoot=plan.BackupRoot;batch.BackupContainerCreated=!Directory.Exists(Path.Combine(plan.Root,"备份"));batch.Persist();
            foreach (string note in plan.Notes) { result.Skipped++; result.Log.AppendLine(note); }
            foreach (var item in plan.Recycle)
            {
                if (cancelled()) { result.Cancelled = true; break; }
                string stagePrefix = plan.NameFilterMode == OrganizeNameFilterMode.DeleteOnly ? "暂存待删文件：" :
                    plan.NameFilterMode == OrganizeNameFilterMode.KeepOnly ? "暂存非名单文件：" : "暂存未选类型：";
                try { item.Verify();progress(stagePrefix+item.Name);string target=Path.Combine(plan.BackupRoot,item.Path.Substring(plan.Root.TrimEnd('\\').Length+1));batch.Move(batch.Track(item),target,move);result.Success++;result.Record(item.Path,"已暂存："+target); }
                catch (Exception ex) { result.Failed++; result.Record(item.Path, "暂存失败，原文件保留：" + ex.Message); }
            }
            foreach (var group in plan.Groups)
            {
                if (cancelled()) { result.Cancelled = true; break; }
                try
                {
                    progress("整理：" + group.Winner.Name); group.Winner.Verify(); foreach (var loser in group.Backups) loser.Verify();
                    FilePaths.CheckAncestors(group.Target);
                    if (Directory.Exists(group.Target)) throw new IOException("目标被文件夹占用：" + group.Target);
                    foreach (var loser in group.Backups)
                    {
                        if (cancelled()) throw new OperationCanceledException("取消同名处理；已备份文件见日志。");
                        string backup = Path.Combine(plan.BackupRoot,loser.Path.Substring(plan.Root.TrimEnd('\\').Length+1));
                        batch.Move(batch.Track(loser),backup,move); result.Success++; result.Record(loser.Path, "同名文件已备份：" + backup);
                    }
                    if (cancelled()) throw new OperationCanceledException("已取消；已备份文件见日志。");
                    if (string.Equals(group.Winner.Path, group.Target, StringComparison.OrdinalIgnoreCase)) { result.Skipped++; result.Record(group.Winner.Path, "已在目标位置，保留"); continue; }
                    batch.Move(batch.Track(group.Winner),group.Target,move);
                    result.Success++; result.Record(group.Winner.Path, "已移动：" + group.Target);
                }
                catch (OperationCanceledException ex) { result.Cancelled = true; result.Record(group.Winner.Path, "本组取消，未移动保留文件：" + ex.Message); break; }
                catch (Exception ex) { result.Failed++; result.Record(group.Winner.Path, "本组未完成，不覆盖现有目标：" + ex.Message); }
            }
            if(cancelled())result.Cancelled=true;
            batch.Log(result.Text);batch.State="Completed";batch.Persist();
            if(result.Cancelled) {var undo=batch.Undo(move);result.RecoveryIncomplete=undo.RecoveryIncomplete;result.Log.AppendLine(undo.Text);result.Success=0;}
            return result;
        }
    }
}
