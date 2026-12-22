using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

namespace Excel_Iterate
{
    // Commit only an already closed and verified staging file. File.Replace
    // captures the displaced target as the recovery file in the same operation.
    internal static class MigrationOutputTransaction
    {
        internal static string Commit(string stage, string target, string expectedHash, string batch, out string verified)
        {
            stage = Path.GetFullPath(stage); target = Path.GetFullPath(target);
            if (string.Equals(stage, target, StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(Path.GetDirectoryName(stage), Path.GetDirectoryName(target), StringComparison.OrdinalIgnoreCase))
                throw new IOException("临时文件必须与目标位于同一目录，且不能是目标本身。");
            if (string.IsNullOrEmpty(batch) || batch != Path.GetFileName(batch) || batch == "." || batch == "..")
                throw new IOException("备份批次标识无效。");
            PlainPath(target); PlainPath(stage);
            if (DataMigrationHost.Digest(target) != expectedHash) throw new IOException("目标文件在预检后已变化，请重新预检。");
            // Fail before commit on ordinary sharing/read-only errors. There is
            // no delete-then-move fallback when atomic replacement is unavailable.
            using (File.Open(target, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { }
            verified = DataMigrationHost.Digest(stage);
            string directory = Path.Combine(Path.GetDirectoryName(target), "复制备份", batch);
            PlainPath(directory); Directory.CreateDirectory(directory); PlainPath(directory);
            string backup = Path.Combine(directory, Path.GetFileName(target));
            if (File.Exists(backup) || Directory.Exists(backup)) throw new IOException("备份文件已存在，未覆盖目标：" + backup);
            // Recheck after directory creation and immediately before the switch.
            if (DataMigrationHost.Digest(target) != expectedHash) throw new IOException("目标文件在提交前已变化，请重新预检。");
            File.Replace(stage, target, backup, false);
            try
            {
                if (DataMigrationHost.Digest(backup) != expectedHash) throw new IOException("提交期间目标发生并发变化。");
                if (DataMigrationHost.Digest(target) != verified) throw new IOException("替换后目标摘要与已校验内容不一致。");
            }
            catch (Exception error)
            {
                // Restore only our own installed bytes. A subsequent external
                // writer must never be overwritten by a speculative rollback.
                try
                {
                    if (DataMigrationHost.Digest(target) != verified)
                        throw new IOException("目标已被其他程序改变，未自动回滚；恢复文件：" + backup);
                    string failed = Path.Combine(directory, "未交付_" + Guid.NewGuid().ToString("N") + Path.GetExtension(target));
                    File.Replace(backup, target, failed, false);
                }
                catch (Exception rollback) { throw new IOException("提交核验失败；恢复文件位于 " + directory + "。" + rollback.Message, error); }
                throw new IOException("提交核验失败，已恢复替换前目标。", error);
            }
            return backup;
        }
        // Put a migration backup back in place. The migrated version is moved
        // next to the backup instead of being discarded, and nothing happens
        // unless the target still holds exactly the bytes the migration wrote.
        internal static string Restore(string target, string backup, string expectedCurrentHash)
        {
            target = Path.GetFullPath(target); backup = Path.GetFullPath(backup);
            PlainPath(target); PlainPath(backup);
            if (!File.Exists(backup)) throw new IOException("找不到备份文件：" + backup);
            if (!File.Exists(target)) throw new IOException("目标文件不存在：" + target);
            if (DataMigrationHost.Digest(target) != expectedCurrentHash) throw new IOException("复制后该文件又被修改过，未还原；备份位于：" + backup);
            try { using (File.Open(target, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { } }
            catch (IOException) { throw new IOException("文件正在被使用，请先在 WPS 中关闭后再还原。"); }
            catch (UnauthorizedAccessException) { throw new IOException("文件为只读或没有写入权限，未还原。"); }
            string original = DataMigrationHost.Digest(backup);
            string stage = Path.Combine(Path.GetDirectoryName(target), ".xy-migration-restore-" + Guid.NewGuid().ToString("N") + Path.GetExtension(target));
            string displaced = Path.Combine(Path.GetDirectoryName(backup), "还原前_" + Guid.NewGuid().ToString("N").Substring(0, 8) + "_" + Path.GetFileName(target));
            bool sameVolume = string.Equals(Path.GetPathRoot(target), Path.GetPathRoot(backup), StringComparison.OrdinalIgnoreCase);
            string localDisplaced = sameVolume ? displaced : Path.Combine(Path.GetDirectoryName(target), ".xy-migration-displaced-" + Guid.NewGuid().ToString("N") + Path.GetExtension(target));
            File.Copy(backup, stage, false);
            try
            {
                if (DataMigrationHost.Digest(stage) != original) throw new IOException("复制备份时内容不一致，未还原。");
                if (DataMigrationHost.Digest(target) != expectedCurrentHash) throw new IOException("还原前文件发生变化，未还原。");
                File.Replace(stage, target, localDisplaced, false);
            }
            catch
            {
                try { if (File.Exists(stage)) File.Delete(stage); } catch { }
                throw;
            }
            if (!sameVolume)
            {
                try
                {
                    PlainPath(displaced);
                    File.Copy(localDisplaced, displaced, false);
                    if (DataMigrationHost.Digest(displaced) != expectedCurrentHash) throw new IOException("保存还原前版本核验失败。");
                    File.SetAttributes(localDisplaced, FileAttributes.Normal);
                    File.Delete(localDisplaced);
                }
                catch { displaced = localDisplaced; }
            }
            if (DataMigrationHost.Digest(target) != original) throw new IOException("还原后内容与备份不一致；复制后的版本保存在：" + displaced);
            return displaced;
        }
        // Copy verified temporary backups into a user-chosen folder, verify every
        // copied file's SHA-256, and only then remove the temporary backups and
        // their empty auto-created "复制备份" folders.
        internal static Dictionary<string, string> RelocateBackups(
            IEnumerable<KeyValuePair<string, string>> targetAndTempBackups,
            string destinationFolder)
        {
            if (string.IsNullOrWhiteSpace(destinationFolder))
                throw new IOException("未选择有效的备份保存文件夹。");
            string destDir = Path.GetFullPath(destinationFolder.Trim());
            PlainPath(destDir);
            Directory.CreateDirectory(destDir);
            PlainPath(destDir);

            var items = new List<KeyValuePair<string, string>>();
            var seenTemp = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var protectedTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var pair in targetAndTempBackups)
            {
                if (string.IsNullOrEmpty(pair.Key) || string.IsNullOrEmpty(pair.Value)) continue;
                string targetFull = Path.GetFullPath(pair.Key);
                string tempFull = Path.GetFullPath(pair.Value);
                protectedTargets.Add(targetFull);
                if (!File.Exists(tempFull) || !seenTemp.Add(tempFull)) continue;
                items.Add(new KeyValuePair<string, string>(targetFull, tempFull));
            }
            var relocated = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (items.Count == 0) return relocated;

            var created = new List<string>();
            var reserved = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            string stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture);
            try
            {
                foreach (var pair in items)
                {
                    PlainPath(pair.Value);
                    string expectedHash = DataMigrationHost.Digest(pair.Value);
                    string destPath = UniqueBackupPath(destDir, Path.GetFileName(pair.Key), stamp, protectedTargets, reserved);
                    PlainPath(destPath);
                    File.Copy(pair.Value, destPath, false);
                    created.Add(destPath);
                    if (DataMigrationHost.Digest(destPath) != expectedHash)
                        throw new IOException("保存备份后文件内容核验不一致：" + destPath);
                    relocated[pair.Value] = destPath;
                }
            }
            catch
            {
                foreach (string file in created)
                    try { if (File.Exists(file)) { File.SetAttributes(file, FileAttributes.Normal); File.Delete(file); } } catch { }
                throw;
            }
            DeleteBackups(relocated.Keys);
            return relocated;
        }
        private static string UniqueBackupPath(string destDir, string fileName, string stamp, HashSet<string> protectedTargets, HashSet<string> reserved)
        {
            string direct = Path.Combine(destDir, fileName);
            if (!File.Exists(direct) && !Directory.Exists(direct) && !protectedTargets.Contains(direct) && reserved.Add(direct))
                return direct;
            string stem = Path.GetFileNameWithoutExtension(fileName);
            string ext = Path.GetExtension(fileName);
            string stamped = Path.Combine(destDir, stem + "_备份_" + stamp + ext);
            if (!File.Exists(stamped) && !Directory.Exists(stamped) && !protectedTargets.Contains(stamped) && reserved.Add(stamped))
                return stamped;
            for (int n = 2; ; n++)
            {
                string numbered = Path.Combine(destDir, stem + "_备份_" + stamp + " (" + n + ")" + ext);
                if (!File.Exists(numbered) && !Directory.Exists(numbered) && !protectedTargets.Contains(numbered) && reserved.Add(numbered))
                    return numbered;
            }
        }
        // Permanently delete backup files this window created, then remove
        // auto-created batch / "复制备份" folders when they end up empty.
        // User-chosen folders are never deleted.
        internal static void DeleteBackups(IEnumerable<string> files)
        {
            var folders = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string file in files)
            {
                string full = Path.GetFullPath(file);
                PlainPath(full);
                if (File.Exists(full)) { File.SetAttributes(full, FileAttributes.Normal); File.Delete(full); }
                folders.Add(Path.GetDirectoryName(full));
            }
            foreach (string batch in folders)
            {
                string root = Path.GetDirectoryName(batch);
                bool ownedRoot = string.Equals(Path.GetFileName(root), "复制备份", StringComparison.Ordinal)
                    || string.Equals(Path.GetFileName(root), "迁移备份", StringComparison.Ordinal);
                if (ownedRoot && Directory.Exists(batch) && !Directory.EnumerateFileSystemEntries(batch).Any()) Directory.Delete(batch);
                if (ownedRoot && Directory.Exists(root) && !Directory.EnumerateFileSystemEntries(root).Any()) Directory.Delete(root);
            }
        }
        private static void PlainPath(string path)
        {
            for (string current = path; !string.IsNullOrEmpty(current); current = Path.GetDirectoryName(current))
                if ((File.Exists(current) || Directory.Exists(current)) && (File.GetAttributes(current) & FileAttributes.ReparsePoint) != 0)
                    throw new IOException("不通过重解析点替换或备份文件：" + current);
        }
    }
}
