using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text.RegularExpressions;
using Microsoft.Win32;

namespace Excel_Iterate
{
    internal sealed class MigrationWpsStartup
    {
        private const string Spreadsheet = "et.exe", Launcher = "wps.exe";
        internal delegate string RegistryReader(RegistryHive hive, RegistryView view, string key, string name);

        internal readonly string Executable, Command, Source;

        private MigrationWpsStartup(string executable, string arguments, string source)
        {
            Executable = executable;
            Command = "\"" + executable + "\"" + arguments;
            Source = source;
        }

        internal static IEnumerable<MigrationWpsStartup> Discover(string hostExecutable, Action<string> log, bool matchForeground = false)
        {
            RegistryView current = Environment.Is64BitProcess ? RegistryView.Registry64 : RegistryView.Registry32;
            if (matchForeground) return DiscoverForForeground(current, ReadRegistry, hostExecutable, IsSignedWps, log);
            RegistryView alternate = Environment.Is64BitProcess ? RegistryView.Registry32 : RegistryView.Registry64;
            var views = Environment.Is64BitOperatingSystem ? new[] { current, alternate } : new[] { current };
            return Discover(views, ReadRegistry, hostExecutable, IsSignedWps, log);
        }

        internal static IEnumerable<MigrationWpsStartup> DiscoverForForeground(RegistryView view, RegistryReader read,
            string hostExecutable, Func<string, bool> verifySignature, Action<string> log)
        {
            string spreadsheet = SpreadsheetBeside(hostExecutable);
            if (spreadsheet == null || !File.Exists(spreadsheet))
            {
                log("后台 WPS 查找：无法识别当前表格程序的安装目录。");
                yield break;
            }

            var registered = FindRegistered(new[] { view }, read, log);
            if (registered != null)
            {
                if (string.Equals(SpreadsheetBeside(registered.Executable), spreadsheet, StringComparison.OrdinalIgnoreCase) &&
                    verifySignature(registered.Executable)) yield return registered;
                else
                {
                    log("后台 WPS 查找：" + registered.Source + " 的启动程序与当前 WPS 安装不符或签名校验未通过。");
                    registered = null;
                }
            }

            var direct = new MigrationWpsStartup(spreadsheet, "", "当前 WPS 进程目录");
            if (registered != null && string.Equals(registered.Command, direct.Command, StringComparison.OrdinalIgnoreCase)) yield break;
            if (verifySignature(spreadsheet)) yield return direct;
            else log("后台 WPS 查找：当前 WPS 安装的 et.exe 签名校验未通过。");
        }

        internal static IEnumerable<MigrationWpsStartup> Discover(RegistryView[] views, RegistryReader read,
            string hostExecutable, Func<string, bool> verifySignature, Action<string> log)
        {
            var registered = FindRegistered(views, read, log);
            if (registered != null) yield return registered;
            var checkedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var candidate in InstalledPaths(views, read, hostExecutable))
            {
                if (!checkedPaths.Add(candidate.Executable)) continue;
                if (registered != null && string.Equals(registered.Command, candidate.Command, StringComparison.OrdinalIgnoreCase)) continue;
                if (File.Exists(candidate.Executable) && verifySignature(candidate.Executable))
                {
                    yield return candidate;
                    yield break;
                }
                log("后台 WPS 查找：" + candidate.Source + " 的 et.exe 不存在或发布者签名校验未通过。");
            }
        }

        private static MigrationWpsStartup FindRegistered(RegistryView[] views, RegistryReader read, Action<string> log)
        {
            foreach (var view in views)
            {
                foreach (string id in new[] { "KET.Application", "et.Application" })
                {
                    string source = view + " / " + id;
                    string classId = read(RegistryHive.ClassesRoot, view, id + @"\CLSID", null);
                    Guid clsid;
                    if (!Guid.TryParse(classId, out clsid))
                    {
                        string version = read(RegistryHive.ClassesRoot, view, id + @"\CurVer", null);
                        if (version != null && version.StartsWith(id + ".", StringComparison.OrdinalIgnoreCase))
                            classId = read(RegistryHive.ClassesRoot, view, version + @"\CLSID", null);
                    }
                    if (!Guid.TryParse(classId, out clsid))
                    {
                        log("后台 WPS 查找：" + source + " 没有有效的 CLSID。");
                        continue;
                    }
                    string key = @"CLSID\" + clsid.ToString("B") + @"\LocalServer32";
                    string command = read(RegistryHive.ClassesRoot, view, key, null);
                    if (string.IsNullOrWhiteSpace(command))
                    {
                        log("后台 WPS 查找：" + source + " 没有 LocalServer32 启动命令。");
                        continue;
                    }
                    string namedExecutable = read(RegistryHive.ClassesRoot, view, key, "ServerExecutable");
                    var candidate = FromCommand(command.Trim(), namedExecutable, source);
                    if (candidate != null) return candidate;
                    log("后台 WPS 查找：" + source + " 的 LocalServer32 命令未指向可用的程序路径。");
                }
            }
            return null;
        }

        private static MigrationWpsStartup FromCommand(string command, string namedExecutable, string source)
        {
            var match = Regex.Match(command, @"^(?:""([^""]+)""|(.+?\.exe))(?=\s|$)", RegexOptions.IgnoreCase);
            if (!match.Success) return null;
            // COM gives ServerExecutable precedence over the executable in the command line.
            string path = !string.IsNullOrWhiteSpace(namedExecutable) ? namedExecutable
                : (match.Groups[1].Success ? match.Groups[1].Value : match.Groups[2].Value);
            string executable = FullPath(path);
            return executable != null && File.Exists(executable)
                ? new MigrationWpsStartup(executable, command.Substring(match.Length), source) : null;
        }

        private static IEnumerable<MigrationWpsStartup> InstalledPaths(RegistryView[] views, RegistryReader read, string hostExecutable)
        {
            string fromHost = SpreadsheetBeside(hostExecutable);
            if (fromHost != null) yield return new MigrationWpsStartup(fromHost, "", "当前 WPS 进程目录");
            foreach (var view in views)
            {
                foreach (var hive in new[] { RegistryHive.CurrentUser, RegistryHive.LocalMachine })
                {
                    string root = FullPath(read(hive, view, @"Software\Kingsoft\Office\6.0\Common", "InstallRoot"));
                    if (root != null)
                        yield return new MigrationWpsStartup(Path.Combine(root, "office6", Spreadsheet), "", hive + " / WPS InstallRoot");
                    string app = read(hive, view, @"Software\Microsoft\Windows\CurrentVersion\App Paths\et.exe", null);
                    string fromApp = SpreadsheetBeside(app);
                    if (fromApp != null) yield return new MigrationWpsStartup(fromApp, "", hive + " / App Paths");
                }
            }
        }

        private static string SpreadsheetBeside(string path)
        {
            string executable = FullPath(path);
            if (executable == null) return null;
            string name = Path.GetFileName(executable);
            if (string.Equals(name, Spreadsheet, StringComparison.OrdinalIgnoreCase)) return executable;
            if (string.Equals(name, Launcher, StringComparison.OrdinalIgnoreCase))
                return Path.Combine(Path.GetDirectoryName(executable), Spreadsheet);
            return null;
        }

        private static string FullPath(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return null;
            try
            {
                path = path.Trim().Trim('"');
                string root = Path.GetPathRoot(path);
                return root != null && root.Length > 2 ? Path.GetFullPath(path) : null;
            }
            catch (ArgumentException) { return null; }
            catch (NotSupportedException) { return null; }
            catch (IOException) { return null; }
        }

        private static string ReadRegistry(RegistryHive hive, RegistryView view, string path, string name)
        {
            try
            {
                using (var root = RegistryKey.OpenBaseKey(hive, view))
                using (var key = root.OpenSubKey(path))
                    return key == null ? null : key.GetValue(name) as string;
            }
            catch (UnauthorizedAccessException error) { Connect.Log("复制后台 WPS 读取注册表：" + hive + " / " + view + " / " + path + "，" + error.Message); }
            catch (SecurityException error) { Connect.Log("复制后台 WPS 读取注册表：" + hive + " / " + view + " / " + path + "，" + error.Message); }
            catch (IOException error) { Connect.Log("复制后台 WPS 读取注册表：" + hive + " / " + view + " / " + path + "，" + error.Message); }
            return null;
        }

        private static bool IsSignedWps(string executable)
        {
            try
            {
                using (var signed = X509Certificate.CreateFromSignedFile(executable))
                using (var certificate = new X509Certificate2(signed))
                {
                    string publisher = certificate.GetNameInfo(X509NameType.SimpleName, false);
                    if (publisher.IndexOf("Kingsoft Office", StringComparison.OrdinalIgnoreCase) < 0
                        && publisher.IndexOf("金山办公", StringComparison.Ordinal) < 0) return false;
                }
                return VerifyFileTrust(executable);
            }
            catch (CryptographicException) { return false; }
        }

        private static bool VerifyFileTrust(string executable)
        {
            var action = new Guid("00AAC56B-CD44-11D0-8CC2-00C04FC295EE"); // Authenticode
            var file = new TrustFile { Size = Marshal.SizeOf(typeof(TrustFile)) };
            IntPtr native = Marshal.AllocHGlobal(file.Size);
            try
            {
                file.Path = Marshal.StringToHGlobalUni(executable);
                Marshal.StructureToPtr(file, native, false);
                var data = new TrustData
                {
                    Size = Marshal.SizeOf(typeof(TrustData)), UiChoice = 2, Choice = 1, File = native,
                    ProviderFlags = 0x1000 // WTD_CACHE_ONLY_URL_RETRIEVAL
                };
                return WinVerifyTrust(new IntPtr(-1), ref action, ref data) == 0;
            }
            finally
            {
                Marshal.FreeHGlobal(file.Path);
                Marshal.FreeHGlobal(native);
            }
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct TrustFile
        {
            internal int Size;
            internal IntPtr Path, Handle, Subject;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct TrustData
        {
            internal int Size;
            internal IntPtr PolicyData, SipData;
            internal int UiChoice, RevocationChecks, Choice;
            internal IntPtr File;
            internal int StateAction;
            internal IntPtr State, Url;
            internal int ProviderFlags, UiContext;
            internal IntPtr SignatureSettings;
        }

        [DllImport("wintrust.dll", ExactSpelling = true)]
        private static extern int WinVerifyTrust(IntPtr window, ref Guid action, ref TrustData data);
    }
}
