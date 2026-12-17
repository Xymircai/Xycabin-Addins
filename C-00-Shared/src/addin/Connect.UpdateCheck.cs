using System;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

#if WPS_WORD
namespace WordUpdater
#else
namespace Excel_Iterate
#endif
{
    public partial class Connect
    {
#if WPS_WORD
        private const string UpdateSettingsKey = @"Software\XyCabin\WordUpdater";
#else
        private const string UpdateSettingsKey = @"Software\XyCabin\Excel-Iterate";
#endif
        private const string AutoCheckValue = "AutoCheckForUpdates";
        private const string SkippedVersionValue = "SkippedUpdateVersion";
        private static readonly object updateLock = new object();
        private static CancellationTokenSource startupCheck;
        private static HostDialogService.ModelessWindow startupNotice;
        private static HostDialogService.ModelessWindow startupBalloon;
        internal static string UpdateSettingsKeyOverride;
        internal static Action<UpdateRelease> StartupNotifierOverride;
        private static readonly Version installedVersion = typeof(Connect).Assembly.GetName().Version;

        private static string EffectiveUpdateSettingsKey
        {
            get { return string.IsNullOrEmpty(UpdateSettingsKeyOverride) ? UpdateSettingsKey : UpdateSettingsKeyOverride; }
        }

        internal static bool AutoCheckForUpdates
        {
            get
            {
                try
                {
                    using (var key = Registry.CurrentUser.OpenSubKey(EffectiveUpdateSettingsKey))
                    {
                        object value = key == null ? null : key.GetValue(AutoCheckValue);
                        return value == null || !Equals(value, 0);
                    }
                }
                catch (Exception error) { Log("读取自动检查更新设置失败：" + error.Message); return true; }
            }
        }

        internal static void SetAutoCheckForUpdates(bool enabled)
        {
            using (var key = Registry.CurrentUser.CreateSubKey(EffectiveUpdateSettingsKey))
                key.SetValue(AutoCheckValue, enabled ? 1 : 0, RegistryValueKind.DWord);
            if (!enabled)
            {
                lock (updateLock)
                    if (startupCheck != null) startupCheck.Cancel();
            }
        }

        internal static string SkippedUpdateVersion
        {
            get
            {
                try
                {
                    using (var key = Registry.CurrentUser.OpenSubKey(EffectiveUpdateSettingsKey))
                        return Convert.ToString(key == null ? null : key.GetValue(SkippedVersionValue)) ?? "";
                }
                catch (Exception error) { Log("读取已跳过更新版本失败：" + error.Message); return ""; }
            }
        }

        internal static bool IsVersionSkipped(Version version)
        {
            if (version == null) return false;
            string skipped = SkippedUpdateVersion.Trim();
            return skipped.Length > 0 && string.Equals(skipped, UpdateCheckClient.FormatVersion(version), StringComparison.OrdinalIgnoreCase);
        }

        internal static void SetSkippedUpdateVersion(Version version)
        {
            using (var key = Registry.CurrentUser.CreateSubKey(EffectiveUpdateSettingsKey))
            {
                if (version == null) key.DeleteValue(SkippedVersionValue, false);
                else key.SetValue(SkippedVersionValue, UpdateCheckClient.FormatVersion(version), RegistryValueKind.String);
            }
            if (version != null) SetUpdateBadge(false);
        }

        internal static void SetUpdateBadge(bool visible)
        {
            if (UiIcons.UpdateBadgeVisible == visible) return;
            UiIcons.UpdateBadgeVisible = visible;
            InvalidateRibbonControl("btnUpdateCheck");
        }

        internal static void StartUpdateCheck()
        {
            if (!AutoCheckForUpdates) return;
            lock (updateLock)
            {
                if (startupCheck != null) return;
                var pending = new CancellationTokenSource();
                startupCheck = pending;
                Task.Run(() => CheckAtStartup(pending));
            }
        }

        internal static void HandleStartupRelease(UpdateRelease release, Version current = null)
        {
            Version baseline = current ?? installedVersion;
            if (release == null || release.Version <= baseline || IsVersionSkipped(release.Version))
            {
                SetUpdateBadge(false);
                return;
            }
            SetUpdateBadge(true);
            var customNotifier = StartupNotifierOverride;
            if (customNotifier != null)
            {
                customNotifier(release);
                return;
            }
            ShowStartupNotification(release, baseline);
        }

        private static void ShowStartupNotification(UpdateRelease release, Version baseline)
        {
            HostDialogService.ModelessWindow previous;
            lock (updateLock) { previous = startupBalloon; startupBalloon = null; }
            if (previous != null) previous.Close();

            string title = UpdateCheckClient.ProductName + " 发现新版本 " + UpdateCheckClient.FormatVersion(release.Version);
            string body = "当前版本 " + UpdateCheckClient.FormatVersion(baseline) + "，点击查看更新说明并前往官网下载。";
            var balloon = HostDialogService.ShowBalloonNotification(
                UpdateCheckClient.ProductName,
                title,
                body,
                () => UiIcons.CreateWindowIcon("update", Ui.Blue),
                delegate
                {
                    lock (updateLock)
                    {
                        startupNotice = HostDialogService.OpenModeless(() =>
                            new UpdateCheckForm(baseline, token => UpdateCheckClient.ReadAsync(token), release));
                    }
                });
            lock (updateLock) startupBalloon = balloon;
        }

        private static async Task CheckAtStartup(CancellationTokenSource pending)
        {
            try
            {
                await Task.Delay(2000, pending.Token).ConfigureAwait(false);
                var release = await UpdateCheckClient.ReadAsync(pending.Token).ConfigureAwait(false);
                if (!pending.IsCancellationRequested) HandleStartupRelease(release, installedVersion);
            }
            catch (Exception error)
            {
                if (!pending.IsCancellationRequested) Log("启动时检查更新失败：" + error.Message);
            }
            finally
            {
                lock (updateLock)
                {
                    if (startupCheck == pending) startupCheck = null;
                    pending.Dispose();
                }
            }
        }

        internal static void StopUpdateCheck()
        {
            HostDialogService.ModelessWindow balloon;
            lock (updateLock)
            {
                if (startupCheck != null) startupCheck.Cancel();
                if (startupNotice != null) startupNotice.Close();
                startupNotice = null;
                balloon = startupBalloon;
                startupBalloon = null;
            }
            if (balloon != null) balloon.Close();
        }

        private static void OpenUpdateCheck()
        {
            StopUpdateCheck();
            IntPtr handle = GetHostWindowHandle();
            IWin32Window owner = handle == IntPtr.Zero ? null : new WindowWrapper(handle);
            HostDialogService.ShowIsolated(owner, () => new UpdateCheckForm(installedVersion,
                token => UpdateCheckClient.ReadAsync(token)));
        }
    }
}
