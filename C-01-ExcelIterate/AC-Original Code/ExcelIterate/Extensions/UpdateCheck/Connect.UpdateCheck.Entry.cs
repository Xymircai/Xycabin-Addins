using System;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

namespace Excel_Iterate
{
    public partial class Connect
    {
        private const string UpdateSettingsKey = @"Software\XyCabin\Excel-Iterate";
        private const string AutoCheckValue = "AutoCheckForUpdates";
        private static readonly object updateLock = new object();
        private static CancellationTokenSource startupCheck;
        private static HostDialogService.ModelessWindow startupNotice;
        private static readonly Version installedVersion = typeof(Connect).Assembly.GetName().Version;

        internal static bool AutoCheckForUpdates
        {
            get
            {
                try
                {
                    using (var key = Registry.CurrentUser.OpenSubKey(UpdateSettingsKey))
                        return key != null && Equals(key.GetValue(AutoCheckValue), 1);
                }
                catch (Exception error) { Log("读取自动检查更新设置失败：" + error.Message); return false; }
            }
        }

        internal static void SetAutoCheckForUpdates(bool enabled)
        {
            using (var key = Registry.CurrentUser.CreateSubKey(UpdateSettingsKey))
                key.SetValue(AutoCheckValue, enabled ? 1 : 0, RegistryValueKind.DWord);
            if (!enabled)
            {
                lock (updateLock)
                    if (startupCheck != null) startupCheck.Cancel();
            }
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

        private static async Task CheckAtStartup(CancellationTokenSource pending)
        {
            try
            {
                await Task.Delay(2000, pending.Token).ConfigureAwait(false);
                var release = await UpdateCheckClient.ReadAsync(pending.Token).ConfigureAwait(false);
                lock (updateLock)
                {
                    if (!pending.IsCancellationRequested && release.Version > installedVersion)
                        startupNotice = HostDialogService.OpenModeless(() =>
                            new UpdateCheckForm(installedVersion, token => UpdateCheckClient.ReadAsync(token), release));
                }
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
            lock (updateLock)
            {
                if (startupCheck != null) startupCheck.Cancel();
                if (startupNotice != null) startupNotice.Close();
                startupNotice = null;
            }
        }

        public void OnCheckForUpdates(object control)
        {
            StopUpdateCheck();
            IntPtr handle = GetHostWindowHandle();
            IWin32Window owner = handle == IntPtr.Zero ? null : new WindowWrapper(handle);
            HostDialogService.ShowIsolated(owner, () => new UpdateCheckForm(installedVersion,
                token => UpdateCheckClient.ReadAsync(token)));
        }

        public IPictureDisp GetImage_btnUpdateCheck(object control)
        { return GetButtonImageCore("btnUpdateCheck"); }
    }
}
