using System;
using System.Windows.Forms;

namespace Excel_Iterate
{
    public partial class Connect
    {
        public void OnCheckForUpdates(object control)
        {
            IntPtr handle = GetHostWindowHandle();
            IWin32Window owner = handle == IntPtr.Zero ? null : new WindowWrapper(handle);
            var currentVersion = typeof(Connect).Assembly.GetName().Version;
            HostDialogService.ShowIsolated(owner, () => new UpdateCheckForm(currentVersion,
                token => UpdateCheckClient.ReadAsync(token)));
        }

        public IPictureDisp GetImage_btnUpdateCheck(object control)
        { return GetButtonImageCore("btnUpdateCheck"); }
    }
}
