using System;
using System.Windows.Forms;

#if WPS_WORD
namespace WordUpdater
#else
namespace Excel_Iterate
#endif
{
    public partial class Connect
    {
        // WPS may not expose IRibbonControl.Id on network documents. The XML assigns
        // this getter to business controls only; action callbacks check again.
        public bool GetBusinessEnabled(object control) { return AddinAccount.IsLoggedIn; }
        public bool GetAccountLoginVisible(object control) { return !AddinAccount.IsLoggedIn; }
        public bool GetCurrentAccountVisible(object control) { return AddinAccount.IsLoggedIn; }
        public string GetCurrentAccountTip(object control) { return AddinAccount.Tooltip; }

        private static volatile bool accountStarted;
        private static event Action AccountChanged;

        internal static void StartAddinAccount()
        {
            if (accountStarted) return;
            accountStarted = true;
            try { AddinAccount.Start(RefreshAccount); }
            catch (Exception error) { UiDiagnostics.Record("account-start", error); }
        }

        internal static void StopAddinAccount()
        {
            accountStarted = false;
            AccountChanged = null;
            try { AddinAccount.Stop(); }
            catch (Exception error) { UiDiagnostics.Record("account-stop", error); }
        }

        private static void RefreshAccount()
        {
            if (!accountStarted) return;
            try { RibbonCustomization.Refresh(); }
            catch (Exception error) { UiDiagnostics.Record("account-ribbon", error); }
            var changed = AccountChanged;
            if (changed != null) changed();
        }

        // Existing modeless windows must not keep accepting actions after logout.
        // Preserve open work and only re-enable windows that this code disabled.
        internal static void ObserveAccount(Form form, string id)
        {
            if (!accountStarted || DialogPreviewFactory.IsConstructing || id == "AddinAccount" ||
                id == "extension.updateCheck" || id.StartsWith("message.", StringComparison.Ordinal)) return;
            form.Shown += delegate {
                if (!accountStarted || !form.TopLevel || form.Modal || form.IsDisposed) return;
                bool locked = false;
                MethodInvoker apply = delegate {
                    if (!accountStarted || form.IsDisposed || form.Disposing) return;
                    if (!AddinAccount.IsLoggedIn)
                    {
                        if (form.Enabled) { form.Enabled = false; locked = true; }
                    }
                    else if (locked) { form.Enabled = true; locked = false; }
                };
                Action update = delegate {
                    if (!form.IsHandleCreated || form.IsDisposed || form.Disposing) return;
                    try
                    {
                        if (form.InvokeRequired) form.BeginInvoke(apply);
                        else apply();
                    }
                    catch (InvalidOperationException) { /* window closed on its own STA */ }
                };
                AccountChanged += update;
                form.Disposed += delegate { AccountChanged -= update; };
                update();
            };
        }
    }
}
