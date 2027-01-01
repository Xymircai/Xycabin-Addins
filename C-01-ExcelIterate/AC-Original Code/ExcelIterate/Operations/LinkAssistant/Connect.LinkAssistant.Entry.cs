using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// 功能：Excel-Iterate → 操作 → 链接助手
// 控件：btnLinkAssistant
namespace Excel_Iterate
{
    public partial class Connect
    {
        public void OnLinkAssistant(object control)
        {
            if (!AddinAccount.IsLoggedIn) return;
            if (_linkForm != null && !_linkForm.IsDisposed) { Ui.Raise(_linkForm); return; }
            if (_busy) return;
            var pending = new ComBag();
            try
            {
                if (!EnsureApplication()) throw new InvalidOperationException("请先打开 WPS 表格。");
                var form = new LinkAssistantForm(new LinkAssistantSession(_app, pending));
                _linkForm = form;
                form.Disposed += delegate { pending.Dispose(); };
                form.FormClosed += delegate { _linkForm = null; form.Dispose(); };
                Ui.AfterFirstPaint(form, delegate
                {
                    try { form.InitializeSession(); }
                    catch (Exception ex)
                    {
                        Log("链接助手：" + ex);
                        UiDialog.Show(form, ex.Message, "链接助手", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        form.Close();
                    }
                    finally { pending.Dispose(); }
                });
                IntPtr owner = GetHostWindowHandle();
                Ui.Present(form, owner == IntPtr.Zero ? null : new WindowWrapper(owner));
            }
            catch (Exception ex)
            {
                pending.Dispose();
                if (_linkForm != null) { _linkForm.Dispose(); _linkForm = null; }
                Log("链接助手：" + ex);
                UiDialog.Show(ex.Message, "链接助手", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public IPictureDisp GetImage_btnLinkAssistant(object control) { return GetButtonImageCore("btnLinkAssistant"); }
    }
}
