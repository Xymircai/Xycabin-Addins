using System;
using System.Windows.Forms;

namespace Excel_Iterate
{
    public partial class Connect
    {
        private static readonly ConsolidatedWorkbookForm[] consolidatedForms = new ConsolidatedWorkbookForm[2];
        internal static void CloseConsolidatedWorkbookForm()
        {
            foreach (var form in consolidatedForms)
                if (form != null && !form.IsDisposed) form.Shutdown();
        }
        public void OnConsolidatedWorkbooks(object control) { ShowConsolidatedWorkbookForm(false); }
        private void ShowConsolidatedWorkbookForm(bool oneClick)
        {
            int mode = oneClick ? 1 : 0;
            if (_busy) return;
            if (consolidatedForms[mode] != null && !consolidatedForms[mode].IsDisposed)
            { consolidatedForms[mode].Activate(); return; }
            try
            {
                if(!EnsureApplication())throw new InvalidOperationException("无法连接当前表格宿主。");
                var form=new ConsolidatedWorkbookForm(oneClick);form.ApplicationHost=_app;form.CanRun=delegate{return !_busy;};form.OpenTemplate=delegate(string path){return CompanyWorkbookHost.FromOpenOrDisk(_app,path);};form.OpenCurrentTemplate=delegate{return CompanyWorkbookHost.FromCurrent(_app);};form.Structure.OpenSource=delegate(string path){return CompanyWorkbookHost.FromOpenOrDisk(_app,path);};
                form.RememberConfigurationEnabled=true;form.BusyChanged+=delegate(bool busy){_busy=busy;};form.FormClosed+=delegate{consolidatedForms[mode]=null;form.Dispose();};consolidatedForms[mode]=form;form.RestoreLastConfiguration();
                IntPtr owner=GetHostWindowHandle();if(owner==IntPtr.Zero)form.Show();else form.Show(new WindowWrapper(owner));
            }
            catch(Exception error){string title=oneClick?"报表一键生成并链接":"报表模板生成";Log(title+"："+error);UiDialog.Show(error.Message,title,MessageBoxButtons.OK,MessageBoxIcon.Warning);}
        }
        public IPictureDisp GetImage_btnConsolidatedWorkbooks(object control){return GetButtonImageCore("btnConsolidatedWorkbooks");}
    }
}
