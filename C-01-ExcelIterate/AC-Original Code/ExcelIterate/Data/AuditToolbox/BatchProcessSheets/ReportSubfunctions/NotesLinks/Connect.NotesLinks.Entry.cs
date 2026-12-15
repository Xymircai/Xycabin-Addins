using System;
using System.Windows.Forms;

namespace Excel_Iterate
{
    public partial class Connect
    {
        private static NotesLinksForm _notesLinksForm;
        internal static void CloseNotesLinksForm(){if(_notesLinksForm!=null&&!_notesLinksForm.IsDisposed)_notesLinksForm.Shutdown();}
        public void OnNotesLinks(object control)
        {
            if (_notesLinksForm != null && !_notesLinksForm.IsDisposed) { Ui.Raise(_notesLinksForm); return; }
            if (_busy) return;
            try
            {
                if(!EnsureApplication())throw new InvalidOperationException("无法连接当前表格宿主。");
                var form=new NotesLinksForm{Application=_app,CanRun=delegate{return !_busy;}};form.BusyChanged+=delegate(bool busy){_busy=busy;};form.FormClosed+=delegate{_notesLinksForm=null;form.Dispose();};_notesLinksForm=form;
                IntPtr owner=GetHostWindowHandle();Ui.Present(form, owner == IntPtr.Zero ? null : new WindowWrapper(owner));
            }
            catch(Exception error){Log("Notes批量链接："+error);UiDialog.Show(error.Message,"Notes 批量链接",MessageBoxButtons.OK,MessageBoxIcon.Warning);}
        }
        public IPictureDisp GetImage_btnNotesLinks(object control){return GetButtonImageCore("btnNotesLinks");}
    }
}
