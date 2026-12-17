using System.Runtime.InteropServices;

// 功能：Excel-Iterate → 扩展 → 关于作者
namespace Excel_Iterate
{
    public partial class Connect
    {
        public void OnOpenUrl_btnAboutAuthor(object control) { OpenUrlCore("btnAboutAuthor"); }

        public IPictureDisp GetImage_btnAboutAuthor(object control)
        { return GetButtonImageCore("btnAboutAuthor"); }
    }
}
