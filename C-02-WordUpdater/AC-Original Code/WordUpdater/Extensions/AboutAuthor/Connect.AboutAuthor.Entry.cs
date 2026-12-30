using System.Runtime.InteropServices;

// 功能：WordUpdater → 扩展 → 关于作者
namespace WordUpdater
{
    public partial class Connect
    {
        public void OnOpenUrl_btnAboutAuthor(object control) { OpenUrlCore("btnAboutAuthor"); }

        public IPictureDisp GetImage_btnAboutAuthor(object control)
        { return GetButtonImageCore("btnAboutAuthor"); }
    }
}
