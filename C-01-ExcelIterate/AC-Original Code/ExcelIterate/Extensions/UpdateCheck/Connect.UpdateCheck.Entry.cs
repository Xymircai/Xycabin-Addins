// 功能：Excel-Iterate → 扩展 → 检查更新
// 控件：btnUpdateCheck
// 共用实现：@shared/src/addin/Connect.UpdateCheck.cs
namespace Excel_Iterate
{
    public partial class Connect
    {
        public void OnCheckForUpdates(object control) { OpenUpdateCheck(); }

        public IPictureDisp GetImage_btnUpdateCheck(object control)
        { return GetButtonImageCore("btnUpdateCheck"); }
    }
}
