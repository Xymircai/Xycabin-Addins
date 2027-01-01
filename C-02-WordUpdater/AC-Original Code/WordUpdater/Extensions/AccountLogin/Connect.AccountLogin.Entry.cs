// 功能：WordUpdater → 扩展 → 登录账号
namespace WordUpdater
{
    public partial class Connect
    {
        public void OnAccountLogin(object control) { AddinAccount.Show(); }

        public IPictureDisp GetImage_btnAccountLogin(object control)
        { return GetButtonImageCore("btnAccountLogin"); }
    }
}
