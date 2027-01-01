// 功能：Excel-Iterate → 扩展 → 登录账号
namespace Excel_Iterate
{
    public partial class Connect
    {
        public void OnAccountLogin(object control) { AddinAccount.Show(); }

        public IPictureDisp GetImage_btnAccountLogin(object control)
        { return GetButtonImageCore("btnAccountLogin"); }
    }
}
