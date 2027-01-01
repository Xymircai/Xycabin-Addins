// 功能：Excel-Iterate → Agent-Evo → 操作 → 当前账号
namespace Excel_Iterate
{
    public partial class Connect
    {
        public void OnCurrentAccount(object control) { if (!AddinAccount.IsLoggedIn) return; AddinAccount.Show(); }

        public IPictureDisp GetImage_btnCurrentAccount(object control)
        { return GetButtonImageCore("btnCurrentAccount"); }
    }
}
