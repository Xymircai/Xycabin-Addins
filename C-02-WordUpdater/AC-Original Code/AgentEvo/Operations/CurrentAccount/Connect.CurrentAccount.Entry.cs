// 功能：WordUpdater → Agent-Evo → 操作 → 当前账号
namespace WordUpdater
{
    public partial class Connect
    {
        public void OnCurrentAccount(object control) { if (!AddinAccount.IsLoggedIn) return; AddinAccount.Show(); }

        public IPictureDisp GetImage_btnCurrentAccount(object control)
        { return GetButtonImageCore("btnCurrentAccount"); }
    }
}
