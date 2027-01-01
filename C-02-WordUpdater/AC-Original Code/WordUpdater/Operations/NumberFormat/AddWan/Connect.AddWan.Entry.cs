// 功能：WordUpdater → 操作 → 数字格式 → 添加万字
// 控件：btnAddWan
namespace WordUpdater
{
    public partial class Connect
    {
        public void OnAddWan(object control) { if (!AddinAccount.IsLoggedIn) return; ApplyNumberFormat(NumberOperation.AddWan, "添加万字"); }
        public IPictureDisp GetImage_btnAddWan(object control) { return GetButtonImageCore("btnAddWan"); }
    }
}
