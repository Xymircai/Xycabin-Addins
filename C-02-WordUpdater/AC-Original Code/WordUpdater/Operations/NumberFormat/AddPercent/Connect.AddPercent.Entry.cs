// 功能：WordUpdater → 操作 → 数字格式 → 添百分号
// 控件：btnAddPercent
namespace WordUpdater
{
    public partial class Connect
    {
        public void OnAddPercent(object control) { if (!AddinAccount.IsLoggedIn) return; ApplyNumberFormat(NumberOperation.AddPercent, "添百分号"); }
        public IPictureDisp GetImage_btnAddPercent(object control) { return GetButtonImageCore("btnAddPercent"); }
    }
}
