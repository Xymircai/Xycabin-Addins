// 功能：WordUpdater → 操作 → 数字格式 → 除以1万
// 控件：btnDivide10000
namespace WordUpdater
{
    public partial class Connect
    {
        public void OnDivide10000(object control) { if (!AddinAccount.IsLoggedIn) return; ApplyNumberFormat(NumberOperation.Divide10000, "除以1万"); }
        public IPictureDisp GetImage_btnDivide10000(object control) { return GetButtonImageCore("btnDivide10000"); }
    }
}
