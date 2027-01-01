// 功能：WordUpdater → 操作 → 数字格式 → 乘以100
// 控件：btnMultiply100
namespace WordUpdater
{
    public partial class Connect
    {
        public void OnMultiply100(object control) { if (!AddinAccount.IsLoggedIn) return; ApplyNumberFormat(NumberOperation.Multiply100, "乘以100"); }
        public IPictureDisp GetImage_btnMultiply100(object control) { return GetButtonImageCore("btnMultiply100"); }
    }
}
