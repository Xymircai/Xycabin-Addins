// 功能：WordUpdater → 操作 → 数字格式 → 添千分位
// 控件：btnAddThousands
namespace WordUpdater
{
    public partial class Connect
    {
        public void OnAddThousands(object control) { if (!AddinAccount.IsLoggedIn) return; ApplyNumberFormat(NumberOperation.AddThousands, "添千分位"); }
        public IPictureDisp GetImage_btnAddThousands(object control) { return GetButtonImageCore("btnAddThousands"); }
    }
}
