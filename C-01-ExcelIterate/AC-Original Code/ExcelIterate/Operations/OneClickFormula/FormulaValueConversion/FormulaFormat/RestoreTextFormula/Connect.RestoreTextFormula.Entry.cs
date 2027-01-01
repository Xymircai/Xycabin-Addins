using System.Runtime.InteropServices;

namespace Excel_Iterate
{
    public partial class Connect
    {
        public void OnRestoreTextFormula(object control) { if (!AddinAccount.IsLoggedIn) return; RunCellConversion(CellConversionKind.RestoreTextFormula); }
        public IPictureDisp GetImage_btnRestoreTextFormula(object control) { return GetButtonImageCore("btnRestoreTextFormula"); }
    }
}
