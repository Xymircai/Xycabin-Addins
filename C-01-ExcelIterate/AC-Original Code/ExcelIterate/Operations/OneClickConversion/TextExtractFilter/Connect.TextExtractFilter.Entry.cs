using System;
using System.Runtime.InteropServices;

namespace Excel_Iterate
{
    public partial class Connect
    {
        public void OnTextExtractFilter(object control) { if (!AddinAccount.IsLoggedIn) return; RunCellConversion(CellConversionKind.TextFilter); }
        public IPictureDisp GetImage_btnTextExtractFilter(object control) { return GetButtonImageCore("btnTextExtractFilter"); }
    }
}
