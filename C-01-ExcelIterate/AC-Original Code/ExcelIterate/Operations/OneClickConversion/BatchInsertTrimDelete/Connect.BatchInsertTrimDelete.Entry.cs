namespace Excel_Iterate
{
    public partial class Connect
    {
        public void OnBatchInsertTrimDelete(object control) { if (!AddinAccount.IsLoggedIn) return; RunCellConversion(CellConversionKind.BatchInsertTrimDelete); }
        public IPictureDisp GetImage_btnBatchInsertTrimDelete(object control) { return GetButtonImageCore("btnBatchInsertTrimDelete"); }
    }
}
