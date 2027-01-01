namespace Excel_Iterate
{
    public partial class Connect
    {
        public void OnReportWorkflow(object control) { if (!AddinAccount.IsLoggedIn) return; ShowConsolidatedWorkbookForm(true); }
        public IPictureDisp GetImage_btnReportWorkflow(object control) { return GetButtonImageCore("btnReportWorkflow"); }
    }
}
