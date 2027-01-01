using System;
using System.Windows.Forms;

namespace WordUpdater
{
    public partial class Connect
    {
        // Resolve each visible menu row against the same snapshot. Applying by
        // stable ID prevents a reordered library from targeting another template.
        private static TableLibrary menuTemplates;
        private static TableLibrary MenuTemplates
        {
            get
            {
                if (menuTemplates == null)
                {
                    try { menuTemplates = TableFormatService.Load(); }
                    catch (Exception error)
                    {
                        Log("读取表格模板失败：" + error);
                        // Keep the management command available to report the actual error.
                        menuTemplates = new TableLibrary();
                    }
                }
                return menuTemplates;
            }
        }

        public IPictureDisp GetImage_btnTableFormat(object control) { return GetButtonImageCore("btnTableFormat"); }
        public IPictureDisp GetImage_btnManageTableTemplate(object control) { return GetButtonImageCore("btnManageTableTemplate"); }
        public void OnTableFormat(object control) { if (!AddinAccount.IsLoggedIn) return; RunTableFormat(false, null); }
        public void OnManageTableTemplate(object control) { if (!AddinAccount.IsLoggedIn) return; RunTableFormat(true, null); }

        private bool TableTemplateVisible(int index) { return index >= 0 && index < MenuTemplates.Items.Count; }
        private string TableTemplateLabel(int index)
        {
            if (!TableTemplateVisible(index)) return "";
            var item = MenuTemplates.Items[index];
            return (item.Id == MenuTemplates.ActiveId ? "✓  " : "") + item.Name.Replace("&", "&&");
        }
        private void ChooseTableTemplate(int index)
        {
            if (TableTemplateVisible(index)) RunTableFormat(false, MenuTemplates.Items[index].Id);
        }

        private void RunTableFormat(bool manage, string id)
        {
            if (_busy) return;
            _busy = true;
            try
            {
                if (!EnsureApplication()) throw new InvalidOperationException("请先打开 WPS 文字。");
                if (manage) TableFormatService.Manage(_app);
                else TableFormatService.Apply(_app, id);
            }
            catch (Exception error)
            {
                Log("表格格式：" + error);
                UiDialog.Show(error.Message, "表格格式", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                menuTemplates = null;
                _busy = false;
                try { RibbonCustomization.Refresh(); }
                catch (Exception error) { UiDialog.Show(error.Message, "表格格式", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
            }
        }
    }
}
