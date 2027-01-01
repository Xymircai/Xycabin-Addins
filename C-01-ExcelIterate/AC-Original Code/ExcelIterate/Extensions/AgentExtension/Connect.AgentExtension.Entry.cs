using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Windows.Forms;
using System.Runtime.InteropServices;

// 功能：Excel-Iterate → 扩展 → Agent扩展
// 控件：btnAgentExtension
// 共用实现：@shared/src/addin/Connect.Agent.cs
namespace Excel_Iterate
{
    public partial class Connect
    {
        public void OnToggleAgentExtension(object control, bool pressed)
        {
            if (!AddinAccount.IsLoggedIn) return;
            string warning = AgentController.SetVisible(pressed);
            if (warning.Length != 0) UiDialog.Show(warning, "Agent扩展", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        public IPictureDisp GetImage_btnAgentExtension(object control) { return GetAgentImage("btnAgentExtension"); }
    }
}
