using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Windows.Forms;
using System.Runtime.InteropServices;

// 功能：Agent-Evo → 详情 → 调用API → Agent-API → 国外Agent → ChatGPT
// 控件：btnAgentChatGPT
// 共用实现：@shared/src/addin/Connect.Agent.cs
namespace Excel_Iterate
{
    public partial class Connect
    {
        public void OnOpenUrl_btnAgentChatGPT(object control) { if (!AddinAccount.IsLoggedIn) return; OpenAgentUrl("btnAgentChatGPT"); }

        public IPictureDisp GetImage_btnAgentChatGPT(object control) { return GetAgentImage("btnAgentChatGPT"); }
    }
}
