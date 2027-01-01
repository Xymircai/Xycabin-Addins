using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Tools;
using Microsoft.Office.Tools.Word;

namespace WordUpdater
{
    // =====================================================================
    // VSTO 加载项入口（WPS 12.1 经 vstor 加载）
    //
    // 契约（从本机 CPAHelper VSTO 加载项逆向确认）：
    //   [StartupObject(0)] + 继承 Microsoft.Office.Tools.AddInBase
    //   ctor: (Microsoft.Office.Tools.Word.ApplicationFactory, IServiceProvider)
    //   基类构造: (factory, serviceProvider, "ThisAddIn", "ThisAddIn")
    //
    // 加载链：WPS 读 HKCU\...\Word\Addins\<Name> 的 Manifest 值
    //   -> vstor 弹“自定义项安装程序” -> 用户点安装
    //   -> 加载本程序集 -> 找 [StartupObject] 的 AddInBase 子类
    //   -> new ThisAddIn(factory, sp) -> BeginInit/Initialize/FinishInitialization
    //   -> CreateRibbonExtensibilityObject() -> Ribbon XML 回调
    // =====================================================================
    [Microsoft.VisualStudio.Tools.Applications.Runtime.StartupObject(0)]
    [System.Security.Permissions.PermissionSet(
        System.Security.Permissions.SecurityAction.Demand, Name = "FullTrust")]
    public class ThisAddIn : AddInBase
    {
        private Connect _ribbon;

        public ThisAddIn(ApplicationFactory factory, IServiceProvider serviceProvider)
            : base(factory, serviceProvider, "ThisAddIn", "ThisAddIn")
        {
        }

        protected override void Initialize()
        {
            base.Initialize();
            Connect.Log("VSTO Initialize");
        }

        protected override void FinishInitialization()
        {
            base.FinishInitialization();
            HostDialogService.Register();
            Connect.Log("VSTO FinishInitialization");
            // 尝试提前建立与 WPS Application 的连接（失败则在点击时重试）
            Connect.EnsureApplication();
            Connect.StartAddinAccount();
            Connect.StartUpdateCheck();
        }

        protected override void OnShutdown()
        {
            Connect.StopAddinAccount();
            Connect.CloseAgentExtension();
            Connect.Log("VSTO OnShutdown");
            Connect.StopUpdateCheck();
            Connect.CloseViewForm();          // 关掉还开着的「查看链接」非模态窗
            Connect.ClearPendingFlash();      // 还原还没到期的标黄，别把黄色留在文档里
            LiveCustomization.Stop();
            Connect.ClosePdfTools();
            Connect.HostApplication = null;
            base.OnShutdown();
        }

        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            Connect.Log("CreateRibbonExtensibilityObject 被调用");
            if (_ribbon == null)
            {
                _ribbon = new Connect();
            }
            return _ribbon;
        }
    }
}
