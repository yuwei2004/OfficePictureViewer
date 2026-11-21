using System;
using System.Collections;
using System.Runtime.InteropServices;
using OfficePictureViewer.Interop;

namespace OfficePictureViewer
{
    /// <summary>
    /// COM 加载项入口。Office 通过 HKCU 注册表按 ProgId 创建本类实例并 QI IDTExtensibility2。
    /// 三个宿主（Word/Excel/PowerPoint）共用同一个 Connect，运行期识别宿主后分发到对应的 HostAdapter。
    /// </summary>
    [ComVisible(true)]
    [Guid(ComMetadata.Clsid)]
    [ProgId(ComMetadata.ProgId)]
    [ClassInterface(ClassInterfaceType.None)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private HostManager _hostManager;

        #region IDTExtensibility2

        public void OnConnection(object Application, ExtConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            try
            {
                _hostManager = new HostManager(Application);
                _hostManager.Connect();
            }
            catch (Exception ex)
            {
                Logger.Error("OnConnection", ex);
            }
        }

        public void OnDisconnection(ExtDisconnectMode RemoveMode, ref Array custom)
        {
            try { _hostManager?.Disconnect(); }
            catch (Exception ex) { Logger.Error("OnDisconnection", ex); }
        }

        public void OnAddInsUpdate(ref Array custom) { }

        public void OnStartupComplete(ref Array custom) { }

        public void OnBeginShutdown(ref Array custom)
        {
            try { _hostManager?.Disconnect(); }
            catch { /* 关闭阶段不再抛出 */ }
        }

        #endregion

        #region IRibbonExtensibility

        public string GetCustomUI(string RibbonID) => RibbonService.GetCustomUI(RibbonID);

        /// <summary>功能区开关回调（ribbon.xml getPressed）。</summary>
        public bool OnGetPressed(IRibbonControl control) => Settings.Instance.Enabled;

        /// <summary>功能区开关回调（ribbon.xml onAction）。</summary>
        public void OnToggle(IRibbonControl control, bool pressed)
        {
            Settings.Instance.Enabled = pressed;
        }

        #endregion
    }

    /// <summary>宿主识别与事件分发。</summary>
    public class HostManager
    {
        private readonly object _application;
        private readonly OfficeHost _host;

        public HostManager(object application)
        {
            _application = application;
            _host = RibbonService.DetectHost(application);
        }

        public void Connect()
        {
            Logger.Info($"宿主识别: {_host}");
            switch (_host)
            {
                case OfficeHost.Word:
                    WordHost.Attach(_application as Microsoft.Office.Interop.Word.Application);
                    break;
                case OfficeHost.Excel:
                    ExcelHost.Attach(_application as Microsoft.Office.Interop.Excel.Application);
                    break;
                case OfficeHost.PowerPoint:
                    PowerPointHost.Attach(_application as Microsoft.Office.Interop.PowerPoint.Application);
                    break;
                default:
                    Logger.Info("未知宿主，插件保持休眠");
                    break;
            }
        }

        public void Disconnect()
        {
            WordHost.Detach();
            ExcelHost.Detach();
            PowerPointHost.Detach();
        }
    }
}
