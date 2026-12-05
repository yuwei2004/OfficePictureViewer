using System;
using System.Collections;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using OfficePictureViewer.Interop;

namespace OfficePictureViewer
{
    /// <summary>
    /// COM 加载项入口。Office 通过 HKCU 注册表按 ProgId 创建本类实例并 QI IDTExtensibility2。
    /// v3.0 起收敛为 Word 单宿主：运行期识别宿主后分发到对应的 HostAdapter。
    /// </summary>
    /// <remarks>
    /// v2.6.2 Plan B——回调挂进显式 dual 接口 IConnectCallbacks（见 Extensibility.cs），
    /// 与 AutoDispatch 双保险并存：无论 Office 用 GetIDsOfNames 按名解析还是接口 QI +
    /// vtable 派发，都能命中回调。v2.6.1 的 AutoDispatch 假设已被真机证伪（录屏取证：
    /// 用户操作正确、点击「查看原图」时段日志零回调痕迹）。
    ///
    /// v3.0 大重构——放弃 Excel，收敛为 Word 单宿主。根因：Excel 对 COM 加载项的
    /// ribbonx contextMenus 图片回调不可达，三版派发机制真机证伪；用户拍板收敛 Word。
    /// ExcelHost / ExcelImageProvider 文件保留但已移出编译（csproj Compile Remove）。
    /// </remarks>
    [ComVisible(true)]
    [Guid(ComMetadata.Clsid)]
    [ProgId(ComMetadata.ProgId)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility, IConnectCallbacks
    {
        private HostManager _hostManager;

        public Connect()
        {
            // 实例化即落日志：若连这一行都没有，说明问题发生在 COM 激活/程序集加载阶段。
            try { Logger.Info("Connect 实例化"); } catch { }
        }

        #region IDTExtensibility2

        public void OnConnection(IntPtr Application, int ConnectMode, IntPtr AddInInst, IntPtr custom)
        {
            try
            {
                Logger.Info("OnConnection 进入，ConnectMode=" + ConnectMode);
                // Application 是宿主 Application 对象的 IDispatch*，转成 RCW 后即可按 PIA 接口使用。
                object application = Application == IntPtr.Zero
                    ? null
                    : Marshal.GetObjectForIUnknown(Application);
                _hostManager = new HostManager(application);
                _hostManager.Connect();
            }
            catch (Exception ex)
            {
                Logger.Error("OnConnection", ex);
            }
        }

        public void OnDisconnection(int RemoveMode, IntPtr custom)
        {
            try { _hostManager?.Disconnect(); }
            catch (Exception ex) { Logger.Error("OnDisconnection", ex); }
        }

        public void OnAddInsUpdate(IntPtr custom) { }

        public void OnStartupComplete(IntPtr custom) { }

        public void OnBeginShutdown(IntPtr custom)
        {
            try { _hostManager?.Disconnect(); }
            catch { /* 关闭阶段不再抛出 */ }
        }

        #endregion

        #region IRibbonExtensibility

        // v3.1：GetCustomUI 返回 null（无任何自定义 UI——功能区/右键菜单已按用户决策全部移除，
        // 双击图片是唯一入口）。OnViewSelected/OnGetPressed/OnToggle 回调随之失效，方法保留
        // （XML 不再引用；IConnectCallbacks dual 接口实现保留无副作用）。
        public string GetCustomUI(string RibbonID) => RibbonService.GetCustomUI(RibbonID);

        /// <summary>历史回调（v3.1 起 XML 不再引用，方法保留）。</summary>
        public bool OnGetPressed(IRibbonControl control) => Settings.Instance.Enabled;

        /// <summary>历史回调（v3.1 起 XML 不再引用，方法保留）。</summary>
        public void OnToggle(IRibbonControl control, bool pressed)
        {
            Settings.Instance.Enabled = pressed;
        }

        /// <summary>历史回调（v3.1 起 XML 不再引用，方法保留）。</summary>
        public void OnViewSelected(IRibbonControl control)
        {
            Logger.Info("OnViewSelected 触发 (control id=" + (control?.Id ?? "null") + ")");
            try { _hostManager?.ViewSelection(); }
            catch (Exception ex) { Logger.Error("OnViewSelected", ex); }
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
                default:
                    Logger.Info("未知宿主，插件保持休眠");
                    break;
            }
        }

        public void Disconnect()
        {
            WordHost.Detach();
        }

        /// <summary>
        /// 功能区「查看图片」按钮入口：把用户当前选中的图片交给查看器（Word 主入口；
        /// v2.4.0 起快捷键钩子已移除，双击看图之外此按钮为补充入口）。
        /// NoPIA 注意：本类是 public 类，方法签名不得暴露 interop 类型
        /// （IDTExtensibility2 自声明方案的编译要求），interop 类型只允许出现在方法体内部。
        /// </summary>
        public void ViewSelection()
        {
            switch (_host)
            {
                case OfficeHost.Word:
                    ViewSelectionInWord();
                    break;
                default:
                    Logger.Info("ViewSelection：未知宿主，忽略按钮点击");
                    break;
            }
        }

        /// <summary>
        /// Word 分发：与 WordHost 双击同款流程（CollectFromSelection → Open），但入口点是
        /// 按钮点击而非双击事件，整段 COM 调用按惯例 try/catch + Logger 包裹。
        /// v2.5 纯单图：只提取选中的那一张，其余文档图片零开销不读取。
        /// </summary>
        private void ViewSelectionInWord()
        {
            try
            {
                // 与 WordHost 双击同款：Enabled 开关同样约束按钮入口，保证开关关闭时按钮无反应的语义一致
                if (!Settings.Instance.Enabled) return;

                var app = _application as Microsoft.Office.Interop.Word.Application;
                // 评审 P2-2：未打开任何文档时 Word.ActiveWindow 抛 COMException（?. 拦不住），
                // 这是用户正常操作——降级为静默返回，避免 ERROR 日志噪音
                Microsoft.Office.Interop.Word.Selection sel = null;
                try { sel = app?.ActiveWindow?.Selection; } catch { return; }
                if (sel == null) return; // 无活动文档/窗口：点击无反应

                var provider = new WordImageProvider(app);
                List<ImageSourceInfo> images = provider.CollectFromSelection(sel);
                if (images == null || images.Count == 0) return; // 未选中图片：点击无反应

                // v2.5 纯单图：只提取选中的那一张，其余文档图片零开销不读取
                ViewerLauncher.Open(images[0]);
            }
            catch (Exception ex)
            {
                Logger.Error("ViewSelection (Word)", ex);
            }
        }
    }
}
