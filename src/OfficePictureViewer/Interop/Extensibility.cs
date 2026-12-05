// COM 接口自声明：避免依赖 VSTO SDK 与 Add-In Designer PIA，
// 这样整个项目只需 NuGet 的 Office PIA 即可编译（CI 云构建的关键前提）。
using System;
using System.Runtime.InteropServices;

namespace OfficePictureViewer.Interop
{
    /// <summary>
    /// IDTExtensibility2 —— Office COM 加载项标准入口（Add-In Designer）。
    ///
    /// 关键：该接口在微软类型库（Extensibility）中继承 IDispatch，是 dual 双重接口，
    /// 必须声明为 InterfaceIsDual，不能声明为 InterfaceIsIUnknown。
    ///
    /// 原因（v2.0.0~v2.0.3 在本机 Word 中 0xC0000409 崩溃的根因）：
    /// dual 布局下 CCW 虚表为 IUnknown(3) + IDispatch(4) + 接口方法，
    /// Office 从 slot7 开始调用 OnConnection/OnDisconnection/...；
    /// 若误用 InterfaceIsIUnknown，我的虚表只有 IUnknown(3) + 接口方法，
    /// slot7 恰好是 OnBeginShutdown，于是 Office 的 OnConnection 会调到 OnBeginShutdown，
    /// 随后的 OnStartupComplete（Office 的 slot10）等调用会读到虚表之外的野指针，
    /// 在启用 CFG 的 Office 进程中直接触发 FAST_FAIL_GUARD_ICALL_CHECK_FAILURE
    /// （0xC0000409，子代码 0xA），表现为“加载项出现问题”并崩溃。
    /// </summary>
    [ComImport]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        // 参数一律使用 blittable 类型：Application/AddInInst 是 IDispatch*，custom 是 SAFEARRAY*。
        // 若把 Application/AddInInst 声明为 object，.NET 默认按 VARIANT 结构体封送，
        // 与 Office 实际传入的 IDispatch* 内存布局不符，会在进入托管方法体之前
        // 就抛出封送异常（CCW 返回 0x80131531），导致 OnConnection 一行代码都不会执行。
        // 需要 Application 对象时，在托管侧用 Marshal.GetObjectForIUnknown 取 RCW。
        void OnConnection(IntPtr Application, int ConnectMode, IntPtr AddInInst, IntPtr custom);
        void OnDisconnection(int RemoveMode, IntPtr custom);
        void OnAddInsUpdate(IntPtr custom);
        void OnStartupComplete(IntPtr custom);
        void OnBeginShutdown(IntPtr custom);
    }

    public enum ExtConnectMode : int
    {
        ext_cm_AfterStartup = 0,
        ext_cm_Startup = 1,
        ext_cm_External = 2,
        ext_cm_CommandLine = 3,
        ext_cm_Solution = 4,
        ext_cm_UISetup = 5
    }

    public enum ExtDisconnectMode : int
    {
        ext_dm_UserClosed = 0,
        ext_dm_HostClosed = 1,
        ext_dm_UISetupComplete = 2
    }

    /// <summary>
    /// IRibbonExtensibility —— 自定义功能区接口（Microsoft.Office.Core）。
    /// 与 IDTExtensibility2 一样，该接口在 MSO 类型库中同样继承 IDispatch（dual），
    /// GetCustomUI 位于虚表 slot7，必须声明为 InterfaceIsDual。
    /// </summary>
    [ComImport]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        string GetCustomUI(string RibbonID);
    }

    /// <summary>IRibbonControl —— 功能区回调参数（Microsoft.Office.Core，同为 dual 接口）。</summary>
    [ComImport]
    [Guid("000C0392-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonControl
    {
        string Id { get; }
        object Context { get; }
        string Tag { get; }
    }

    /// <summary>
    /// IConnectCallbacks —— v2.6.2 Plan B：把功能区/右键回调声明为显式 dual 接口方法。
    /// 背景：v2.6.1 把 Connect 改成 AutoDispatch（按名派发）后真机验证右键回调仍不触发
    /// （录屏逐帧确认用户操作正确、日志零回调痕迹），说明本机的 Office 对 contextMenu
    /// 回调既不走类接口按名派发、也可能对 CCW 的 IDispatch 实现有额外要求。
    /// 本接口给 Office 一个可 QI 到的显式 dual 接口：回调方法进入固定虚表槽位，
    /// 无论宿主最终用 GetIDsOfNames 还是 vtable 派发都能命中。Connect 同时实现
    /// IRibbonExtensibility（GetCustomUI 已证实工作——说明 Office 能拿到本对象的
    /// IDispatch，接口 QI 链路是通的）。Guid 为本项目自分配，非微软标准接口。
    /// </summary>
    [ComVisible(true)]
    [Guid("7E4F1A2B-9C3D-4E5F-8A6B-1C2D3E4F5A6B")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IConnectCallbacks
    {
        [DispId(1)]
        void OnViewSelected(IRibbonControl control);
        [DispId(2)]
        bool OnGetPressed(IRibbonControl control);
        [DispId(3)]
        void OnToggle(IRibbonControl control, bool pressed);
    }
}
