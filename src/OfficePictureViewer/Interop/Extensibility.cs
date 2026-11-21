// COM 接口自声明：避免依赖 VSTO SDK 与 Add-In Designer PIA，
// 这样整个项目只需 NuGet 的 Office PIA 即可编译（CI 云构建的关键前提）。
using System;
using System.Runtime.InteropServices;

namespace OfficePictureViewer.Interop
{
    /// <summary>IDTExtensibility2 —— Office COM 加载项标准入口（Add-In Designer）。</summary>
    [ComImport]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IDTExtensibility2
    {
        void OnConnection(object Application, ExtConnectMode ConnectMode, object AddInInst, ref Array custom);
        void OnDisconnection(ExtDisconnectMode RemoveMode, ref Array custom);
        void OnAddInsUpdate(ref Array custom);
        void OnStartupComplete(ref Array custom);
        void OnBeginShutdown(ref Array custom);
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

    /// <summary>IRibbonExtensibility —— 自定义功能区接口（Microsoft.Office.Core）。</summary>
    [ComImport]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IRibbonExtensibility
    {
        string GetCustomUI(string RibbonID);
    }

    /// <summary>IRibbonControl ——功能区回调参数（Microsoft.Office.Core）。</summary>
    [ComImport]
    [Guid("000C0392-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IRibbonControl
    {
        string Id { get; }
        object Context { get; }
        string Tag { get; }
    }
}
