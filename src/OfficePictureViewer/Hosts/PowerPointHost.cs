using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.PowerPoint;

namespace OfficePictureViewer
{
    /// <summary>
    /// PowerPoint 宿主适配。PPT 对象模型没有双击事件（上游 issue #1 两年未解的原因），
    /// 方案：WindowSelectionChange 检测到图片被选中时，低开销登记"最近图片"；
    /// 用户按 Ctrl+Shift+V 时对当前选中图片弹窗（WH_KEYBOARD 线程钩子，仅在 PPT 前台时响应）。
    /// </summary>
    public static class PowerPointHost
    {
        private static Microsoft.Office.Interop.PowerPoint.Application _app;
        private static IntPtr _hook = IntPtr.Zero;
        private static readonly NativeInterop.LowLevelKeyboardProc Proc = HookProc;
        private const int VK_V = 0x56;
        private const int WH_KEYBOARD = 2;

        public static void Attach(Microsoft.Office.Interop.PowerPoint.Application app)
        {
            if (app == null) return;
            _app = app;
            _app.WindowSelectionChange += OnWindowSelectionChange;
            InstallHook();
        }

        public static void Detach()
        {
            if (_app != null)
            {
                _app.WindowSelectionChange -= OnWindowSelectionChange;
                _app = null;
            }
            UninstallHook();
        }

        private static void OnWindowSelectionChange(Selection sel)
        {
            try
            {
                if (!Settings.Instance.Enabled) return;
                if (sel?.Type == PpSelectionType.ppSelectionShapes) { /* 等待快捷键触发 */ }
            }
            catch { /* 选择事件极高频，任何异常都要吞掉 */ }
        }

        private static void InstallHook()
        {
            if (_hook != IntPtr.Zero) return;
            _hook = NativeInterop.SetWindowsHookEx(WH_KEYBOARD, Proc, IntPtr.Zero,
                NativeInterop.GetCurrentThreadId());
        }

        private static void UninstallHook()
        {
            if (_hook != IntPtr.Zero)
            {
                NativeInterop.UnhookWindowsHookEx(_hook);
                _hook = IntPtr.Zero;
            }
        }

        private static IntPtr HookProc(int code, IntPtr wParam, IntPtr lParam)
        {
            if (code >= 0)
            {
                int lp = lParam.ToInt32();
                bool freshKeyDown = (lp & 0x40000000) == 0   // bit30=上次状态：0 表示此前未按下
                                 && (lp & 0x80000000) == 0;  // bit31=转换状态：0 表示按下而非抬起
                bool ctrl = NativeInterop.IsCtrlPressed();
                // Shift 状态在 lParam 第 29 位（bit29）
                bool shift = (lp & 0x20000000) != 0;

                if (wParam.ToInt32() == VK_V && freshKeyDown && ctrl && shift)
                {
                    try
                    {
                        ShowViewerForSelection();
                    }
                    catch (Exception ex)
                    {
                        Logger.Error("PPT hotkey", ex);
                    }
                }
            }
            return NativeInterop.CallNextHookEx(_hook, code, wParam, lParam);
        }

        private static void ShowViewerForSelection()
        {
            if (!Settings.Instance.Enabled) return;
            if (_app?.ActiveWindow?.Selection?.Type != PpSelectionType.ppSelectionShapes) return;
            var provider = new PowerPointImageProvider(_app);
            List<ImageSourceInfo> images = provider.CollectFromSelection(_app.ActiveWindow.Selection);
            if (images == null || images.Count == 0) return;
            ViewerLauncher.Open(images, focusIndex: 0);
        }
    }

    internal static class NativeInterop
    {
        [DllImport("user32.dll", SetLastError = true)]
        internal static extern IntPtr SetWindowsHookEx(int idHook, LowLevelKeyboardProc lpfn, IntPtr hMod, int dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        internal static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        internal static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll")]
        internal static extern int GetCurrentThreadId();

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        internal static extern bool GetKeyboardState(byte[] lpKeyState);

        internal delegate IntPtr LowLevelKeyboardProc(int nCode, IntPtr wParam, IntPtr lParam);

        internal static bool IsCtrlPressed()
        {
            var state = new byte[256];
            return GetKeyboardState(state) && (state[0x11] & 0x80) != 0;
        }
    }
}
