using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Excel;

namespace OfficePictureViewer
{
    /// <summary>
    /// Excel 宿主适配（v2.4.0：移除 Ctrl+Shift+V 键盘钩子路径，功能区「查看图片」按钮成为主入口；v2.3.1 曾重写以修复"Excel 无法使用"）。
    /// 对象模型限制（微软文档 + 探针实验双重证实）：
    ///   1) SheetBeforeDoubleClick 仅对【单元格】双击触发，双击浮动图片不触发；
    ///   2) 双击/单击图片后 Application.Selection 仍指向下方单元格（Address=$A$1），
    ///      ShapeRange/Type 成员不可读（DISP_E_UNKNOWNNAME）——无法通过事件或 Selection
    ///      识别"用户双击了图片"。
    /// 现行入口：
    ///   主路径：功能区「查看图片」按钮（Connect.OnViewSelected → HostManager.ViewSelection）
    ///           调 OpenViewerForSelectedShapes，读取 ActiveWindow.Selection —— 单击选中图片后
    ///           Selection.ShapeRange 可识别图片（单击选中的行为与双击不同，Shape 属性可读）；
    ///   辅路径：SheetBeforeDoubleClick 单元格双击命中图片覆盖区域时也弹窗——虽仅对单元格触发，
    ///           但双击无需先单击选中再找按钮，是零成本的顺手段，故保留。
    /// 历史注记（v2.4.0）：Ctrl+Shift+V 线程键盘钩子路径已移除——Excel 365 已把该组合键占用为
    ///   「粘贴值」，钩子不吞键导致弹窗与粘贴同时发生；且钩子是全项目复杂度最高的组件。
    ///   v2.3.1~v2.3.3 期间钩子存在，但 2026-12-05 复核发现其 Shift 判定误用 lParam bit29
    ///   （实为 KF_ALTDOWN/Context Code），Ctrl+Shift+V 实际从未生效过。
    /// v2.5：纯单图模式——双击/按钮路径均只提取命中那一张，其余图片零开销不读取；
    ///   懒加载后台枚举与导航已随"纯单图"决策移除。
    /// NoPIA 嵌入编译要求 interop 类型不暴露在 public 成员上，宿主类一律 internal。
    /// </summary>
    internal static class ExcelHost
    {
        private static Microsoft.Office.Interop.Excel.Application _app;

        public static void Attach(Microsoft.Office.Interop.Excel.Application app)
        {
            if (app == null) return;
            _app = app;
            _app.SheetBeforeDoubleClick += OnSheetBeforeDoubleClick;
        }

        public static void Detach()
        {
            if (_app != null)
            {
                _app.SheetBeforeDoubleClick -= OnSheetBeforeDoubleClick;
                _app = null;
            }
        }

        /// <summary>
        /// 功能区「查看图片」按钮入口（Connect.OnViewSelected → HostManager.ViewSelection）：
        /// 读取当前选中的图片形状并弹出查看器。方法自带 Enabled 检查、空选保护与弹窗全流程。
        /// v2.5 纯单图：只提取选中的那一张，其余工作簿图片零开销不读取。
        /// 历史注记（v2.4.0）：Ctrl+Shift+V 键盘钩子路径已移除——Excel 365 将该组合键占用为「粘贴值」，
        /// 钩子不吞键导致两者同时发生；且钩子是全项目复杂度最高的组件。v2.3.1~v2.3.3 期间钩子存在，
        /// 但 2026-12-05 复核发现其 Shift 判定误用 lParam bit29（实为 KF_ALTDOWN），Ctrl+Shift+V 实际从未生效过。
        /// </summary>
        internal static void OpenViewerForSelectedShapes()
        {
            if (!Settings.Instance.Enabled) return;
            // 评审 P2-2：未打开任何工作簿时 Excel.ActiveWindow 抛 COMException（?. 拦不住）；
            // 且 Selection 此前被 COM 读取两次（判空 + 取值）——改为单次读取并静默返回
            object selection = null;
            try { selection = _app?.ActiveWindow?.Selection; } catch { return; }
            if (selection == null) return;

            var provider = new ExcelImageProvider(_app);
            List<ImageSourceInfo> images = provider.CollectFromSelection(selection);
            if (images == null || images.Count == 0) return;

            // v2.5 纯单图：只提取选中的那一张，其余工作簿图片零开销不读取
            ViewerLauncher.Open(images[0]);
        }

        #region 单元格双击（辅助路径）

        private static bool _lastOpened;

        /// <summary>单元格双击：命中图片覆盖区域时弹窗并 cancel 阻止进入编辑态。
        /// v2.5 纯单图：会话由宿主 try/finally 全权负责；只提取命中那张。</summary>
        private static void OnSheetBeforeDoubleClick(object sh, Range target, ref bool cancel)
        {
            _lastOpened = false;
            try
            {
                if (!Settings.Instance.Enabled) return;
                if (sh is not Worksheet ws) return;

                var wb = (Workbook)ws.Parent;
                var provider = new ExcelImageProvider(_app);
                // v2.5 纯单图：会话生命周期收归宿主，try/finally 全权负责释放
                var session = provider.OpenSession(wb);
                List<ImageSourceInfo> images;
                try
                {
                    images = provider.CollectForDoubleClick(wb, ws, target, session);
                }
                finally
                {
                    session?.Dispose();
                }
                if (images == null || images.Count == 0) return;

                // 只提取命中那张，其余工作簿图片零开销不读取；
                // _lastOpened/cancel 逻辑保持：仅在走到 Open 后置 true 以阻止进入编辑态
                ViewerLauncher.Open(images[0]);
                _lastOpened = true;
            }
            catch (Exception ex)
            {
                Logger.Error("Excel double-click", ex);
            }
            if (_lastOpened) cancel = true; // 已弹出查看器：阻止 Excel 进入单元格编辑态
        }

        #endregion
    }
}
