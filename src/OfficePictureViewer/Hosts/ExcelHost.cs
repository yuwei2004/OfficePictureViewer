using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Excel;

namespace OfficePictureViewer
{
    /// <summary>
    /// Excel 宿主适配：Application.SheetBeforeDoubleClick 事件。
    /// 双击命中单元格区域后，收集该区域/工作表中的 Picture 形状。
    /// </summary>
    public static class ExcelHost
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

        private static void OnSheetBeforeDoubleClick(object sh, Range target, ref bool cancel)
        {
            try
            {
                if (!Settings.Instance.Enabled) return;
                if (sh is not Worksheet ws) return;

                var provider = new ExcelImageProvider(_app);
                List<ImageSourceInfo> images = provider.CollectFromWorksheet(ws, target);
                if (images == null || images.Count == 0) return;

                ViewerLauncher.Open(images, focusIndex: 0);
            }
            catch (Exception ex)
            {
                Logger.Error("Excel double-click", ex);
            }
        }
    }
}
