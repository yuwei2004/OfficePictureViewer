using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;

namespace OfficePictureViewer
{
    /// <summary>
    /// Word 宿主适配：WindowBeforeDoubleClick 事件（inline shape 与 floating shape 两种选择类型）。
    /// </summary>
    public static class WordHost
    {
        private static Application _app;

        public static void Attach(Application app)
        {
            if (app == null) return;
            _app = app;
            _app.WindowBeforeDoubleClick += OnWindowBeforeDoubleClick;
        }

        public static void Detach()
        {
            if (_app != null)
            {
                _app.WindowBeforeDoubleClick -= OnWindowBeforeDoubleClick;
                _app = null;
            }
        }

        private static void OnWindowBeforeDoubleClick(Selection sel, ref bool cancel)
        {
            try
            {
                if (!Settings.Instance.Enabled) return;
                if (sel == null) return;

                var provider = new WordImageProvider(_app);
                List<ImageSourceInfo> images = provider.CollectFromSelection(sel);
                if (images == null || images.Count == 0) return;

                ViewerLauncher.Open(images, focusIndex: 0);
            }
            catch (Exception ex)
            {
                Logger.Error("Word double-click", ex);
            }
        }
    }
}
