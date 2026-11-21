using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using OfficePictureViewer.Interop;

namespace OfficePictureViewer
{
    /// <summary>查看器启动入口（Task#4 实现 WPF 窗口；此文件只负责启动与单实例管理）。</summary>
    public static class ViewerLauncher
    {
        private static PictureViewerWindow _window;

        /// <summary>以单实例方式打开查看器：已有窗口则复用并替换图源（修复 v1 连点叠窗问题）。</summary>
        public static void Open(List<ImageSourceInfo> images, int focusIndex)
        {
            if (images == null || images.Count == 0) return;

            if (_window != null && _window.IsLoaded)
            {
                _window.LoadImages(images, focusIndex);
                _window.Activate();
                return;
            }

            _window = new PictureViewerWindow();
            _window.Closed += (s, e) => _window = null;
            _window.LoadImages(images, focusIndex);
            _window.Show();
        }
    }
}
