using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace OfficePictureViewer
{
    /// <summary>
    /// WPF 查看器窗口（v2.0 骨架版；Task#4 补齐锚点缩放/导航/信息面板/批量导出）。
    /// 用纯代码构建 UI，不依赖 XAML 编译，便于 CI。
    /// </summary>
    public partial class PictureViewerWindow : Window
    {
        private List<ImageSourceInfo> _images = new();
        private int _index;
        private BitmapImage _bitmap;

        public PictureViewerWindow()
        {
            Title = "OfficePictureViewer";
            Width = 1000;
            Height = 700;
            WindowStartupLocation = WindowStartupLocation.CenterScreen;
            AllowsTransparency = false;
            Background = new SolidColorBrush(Color.FromRgb(24, 24, 28));

            var img = new System.Windows.Controls.Image { Stretch = Stretch.Uniform };
            _imageElement = img;
            Content = new System.Windows.Controls.ScrollViewer
            {
                Content = img,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto
            };

            PreviewKeyDown += (s, e) =>
            {
                if (e.Key == Key.Escape) { _bitmap = null; Close(); }
                if (e.Key == Key.Left) Navigate(-1);
                if (e.Key == Key.Right) Navigate(1);
            };
        }

        private readonly System.Windows.Controls.Image _imageElement;

        public void LoadImages(List<ImageSourceInfo> images, int focusIndex)
        {
            _images = images ?? new List<ImageSourceInfo>();
            _index = Clamp(focusIndex, 0, Math.Max(0, _images.Count - 1));
            ShowCurrent();
        }

        private void Navigate(int delta)
        {
            if (_images.Count < 2) return;
            _index = (_index + delta + _images.Count) % _images.Count;
            ShowCurrent();
        }

        // net48 没有 Math.Clamp
        private static int Clamp(int v, int min, int max) => v < min ? min : (v > max ? max : v);

        private void ShowCurrent()
        {
            if (_images.Count == 0) return;
            var info = _images[_index];
            try
            {
                _bitmap = new BitmapImage();
                _bitmap.BeginInit();
                _bitmap.CacheOption = BitmapCacheOption.OnLoad; // 流立即可释放，GIF 也能播
                _bitmap.StreamSource = new MemoryStream(info.DisplayBytes);
                _bitmap.EndInit();
                _bitmap.Freeze();
                _imageElement.Source = _bitmap;
                Title = $"OfficePictureViewer — {_index + 1}/{_images.Count}"
                      + (info.IsOriginal ? "（原图）" : "（渲染回退）");
            }
            catch (Exception ex)
            {
                Logger.Error("ShowCurrent", ex);
                MessageBox.Show(ex.Message, "OfficePictureViewer");
            }
        }
    }
}
