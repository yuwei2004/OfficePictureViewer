using System;
using System.Collections.Generic;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;

namespace OfficePictureViewer
{
    /// <summary>
    /// WPF 查看器窗口 v2.0（Task#4 实现完成）：
    /// 适应窗口 / 100% / 按钮与 Ctrl+滚轮缩放 / 旋转 / 底部信息栏（格式·尺寸·大小·来源·缩放比）；
    /// 纯代码构建 UI，不依赖 XAML 编译，便于 CI。
    /// </summary>
    public partial class PictureViewerWindow : Window
    {
        private List<ImageSourceInfo> _images = new();
        private int _index;
        private BitmapImage _bitmap;
        private double _scale = 1.0;
        private double _fitScale = 1.0;
        private int _rotation;
        private readonly ScaleTransform _zoom = new();
        private readonly RotateTransform _rotate = new();
        private readonly System.Windows.Controls.Image _imageElement;
        private readonly ScrollViewer _scroll;
        private readonly TextBlock _infoText;

        public PictureViewerWindow()
        {
            Title = "OfficePictureViewer";
            Width = 1000;
            Height = 720;
            WindowStartupLocation = WindowStartupLocation.CenterScreen;
            Background = new SolidColorBrush(Color.FromRgb(24, 24, 28));

            _imageElement = new System.Windows.Controls.Image
            {
                Stretch = Stretch.None,
                RenderTransformOrigin = new Point(0.5, 0.5),
                RenderTransform = new TransformGroup { Children = { _zoom, _rotate } }
            };
            _scroll = new ScrollViewer
            {
                Content = _imageElement,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                Background = new SolidColorBrush(Color.FromRgb(16, 16, 20))
            };

            var bar = new StackPanel { Orientation = Orientation.Horizontal };
            bar.Children.Add(MakeButton("−", () => ApplyScale(_scale / 1.25)));
            bar.Children.Add(MakeButton("100%", () => ApplyScale(1.0)));
            bar.Children.Add(MakeButton("+", () => ApplyScale(_scale * 1.25)));
            bar.Children.Add(MakeButton("适应窗口", () => ApplyScale(_fitScale)));
            bar.Children.Add(MakeButton("旋转", Rotate));

            _infoText = new TextBlock
            {
                Foreground = Brushes.Gainsboro,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(12, 0, 0, 0),
                FontSize = 12
            };
            var infoHost = new Border
            {
                Child = _infoText,
                Padding = new Thickness(10, 6, 10, 6),
                Background = new SolidColorBrush(Color.FromRgb(32, 32, 38))
            };

            var root = new Grid();
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            Grid.SetRow(bar, 0);
            Grid.SetRow(_scroll, 1);
            Grid.SetRow(infoHost, 2);
            root.Children.Add(bar);
            root.Children.Add(_scroll);
            root.Children.Add(infoHost);
            Content = root;

            PreviewKeyDown += (s, e) =>
            {
                if (e.Key == Key.Escape) { _bitmap = null; Close(); }
                else if (e.Key == Key.Left) Navigate(-1);
                else if (e.Key == Key.Right) Navigate(1);
            };
            PreviewMouseWheel += OnWheel;
        }

        private static Button MakeButton(string label, Action onClick)
        {
            var btn = new Button
            {
                Content = label,
                Margin = new Thickness(6, 8, 0, 8),
                MinWidth = 64,
                Padding = new Thickness(8, 2, 8, 2)
            };
            btn.Click += (s, e) => onClick();
            return btn;
        }

        private void Rotate()
        {
            _rotation = (_rotation + 90) % 360;
            _rotate.Angle = _rotation;
            UpdateInfo();
        }

        private void OnWheel(object sender, MouseWheelEventArgs e)
        {
            if ((Keyboard.Modifiers & ModifierKeys.Control) != ModifierKeys.Control) return;
            ApplyScale(e.Delta > 0 ? _scale * 1.15 : _scale / 1.15);
            e.Handled = true;
        }

        private void ApplyScale(double value)
        {
            _scale = Math.Max(0.05, Math.Min(10.0, value));
            _zoom.ScaleX = _scale;
            _zoom.ScaleY = _scale;
            UpdateInfo();
        }

        private void UpdateFit()
        {
            if (_bitmap == null) { _fitScale = 1.0; return; }
            double vw = _scroll.ViewportWidth > 8 ? _scroll.ViewportWidth : _scroll.ActualWidth - 16;
            double vh = _scroll.ViewportHeight > 8 ? _scroll.ViewportHeight : _scroll.ActualHeight - 16;
            if (vw <= 8 || vh <= 8) { _fitScale = 1.0; return; }
            double sx = vw / _bitmap.PixelWidth;
            double sy = vh / _bitmap.PixelHeight;
            _fitScale = Math.Min(1.0, Math.Min(sx, sy)); // 不放大超过 100%
        }

        private void UpdateInfo()
        {
            if (_images.Count == 0 || _index >= _images.Count) { _infoText.Text = ""; return; }
            var info = _images[_index];
            string sizeKb = info.DisplayBytes == null
                ? "?"
                : (info.DisplayBytes.Length / 1024.0).ToString("0.#") + " KB";
            string dim = _bitmap == null ? "?" : $"{_bitmap.PixelWidth}×{_bitmap.PixelHeight}";
            _infoText.Text = $"{info.Extension ?? "?"} · {dim} · {sizeKb} · "
                           + (info.IsOriginal ? "原始字节" : "渲染回退")
                           + (_rotation != 0 ? $" · 已旋转{_rotation}°" : "")
                           + $" · 缩放 {_scale * 100:0}%";
        }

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
                _rotation = 0;
                _rotate.Angle = 0;

                Title = $"OfficePictureViewer — {_index + 1}/{_images.Count}"
                      + (info.IsOriginal ? "（原图）" : "（渲染回退）");

                // 布局完成后计算"适应窗口"缩放
                Dispatcher.BeginInvoke(new Action(() =>
                {
                    UpdateFit();
                    ApplyScale(_fitScale);
                }), DispatcherPriority.Loaded);
            }
            catch (Exception ex)
            {
                Logger.Error("ShowCurrent", ex);
                MessageBox.Show(ex.Message, "OfficePictureViewer");
            }
        }
    }
}
