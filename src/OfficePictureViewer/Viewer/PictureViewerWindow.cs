using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using Forms = System.Windows.Forms;

namespace OfficePictureViewer
{
    /// <summary>
    /// WPF 查看器窗口 v2.5 纯单图查看器：只显示宿主传入的那一张（Load 单参装载），
    /// 其余文档图片完全不读取（用户决策：大文档后台提取占用明显）。
    /// 缩放/旋转/拖拽平移/复制/保存/系统打开/导出/全屏记忆/GIF 播放能力不变。
    /// 历史记：v2.3~v2.4 的后台渐进加载与 ←/→ 导航已移除。
    /// 纯代码构建 UI，不依赖 XAML 编译，便于 CI。
    /// </summary>
    public partial class PictureViewerWindow : Window
    {
        private const double MinScale = 0.05;
        private const double MaxScale = 12.0;

        private List<ImageSourceInfo> _images = new();
        private int _index;
        private BitmapImage _bitmap;
        private double _scale = 1.0;
        private double _fitScale = 1.0;
        private int _rotation;
        private bool _fullscreen;
        private WindowState _stateBeforeFullscreen = WindowState.Normal;
        private readonly List<string> _tempFiles = new();
        private static string _lastCopyFile;

        private readonly ScaleTransform _zoomTransform = new();
        private readonly RotateTransform _rotateTransform = new();
        private readonly System.Windows.Controls.Image _imageElement;
        private readonly ScrollViewer _scroll;
        private readonly TextBlock _infoText;

        private ImageSourceInfo Current =>
            (_images.Count == 0 || _index < 0 || _index >= _images.Count) ? null : _images[_index];

        public PictureViewerWindow()
        {
            Title = "OfficePictureViewer";
            Width = 1000;
            Height = 720;
            WindowStartupLocation = WindowStartupLocation.CenterScreen;
            Background = new SolidColorBrush(Color.FromRgb(24, 24, 28));

            _imageElement = new System.Windows.Controls.Image
            {
                Stretch = Stretch.None
            };
            // LayoutTransform（而非 RenderTransform）：参与布局，ScrollViewer 的 ExtentSize
            // 随缩放变化——放大后可滚动到全部内容，旋转 90° 后的越界部分也可达
            _imageElement.LayoutTransform = new TransformGroup { Children = { _zoomTransform, _rotateTransform } };
            _scroll = new ScrollViewer
            {
                Content = _imageElement,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                Background = new SolidColorBrush(Color.FromRgb(16, 16, 20))
            };

            var bar = new StackPanel { Orientation = Orientation.Horizontal };
            bar.Children.Add(MakeButton("−", () => ZoomAt(_scale / 1.25, ViewportCenter())));
            bar.Children.Add(MakeButton("100%", () => ZoomAt(1.0, ViewportCenter())));
            bar.Children.Add(MakeButton("+", () => ZoomAt(_scale * 1.25, ViewportCenter())));
            bar.Children.Add(MakeButton("适应窗口", () => { UpdateFit(); ZoomAt(_fitScale, ViewportCenter()); }));
            bar.Children.Add(MakeButton("旋转", Rotate));
            bar.Children.Add(MakeButton("复制", CopyCurrent));
            bar.Children.Add(MakeButton("保存", SaveCurrent));
            bar.Children.Add(MakeButton("打开", OpenExternal));
            bar.Children.Add(MakeButton("导出全部", ExportAll));

            _infoText = new TextBlock
            {
                Foreground = Brushes.Gainsboro,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(12, 0, 0, 0),
                FontSize = 12,
                TextTrimming = TextTrimming.CharacterEllipsis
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

            PreviewKeyDown += OnPreviewKeyDown;
            PreviewMouseWheel += OnWheel;
            _imageElement.MouseLeftButtonDown += OnImageMouseDown;
            _scroll.PreviewMouseLeftButtonDown += OnDragStart;
            _scroll.PreviewMouseMove += OnDragMove;
            _scroll.PreviewMouseLeftButtonUp += OnDragEnd;
            _scroll.MouseLeave += OnDragEnd;
            _scroll.LostMouseCapture += OnLostMouseCapture;
            Closed += (s, e) => CleanupTempFiles();

            // 全屏偏好（回应上游 issue #5：全屏/窗口化可配置并记忆）
            _fullscreen = Settings.Instance.FullscreenDefault;
            if (_fullscreen)
            {
                WindowStyle = WindowStyle.None;
                WindowState = WindowState.Maximized;
            }
        }

        private static Button MakeButton(string label, Action onClick)
        {
            var btn = new Button
            {
                Content = label,
                Margin = new Thickness(6, 8, 0, 8),
                MinWidth = 52,
                Padding = new Thickness(8, 2, 8, 2)
            };
            btn.Click += (s, e) => onClick();
            return btn;
        }

        #region 缩放与视图

        private Point ViewportCenter() =>
            new Point(Math.Max(0, _scroll.ViewportWidth / 2), Math.Max(0, _scroll.ViewportHeight / 2));

        /// <summary>
        /// 锚点缩放（LayoutTransform 语义）：缩放后内容坐标 = 原坐标 × ratio，
        /// 保持锚点下内容不动 → 新偏移 O' = (O + A)×r − A（A 为锚点在视口内的坐标）。
        /// </summary>
        private void ZoomAt(double newScale, Point anchorInScroll)
        {
            double oldScale = _scale;
            double oldOffsetX = _scroll.HorizontalOffset;
            double oldOffsetY = _scroll.VerticalOffset;

            _scale = Math.Max(MinScale, Math.Min(MaxScale, newScale));
            _zoomTransform.ScaleX = _scale;
            _zoomTransform.ScaleY = _scale;
            _scroll.UpdateLayout(); // LayoutTransform 参与布局，先同步完成测量，随后的偏移设置才有效

            if (oldScale > 0 && Math.Abs(_scale - oldScale) > 0.0001)
            {
                double ratio = _scale / oldScale;
                _scroll.ScrollToHorizontalOffset((oldOffsetX + anchorInScroll.X) * ratio - anchorInScroll.X);
                _scroll.ScrollToVerticalOffset((oldOffsetY + anchorInScroll.Y) * ratio - anchorInScroll.Y);
            }
            UpdateInfo();
        }

        private void OnWheel(object sender, MouseWheelEventArgs e)
        {
            if ((Keyboard.Modifiers & ModifierKeys.Control) != ModifierKeys.Control) return;
            Point anchor = e.GetPosition(_scroll);
            ZoomAt(e.Delta > 0 ? _scale * 1.15 : _scale / 1.15, anchor);
            e.Handled = true;
        }

        private void OnImageMouseDown(object sender, MouseButtonEventArgs e)
        {
            if (e.ClickCount != 2) return;
            // 双击在 适应窗口 与 100% 之间切换
            bool atFull = Math.Abs(_scale - 1.0) < 0.02;
            double target = atFull ? _fitScale : 1.0;
            Point anchor = e.GetPosition(_scroll);
            ZoomAt(target, anchor);
            e.Handled = true;
        }

        #region 拖拽平移（按住左键拖动滚动，v2.2）

        // 延迟捕获：按下时不立即 CaptureMouse（避免劫持滚动条拖动与吃掉双击第二击），
        // 移动超过阈值才进入拖拽态；捕获被其他元素（如滚动条 thumb）夺走时由
        // LostMouseCapture 复位拖拽状态
        private Point? _dragOrigin;
        private double _dragStartOffsetX;
        private double _dragStartOffsetY;
        private bool _dragActive;

        private void OnDragStart(object sender, MouseButtonEventArgs e)
        {
            // 滚动条自身区域不参与图像拖拽（否则滚动条 thumb 拖不动）
            if (e.Source is System.Windows.Controls.Primitives.ScrollBar) return;
            // 双击交给 OnImageMouseDown
            if (e.ClickCount == 2) return;
            _dragOrigin = e.GetPosition(_scroll);
            _dragStartOffsetX = _scroll.HorizontalOffset;
            _dragStartOffsetY = _scroll.VerticalOffset;
            _dragActive = false;
        }
        private void OnDragMove(object sender, MouseEventArgs e)
        {
            if (_dragOrigin == null) return;
            if (!_dragActive)
            {
                // 按下后移动超过 6px 才进入拖拽（并捕获），单击/双击不受影响
                var pos = e.GetPosition(_scroll);
                double dx = pos.X - _dragOrigin.Value.X;
                double dy = pos.Y - _dragOrigin.Value.Y;
                if (Math.Abs(dx) < 6 && Math.Abs(dy) < 6) return;
                _dragActive = true;
                _scroll.CaptureMouse();
            }
            var p = e.GetPosition(_scroll);
            _scroll.ScrollToHorizontalOffset(_dragStartOffsetX - (p.X - _dragOrigin.Value.X));
            _scroll.ScrollToVerticalOffset(_dragStartOffsetY - (p.Y - _dragOrigin.Value.Y));
        }

        private void OnDragEnd(object sender, MouseEventArgs e)
        {
            if (_dragOrigin == null) return;
            _dragOrigin = null;
            _dragActive = false;
            if (_scroll.IsMouseCaptured) _scroll.ReleaseMouseCapture();
        }

        /// <summary>捕获被其他元素夺走（如用户开始拖滚动条 thumb）时复位拖拽状态（评审 P2-4）。</summary>
        private void OnLostMouseCapture(object sender, MouseEventArgs e)
        {
            // Mouse.Captured 是全局捕获持有者；仍归 _scroll 或其子元素时不复位
            var captured = Mouse.Captured;
            if (captured == null || !ReferenceEquals(captured, _scroll))
            {
                _dragOrigin = null;
                _dragActive = false;
            }
        }

        #endregion

        private void Rotate()
        {
            _rotation = (_rotation + 90) % 360;
            _rotateTransform.Angle = _rotation;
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

        #endregion

        #region 复制 / 保存 / 打开 / 导出

        /// <summary>一键复制：原始字节图片走文件 drop 零转码，其余复制渲染画面。</summary>
        private void CopyCurrent()
        {
            var info = Current;
            if (info?.DisplayBytes == null) return;
            try
            {
                string ext = (info.Extension ?? string.Empty).ToLowerInvariant();
                if (info.IsOriginal &&
                    (ext == ".png" || ext == ".jpg" || ext == ".jpeg" || ext == ".gif" || ext == ".bmp"))
                {
                    string path = WriteTempFile(info, "opv-copy");
                    _lastCopyFile = path; // 粘贴完成后由下一次复制或进程退出前清理
                    var files = new StringCollection { path };
                    var data = new DataObject();
                    data.SetFileDropList(files);
                    Clipboard.SetDataObject(data, true);
                    ShowToast("已复制到剪贴板");
                }
                else
                {
                    Clipboard.SetImage(_bitmap);
                    ShowToast("已复制画面（原图字节不可用时复制渲染）");
                }
            }
            catch (Exception ex)
            {
                Logger.Error("CopyCurrent", ex);
            }
        }

        /// <summary>信息栏一次性提示：旧提示以"已"开头，先剥掉再叠加新的（信息栏本体以扩展名开头，不受影响）。</summary>
        private void ShowToast(string message)
        {
            string baseInfo = _infoText.Text;
            if (baseInfo.StartsWith("已", StringComparison.Ordinal))
            {
                int sep = baseInfo.IndexOf(" · ", StringComparison.Ordinal);
                if (sep > 0) baseInfo = baseInfo.Substring(sep + 3);
            }
            _infoText.Text = message + " · " + baseInfo;
        }

        private void SaveCurrent()
        {
            var info = Current;
            if (info?.DisplayBytes == null) return;
            try
            {
                string ext = string.IsNullOrEmpty(info.Extension) ? ".png" : info.Extension;
                var dlg = new Microsoft.Win32.SaveFileDialog
                {
                    FileName = $"opv-image-{_index + 1}{ext}",
                    DefaultExt = ext,
                    Filter = $"图片 (*{ext})|*{ext}|所有文件 (*.*)|*.*",
                    OverwritePrompt = true,
                    InitialDirectory = Settings.Instance.LastExportDir // 记忆上次目录
                };
                if (dlg.ShowDialog(this) == true)
                {
                    File.WriteAllBytes(dlg.FileName, info.DisplayBytes);
                    Settings.Instance.LastExportDir = System.IO.Path.GetDirectoryName(dlg.FileName);
                }
            }
            catch (Exception ex)
            {
                Logger.Error("SaveCurrent", ex);
                MessageBox.Show(ex.Message, "保存失败");
            }
        }

        /// <summary>用系统看图器打开：原始字节落临时文件后 ShellExecute，零转码。</summary>
        private void OpenExternal()
        {
            var info = Current;
            if (info?.DisplayBytes == null) return;
            try
            {
                string path = WriteTempFile(info, "opv-open");
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                {
                    FileName = path,
                    UseShellExecute = true
                });
            }
            catch (Exception ex)
            {
                Logger.Error("OpenExternal", ex);
                MessageBox.Show(ex.Message, "打开失败");
            }
        }

        /// <summary>批量导出：把当前图源列表全部写出到用户选定目录（v2.5 单图时即导出这一张，行为自然退化）。</summary>
        private void ExportAll()
        {
            if (_images.Count == 0) return;
            try
            {
                using var dlg = new Forms.FolderBrowserDialog
                {
                    Description = "选择导出目录",
                    SelectedPath = Settings.Instance.LastExportDir // 记忆上次目录
                };
                var owner = new WindowHandle(new WindowInteropHelper(this).Handle);
                if (dlg.ShowDialog(owner) != Forms.DialogResult.OK) return;

                Settings.Instance.LastExportDir = dlg.SelectedPath;
                int n = 0;
                for (int i = 0; i < _images.Count; i++)
                {
                    byte[] bytes = _images[i].DisplayBytes;
                    if (bytes == null) continue;
                    string ext = string.IsNullOrEmpty(_images[i].Extension) ? ".png" : _images[i].Extension;
                    string target = UniquePath(Path.Combine(dlg.SelectedPath, $"opv-image-{i + 1:D3}{ext}"));
                    File.WriteAllBytes(target, bytes);
                    n++;
                }
                _infoText.Text = $"已导出 {n}/{_images.Count} 张到 {dlg.SelectedPath}";
            }
            catch (Exception ex)
            {
                Logger.Error("ExportAll", ex);
                MessageBox.Show(ex.Message, "导出失败");
            }
        }

        /// <summary>原始字节写临时文件（统一登记，窗口关闭时清理）。渲染回退图片为 PNG。</summary>
        private string WriteTempFile(ImageSourceInfo info, string prefix)
        {
            string ext = string.IsNullOrEmpty(info.Extension) ? ".png" : info.Extension;
            string path = Path.Combine(Path.GetTempPath(), $"{prefix}-{Guid.NewGuid():N}{ext}");
            File.WriteAllBytes(path, info.DisplayBytes);
            _tempFiles.Add(path);
            return path;
        }

        private void CleanupTempFiles()
        {
            // opv-copy 文件可能还在用户剪贴板里等着粘贴，保留到进程退出；
            // 其余（opv-open / opv-export）立即清理
            foreach (var f in _tempFiles)
            {
                if (f == _lastCopyFile) continue;
                try { File.Delete(f); } catch { }
            }
            _tempFiles.Clear();
            // 延迟清理上一次复制文件：给剪贴板 60 秒窗口
            if (_lastCopyFile != null)
            {
                string path = _lastCopyFile;
                _lastCopyFile = null;
                var timer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(60) };
                timer.Tick += (s, e) => { try { File.Delete(path); } catch { } timer.Stop(); };
                timer.Start();
            }
        }

        private static string UniquePath(string path)
        {
            if (!File.Exists(path)) return path;
            string dir = Path.GetDirectoryName(path);
            string name = Path.GetFileNameWithoutExtension(path);
            string ext = Path.GetExtension(path);
            for (int i = 1; i < 1000; i++)
            {
                string candidate = Path.Combine(dir, $"{name}-{i}{ext}");
                if (!File.Exists(candidate)) return candidate;
            }
            return Path.Combine(dir, $"{name}-{Guid.NewGuid():N}{ext}");
        }

        private sealed class WindowHandle : System.Windows.Forms.IWin32Window
        {
            public IntPtr Handle { get; }
            public WindowHandle(IntPtr handle) => Handle = handle;
        }

        #endregion

        #region 键盘 / 全屏

        private void OnPreviewKeyDown(object sender, KeyEventArgs e)
        {
            var mods = Keyboard.Modifiers;
            if (mods == ModifierKeys.Control && e.Key == Key.C) { CopyCurrent(); e.Handled = true; }
            else if (mods == ModifierKeys.Control && e.Key == Key.S) { SaveCurrent(); e.Handled = true; }
            else if (mods == ModifierKeys.Control && e.Key == Key.E) { ExportAll(); e.Handled = true; }
            else if (e.Key == Key.F11) { ToggleFullscreen(); e.Handled = true; }
            else if (e.Key == Key.Escape)
            {
                if (_fullscreen) { ToggleFullscreen(); }
                else { _bitmap = null; Close(); }
                e.Handled = true;
            }
            else if (e.Key == Key.Enter && !(e.Source is Button)) { OpenExternal(); e.Handled = true; }
        }

        private void ToggleFullscreen()
        {
            _fullscreen = !_fullscreen;
            if (_fullscreen)
            {
                _stateBeforeFullscreen = WindowState;
                WindowStyle = WindowStyle.None;
                WindowState = WindowState.Maximized;
            }
            else
            {
                WindowStyle = WindowStyle.SingleBorderWindow;
                WindowState = _stateBeforeFullscreen; // 恢复进入前的最大化/正常状态
            }
            Settings.Instance.FullscreenDefault = _fullscreen; // 记忆偏好
        }

        #endregion

        #region 图源装载与信息栏

        /// <summary>装载单张图片（v2.5 纯单图模式）：只显示传入的这一张。</summary>
        public void Load(ImageSourceInfo info)
        {
            _images = new List<ImageSourceInfo> { info };
            _index = 0;
            ShowCurrent();
        }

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
                _rotateTransform.Angle = 0;
                _scroll.ScrollToHome();

                // v2.5 单图模式：不再有 1/1 计数，只标注图片来源类型
                Title = "OfficePictureViewer — " + (info.IsOriginal ? "原图" : "渲染回退");

                // 布局完成后计算"适应窗口"缩放
                Dispatcher.BeginInvoke(new Action(() =>
                {
                    UpdateFit();
                    ZoomAt(_fitScale, ViewportCenter());
                }), DispatcherPriority.Loaded);
            }
            catch (Exception ex)
            {
                Logger.Error("ShowCurrent", ex);
                MessageBox.Show(ex.Message, "OfficePictureViewer");
            }
        }

        private void UpdateInfo()
        {
            var info = Current;
            if (info == null) { _infoText.Text = ""; return; }
            string sizeKb = info.DisplayBytes == null
                ? "?"
                : (info.DisplayBytes.Length / 1024.0).ToString("0.#") + " KB";
            string dim = _bitmap == null ? "?" : $"{_bitmap.PixelWidth}×{_bitmap.PixelHeight}";
            _infoText.Text = $"{info.Extension ?? "?"} · {dim} · {sizeKb} · "
                           + (info.IsOriginal ? "原始字节" : "渲染回退")
                           + (_rotation != 0 ? $" · 已旋转{_rotation}°" : "")
                           + $" · 缩放 {_scale * 100:0}%"
                           + " · Ctrl+C 复制 / Ctrl+S 保存 / Enter 打开 / Ctrl+E 导出 / F11 全屏";
        }

        #endregion
    }
}
