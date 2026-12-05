using System.Windows;

namespace OfficePictureViewer
{
    /// <summary>查看器启动入口：启动与单实例管理（v2.5 纯单图语义：只装载宿主传入的那一张，会话生命周期回归宿主层）。</summary>
    public static class ViewerLauncher
    {
        private static PictureViewerWindow _window;

        /// <summary>
        /// 单图打开（v2.5）：只显示传入的这一张，不再后台补齐其余图片（用户决策：大文档
        /// 后台提取占用明显）。窗口已存在时直接换图并激活（单实例复用）。
        /// 不做 try/catch 兜底：查看器不再持有 session，构造/装载失败原样上抛，
        /// 由上层入口（Connect.OnViewSelected 等）的 try/catch + Logger 统一记录。
        /// </summary>
        public static void Open(ImageSourceInfo image)
        {
            // 防御性守卫（现行宿主调用链不可达，三处调用前均有空图保护）：
            // 静默返回并留痕，便于排障时确认是否出现过异常空参
            if (image?.DisplayBytes == null || image.DisplayBytes.Length == 0)
            {
                Logger.Info("Open: 收到空图源（防御分支），忽略");
                return;
            }
            if (_window != null && _window.IsLoaded)
            {
                _window.Load(image);
                _window.Activate();
                return;
            }
            _window = new PictureViewerWindow();
            _window.Closed += (s, e) => _window = null;
            _window.Load(image);
            _window.Show();
        }
    }
}
