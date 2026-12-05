using System;
using System.IO;

namespace OfficePictureViewer
{
    /// <summary>
    /// 提取出来的"一张图"：优先原始字节（Original），否则为高清渲染回退（Rendered）。
    /// </summary>
    public sealed class ImageSourceInfo
    {
        /// <summary>原始图片字节（来自 OOXML media part），为 null 表示使用了渲染回退。</summary>
        public byte[] OriginalBytes { get; set; }

        /// <summary>渲染回退字节（EMF/PNG 高清导出）。当 OriginalBytes 为 null 时使用。</summary>
        public byte[] RenderedBytes { get; set; }

        /// <summary>是否拿到了真正的原始字节。</summary>
        public bool IsOriginal => OriginalBytes != null && OriginalBytes.Length > 0;

        /// <summary>实际用于显示的字节。</summary>
        public byte[] DisplayBytes => IsOriginal ? OriginalBytes : RenderedBytes;

        /// <summary>扩展名（如 ".png"），未知为 null。</summary>
        public string Extension { get; set; }

        /// <summary>文档中该图片的显示尺寸（EMU 或磅，供信息面板参考）。</summary>
        public double WidthInPoints { get; set; }
        public double HeightInPoints { get; set; }

        /// <summary>文档内图片序号，供导航使用。</summary>
        public int Index { get; set; }

        /// <summary>
        /// 图源标识（Excel：工作表名!形状名；Word：i+字符位置 / f+形状名@锚点位置），
        /// 用于全文档收集后定位双击命中的那张图。
        /// </summary>
        public string SourceId { get; set; }

        public static ImageSourceInfo FromOriginal(byte[] bytes, string ext, int index = 0)
            => new() { OriginalBytes = bytes, Extension = ext, Index = index };

        public static ImageSourceInfo FromRendered(byte[] bytes, string ext, int index = 0)
            => new() { RenderedBytes = bytes, Extension = ext, Index = index };
    }

    /// <summary>日志工具。写入 %LocalAppData%\OfficePictureViewer\log.txt，方便远程排障。</summary>
    public static class Logger
    {
        private static readonly object Gate = new();
        public static void Info(string msg) => Write("INFO", msg);
        public static void Error(string where, Exception ex) => Write("ERROR", $"{where}: {ex}");
        private static void Write(string level, string msg)
        {
            try
            {
                lock (Gate)
                {
                    var dir = Settings.AppDataDir;
                    Directory.CreateDirectory(dir);
                    File.AppendAllText(Path.Combine(dir, "log.txt"),
                        $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} [{level}] {msg}\n");
                }
            }
            catch { /* 日志失败不影响宿主 */ }
        }
    }
}
