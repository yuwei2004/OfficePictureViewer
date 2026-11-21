using System;
using System.IO;
using System.Drawing;
using System.Drawing.Imaging;
using System.Drawing.Drawing2D;

namespace OfficePictureViewer
{
    /// <summary>EMF 元文件 → 高倍率 PNG 渲染（未保存文档时的兜底通道）。</summary>
    public static class EmfRenderer
    {
        /// <summary>
        /// 把 EMF 字节按指定倍率重渲染为 PNG。倍率越高越清晰（相对 v1 的 1x 有数量级提升）。
        /// </summary>
        public static byte[] RenderPng(byte[] emfBytes, double scale = 3.0)
        {
            if (emfBytes == null || emfBytes.Length == 0) return null;
            try
            {
                using var ms = new MemoryStream(emfBytes);
                using var meta = new Metafile(ms);
                int w = Math.Max(1, (int)Math.Round(meta.Width * scale));
                int h = Math.Max(1, (int)Math.Round(meta.Height * scale));

                using var bmp = new Bitmap(w, h);
                using (Graphics g = Graphics.FromImage(bmp))
                {
                    g.Clear(Color.White);
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.DrawImage(meta, 0, 0, w, h);
                }
                using var outMs = new MemoryStream();
                bmp.Save(outMs, ImageFormat.Png);
                return outMs.ToArray();
            }
            catch (Exception ex)
            {
                Logger.Error("EmfRenderer", ex);
                return null;
            }
        }
    }
}
