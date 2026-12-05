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
        /// v3.1.1：渲染后自动裁掉四周的纯白边——部分 EMF（如复制粘贴进 Word 的图片）画布
        /// 远大于实际内容（真机实测 10776×957 画布内容只占左侧一小条），"适应窗口"会把内容
        /// 压成细条、满屏白。裁剪策略：从四边向内扫描，遇到首个"非背景色"像素行/列即停；
        /// 阈值容差防止抗锯齿边缘被误裁；裁剪后至少保留 32px（全白图不裁，避免除零/空图）。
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

                var cropped = TrimWhiteBorders(bmp);
                using (cropped)
                using (var outMs = new MemoryStream())
                {
                    cropped.Save(outMs, ImageFormat.Png);
                    return outMs.ToArray();
                }
            }
            catch (Exception ex)
            {
                Logger.Error("EmfRenderer", ex);
                return null;
            }
        }

        /// <summary>白边裁剪的最小保留尺寸：小于此值视为"全白/异常图"，返回原图。</summary>
        private const int MinKeptSize = 32;

        /// <summary>背景判白阈值：RGB 三通道均 ≥ 此值视为背景（留出抗锯齿余量）。</summary>
        private const int BackgroundThreshold = 245;

        /// <summary>
        /// 裁掉位图四周的白边（从每条边向内扫到首个含非背景像素的行/列）。
        /// 全白或裁剪结果过小时返回原 Bitmap 的克隆（调用方负责 Dispose 返回值）。
        /// </summary>
        private static Bitmap TrimWhiteBorders(Bitmap src)
        {
            try
            {
                var rect = FindContentBounds(src);
                if (rect == null) return src.Clone(new Rectangle(0, 0, src.Width, src.Height), src.PixelFormat);
                return src.Clone(rect.Value, src.PixelFormat);
            }
            catch (Exception ex)
            {
                Logger.Error("TrimWhiteBorders", ex);
                return src.Clone(new Rectangle(0, 0, src.Width, src.Height), src.PixelFormat);
            }
        }

        /// <summary>扫描内容边界；整图皆背景返回 null。逐行 GetPixel 太慢，用 LockBits 批量读。</summary>
        private static Rectangle? FindContentBounds(Bitmap src)
        {
            int w = src.Width, h = src.Height;
            var rect = new Rectangle(0, 0, w, h);
            var data = src.LockBits(rect, ImageLockMode.ReadOnly, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            try
            {
                unsafe
                {
                    byte* basePtr = (byte*)data.Scan0;
                    int stride = data.Stride;
                    int top = h, bottom = -1, left = w, right = -1;

                    // 逐像素判定：BMP 内存布局为 BGRA（小端），p[0]=B p[1]=G p[2]=R p[3]=A
                    for (int y = 0; y < h; y++)
                    {
                        byte* row = basePtr + y * stride;
                        for (int x = 0; x < w; x++)
                        {
                            byte* p = row + x * 4;
                            if (p[3] != 0 && (p[2] < BackgroundThreshold || p[1] < BackgroundThreshold || p[0] < BackgroundThreshold))
                            {
                                if (y < top) top = y;
                                if (y > bottom) bottom = y;
                                if (x < left) left = x;
                                if (x > right) right = x;
                            }
                        }
                    }

                    if (bottom < 0) return null; // 全背景：交给调用方返回原图
                    int cw = right - left + 1, ch = bottom - top + 1;
                    if (cw < MinKeptSize || ch < MinKeptSize) return null; // 裁后过小：放弃裁剪
                    return new Rectangle(left, top, cw, ch);
                }
            }
            finally
            {
                src.UnlockBits(data);
            }
        }
    }
}
