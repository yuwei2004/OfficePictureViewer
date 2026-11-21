using System;
using System.Collections.Generic;
using System.IO;
using DocumentFormat.OpenXml.Packaging;
using Microsoft.Office.Interop.PowerPoint;
// using 命名空间不会导入命名空间名本身，PowerPoint.Shape 需要别名才能解析
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using PS = DocumentFormat.OpenXml.Presentation;

namespace OfficePictureViewer
{
    /// <summary>
    /// PowerPoint 图片提取器（Task#1 实现完成）：
    /// 1) 演示文稿已保存为 OOXML：按形状名在 pptx 包 Slide XML 中直读 media 原始字节（真原图）；
    /// 2) Shape.Export 高分辨率 PNG 回退；
    /// 3) Copy → 剪贴板 EMF → 3 倍率 PNG 兜底。
    /// </summary>
    public sealed class PowerPointImageProvider
    {
        private readonly Microsoft.Office.Interop.PowerPoint.Application _app;
        public PowerPointImageProvider(Microsoft.Office.Interop.PowerPoint.Application app) => _app = app;

        public List<ImageSourceInfo> CollectFromSelection(Selection sel)
        {
            var result = new List<ImageSourceInfo>();
            try
            {
                if (sel == null || sel.Type != PpSelectionType.ppSelectionShapes) return result;
                var range = sel.ShapeRange;
                if (range == null || range.Count == 0) return result;

                for (int i = 1; i <= range.Count; i++)
                {
                    PowerPoint.Shape shape = null;
                    try { shape = range[i]; } catch { continue; }
                    if (shape == null || !IsPictureLike(shape)) continue;

                    var info = Extract(shape);
                    if (info != null) result.Add(info);
                }
            }
            catch (Exception ex)
            {
                Logger.Error("PowerPointImageProvider.CollectFromSelection", ex);
            }
            return result;
        }

        // shape.Type 返回的 MsoShapeType 定义在 office PIA（CI/编译机未引用该程序集），
        // 用 dynamic 绕开编译期类型解析。常量：msoPicture=13，msoLinkedPicture=10，msoPlaceholder=14
        private static bool IsPictureLike(PowerPoint.Shape shape)
        {
            try
            {
                dynamic s = shape;
                int t = Convert.ToInt32(s.Type);
                return t == 13 || t == 10 || t == 14;
            }
            catch { return false; }
        }

        private ImageSourceInfo Extract(PowerPoint.Shape shape)
        {
            string name = null;
            try { name = shape.Name; } catch { }

            // 1) 原始字节直读
            try
            {
                string path = SavedOoxmlPath();
                byte[] original = ExtractOriginalByShapeName(path, name);
                if (original != null)
                    return ImageSourceInfo.FromOriginal(original, ImageSniffer.DetectExtension(original));
            }
            catch (Exception ex) { Logger.Error("PPT original", ex); }

            // 2) Shape.Export 高分辨率 PNG
            try
            {
                byte[] png = ExportShapePng(shape);
                if (png != null)
                    return ImageSourceInfo.FromRendered(png, ".png");
            }
            catch (Exception ex) { Logger.Error("PPT export", ex); }

            // 3) Copy → 剪贴板 EMF → 3x PNG
            try
            {
                shape.Copy();
                var png = EmfRenderer.RenderPng(ClipboardBytes.GetEmf());
                if (png != null)
                    return ImageSourceInfo.FromRendered(png, ".png");
            }
            catch (Exception ex) { Logger.Error("PPT clipboard", ex); }
            return null;
        }

        private string SavedOoxmlPath()
        {
            try
            {
                string path = _app?.ActivePresentation?.FullName;
                if (string.IsNullOrEmpty(path) || !File.Exists(path)) return null;
                string ext = Path.GetExtension(path).ToLowerInvariant();
                return (ext == ".pptx" || ext == ".pptm") ? path : null;
            }
            catch { return null; }
        }

        /// <summary>在 pptx 包所有 Slide 中按形状名找 p:pic → media 原始字节。</summary>
        private static byte[] ExtractOriginalByShapeName(string pptxPath, string shapeName)
        {
            if (string.IsNullOrEmpty(pptxPath) || string.IsNullOrEmpty(shapeName)) return null;
            string temp = Path.Combine(Path.GetTempPath(),
                $"opv-ppt-{Guid.NewGuid():N}{Path.GetExtension(pptxPath)}");
            try
            {
                File.Copy(pptxPath, temp, overwrite: true);
                using var doc = PresentationDocument.Open(temp, false);
                var presPart = doc?.PresentationPart;
                if (presPart == null) return null;

                foreach (var slidePart in presPart.GetPartsOfType<SlidePart>())
                {
                    var slide = slidePart?.Slide;
                    if (slide == null) continue;

                    foreach (var pic in slide.Descendants<PS.Picture>())
                    {
                        var props = pic?.NonVisualPictureProperties?.NonVisualDrawingProperties;
                        if (props == null) continue;
                        if (!string.Equals(props.Name?.Value, shapeName, StringComparison.OrdinalIgnoreCase))
                            continue;

                        string rId = pic?.BlipFill?.Blip?.Embed?.Value;
                        if (string.IsNullOrEmpty(rId)) continue;

                        var part = slidePart.GetPartById(rId);
                        using var s = part.GetStream(FileMode.Open, FileAccess.Read);
                        using var ms = new MemoryStream();
                        s.CopyTo(ms);
                        var bytes = ms.ToArray();
                        if (bytes.Length > 0) return bytes;
                    }
                }
                return null;
            }
            catch (Exception ex)
            {
                Logger.Error("pptx resolve", ex);
                return null;
            }
            finally
            {
                try { File.Delete(temp); } catch { }
            }
        }

        /// <summary>Shape.Export 3 倍分辨率 PNG（未保存文档时的首选回退）。</summary>
        private static byte[] ExportShapePng(PowerPoint.Shape shape)
        {
            string file = Path.Combine(Path.GetTempPath(), $"opv-shape-{Guid.NewGuid():N}.png");
            try
            {
                int w = Math.Max(64, (int)Math.Round(shape.Width * 3f));
                int h = Math.Max(64, (int)Math.Round(shape.Height * 3f));
                shape.Export(file, PpShapeFormat.ppShapeFormatPNG, w, h);
                if (!File.Exists(file)) return null;
                return File.ReadAllBytes(file);
            }
            finally
            {
                try { File.Delete(file); } catch { }
            }
        }
    }
}
