using System;
using System.Collections.Generic;
using System.IO;
using DocumentFormat.OpenXml.Packaging;
using Microsoft.Office.Interop.Excel;
using DS = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace OfficePictureViewer
{
    /// <summary>
    /// Excel 图片提取器（Task#1 实现完成）：
    /// 1) 工作簿已保存为 OOXML：按形状名在 xlsx 包 DrawingML 中直读 media 原始字节（真原图）；
    /// 2) 未保存/找不到：CopyPicture → EnhMetaFileBits → 3 倍率 PNG 渲染回退。
    /// </summary>
    public sealed class ExcelImageProvider
    {
        private readonly Microsoft.Office.Interop.Excel.Application _app;
        public ExcelImageProvider(Microsoft.Office.Interop.Excel.Application app) => _app = app;

        public List<ImageSourceInfo> CollectFromWorksheet(Worksheet ws, Range target)
        {
            var result = new List<ImageSourceInfo>();
            if (ws == null || target == null) return result;
            try
            {
                int r1 = target.Row, c1 = target.Column;
                int r2 = r1 + target.Rows.Count - 1;
                int c2 = c1 + target.Columns.Count - 1;

                foreach (Shape shape in ws.Shapes)
                {
                    if (!IsPicture(shape)) continue;
                    bool hit;
                    try
                    {
                        var tl = shape.TopLeftCell;
                        var br = shape.BottomRightCell;
                        hit = tl.Row <= r2 && br.Row >= r1 && tl.Column <= c2 && br.Column >= c1;
                    }
                    catch { continue; }
                    if (!hit) continue;

                    var info = Extract(ws, shape);
                    if (info != null) result.Add(info);
                }
            }
            catch (Exception ex)
            {
                Logger.Error("ExcelImageProvider.CollectFromWorksheet", ex);
            }
            return result;
        }

        // shape.Type 返回的 MsoShapeType 定义在 office PIA（CI/编译机未引用该程序集），
        // 用 dynamic 绕开编译期类型解析，运行时与常量比较：msoPicture=13，msoLinkedPicture=10
        private static bool IsPicture(Shape shape)
        {
            try
            {
                dynamic s = shape;
                int t = Convert.ToInt32(s.Type);
                return t == 13 || t == 10;
            }
            catch { return false; }
        }

        private ImageSourceInfo Extract(Worksheet ws, Shape shape)
        {
            string name = null;
            try { name = shape.Name; } catch { }

            // 1) 原始字节直读（双击命中区域的图片形状）
            try
            {
                string path = SavedOoxmlPath(ws);
                byte[] original = ExtractOriginalByShapeName(path, name);
                if (original != null)
                    return ImageSourceInfo.FromOriginal(original, ImageSniffer.DetectExtension(original));
            }
            catch (Exception ex) { Logger.Error("Excel original", ex); }

            // 2) 渲染回退：CopyPicture → 剪贴板 EMF → 3x PNG
            try
            {
                shape.CopyPicture(XlPictureAppearance.xlScreen, XlCopyPictureFormat.xlPicture);
                var png = EmfRenderer.RenderPng(ClipboardBytes.GetEmf());
                if (png != null)
                    return ImageSourceInfo.FromRendered(png, ".png");
            }
            catch (Exception ex) { Logger.Error("Excel fallback", ex); }
            return null;
        }

        private static string SavedOoxmlPath(Worksheet ws)
        {
            try
            {
                var wb = (Workbook)ws.Parent;
                string path = wb?.FullName;
                if (string.IsNullOrEmpty(path) || !File.Exists(path)) return null;
                string ext = Path.GetExtension(path).ToLowerInvariant();
                return (ext == ".xlsx" || ext == ".xlsm") ? path : null;
            }
            catch { return null; }
        }

        /// <summary>在 xlsx 包所有工作表的 Drawing 中按形状名找 blip → media 原始字节。</summary>
        private static byte[] ExtractOriginalByShapeName(string xlsxPath, string shapeName)
        {
            if (string.IsNullOrEmpty(xlsxPath) || string.IsNullOrEmpty(shapeName)) return null;
            string temp = Path.Combine(Path.GetTempPath(),
                $"opv-xl-{Guid.NewGuid():N}{Path.GetExtension(xlsxPath)}");
            try
            {
                File.Copy(xlsxPath, temp, overwrite: true);
                using var doc = SpreadsheetDocument.Open(temp, false);
                var wbPart = doc?.WorkbookPart;
                if (wbPart == null) return null;

                foreach (var wsPart in wbPart.GetPartsOfType<WorksheetPart>())
                {
                    var drawing = wsPart.DrawingsPart;
                    var root = drawing?.WorksheetDrawing;
                    if (root == null) continue;

                    foreach (var pic in root.Descendants<DS.Picture>())
                    {
                        var props = pic?.NonVisualPictureProperties?.NonVisualDrawingProperties;
                        if (props == null) continue;
                        if (!string.Equals(props.Name?.Value, shapeName, StringComparison.OrdinalIgnoreCase))
                            continue;

                        string rId = pic?.BlipFill?.Blip?.Embed?.Value;
                        if (string.IsNullOrEmpty(rId)) continue;

                        var part = drawing.GetPartById(rId);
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
                Logger.Error("xlsx resolve", ex);
                return null;
            }
            finally
            {
                try { File.Delete(temp); } catch { }
            }
        }
    }
}
