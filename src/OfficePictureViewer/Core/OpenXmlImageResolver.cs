using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace OfficePictureViewer
{
    /// <summary>
    /// 从已保存的 OOXML 文件（docx/xlsx/pptx）中提取内嵌图片的原始字节。
    /// Word 打开期间文件被锁定，一律先复制到临时文件再以只读方式打开。
    /// </summary>
    public static class OpenXmlImageResolver
    {
        private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";

        /// <summary>
        /// 按关系 Id 取主文档部件里的 media 原始字节。
        /// </summary>
        public static bool TryGetByRelationshipId(string packagePath, string relId, out byte[] bytes)
        {
            bytes = null;
            if (string.IsNullOrEmpty(packagePath) || string.IsNullOrEmpty(relId)) return false;

            string temp = Path.Combine(Path.GetTempPath(), $"opv-{Guid.NewGuid():N}{Path.GetExtension(packagePath)}");
            try
            {
                File.Copy(packagePath, temp, overwrite: true);
                using var pkg = Open(packagePath: temp);
                var main = GetMainPart(pkg);
                if (main == null) return false;

                var part = main.GetPartById(relId);
                using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
                using var outMs = new MemoryStream();
                stream.CopyTo(outMs);
                bytes = outMs.ToArray();
                return bytes.Length > 0;
            }
            catch (Exception ex)
            {
                Logger.Error($"OpenXml resolve rId={relId}", ex);
                return false;
            }
            finally
            {
                try { File.Delete(temp); } catch { }
            }
        }

        /// <summary>
        /// 在 docx 主文档里按浮动图形的 Name 找到对应 blip 的 rId（Word.Shape 只有 Name 可匹配）。
        /// </summary>
        public static string FindBlipRelIdByShapeName(string docxPath, string shapeName)
        {
            if (string.IsNullOrEmpty(docxPath) || string.IsNullOrEmpty(shapeName)) return null;
            string temp = Path.Combine(Path.GetTempPath(), $"opv-{Guid.NewGuid():N}.docx");
            try
            {
                File.Copy(docxPath, temp, overwrite: true);
                using var pkg = WordprocessingDocument.Open(temp, false);
                var main = pkg?.MainDocumentPart;
                var doc = main?.Document;
                if (doc == null) return null;

                foreach (var blip in doc.Descendants<DocumentFormat.OpenXml.Drawing.Blip>())
                {
                    var anchor = blip.Ancestors<DocumentFormat.OpenXml.Drawing.Wordprocessing.Inline>()
                        .FirstOrDefault() as OpenXmlElement
                        ?? blip.Ancestors<DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>().FirstOrDefault();
                    // OpenXml SDK 3.x 中 <wp:docPr> 对应类名是 DocProperties（不是 DocPr）
                    var docPr = anchor?.GetFirstChild<DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties>()
                        ?? anchor?.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties>().FirstOrDefault();
                    if (docPr != null && string.Equals(docPr.Name?.Value, shapeName, StringComparison.OrdinalIgnoreCase))
                    {
                        // OpenXmlAttribute 是结构体，不能用 ?. ；先 HasAttribute 再取值
                        if (blip.HasAttribute("embed", R.NamespaceName))
                        {
                            return blip.GetAttribute("embed", R.NamespaceName).Value;
                        }
                    }
                }
                return null;
            }
            catch (Exception ex)
            {
                Logger.Error("OpenXml find by name", ex);
                return null;
            }
            finally
            {
                try { File.Delete(temp); } catch { }
            }
        }

        /// <summary>从 Range.WordOpenXML 片段中提取第一个 a:blip 的 r:embed。</summary>
        public static string ExtractFirstBlipRelId(string wordOpenXml)
        {
            if (string.IsNullOrEmpty(wordOpenXml)) return null;
            try
            {
                var doc = XDocument.Parse(wordOpenXml);
                var blip = doc.Descendants(A + "blip").FirstOrDefault();
                return blip?.Attribute(R + "embed")?.Value;
            }
            catch (Exception ex)
            {
                Logger.Error("ExtractBlipRId", ex);
                return null;
            }
        }

        private static OpenXmlPackage Open(string packagePath)
        {
            string ext = Path.GetExtension(packagePath).ToLowerInvariant();
            return ext switch
            {
                ".xlsx" => (OpenXmlPackage)SpreadsheetDocument.Open(packagePath, false),
                ".pptx" => (OpenXmlPackage)PresentationDocument.Open(packagePath, false),
                _ => WordprocessingDocument.Open(packagePath, false)
            };
        }

        private static OpenXmlPart GetMainPart(OpenXmlPackage pkg)
        {
            switch (pkg)
            {
                case WordprocessingDocument w: return w.MainDocumentPart;
                case SpreadsheetDocument s: return s.WorkbookPart;
                case PresentationDocument p: return p.PresentationPart;
                default: return null;
            }
        }
    }
}
