using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace OfficePictureViewer
{
    /// <summary>
    /// 从已保存的 OOXML 文件（docx/xlsx）中提取内嵌图片的原始字节。
    /// Word 打开期间文件被锁定，一律先复制到临时文件再以只读方式打开。
    /// v2.1：新增 PackageSession —— 一次复制包副本、会话内服务全部 rId/按名查找，
    /// 避免"每张图整包复制一次"导致百图文档双击冻结数秒（评审 P2-3）。
    /// </summary>
    public static class OpenXmlImageResolver
    {
        private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";

        /// <summary>
        /// 包会话：临时副本 + 打开的 OpenXmlPackage。一次复制，多次查询。
        /// 用法：using (var session = PackageSession.Open(docPath)) { ... }
        /// </summary>
        public sealed class PackageSession : IDisposable
        {
            private readonly string _temp;
            private readonly OpenXmlPackage _package;

            internal OpenXmlPackage Package => _package;
            internal WordprocessingDocument WordDoc => _package as WordprocessingDocument;
            internal SpreadsheetDocument XlsxDoc => _package as SpreadsheetDocument;

            private PackageSession(string temp, OpenXmlPackage package)
            {
                _temp = temp;
                _package = package;
            }

            public static PackageSession Open(string packagePath)
            {
                if (string.IsNullOrEmpty(packagePath) || !File.Exists(packagePath)) return null;
                string ext = Path.GetExtension(packagePath).ToLowerInvariant();
                if (ext != ".docx" && ext != ".docm" && ext != ".xlsx" && ext != ".xlsm") return null;

                string temp = Path.Combine(Path.GetTempPath(), $"opv-s-{Guid.NewGuid():N}{ext}");
                try
                {
                    File.Copy(packagePath, temp, overwrite: true);
                    var pkg = ext == ".xlsx" || ext == ".xlsm"
                        ? (OpenXmlPackage)SpreadsheetDocument.Open(temp, false)
                        : WordprocessingDocument.Open(temp, false);
                    return new PackageSession(temp, pkg);
                }
                catch (Exception ex)
                {
                    Logger.Error("PackageSession.Open", ex);
                    try { File.Delete(temp); } catch { }
                    return null;
                }
            }

            public void Dispose()
            {
                try { _package?.Dispose(); } catch { }
                try { File.Delete(_temp); } catch { }
            }
        }

        /// <summary>会话内按关系 Id 取字节。rId 不存在或部件缺失返回 false。</summary>
        public static bool TryGetByRelationshipId(PackageSession session, string relId, out byte[] bytes)
        {
            bytes = null;
            if (session?.Package == null || string.IsNullOrEmpty(relId)) return false;
            try
            {
                OpenXmlPart part;
                if (session.WordDoc != null)
                {
                    var main = session.WordDoc.MainDocumentPart;
                    if (main == null) return false;
                    part = main.GetPartById(relId);
                }
                else if (session.XlsxDoc != null)
                {
                    var main = session.XlsxDoc.WorkbookPart;
                    if (main == null) return false;
                    part = main.GetPartById(relId);
                }
                else return false;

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
        }

        /// <summary>
        /// 单次查询版（保留给低频路径）：按关系 Id 取主文档部件里的 media 原始字节。
        /// </summary>
        public static bool TryGetByRelationshipId(string packagePath, string relId, out byte[] bytes)
        {
            bytes = null;
            if (string.IsNullOrEmpty(packagePath) || string.IsNullOrEmpty(relId)) return false;
            using var session = PackageSession.Open(packagePath);
            return TryGetByRelationshipId(session, relId, out bytes);
        }

        /// <summary>
        /// 会话内在 docx 全部部件（正文/页眉/页脚/脚注）里按浮动图形 Name 找 blip 的 rId。
        /// Word 的 Shape.Name 对应 drawing 里的 wp:docPr/@name（OpenXml SDK 3.x 类名 DocProperties）。
        /// </summary>
        public static string FindBlipRelIdByShapeName(PackageSession session, string shapeName)
        {
            if (session?.WordDoc?.MainDocumentPart == null || string.IsNullOrEmpty(shapeName)) return null;
            try
            {
                var main = session.WordDoc.MainDocumentPart;
                foreach (var part in EnumerateDocumentParts(main))
                {
                    OpenXmlElement root = null;
                    try
                    {
                        if (part is DocumentFormat.OpenXml.Packaging.MainDocumentPart m) root = m.Document;
                        else if (part is DocumentFormat.OpenXml.Packaging.HeaderPart h) root = h.Header;
                        else if (part is DocumentFormat.OpenXml.Packaging.FooterPart f) root = f.Footer;
                        else if (part is DocumentFormat.OpenXml.Packaging.FootnotesPart fn) root = fn.Footnotes;
                        else if (part is DocumentFormat.OpenXml.Packaging.EndnotesPart en) root = en.Endnotes;
                    }
                    catch { continue; }
                    if (root == null) continue;

                    foreach (var blip in root.Descendants<DocumentFormat.OpenXml.Drawing.Blip>())
                    {
                        // 顶层浮动图形：wp:anchor / wp:inline 的 wp:docPr/@name（= 组合名或形状名）
                        var anchor = blip.Ancestors<DocumentFormat.OpenXml.Drawing.Wordprocessing.Inline>()
                            .FirstOrDefault() as OpenXmlElement
                            ?? blip.Ancestors<DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor>().FirstOrDefault();
                        var docPr = anchor?.GetFirstChild<DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties>()
                            ?? anchor?.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties>().FirstOrDefault();
                        if (docPr != null && string.Equals(docPr.Name?.Value, shapeName, StringComparison.OrdinalIgnoreCase))
                        {
                            var embed = blip.Embed;
                            if (embed != null) return embed.Value;
                        }

                        // 组合成员（评审 P2-1）：成员名在 blip 所在 pic 的 pic:cNvPr/@name，
                        // 用 LocalName 泛化匹配以覆盖各 DrawingML 命名空间下的 cNvPr
                        foreach (var cnvPr in blip.Ancestors<OpenXmlElement>()
                            .Where(e => e.LocalName == "pic"))
                        {
                            var props = cnvPr.Descendants()
                                .FirstOrDefault(d => d.LocalName == "cNvPr");
                            if (props == null) continue;
                            // OpenXml SDK 的属性 API 是 GetAttributes()（非 LINQ to XML 的 Attributes()）
                            var nameAttr = props.GetAttributes()
                                .FirstOrDefault(a => a.LocalName == "name");
                            if (nameAttr != null &&
                                string.Equals(nameAttr.Value, shapeName, StringComparison.OrdinalIgnoreCase))
                            {
                                var embed = blip.Embed;
                                if (embed != null) return embed.Value;
                            }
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
        }

        /// <summary>单次查询版：在 docx 主文档里按浮动图形的 Name 找到对应 blip 的 rId。</summary>
        public static string FindBlipRelIdByShapeName(string docxPath, string shapeName)
        {
            if (string.IsNullOrEmpty(docxPath) || string.IsNullOrEmpty(shapeName)) return null;
            using var session = PackageSession.Open(docxPath);
            return FindBlipRelIdByShapeName(session, shapeName);
        }

        /// <summary>会话内在 xlsx 全部工作表的 Drawing 中按形状名找 blip → media 原始字节。
        /// 注：Excel 对图形名（"图片 N"）全局编号，跨表重名极罕见；SourceId（表名!形状名）
        /// 已在提取层携带表语义，若未来发现跨表重名再按 wsPart 映射精确过滤（评审 P2-10 提示级）。</summary>
        public static byte[] FindExcelImageByShapeName(PackageSession session, string shapeName)
        {
            if (session?.XlsxDoc?.WorkbookPart == null || string.IsNullOrEmpty(shapeName)) return null;
            try
            {
                var wbPart = session.XlsxDoc.WorkbookPart;
                foreach (var wsPart in wbPart.GetPartsOfType<WorksheetPart>())
                {
                    var drawing = wsPart.DrawingsPart;
                    var root = drawing?.WorksheetDrawing;
                    if (root == null) continue;

                    foreach (var pic in root.Descendants<DocumentFormat.OpenXml.Drawing.Spreadsheet.Picture>())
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
        }

        /// <summary>从 Range.WordOpenXML 片段中提取第一个 a:blip 的 r:embed（仅兜底路径使用）。</summary>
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

        /// <summary>遍历主文档部件 + 全部页眉/页脚/脚注/尾注部件。</summary>
        private static System.Collections.Generic.IEnumerable<OpenXmlPart> EnumerateDocumentParts(
            DocumentFormat.OpenXml.Packaging.MainDocumentPart main)
        {
            yield return main;
            foreach (var h in main.HeaderParts) yield return h;
            foreach (var f in main.FooterParts) yield return f;
            if (main.FootnotesPart != null) yield return main.FootnotesPart;
            if (main.EndnotesPart != null) yield return main.EndnotesPart;
        }

        /// <summary>
        /// 从 Range.WordOpenXML 迷你包（pkg:package）中提取第一个 a:blip 指向的图片原始字节。
        /// 关键认知（v2.2.1 真机验证发现）：WordOpenXML 是自包含包，其 rId 只在片段自己的
        /// .rels 里有效；拿去真实文档包里查会命中无关部件（如 theme）。片段包内嵌了
        /// media part 的 base64 内容，直接从中解码即可，无需查真实包。
        /// </summary>
        public static byte[] ExtractImageBytesFromWordOpenXml(string wordOpenXml)
        {
            if (string.IsNullOrEmpty(wordOpenXml)) return null;
            try
            {
                var doc = XDocument.Parse(wordOpenXml);
                var blip = doc.Descendants(A + "blip").FirstOrDefault();
                string rId = blip?.Attribute(R + "embed")?.Value;
                if (string.IsNullOrEmpty(rId)) return null;

                var pkg = (System.Xml.Linq.XNamespace)"http://schemas.microsoft.com/office/2006/xmlPackage";
                var relNs = (System.Xml.Linq.XNamespace)"http://schemas.openxmlformats.org/package/2006/relationships";

                // 片段的 .rels：<Relationship Id="rIdN" Target="/word/media/imageN.ext">
                // 注意 Relationship 在 OPC relationships 命名空间（非空命名空间）
                string target = null;
                foreach (var relEl in doc.Descendants(relNs + "Relationship"))
                {
                    if ((string)relEl.Attribute("Id") == rId)
                    {
                        target = (string)relEl.Attribute("Target");
                        break;
                    }
                }
                if (string.IsNullOrEmpty(target)) return null;

                // pkg:part 的 pkg:name 属性与 Target 对齐（片段包根下相对路径，须拼 /word 前缀
                // 与 Target 形态匹配：Target="media/image1.png" 相对 word/ 部件 → /word/media/...）
                string partName = null;
                if (target.StartsWith("/")) partName = target;
                else partName = "/word/" + target;
                XElement part = null;
                foreach (var p in doc.Descendants(pkg + "part"))
                {
                    if ((string)p.Attribute(pkg + "name") == partName) { part = p; break; }
                }
                if (part == null) return null;

                // 二进制部件内容在 pkg:binaryData（base64 文本）；xmlData 只装 XML 部件
                var bin = part.Element(pkg + "binaryData");
                if (bin == null) return null;
                string b64 = bin.Value.Trim();
                if (b64.Length == 0) return null;
                return Convert.FromBase64String(b64);
            }
            catch (Exception ex)
            {
                Logger.Error("ExtractImageBytesFromWordOpenXml", ex);
                return null;
            }
        }
    }
}
