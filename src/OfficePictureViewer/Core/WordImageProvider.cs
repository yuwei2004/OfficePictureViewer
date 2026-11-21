using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;

namespace OfficePictureViewer
{
    /// <summary>
    /// Word 图片提取器。
    /// 首选：从已保存的 docx 中按 rId / shape 名称直读 word/media 原始字节（真原图）；
    /// 兜底：文档未保存或关系不存在时，用 EnhMetaFileBits 以 3 倍率重渲染（远好于 v1 的 1x）。
    /// </summary>
    public sealed class WordImageProvider
    {
        private readonly Application _app;
        public WordImageProvider(Application app) => _app = app;

        public List<ImageSourceInfo> CollectFromSelection(Selection sel)
        {
            var result = new List<ImageSourceInfo>();
            if (sel == null) return result;

            try
            {
                if (sel.Type == WdSelectionType.wdSelectionInlineShape && sel.InlineShapes.Count >= 1)
                {
                    var info = ExtractInline(sel);
                    if (info != null) result.Add(info);
                }
                else if (sel.Type == WdSelectionType.wdSelectionShape && sel.ShapeRange.Count >= 1)
                {
                    foreach (Shape shape in sel.ShapeRange)
                    {
                        var info = ExtractFloating(sel, shape);
                        if (info != null) result.Add(info);
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Error("WordImageProvider.CollectFromSelection", ex);
            }
            return result;
        }

        /// <summary>嵌入式图片：WordOpenXML 里的 a:blip r:embed → media part。</summary>
        private ImageSourceInfo ExtractInline(Selection sel)
        {
            try
            {
                string rId = null;
                try { rId = OpenXmlImageResolver.ExtractFirstBlipRelId(sel.Range.WordOpenXML); }
                catch (Exception ex) { Logger.Error("WordOpenXML", ex); }

                byte[] original = TryGetOriginal(sel.Document, rId);
                if (original != null)
                    return ImageSourceInfo.FromOriginal(original, ImageSniffer.DetectExtension(original));

                // 渲染回退
                var bits = sel.EnhMetaFileBits as byte[];
                var rendered = EmfRenderer.RenderPng(bits);
                if (rendered != null)
                    return ImageSourceInfo.FromRendered(rendered, ".png");
            }
            catch (Exception ex)
            {
                Logger.Error("WordImageProvider.ExtractInline", ex);
            }
            return null;
        }

        /// <summary>浮动图形：按 Shape.Name 在已保存 docx 中匹配 docPr → blip rId。</summary>
        private ImageSourceInfo ExtractFloating(Selection sel, Shape shape)
        {
            try
            {
                string rId = null;
                try
                {
                    if (!string.IsNullOrEmpty(_app?.ActiveDocument?.FullName))
                        rId = OpenXmlImageResolver.FindBlipRelIdByShapeName(
                            _app.ActiveDocument.FullName, shape.Name);
                }
                catch (Exception ex) { Logger.Error("FindBlipByName", ex); }

                byte[] original = TryGetOriginal(_app?.ActiveDocument, rId);
                if (original != null)
                    return ImageSourceInfo.FromOriginal(original, ImageSniffer.DetectExtension(original));

                var bits = sel.EnhMetaFileBits as byte[];
                var rendered = EmfRenderer.RenderPng(bits);
                if (rendered != null)
                    return ImageSourceInfo.FromRendered(rendered, ".png");
            }
            catch (Exception ex)
            {
                Logger.Error("WordImageProvider.ExtractFloating", ex);
            }
            return null;
        }

        private static byte[] TryGetOriginal(Document doc, string rId)
        {
            if (string.IsNullOrEmpty(rId)) return null;
            try
            {
                string path = doc?.FullName;
                if (string.IsNullOrEmpty(path) || !System.IO.File.Exists(path)) return null;
                return OpenXmlImageResolver.TryGetByRelationshipId(path, rId, out var bytes) ? bytes : null;
            }
            catch (Exception ex)
            {
                Logger.Error("TryGetOriginal", ex);
                return null;
            }
        }

        public List<ImageSourceInfo> CollectAllImages(Document doc)
        {
            // TODO(Task#4 导航): 全文档图片收集（含页眉页脚）。
            return new List<ImageSourceInfo>();
        }
    }
}
