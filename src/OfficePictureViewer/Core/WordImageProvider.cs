using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;

namespace OfficePictureViewer
{
    /// <summary>
    /// Word 图片提取器（v2.5：单图提取器——只提取宿主指定的那一张，其余文档图片零开销不读取）。
    /// 历史注记：v2.3 引入的懒加载枚举器已随"纯单图"决策移除。
    /// 提取优先级：WordOpenXML 迷你包内嵌字节（零外部查询）→ 真实包按名兜底 → EMF 渲染回退。
    /// NoPIA 嵌入编译：interop 类型不得出现在 public 类的签名上，本类为 internal。
    /// </summary>
    internal sealed class WordImageProvider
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
                    var shape = sel.InlineShapes[1];
                    var info = ExtractInlineShape(shape, sel.Document, null, null);
                    if (info != null)
                    {
                        // 页眉/页脚中的内联图 StoryType 不是正文，用 "h" 前缀对齐 CollectInlineFromRange
                        bool inHeader = false;
                        try { inHeader = sel.StoryType != WdStoryType.wdMainTextStory; } catch { }
                        info.SourceId = (inHeader ? "h" : "i") + shape.Range.Start;
                        result.Add(info);
                    }
                }
                else if (sel.Type == WdSelectionType.wdSelectionShape && sel.ShapeRange.Count >= 1)
                {
                    // 类型过滤（评审 P1-2）：仅图片进入查看器；双击文本框/自选图形必须
                    // 照常进入编辑，不能弹窗后 cancel 阻断。msoPicture=13/msoLinkedPicture=11
                    foreach (Shape shape in sel.ShapeRange)
                    {
                        int t = -1;
                        try { dynamic s = shape; t = Convert.ToInt32(s.Type); } catch { }
                        if (t != 13 && t != 11) continue;

                        // 选中的浮动图形可直接用选区的 EnhMetaFileBits 做渲染回退
                        byte[] selBits = null;
                        try { selBits = sel.EnhMetaFileBits as byte[]; } catch { }

                        var info = ExtractFloatingShape(shape, sel.Document, null, selBits);
                        if (info != null)
                        {
                            info.SourceId = "f" + shape.Name + "@" + AnchorPosition(shape);
                            result.Add(info);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Error("WordImageProvider.CollectFromSelection", ex);
            }
            return result;
        }

        private static int AnchorPosition(Shape shape)
        {
            try { return shape.Anchor?.Start ?? 0; }
            catch { return 0; }
        }

        /// <summary>双击事件入口（v2.5 纯单图）：仅提取双击命中的那一张并返回；
        /// 双击文本/空白返回空列表——不弹窗、不 cancel，照常进入编辑。</summary>
        public List<ImageSourceInfo> CollectForDoubleClick(Selection sel)
        {
            return CollectFromSelection(sel);
        }

        #region 单图提取

        // WdInlineShapeType：wdInlineShapePicture=3，wdInlineShapeLinkedPicture=4（Word PIA 已引用，
        // 但为覆盖链接图片等类型统一用整型比较）
        private static bool IsPictureInlineShape(InlineShape shape)
        {
            try
            {
                dynamic s = shape;
                int t = Convert.ToInt32(s.Type);
                return t == 3 || t == 4;
            }
            catch { return false; }
        }

        /// <summary>嵌入式图片：WordOpenXML 迷你包内嵌 base64 → 直接解码原始字节（v2.2.1 修复：
        /// 片段的 rId 只在片段包内有效，拿去真实文档包查会命中无关部件——旧实现对内联图从未生效）。
        /// 顺序：片段包直读 → 真实包按名兜底 → EMF 渲染回退。</summary>
        private ImageSourceInfo ExtractInlineShape(InlineShape shape, Document doc,
            OpenXmlImageResolver.PackageSession session, byte[] fallbackBits)
        {
            try
            {
                if (!IsPictureInlineShape(shape)) return null;

                // 1) 首选：WordOpenXML 迷你包内嵌字节（零外部查询）
                string fox = null;
                try { fox = shape.Range.WordOpenXML; }
                catch (Exception ex) { Logger.Error("WordOpenXML", ex); }

                byte[] original = OpenXmlImageResolver.ExtractImageBytesFromWordOpenXml(fox);
                if (original != null)
                    return ImageSourceInfo.FromOriginal(original, ImageSniffer.DetectExtension(original));

                // 2) 兜底：片段 rId（在迷你包内解析成功但解码失败时的补救）→ 真实包按 blip 名定位
                string rId = null;
                try
                {
                    rId = OpenXmlImageResolver.ExtractFirstBlipRelId(fox);
                    // 注意：rId 属于迷你包命名空间，对真实包仅当同名指向 media 时才有效
                    if (!string.IsNullOrEmpty(rId))
                    {
                        byte[] viaReal = TryGetOriginal(doc, session, rId);
                        // 防御：确认拿到的是图片而非误命中的部件（theme/styles 等）
                        if (viaReal != null && ImageSniffer.DetectExtension(viaReal) != null)
                            return ImageSourceInfo.FromOriginal(viaReal, ImageSniffer.DetectExtension(viaReal));
                    }
                }
                catch (Exception ex) { Logger.Error("inline via real package", ex); }

                // 3) 渲染回退：EnhMetaFileBits（选区或形状自身 Range）
                var bits = fallbackBits ?? (shape.Range.EnhMetaFileBits as byte[]);
                var rendered = EmfRenderer.RenderPng(bits);
                if (rendered != null)
                    return ImageSourceInfo.FromRendered(rendered, ".png");
            }
            catch (Exception ex)
            {
                Logger.Error("WordImageProvider.ExtractInlineShape", ex);
            }
            return null;
        }

        /// <summary>
        /// 浮动图形：按 Shape.Name 在已保存 docx 中匹配 docPr → blip rId。
        /// 渲染回退三级：选区 EnhMetaFileBits → CopyPicture(dynamic 兼容各 PIA 版本) → 剪贴板 EMF。
        /// </summary>
        private ImageSourceInfo ExtractFloatingShape(Shape shape, Document doc,
            OpenXmlImageResolver.PackageSession session, byte[] fallbackBits)
        {
            try
            {
                string rId = null;
                try
                {
                    string path = doc?.FullName;
                    if (!string.IsNullOrEmpty(path) && System.IO.File.Exists(path))
                    {
                        if (session != null)
                        {
                            rId = OpenXmlImageResolver.FindBlipRelIdByShapeName(session, shape.Name);
                        }
                        else
                        {
                            // 单形状路径：即开即用即弃的临时会话
                            using var oneShot = OpenXmlImageResolver.PackageSession.Open(path);
                            rId = OpenXmlImageResolver.FindBlipRelIdByShapeName(oneShot, shape.Name);
                        }
                    }
                }
                catch (Exception ex) { Logger.Error("FindBlipByName", ex); }

                byte[] original = TryGetOriginal(doc, session, rId);
                if (original != null)
                    return ImageSourceInfo.FromOriginal(original, ImageSniffer.DetectExtension(original));

                // 渲染回退 1：调用方传入的选区 EMF 位
                var rendered = EmfRenderer.RenderPng(fallbackBits);
                if (rendered != null)
                    return ImageSourceInfo.FromRendered(rendered, ".png");

                // 渲染回退 2：CopyPicture → 剪贴板 EMF（Word PIA 的 Shape 接口无 CopyPicture
                // 编译期成员，dynamic 把绑定推迟到 COM 运行时）
                try
                {
                    dynamic s = shape;
                    // Format 常量（反射实测 Office 类型库）：-4147 = 增强图元文件（xlPicture 同值），
                    // 2 = 位图——位图复制不产生 EnhMetaFileBits 剪贴板格式，勿用
                    s.CopyPicture(1, -4147);
                    rendered = EmfRenderer.RenderPng(ClipboardBytes.GetEmf());
                }
                catch (Exception ex) { Logger.Error("Word floating CopyPicture", ex); }
                if (rendered != null)
                    return ImageSourceInfo.FromRendered(rendered, ".png");
            }
            catch (Exception ex)
            {
                Logger.Error("WordImageProvider.ExtractFloatingShape", ex);
            }
            return null;
        }

        private static byte[] TryGetOriginal(Document doc, OpenXmlImageResolver.PackageSession session, string rId)
        {
            if (string.IsNullOrEmpty(rId)) return null;
            try
            {
                string path = doc?.FullName;
                if (string.IsNullOrEmpty(path) || !System.IO.File.Exists(path)) return null;
                if (session != null)
                    return OpenXmlImageResolver.TryGetByRelationshipId(session, rId, out var bytes) ? bytes : null;
                return OpenXmlImageResolver.TryGetByRelationshipId(path, rId, out var b2) ? b2 : null;
            }
            catch (Exception ex)
            {
                Logger.Error("TryGetOriginal", ex);
                return null;
            }
        }

        #endregion
    }
}
