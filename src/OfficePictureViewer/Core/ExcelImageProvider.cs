using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.Office.Interop.Excel;

namespace OfficePictureViewer
{
    /// <summary>
    /// Excel 图片提取器（v2.5：单图提取器——只提取宿主指定的那一张，其余工作簿图片零开销不读取）。
    /// 历史注记：v2.3 引入的懒加载枚举器已随"纯单图"决策移除。
    /// 1) 工作簿已保存为 OOXML：包会话按形状名直读 media 原始字节（真原图）；
    /// 2) 未保存/找不到：CopyPicture → 剪贴板 EMF → 3 倍率 PNG 渲染回退。
    /// NoPIA 嵌入编译：interop 类型不得出现在 public 类的签名上，本类为 internal。
    /// </summary>
    internal sealed class ExcelImageProvider
    {
        public ExcelImageProvider(Microsoft.Office.Interop.Excel.Application app)
        {
            // app 参数保留：图源均经 shape/worksheet 对象链获取，暂不直接使用 Application
        }

        /// <summary>双击事件入口（v2.5 纯单图）：仅提取双击命中的那一张。
        /// session 由宿主先建（ExcelHost 双击路径，宿主 try/finally 负责释放）；
        /// 传 null 时内部自开自闭（兼容单图路径）。未命中返回空列表（不弹窗、不 cancel）。
        /// knownHitId：调用方已知的命中标识（选中双击路径），非空时跳过 target 命中判定。</summary>
        public List<ImageSourceInfo> CollectForDoubleClick(Workbook wb, Worksheet ws, Range target,
            OpenXmlImageResolver.PackageSession session = null, string knownHitId = null)
        {
            string hitId = knownHitId ?? FindHitSourceId(ws, target);
            if (hitId == null) return new List<ImageSourceInfo>();

            bool ownsSession = session == null;
            try
            {
                if (ownsSession) session = OpenWorkbookSession(wb);
                string shapeName = null;
                int bang = hitId.IndexOf('!');
                if (bang >= 0) shapeName = hitId.Substring(bang + 1);

                var info = new ImageSourceInfo { SourceId = hitId };
                byte[] original = null;
                if (session != null && !string.IsNullOrEmpty(shapeName))
                    original = OpenXmlImageResolver.FindExcelImageByShapeName(session, shapeName);
                if (original != null)
                {
                    info.OriginalBytes = original;
                    info.Extension = ImageSniffer.DetectExtension(original);
                }
                else
                {
                    // 渲染回退：按名找回形状 → CopyPicture
                    var shape = FindShapeByName(ws, shapeName);
                    if (shape == null) return new List<ImageSourceInfo>();
                    shape.CopyPicture(XlPictureAppearance.xlScreen, XlCopyPictureFormat.xlPicture);
                    var png = EmfRenderer.RenderPng(ClipboardBytes.GetEmf());
                    if (png == null) return new List<ImageSourceInfo>();
                    info.RenderedBytes = png;
                    info.Extension = ".png";
                }
                return new List<ImageSourceInfo> { info };
            }
            catch (Exception ex)
            {
                Logger.Error("ExcelImageProvider.CollectForDoubleClick", ex);
                return new List<ImageSourceInfo>();
            }
            finally
            {
                if (ownsSession) { try { session?.Dispose(); } catch { } }
            }
        }

        private static Shape FindShapeByName(Worksheet ws, string name)
        {
            if (string.IsNullOrEmpty(name)) return null;
            try
            {
                foreach (Shape s in ws.Shapes)
                {
                    try { if (string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)) return s; } catch { }
                }
            }
            catch { }
            return null;
        }

        /// <summary>公开会话入口（宿主先建会话，双击路径单张提取复用，避免双份临时副本）。</summary>
        public OpenXmlImageResolver.PackageSession OpenSession(Workbook wb) => OpenWorkbookSession(wb);

        /// <summary>
        /// 功能区按钮路径（v2.4.0 起为唯一调用方）：读取 Application.Selection 当前选中的图片形状。
        /// Selection 为 ShapeRange（用户单击选中图片）时，遍历其中的图片形状并提取；
        /// Selection 是 Range（未选中图片/选了单元格）时返回空列表。
        /// 注意：本方法在 Excel UI 线程执行（Connect.OnViewSelected → ExcelHost.OpenViewerForSelectedShapes）。
        /// </summary>
        public List<ImageSourceInfo> CollectFromSelection(object selection)
        {
            var result = new List<ImageSourceInfo>();
            if (selection == null) return result;
            try
            {
                // Selection 在选中图片时是 ShapeRange；选单元格时是 Range（无 ShapeRange 可读语义）
                dynamic sel = selection;
                Microsoft.Office.Interop.Excel.ShapeRange range;
                try
                {
                    range = sel.ShapeRange;
                }
                catch
                {
                    return result; // 单元格选择：无 ShapeRange
                }
                if (range == null || range.Count == 0) return result;

                var sessionByWs = new Dictionary<string, OpenXmlImageResolver.PackageSession>();
                for (int i = 1; i <= range.Count; i++)
                {
                    Microsoft.Office.Interop.Excel.Shape shape = null;
                    try { shape = range.Item(i); } catch { continue; }
                    if (shape == null || !IsPicture(shape)) continue;

                    Worksheet ws = null;
                    try { ws = (Worksheet)shape.Parent; } catch { continue; }
                    string wsName = null, shapeName = null;
                    try { wsName = ws.Name; } catch { }
                    try { shapeName = shape.Name; } catch { }
                    string sourceId = wsName + "!" + shapeName;

                    // 按工作簿开一次会话（同一工作簿的形状共享）
                    Workbook wb = null;
                    try { wb = (Workbook)ws.Parent; } catch { }
                    OpenXmlImageResolver.PackageSession session = null;
                    if (wb != null)
                    {
                        string key = wb.FullName ?? string.Empty;
                        if (!sessionByWs.TryGetValue(key, out session))
                        {
                            session = OpenWorkbookSession(wb);
                            sessionByWs[key] = session;
                        }
                    }

                    var info = ExtractShapeJob(wb, ws, wsName, shapeName, sourceId, session);
                    if (info != null)
                    {
                        info.Index = result.Count;
                        result.Add(info);
                    }
                }

                // 临时会话释放（本方法自建的会话由本方法负责关闭）
                foreach (var kv in sessionByWs)
                {
                    try { kv.Value?.Dispose(); } catch { }
                }
            }
            catch (Exception ex)
            {
                Logger.Error("ExcelImageProvider.CollectFromSelection", ex);
            }
            return result;
        }

        /// <summary>按形状名提取单张 Excel 图片（原始字节优先，渲染回退兜底）。
        /// v2.5：供 CollectFromSelection 调用的单图提取路径。</summary>
        private ImageSourceInfo ExtractShapeJob(Workbook wb, Worksheet ws, string wsName, string shapeName, string sourceId, OpenXmlImageResolver.PackageSession session)
        {
            try
            {
                var info = new ImageSourceInfo { SourceId = sourceId };
                byte[] original = null;
                if (session != null)
                    original = OpenXmlImageResolver.FindExcelImageByShapeName(session, shapeName);
                if (original != null)
                {
                    info.OriginalBytes = original;
                    info.Extension = ImageSniffer.DetectExtension(original);
                }
                else
                {
                    var shape = FindShapeByName(ws, shapeName);
                    if (shape == null) return null;
                    shape.CopyPicture(XlPictureAppearance.xlScreen, XlCopyPictureFormat.xlPicture);
                    var png = EmfRenderer.RenderPng(ClipboardBytes.GetEmf());
                    if (png == null) return null;
                    info.RenderedBytes = png;
                    info.Extension = ".png";
                }
                return info;
            }
            catch (Exception ex)
            {
                Logger.Error("ExtractShapeJob", ex);
                return null;
            }
        }

        private static OpenXmlImageResolver.PackageSession OpenWorkbookSession(Workbook wb)
        {
            try
            {
                string path = wb?.FullName;
                if (string.IsNullOrEmpty(path) || !File.Exists(path)) return null;
                string ext = Path.GetExtension(path).ToLowerInvariant();
                if (ext != ".xlsx" && ext != ".xlsm") return null;
                return OpenXmlImageResolver.PackageSession.Open(path);
            }
            catch { return null; }
        }

        /// <summary>双击命中区域内的第一个图片形状标识（表名!形状名），无命中返回 null。
        /// 公开给宿主：选中变化监听路径复用同一命中判定。</summary>
        public static string FindHitSourceId(Worksheet ws, Range target)
        {
            if (ws == null || target == null) return null;
            int r1, c1, r2, c2;
            try
            {
                r1 = target.Row; c1 = target.Column;
                r2 = r1 + target.Rows.Count - 1;
                c2 = c1 + target.Columns.Count - 1;
            }
            catch { return null; }

            try
            {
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
                    try { return ws.Name + "!" + shape.Name; } catch { }
                }
            }
            catch (Exception ex)
            {
                Logger.Error("ExcelImageProvider.FindHitSourceId", ex);
            }
            return null;
        }

        // shape.Type 返回的 MsoShapeType 定义在 office PIA（CI/编译机未引用该程序集），
        // 用 dynamic 绕开编译期类型解析，运行时与常量比较：
        // msoPicture=13，msoLinkedPicture=11（10 是 msoLinkedOLEObject，勿收）
        private static bool IsPicture(Shape shape)
        {
            try
            {
                dynamic s = shape;
                int t = Convert.ToInt32(s.Type);
                return t == 13 || t == 11;
            }
            catch { return false; }
        }
    }
}
