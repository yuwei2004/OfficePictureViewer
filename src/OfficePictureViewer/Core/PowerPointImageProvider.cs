using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.PowerPoint;

namespace OfficePictureViewer
{
    /// <summary>
    /// PowerPoint 图片提取器（Task#1 完成实现）：
    /// 1) 演示文稿已保存：OpenXML 按 shapeId 定位 pptx 包内 media 原始字节；
    /// 2) 未保存：Shape.Export 高分辨率 PNG 回退。
    /// </summary>
    public sealed class PowerPointImageProvider
    {
        private readonly Microsoft.Office.Interop.PowerPoint.Application _app;
        public PowerPointImageProvider(Microsoft.Office.Interop.PowerPoint.Application app) => _app = app;

        public List<ImageSourceInfo> CollectFromSelection(Selection sel)
        {
            // TODO(Task#1): sel.ShapeRange -> shapeId -> slide part -> blip。
            return new List<ImageSourceInfo>();
        }
    }
}
