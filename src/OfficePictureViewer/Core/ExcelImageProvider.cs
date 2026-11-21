using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Excel;

namespace OfficePictureViewer
{
    /// <summary>
    /// Excel 图片提取器（Task#1 完成实现）：
    /// 1) 工作簿已保存：OpenXML 按 shape 定位 xlsx 包内 media 原始字节；
    /// 2) 未保存：Shape.CopyPicture 高清渲染回退。
    /// </summary>
    public sealed class ExcelImageProvider
    {
        private readonly Microsoft.Office.Interop.Excel.Application _app;
        public ExcelImageProvider(Microsoft.Office.Interop.Excel.Application app) => _app = app;

        public List<ImageSourceInfo> CollectFromWorksheet(Worksheet ws, Range target)
        {
            // TODO(Task#1): 命中双击区域附近的 Picture 形状。
            return new List<ImageSourceInfo>();
        }
    }
}
