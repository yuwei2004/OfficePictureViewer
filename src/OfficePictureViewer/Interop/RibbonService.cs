using System;
using System.IO;
using System.Reflection;

namespace OfficePictureViewer.Interop
{
    /// <summary>提供 Ribbon XML 与宿主识别。</summary>
    public static class RibbonService
    {
        private const string RibbonXml =
@"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">
  <ribbon>
    <tabs>
      <tab idQ=""x:OPVTab"" label=""图片查看器"">
        <group id=""OPVGroup"" label=""OfficePictureViewer"">
          <toggleButton id=""OPVToggle"" label=""双击看原图""
            sizeLabel=""normal""
            getPressed=""OnGetPressed"" onAction=""OnToggle""
            screentip=""启用后双击文档中的图片即可查看原始分辨率""
            supertip=""OfficePictureViewer v2.0：直接读取文档内嵌的原始图片字节，而非 Word/Excel/PPT 的重渲染画面。"" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";

        public static string GetCustomUI(string ribbonId) => RibbonXml;

        /// <summary>根据 Application 对象识别宿主应用。</summary>
        public static OfficeHost DetectHost(object application)
        {
            try
            {
                if (application == null) return OfficeHost.Unknown;
                var t = application.GetType();
                // RCW 的真实类型名可能是 ApplicationClass（三宿主同名），用 ProgID 判别
                string progId = (string)Invoke(application, "Name");
                if (progId != null)
                {
                    var lower = progId.ToLowerInvariant();
                    if (lower.Contains("word") || progId == "Microsoft Word") return OfficeHost.Word;
                    if (lower.Contains("excel")) return OfficeHost.Excel;
                    if (lower.Contains("powerpoint")) return OfficeHost.PowerPoint;
                }
            }
            catch { /* 继续用备用方案 */ }

            // 备用方案：QI 各宿主接口（PIA 引用已就绪）
            try { if (application is Microsoft.Office.Interop.Word.Application) return OfficeHost.Word; } catch { }
            try { if (application is Microsoft.Office.Interop.Excel.Application) return OfficeHost.Excel; } catch { }
            try { if (application is Microsoft.Office.Interop.PowerPoint.Application) return OfficeHost.PowerPoint; } catch { }
            return OfficeHost.Unknown;
        }

        private static object Invoke(object target, string member)
        {
            return target.GetType().InvokeMember(member,
                System.Reflection.BindingFlags.GetProperty | System.Reflection.BindingFlags.InvokeMethod,
                null, target, null);
        }
    }

    public enum OfficeHost { Unknown, Word, Excel, PowerPoint }
}
