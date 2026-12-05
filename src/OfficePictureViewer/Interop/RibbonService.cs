using System;
using System.IO;
using System.Reflection;

namespace OfficePictureViewer.Interop
{
    /// <summary>提供 Ribbon XML 与宿主识别。</summary>
    /// <remarks>
    /// v3.1（用户拍板）：Word 也不要右键入口——**双击图片是唯一入口**，customUI XML
    /// 整体移除，GetCustomUI 返回 null（Office 对 null 的处理=不注入自定义 UI，加载项
    /// 其余功能如双击事件不受影响；IRibbonExtensibility 接口实现保留，它是 IDTExtensibility2
    /// 加载项的常规组成部分）。
    /// 历史记载：v2.0~v2.4 功能区标签因 XML schema 违规从未显示（idQ 未声明前缀 + 幻觉属性
    /// sizeLabel）；v2.5 修复违规并加右键菜单；v2.6 起用户逐步砍掉功能区与右键；v3.0 放弃
    /// Excel；v3.1 收敛为"双击外零 UI"的极简形态。DetectHost 仍需识别宿主（只认 Word，
    /// 其他宿主休眠）。
    /// </remarks>
    public static class RibbonService
    {
        /// <summary>v3.1：返回 null——无任何自定义 UI（功能区标签/右键菜单均已按用户决策移除）。</summary>
        public static string GetCustomUI(string ribbonId) => null;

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
                    // v3.0 Word 单宿主：Excel/其他宿主一律落 Unknown（插件保持休眠）
                    if (lower.Contains("word") || progId == "Microsoft Word") return OfficeHost.Word;
                }
            }
            catch { /* 继续用备用方案 */ }

            // 备用方案：QI Word 宿主接口（Excel PIA 已随 v3.0 移除，无法也不必识别 Excel）
            try { if (application is Microsoft.Office.Interop.Word.Application) return OfficeHost.Word; } catch { }
            return OfficeHost.Unknown;
        }

        private static object Invoke(object target, string member)
        {
            return target.GetType().InvokeMember(member,
                System.Reflection.BindingFlags.GetProperty | System.Reflection.BindingFlags.InvokeMethod,
                null, target, null);
        }
    }

    public enum OfficeHost { Unknown, Word, Excel }
}
