using System;
using System.Runtime.InteropServices;

[assembly: ComVisible(true)]
[assembly: Guid("5A7D2E90-31C4-4B8F-8A1D-6E9B0C2F4D18")]
[assembly: System.Reflection.AssemblyTitle("OfficePictureViewer")]
[assembly: System.Reflection.AssemblyProduct("OfficePictureViewer")]
[assembly: System.Reflection.AssemblyDescription("Original-resolution picture viewer add-in for Word, Excel and PowerPoint")]
[assembly: System.Reflection.AssemblyVersion("2.0.0.0")]
[assembly: System.Reflection.AssemblyFileVersion("2.0.0.0")]

namespace OfficePictureViewer
{
    /// <summary>COM 注册元数据集中在此，install.ps1 依据这些常量写注册表。</summary>
    internal static class ComMetadata
    {
        public const string ProgId = "OfficePictureViewer.Connect";
        public const string Clsid = "8F3B2C11-4E7D-4A63-9B2A-5D1C0E9F7A21";
        public const string FriendlyName = "OfficePictureViewer";
        public const string Description = "双击查看文档内嵌图片的原始分辨率（v2.0，支持 Word/Excel/PowerPoint）";
        public const int LoadBehavior = 3; // 启动时加载
    }
}
