using Microsoft.Win32;

namespace OfficePictureViewer
{
    /// <summary>用户设置，落在 HKCU\Software\OfficePictureViewer。</summary>
    public sealed class Settings
    {
        private static Settings _instance = new();
        public static Settings Instance => _instance;

        // Path.Combine / Environment.GetFolderPath 是运行时表达式，const 不合法（CS0133），改 static readonly
        public static readonly string AppDataDir =
            System.IO.Path.Combine(
                System.Environment.GetFolderPath(System.Environment.SpecialFolder.LocalApplicationData),
                "OfficePictureViewer");

        private const string KeyName = @"Software\OfficePictureViewer";

        private bool _enabled = true;

        // v3.0 注：开关 UI 已随功能区移除（XML 不再引用 OnGetPressed/OnToggle），Enabled 恒为内存默认 true。
        // 属性保留是为兼容历史注册表值：旧版（≤v2.5 开关时代）可能已在 HKCU\Software\OfficePictureViewer
        // 残留 Enabled=0。该值一旦被回读（未来恢复启动加载、或 XML 回归开关 UI），会命中 WordHost/Connect
        // 入口处的 if (!Settings.Instance.Enabled) return 守卫，导致双击与右键全部无反应。
        // 解法：删除 HKCU\Software\OfficePictureViewer 键（或手动把 Enabled 值改回 1），或等 XML 回归开关。
        public bool Enabled
        {
            get => _enabled;
            set
            {
                _enabled = value;
                Save("Enabled", value ? 1 : 0);
            }
        }

        /// <summary>预览窗口默认形态：true=全屏（延续 v1 行为），false=窗口化（上游 issue #5 期望）。</summary>
        public bool FullscreenDefault
        {
            get => Get("FullscreenDefault", 1) == 1;
            set => Save("FullscreenDefault", value ? 1 : 0);
        }

        /// <summary>上次保存/导出的目录（v2.2 记忆，避免每次从默认路径翻找）。</summary>
        public string LastExportDir
        {
            get
            {
                try
                {
                    using var key = Registry.CurrentUser.OpenSubKey(KeyName);
                    return key?.GetValue("LastExportDir") as string;
                }
                catch { return null; }
            }
            set
            {
                if (string.IsNullOrEmpty(value)) return;
                try
                {
                    using var key = Registry.CurrentUser.CreateSubKey(KeyName);
                    key?.SetValue("LastExportDir", value, RegistryValueKind.String);
                }
                catch { /* 写不进去就用内存态 */ }
            }
        }

        private int Get(string name, int fallback)
        {
            try
            {
                using var key = Registry.CurrentUser.OpenSubKey(KeyName);
                return (int?)key?.GetValue(name, fallback) ?? fallback;
            }
            catch { return fallback; }
        }

        private void Save(string name, int value)
        {
            try
            {
                using var key = Registry.CurrentUser.CreateSubKey(KeyName);
                key?.SetValue(name, value, RegistryValueKind.DWord);
            }
            catch { /* 写不进去就用内存态 */ }
        }
    }
}
