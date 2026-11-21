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
