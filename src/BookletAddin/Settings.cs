using Microsoft.Win32;

namespace BookletAddin
{
    /// <summary>הגדרות משתמש ב-HKCU, בלי קבצים.</summary>
    public static class Settings
    {
        private const string KeyPath = @"Software\BookletPrint";

        public static string Get(string name, string fallback)
        {
            try
            {
                using (var k = Registry.CurrentUser.OpenSubKey(KeyPath))
                {
                    var v = k == null ? null : k.GetValue(name) as string;
                    return string.IsNullOrEmpty(v) ? fallback : v;
                }
            }
            catch { return fallback; }
        }

        public static void Set(string name, string value)
        {
            try
            {
                using (var k = Registry.CurrentUser.CreateSubKey(KeyPath)) { k.SetValue(name, value ?? ""); }
            }
            catch { }
        }
    }
}
