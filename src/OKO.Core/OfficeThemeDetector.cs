using System;
using Microsoft.Win32;

namespace OKO.Core
{
    public enum OfficeUiThemeMode
    {
        Light = 0,
        DarkGray = 1,
        Black = 2
    }

    public enum OfficeHostAccent
    {
        Neutral = 0,
        Excel = 1,
        Word = 2,
        PowerPoint = 3,
        Outlook = 4
    }

    /// <summary>
    /// Pure read-only detector for the active Microsoft Office UI Theme
    /// (Colorful / White / Dark Gray / Black / Use system setting).
    /// Never writes to the registry and falls back cleanly to Light on any error.
    /// </summary>
    public static class OfficeThemeDetector
    {
        private const string OfficeCommonKey = @"Software\Microsoft\Office\16.0\Common";
        private const string WindowsPersonalizeKey = @"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize";

        /// <summary>
        /// Optional override used strictly by automated tests for deterministic Light/Dark verification.
        /// </summary>
        public static OfficeUiThemeMode? TestOverride { get; set; }

        public static OfficeUiThemeMode Detect()
        {
            if (TestOverride.HasValue) return TestOverride.Value;

            try
            {
                using (RegistryKey officeKey = Registry.CurrentUser.OpenSubKey(OfficeCommonKey, writable: false))
                {
                    object rawTheme = officeKey?.GetValue("UI Theme");
                    if (rawTheme != null)
                    {
                        int code = Convert.ToInt32(rawTheme);
                        return MapOfficeThemeCode(code, IsWindowsSystemDark());
                    }
                }
            }
            catch { }

            return IsWindowsSystemDark() ? OfficeUiThemeMode.Black : OfficeUiThemeMode.Light;
        }

        /// <summary>
        /// Maps Microsoft Office 2016/2019/2021/2024/365 HKCU UI Theme DWORD values:
        /// 0 = Colorful (Light), 3 = Dark Gray, 4 = Black, 5 = White (Light),
        /// 6 or 7 = Use system setting.
        /// </summary>
        public static OfficeUiThemeMode MapOfficeThemeCode(int officeThemeCode, bool windowsSystemIsDark)
        {
            switch (officeThemeCode)
            {
                case 0: // Colorful
                case 5: // White
                    return OfficeUiThemeMode.Light;
                case 3: // Dark Gray
                    return OfficeUiThemeMode.DarkGray;
                case 4: // Black
                    return OfficeUiThemeMode.Black;
                case 6: // Use system setting (Office 365)
                case 7: // Use system setting (newer channels)
                default:
                    return windowsSystemIsDark ? OfficeUiThemeMode.Black : OfficeUiThemeMode.Light;
            }
        }

        public static bool IsDark(OfficeUiThemeMode mode)
        {
            return mode == OfficeUiThemeMode.DarkGray || mode == OfficeUiThemeMode.Black;
        }

        public static bool IsDark() => IsDark(Detect());

        public static string FormatThemeDisplayName(OfficeUiThemeMode mode)
        {
            switch (mode)
            {
                case OfficeUiThemeMode.DarkGray: return "Dark Gray";
                case OfficeUiThemeMode.Black: return "Black (Dark)";
                default: return "Light / Colorful";
            }
        }

        private static bool IsWindowsSystemDark()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(WindowsPersonalizeKey, writable: false))
                {
                    object raw = key?.GetValue("AppsUseLightTheme");
                    if (raw != null)
                    {
                        return Convert.ToInt32(raw) == 0;
                    }
                }
            }
            catch { }
            return false;
        }
    }
}
