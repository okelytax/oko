using System;
using System.IO;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace OKO.Core
{
    public sealed class OkoSettings
    {
        public bool ExcelZuluUtc { get; set; } = false;
        public bool ExcelWrapText { get; set; } = true;
        public bool ExcelReplaceMatchingFormats { get; set; } = false;
        public bool ExcelReplaceAllSheets { get; set; } = false;
        public bool ExcelQuoteSheetNameInReference { get; set; } = true;
        public string ExcelFinanceFormatMode { get; set; } = string.Empty;
        public bool ExcelShowOkoXlTab { get; set; } = false;
        public bool UseModernUi { get; set; } = true;
        public string ExcelAuditAllowedConstants { get; set; } = "0,1,-1,2,10,12,100,365,365.25,366";
        public int ExcelAuditMaxNestedIfDepth { get; set; } = 3;
        public int ExcelAuditMaxFormulaLength { get; set; } = 250;
        public double ExcelCompareNumericTolerance { get; set; } = 1e-9;
        public string TimeZoneId { get; set; } = string.Empty;
        public string TimeZoneLabel { get; set; } = string.Empty;
        public bool OutlookZuluUtc { get; set; } = false;
        public string OutlookRespondPromptLabel { get; set; } = string.Empty;
        public string OutlookReviewDraftPromptLabel { get; set; } = string.Empty;
        public string OutlookChangeDraftPromptLabel { get; set; } = string.Empty;
        public string ProfilePath { get; set; } = string.Empty;
    }

    /// <summary>
    /// Isolated per-user JSON preference store under %LOCALAPPDATA%\OKO (or an injected disposable path).
    /// Also discovers optional external profile definitions (OfficeProfile.ini or profile.json).
    /// Never modifies Office registry policies or live user profiles.
    /// </summary>
    public sealed class SettingsStore
    {
        private readonly string _settingsFilePath;
        private readonly bool _isCustomDirectory;
        private readonly string _mutexName;

        public SettingsStore(string settingsDirectory = null)
        {
            bool envOverride = !string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OKO_DATA_DIR")) ||
                               !string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OKELY_OFFICE_DATA_DIR"));
            _isCustomDirectory = !string.IsNullOrWhiteSpace(settingsDirectory) || envOverride;
            string dir = string.IsNullOrWhiteSpace(settingsDirectory)
                ? GetDefaultDataDirectory()
                : settingsDirectory;
            _settingsFilePath = Path.Combine(dir, "settings.json");
            _mutexName = TablePresetStore.BuildStoreMutexName("OKO_Settings_", dir);
        }

        public string SettingsFilePath => _settingsFilePath;

        public static string GetDefaultDataDirectory()
        {
            string overrideDir = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            if (!string.IsNullOrWhiteSpace(overrideDir))
            {
                return overrideDir;
            }
            string legacyOverrideDir = Environment.GetEnvironmentVariable("OKELY_OFFICE_DATA_DIR");
            if (!string.IsNullOrWhiteSpace(legacyOverrideDir))
            {
                return legacyOverrideDir;
            }
            string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return Path.Combine(localAppData, "OKO");
        }

        public static string GetLegacyLocalDataDirectory()
        {
            string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return Path.Combine(localAppData, "Okely" + "Office");
        }

        public static string GetLegacyIniProfilePath()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            return Path.Combine(appData, "Okely", "OfficeFormaters", "OfficeProfile.ini");
        }

        public OkoSettings Load()
        {
            for (int attempt = 0; attempt < 4; attempt++)
            {
                try
                {
                    if (!File.Exists(_settingsFilePath))
                    {
                        return new OkoSettings();
                    }
                    string json = File.ReadAllText(_settingsFilePath, Encoding.UTF8);
                    var serializer = new JavaScriptSerializer();
                    return serializer.Deserialize<OkoSettings>(json) ?? new OkoSettings();
                }
                catch (Exception ex) when ((ex is IOException || ex is UnauthorizedAccessException) && attempt < 3)
                {
                    Thread.Sleep(30);
                }
                catch
                {
                    return new OkoSettings();
                }
            }
            return new OkoSettings();
        }

        public void Save(OkoSettings settings)
        {
            if (settings == null)
            {
                throw new ArgumentNullException(nameof(settings));
            }
            string dir = Path.GetDirectoryName(_settingsFilePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }
            var serializer = new JavaScriptSerializer();
            string json = serializer.Serialize(settings);

            using (var mutex = new Mutex(false, _mutexName))
            {
                bool acquired = false;
                try
                {
                    try { acquired = mutex.WaitOne(TimeSpan.FromSeconds(5)); }
                    catch (AbandonedMutexException) { acquired = true; }

                    string temp = _settingsFilePath + "." + Guid.NewGuid().ToString("N") + ".tmp";
                    try
                    {
                        File.WriteAllText(temp, json, new UTF8Encoding(false));
                        if (File.Exists(_settingsFilePath))
                        {
                            File.Replace(temp, _settingsFilePath, null, ignoreMetadataErrors: true);
                        }
                        else
                        {
                            File.Move(temp, _settingsFilePath);
                        }
                    }
                    finally
                    {
                        try { if (File.Exists(temp)) File.Delete(temp); } catch { }
                    }
                }
                finally
                {
                    if (acquired)
                    {
                        try { mutex.ReleaseMutex(); } catch { }
                    }
                }
            }
        }

        public ProfileConfig LoadActiveProfile(OkoSettings settings = null)
        {
            // 1. Explicit environment override (useful for isolated integration tests and enterprise deployment)
            string envProfile = Environment.GetEnvironmentVariable("OKO_PROFILE_PATH");
            if (string.IsNullOrWhiteSpace(envProfile))
            {
                envProfile = Environment.GetEnvironmentVariable("OKELY_OFFICE_PROFILE_PATH");
            }
            if (ProfileConfig.IsSafeLocalProfilePath(envProfile) && File.Exists(envProfile))
            {
                return ProfileConfig.LoadFromFile(envProfile);
            }

            // 2. Explicit setting in settings.json
            OkoSettings effective = settings ?? Load();
            if (ProfileConfig.IsSafeLocalProfilePath(effective.ProfilePath) && File.Exists(effective.ProfilePath))
            {
                return ProfileConfig.LoadFromFile(effective.ProfilePath);
            }

            // 3. profile.json or OfficeProfile.ini inside the active data directory
            string dir = Path.GetDirectoryName(_settingsFilePath) ?? string.Empty;
            string defaultJson = Path.Combine(dir, "profile.json");
            if (File.Exists(defaultJson))
            {
                return ProfileConfig.LoadFromFile(defaultJson);
            }
            string localIni = Path.Combine(dir, "OfficeProfile.ini");
            if (File.Exists(localIni))
            {
                return ProfileConfig.LoadFromFile(localIni);
            }

            // 4. Legacy local and roaming profile fallbacks (skipped in isolated test directories)
            if (!_isCustomDirectory)
            {
                string legacyLocalDir = GetLegacyLocalDataDirectory();
                string legacyJson = Path.Combine(legacyLocalDir, "profile.json");
                if (File.Exists(legacyJson))
                {
                    return ProfileConfig.LoadFromFile(legacyJson);
                }
                string legacyLocalIni = Path.Combine(legacyLocalDir, "OfficeProfile.ini");
                if (File.Exists(legacyLocalIni))
                {
                    return ProfileConfig.LoadFromFile(legacyLocalIni);
                }
                string roamingIni = GetLegacyIniProfilePath();
                if (File.Exists(roamingIni))
                {
                    return ProfileConfig.LoadFromFile(roamingIni);
                }
            }

            return ProfileConfig.CreateDefault();
        }
    }
}
