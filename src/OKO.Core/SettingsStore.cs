using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using OKO.Core.Excel.Audit;

namespace OKO.Core
{
    public sealed class ProfileImportResult
    {
        public bool Success { get; set; }
        public string Message { get; set; }
        public ProfileConfig Profile { get; set; }
        public string SavedPath { get; set; }
    }
    public sealed class OkoSettings
    {
        public bool ExcelZuluUtc { get; set; } = false;
        public bool ExcelWrapText { get; set; } = true;
        public bool ExcelReplaceMatchingFormats { get; set; } = false;
        public bool ExcelReplaceAllSheets { get; set; } = false;
        public bool ExcelQuoteSheetNameInReference { get; set; } = true;
        public string ExcelFinanceFormatMode { get; set; } = string.Empty;
        public bool ExcelShowOkoXlTab { get; set; } = false;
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

        /// <summary>
        /// Validates and atomically imports a local .json or .ini brand profile into the active OKO data directory.
        /// Rejects UNC/SMB paths, device/pipe paths, directories, reparse points, and invalid profiles without
        /// overwriting any existing profile on failure.
        /// </summary>
        public ProfileImportResult ImportProfileFile(string sourcePath)
        {
            string fullPath;
            try
            {
                fullPath = OpenXmlWorkbookReader.ValidateLocalWorkbookPath(sourcePath, requireWorkbookExtension: false);
            }
            catch (Exception ex)
            {
                return new ProfileImportResult { Success = false, Message = ex.Message };
            }

            if (!ProfileConfig.IsSafeLocalProfilePath(fullPath))
            {
                return new ProfileImportResult
                {
                    Success = false,
                    Message = "Only local .json or .ini profile files are supported."
                };
            }
            if (Directory.Exists(fullPath) || !File.Exists(fullPath))
            {
                return new ProfileImportResult { Success = false, Message = "Selected profile file was not found." };
            }
            try
            {
                if ((File.GetAttributes(fullPath) & FileAttributes.ReparsePoint) != 0)
                {
                    return new ProfileImportResult
                    {
                        Success = false,
                        Message = "Symbolic links and reparse-point profile files are blocked for security. Copy the file locally first."
                    };
                }
            }
            catch (Exception ex)
            {
                return new ProfileImportResult { Success = false, Message = "Could not inspect profile file: " + ex.Message };
            }

            ProfileConfig validated = ProfileConfig.LoadFromFile(fullPath);
            if (!validated.HasBrandProfile)
            {
                string detail = validated.ValidationErrors != null && validated.ValidationErrors.Count > 0
                    ? string.Join(Environment.NewLine, validated.ValidationErrors)
                    : "The selected file is not a valid OKO brand profile (.json or Schema=1 .ini).";
                return new ProfileImportResult
                {
                    Success = false,
                    Message = "Profile validation failed (existing profile left unchanged):" + Environment.NewLine + detail
                };
            }

            string dir = Path.GetDirectoryName(_settingsFilePath) ?? GetDefaultDataDirectory();
            bool isIni = string.Equals(Path.GetExtension(fullPath), ".ini", StringComparison.OrdinalIgnoreCase);
            string destName = isIni ? "OfficeProfile.ini" : "profile.json";
            string altName = isIni ? "profile.json" : "OfficeProfile.ini";
            string destPath = Path.Combine(dir, destName);
            string altPath = Path.Combine(dir, altName);

            try
            {
                Directory.CreateDirectory(dir);
                byte[] contentBytes = File.ReadAllBytes(fullPath);

                using (var mutex = new Mutex(false, _mutexName))
                {
                    bool acquired = false;
                    try
                    {
                        try { acquired = mutex.WaitOne(TimeSpan.FromSeconds(5)); }
                        catch (AbandonedMutexException) { acquired = true; }

                        if (!string.Equals(Path.GetFullPath(fullPath), Path.GetFullPath(destPath), StringComparison.OrdinalIgnoreCase))
                        {
                            string temp = destPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
                            try
                            {
                                File.WriteAllBytes(temp, contentBytes);
                                if (File.Exists(destPath)) File.Replace(temp, destPath, null, ignoreMetadataErrors: true);
                                else File.Move(temp, destPath);
                            }
                            finally
                            {
                                try { if (File.Exists(temp)) File.Delete(temp); } catch { }
                            }
                        }

                        if (File.Exists(altPath))
                        {
                            try { File.Delete(altPath); } catch { }
                        }
                    }
                    finally
                    {
                        if (acquired) { try { mutex.ReleaseMutex(); } catch { } }
                    }
                }

                // Clear any explicit legacy ProfilePath override so the newly imported local profile takes effect
                OkoSettings s = Load();
                if (!string.IsNullOrEmpty(s.ProfilePath))
                {
                    s.ProfilePath = string.Empty;
                    Save(s);
                }

                ProfileConfig active = LoadActiveProfile(s);
                return new ProfileImportResult
                {
                    Success = true,
                    Profile = active,
                    SavedPath = destPath,
                    Message = $"Imported brand profile '{active.Label}'."
                };
            }
            catch (Exception ex)
            {
                return new ProfileImportResult
                {
                    Success = false,
                    Message = "Could not save imported profile: " + ex.Message
                };
            }
        }

        /// <summary>
        /// Removes local imported brand profiles (profile.json / OfficeProfile.ini) and clears settings.ProfilePath
        /// so OKO reverts to its Neutral Default palette.
        /// </summary>
        public ProfileImportResult ResetProfileToNeutral()
        {
            string dir = Path.GetDirectoryName(_settingsFilePath) ?? GetDefaultDataDirectory();
            try
            {
                using (var mutex = new Mutex(false, _mutexName))
                {
                    bool acquired = false;
                    try
                    {
                        try { acquired = mutex.WaitOne(TimeSpan.FromSeconds(5)); }
                        catch (AbandonedMutexException) { acquired = true; }

                        foreach (string name in new[] { "profile.json", "OfficeProfile.ini" })
                        {
                            string p = Path.Combine(dir, name);
                            if (File.Exists(p)) File.Delete(p);
                        }
                    }
                    finally
                    {
                        if (acquired) { try { mutex.ReleaseMutex(); } catch { } }
                    }
                }

                OkoSettings s = Load();
                if (!string.IsNullOrEmpty(s.ProfilePath))
                {
                    s.ProfilePath = string.Empty;
                    Save(s);
                }

                ProfileConfig active = LoadActiveProfile(s);
                string note = active.HasBrandProfile
                    ? $"Local profile removed, though an external fallback profile is still active ({active.SourcePath})."
                    : "Brand profile reset to Neutral Default.";
                return new ProfileImportResult
                {
                    Success = true,
                    Profile = active,
                    Message = note
                };
            }
            catch (Exception ex)
            {
                return new ProfileImportResult
                {
                    Success = false,
                    Message = "Could not reset brand profile: " + ex.Message
                };
            }
        }

        /// <summary>
        /// Validates and persists the user's configured time zone ID (blank or "SYSTEM" for automatic
        /// Windows system time zone) and optional short display label without overwriting other settings.
        /// </summary>
        public OkoSettings SaveTimeZonePreference(string timeZoneId, string timeZoneLabel = null)
        {
            string normId = string.IsNullOrWhiteSpace(timeZoneId) ||
                            string.Equals(timeZoneId.Trim(), TimeService.SystemTimeZoneToken, StringComparison.OrdinalIgnoreCase)
                ? string.Empty
                : timeZoneId.Trim();

            if (!string.IsNullOrEmpty(normId))
            {
                // Throws TimeZoneNotFoundException / InvalidTimeZoneException if invalid
                TimeZoneInfo.FindSystemTimeZoneById(normId);
            }

            string cleanLabel = SanitizeTimeZoneLabel(timeZoneLabel);
            OkoSettings settings = Load();
            settings.TimeZoneId = normId;
            settings.TimeZoneLabel = cleanLabel;
            Save(settings);
            return settings;
        }

        private static string SanitizeTimeZoneLabel(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
            var sb = new StringBuilder(raw.Length);
            foreach (char c in raw.Trim())
            {
                if (c >= 0x20 && c != '\r' && c != '\n' && c != '\t')
                {
                    sb.Append(c);
                    if (sb.Length >= 24) break;
                }
            }
            return sb.ToString().Trim();
        }
    }
}
