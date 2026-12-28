using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using Microsoft.Win32;

namespace OKO.Setup
{
    public sealed class SetupReport
    {
        public bool Success { get; set; }
        public List<string> Lines { get; } = new List<string>();
        public List<string> Errors { get; } = new List<string>();

        public void Log(string line) => Lines.Add(line);
        public void Fail(string err) { Errors.Add(err); Lines.Add("[FAIL] " + err); }
        public string FormatText() => string.Join(Environment.NewLine, Lines);
    }

    /// <summary>
    /// Core engine for OKOSetup.exe:
    /// - Validation-only mode (read-only: zero filesystem or registry modifications!)
    /// - Repeatable per-user installation scoped strictly to OKO
    /// - Clean uninstallation removing strictly OKO files and keys
    /// </summary>
    public static class InstallerEngine
    {
        private static readonly string LegacyLocalFolderName = "Okely" + "Office";

        private static readonly Dictionary<string, string> KnownTimeZoneShortLabels =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "W. Australia Standard Time", "Perth" },
                { "AUS Eastern Standard Time", "Sydney" },
                { "E. Australia Standard Time", "Brisbane" },
                { "Cen. Australia Standard Time", "Adelaide" },
                { "AUS Central Standard Time", "Darwin" },
                { "Tasmania Standard Time", "Hobart" },
                { "New Zealand Standard Time", "Auckland" },
                { "Singapore Standard Time", "Singapore" },
                { "Tokyo Standard Time", "Tokyo" },
                { "China Standard Time", "Beijing" },
                { "Korea Standard Time", "Seoul" },
                { "India Standard Time", "India" },
                { "Arabian Standard Time", "Dubai" },
                { "GMT Standard Time", "London" },
                { "UTC", "UTC" },
                { "Greenwich Standard Time", "GMT" },
                { "Romance Standard Time", "Paris" },
                { "W. Europe Standard Time", "Berlin" },
                { "Central Europe Standard Time", "Prague" },
                { "Central European Standard Time", "Warsaw" },
                { "South Africa Standard Time", "Johannesburg" },
                { "Eastern Standard Time", "New York" },
                { "Central Standard Time", "Chicago" },
                { "Mountain Standard Time", "Denver" },
                { "Pacific Standard Time", "Los Angeles" },
                { "US Mountain Standard Time", "Phoenix" },
                { "Alaskan Standard Time", "Anchorage" },
                { "Hawaiian Standard Time", "Honolulu" },
                { "Atlantic Standard Time", "Halifax" },
                { "E. South America Standard Time", "Sao Paulo" }
            };

        public static string DefaultDataDir
        {
            get
            {
                string envDir = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
                if (!string.IsNullOrWhiteSpace(envDir)) return envDir;
                string legacyEnvDir = Environment.GetEnvironmentVariable("OKELY_OFFICE_DATA_DIR");
                if (!string.IsNullOrWhiteSpace(legacyEnvDir)) return legacyEnvDir;
                return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OKO");
            }
        }

        public static string LegacyLocalDataDir =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), LegacyLocalFolderName);

        public static string DefaultInstallDir =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OKO", "bin");

        public static string ResolveAutoTimeZoneLabel(string timeZoneId)
        {
            TimeZoneInfo tz = TimeZoneInfo.Local;
            if (!string.IsNullOrWhiteSpace(timeZoneId) &&
                !string.Equals(timeZoneId.Trim(), "SYSTEM", StringComparison.OrdinalIgnoreCase))
            {
                try { tz = TimeZoneInfo.FindSystemTimeZoneById(timeZoneId.Trim()); }
                catch { tz = TimeZoneInfo.Local; }
            }

            if (!string.IsNullOrWhiteSpace(tz.Id) && KnownTimeZoneShortLabels.TryGetValue(tz.Id, out string mapped))
            {
                return mapped;
            }

            string display = tz.DisplayName ?? string.Empty;
            int closeParen = display.IndexOf(')');
            string remainder = closeParen >= 0 && closeParen + 1 < display.Length
                ? display.Substring(closeParen + 1).Trim()
                : display.Trim();

            if (!string.IsNullOrWhiteSpace(remainder))
            {
                if (remainder.StartsWith("Coordinated Universal Time", StringComparison.OrdinalIgnoreCase))
                {
                    return "UTC";
                }
                int sep = remainder.IndexOfAny(new[] { ',', ';', '/' });
                string firstToken = (sep > 0 ? remainder.Substring(0, sep) : remainder).Trim();
                if (!string.IsNullOrWhiteSpace(firstToken) &&
                    firstToken.Length <= 24 &&
                    !firstToken.StartsWith("UTC", StringComparison.OrdinalIgnoreCase))
                {
                    return firstToken;
                }
            }

            TimeSpan offset = tz.GetUtcOffset(DateTimeOffset.UtcNow);
            if (offset == TimeSpan.Zero) return "UTC";
            string sign = offset < TimeSpan.Zero ? "-" : "+";
            TimeSpan abs = offset.Duration();
            return string.Format(CultureInfo.InvariantCulture, "UTC{0}{1:00}:{2:00}", sign, (int)abs.TotalHours, abs.Minutes);
        }

        public static void LoadTimeZonePreference(string targetDataDir, out string timeZoneId, out string timeZoneLabel)
        {
            timeZoneId = string.Empty;
            timeZoneLabel = string.Empty;
            string dataDir = string.IsNullOrWhiteSpace(targetDataDir) ? DefaultDataDir : Path.GetFullPath(targetDataDir);
            string[] candidates = string.IsNullOrWhiteSpace(targetDataDir) && string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OKO_DATA_DIR"))
                ? new[] { Path.Combine(dataDir, "settings.json"), Path.Combine(LegacyLocalDataDir, "settings.json") }
                : new[] { Path.Combine(dataDir, "settings.json") };

            foreach (string settingsPath in candidates)
            {
                if (!File.Exists(settingsPath)) continue;
                try
                {
                    var dict = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(File.ReadAllText(settingsPath));
                    if (dict == null) continue;
                    var ci = ToCaseInsensitiveDictionary(dict);
                    if (ci.TryGetValue("TimeZoneId", out object tzObj) && tzObj != null)
                        timeZoneId = tzObj.ToString().Trim();
                    if (ci.TryGetValue("TimeZoneLabel", out object lblObj) && lblObj != null)
                        timeZoneLabel = lblObj.ToString().Trim();
                    return;
                }
                catch { }
            }
        }

        public static SetupReport SaveTimeZonePreference(string timeZoneId, string timeZoneLabel = null, string targetDataDir = null)
        {
            var report = new SetupReport();
            string normalizedId = string.IsNullOrWhiteSpace(timeZoneId) ||
                                  string.Equals(timeZoneId.Trim(), "SYSTEM", StringComparison.OrdinalIgnoreCase)
                ? string.Empty
                : timeZoneId.Trim();
            string normalizedLabel = string.IsNullOrWhiteSpace(timeZoneLabel) ? string.Empty : timeZoneLabel.Trim();

            if (!string.IsNullOrEmpty(normalizedId))
            {
                try
                {
                    TimeZoneInfo.FindSystemTimeZoneById(normalizedId);
                }
                catch (Exception ex)
                {
                    report.Fail($"Unknown Windows time zone ID '{normalizedId}': {ex.Message}");
                    return report;
                }
            }

            try
            {
                string dataDir = string.IsNullOrWhiteSpace(targetDataDir) ? DefaultDataDir : Path.GetFullPath(targetDataDir);
                Directory.CreateDirectory(dataDir);
                string settingsPath = Path.Combine(dataDir, "settings.json");

                var serializer = new JavaScriptSerializer();
                Dictionary<string, object> dict = null;
                if (File.Exists(settingsPath))
                {
                    try
                    {
                        dict = serializer.Deserialize<Dictionary<string, object>>(File.ReadAllText(settingsPath));
                    }
                    catch { }
                }
                if (dict == null) dict = new Dictionary<string, object>();

                // Remove any differently-cased duplicate keys before setting canonical properties
                foreach (string existingKey in dict.Keys.Where(k =>
                    string.Equals(k, "TimeZoneId", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(k, "TimeZoneLabel", StringComparison.OrdinalIgnoreCase)).ToList())
                {
                    dict.Remove(existingKey);
                }
                dict["TimeZoneId"] = normalizedId;
                dict["TimeZoneLabel"] = normalizedLabel;

                File.WriteAllText(settingsPath, serializer.Serialize(dict), new UTF8Encoding(false));
                string effectiveLabel = string.IsNullOrEmpty(normalizedLabel) ? ResolveAutoTimeZoneLabel(normalizedId) : normalizedLabel;
                string modeDesc = string.IsNullOrEmpty(normalizedId)
                    ? $"Follow Windows system time zone (Automatic; currently {effectiveLabel})"
                    : $"{normalizedId} (Label: {effectiveLabel})";
                report.Log($"[OK] Saved time zone setting to {settingsPath}: {modeDesc}");
                report.Success = true;
            }
            catch (Exception ex)
            {
                report.Fail("Could not save time zone preference: " + ex.Message);
            }
            return report;
        }

        public static bool LoadExcelAuditPreference(string targetDataDir = null)
        {
            string dataDir = string.IsNullOrWhiteSpace(targetDataDir) ? DefaultDataDir : Path.GetFullPath(targetDataDir);
            string[] candidates = string.IsNullOrWhiteSpace(targetDataDir) && string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OKO_DATA_DIR"))
                ? new[] { Path.Combine(dataDir, "settings.json"), Path.Combine(LegacyLocalDataDir, "settings.json") }
                : new[] { Path.Combine(dataDir, "settings.json") };

            foreach (string settingsPath in candidates)
            {
                if (!File.Exists(settingsPath)) continue;
                try
                {
                    var dict = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(File.ReadAllText(settingsPath));
                    if (dict == null) continue;
                    var ci = ToCaseInsensitiveDictionary(dict);
                    if (ci.TryGetValue("ExcelShowOkoXlTab", out object raw) && raw != null)
                    {
                        if (raw is bool b) return b;
                        if (bool.TryParse(raw.ToString(), out bool parsed)) return parsed;
                    }
                    return false;
                }
                catch { }
            }
            return false;
        }

        public static SetupReport SaveExcelAuditPreference(bool enableExcelAudit, string targetDataDir = null)
        {
            var report = new SetupReport();
            try
            {
                string dataDir = string.IsNullOrWhiteSpace(targetDataDir) ? DefaultDataDir : Path.GetFullPath(targetDataDir);
                Directory.CreateDirectory(dataDir);
                string settingsPath = Path.Combine(dataDir, "settings.json");

                var serializer = new JavaScriptSerializer();
                Dictionary<string, object> dict = null;
                if (File.Exists(settingsPath))
                {
                    try
                    {
                        dict = serializer.Deserialize<Dictionary<string, object>>(File.ReadAllText(settingsPath));
                    }
                    catch { }
                }
                if (dict == null) dict = new Dictionary<string, object>();

                foreach (string existingKey in dict.Keys.Where(k =>
                    string.Equals(k, "ExcelShowOkoXlTab", StringComparison.OrdinalIgnoreCase)).ToList())
                {
                    dict.Remove(existingKey);
                }
                dict["ExcelShowOkoXlTab"] = enableExcelAudit;

                File.WriteAllText(settingsPath, serializer.Serialize(dict), new UTF8Encoding(false));
                report.Log(enableExcelAudit
                    ? $"[OK] Excel audit & visualisation (OKO XL tab): Enabled (saved to {settingsPath})"
                    : $"[OK] Excel audit & visualisation (OKO XL tab): Disabled (off by default; can be toggled anytime in Excel under OKO > Tools > Advanced)");
                report.Success = true;
            }
            catch (Exception ex)
            {
                report.Fail("Could not save Excel audit preference: " + ex.Message);
            }
            return report;
        }

        public static bool LoadModernUiPreference(string targetDataDir = null)
        {
            string dataDir = string.IsNullOrWhiteSpace(targetDataDir) ? DefaultDataDir : Path.GetFullPath(targetDataDir);
            string[] candidates = string.IsNullOrWhiteSpace(targetDataDir) && string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OKO_DATA_DIR"))
                ? new[] { Path.Combine(dataDir, "settings.json"), Path.Combine(LegacyLocalDataDir, "settings.json") }
                : new[] { Path.Combine(dataDir, "settings.json") };

            foreach (string settingsPath in candidates)
            {
                if (!File.Exists(settingsPath)) continue;
                try
                {
                    var dict = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(File.ReadAllText(settingsPath));
                    if (dict == null) continue;
                    var ci = ToCaseInsensitiveDictionary(dict);
                    if (ci.TryGetValue("UseModernUi", out object raw) && raw != null)
                    {
                        if (raw is bool b) return b;
                        if (bool.TryParse(raw.ToString(), out bool parsed)) return parsed;
                    }
                    return true;
                }
                catch { }
            }
            return true;
        }

        public static SetupReport SaveModernUiPreference(bool useModernUi, string targetDataDir = null)
        {
            var report = new SetupReport();
            try
            {
                string dataDir = string.IsNullOrWhiteSpace(targetDataDir) ? DefaultDataDir : Path.GetFullPath(targetDataDir);
                Directory.CreateDirectory(dataDir);
                string settingsPath = Path.Combine(dataDir, "settings.json");

                var serializer = new JavaScriptSerializer();
                Dictionary<string, object> dict = null;
                if (File.Exists(settingsPath))
                {
                    try
                    {
                        dict = serializer.Deserialize<Dictionary<string, object>>(File.ReadAllText(settingsPath));
                    }
                    catch { }
                }
                if (dict == null) dict = new Dictionary<string, object>();

                foreach (string existingKey in dict.Keys.Where(k =>
                    string.Equals(k, "UseModernUi", StringComparison.OrdinalIgnoreCase)).ToList())
                {
                    dict.Remove(existingKey);
                }
                dict["UseModernUi"] = useModernUi;

                File.WriteAllText(settingsPath, serializer.Serialize(dict), new UTF8Encoding(false));
                report.Log(useModernUi
                    ? $"[OK] UI appearance: Modern UI (custom Fluent Ribbon icons & themed dialogs; saved to {settingsPath})"
                    : $"[OK] UI appearance: Classic Office UI (native Office icons & standard dialogs; saved to {settingsPath})");
                report.Success = true;
            }
            catch (Exception ex)
            {
                report.Fail("Could not save UI appearance preference: " + ex.Message);
            }
            return report;
        }

        public static bool DetectOfficeDarkMode()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Common", false))
                {
                    object raw = key?.GetValue("UI Theme");
                    if (raw != null && int.TryParse(raw.ToString(), out int code))
                    {
                        if (code == 3 || code == 4) return true;
                        if (code == 0 || code == 5) return false;
                    }
                }
            }
            catch { }

            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize", false))
                {
                    object raw = key?.GetValue("AppsUseLightTheme");
                    if (raw != null && int.TryParse(raw.ToString(), out int val))
                    {
                        return val == 0;
                    }
                }
            }
            catch { }

            return false;
        }

        public static void MigrateLegacyUserData(string targetDataDir, SetupReport report, string legacySourceDir = null)
        {
            string sourceDir = string.IsNullOrWhiteSpace(legacySourceDir) ? LegacyLocalDataDir : Path.GetFullPath(legacySourceDir);
            string destDir = string.IsNullOrWhiteSpace(targetDataDir) ? DefaultDataDir : Path.GetFullPath(targetDataDir);
            if (!Directory.Exists(sourceDir) || string.Equals(Path.GetFullPath(sourceDir), Path.GetFullPath(destDir), StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            try
            {
                Directory.CreateDirectory(destDir);
                foreach (string fileName in new[] { "profile.json", "OfficeProfile.ini", "settings.json" })
                {
                    string src = Path.Combine(sourceDir, fileName);
                    string dst = Path.Combine(destDir, fileName);
                    if (File.Exists(src) && !File.Exists(dst))
                    {
                        File.Copy(src, dst, overwrite: false);
                        report?.Log($"[OK] Migrated existing {fileName} into {destDir}");
                    }
                }

                string srcPrompts = Path.Combine(sourceDir, "Prompts");
                if (Directory.Exists(srcPrompts))
                {
                    string dstPrompts = Path.Combine(destDir, "Prompts");
                    Directory.CreateDirectory(dstPrompts);
                    foreach (string srcFile in Directory.GetFiles(srcPrompts, "Prompt_*.txt"))
                    {
                        string dstFile = Path.Combine(dstPrompts, Path.GetFileName(srcFile));
                        if (!File.Exists(dstFile))
                        {
                            File.Copy(srcFile, dstFile, overwrite: false);
                            report?.Log($"[OK] Migrated custom prompt {Path.GetFileName(srcFile)} into {dstPrompts}");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                report?.Log("[WARN] Non-fatal migration notice: " + ex.Message);
            }
        }

        public static PackageManifest LoadEmbeddedManifest()
        {
            Assembly asm = typeof(InstallerEngine).Assembly;
            using (Stream s = asm.GetManifestResourceStream("OKO.Setup.manifest.json"))
            {
                if (s == null)
                {
                    throw new InvalidOperationException("Embedded manifest.json not found in installer binary.");
                }
                using (var sr = new StreamReader(s, Encoding.UTF8))
                {
                    return PackageManifest.Deserialize(sr.ReadToEnd());
                }
            }
        }

        public static Stream OpenEmbeddedPayloadZip()
        {
            Assembly asm = typeof(InstallerEngine).Assembly;
            Stream s = asm.GetManifestResourceStream("OKO.Setup.Payload.zip");
            if (s == null)
            {
                throw new InvalidOperationException("Embedded Payload.zip not found in installer binary.");
            }
            return s;
        }

        /// <summary>
        /// Validation-only mode: inspects embedded manifest, payload archive SHA-256 hashes,
        /// binary path hygiene, .NET 4.8 runtime, and Office host availability
        /// WITHOUT writing any file or modifying any registry key!
        /// </summary>
        public static SetupReport ValidateOnly(string targetInstallDir = null)
        {
            var report = new SetupReport();
            report.Log("OKO Installer — Validation-Only Mode (read-only; zero system changes)");
            report.Log("-------------------------------------------------------------------------");

            PackageManifest manifest;
            try
            {
                manifest = LoadEmbeddedManifest();
                report.Log($"[OK] Manifest loaded: {manifest.ProductName} {manifest.Version} (Built {manifest.BuildDate})");
                report.Log($"[OK] Manifest lists {manifest.Files.Count} payload file(s) and {manifest.AddIns.Count} Office host add-in(s).");
            }
            catch (Exception ex)
            {
                report.Fail("Failed to load embedded manifest: " + ex.Message);
                return report;
            }

            // 1. Verify .NET Framework 4.8 runtime
            int? release = GetNetFxRelease();
            if (release.HasValue && release.Value >= 528040)
            {
                report.Log($"[OK] .NET Framework 4.8+ detected (Release={release.Value}).");
            }
            else
            {
                report.Fail($".NET Framework 4.8 or later is required (Release={release?.ToString() ?? "missing"}).");
            }

            // 2. Verify embedded Payload.zip structural integrity, path safety, and every file's SHA-256 checksum in memory
            try
            {
                using (Stream zipStream = OpenEmbeddedPayloadZip())
                using (var archive = new ZipArchive(zipStream, ZipArchiveMode.Read))
                {
                    var seenNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    var entryMap = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
                    foreach (ZipArchiveEntry rawEntry in archive.Entries)
                    {
                        string fn = rawEntry.FullName;
                        if (fn.Contains("..") || fn.Contains("\\") || fn.Contains(":") || fn.StartsWith("/", StringComparison.Ordinal))
                        {
                            report.Fail($"Unsafe ZIP path in Payload.zip: {fn}");
                        }
                        if (!seenNames.Add(fn))
                        {
                            report.Fail($"Duplicate ZIP entry in Payload.zip: {fn}");
                        }
                        else
                        {
                            entryMap[fn] = rawEntry;
                        }
                    }

                    foreach (PayloadFileEntry expected in manifest.Files)
                    {
                        if (!entryMap.TryGetValue(expected.FileName, out ZipArchiveEntry entry))
                        {
                            report.Fail($"Missing payload file in archive: {expected.FileName}");
                            continue;
                        }
                        byte[] bytes;
                        using (var ms = new MemoryStream())
                        using (Stream es = entry.Open())
                        {
                            es.CopyTo(ms);
                            bytes = ms.ToArray();
                        }
                        if (bytes.LongLength != expected.SizeBytes)
                        {
                            report.Fail($"Size mismatch for {expected.FileName}: expected {expected.SizeBytes}, actual {bytes.LongLength}.");
                            continue;
                        }
                        string actualHash = ComputeSha256Hex(bytes);
                        if (!string.Equals(actualHash, expected.Sha256, StringComparison.OrdinalIgnoreCase))
                        {
                            report.Fail($"SHA-256 mismatch for {expected.FileName}: expected {expected.Sha256}, actual {actualHash}.");
                            continue;
                        }

                        // Scan binary in Latin-1 + UTF-16LE (both even and odd byte offsets) for leaked absolute user paths
                        string forbiddenPathMarker = "C:" + Path.DirectorySeparatorChar + "Users" + Path.DirectorySeparatorChar;
                        string latin1 = Encoding.GetEncoding(28591).GetString(bytes);
                        string utf16Even = Encoding.Unicode.GetString(bytes);
                        string utf16Odd = bytes.Length > 1 ? Encoding.Unicode.GetString(bytes, 1, bytes.Length - 1) : string.Empty;
                        if (latin1.IndexOf(forbiddenPathMarker, StringComparison.OrdinalIgnoreCase) >= 0 ||
                            utf16Even.IndexOf(forbiddenPathMarker, StringComparison.OrdinalIgnoreCase) >= 0 ||
                            utf16Odd.IndexOf(forbiddenPathMarker, StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            report.Fail($"Absolute development-machine path detected in {expected.FileName}.");
                            continue;
                        }

                        report.Log($"[OK] Verified payload: {expected.FileName} ({expected.SizeBytes} bytes, SHA-256 OK, clean paths)");
                    }

                    // Validate every add-in's DLL (and any associated Custom Task Pane COM controls) are present in the manifest
                    foreach (AddInRegistrationEntry addIn in manifest.AddIns)
                    {
                        if (!entryMap.ContainsKey(addIn.DllFileName))
                        {
                            report.Fail($"Add-in '{addIn.ProgId}' references missing DLL '{addIn.DllFileName}'.");
                        }
                        if (addIn.ComControls != null)
                        {
                            foreach (ComControlRegistrationEntry ctrl in addIn.ComControls)
                            {
                                if (string.IsNullOrWhiteSpace(ctrl.ProgId) || string.IsNullOrWhiteSpace(ctrl.Clsid) || string.IsNullOrWhiteSpace(ctrl.ClassName))
                                {
                                    report.Fail($"Add-in '{addIn.ProgId}' declares an incomplete COM control registration entry.");
                                }
                                else if (!entryMap.ContainsKey(ctrl.DllFileName))
                                {
                                    report.Fail($"COM control '{ctrl.ProgId}' references missing DLL '{ctrl.DllFileName}'.");
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                report.Fail("Payload archive validation error: " + ex.Message);
            }

            // 3. Detect desktop Office installation & read-only security policy status
            InspectOfficeEnvironment(report);

            // 4. Report effective per-user install directory
            string effectiveDir = string.IsNullOrWhiteSpace(targetInstallDir) ? DefaultInstallDir : targetInstallDir;
            report.Log($"[INFO] Target per-user install directory: {effectiveDir}");

            report.Success = report.Errors.Count == 0;
            report.Log(report.Success ? "[PASS] Validation completed with zero errors." : $"[FAIL] Validation failed with {report.Errors.Count} error(s).");
            return report;
        }

        public static SetupReport Install(
            string installDir,
            ISet<string> selectedHosts = null,
            string timeZoneId = null,
            string timeZoneLabel = null,
            bool applyTimeZone = false,
            string dataDirOverride = null,
            bool enableExcelAudit = false,
            bool applyExcelAudit = false,
            bool useModernUi = true,
            bool applyModernUi = false)
        {
            var report = new SetupReport();
            string targetDir = string.IsNullOrWhiteSpace(installDir) ? DefaultInstallDir : Path.GetFullPath(installDir);

            // Run validation first before writing anything!
            SetupReport val = ValidateOnly(targetDir);
            if (!val.Success)
            {
                foreach (string e in val.Errors) report.Fail(e);
                return report;
            }

            if (applyTimeZone && !string.IsNullOrWhiteSpace(timeZoneId) &&
                !string.Equals(timeZoneId.Trim(), "SYSTEM", StringComparison.OrdinalIgnoreCase))
            {
                try { TimeZoneInfo.FindSystemTimeZoneById(timeZoneId.Trim()); }
                catch (Exception ex)
                {
                    report.Fail($"Unknown Windows time zone ID '{timeZoneId.Trim()}': {ex.Message}");
                    return report;
                }
            }

            PackageManifest manifest = LoadEmbeddedManifest();

            if (selectedHosts != null)
            {
                if (selectedHosts.Count == 0)
                {
                    report.Fail("Select at least one desktop Office app to install (Excel, Word, PowerPoint, or Outlook).");
                    return report;
                }
                var knownHosts = new HashSet<string>(manifest.AddIns.Select(a => a.HostKey), StringComparer.OrdinalIgnoreCase);
                var unknownHosts = selectedHosts.Where(h => !knownHosts.Contains(h)).ToList();
                if (unknownHosts.Count > 0)
                {
                    report.Fail($"Unknown Office host(s): {string.Join(", ", unknownHosts)}. Valid values: {string.Join(", ", knownHosts)}.");
                    return report;
                }
            }

            MutationJournal journal = null;

            try
            {
                journal = new MutationJournal(targetDir);
                journal.EnsureDirectoryWithJournal(targetDir);
                report.Log($"[OK] Mutation journal initialised: {journal.JournalFolder}");

                using (Stream zipStream = OpenEmbeddedPayloadZip())
                using (var archive = new ZipArchive(zipStream, ZipArchiveMode.Read))
                {
                    foreach (PayloadFileEntry pf in manifest.Files)
                    {
                        ZipArchiveEntry entry = archive.GetEntry(pf.FileName);
                        string destPath = Path.Combine(targetDir, pf.FileName);
                        byte[] bytes;
                        using (var ms = new MemoryStream())
                        using (Stream src = entry.Open())
                        {
                            src.CopyTo(ms);
                            bytes = ms.ToArray();
                        }
                        journal.WriteFileWithJournal(destPath, bytes, pf.Sha256);
                        report.Log($"[OK] Installed {destPath}");
                    }
                }

                // Copy installer itself into installDir so Add/Remove Programs Uninstall works standalone
                string selfSrc = typeof(InstallerEngine).Assembly.Location;
                string selfDest = Path.Combine(targetDir, "OKOSetup.exe");
                if (!string.Equals(Path.GetFullPath(selfSrc), Path.GetFullPath(selfDest), StringComparison.OrdinalIgnoreCase))
                {
                    byte[] selfBytes = File.ReadAllBytes(selfSrc);
                    journal.WriteFileWithJournal(selfDest, selfBytes, ComputeSha256Hex(selfBytes));
                }

                // Clean up any prior-generation COM add-in registrations under HKCU (journaled for atomic rollback)
                // so upgrading users never see duplicate Ribbons.
                foreach (LegacyAddInKeySpec legacy in ComRegistrar.LegacyAddInEntries)
                {
                    if (!ComRegistrar.IsLegacyAddInPresent(legacy)) continue;
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Classes\" + legacy.ProgId);
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Classes\CLSID\" + legacy.Clsid);
                    if (Environment.Is64BitOperatingSystem)
                    {
                        journal.RecordHkcuKeyIntent(RegistryView.Registry32, @"Software\Classes\" + legacy.ProgId);
                        journal.RecordHkcuKeyIntent(RegistryView.Registry32, @"Software\Classes\CLSID\" + legacy.Clsid);
                    }
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, legacy.OfficeSubKey);
                    ComRegistrar.UnregisterLegacyAddIn(legacy);
                    report.Log($"[OK] Removed prior-generation {legacy.HostKey} COM registration to prevent duplicate Ribbons.");
                }
                if (ComRegistrar.HasLegacyUninstallEntry())
                {
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, ComRegistrar.LegacyUninstallSubKey);
                    ComRegistrar.RemoveLegacyUninstallEntry();
                }

                // Snapshot every HKCU subtree BEFORE modifying registry so rollback restores prior state cleanly
                foreach (AddInRegistrationEntry entry in manifest.AddIns)
                {
                    if (selectedHosts != null && selectedHosts.Count > 0 && !selectedHosts.Contains(entry.HostKey))
                    {
                        report.Log($"[SKIP] Host not selected: {entry.HostKey}");
                        continue;
                    }

                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Classes\" + entry.ProgId);
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Classes\CLSID\" + entry.Clsid);
                    if (Environment.Is64BitOperatingSystem)
                    {
                        journal.RecordHkcuKeyIntent(RegistryView.Registry32, @"Software\Classes\" + entry.ProgId);
                        journal.RecordHkcuKeyIntent(RegistryView.Registry32, @"Software\Classes\CLSID\" + entry.Clsid);
                    }
                    if (entry.ComControls != null)
                    {
                        foreach (ComControlRegistrationEntry ctrl in entry.ComControls)
                        {
                            journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Classes\" + ctrl.ProgId);
                            journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Classes\CLSID\" + ctrl.Clsid);
                            if (Environment.Is64BitOperatingSystem)
                            {
                                journal.RecordHkcuKeyIntent(RegistryView.Registry32, @"Software\Classes\" + ctrl.ProgId);
                                journal.RecordHkcuKeyIntent(RegistryView.Registry32, @"Software\Classes\CLSID\" + ctrl.Clsid);
                            }
                        }
                    }
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, entry.OfficeSubKey);

                    ComRegistrar.RegisterAddIn(entry, targetDir, manifest.RuntimeVersion);
                    report.Log($"[OK] Registered COM Add-in for {entry.HostKey}: {entry.ProgId} ({entry.Clsid})");
                    if (entry.ComControls != null)
                    {
                        foreach (ComControlRegistrationEntry ctrl in entry.ComControls)
                        {
                            report.Log($"[OK] Registered Custom Task Pane control for {entry.HostKey}: {ctrl.ProgId} ({ctrl.Clsid})");
                        }
                    }
                }

                journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Microsoft\Windows\CurrentVersion\Uninstall\OKO");
                ComRegistrar.WriteUninstallEntry(manifest.Version, targetDir, selfDest);
                report.Log("[OK] Registered per-user Uninstall entry under HKCU.");

                // Migrate prior user profile/settings/prompts (non-destructive copy) and persist requested time zone
                // BEFORE committing the journal so any failure triggers a clean atomic rollback.
                bool customData = !string.IsNullOrWhiteSpace(dataDirOverride) ||
                                  !string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OKO_DATA_DIR"));
                string effectiveDataDir = string.IsNullOrWhiteSpace(dataDirOverride) ? DefaultDataDir : Path.GetFullPath(dataDirOverride);
                if (!customData)
                {
                    MigrateLegacyUserData(effectiveDataDir, report);
                }

                if (applyTimeZone)
                {
                    SetupReport tzRep = SaveTimeZonePreference(timeZoneId, timeZoneLabel, effectiveDataDir);
                    foreach (string line in tzRep.Lines) report.Log(line);
                    if (!tzRep.Success)
                    {
                        throw new InvalidOperationException(string.Join("; ", tzRep.Errors));
                    }
                }

                bool excelSelected = selectedHosts == null || selectedHosts.Count == 0 || selectedHosts.Contains("Excel");
                if (applyExcelAudit && excelSelected)
                {
                    SetupReport auditRep = SaveExcelAuditPreference(enableExcelAudit, effectiveDataDir);
                    foreach (string line in auditRep.Lines) report.Log(line);
                    if (!auditRep.Success)
                    {
                        throw new InvalidOperationException(string.Join("; ", auditRep.Errors));
                    }
                }

                if (applyModernUi)
                {
                    SetupReport uiRep = SaveModernUiPreference(useModernUi, effectiveDataDir);
                    foreach (string line in uiRep.Lines) report.Log(line);
                    if (!uiRep.Success)
                    {
                        throw new InvalidOperationException(string.Join("; ", uiRep.Errors));
                    }
                }

                journal.Commit();
                report.Log("[OK] Mutation journal committed cleanly.");

                report.Success = true;
            }
            catch (Exception ex)
            {
                report.Fail("Installation failed: " + ex.Message);
                if (journal != null)
                {
                    List<string> rollbackErrors = journal.Rollback();
                    if (rollbackErrors.Count == 0)
                    {
                        report.Log("[OK] Mutation journal rolled back all file and registry changes cleanly.");
                    }
                    else
                    {
                        foreach (string rbErr in rollbackErrors)
                        {
                            report.Fail("Rollback warning: " + rbErr);
                        }
                    }
                }
            }
            return report;
        }

        public static SetupReport Uninstall(string installDir = null, bool purgeSettings = false)
        {
            var report = new SetupReport();
            PackageManifest manifest = LoadEmbeddedManifest();
            string targetDir = string.IsNullOrWhiteSpace(installDir) ? DefaultInstallDir : Path.GetFullPath(installDir);

            try
            {
                foreach (AddInRegistrationEntry entry in manifest.AddIns)
                {
                    ComRegistrar.UnregisterAddIn(entry);
                    report.Log($"[OK] Unregistered {entry.HostKey}: {entry.ProgId}");
                }
                ComRegistrar.RemoveUninstallEntry();
                report.Log("[OK] Removed HKCU Uninstall entry.");

                string selfPath = Path.GetFullPath(typeof(InstallerEngine).Assembly.Location);
                foreach (PayloadFileEntry pf in manifest.Files)
                {
                    string p = Path.Combine(targetDir, pf.FileName);
                    if (File.Exists(p))
                    {
                        DeleteFileWithRetry(p);
                        report.Log($"[OK] Deleted {p}");
                    }
                }

                string copiedSetup = Path.Combine(targetDir, "OKOSetup.exe");
                if (File.Exists(copiedSetup) && !string.Equals(Path.GetFullPath(copiedSetup), selfPath, StringComparison.OrdinalIgnoreCase))
                {
                    File.Delete(copiedSetup);
                }

                if (Directory.Exists(targetDir) && !Directory.EnumerateFileSystemEntries(targetDir).Any())
                {
                    Directory.Delete(targetDir);
                    report.Log($"[OK] Removed empty install directory {targetDir}");
                }

                if (purgeSettings)
                {
                    string dataDir = DefaultDataDir;
                    foreach (string fileName in new[] { "settings.json", "table-presets.json", "table-clipboard.json" })
                    {
                        string filePath = Path.Combine(dataDir, fileName);
                        if (File.Exists(filePath))
                        {
                            File.Delete(filePath);
                            report.Log($"[OK] Purged {filePath}");
                        }
                    }
                    foreach (string subDir in new[] { "Journals", "Temp", "TempGraphs", "Prompts" })
                    {
                        string subPath = Path.Combine(dataDir, subDir);
                        if (Directory.Exists(subPath))
                        {
                            try
                            {
                                Directory.Delete(subPath, true);
                                report.Log($"[OK] Purged {subPath}");
                            }
                            catch { }
                        }
                    }
                    if (Directory.Exists(dataDir) && !Directory.EnumerateFileSystemEntries(dataDir).Any())
                    {
                        try { Directory.Delete(dataDir); } catch { }
                    }
                }

                report.Success = true;
                report.Log("[PASS] OKO uninstalled cleanly. Existing Office settings and other add-ins were untouched.");
            }
            catch (Exception ex)
            {
                report.Fail("Uninstall encountered an error: " + ex.Message);
            }
            return report;
        }

        public static SetupReport GetStatus(string installDir = null)
        {
            var report = new SetupReport();
            PackageManifest manifest = LoadEmbeddedManifest();
            string targetDir = string.IsNullOrWhiteSpace(installDir) ? DefaultInstallDir : Path.GetFullPath(installDir);
            report.Log($"OKO Status (InstallDir: {targetDir})");
            foreach (AddInRegistrationEntry entry in manifest.AddIns)
            {
                bool reg = ComRegistrar.IsAddInRegistered(entry);
                bool dll = File.Exists(Path.Combine(targetDir, entry.DllFileName));
                report.Log($"  {entry.HostKey,-12} Registered={reg,-5} BinaryPresent={dll,-5} ProgId={entry.ProgId}");
            }

            bool customDataEnv = !string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OKO_DATA_DIR"));
            string envProfile = Environment.GetEnvironmentVariable("OKO_PROFILE_PATH");
            string dataDir = DefaultDataDir;
            string settingsJson = Path.Combine(dataDir, "settings.json");
            string configuredProfile = null;
            if (File.Exists(settingsJson))
            {
                try
                {
                    var dict = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(File.ReadAllText(settingsJson));
                    if (dict != null && dict.TryGetValue("ProfilePath", out object pp) && pp != null)
                        configuredProfile = pp.ToString().Trim();
                }
                catch { }
            }

            string jsonProfile = Path.Combine(dataDir, "profile.json");
            string localIni = Path.Combine(dataDir, "OfficeProfile.ini");
            string roamingIni = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Okely", "OfficeFormaters", "OfficeProfile.ini");
            if (!string.IsNullOrWhiteSpace(envProfile) && File.Exists(envProfile)) report.Log($"  BrandProfile Active (ENV):  {envProfile}");
            else if (!string.IsNullOrWhiteSpace(configuredProfile) && File.Exists(configuredProfile)) report.Log($"  BrandProfile Active (CFG):  {configuredProfile}");
            else if (File.Exists(jsonProfile)) report.Log($"  BrandProfile Active (JSON): {jsonProfile}");
            else if (File.Exists(localIni)) report.Log($"  BrandProfile Active (INI):  {localIni}");
            else if (!customDataEnv && File.Exists(roamingIni)) report.Log($"  BrandProfile Active (INI):  {roamingIni}");
            else report.Log("  BrandProfile Neutral Default (no custom profile.json or OfficeProfile.ini installed)");

            LoadTimeZonePreference(null, out string tzId, out string tzLabel);
            string effLabel = string.IsNullOrWhiteSpace(tzLabel) ? ResolveAutoTimeZoneLabel(tzId) : tzLabel;
            report.Log(string.IsNullOrWhiteSpace(tzId)
                ? $"  TimeZone     Follow Windows system time zone (Automatic; Label: {effLabel})"
                : $"  TimeZone     {tzId} (Label: {effLabel})");

            bool excelAuditEnabled = LoadExcelAuditPreference(null);
            report.Log(excelAuditEnabled
                ? "  ExcelAudit   Enabled (OKO XL audit & visualisation tab visible)"
                : "  ExcelAudit   Disabled (off by default; enable in OKOSetup or Excel > OKO > Tools > Advanced)");

            bool modernUiEnabled = LoadModernUiPreference(null);
            report.Log(modernUiEnabled
                ? "  UiMode       Modern UI (custom Fluent Ribbon icons & themed dialogs)"
                : "  UiMode       Classic Office UI (native Office icons & standard dialogs)");

            report.Success = true;
            return report;
        }

        /// <summary>
        /// Validates and imports a user-supplied profile.json (or OfficeProfile.ini) into %LOCALAPPDATA%\OKO\.
        /// Never overwrites an existing profile if validation fails.
        /// </summary>
        public static SetupReport ImportProfile(string sourcePath, string targetDataDir = null)
        {
            var report = new SetupReport();
            if (string.IsNullOrWhiteSpace(sourcePath) || !File.Exists(sourcePath))
            {
                report.Fail("Selected profile file does not exist.");
                return report;
            }

            string content;
            try
            {
                content = File.ReadAllText(sourcePath, Encoding.UTF8);
            }
            catch (Exception ex)
            {
                report.Fail("Could not read profile file: " + ex.Message);
                return report;
            }

            string ext = Path.GetExtension(sourcePath) ?? string.Empty;
            bool isIni = string.Equals(ext, ".ini", StringComparison.OrdinalIgnoreCase) ||
                (!content.TrimStart().StartsWith("{", StringComparison.Ordinal) && content.Contains("="));

            var errors = new List<string>();
            string detectedLabel = "Profile Colours";

            if (isIni)
            {
                bool hasSchema1 = false;
                using (var sr = new StringReader(content))
                {
                    string line;
                    while ((line = sr.ReadLine()) != null)
                    {
                        string t = line.Trim();
                        if (t.Length == 0 || t.StartsWith(";", StringComparison.Ordinal) || t.StartsWith("#", StringComparison.Ordinal)) continue;
                        int eq = t.IndexOf('=');
                        if (eq <= 0) continue;
                        string k = t.Substring(0, eq).Trim();
                        string v = t.Substring(eq + 1).Trim();
                        if (string.Equals(k, "Schema", StringComparison.OrdinalIgnoreCase) && string.Equals(v, "1", StringComparison.Ordinal))
                        {
                            hasSchema1 = true;
                        }
                        else if ((string.Equals(k, "ProfileLabel", StringComparison.OrdinalIgnoreCase) || string.Equals(k, "Label", StringComparison.OrdinalIgnoreCase)) && v.Length > 0)
                        {
                            detectedLabel = v;
                        }
                    }
                }
                if (!hasSchema1)
                {
                    errors.Add("OfficeProfile.ini must include Schema=1.");
                }
            }
            else
            {
                ValidateProfileJson(content, out detectedLabel, errors);
            }

            if (errors.Count > 0)
            {
                report.Fail("Brand profile validation failed; existing profile was NOT changed:");
                foreach (string err in errors)
                {
                    report.Fail("  " + err);
                }
                return report;
            }

            try
            {
                string destDir = string.IsNullOrWhiteSpace(targetDataDir) ? DefaultDataDir : Path.GetFullPath(targetDataDir);
                Directory.CreateDirectory(destDir);
                string destFileName = isIni ? "OfficeProfile.ini" : "profile.json";
                string destPath = Path.Combine(destDir, destFileName);
                File.WriteAllText(destPath, content, new UTF8Encoding(false));

                report.Log($"[OK] Validated brand profile '{detectedLabel}'.");
                report.Log($"[OK] Saved to: {destPath}");
                if (isIni && File.Exists(Path.Combine(destDir, "profile.json")))
                {
                    report.Log("[WARN] A profile.json file also exists in this folder and takes precedence over OfficeProfile.ini.");
                }
                report.Log("[PASS] Brand profile imported. Restart Excel, Word, PowerPoint, or Classic Outlook to apply it.");
                report.Success = true;
            }
            catch (Exception ex)
            {
                report.Fail("Could not save imported profile: " + ex.Message);
            }

            return report;
        }

        public static SetupReport RemoveImportedProfile(string targetDataDir = null)
        {
            var report = new SetupReport();
            try
            {
                string destDir = string.IsNullOrWhiteSpace(targetDataDir) ? DefaultDataDir : Path.GetFullPath(targetDataDir);
                string jsonPath = Path.Combine(destDir, "profile.json");
                string iniPath = Path.Combine(destDir, "OfficeProfile.ini");
                bool removedAny = false;
                if (File.Exists(jsonPath))
                {
                    File.Delete(jsonPath);
                    report.Log($"[OK] Removed {jsonPath}");
                    removedAny = true;
                }
                if (File.Exists(iniPath))
                {
                    File.Delete(iniPath);
                    report.Log($"[OK] Removed {iniPath}");
                    removedAny = true;
                }
                report.Log(removedAny
                    ? "[PASS] Custom local brand profile removed. Restart Office to return to Neutral Default (unless a roaming OfficeProfile.ini is present)."
                    : "[INFO] No local profile.json or OfficeProfile.ini was found in " + destDir);
                report.Success = true;
            }
            catch (Exception ex)
            {
                report.Fail("Could not remove local brand profile: " + ex.Message);
            }
            return report;
        }

        private static void ValidateProfileJson(string json, out string label, List<string> errors)
        {
            label = "Profile Colours";
            var hexRegex = new Regex("^#?[0-9A-Fa-f]{6}$", RegexOptions.Compiled);
            Dictionary<string, object> raw;
            try
            {
                var serializer = new JavaScriptSerializer();
                var parsed = serializer.Deserialize<Dictionary<string, object>>(json);
                if (parsed == null)
                {
                    errors.Add("Profile JSON root must be a JSON object ({ ... }).");
                    return;
                }
                raw = ToCaseInsensitiveDictionary(parsed);
            }
            catch (Exception ex)
            {
                errors.Add("Invalid JSON syntax: " + ex.Message);
                return;
            }

            string lbl = ReadJsonString(raw, "label") ?? ReadJsonString(raw, "profileLabel");
            if (!string.IsNullOrWhiteSpace(lbl)) label = lbl;

            string curr = ReadJsonString(raw, "defaultCurrencySymbol");
            if (!string.IsNullOrEmpty(curr) && curr.Length > 5)
            {
                errors.Add("defaultCurrencySymbol must be 1 to 5 characters.");
            }

            if (HasNonNullJsonKey(raw, "preferredBodyFontSizePt") || HasNonNullJsonKey(raw, "mailFontSize"))
            {
                double? bodyPt = ReadJsonDouble(raw, "preferredBodyFontSizePt") ?? ReadJsonDouble(raw, "mailFontSize");
                if (!bodyPt.HasValue || bodyPt.Value < 6.0 || bodyPt.Value > 72.0 || Math.Abs(bodyPt.Value - Math.Round(bodyPt.Value)) >= 1e-6)
                {
                    errors.Add("preferredBodyFontSizePt must be a whole number between 6 and 72.");
                }
            }

            ValidateHexDict(raw, "palette", new[] { "primary", "accent", "highlight", "accentDark", "darkAccent", "accentLight", "lightAccent", "bright", "brightAccent", "positive", "negative", "ink", "paper" }, hexRegex, errors);
            ValidateHexDict(raw, "modelColours", new[] { "modelMuted", "inputFill", "positiveFill", "importFill", "exportFill", "calcFill", "neutralFill", "negativeFill", "negativeInk", "modelNeutral", "modelLink", "modelInput", "referenceLink" }, hexRegex, errors);
            ValidateHexDict(raw, "modelColors", new[] { "modelMuted", "inputFill", "positiveFill", "importFill", "exportFill", "calcFill", "neutralFill", "negativeFill", "negativeInk", "modelNeutral", "modelLink", "modelInput", "referenceLink" }, hexRegex, errors);

            foreach (string key in new[] { "tableHeaderHex", "tableHeader", "tableHeaderTextHex", "tableHeaderText", "tableGridHex", "tableGrid", "approvalColourHex", "approvalColorHex", "approvalColour", "modelMutedHex", "inputFillHex", "positiveFillHex", "importFillHex", "exportFillHex", "calcFillHex", "neutralFillHex", "negativeFillHex", "negativeInkHex", "modelNeutralHex", "modelLinkHex", "modelInputHex", "referenceLinkHex" })
            {
                string val = ReadJsonString(raw, key);
                if (!string.IsNullOrWhiteSpace(val) && !hexRegex.IsMatch(val))
                {
                    errors.Add($"Invalid hex colour for '{key}': '{val}'. Expected #RRGGBB.");
                }
            }

            if (raw.TryGetValue("bulletPreset", out object bpObj) && bpObj is Dictionary<string, object> bpRaw)
            {
                var bp = ToCaseInsensitiveDictionary(bpRaw);
                double? m = ReadJsonDouble(bp, "marginToBulletCm");
                double? g = ReadJsonDouble(bp, "bulletToTextCm");
                if (!m.HasValue || !g.HasValue || m.Value < 0 || g.Value < 0 || m.Value > 5.0 || g.Value > 5.0)
                {
                    errors.Add("bulletPreset requires marginToBulletCm and bulletToTextCm between 0 and 5 cm.");
                }
            }
            else if (HasNonNullJsonKey(raw, "bulletIndentCm"))
            {
                double? indent = ReadJsonDouble(raw, "bulletIndentCm");
                if (!indent.HasValue || indent.Value < 0 || indent.Value > 5.0)
                {
                    errors.Add("bulletIndentCm must be between 0 and 5 cm.");
                }
            }
        }

        private static void ValidateHexDict(Dictionary<string, object> root, string dictKey, string[] keys, Regex hexRegex, List<string> errors)
        {
            if (!root.TryGetValue(dictKey, out object obj) || !(obj is Dictionary<string, object> childRaw)) return;
            var child = ToCaseInsensitiveDictionary(childRaw);
            foreach (string k in keys)
            {
                string val = ReadJsonString(child, k);
                if (!string.IsNullOrWhiteSpace(val) && !hexRegex.IsMatch(val))
                {
                    errors.Add($"Invalid hex colour for '{dictKey}.{k}': '{val}'. Expected #RRGGBB.");
                }
            }
        }

        private static Dictionary<string, object> ToCaseInsensitiveDictionary(IDictionary<string, object> source)
        {
            var result = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            if (source == null) return result;
            foreach (KeyValuePair<string, object> kv in source)
            {
                result[kv.Key] = kv.Value;
            }
            return result;
        }

        private static bool HasNonNullJsonKey(Dictionary<string, object> dict, string key)
        {
            return dict != null && dict.TryGetValue(key, out object val) && val != null;
        }

        private static string ReadJsonString(Dictionary<string, object> dict, string key)
        {
            if (dict != null && dict.TryGetValue(key, out object val) && val != null)
            {
                return val.ToString().Trim();
            }
            return null;
        }

        private static double? ReadJsonDouble(Dictionary<string, object> dict, string key)
        {
            string s = ReadJsonString(dict, key);
            if (string.IsNullOrWhiteSpace(s)) return null;
            if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out double d) && !double.IsNaN(d) && !double.IsInfinity(d))
            {
                return d;
            }
            return null;
        }

        private static void InspectOfficeEnvironment(SetupReport report)
        {
            try
            {
                using (RegistryKey hklm64 = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
                using (RegistryKey c2r = hklm64.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration", false))
                {
                    if (c2r != null)
                    {
                        string ver = Convert.ToString(c2r.GetValue("VersionToReport"));
                        string plat = Convert.ToString(c2r.GetValue("Platform"));
                        string path = Convert.ToString(c2r.GetValue("InstallationPath"));
                        report.Log($"[OK] Desktop Office detected: Version={ver}, Platform={plat}, Path={path}");
                    }
                    else
                    {
                        report.Log("[INFO] Office Click-to-Run registry key not detected (MSI or Office not yet installed).");
                    }
                }

                foreach (string app in new[] { "Excel", "Word", "PowerPoint", "Outlook" })
                {
                    using (RegistryKey pol = Registry.CurrentUser.OpenSubKey($@"Software\Policies\Microsoft\Office\16.0\{app}\Security", false))
                    {
                        if (pol != null)
                        {
                            object reqSig = pol.GetValue("RequireAddinSig");
                            object disAll = pol.GetValue("DisableAllAddins");
                            if (Convert.ToInt32(reqSig ?? 0) == 1 || Convert.ToInt32(disAll ?? 0) == 1)
                            {
                                report.Log($"[WARN] {app} policy sets RequireAddinSig={reqSig}, DisableAllAddins={disAll}. Code signing or policy exemption may be required.");
                            }
                        }
                    }
                }
            }
            catch { }
        }

        private static int? GetNetFxRelease()
        {
            try
            {
                using (RegistryKey hklm32 = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry32))
                using (RegistryKey ndp = hklm32.OpenSubKey(@"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full", false))
                {
                    object val = ndp?.GetValue("Release");
                    if (val != null) return Convert.ToInt32(val);
                }
            }
            catch { }
            return null;
        }

        private static void DeleteFileWithRetry(string path)
        {
            for (int attempt = 0; attempt < 8; attempt++)
            {
                try
                {
                    File.Delete(path);
                    return;
                }
                catch (UnauthorizedAccessException) when (attempt < 7)
                {
                    System.Threading.Thread.Sleep(350);
                }
                catch (IOException) when (attempt < 7)
                {
                    System.Threading.Thread.Sleep(350);
                }
            }
            File.Delete(path);
        }

        public static string ComputeSha256Hex(byte[] bytes)
        {
            using (var sha = SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(bytes);
                var sb = new StringBuilder(hash.Length * 2);
                foreach (byte b in hash) sb.Append(b.ToString("x2"));
                return sb.ToString();
            }
        }
    }
}
