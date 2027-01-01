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
using OKO.Shared;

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
    /// - Repeatable per-user installation scoped strictly to OKO (single-pass Payload.zip validation/extraction)
    /// - Clean uninstallation removing strictly OKO files and keys
    /// </summary>
    public static class InstallerEngine
    {
        private static readonly string LegacyLocalFolderName = "Okely" + "Office";
        private static readonly Regex HexColorRegex = new Regex("^#?[0-9A-Fa-f]{6}$", RegexOptions.Compiled | RegexOptions.CultureInvariant);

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
            return TimeZoneLabelCatalog.ResolveAutoLabel(timeZoneId);
        }

        private static bool HasCustomDataDirEnv()
        {
            return !string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OKO_DATA_DIR")) ||
                   !string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("OKELY_OFFICE_DATA_DIR"));
        }

        private static Dictionary<string, object> TryReadSettingsDict(string settingsPath)
        {
            if (!LocalPathGuard.TryValidateLocalPath(settingsPath, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string safePath, out _))
            {
                return null;
            }
            if (!File.Exists(safePath)) return null;
            try
            {
                string text = LocalPathGuard.ReadBoundedText(safePath, LocalPathGuard.MaxSettingsFileBytes);
                var dict = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(text);
                return dict != null ? ToCaseInsensitiveDictionary(dict) : null;
            }
            catch
            {
                return null;
            }
        }

        public static void LoadInstallPreferences(string targetDataDir, out string timeZoneId, out string timeZoneLabel, out bool excelAuditEnabled)
        {
            timeZoneId = string.Empty;
            timeZoneLabel = string.Empty;
            excelAuditEnabled = false;

            string rawDataDir = string.IsNullOrWhiteSpace(targetDataDir) ? DefaultDataDir : targetDataDir;
            if (!LocalPathGuard.TryValidateLocalPath(rawDataDir, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string dataDir, out _))
            {
                return;
            }
            string[] candidates = string.IsNullOrWhiteSpace(targetDataDir) && !HasCustomDataDirEnv()
                ? new[] { Path.Combine(dataDir, "settings.json"), Path.Combine(LegacyLocalDataDir, "settings.json") }
                : new[] { Path.Combine(dataDir, "settings.json") };

            foreach (string settingsPath in candidates)
            {
                Dictionary<string, object> ci = TryReadSettingsDict(settingsPath);
                if (ci == null) continue;
                if (ci.TryGetValue("TimeZoneId", out object tzObj) && tzObj != null)
                    timeZoneId = tzObj.ToString().Trim();
                if (ci.TryGetValue("TimeZoneLabel", out object lblObj) && lblObj != null)
                    timeZoneLabel = LocalPathGuard.NormalizeTimeZoneLabel(lblObj.ToString());
                if (ci.TryGetValue("ExcelShowOkoXlTab", out object raw) && raw != null)
                {
                    if (raw is bool b) excelAuditEnabled = b;
                    else if (bool.TryParse(raw.ToString(), out bool parsed)) excelAuditEnabled = parsed;
                }
                return;
            }
        }

        public static void LoadTimeZonePreference(string targetDataDir, out string timeZoneId, out string timeZoneLabel)
        {
            LoadInstallPreferences(targetDataDir, out timeZoneId, out timeZoneLabel, out _);
        }

        public static SetupReport SaveTimeZonePreference(string timeZoneId, string timeZoneLabel = null, string targetDataDir = null)
        {
            return SaveInstallPreferences(
                applyTimeZone: true,
                timeZoneId: timeZoneId,
                timeZoneLabel: timeZoneLabel,
                applyExcelAudit: false,
                enableExcelAudit: false,
                targetDataDir: targetDataDir);
        }

        public static bool LoadExcelAuditPreference(string targetDataDir = null)
        {
            LoadInstallPreferences(targetDataDir, out _, out _, out bool enabled);
            return enabled;
        }

        public static SetupReport SaveExcelAuditPreference(bool enableExcelAudit, string targetDataDir = null)
        {
            return SaveInstallPreferences(
                applyTimeZone: false,
                timeZoneId: null,
                timeZoneLabel: null,
                applyExcelAudit: true,
                enableExcelAudit: enableExcelAudit,
                targetDataDir: targetDataDir);
        }

        internal static SetupReport SaveInstallPreferences(
            bool applyTimeZone,
            string timeZoneId,
            string timeZoneLabel,
            bool applyExcelAudit,
            bool enableExcelAudit,
            string targetDataDir = null)
        {
            var report = new SetupReport();
            string normalizedId = string.Empty;
            string normalizedLabel = string.Empty;

            if (applyTimeZone)
            {
                normalizedId = string.IsNullOrWhiteSpace(timeZoneId) ||
                               string.Equals(timeZoneId.Trim(), "SYSTEM", StringComparison.OrdinalIgnoreCase)
                    ? string.Empty
                    : timeZoneId.Trim();
                normalizedLabel = LocalPathGuard.NormalizeTimeZoneLabel(timeZoneLabel);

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
            }

            try
            {
                string rawDataDir = string.IsNullOrWhiteSpace(targetDataDir) ? DefaultDataDir : targetDataDir;
                if (!LocalPathGuard.TryValidateLocalPath(rawDataDir, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string dataDir, out string pathErr))
                {
                    report.Fail("Invalid data directory: " + pathErr);
                    return report;
                }
                Directory.CreateDirectory(dataDir);
                string settingsPath = Path.Combine(dataDir, "settings.json");

                var serializer = new JavaScriptSerializer();
                Dictionary<string, object> dict = null;
                if (File.Exists(settingsPath))
                {
                    try
                    {
                        string existingText = LocalPathGuard.ReadBoundedText(settingsPath, LocalPathGuard.MaxSettingsFileBytes);
                        dict = serializer.Deserialize<Dictionary<string, object>>(existingText);
                    }
                    catch { }
                }
                if (dict == null) dict = new Dictionary<string, object>();

                if (applyTimeZone)
                {
                    foreach (string existingKey in dict.Keys.Where(k =>
                        string.Equals(k, "TimeZoneId", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(k, "TimeZoneLabel", StringComparison.OrdinalIgnoreCase)).ToList())
                    {
                        dict.Remove(existingKey);
                    }
                    dict["TimeZoneId"] = normalizedId;
                    dict["TimeZoneLabel"] = normalizedLabel;
                }

                if (applyExcelAudit)
                {
                    foreach (string existingKey in dict.Keys.Where(k =>
                        string.Equals(k, "ExcelShowOkoXlTab", StringComparison.OrdinalIgnoreCase)).ToList())
                    {
                        dict.Remove(existingKey);
                    }
                    dict["ExcelShowOkoXlTab"] = enableExcelAudit;
                }

                LocalPathGuard.WriteTextAtomic(settingsPath, serializer.Serialize(dict));

                if (applyTimeZone)
                {
                    string effectiveLabel = string.IsNullOrEmpty(normalizedLabel) ? ResolveAutoTimeZoneLabel(normalizedId) : normalizedLabel;
                    string modeDesc = string.IsNullOrEmpty(normalizedId)
                        ? $"Follow Windows system time zone (Automatic; currently {effectiveLabel})"
                        : $"{normalizedId} (Label: {effectiveLabel})";
                    report.Log($"[OK] Saved time zone setting to {settingsPath}: {modeDesc}");
                }
                if (applyExcelAudit)
                {
                    report.Log(enableExcelAudit
                        ? $"[OK] Excel audit & visualisation (OKO XL tab): Enabled (saved to {settingsPath})"
                        : $"[OK] Excel audit & visualisation (OKO XL tab): Disabled (off by default; can be toggled anytime in Excel under OKO > Tools > Advanced)");
                }
                report.Success = true;
            }
            catch (Exception ex)
            {
                report.Fail("Could not save installer preferences: " + ex.Message);
            }
            return report;
        }

        public static void MigrateLegacyUserData(string targetDataDir, SetupReport report, string legacySourceDir = null)
        {
            string rawSource = string.IsNullOrWhiteSpace(legacySourceDir) ? LegacyLocalDataDir : legacySourceDir;
            string rawDest = string.IsNullOrWhiteSpace(targetDataDir) ? DefaultDataDir : targetDataDir;
            if (!LocalPathGuard.TryValidateLocalPath(rawSource, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string sourceDir, out _) ||
                !LocalPathGuard.TryValidateLocalPath(rawDest, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string destDir, out _))
            {
                return;
            }
            if (!Directory.Exists(sourceDir) || string.Equals(sourceDir, destDir, StringComparison.OrdinalIgnoreCase))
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
                    if (File.Exists(src) && !File.Exists(dst) &&
                        !LocalPathGuard.HasReparsePointInChain(src, out _) &&
                        !LocalPathGuard.HasReparsePointInChain(dst, out _))
                    {
                        byte[] data = LocalPathGuard.ReadBoundedBytes(src, LocalPathGuard.MaxProfileFileBytes);
                        LocalPathGuard.WriteBytesAtomic(dst, data);
                        report?.Log($"[OK] Migrated existing {fileName} into {destDir}");
                    }
                }

                string srcPrompts = Path.Combine(sourceDir, "Prompts");
                if (Directory.Exists(srcPrompts) && !LocalPathGuard.HasReparsePointInChain(srcPrompts, out _))
                {
                    string dstPrompts = Path.Combine(destDir, "Prompts");
                    Directory.CreateDirectory(dstPrompts);
                    foreach (string srcFile in Directory.GetFiles(srcPrompts, "Prompt_*.txt"))
                    {
                        string dstFile = Path.Combine(dstPrompts, Path.GetFileName(srcFile));
                        if (!File.Exists(dstFile) && !LocalPathGuard.HasReparsePointInChain(srcFile, out _))
                        {
                            byte[] data = LocalPathGuard.ReadBoundedBytes(srcFile, 256 * 1024);
                            LocalPathGuard.WriteBytesAtomic(dstFile, data);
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

        private static byte[] ReadZipEntryBounded(ZipArchiveEntry entry, long maxBytes)
        {
            long cap = Math.Min(Math.Max(maxBytes, 0L), 64L * 1024L * 1024L);
            using (var ms = new MemoryStream((int)Math.Min(cap, 1024 * 1024)))
            using (Stream es = entry.Open())
            {
                var buf = new byte[65536];
                long total = 0;
                int read;
                while ((read = es.Read(buf, 0, buf.Length)) > 0)
                {
                    total += read;
                    if (total > cap)
                    {
                        throw new InvalidOperationException($"ZIP entry '{entry.FullName}' exceeds expected size limit ({cap} bytes).");
                    }
                    ms.Write(buf, 0, read);
                }
                return ms.ToArray();
            }
        }

        /// <summary>
        /// Validation-only mode: inspects embedded manifest, payload archive SHA-256 hashes,
        /// binary path hygiene, .NET 4.8 runtime, and Office host availability
        /// WITHOUT writing any file or modifying any registry key!
        /// </summary>
        public static SetupReport ValidateOnly(string targetInstallDir = null)
        {
            return ValidateAndExtractPayload(targetInstallDir, retainBytes: false, out _, out _);
        }

        private static SetupReport ValidateAndExtractPayload(
            string targetInstallDir,
            bool retainBytes,
            out PackageManifest manifest,
            out Dictionary<string, byte[]> extractedFiles)
        {
            manifest = null;
            extractedFiles = retainBytes ? new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase) : null;
            var report = new SetupReport();
            report.Log("OKO Installer - Validation-Only Mode (read-only; zero system changes)");
            report.Log("-------------------------------------------------------------------------");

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

            // 2. Verify embedded Payload.zip structural integrity, exact inventory parity, path safety, and SHA-256 in one pass
            try
            {
                using (var sha = SHA256.Create())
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

                    if (entryMap.Count != manifest.Files.Count)
                    {
                        report.Fail($"Payload.zip entry count ({entryMap.Count}) does not match manifest file count ({manifest.Files.Count}).");
                    }

                    foreach (PayloadFileEntry expected in manifest.Files)
                    {
                        if (!entryMap.TryGetValue(expected.FileName, out ZipArchiveEntry entry))
                        {
                            report.Fail($"Missing payload file in archive: {expected.FileName}");
                            continue;
                        }
                        byte[] bytes = ReadZipEntryBounded(entry, expected.SizeBytes + 1);
                        if (bytes.LongLength != expected.SizeBytes)
                        {
                            report.Fail($"Size mismatch for {expected.FileName}: expected {expected.SizeBytes}, actual {bytes.LongLength}.");
                            continue;
                        }
                        string actualHash = ComputeSha256Hex(sha, bytes);
                        if (!string.Equals(actualHash, expected.Sha256, StringComparison.OrdinalIgnoreCase))
                        {
                            report.Fail($"SHA-256 mismatch for {expected.FileName}: expected {expected.Sha256}, actual {actualHash}.");
                            continue;
                        }

                        // Zero-allocation byte scan (ASCII + UTF-16LE) for leaked local user paths
                        if (LocalPathGuard.ContainsForbiddenUserPathBytes(bytes))
                        {
                            report.Fail($"Absolute development-machine path detected in {expected.FileName}.");
                            continue;
                        }

                        if (retainBytes)
                        {
                            extractedFiles[expected.FileName] = bytes;
                        }
                        report.Log($"[OK] Verified payload: {expected.FileName} ({expected.SizeBytes} bytes, SHA-256 OK, clean paths)");
                    }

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

            // 4. Validate effective per-user install directory
            string effectiveRawDir = string.IsNullOrWhiteSpace(targetInstallDir) ? DefaultInstallDir : targetInstallDir;
            if (!LocalPathGuard.TryValidateLocalPath(effectiveRawDir, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string safeDir, out string dirErr))
            {
                report.Fail("Invalid target install directory: " + dirErr);
            }
            else if (safeDir.IndexOf('%') >= 0 || safeDir.IndexOf('"') >= 0)
            {
                report.Fail("Target install directory must not contain '%' or '\"' characters.");
            }
            else
            {
                report.Log($"[INFO] Target per-user install directory: {safeDir.TrimEnd('\\')}");
            }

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
            bool applyExcelAudit = false)
        {
            var report = new SetupReport();
            string rawTarget = string.IsNullOrWhiteSpace(installDir) ? DefaultInstallDir : installDir;
            if (!LocalPathGuard.TryValidateLocalPath(rawTarget, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string targetDir, out string targetErr))
            {
                report.Fail("Invalid install directory: " + targetErr);
                return report;
            }
            targetDir = targetDir.TrimEnd('\\');
            if (targetDir.IndexOf('%') >= 0 || targetDir.IndexOf('"') >= 0)
            {
                report.Fail("Install directory must not contain '%' or '\"' characters.");
                return report;
            }

            // Single-pass validate + extract Payload.zip in memory (zero double decompression, zero TOCTOU)
            SetupReport val = ValidateAndExtractPayload(targetDir, retainBytes: true, out PackageManifest manifest, out Dictionary<string, byte[]> validatedFiles);
            if (!val.Success || manifest == null || validatedFiles == null)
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

                foreach (PayloadFileEntry pf in manifest.Files)
                {
                    string destPath = Path.Combine(targetDir, pf.FileName);
                    journal.WriteFileWithJournalDeferred(destPath, validatedFiles[pf.FileName], pf.Sha256);
                    report.Log($"[OK] Installed {destPath}");
                }

                // Copy installer itself into installDir so Add/Remove Programs Uninstall works standalone
                string selfSrc = typeof(InstallerEngine).Assembly.Location;
                string selfDest = Path.Combine(targetDir, "OKOSetup.exe");
                if (!string.Equals(Path.GetFullPath(selfSrc), Path.GetFullPath(selfDest), StringComparison.OrdinalIgnoreCase))
                {
                    byte[] selfBytes = File.ReadAllBytes(selfSrc);
                    journal.WriteFileWithJournalDeferred(selfDest, selfBytes, ComputeSha256Hex(selfBytes));
                }
                journal.FlushJournal();

                // Batch-snapshot all HKCU subtrees BEFORE mutating registry (1 durable persist instead of ~35)
                var legacyToRemove = new List<LegacyAddInKeySpec>();
                foreach (LegacyAddInKeySpec legacy in ComRegistrar.LegacyAddInEntries)
                {
                    if (!ComRegistrar.IsLegacyAddInPresent(legacy)) continue;
                    legacyToRemove.Add(legacy);
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Classes\" + legacy.ProgId, persistNow: false);
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Classes\CLSID\" + legacy.Clsid, persistNow: false);
                    if (Environment.Is64BitOperatingSystem)
                    {
                        journal.RecordHkcuKeyIntent(RegistryView.Registry32, @"Software\Classes\" + legacy.ProgId, persistNow: false);
                        journal.RecordHkcuKeyIntent(RegistryView.Registry32, @"Software\Classes\CLSID\" + legacy.Clsid, persistNow: false);
                    }
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, legacy.OfficeSubKey, persistNow: false);
                }
                bool removeLegacyUninstall = ComRegistrar.HasLegacyUninstallEntry();
                if (removeLegacyUninstall)
                {
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, ComRegistrar.LegacyUninstallSubKey, persistNow: false);
                }

                var selectedAddIns = new List<AddInRegistrationEntry>();
                foreach (AddInRegistrationEntry entry in manifest.AddIns)
                {
                    if (selectedHosts != null && selectedHosts.Count > 0 && !selectedHosts.Contains(entry.HostKey))
                    {
                        report.Log($"[SKIP] Host not selected: {entry.HostKey}");
                        continue;
                    }
                    selectedAddIns.Add(entry);
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Classes\" + entry.ProgId, persistNow: false);
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Classes\CLSID\" + entry.Clsid, persistNow: false);
                    if (Environment.Is64BitOperatingSystem)
                    {
                        journal.RecordHkcuKeyIntent(RegistryView.Registry32, @"Software\Classes\" + entry.ProgId, persistNow: false);
                        journal.RecordHkcuKeyIntent(RegistryView.Registry32, @"Software\Classes\CLSID\" + entry.Clsid, persistNow: false);
                    }
                    if (entry.ComControls != null)
                    {
                        foreach (ComControlRegistrationEntry ctrl in entry.ComControls)
                        {
                            journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Classes\" + ctrl.ProgId, persistNow: false);
                            journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Classes\CLSID\" + ctrl.Clsid, persistNow: false);
                            if (Environment.Is64BitOperatingSystem)
                            {
                                journal.RecordHkcuKeyIntent(RegistryView.Registry32, @"Software\Classes\" + ctrl.ProgId, persistNow: false);
                                journal.RecordHkcuKeyIntent(RegistryView.Registry32, @"Software\Classes\CLSID\" + ctrl.Clsid, persistNow: false);
                            }
                        }
                    }
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, entry.OfficeSubKey, persistNow: false);
                }
                journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Microsoft\Windows\CurrentVersion\Uninstall\OKO", persistNow: false);
                journal.FlushJournal();

                // Apply registry mutations now that all rollback snapshots are durably persisted
                foreach (LegacyAddInKeySpec legacy in legacyToRemove)
                {
                    ComRegistrar.UnregisterLegacyAddIn(legacy);
                    report.Log($"[OK] Removed prior-generation {legacy.HostKey} COM registration to prevent duplicate Ribbons.");
                }
                if (removeLegacyUninstall)
                {
                    ComRegistrar.RemoveLegacyUninstallEntry();
                }

                foreach (AddInRegistrationEntry entry in selectedAddIns)
                {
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

                ComRegistrar.WriteUninstallEntry(manifest.Version, targetDir, selfDest);
                report.Log("[OK] Registered per-user Uninstall entry under HKCU.");

                bool customData = !string.IsNullOrWhiteSpace(dataDirOverride) || HasCustomDataDirEnv();
                string rawDataDir = string.IsNullOrWhiteSpace(dataDirOverride) ? DefaultDataDir : dataDirOverride;
                if (!LocalPathGuard.TryValidateLocalPath(rawDataDir, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string effectiveDataDir, out string dataErr))
                {
                    throw new InvalidOperationException("Invalid data directory: " + dataErr);
                }
                if (!customData)
                {
                    MigrateLegacyUserData(effectiveDataDir, report);
                }

                bool excelSelected = selectedHosts == null || selectedHosts.Count == 0 || selectedHosts.Contains("Excel");
                bool persistAudit = applyExcelAudit && excelSelected;
                if (applyTimeZone || persistAudit)
                {
                    SetupReport prefRep = SaveInstallPreferences(applyTimeZone, timeZoneId, timeZoneLabel, persistAudit, enableExcelAudit, effectiveDataDir);
                    foreach (string line in prefRep.Lines) report.Log(line);
                    if (!prefRep.Success)
                    {
                        throw new InvalidOperationException(string.Join("; ", prefRep.Errors));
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
            string rawTarget = string.IsNullOrWhiteSpace(installDir) ? DefaultInstallDir : installDir;
            if (!LocalPathGuard.TryValidateLocalPath(rawTarget, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string targetDir, out string targetErr))
            {
                report.Fail("Invalid uninstall directory: " + targetErr);
                return report;
            }
            targetDir = targetDir.TrimEnd('\\');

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
                    if (File.Exists(p) && !LocalPathGuard.HasReparsePointInChain(p, out _))
                    {
                        DeleteFileWithRetry(p);
                        report.Log($"[OK] Deleted {p}");
                    }
                }

                string copiedSetup = Path.Combine(targetDir, "OKOSetup.exe");
                if (File.Exists(copiedSetup) &&
                    !LocalPathGuard.HasReparsePointInChain(copiedSetup, out _) &&
                    !string.Equals(Path.GetFullPath(copiedSetup), selfPath, StringComparison.OrdinalIgnoreCase))
                {
                    File.Delete(copiedSetup);
                }

                if (Directory.Exists(targetDir) &&
                    !LocalPathGuard.HasReparsePointInChain(targetDir, out _) &&
                    !Directory.EnumerateFileSystemEntries(targetDir).Any())
                {
                    Directory.Delete(targetDir);
                    report.Log($"[OK] Removed empty install directory {targetDir}");
                }

                if (purgeSettings)
                {
                    if (!LocalPathGuard.TryValidateLocalPath(DefaultDataDir, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string dataDir, out string dataErr))
                    {
                        report.Fail("Refusing to purge unsafe data directory: " + dataErr);
                        return report;
                    }
                    foreach (string fileName in new[] { "settings.json", "table-presets.json", "table-clipboard.json" })
                    {
                        string filePath = Path.Combine(dataDir, fileName);
                        if (File.Exists(filePath) && !LocalPathGuard.HasReparsePointInChain(filePath, out _))
                        {
                            File.Delete(filePath);
                            report.Log($"[OK] Purged {filePath}");
                        }
                    }
                    foreach (string subDir in new[] { "Journals", "Temp", "TempGraphs", "Prompts" })
                    {
                        string subPath = Path.Combine(dataDir, subDir);
                        if (Directory.Exists(subPath) && !LocalPathGuard.HasReparsePointInChain(subPath, out _))
                        {
                            try
                            {
                                Directory.Delete(subPath, true);
                                report.Log($"[OK] Purged {subPath}");
                            }
                            catch { }
                        }
                    }
                    if (Directory.Exists(dataDir) && !LocalPathGuard.HasReparsePointInChain(dataDir, out _) && !Directory.EnumerateFileSystemEntries(dataDir).Any())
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

        private static bool SafeFileExists(string path)
        {
            return LocalPathGuard.TryValidateLocalPath(path, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string safePath, out _) &&
                   File.Exists(safePath);
        }

        public static SetupReport GetStatus(string installDir = null)
        {
            var report = new SetupReport();
            PackageManifest manifest = LoadEmbeddedManifest();
            string rawTarget = string.IsNullOrWhiteSpace(installDir) ? DefaultInstallDir : installDir;
            string targetDir = LocalPathGuard.TryValidateLocalPath(rawTarget, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string safeTarget, out _)
                ? safeTarget.TrimEnd('\\')
                : DefaultInstallDir;
            report.Log($"OKO Status (InstallDir: {targetDir})");
            foreach (AddInRegistrationEntry entry in manifest.AddIns)
            {
                bool reg = ComRegistrar.IsAddInRegistered(entry);
                bool dll = SafeFileExists(Path.Combine(targetDir, entry.DllFileName));
                report.Log($"  {entry.HostKey,-12} Registered={reg,-5} BinaryPresent={dll,-5} ProgId={entry.ProgId}");
            }

            bool customDataEnv = HasCustomDataDirEnv();
            string envProfile = Environment.GetEnvironmentVariable("OKO_PROFILE_PATH");
            if (string.IsNullOrWhiteSpace(envProfile)) envProfile = Environment.GetEnvironmentVariable("OKELY_OFFICE_PROFILE_PATH");

            string dataDir = DefaultDataDir;
            string settingsJson = Path.Combine(dataDir, "settings.json");
            Dictionary<string, object> settingsDict = TryReadSettingsDict(settingsJson);
            string configuredProfile = null;
            if (settingsDict != null && settingsDict.TryGetValue("ProfilePath", out object pp) && pp != null)
            {
                configuredProfile = pp.ToString().Trim();
            }

            string jsonProfile = Path.Combine(dataDir, "profile.json");
            string localIni = Path.Combine(dataDir, "OfficeProfile.ini");
            string roamingIni = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Okely", "OfficeFormaters", "OfficeProfile.ini");
            if (SafeFileExists(envProfile)) report.Log($"  BrandProfile Active (ENV):  {envProfile}");
            else if (SafeFileExists(configuredProfile)) report.Log($"  BrandProfile Active (CFG):  {configuredProfile}");
            else if (SafeFileExists(jsonProfile)) report.Log($"  BrandProfile Active (JSON): {jsonProfile}");
            else if (SafeFileExists(localIni)) report.Log($"  BrandProfile Active (INI):  {localIni}");
            else if (!customDataEnv && SafeFileExists(roamingIni)) report.Log($"  BrandProfile Active (INI):  {roamingIni}");
            else report.Log("  BrandProfile Neutral Default (no custom profile.json or OfficeProfile.ini installed)");

            LoadInstallPreferences(null, out string tzId, out string tzLabel, out bool excelAuditEnabled);
            string effLabel = string.IsNullOrWhiteSpace(tzLabel) ? ResolveAutoTimeZoneLabel(tzId) : tzLabel;
            report.Log(string.IsNullOrWhiteSpace(tzId)
                ? $"  TimeZone     Follow Windows system time zone (Automatic; Label: {effLabel})"
                : $"  TimeZone     {tzId} (Label: {effLabel})");

            report.Log(excelAuditEnabled
                ? "  ExcelAudit   Enabled (OKO XL audit & visualisation tab visible)"
                : "  ExcelAudit   Disabled (off by default; enable in OKOSetup or Excel > OKO > Tools > Advanced)");

            report.Success = true;
            return report;
        }

        /// <summary>
        /// Validates and imports a user-supplied profile.json (or OfficeProfile.ini) into %LOCALAPPDATA%\OKO\.
        /// Enforces local-only non-reparse path checks, 512 KB cap, full schema validation, and atomic write.
        /// Never overwrites an existing profile if validation fails.
        /// </summary>
        public static SetupReport ImportProfile(string sourcePath, string targetDataDir = null)
        {
            var report = new SetupReport();
            if (!LocalPathGuard.TryValidateLocalPath(sourcePath, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string safeSource, out string srcErr))
            {
                report.Fail("Invalid profile file path: " + srcErr);
                return report;
            }
            if (!File.Exists(safeSource))
            {
                report.Fail("Selected profile file does not exist.");
                return report;
            }

            string content;
            try
            {
                content = LocalPathGuard.ReadBoundedText(safeSource, LocalPathGuard.MaxProfileFileBytes, Encoding.UTF8);
            }
            catch (Exception ex)
            {
                report.Fail("Could not read profile file: " + ex.Message);
                return report;
            }

            string ext = Path.GetExtension(safeSource) ?? string.Empty;
            bool isIni = string.Equals(ext, ".ini", StringComparison.OrdinalIgnoreCase) ||
                (!content.TrimStart().StartsWith("{", StringComparison.Ordinal) && content.Contains("="));

            var errors = new List<string>();
            string detectedLabel = "Profile Colours";

            if (isIni)
            {
                ValidateProfileIni(content, out detectedLabel, errors);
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
                string rawDestDir = string.IsNullOrWhiteSpace(targetDataDir) ? DefaultDataDir : targetDataDir;
                if (!LocalPathGuard.TryValidateLocalPath(rawDestDir, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string destDir, out string destErr))
                {
                    report.Fail("Invalid destination data directory: " + destErr);
                    return report;
                }
                Directory.CreateDirectory(destDir);
                string destFileName = isIni ? "OfficeProfile.ini" : "profile.json";
                string altFileName = isIni ? "profile.json" : "OfficeProfile.ini";
                string destPath = Path.Combine(destDir, destFileName);
                string altPath = Path.Combine(destDir, altFileName);

                LocalPathGuard.WriteTextAtomic(destPath, content);
                if (File.Exists(altPath) && !LocalPathGuard.HasReparsePointInChain(altPath, out _))
                {
                    try { File.Delete(altPath); } catch { }
                }

                // Clear stale ProfilePath override in settings.json so the newly imported profile takes effect
                string settingsPath = Path.Combine(destDir, "settings.json");
                if (File.Exists(settingsPath))
                {
                    try
                    {
                        var serializer = new JavaScriptSerializer();
                        var dict = serializer.Deserialize<Dictionary<string, object>>(LocalPathGuard.ReadBoundedText(settingsPath, LocalPathGuard.MaxSettingsFileBytes));
                        if (dict != null)
                        {
                            var toRemove = dict.Keys.Where(k => string.Equals(k, "ProfilePath", StringComparison.OrdinalIgnoreCase)).ToList();
                            if (toRemove.Count > 0)
                            {
                                foreach (string k in toRemove) dict.Remove(k);
                                LocalPathGuard.WriteTextAtomic(settingsPath, serializer.Serialize(dict));
                            }
                        }
                    }
                    catch { }
                }

                report.Log($"[OK] Validated brand profile '{detectedLabel}'.");
                report.Log($"[OK] Saved to: {destPath}");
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
                string rawDestDir = string.IsNullOrWhiteSpace(targetDataDir) ? DefaultDataDir : targetDataDir;
                if (!LocalPathGuard.TryValidateLocalPath(rawDestDir, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string destDir, out string destErr))
                {
                    report.Fail("Invalid data directory: " + destErr);
                    return report;
                }
                string jsonPath = Path.Combine(destDir, "profile.json");
                string iniPath = Path.Combine(destDir, "OfficeProfile.ini");
                bool removedAny = false;
                if (File.Exists(jsonPath) && !LocalPathGuard.HasReparsePointInChain(jsonPath, out _))
                {
                    File.Delete(jsonPath);
                    report.Log($"[OK] Removed {jsonPath}");
                    removedAny = true;
                }
                if (File.Exists(iniPath) && !LocalPathGuard.HasReparsePointInChain(iniPath, out _))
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

        private static void ValidateProfileIni(string content, out string detectedLabel, List<string> errors)
        {
            detectedLabel = "Profile Colours";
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
                    else if (k.StartsWith("Colour.", StringComparison.OrdinalIgnoreCase) ||
                             k.StartsWith("Color.", StringComparison.OrdinalIgnoreCase) ||
                             string.Equals(k, "TableHeader", StringComparison.OrdinalIgnoreCase) ||
                             string.Equals(k, "TableHeaderText", StringComparison.OrdinalIgnoreCase) ||
                             string.Equals(k, "TableGrid", StringComparison.OrdinalIgnoreCase) ||
                             string.Equals(k, "ApprovalColour", StringComparison.OrdinalIgnoreCase) ||
                             string.Equals(k, "ApprovalColor", StringComparison.OrdinalIgnoreCase))
                    {
                        if (!string.IsNullOrEmpty(v) && !HexColorRegex.IsMatch(v))
                        {
                            errors.Add($"Invalid hex colour for '{k}': '{v}'. Expected #RRGGBB.");
                        }
                    }
                    else if (string.Equals(k, "DefaultCurrencySymbol", StringComparison.OrdinalIgnoreCase))
                    {
                        if (!string.IsNullOrEmpty(v) && !LocalPathGuard.IsSafeCurrencySymbol(v))
                        {
                            errors.Add("DefaultCurrencySymbol must be 1 to 5 safe characters (no quotes, semicolons, backslashes, brackets, or control characters).");
                        }
                    }
                    else if (string.Equals(k, "ApprovalBccPlaceholder", StringComparison.OrdinalIgnoreCase))
                    {
                        if (!string.IsNullOrEmpty(v) && !LocalPathGuard.IsSafeNonSendBccGuard(v))
                        {
                            errors.Add("ApprovalBccPlaceholder must be a non-email safety token (no '@', ';', ',', or control characters).");
                        }
                    }
                    else if (string.Equals(k, "MailFontSize", StringComparison.OrdinalIgnoreCase) ||
                             string.Equals(k, "PreferredBodyFontSizePt", StringComparison.OrdinalIgnoreCase))
                    {
                        if (!double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out double pt) ||
                            pt < 6.0 || pt > 72.0 || Math.Abs(pt - Math.Round(pt)) >= 1e-6)
                        {
                            errors.Add($"{k} must be a whole number between 6 and 72.");
                        }
                    }
                    else if (string.Equals(k, "BulletIndentCm", StringComparison.OrdinalIgnoreCase) ||
                             string.Equals(k, "MarginToBulletCm", StringComparison.OrdinalIgnoreCase) ||
                             string.Equals(k, "BulletToTextCm", StringComparison.OrdinalIgnoreCase))
                    {
                        if (!double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out double cm) ||
                            double.IsNaN(cm) || double.IsInfinity(cm) || cm < 0 || cm > 5.0)
                        {
                            errors.Add($"{k} must be between 0 and 5 cm.");
                        }
                    }
                }
            }
            if (!hasSchema1)
            {
                errors.Add("OfficeProfile.ini must include Schema=1.");
            }
        }

        private static void ValidateProfileJson(string json, out string label, List<string> errors)
        {
            label = "Profile Colours";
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
            if (!string.IsNullOrEmpty(curr) && !LocalPathGuard.IsSafeCurrencySymbol(curr))
            {
                errors.Add("defaultCurrencySymbol must be 1 to 5 safe characters (no quotes, semicolons, backslashes, brackets, or control characters).");
            }

            string bccGuard = ReadJsonString(raw, "approvalBccPlaceholder");
            if (!string.IsNullOrEmpty(bccGuard) && !LocalPathGuard.IsSafeNonSendBccGuard(bccGuard))
            {
                errors.Add("approvalBccPlaceholder must be a non-email safety token (no '@', ';', ',', or control characters).");
            }

            if (HasNonNullJsonKey(raw, "preferredBodyFontSizePt") || HasNonNullJsonKey(raw, "mailFontSize"))
            {
                double? bodyPt = ReadJsonDouble(raw, "preferredBodyFontSizePt") ?? ReadJsonDouble(raw, "mailFontSize");
                if (!bodyPt.HasValue || bodyPt.Value < 6.0 || bodyPt.Value > 72.0 || Math.Abs(bodyPt.Value - Math.Round(bodyPt.Value)) >= 1e-6)
                {
                    errors.Add("preferredBodyFontSizePt must be a whole number between 6 and 72.");
                }
            }

            ValidateHexDict(raw, "palette", new[] { "primary", "accent", "highlight", "accentDark", "darkAccent", "accentLight", "lightAccent", "bright", "brightAccent", "positive", "negative", "ink", "paper" }, errors);
            ValidateHexDict(raw, "modelColours", new[] { "modelMuted", "inputFill", "positiveFill", "importFill", "exportFill", "calcFill", "neutralFill", "negativeFill", "negativeInk", "modelNeutral", "modelLink", "modelInput", "referenceLink" }, errors);
            ValidateHexDict(raw, "modelColors", new[] { "modelMuted", "inputFill", "positiveFill", "importFill", "exportFill", "calcFill", "neutralFill", "negativeFill", "negativeInk", "modelNeutral", "modelLink", "modelInput", "referenceLink" }, errors);

            foreach (string key in new[]
            {
                "tableHeaderHex", "tableHeader", "tableHeaderTextHex", "tableHeaderText", "tableGridHex", "tableGrid",
                "approvalColourHex", "approvalColorHex", "approvalColour",
                "modelMutedHex", "modelMuted", "inputFillHex", "inputFill", "positiveFillHex", "positiveFill",
                "importFillHex", "importFill", "exportFillHex", "exportFill", "calcFillHex", "calcFill",
                "neutralFillHex", "neutralFill", "negativeFillHex", "negativeFill", "negativeInkHex", "negativeInk",
                "modelNeutralHex", "modelNeutral", "modelLinkHex", "modelLink", "modelInputHex", "modelInput",
                "referenceLinkHex", "referenceLink"
            })
            {
                string val = ReadJsonString(raw, key);
                if (!string.IsNullOrWhiteSpace(val) && !HexColorRegex.IsMatch(val))
                {
                    errors.Add($"Invalid hex colour for '{key}': '{val}'. Expected #RRGGBB.");
                }
            }

            if (HasNonNullJsonKey(raw, "bulletPreset"))
            {
                if (raw["bulletPreset"] is Dictionary<string, object> bpRaw)
                {
                    var bp = ToCaseInsensitiveDictionary(bpRaw);
                    double? m = ReadJsonDouble(bp, "marginToBulletCm");
                    double? g = ReadJsonDouble(bp, "bulletToTextCm");
                    if (!m.HasValue || !g.HasValue || m.Value < 0 || g.Value < 0 || m.Value > 5.0 || g.Value > 5.0)
                    {
                        errors.Add("bulletPreset requires marginToBulletCm and bulletToTextCm between 0 and 5 cm.");
                    }
                }
                else
                {
                    errors.Add("bulletPreset must be a JSON object ({ marginToBulletCm, bulletToTextCm }).");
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

        private static void ValidateHexDict(Dictionary<string, object> root, string dictKey, string[] keys, List<string> errors)
        {
            if (!HasNonNullJsonKey(root, dictKey)) return;
            if (!(root[dictKey] is Dictionary<string, object> childRaw))
            {
                errors.Add($"'{dictKey}' must be a JSON object.");
                return;
            }
            var child = ToCaseInsensitiveDictionary(childRaw);
            foreach (string k in keys)
            {
                string val = ReadJsonString(child, k);
                if (!string.IsNullOrWhiteSpace(val) && !HexColorRegex.IsMatch(val))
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
                return ComputeSha256Hex(sha, bytes);
            }
        }

        private static string ComputeSha256Hex(SHA256 sha, byte[] bytes)
        {
            byte[] hash = sha.ComputeHash(bytes);
            var sb = new StringBuilder(hash.Length * 2);
            foreach (byte b in hash) sb.Append(b.ToString("x2"));
            return sb.ToString();
        }
    }
}
