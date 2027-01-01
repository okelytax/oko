using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace OKO.Core
{
    /// <summary>
    /// Atomic per-user JSON storage for saved toolbar Table Presets (<c>table-presets.json</c>),
    /// per-host default table assignments, and cross-application Copy/Paste Table Format (<c>table-clipboard.json</c>).
    /// </summary>
    public sealed class TablePresetStore
    {
        public const int MaxImportFileBytes = 256 * 1024;
        private const int MaxClipboardFileBytes = 1024 * 1024;

        private readonly string _dataDirectory;
        private readonly string _libraryPath;
        private readonly string _clipboardPath;
        private readonly string _mutexName;
        private readonly object _cacheLock = new object();
        private TablePresetLibrary _cachedLibrary;
        private DateTime _cachedLibWriteUtc;
        private long _cachedLibLength = -1;
        private TableFormatPreset _cachedClipboard;
        private DateTime _cachedClipWriteUtc;
        private long _cachedClipLength = -1;

        public TablePresetStore(string dataDirectory = null)
        {
            _dataDirectory = string.IsNullOrWhiteSpace(dataDirectory)
                ? SettingsStore.GetDefaultDataDirectory()
                : dataDirectory;
            _libraryPath = Path.Combine(_dataDirectory, "table-presets.json");
            _clipboardPath = Path.Combine(_dataDirectory, "table-clipboard.json");
            _mutexName = BuildStoreMutexName("OKO_TablePresets_", _dataDirectory);
        }

        public string DataDirectory => _dataDirectory;
        public string LibraryFilePath => _libraryPath;
        public string ClipboardFilePath => _clipboardPath;

        public TablePresetLibrary LoadLibrary()
        {
            return LoadLibraryCore(throwOnTransientIoError: false, allowCache: true);
        }

        private TablePresetLibrary LoadLibraryCore(bool throwOnTransientIoError, bool allowCache = false)
        {
            if (!OKO.Shared.LocalPathGuard.TryValidateLocalPath(_libraryPath, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string safeLibPath, out _))
            {
                return new TablePresetLibrary();
            }

            if (allowCache)
            {
                try
                {
                    if (!File.Exists(safeLibPath))
                    {
                        lock (_cacheLock)
                        {
                            _cachedLibrary = null;
                            _cachedLibLength = -1;
                        }
                        return new TablePresetLibrary();
                    }
                    var fi = new FileInfo(safeLibPath);
                    lock (_cacheLock)
                    {
                        if (_cachedLibrary != null &&
                            fi.LastWriteTimeUtc == _cachedLibWriteUtc &&
                            fi.Length == _cachedLibLength)
                        {
                            return _cachedLibrary;
                        }
                    }
                }
                catch { }
            }

            int maxAttempts = throwOnTransientIoError ? 5 : 2;
            for (int attempt = 0; attempt < maxAttempts; attempt++)
            {
                try
                {
                    if (!File.Exists(safeLibPath))
                    {
                        return new TablePresetLibrary();
                    }
                    var info = new FileInfo(safeLibPath);
                    if (info.Length == 0 || info.Length > 4 * 1024 * 1024)
                    {
                        return new TablePresetLibrary();
                    }
                    DateTime mtime = info.LastWriteTimeUtc;
                    long len = info.Length;
                    string json = OKO.Shared.LocalPathGuard.ReadBoundedText(safeLibPath, 4 * 1024 * 1024, Encoding.UTF8);
                    var ser = new JavaScriptSerializer { MaxJsonLength = 4 * 1024 * 1024 };
                    var lib = ser.Deserialize<TablePresetLibrary>(json) ?? new TablePresetLibrary();
                    NormalizeLibrary(lib);
                    lock (_cacheLock)
                    {
                        _cachedLibrary = lib;
                        _cachedLibWriteUtc = mtime;
                        _cachedLibLength = len;
                    }
                    return lib;
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                {
                    if (attempt < maxAttempts - 1)
                    {
                        Thread.Sleep(throwOnTransientIoError ? 40 : 10);
                        continue;
                    }
                    if (throwOnTransientIoError)
                    {
                        throw new IOException("Could not read table preset library because it is locked by another process.", ex);
                    }
                    lock (_cacheLock)
                    {
                        if (_cachedLibrary != null) return _cachedLibrary;
                    }
                    return new TablePresetLibrary();
                }
                catch (Exception ex)
                {
                    OkoDiagnostics.LogException("TablePresetStore.LoadLibrary", ex);
                    return new TablePresetLibrary();
                }
            }
            return new TablePresetLibrary();
        }

        public void SaveLibrary(TablePresetLibrary library)
        {
            if (library == null) throw new ArgumentNullException(nameof(library));
            WithStoreLock(() => SaveLibraryUnlocked(library));
        }

        private void SaveLibraryUnlocked(TablePresetLibrary library)
        {
            NormalizeLibrary(library);
            var ser = new JavaScriptSerializer { MaxJsonLength = 4 * 1024 * 1024 };
            string json = ser.Serialize(library);
            WriteFileAtomic(_libraryPath, json);
            try
            {
                var info = new FileInfo(_libraryPath);
                lock (_cacheLock)
                {
                    _cachedLibrary = library;
                    _cachedLibWriteUtc = info.LastWriteTimeUtc;
                    _cachedLibLength = info.Length;
                }
            }
            catch
            {
                lock (_cacheLock) { _cachedLibrary = null; _cachedLibLength = -1; }
            }
        }

        public TableFormatPreset UpsertPreset(TableFormatPreset preset)
        {
            if (preset == null) throw new ArgumentNullException(nameof(preset));
            if (string.IsNullOrWhiteSpace(preset.Name))
            {
                throw new ArgumentException("Preset name cannot be empty.", nameof(preset));
            }

            TableFormatPreset saved = null;
            WithStoreLock(() =>
            {
                TablePresetLibrary lib = LoadLibraryCore(throwOnTransientIoError: true);
                TableFormatPreset copy = preset.Clone();
                copy.Name = copy.Name.Trim();
                if (string.IsNullOrWhiteSpace(copy.CapturedUtc))
                {
                    copy.CapturedUtc = DateTimeOffset.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ");
                }

                // Match by existing Id first, or case-insensitive Name
                int existingIdx = -1;
                if (!string.IsNullOrWhiteSpace(copy.Id))
                {
                    existingIdx = lib.Presets.FindIndex(p => string.Equals(p.Id, copy.Id, StringComparison.OrdinalIgnoreCase));
                }
                if (existingIdx < 0)
                {
                    existingIdx = lib.Presets.FindIndex(p => string.Equals(p.Name, copy.Name, StringComparison.OrdinalIgnoreCase));
                }

                if (existingIdx >= 0)
                {
                    copy.Id = lib.Presets[existingIdx].Id;
                    lib.Presets[existingIdx] = copy;
                }
                else
                {
                    if (string.IsNullOrWhiteSpace(copy.Id))
                    {
                        copy.Id = BuildPresetId(copy.Name);
                    }
                    lib.Presets.Add(copy);
                }

                SaveLibraryUnlocked(lib);
                saved = copy;
            });
            return saved;
        }

        public bool RenamePreset(string presetId, string newName, out string error)
        {
            error = null;
            if (string.IsNullOrWhiteSpace(presetId) || string.IsNullOrWhiteSpace(newName))
            {
                error = "Enter a non-empty preset name.";
                return false;
            }
            string clean = newName.Trim();
            bool renamed = false;
            string errLocal = null;
            WithStoreLock(() =>
            {
                TablePresetLibrary lib = LoadLibraryCore(throwOnTransientIoError: true);
                TableFormatPreset target = lib.FindById(presetId);
                if (target == null)
                {
                    errLocal = "The selected preset no longer exists.";
                    return;
                }
                if (lib.Presets.Exists(p => !string.Equals(p.Id, presetId, StringComparison.OrdinalIgnoreCase) &&
                                            string.Equals(p.Name, clean, StringComparison.OrdinalIgnoreCase)))
                {
                    errLocal = $"A preset named '{clean}' already exists.";
                    return;
                }
                target.Name = clean;
                SaveLibraryUnlocked(lib);
                renamed = true;
            });
            error = errLocal;
            return renamed;
        }

        public bool DeletePreset(string presetId)
        {
            if (string.IsNullOrWhiteSpace(presetId)) return false;
            bool deleted = false;
            WithStoreLock(() =>
            {
                TablePresetLibrary lib = LoadLibraryCore(throwOnTransientIoError: true);
                int removed = lib.Presets.RemoveAll(p => string.Equals(p.Id, presetId, StringComparison.OrdinalIgnoreCase));
                if (removed == 0) return;

                foreach (TableHostKind host in new[] { TableHostKind.Outlook, TableHostKind.Word, TableHostKind.PowerPoint })
                {
                    if (string.Equals(lib.GetDefaultId(host), presetId, StringComparison.OrdinalIgnoreCase))
                    {
                        lib.SetDefaultId(host, string.Empty);
                    }
                }
                SaveLibraryUnlocked(lib);
                deleted = true;
            });
            return deleted;
        }

        public TableFormatPreset GetDefaultPreset(TableHostKind host)
        {
            TablePresetLibrary lib = LoadLibrary();
            string id = lib.GetDefaultId(host);
            return string.IsNullOrWhiteSpace(id) ? null : lib.FindById(id);
        }

        public string GetDefaultPresetName(TableHostKind host)
        {
            TableFormatPreset p = GetDefaultPreset(host);
            return p != null ? p.Name : "Built-in OKO Default";
        }

        public void SetDefaultPreset(string presetId, bool setOutlook, bool setWord, bool setPowerPoint)
        {
            WithStoreLock(() =>
            {
                TablePresetLibrary lib = LoadLibraryCore(throwOnTransientIoError: true);
                string cleanId = string.IsNullOrWhiteSpace(presetId) ? string.Empty : presetId.Trim();
                if (cleanId.Length > 0 && lib.FindById(cleanId) == null)
                {
                    throw new InvalidOperationException("Selected preset was not found in the preset library.");
                }
                if (setOutlook) lib.SetDefaultId(TableHostKind.Outlook, cleanId);
                if (setWord) lib.SetDefaultId(TableHostKind.Word, cleanId);
                if (setPowerPoint) lib.SetDefaultId(TableHostKind.PowerPoint, cleanId);
                SaveLibraryUnlocked(lib);
            });
        }

        public void SaveClipboardPreset(TableFormatPreset preset)
        {
            if (preset == null) throw new ArgumentNullException(nameof(preset));
            var ser = new JavaScriptSerializer { MaxJsonLength = 4 * 1024 * 1024 };
            string json = ser.Serialize(preset);
            WriteFileAtomic(_clipboardPath, json);
            try
            {
                var info = new FileInfo(_clipboardPath);
                lock (_cacheLock)
                {
                    _cachedClipboard = preset;
                    _cachedClipWriteUtc = info.LastWriteTimeUtc;
                    _cachedClipLength = info.Length;
                }
            }
            catch
            {
                lock (_cacheLock) { _cachedClipboard = null; _cachedClipLength = -1; }
            }
        }

        public TableFormatPreset LoadClipboardPreset()
        {
            try
            {
                if (!OKO.Shared.LocalPathGuard.TryValidateLocalPath(_clipboardPath, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string safeClipPath, out _))
                {
                    return null;
                }
                if (!File.Exists(safeClipPath))
                {
                    lock (_cacheLock) { _cachedClipboard = null; _cachedClipLength = -1; }
                    return null;
                }
                var info = new FileInfo(safeClipPath);
                lock (_cacheLock)
                {
                    if (_cachedClipboard != null &&
                        info.LastWriteTimeUtc == _cachedClipWriteUtc &&
                        info.Length == _cachedClipLength)
                    {
                        return _cachedClipboard;
                    }
                }
                if (info.Length == 0 || info.Length > MaxClipboardFileBytes) return null;
                DateTime mtime = info.LastWriteTimeUtc;
                long len = info.Length;
                string json = OKO.Shared.LocalPathGuard.ReadBoundedText(safeClipPath, MaxClipboardFileBytes, Encoding.UTF8);
                var ser = new JavaScriptSerializer { MaxJsonLength = MaxClipboardFileBytes };
                var preset = ser.Deserialize<TableFormatPreset>(json);
                if (preset == null) return null;
                NormalizePreset(preset);
                lock (_cacheLock)
                {
                    _cachedClipboard = preset;
                    _cachedClipWriteUtc = mtime;
                    _cachedClipLength = len;
                }
                return preset;
            }
            catch (Exception ex)
            {
                OkoDiagnostics.LogException("TablePresetStore.LoadClipboardPreset", ex);
                return null;
            }
        }

        public void ExportPresetToFile(TableFormatPreset preset, string destinationPath)
        {
            if (preset == null) throw new ArgumentNullException(nameof(preset));
            if (!OKO.Shared.LocalPathGuard.TryValidateLocalPath(destinationPath, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string safeDest, out string pathErr))
            {
                throw new InvalidOperationException("Invalid export path: " + pathErr);
            }
            var ser = new JavaScriptSerializer { MaxJsonLength = 4 * 1024 * 1024 };
            string json = ser.Serialize(preset);
            OKO.Shared.LocalPathGuard.WriteTextAtomic(safeDest, json);
        }

        public bool ImportPresetFromFile(string sourcePath, out TableFormatPreset imported, out string error)
        {
            imported = null;
            error = null;
            if (!OKO.Shared.LocalPathGuard.TryValidateLocalPath(sourcePath, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string safeSource, out string pathErr))
            {
                error = pathErr;
                return false;
            }
            if (!File.Exists(safeSource))
            {
                error = "The selected preset file could not be found.";
                return false;
            }
            try
            {
                byte[] bytes = OKO.Shared.LocalPathGuard.ReadBoundedBytes(safeSource, MaxImportFileBytes);
                if (bytes.Length == 0)
                {
                    error = $"Preset JSON must be non-empty and under {MaxImportFileBytes / 1024} KB.";
                    return false;
                }
                for (int i = 0; i < bytes.Length; i++)
                {
                    if (bytes[i] == 0)
                    {
                        error = "The selected file does not appear to be valid UTF-8 JSON.";
                        return false;
                    }
                }
                string json = Encoding.UTF8.GetString(bytes);
                var ser = new JavaScriptSerializer { MaxJsonLength = 4 * 1024 * 1024 };
                TableFormatPreset parsed = ser.Deserialize<TableFormatPreset>(json);
                if (parsed == null || string.IsNullOrWhiteSpace(parsed.Name))
                {
                    error = "Preset JSON is missing a valid preset Name.";
                    return false;
                }
                NormalizePreset(parsed);
                if (string.IsNullOrWhiteSpace(parsed.Name))
                {
                    error = "Preset JSON Name contains no valid characters.";
                    return false;
                }
                // Never allow an untrusted imported JSON's forged Id to silently overwrite an unrelated existing preset
                parsed.Id = BuildPresetId(parsed.Name);
                imported = UpsertPreset(parsed);
                return true;
            }
            catch (Exception ex)
            {
                error = "Could not import table preset JSON: " + ex.Message;
                return false;
            }
        }

        private static string BuildPresetId(string name)
        {
            var sb = new StringBuilder();
            foreach (char c in (name ?? string.Empty).ToLowerInvariant())
            {
                if ((c >= 'a' && c <= 'z') || (c >= '0' && c <= '9')) sb.Append(c);
                else if (sb.Length > 0 && sb[sb.Length - 1] != '-') sb.Append('-');
                if (sb.Length >= 24) break;
            }
            string slug = sb.ToString().Trim('-');
            if (slug.Length == 0) slug = "preset";
            return slug + "-" + Guid.NewGuid().ToString("N").Substring(0, 6);
        }

        private static void NormalizeLibrary(TablePresetLibrary lib)
        {
            if (lib.Presets == null) lib.Presets = new List<TableFormatPreset>();
            lib.Presets.RemoveAll(p => p == null || string.IsNullOrWhiteSpace(p.Name));
            foreach (TableFormatPreset p in lib.Presets)
            {
                NormalizePreset(p);
                if (string.IsNullOrWhiteSpace(p.Id)) p.Id = BuildPresetId(p.Name);
            }
            // Clear dangling host defaults
            foreach (TableHostKind host in new[] { TableHostKind.Outlook, TableHostKind.Word, TableHostKind.PowerPoint })
            {
                string defId = lib.GetDefaultId(host);
                if (!string.IsNullOrWhiteSpace(defId) && lib.FindById(defId) == null)
                {
                    lib.SetDefaultId(host, string.Empty);
                }
            }
        }

        private static void NormalizePreset(TableFormatPreset p)
        {
            p.Name = SanitizeXmlSafeText(p.Name, 80);
            p.Id = SanitizePresetId(p.Id);
            p.SourceHost = SanitizeXmlSafeText(p.SourceHost, 32);
            p.TotalRowDetectionReason = SanitizeXmlSafeText(p.TotalRowDetectionReason, 160);
            p.FirstColumnDetectionReason = SanitizeXmlSafeText(p.FirstColumnDetectionReason, 160);
            if (p.Borders == null) p.Borders = new TableBordersSpec();
            p.Borders.Top = NormalizeBorder(p.Borders.Top);
            p.Borders.Bottom = NormalizeBorder(p.Borders.Bottom);
            p.Borders.Left = NormalizeBorder(p.Borders.Left);
            p.Borders.Right = NormalizeBorder(p.Borders.Right);
            p.Borders.InsideH = NormalizeBorder(p.Borders.InsideH);
            p.Borders.InsideV = NormalizeBorder(p.Borders.InsideV);
            if (p.Padding != null)
            {
                p.Padding.TopCm = ClampFiniteDouble(p.Padding.TopCm, 0.0, 10.0, 0.0);
                p.Padding.BottomCm = ClampFiniteDouble(p.Padding.BottomCm, 0.0, 10.0, 0.0);
                p.Padding.LeftCm = ClampFiniteDouble(p.Padding.LeftCm, 0.0, 10.0, 0.0);
                p.Padding.RightCm = ClampFiniteDouble(p.Padding.RightCm, 0.0, 10.0, 0.0);
            }
            p.HeaderRow = NormalizeZone(p.HeaderRow ?? new TableZoneSpec());
            p.BodyOddRow = NormalizeZone(p.BodyOddRow ?? new TableZoneSpec());
            if (p.BodyEvenRow != null) p.BodyEvenRow = NormalizeZone(p.BodyEvenRow);
            if (p.TotalRow != null) p.TotalRow = NormalizeZone(p.TotalRow);
            if (p.FirstColumn != null) p.FirstColumn = NormalizeZone(p.FirstColumn);
            if (p.Options == null) p.Options = new TableApplyOptions();
        }

        private static BorderRuleSpec NormalizeBorder(BorderRuleSpec edge)
        {
            if (edge == null) return new BorderRuleSpec();
            edge.ColorHex = NormalizeOptionalHex(edge.ColorHex);
            edge.WidthPt = ClampFiniteFloat(edge.WidthPt, 0f, 12f, 0.5f);
            return edge;
        }

        private static TableZoneSpec NormalizeZone(TableZoneSpec z)
        {
            z.FillHex = NormalizeOptionalHex(z.FillHex);
            z.TextColorHex = NormalizeOptionalHex(z.TextColorHex);
            z.FontName = SanitizeXmlSafeText(z.FontName, 64);
            if (z.FontSizePt.HasValue)
            {
                float v = z.FontSizePt.Value;
                z.FontSizePt = (float.IsNaN(v) || float.IsInfinity(v) || v < 4f || v > 144f) ? (float?)null : v;
            }
            if (z.SpaceBeforePt.HasValue) z.SpaceBeforePt = ClampFiniteFloat(z.SpaceBeforePt.Value, 0f, 144f, 0f);
            if (z.SpaceAfterPt.HasValue) z.SpaceAfterPt = ClampFiniteFloat(z.SpaceAfterPt.Value, 0f, 144f, 0f);
            if (z.TopBorder != null) z.TopBorder = NormalizeBorder(z.TopBorder);
            if (z.BottomBorder != null) z.BottomBorder = NormalizeBorder(z.BottomBorder);
            if (z.LeftBorder != null) z.LeftBorder = NormalizeBorder(z.LeftBorder);
            if (z.RightBorder != null) z.RightBorder = NormalizeBorder(z.RightBorder);
            return z;
        }

        private static string NormalizeOptionalHex(string hex)
        {
            if (string.IsNullOrWhiteSpace(hex)) return string.Empty;
            string clean = SanitizeXmlSafeText(hex, 16);
            return ColorPalette.TryParseHex(clean, out System.Drawing.Color col) ? ColorPalette.ToHex(col) : string.Empty;
        }

        private static float ClampFiniteFloat(float value, float min, float max, float fallback)
        {
            if (float.IsNaN(value) || float.IsInfinity(value)) return fallback;
            if (value < min) return min;
            if (value > max) return max;
            return value;
        }

        private static double ClampFiniteDouble(double value, double min, double max, double fallback)
        {
            if (double.IsNaN(value) || double.IsInfinity(value)) return fallback;
            if (value < min) return min;
            if (value > max) return max;
            return value;
        }

        private static string SanitizePresetId(string id)
        {
            if (string.IsNullOrWhiteSpace(id)) return string.Empty;
            var sb = new StringBuilder();
            foreach (char c in id)
            {
                if ((c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '-' || c == '_')
                {
                    sb.Append(c);
                    if (sb.Length >= 48) break;
                }
            }
            return sb.ToString();
        }

        public static string SanitizeXmlSafeText(string value, int maxLength)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            var sb = new StringBuilder(Math.Min(value.Length, maxLength));
            for (int i = 0; i < value.Length && sb.Length < maxLength; i++)
            {
                char ch = value[i];
                // Strip XML 1.0 illegal control chars, non-characters, and lone surrogates
                if (ch == '\uFFFE' || ch == '\uFFFF') continue;
                if (ch < 0x20 && ch != '\t' && ch != '\n' && ch != '\r') continue;
                if (char.IsHighSurrogate(ch))
                {
                    if (i + 1 < value.Length && char.IsLowSurrogate(value[i + 1]) && sb.Length + 2 <= maxLength)
                    {
                        sb.Append(ch);
                        sb.Append(value[i + 1]);
                        i++;
                    }
                    continue;
                }
                if (char.IsLowSurrogate(ch)) continue;
                sb.Append(ch);
            }
            return sb.ToString().Trim();
        }

        private void WithStoreLock(Action action)
        {
            using (var mutex = new Mutex(false, _mutexName))
            {
                bool acquired = false;
                try
                {
                    try
                    {
                        acquired = mutex.WaitOne(TimeSpan.FromSeconds(5));
                    }
                    catch (AbandonedMutexException)
                    {
                        acquired = true;
                    }
                    if (!acquired)
                    {
                        throw new TimeoutException("Timed out waiting for concurrent access to the OKO table preset store.");
                    }
                    action();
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

        internal static string BuildStoreMutexName(string prefix, string directory)
        {
            string normalized;
            try { normalized = Path.GetFullPath(directory ?? string.Empty).TrimEnd('\\').ToUpperInvariant(); }
            catch { normalized = (directory ?? string.Empty).ToUpperInvariant(); }
            using (var sha = SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(Encoding.UTF8.GetBytes(normalized));
                var sb = new StringBuilder(16);
                for (int i = 0; i < 8; i++) sb.Append(hash[i].ToString("x2"));
                return @"Local\" + prefix + sb;
            }
        }

        private static void WriteFileAtomic(string path, string content)
        {
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }
            string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                File.WriteAllText(temp, content, new UTF8Encoding(false));
                if (File.Exists(path))
                {
                    File.Replace(temp, path, null, ignoreMetadataErrors: true);
                }
                else
                {
                    File.Move(temp, path);
                }
            }
            finally
            {
                try { if (File.Exists(temp)) File.Delete(temp); } catch { }
            }
        }
    }
}
