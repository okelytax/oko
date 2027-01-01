using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace OKO.Shared
{
    /// <summary>
    /// Zero-dependency local path, bounded file I/O, and input-validation helpers shared by
    /// OKO.Core and OKO.Setup (linked directly into OKO.Setup to keep OKOSetup.exe single-file
    /// with zero behavioral drift).
    /// </summary>
    public static class LocalPathGuard
    {
        public const int MaxProfileFileBytes = 512 * 1024;
        public const int MaxSettingsFileBytes = 256 * 1024;
        public const int MaxTimeZoneLabelLength = 24;
        public const int MaxProfileBytes = MaxProfileFileBytes;
        public const int MaxSmallConfigBytes = MaxSettingsFileBytes;

        private static readonly HashSet<string> ReservedDosDeviceNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "CON", "PRN", "AUX", "NUL",
            "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
            "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"
        };

        public static bool TryValidateLocalPath(
            string rawPath,
            bool rejectDriveRoot,
            bool checkAncestorsForReparsePoints,
            out string normalizedFullPath,
            out string error)
        {
            normalizedFullPath = null;
            error = null;
            if (string.IsNullOrWhiteSpace(rawPath))
            {
                error = "Path is empty.";
                return false;
            }

            string trimmed = rawPath.Trim();
            if (trimmed.Length >= 2 &&
                ((trimmed[0] == '"' && trimmed[trimmed.Length - 1] == '"') ||
                 (trimmed[0] == '\'' && trimmed[trimmed.Length - 1] == '\'')))
            {
                trimmed = trimmed.Substring(1, trimmed.Length - 2).Trim();
            }
            if (trimmed.Length == 0)
            {
                error = "Path is empty.";
                return false;
            }

            for (int i = 0; i < trimmed.Length; i++)
            {
                char ch = trimmed[i];
                if (ch < 0x20 || ch == 0x7F)
                {
                    error = "Path contains control characters.";
                    return false;
                }
            }

            // Normalize forward slashes BEFORE checking UNC/device prefixes so mixed-slash
            // paths such as \/server\share or /\server\share cannot bypass UNC rejection.
            string slashNorm = trimmed.Replace('/', '\\');
            if (slashNorm.StartsWith(@"\\", StringComparison.Ordinal) ||
                slashNorm.StartsWith(@"\??\", StringComparison.Ordinal) ||
                slashNorm.StartsWith(@"\\?\", StringComparison.Ordinal) ||
                slashNorm.StartsWith(@"\\.\", StringComparison.Ordinal))
            {
                error = "Network (UNC) and Windows device paths are not permitted.";
                return false;
            }

            if (slashNorm.Length < 3 ||
                !char.IsLetter(slashNorm[0]) ||
                slashNorm[1] != ':' ||
                slashNorm[2] != '\\')
            {
                error = "Path must be a local drive-letter path (e.g. C:\\Folder\\File).";
                return false;
            }

            // Reject Alternate Data Streams or extra colons after drive prefix
            if (slashNorm.IndexOf(':', 2) >= 0)
            {
                error = "Path contains an unexpected colon or Alternate Data Stream syntax.";
                return false;
            }

            // Reject DOS reserved device names in any path segment (with or without extension)
            string[] segments = slashNorm.Substring(3).Split(new[] { '\\' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (string seg in segments)
            {
                string trimmedSeg = seg.TrimEnd(' ', '.');
                if (trimmedSeg.Length == 0) continue;
                int dot = trimmedSeg.IndexOf('.');
                string baseName = dot >= 0 ? trimmedSeg.Substring(0, dot) : trimmedSeg;
                if (ReservedDosDeviceNames.Contains(baseName))
                {
                    error = "Windows reserved device names are not permitted in paths.";
                    return false;
                }
            }

            string full;
            try
            {
                full = Path.GetFullPath(slashNorm);
            }
            catch (Exception ex)
            {
                error = "Invalid local path: " + ex.Message;
                return false;
            }

            if (full.StartsWith(@"\\", StringComparison.Ordinal) || full.IndexOf(':', 2) >= 0)
            {
                error = "Resolved path is not a safe local path.";
                return false;
            }

            if (rejectDriveRoot && full.TrimEnd('\\').Length <= 2)
            {
                error = "Drive root directory cannot be used as target directory.";
                return false;
            }

            if (checkAncestorsForReparsePoints && HasReparsePointInChain(full, out string badSegment))
            {
                error = "Refusing to access symlink or junction: " + badSegment;
                return false;
            }

            normalizedFullPath = full;
            return true;
        }

        /// <summary>
        /// Convenience overload used by host adapters: rejects drive roots, walks every ancestor for
        /// reparse points, and optionally requires the target file to already exist.
        /// </summary>
        public static bool TryValidateLocalPath(
            string rawPath,
            out string normalizedFullPath,
            out string error,
            bool requireExistingFile = false)
        {
            if (!TryValidateLocalPath(rawPath, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out normalizedFullPath, out error))
            {
                return false;
            }
            if (requireExistingFile && !File.Exists(normalizedFullPath))
            {
                error = "File not found: " + normalizedFullPath;
                normalizedFullPath = null;
                return false;
            }
            return true;
        }

        public static bool HasReparsePointInChain(string fullPath, out string reparseSegment)
        {
            reparseSegment = null;
            if (string.IsNullOrWhiteSpace(fullPath)) return false;

            string root = Path.GetPathRoot(fullPath);
            if (string.IsNullOrEmpty(root) || fullPath.Length <= root.Length) return false;

            string relative = fullPath.Substring(root.Length).TrimEnd('\\');
            if (relative.Length == 0) return false;

            string current = root.TrimEnd('\\');
            string[] parts = relative.Split(new[] { '\\' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (string part in parts)
            {
                current = current + "\\" + part;
                try
                {
                    FileAttributes attrs = File.GetAttributes(current);
                    if ((attrs & FileAttributes.ReparsePoint) != 0)
                    {
                        reparseSegment = current;
                        return true;
                    }
                }
                catch (FileNotFoundException)
                {
                    // Non-existent suffix; earlier existing ancestors have all been checked.
                    return false;
                }
                catch (DirectoryNotFoundException)
                {
                    return false;
                }
                catch
                {
                    // Fail closed on unreadable attributes for an existing path segment.
                    reparseSegment = current;
                    return true;
                }
            }
            return false;
        }

        public static byte[] ReadBoundedBytes(string safePath, int maxBytes)
        {
            if (!TryValidateLocalPath(safePath, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string full, out string err))
            {
                throw new InvalidOperationException(err);
            }

            using (var fs = new FileStream(full, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                if (fs.Length > maxBytes)
                {
                    throw new InvalidOperationException($"File exceeds maximum allowed size ({maxBytes:N0} bytes).");
                }
                using (var ms = new MemoryStream((int)Math.Min(fs.Length, maxBytes)))
                {
                    var buf = new byte[16384];
                    int total = 0;
                    int read;
                    while ((read = fs.Read(buf, 0, buf.Length)) > 0)
                    {
                        total += read;
                        if (total > maxBytes)
                        {
                            throw new InvalidOperationException($"File exceeds maximum allowed size ({maxBytes:N0} bytes).");
                        }
                        ms.Write(buf, 0, read);
                    }
                    return ms.ToArray();
                }
            }
        }

        public static string ReadBoundedText(string safePath, int maxBytes, Encoding encoding = null)
        {
            byte[] bytes = ReadBoundedBytes(safePath, maxBytes);
            Encoding enc = encoding ?? new UTF8Encoding(false, throwOnInvalidBytes: false);
            string text = enc.GetString(bytes);
            if (text.Length > 0 && text[0] == '\uFEFF') text = text.Substring(1);
            return text;
        }

        public static void WriteBytesAtomic(string safePath, byte[] bytes)
        {
            if (!TryValidateLocalPath(safePath, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string full, out string err))
            {
                throw new InvalidOperationException(err);
            }

            string dir = Path.GetDirectoryName(full);
            if (string.IsNullOrEmpty(dir))
            {
                throw new InvalidOperationException("Target directory is missing.");
            }
            Directory.CreateDirectory(dir);
            if (HasReparsePointInChain(full, out string badSeg))
            {
                throw new InvalidOperationException("Refusing to write through symlink or junction: " + badSeg);
            }

            string tmp = Path.Combine(dir, Path.GetFileName(full) + "." + Guid.NewGuid().ToString("N").Substring(0, 8) + ".tmp");
            try
            {
                using (var fs = new FileStream(tmp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    fs.Write(bytes, 0, bytes.Length);
                    fs.Flush(true);
                }

                if (HasReparsePointInChain(full, out badSeg))
                {
                    throw new InvalidOperationException("Refusing to replace symlink or junction: " + badSeg);
                }

                if (File.Exists(full))
                {
                    File.Replace(tmp, full, null, ignoreMetadataErrors: true);
                }
                else
                {
                    File.Move(tmp, full);
                }
            }
            finally
            {
                try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
            }
        }

        public static void WriteTextAtomic(string safePath, string content)
        {
            WriteBytesAtomic(safePath, new UTF8Encoding(false).GetBytes(content ?? string.Empty));
        }

        public static byte[] ReadAllBytesBounded(string safePath, int maxBytes) => ReadBoundedBytes(safePath, maxBytes);
        public static string ReadAllTextBounded(string safePath, int maxBytes) => ReadBoundedText(safePath, maxBytes);
        public static void WriteAllBytesAtomic(string safePath, byte[] bytes) => WriteBytesAtomic(safePath, bytes);
        public static void WriteAllTextAtomic(string safePath, string content) => WriteTextAtomic(safePath, content);

        public static string NormalizeTimeZoneLabel(string rawLabel)
        {
            if (string.IsNullOrWhiteSpace(rawLabel)) return string.Empty;
            var sb = new StringBuilder(Math.Min(rawLabel.Length, MaxTimeZoneLabelLength));
            foreach (char ch in rawLabel.Trim())
            {
                if (ch < 0x20 || ch == 0x7F) continue;
                sb.Append(ch);
                if (sb.Length >= MaxTimeZoneLabelLength) break;
            }
            return sb.ToString().Trim();
        }

        public static bool IsSafeCurrencySymbol(string value)
        {
            if (string.IsNullOrEmpty(value) || value.Length > 5) return false;
            foreach (char ch in value)
            {
                if (char.IsControl(ch) || ch == '"' || ch == ';' || ch == '\\' || ch == '[' || ch == ']') return false;
            }
            return true;
        }

        public static bool IsSafeNonSendBccGuard(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) return false;
            string t = value.Trim();
            if (t.Length == 0 || t.Length > 128) return false;
            foreach (char ch in t)
            {
                if (char.IsControl(ch) || ch == '@' || ch == ';' || ch == ',') return false;
            }
            return true;
        }

        public static bool ContainsForbiddenUserPathBytes(byte[] bytes)
        {
            if (bytes == null || bytes.Length < 9) return false;
            // Zero-allocation case-insensitive scan for ASCII ":\users\" and UTF-16LE ":\users\"
            // (matches any drive letter A-Z followed by :\Users\ or :/Users/)
            const string asciiNeedle = @":\users\";
            int len = bytes.Length;

            // 1. ASCII / Latin-1 scan
            for (int i = 1; i <= len - asciiNeedle.Length; i++)
            {
                byte prev = bytes[i - 1];
                if (!((prev >= (byte)'A' && prev <= (byte)'Z') || (prev >= (byte)'a' && prev <= (byte)'z'))) continue;
                if (bytes[i] != (byte)':') continue;
                if (bytes[i + 1] != (byte)'\\' && bytes[i + 1] != (byte)'/') continue;
                if ((bytes[i + 2] | 0x20) == (byte)'u' &&
                    (bytes[i + 3] | 0x20) == (byte)'s' &&
                    (bytes[i + 4] | 0x20) == (byte)'e' &&
                    (bytes[i + 5] | 0x20) == (byte)'r' &&
                    (bytes[i + 6] | 0x20) == (byte)'s' &&
                    (bytes[i + 7] == (byte)'\\' || bytes[i + 7] == (byte)'/'))
                {
                    return true;
                }
            }

            // 2. UTF-16LE scan (covers both even and odd alignments)
            for (int i = 2; i <= len - 16; i++)
            {
                if (bytes[i] != (byte)':' || bytes[i + 1] != 0) continue;
                byte prev = bytes[i - 2];
                if (bytes[i - 1] != 0) continue;
                if (!((prev >= (byte)'A' && prev <= (byte)'Z') || (prev >= (byte)'a' && prev <= (byte)'z'))) continue;
                if ((bytes[i + 2] != (byte)'\\' && bytes[i + 2] != (byte)'/') || bytes[i + 3] != 0) continue;
                if ((bytes[i + 4] | 0x20) == (byte)'u' && bytes[i + 5] == 0 &&
                    (bytes[i + 6] | 0x20) == (byte)'s' && bytes[i + 7] == 0 &&
                    (bytes[i + 8] | 0x20) == (byte)'e' && bytes[i + 9] == 0 &&
                    (bytes[i + 10] | 0x20) == (byte)'r' && bytes[i + 11] == 0 &&
                    (bytes[i + 12] | 0x20) == (byte)'s' && bytes[i + 13] == 0 &&
                    (bytes[i + 14] == (byte)'\\' || bytes[i + 14] == (byte)'/') && bytes[i + 15] == 0)
                {
                    return true;
                }
            }

            return false;
        }
    }
}
