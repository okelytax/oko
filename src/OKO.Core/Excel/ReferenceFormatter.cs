using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OKO.Core.Excel
{
    /// <summary>
    /// Formats Excel sheet-and-cell relative A1 references (single or multi-area / multi-sheet) and formula references.
    /// Supports optional single-quoting of sheet names for copied text references while always keeping
    /// Excel-valid single quoting for formula references and workbook range URLs.
    /// </summary>
    public static class ReferenceFormatter
    {
        public static string QuoteSheetName(string sheetName)
        {
            if (string.IsNullOrEmpty(sheetName))
            {
                throw new ArgumentException("Sheet name cannot be empty.", nameof(sheetName));
            }
            string escaped = sheetName.Replace("'", "''");
            return $"'{escaped}'";
        }

        public static string FormatSheetName(string sheetName, bool quoteSheetName = true)
        {
            if (string.IsNullOrEmpty(sheetName))
            {
                throw new ArgumentException("Sheet name cannot be empty.", nameof(sheetName));
            }
            if (!quoteSheetName && StartsWithFormulaTrigger(sheetName))
            {
                return QuoteSheetName(sheetName);
            }
            return quoteSheetName ? QuoteSheetName(sheetName) : sheetName;
        }

        private static bool StartsWithFormulaTrigger(string value)
        {
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                if (char.IsWhiteSpace(c)) continue;
                return c == '=' || c == '+' || c == '-' || c == '@' || c == '|';
            }
            return false;
        }

        public static string ToRelativeAddress(string address)
        {
            if (string.IsNullOrWhiteSpace(address))
            {
                throw new ArgumentException("Address cannot be empty.", nameof(address));
            }
            return address.Replace("$", string.Empty).Trim();
        }

        public static string FormatSingleAreaReference(string sheetName, string areaAddress, bool asFormula = false, bool quoteSheetName = true)
        {
            if (string.IsNullOrWhiteSpace(areaAddress))
            {
                throw new ArgumentException("A single contiguous range address is required.", nameof(areaAddress));
            }
            if (areaAddress.Contains(","))
            {
                throw new ArgumentException("Multi-area selections are not supported for single-area reference copying.", nameof(areaAddress));
            }
            // Excel formulas must always quote sheet names so spaces/apostrophes remain valid syntax.
            string formattedSheet = FormatSheetName(sheetName, quoteSheetName: asFormula || quoteSheetName);
            string refStr = $"{formattedSheet}!{ToRelativeAddress(areaAddress)}";
            return asFormula ? "=" + refStr : refStr;
        }

        public static string FormatMultiAreaReference(string sheetName, IEnumerable<string> areaAddresses, bool quoteSheetName = true)
        {
            return FormatMultiAreaReference(new[] { sheetName }, areaAddresses, quoteSheetName);
        }

        /// <summary>
        /// Formats one or more worksheets and one or more (potentially non-contiguous) areas,
        /// repeating the sheet name on every area (e.g. <c>'Sheet1'!A1:B3, 'Sheet1'!D5</c> or <c>Sheet1!A1:B3, Sheet1!D5</c>).
        /// </summary>
        public static string FormatMultiAreaReference(IEnumerable<string> sheetNames, IEnumerable<string> areaAddresses, bool quoteSheetName = true)
        {
            if (sheetNames == null) throw new ArgumentNullException(nameof(sheetNames));
            if (areaAddresses == null) throw new ArgumentNullException(nameof(areaAddresses));

            var sheets = sheetNames
                .Where(s => !string.IsNullOrEmpty(s))
                .ToList();
            if (sheets.Count == 0)
            {
                throw new ArgumentException("At least one sheet name is required.", nameof(sheetNames));
            }

            var areas = new List<string>();
            foreach (string raw in areaAddresses)
            {
                if (string.IsNullOrWhiteSpace(raw)) continue;
                foreach (string part in raw.Split(','))
                {
                    if (!string.IsNullOrWhiteSpace(part))
                    {
                        areas.Add(ToRelativeAddress(part));
                    }
                }
            }
            if (areas.Count == 0)
            {
                throw new ArgumentException("At least one area address is required.", nameof(areaAddresses));
            }

            var entries = new List<string>(sheets.Count * areas.Count);
            foreach (string sheet in sheets)
            {
                string formattedSheet = FormatSheetName(sheet, quoteSheetName);
                foreach (string area in areas)
                {
                    entries.Add($"{formattedSheet}!{area}");
                }
            }
            return string.Join(", ", entries);
        }

        public static string FormatSheetCellReference(string sheetName, IEnumerable<string> areaAddresses, bool asFormula = false)
        {
            if (areaAddresses == null)
            {
                throw new ArgumentNullException(nameof(areaAddresses));
            }
            var parts = areaAddresses
                .Where(a => !string.IsNullOrWhiteSpace(a))
                .ToList();

            if (parts.Count == 0)
            {
                throw new ArgumentException("At least one area address is required.", nameof(areaAddresses));
            }
            if (parts.Count > 1)
            {
                throw new ArgumentException("Multi-area selections are not supported for reference copying.", nameof(areaAddresses));
            }

            return FormatSingleAreaReference(sheetName, parts[0], asFormula);
        }

        /// <summary>
        /// Builds a clickable workbook range URL (<c>file:///...</c> for local/UNC paths or <c>https://...</c>
        /// fallback for web paths) with an unbroken <c>#'Sheet'!A1:B2</c> subaddress fragment.
        /// </summary>
        public static string BuildWorkbookRangeUrl(string workbookFullName, string sheetName, string areaAddress)
        {
            if (string.IsNullOrWhiteSpace(workbookFullName))
            {
                throw new ArgumentException("Workbook path cannot be empty.", nameof(workbookFullName));
            }

            string sheetAndCellRef = FormatSingleAreaReference(sheetName, areaAddress, asFormula: false);
            string escapedFragment = EscapeSubAddressFragment(sheetAndCellRef);
            string trimmed = workbookFullName.Trim();

            string baseUri;
            if (trimmed.StartsWith("https://", StringComparison.OrdinalIgnoreCase) ||
                trimmed.StartsWith("http://", StringComparison.OrdinalIgnoreCase))
            {
                // Preserve '#' inside SharePoint folder/file names (e.g. "Deal #1/Model.xlsx");
                // only strip an existing fragment if '#' appears after a query '?' or a workbook extension.
                string withoutFrag = trimmed;
                int qIdx = trimmed.IndexOf('?');
                int hashIdx = qIdx >= 0 ? trimmed.IndexOf('#', qIdx) : FindTrailingFragmentHash(trimmed);
                if (hashIdx >= 0)
                {
                    withoutFrag = trimmed.Substring(0, hashIdx);
                }
                baseUri = withoutFrag.Replace(" ", "%20").Replace("#", "%23");
            }
            else
            {
                baseUri = new Uri(trimmed).AbsoluteUri;
            }

            return baseUri + "#" + escapedFragment;
        }

        private static int FindTrailingFragmentHash(string url)
        {
            string[] exts = { ".xlsx#", ".xlsm#", ".xlsb#", ".xls#" };
            foreach (string ext in exts)
            {
                int idx = url.IndexOf(ext, StringComparison.OrdinalIgnoreCase);
                if (idx >= 0) return idx + ext.Length - 1;
            }
            return -1;
        }

        /// <summary>
        /// Builds clean, non-duplicated text for pasting a copied cell reference and/or clickable range URL
        /// into an Excel Threaded Comment. Strictly validates clipboard content so unrelated clipboard secrets
        /// (passwords, arbitrary text, remote SMB/UNC URLs) are NEVER silently pasted into shared comments.
        /// </summary>
        public static string BuildCommentReferencePayload(
            string clipboardText,
            string lastCopiedSheetRef,
            string lastCopiedRangeUrl,
            bool lastCopyWasRefAndLink,
            string activeCloudWorkbookHost = null)
        {
            string clip = (clipboardText ?? string.Empty).Trim();
            string cachedRef = (lastCopiedSheetRef ?? string.Empty).Trim();
            string rawCachedUrl = (lastCopiedRangeUrl ?? string.Empty).Trim();
            string cachedUrl = IsSafeWorkbookOrCloudLinkUrl(rawCachedUrl, activeCloudWorkbookHost, out _)
                ? rawCachedUrl
                : string.Empty;

            bool clipMatchesCachedUrl = !string.IsNullOrEmpty(clip) && !string.IsNullOrEmpty(cachedUrl) &&
                string.Equals(clip, cachedUrl, StringComparison.OrdinalIgnoreCase);
            bool clipIsSafeUrl = clipMatchesCachedUrl || IsSafeWorkbookOrCloudLinkUrl(clip, activeCloudWorkbookHost, out _);
            bool clipLooksLikeRef = LooksLikeSheetCellReference(clip);

            // Case 1: Clipboard holds a verified safe workbook/cloud range URL
            if (clipIsSafeUrl)
            {
                if (lastCopyWasRefAndLink && !string.IsNullOrEmpty(cachedRef))
                {
                    bool isCloudRangeLink = string.IsNullOrEmpty(cachedUrl) &&
                        LooksLikeOfficeCloudLink(clip, activeCloudWorkbookHost);

                    if (clipMatchesCachedUrl || isCloudRangeLink)
                    {
                        return cachedRef + Environment.NewLine + clip;
                    }
                }
                return clip;
            }

            // Case 2: Clipboard holds an unrelated URL (e.g. browser link or remote SMB file://) ->
            // NEVER attach stale cachedRef to it; accept only clean https:// links if explicitly copied,
            // and reject dangerous schemes / remote UNC file:// (SMB NTLM leak risk).
            if (LooksLikeAnyUri(clip))
            {
                if (Uri.TryCreate(clip, UriKind.Absolute, out Uri anyUri) &&
                    string.Equals(anyUri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
                {
                    return clip;
                }
                // Unsafe scheme (http://, file://host/share, javascript:, etc.) -> fall back to cached OKO copy only
                return BuildCachedPayload(cachedRef, cachedUrl, lastCopyWasRefAndLink, activeCloudWorkbookHost);
            }

            // Case 3: Clipboard holds verified Excel sheet/cell reference text (e.g. from CopySheetRef or multi-area)
            if (!string.IsNullOrEmpty(clip))
            {
                if (lastCopyWasRefAndLink &&
                    !string.IsNullOrEmpty(cachedRef) &&
                    !string.IsNullOrEmpty(cachedUrl) &&
                    string.Equals(clip, cachedRef, StringComparison.Ordinal))
                {
                    return cachedRef + Environment.NewLine + cachedUrl;
                }
                if (clipLooksLikeRef || (!string.IsNullOrEmpty(cachedRef) && string.Equals(clip, cachedRef, StringComparison.Ordinal)))
                {
                    return clip;
                }
                // Clipboard holds ordinary non-reference text (e.g. a password or prose) ->
                // NEVER silently paste arbitrary text; use cached OKO reference if available, else return empty so caller warns!
                return BuildCachedPayload(cachedRef, cachedUrl, lastCopyWasRefAndLink, activeCloudWorkbookHost);
            }

            // Case 4: Clipboard empty/unreadable -> use cached OKO copy if available
            return BuildCachedPayload(cachedRef, cachedUrl, lastCopyWasRefAndLink, activeCloudWorkbookHost);
        }

        private static string BuildCachedPayload(string cachedRef, string cachedUrl, bool lastCopyWasRefAndLink, string activeCloudWorkbookHost)
        {
            string safeUrl = IsSafeWorkbookOrCloudLinkUrl(cachedUrl, activeCloudWorkbookHost, out _)
                ? cachedUrl
                : string.Empty;
            if (!string.IsNullOrEmpty(cachedRef))
            {
                return lastCopyWasRefAndLink && !string.IsNullOrEmpty(safeUrl)
                    ? cachedRef + Environment.NewLine + safeUrl
                    : cachedRef;
            }
            return safeUrl;
        }

        private static bool LooksLikeAnyUri(string value)
        {
            if (string.IsNullOrWhiteSpace(value) || value.IndexOf('\r') >= 0 || value.IndexOf('\n') >= 0) return false;
            return value.IndexOf("://", StringComparison.Ordinal) > 0 ||
                   value.StartsWith("javascript:", StringComparison.OrdinalIgnoreCase) ||
                   value.StartsWith("vbscript:", StringComparison.OrdinalIgnoreCase) ||
                   value.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsSafeWorkbookOrCloudLinkUrl(string value, string activeCloudHost, out Uri uri)
        {
            uri = null;
            if (string.IsNullOrWhiteSpace(value) || value.Length > 4096) return false;
            if (value.IndexOf('\r') >= 0 || value.IndexOf('\n') >= 0) return false;
            if (!Uri.TryCreate(value, UriKind.Absolute, out uri)) return false;

            if (string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
            {
                return LooksLikeOfficeCloudLink(value, activeCloudHost);
            }

            if (uri.IsFile)
            {
                // Block remote UNC/SMB file://host/share URLs (outbound Net-NTLMv2 credential leak risk)
                if (uri.IsUnc) return false;
                string localPath = uri.LocalPath ?? string.Empty;
                bool isExcelExt =
                    localPath.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) ||
                    localPath.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase) ||
                    localPath.EndsWith(".xlsb", StringComparison.OrdinalIgnoreCase) ||
                    localPath.EndsWith(".xls", StringComparison.OrdinalIgnoreCase);
                return isExcelExt && !string.IsNullOrEmpty(uri.Fragment) && uri.Fragment.Length > 1;
            }

            return false;
        }

        public static bool LooksLikeOfficeCloudLink(string url, string activeCloudHost = null)
        {
            if (string.IsNullOrWhiteSpace(url) || url.IndexOf('\r') >= 0 || url.IndexOf('\n') >= 0) return false;
            if (!Uri.TryCreate(url, UriKind.Absolute, out Uri uri)) return false;
            if (!string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase)) return false;

            string host = (uri.Host ?? string.Empty).ToLowerInvariant();
            if (string.IsNullOrEmpty(host)) return false;

            bool isKnownOfficeHost =
                host == "1drv.ms" || host.EndsWith(".1drv.ms", StringComparison.Ordinal) ||
                host == "onedrive.live.com" || host.EndsWith(".onedrive.live.com", StringComparison.Ordinal) ||
                host == "sharepoint.com" || host.EndsWith(".sharepoint.com", StringComparison.Ordinal) ||
                host == "sharepoint.us" || host.EndsWith(".sharepoint.us", StringComparison.Ordinal) ||
                host == "sharepoint.cn" || host.EndsWith(".sharepoint.cn", StringComparison.Ordinal) ||
                host == "sharepoint-df.com" || host.EndsWith(".sharepoint-df.com", StringComparison.Ordinal) ||
                (!string.IsNullOrWhiteSpace(activeCloudHost) && string.Equals(host, activeCloudHost.Trim(), StringComparison.OrdinalIgnoreCase));

            if (isKnownOfficeHost) return true;

            // If we know the active cloud workbook's host, do not allow unrelated third-party domains
            // to spoof Office links merely by appending query parameters like ?nav= or ?sourcedoc=.
            if (!string.IsNullOrWhiteSpace(activeCloudHost))
            {
                return false;
            }

            // SharePoint On-Premises / custom vanity domains using Excel Online link signatures
            string pathAndQuery = uri.PathAndQuery ?? string.Empty;
            return pathAndQuery.IndexOf("/:x:/", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   pathAndQuery.IndexOf("sourcedoc=", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool LooksLikeSheetCellReference(string value)
        {
            if (string.IsNullOrWhiteSpace(value) || value.Length > 512) return false;
            if (value.IndexOf('\r') >= 0 || value.IndexOf('\n') >= 0) return false;

            string candidate = value.StartsWith("=", StringComparison.Ordinal) ? value.Substring(1).Trim() : value;
            if (string.IsNullOrEmpty(candidate)) return false;

            // Validate each comma-separated sheet!range segment (handles multi-area refs like "'P&L'!A1:B2, 'P&L'!D5")
            string[] parts = SplitCommaOutsideSingleQuotes(candidate);
            if (parts.Length == 0 || parts.Length > 32) return false;

            foreach (string rawPart in parts)
            {
                string part = rawPart.Trim();
                if (part.Length < 3) return false;

                int bang;
                if (part[0] == '\'')
                {
                    int i = 1;
                    bool closed = false;
                    while (i < part.Length)
                    {
                        if (part[i] == '\'')
                        {
                            if (i + 1 < part.Length && part[i + 1] == '\'') { i += 2; continue; }
                            closed = true;
                            i++;
                            break;
                        }
                        i++;
                    }
                    if (!closed || i >= part.Length || part[i] != '!' || i <= 2) return false;
                    bang = i;
                }
                else
                {
                    bang = part.IndexOf('!');
                    if (bang <= 0 || bang >= part.Length - 1) return false;
                    // Unquoted sheet names cannot contain whitespace or illegal Excel sheet chars
                    for (int k = 0; k < bang; k++)
                    {
                        char sc = part[k];
                        if (char.IsWhiteSpace(sc) || sc == '[' || sc == ']' || sc == '*' || sc == '?' || sc == '/' || sc == '\\' || sc == ':' || sc == '!')
                            return false;
                    }
                }

                string rangePart = part.Substring(bang + 1);
                if (!IsValidA1RangeToken(rangePart)) return false;
            }
            return true;
        }

        private static string[] SplitCommaOutsideSingleQuotes(string text)
        {
            var list = new List<string>();
            bool inQuote = false;
            int start = 0;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c == '\'')
                {
                    if (inQuote && i + 1 < text.Length && text[i + 1] == '\'') { i++; continue; }
                    inQuote = !inQuote;
                }
                else if (c == ',' && !inQuote)
                {
                    list.Add(text.Substring(start, i - start));
                    start = i + 1;
                }
            }
            if (inQuote) return Array.Empty<string>();
            list.Add(text.Substring(start));
            return list.ToArray();
        }

        private static bool IsValidA1RangeToken(string rangePart)
        {
            if (string.IsNullOrWhiteSpace(rangePart)) return false;
            int colon = rangePart.IndexOf(':');
            if (colon < 0)
            {
                return Audit.ExcelFormulaReferenceParser.TryParseCellAddress(rangePart, out _, out _, out _, out _);
            }
            if (rangePart.IndexOf(':', colon + 1) >= 0) return false;
            string left = rangePart.Substring(0, colon);
            string right = rangePart.Substring(colon + 1);

            if (Audit.ExcelFormulaReferenceParser.TryParseCellAddress(left, out _, out _, out _, out _) &&
                Audit.ExcelFormulaReferenceParser.TryParseCellAddress(right, out _, out _, out _, out _))
            {
                return true;
            }

            // Whole-column range ($A:$C)
            string c1 = left.TrimStart('$');
            string c2 = right.TrimStart('$');
            if (c1.Length >= 1 && c1.Length <= 3 && c2.Length >= 1 && c2.Length <= 3 &&
                Audit.ExcelFormulaReferenceParser.ColumnLettersToIndex(c1) > 0 &&
                Audit.ExcelFormulaReferenceParser.ColumnLettersToIndex(c2) > 0)
            {
                return true;
            }

            // Whole-row range ($1:$5)
            string r1s = left.TrimStart('$');
            string r2s = right.TrimStart('$');
            if (r1s.Length > 0 && r1s[0] != '0' && r2s.Length > 0 && r2s[0] != '0' &&
                int.TryParse(r1s, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int r1) &&
                int.TryParse(r2s, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int r2) &&
                r1 >= 1 && r1 <= Audit.ExcelFormulaReferenceParser.MaxExcelRows &&
                r2 >= 1 && r2 <= Audit.ExcelFormulaReferenceParser.MaxExcelRows)
            {
                return true;
            }

            return false;
        }

        private static string EscapeSubAddressFragment(string subAddress)
        {
            var sb = new StringBuilder(subAddress.Length + 8);
            foreach (char c in subAddress)
            {
                // Keep ', !, :, and alphanumeric/unreserved chars literal so Excel parses the #SubAddress
                // while percent-encoding spaces and URI delimiters so Outlook/Word/Teams keep one unbroken link.
                if (c <= ' ' || c == '%' || c == '#' || c == '?' || c == '"' || c == '<' || c == '>' ||
                    c == '\\' || c == '^' || c == '`' || c == '{' || c == '|' || c == '}' || c == '[' || c == ']')
                {
                    foreach (byte b in Encoding.UTF8.GetBytes(new[] { c }))
                    {
                        sb.Append('%').Append(b.ToString("X2"));
                    }
                }
                else
                {
                    sb.Append(c);
                }
            }
            return sb.ToString();
        }
    }
}
