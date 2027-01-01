using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace OKO.Core.Outlook
{
    public sealed class ColumnAlignmentDecision
    {
        public int ColumnIndex { get; set; }
        public bool ShouldRightAlign { get; set; }
        public string Reason { get; set; }
    }

    /// <summary>
    /// Classifies table columns for cross-host numeric alignment (Word, PowerPoint, Classic Outlook).
    /// Right-aligns genuine numeric/amount columns while strictly preserving:
    /// - Columns labelled as ID, Account, Code, Ref, Reference, Year, FY, BSB, ABN, ACN, Phone, Date, Number/No.
    /// - Leading-zero account/reference identifiers (e.g., "001245") and bare 4-digit calendar year columns.
    /// - Mixed text-and-amount columns (including "N/A", which marks a column as text).
    /// - Only empty cells, "-", en dash, em dash, and "nil" count as neutral placeholders.
    /// </summary>
    public static class NumericColumnAnalyzer
    {
        private static readonly TimeSpan RegexTimeout = TimeSpan.FromMilliseconds(250);
        private static readonly char[] ControlTrimChars = { '\r', '\n', '\a' };

        private static readonly Regex IdentifierHeaderRegex = new Regex(
            @"(?:^|\b)(?:(?:id|ids|identifier|account|acct|acc|code|codes|ref|reference|year|years|yr|fy|calendar\s*year|tax\s*year|bsb|abn|acn|tfn|ssn|ein|iban|swift|phone|tel|mobile|fax|postcode|zip|date|period|num|number|ticket)(?:\b|$)|(?:ref\.|no\.|invoice\s*#|order\s*#|case\s*#)(?=$|\s|[\(\)\[\]:;,/\\-]))",
            RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant,
            RegexTimeout);

        private static readonly Regex NeutralPlaceholderRegex = new Regex(
            @"^(?:[-–—]+|nil)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant,
            RegexTimeout);

        // Matches signed or parenthesised numeric/currency/percentage amounts without nested optional whitespace quantifiers
        private static readonly Regex GenuineAmountRegex = new Regex(
            @"^(?:\(\s*)?(?:[-+−]\s*)?(?:(?:(?:AUD|USD|EUR|GBP|NZD|CAD|SGD|HKD|JPY|CHF|CNY|RMB|INR|ZAR|SEK|NOK|DKK|KRW|MYR|THB|IDR|PHP|BRL|MXN)\s+)|(?:A|AU|US|NZ|CA|HK|SG)?\$|£|€|¥)?\s*(?<num>(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)(?:\s*(?:bn|BN|[kmbtKMBT]|%|bps|DR|CR))?(?:\s*\))?$",
            RegexOptions.Compiled | RegexOptions.CultureInvariant,
            RegexTimeout);

        // Allowed prefix strictly before '(' in accounting bracketed negatives like "$(4,273)", "AUD (120)", "-(4,273)"
        private static readonly Regex ValidBracketPrefixRegex = new Regex(
            @"^(?:[-+−]\s*)?(?:(?:AUD|USD|EUR|GBP|NZD|CAD|SGD|HKD|JPY|CHF|CNY|RMB|INR|ZAR|SEK|NOK|DKK|KRW|MYR|THB|IDR|PHP|BRL|MXN)|(?:A|AU|US|NZ|CA|HK|SG)?\$|£|€|¥)?$",
            RegexOptions.Compiled | RegexOptions.CultureInvariant,
            RegexTimeout);

        private static readonly Regex BareFourDigitYearRegex = new Regex(
            @"^(?:19|20)\d{2}$",
            RegexOptions.Compiled | RegexOptions.CultureInvariant,
            RegexTimeout);

        public static bool IsIdentifierHeader(string headerText)
        {
            if (string.IsNullOrWhiteSpace(headerText)) return false;
            string cleaned = TableCleanupLogic.TrimLeadingPastedWhitespace(headerText).Trim();
            if (cleaned.Length > 128) return false;
            try { return IdentifierHeaderRegex.IsMatch(cleaned); }
            catch (RegexMatchTimeoutException) { return false; }
        }

        public static bool IsNeutralPlaceholder(string cellText)
        {
            if (string.IsNullOrWhiteSpace(cellText)) return true;
            return IsNeutralPlaceholderCleaned(CleanCellValue(cellText));
        }

        public static bool IsLeadingZeroIdentifier(string cellText)
        {
            return IsLeadingZeroCleaned(CleanCellValue(cellText));
        }

        public static bool IsGenuineNumericAmount(string cellText)
        {
            return IsGenuineNumericAmountCleaned(CleanCellValue(cellText));
        }

        private static bool IsNeutralPlaceholderCleaned(string cleaned)
        {
            if (cleaned.Length == 0) return true;
            if (cleaned.Length > 16) return false;
            try { return NeutralPlaceholderRegex.IsMatch(cleaned); }
            catch (RegexMatchTimeoutException) { return false; }
        }

        private static bool IsLeadingZeroCleaned(string cleaned)
        {
            return cleaned.Length >= 2 && cleaned[0] == '0' && char.IsDigit(cleaned[1]);
        }

        private static bool IsGenuineNumericAmountCleaned(string cleaned)
        {
            if (cleaned.Length == 0 || cleaned.Length > 64) return false;
            if (IsLeadingZeroCleaned(cleaned)) return false;

            bool startsOpen = cleaned[0] == '(';
            bool endsClose = cleaned[cleaned.Length - 1] == ')';
            if (startsOpen != endsClose) return false;

            Match m;
            try { m = GenuineAmountRegex.Match(cleaned); }
            catch (RegexMatchTimeoutException) { return false; }
            if (!m.Success) return false;

            string numCore = m.Groups["num"].Value;
            if (numCore.Length > 1 && numCore[0] == '0' && numCore[1] != '.') return false;

            return true;
        }

        public static ColumnAlignmentDecision ClassifyColumn(int columnIndex, string headerText, IList<string> dataCells)
        {
            if (IsIdentifierHeader(headerText))
            {
                return new ColumnAlignmentDecision
                {
                    ColumnIndex = columnIndex,
                    ShouldRightAlign = false,
                    Reason = $"Header '{headerText?.Trim()}' indicates an identifier/reference/year column."
                };
            }

            if (dataCells == null || dataCells.Count == 0)
            {
                return new ColumnAlignmentDecision
                {
                    ColumnIndex = columnIndex,
                    ShouldRightAlign = false,
                    Reason = "No data cells to evaluate."
                };
            }

            int numericCount = 0;
            int nonNumericCount = 0;
            int bareYearCount = 0;

            for (int i = 0; i < dataCells.Count; i++)
            {
                string cleaned = CleanCellValue(dataCells[i]);
                if (IsNeutralPlaceholderCleaned(cleaned))
                {
                    continue;
                }
                if (IsLeadingZeroCleaned(cleaned))
                {
                    return new ColumnAlignmentDecision
                    {
                        ColumnIndex = columnIndex,
                        ShouldRightAlign = false,
                        Reason = $"Contains leading-zero identifier '{cleaned}'."
                    };
                }
                if (IsGenuineNumericAmountCleaned(cleaned))
                {
                    numericCount++;
                    if (cleaned.Length == 4 && BareFourDigitYearRegex.IsMatch(cleaned))
                    {
                        bareYearCount++;
                    }
                }
                else
                {
                    nonNumericCount++;
                }
            }

            if (numericCount == 0)
            {
                return new ColumnAlignmentDecision
                {
                    ColumnIndex = columnIndex,
                    ShouldRightAlign = false,
                    Reason = "Column has no numeric amounts."
                };
            }

            if (nonNumericCount > 0)
            {
                return new ColumnAlignmentDecision
                {
                    ColumnIndex = columnIndex,
                    ShouldRightAlign = false,
                    Reason = "Mixed text and amount column preserves existing alignment."
                };
            }

            if (bareYearCount == numericCount)
            {
                return new ColumnAlignmentDecision
                {
                    ColumnIndex = columnIndex,
                    ShouldRightAlign = false,
                    Reason = "All numeric entries look like bare calendar years."
                };
            }

            return new ColumnAlignmentDecision
            {
                ColumnIndex = columnIndex,
                ShouldRightAlign = true,
                Reason = $"All {numericCount} non-placeholder data cells are genuine numeric amounts."
            };
        }

        /// <summary>
        /// Returns true when a cell displays a negative/accounting amount enclosed in parentheses,
        /// e.g. "(4,273)", "$(4,273.50)", "AUD (120)", or "(12.5%)".
        /// Rejects text headers or footnote labels like "Note (1)", "FY (2026)", or "Total (100)".
        /// </summary>
        public static bool IsBracketedNegative(string rawText)
        {
            string cleaned = CleanCellValue(rawText);
            if (cleaned.Length < 3 || cleaned.Length > 64) return false;
            int openIdx = cleaned.IndexOf('(');
            int closeIdx = cleaned.LastIndexOf(')');
            if (openIdx < 0 || closeIdx <= openIdx + 1) return false;

            // Prefix before '(' must be empty or strictly a valid sign/currency prefix (never prose like "Note" or "FY")
            string before = cleaned.Substring(0, openIdx).Trim();
            if (before.Length > 0)
            {
                try
                {
                    if (!ValidBracketPrefixRegex.IsMatch(before)) return false;
                }
                catch (RegexMatchTimeoutException)
                {
                    return false;
                }
            }

            string after = cleaned.Substring(closeIdx + 1).Trim();
            if (after.Length > 0 && after != "%" && !string.Equals(after, "bps", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            string inside = cleaned.Substring(openIdx + 1, closeIdx - openIdx - 1).Trim();
            if (inside.Length == 0) return false;
            return IsGenuineNumericAmountCleaned(inside) || IsGenuineNumericAmountCleaned("(" + inside + ")");
        }

        /// <summary>
        /// Returns true when any cell in a right-aligned column contains a parenthesised negative amount,
        /// indicating non-bracketed cells in that column should reserve closing-bracket width on the right.
        /// </summary>
        public static bool ColumnHasBracketedNegatives(IEnumerable<string> cellTexts)
        {
            if (cellTexts == null) return false;
            foreach (string raw in cellTexts)
            {
                if (IsBracketedNegative(raw)) return true;
            }
            return false;
        }

        /// <summary>
        /// Computes the non-destructive right indent (in points) matching a closing parenthesis ')'
        /// so right-aligned positive numbers line up vertically above parenthesised negatives.
        /// </summary>
        public static float ComputeBracketRightIndentPt(double fontSizePt)
        {
            double effective = (fontSizePt > 1.0 && fontSizePt < 200.0) ? fontSizePt : 10.0;
            return (float)Math.Round(Math.Max(2.0, Math.Min(10.0, effective * 0.34)), 2);
        }

        private static string CleanCellValue(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return string.Empty;
            string s = raw.IndexOfAny(ControlTrimChars) >= 0
                ? raw.Replace("\r", string.Empty).Replace("\n", string.Empty).Replace("\a", string.Empty)
                : raw;
            return TableCleanupLogic.TrimLeadingPastedWhitespace(s).Trim();
        }
    }
}
