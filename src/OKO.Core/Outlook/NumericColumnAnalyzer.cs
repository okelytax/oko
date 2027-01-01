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
    /// Classifies table columns for Classic Outlook draft table formatting.
    /// Right-aligns genuine numeric/amount columns while strictly preserving:
    /// - Columns labelled as ID, Account, Code, Ref, Reference, Year, FY, BSB, ABN, ACN, Phone, Date, Number/No.
    /// - Leading-zero account/reference identifiers (e.g., "001245") and bare 4-digit calendar year columns.
    /// - Mixed text-and-amount columns (including "N/A", which marks a column as text).
    /// - Only empty cells, "-", en dash "–", em dash "—", and "nil" count as neutral placeholders.
    /// </summary>
    public static class NumericColumnAnalyzer
    {
        private static readonly Regex IdentifierHeaderRegex = new Regex(
            @"(?:^|\b)(?:(?:id|ids|identifier|account|acct|acc|code|codes|ref|reference|year|years|yr|fy|calendar\s*year|tax\s*year|bsb|abn|acn|tfn|ssn|ein|iban|swift|phone|tel|mobile|fax|postcode|zip|date|period|num|number|ticket)(?:\b|$)|(?:ref\.|no\.|invoice\s*#|order\s*#|case\s*#)(?=$|\s|[\(\)\[\]:;,/\\-]))",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // Strictly empty, '-', en dash, em dash, or 'nil' (N/A marks a column as text)
        private static readonly Regex NeutralPlaceholderRegex = new Regex(
            @"^(?:[-–—]+|nil)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // Matches signed or parenthesised numeric/currency/percentage amounts (known ISO currency code or $, €, £, ¥; supports k/m/b/bn/t)
        private static readonly Regex GenuineAmountRegex = new Regex(
            @"^(?:\(\s*)?(?:[-+−]\s*)?(?:(?:(?:AUD|USD|EUR|GBP|NZD|CAD|SGD|HKD|JPY|CHF|CNY|RMB|INR|ZAR|SEK|NOK|DKK|KRW|MYR|THB|IDR|PHP|BRL|MXN)\s+)|(?:A|AU|US|NZ|CA|HK|SG)?\$|£|€|¥)?\s*(?<num>(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\s*(?:bn|BN|[kmbtKMBT]|%|\s*bps|\s*DR|\s*CR)?(?:\s*\))?$",
            RegexOptions.Compiled);

        // Reject 4-digit plain years (e.g. 2024, 2025, 2026) when unformatted (no currency/sign/decimal/comma)
        private static readonly Regex BareFourDigitYearRegex = new Regex(@"^(?:19|20)\d{2}$", RegexOptions.Compiled);

        public static bool IsIdentifierHeader(string headerText)
        {
            if (string.IsNullOrWhiteSpace(headerText)) return false;
            string cleaned = TableCleanupLogic.TrimLeadingPastedWhitespace(headerText).Trim();
            return IdentifierHeaderRegex.IsMatch(cleaned);
        }

        public static bool IsNeutralPlaceholder(string cellText)
        {
            if (string.IsNullOrWhiteSpace(cellText)) return true;
            string cleaned = CleanCellValue(cellText);
            return cleaned.Length == 0 || NeutralPlaceholderRegex.IsMatch(cleaned);
        }

        public static bool IsLeadingZeroIdentifier(string cellText)
        {
            string cleaned = CleanCellValue(cellText);
            if (cleaned.Length < 2) return false;
            return cleaned[0] == '0' && char.IsDigit(cleaned[1]);
        }

        public static bool IsGenuineNumericAmount(string cellText)
        {
            string cleaned = CleanCellValue(cellText);
            if (cleaned.Length == 0) return false;
            if (IsLeadingZeroIdentifier(cleaned)) return false;

            bool startsOpen = cleaned.StartsWith("(", StringComparison.Ordinal);
            bool endsClose = cleaned.EndsWith(")", StringComparison.Ordinal);
            if (startsOpen != endsClose) return false;

            Match m = GenuineAmountRegex.Match(cleaned);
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

            foreach (string raw in dataCells)
            {
                if (IsNeutralPlaceholder(raw))
                {
                    continue;
                }
                string cleaned = CleanCellValue(raw);
                if (IsLeadingZeroIdentifier(cleaned))
                {
                    return new ColumnAlignmentDecision
                    {
                        ColumnIndex = columnIndex,
                        ShouldRightAlign = false,
                        Reason = $"Contains leading-zero identifier '{cleaned}'."
                    };
                }
                if (IsGenuineNumericAmount(cleaned))
                {
                    numericCount++;
                    if (BareFourDigitYearRegex.IsMatch(cleaned))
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
        /// </summary>
        public static bool IsBracketedNegative(string rawText)
        {
            string cleaned = CleanCellValue(rawText);
            if (cleaned.Length < 3) return false;
            int openIdx = cleaned.IndexOf('(');
            int closeIdx = cleaned.LastIndexOf(')');
            if (openIdx < 0 || closeIdx <= openIdx + 1) return false;

            string after = cleaned.Substring(closeIdx + 1).Trim();
            if (after.Length > 0 && after != "%" && !string.Equals(after, "bps", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            string inside = cleaned.Substring(openIdx + 1, closeIdx - openIdx - 1).Trim();
            if (inside.Length == 0) return false;
            return IsGenuineNumericAmount(inside) || IsGenuineNumericAmount("(" + inside + ")");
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
            string s = raw.Replace("\r", string.Empty).Replace("\n", string.Empty).Replace("\a", string.Empty);
            return TableCleanupLogic.TrimLeadingPastedWhitespace(s).Trim();
        }
    }
}
