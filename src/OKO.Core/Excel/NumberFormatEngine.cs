using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OKO.Core.Excel
{
    public enum ScaleUnit
    {
        None = 0,
        Thousands = 1,
        Millions = 2,
        Billions = 3,
        Trillions = 4
    }

    public enum NegativeStyle
    {
        Parentheses,
        AdjacentMinus,
        LeftAlignedMinus
    }

    public enum CurrencyStyle
    {
        Adjacent,
        LeftAligned,
        None
    }

    public enum ZeroDisplayMode
    {
        Zero,
        Dash,
        Nil,
        Blank,
        Mixed
    }

    public enum DebitCreditStyle
    {
        Off,
        AdjacentDrCr,
        AdjacentCrDr,
        LeftAlignedDrCr,
        LeftAlignedCrDr
    }

    public enum MovementArrowStyle
    {
        Off,
        AdjacentUpDown,
        LeftAlignedUpDown,
        AdjacentDownUp,
        LeftAlignedDownUp
    }

    public enum ExplicitNumberFormatKind
    {
        FinanceDefault,
        General,
        Number0Dp,
        Number2Dp,
        Currency0Dp,
        Currency2Dp,
        Percent0Dp,
        Percent2Dp,
        DateIso
    }

    public sealed class FormatTransformResult
    {
        public bool Changed { get; set; }
        public bool Skipped { get; set; }
        public string OutputFormat { get; set; }
        public string Reason { get; set; }
    }

    public sealed class ScaleInspection
    {
        public ScaleUnit Unit { get; set; }
        public bool HasVisibleSuffix { get; set; }
        public bool UsesLongBillionsSuffix { get; set; }
        public bool Compatible { get; set; }
    }

    public sealed class ScaleTransition
    {
        public ScaleUnit Unit { get; set; }
        public bool IncludeSuffix { get; set; }
        public bool UseLongBillionsSuffix { get; set; }
    }

    /// <summary>
    /// Surgical multi-section Excel number-format parser and transformer.
    /// Emits 4-section finance formats (positive;negative;zero;text) with _) padding,
    /// preserves colour prefixes ([Color10]/[Color11] etc.) and unrelated sections,
    /// supports suffix case/spacing toggles, and skips unsupported conditional/locale/duration/escaped masks.
    /// </summary>
    public static class NumberFormatEngine
    {
        public const string DefaultFinanceFormat = "#,##0.00_);(#,##0.00);\"-\"_);@_)";

        private static readonly Regex LeadingColorToken = new Regex(@"^(?:\[(?:Black|Blue|Cyan|Green|Magenta|Red|White|Yellow|Color\s*\d+)\])+", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex BracketTokenRegex = new Regex(@"\[[^\]]+\]", RegexOptions.Compiled);
        private static readonly Regex AllowedColorBracketRegex = new Regex(@"^\[(?:Black|Blue|Cyan|Green|Magenta|Red|White|Yellow|Color\s*\d+)\]$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex DateTimeToken = new Regex(@"(?:yyyy|yy|mmmm|mmm|mm|dddd|ddd|dd|hh|ss|am/pm|a/p)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex CurrencyTokenRegex = new Regex(
            @"(?<quoted>""\$\s*""\s*\*\s*|""\$""|""(?:AUD|USD|EUR|GBP|NZD|CAD)\s*""(?:\s*\*\s*)?|""[£€¥]\s*""(?:\s*\*\s*)?)|(?<bare>(?:A|AU|US|NZ)?\$|£|€|¥)(?<barepad>\*\s*)?",
            RegexOptions.Compiled);
        private static readonly Regex ScaleSuffixLiteralRegex = new Regex(
            @"(?<quote>""(?<space>\s*)(?<letter>(?:bn|BN|Bn|bN|[kmbtKMBT]))"")",
            RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex BillionsSuffixMatchRegex = new Regex(@"^""\s*(bn|b)""", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex ThousandsSuffixMatchRegex = new Regex(@"^""\s*k""", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex MillionsSuffixMatchRegex = new Regex(@"^""\s*m""", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex TrillionsSuffixMatchRegex = new Regex(@"^""\s*t""", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex LeftCurrencyPrefixRegex = new Regex(@"^(""[^""]+\s*""\s*\*\s*)", RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex StripQuotedMinusStarRegex = new Regex(@"^""-\s*""\s*\*\s*", RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex StripDashStarRegex = new Regex(@"^-\*\s*", RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex StripLeadingMinusRegex = new Regex(@"^-\s*", RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex AdjacentCurrencyLeadRegex = new Regex(@"^((?:\[[^\]]+\])*(?:\(|""-\s*""\s*\*\s*|-\*\s*|-)?)", RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex ZeroNilRegex = new Regex(@"""\s*nil\s*""", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex ZeroDashRegex = new Regex(@"""\s*[-–—]\s*""", RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex BracketCurrencyRegex = new Regex(@"\[\$(?<sym>[^-\]]+)(?:-[^\]]*)?\]", RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex QuotedCurrencyRegex = new Regex(@"""\s*(?<sym>(?:AUD|USD|EUR|GBP|NZD|CAD|SGD|HKD|JPY|CHF)\s*|(?:A|AU|US|NZ|CA|HK|SG)?\$|€|£|¥)\s*""", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex StripDrCrStarRegex = new Regex(@"""(?:DR|CR)\s*""\s*\*\s*", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex StripDrCrRightRegex = new Regex(@"""\s*(?:DR|CR)""", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex StripDrCrLeftRegex = new Regex(@"""(?:DR|CR)\s*""\s*", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex StripArrowStarRegex = new Regex(@"""[↑↓▲▼]\s*""\s*\*\s*", RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex StripArrowPlainRegex = new Regex(@"""[↑↓▲▼]\s*""\s*", RegexOptions.Compiled | RegexOptions.CultureInvariant);

        public static List<string> SplitSections(string format)
        {
            var sections = new List<string>();
            if (string.IsNullOrEmpty(format))
            {
                sections.Add("General");
                return sections;
            }

            var sb = new StringBuilder();
            bool inQuotes = false;
            bool escaped = false;
            foreach (char ch in format)
            {
                if (escaped)
                {
                    sb.Append(ch);
                    escaped = false;
                    continue;
                }
                if (ch == '\\' && !inQuotes)
                {
                    sb.Append(ch);
                    escaped = true;
                    continue;
                }
                if (ch == '"')
                {
                    inQuotes = !inQuotes;
                    sb.Append(ch);
                    continue;
                }
                if (ch == ';' && !inQuotes)
                {
                    sections.Add(sb.ToString());
                    sb.Clear();
                    continue;
                }
                sb.Append(ch);
            }
            sections.Add(sb.ToString());
            return sections;
        }

        public static string JoinSections(IList<string> sections)
        {
            return string.Join(";", sections);
        }

        /// <summary>
        /// Strips quoted text literals and escaped chars so token inspection only sees active format codes.
        /// </summary>
        public static string StripLiteralsAndBrackets(string section)
        {
            if (string.IsNullOrEmpty(section)) return string.Empty;
            var sb = new StringBuilder(section.Length);
            bool inQuotes = false;
            bool inBrackets = false;
            bool escaped = false;
            foreach (char ch in section)
            {
                if (escaped) { escaped = false; continue; }
                if (ch == '\\' && !inQuotes) { escaped = true; continue; }
                if (ch == '"') { inQuotes = !inQuotes; continue; }
                if (!inQuotes && ch == '[') { inBrackets = true; continue; }
                if (!inQuotes && ch == ']') { inBrackets = false; continue; }
                if (!inQuotes && !inBrackets) sb.Append(ch);
            }
            return sb.ToString();
        }

        public static bool IsSafeNumericFormat(string format, out string skipReason)
        {
            skipReason = null;
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
            if (format.Trim() == "@")
            {
                skipReason = "Text format '@' cannot be numerically transformed.";
                return false;
            }

            var sections = SplitSections(format);
            foreach (string sec in sections)
            {
                if (HasUnquotedBackslash(sec))
                {
                    skipReason = "Escaped literal syntax cannot be safely transformed.";
                    return false;
                }
                // Inspect all bracket tokens outside quotes: allow colour tokens only; reject conditions, locales/foreign currency, durations
                string noQuotes = StripQuotedLiterals(sec);
                foreach (Match bm in BracketTokenRegex.Matches(noQuotes))
                {
                    if (!AllowedColorBracketRegex.IsMatch(bm.Value))
                    {
                        skipReason = $"Unsupported bracket token '{bm.Value}' (conditional, locale/currency, or duration) is skipped.";
                        return false;
                    }
                }
            }

            string activePos = StripLiteralsAndBrackets(sections[0]);
            if (DateTimeToken.IsMatch(activePos))
            {
                skipReason = "Date/time format is preserved and skipped by numeric format commands.";
                return false;
            }
            if (activePos.Contains("E+") || activePos.Contains("E-") || activePos.Contains("e+") || activePos.Contains("e-"))
            {
                skipReason = "Scientific notation format cannot be safely transformed.";
                return false;
            }
            if (activePos.Contains("/"))
            {
                skipReason = "Fraction format cannot be safely transformed.";
                return false;
            }
            if (!activePos.Contains("0") && !activePos.Contains("#") && !activePos.Contains("?"))
            {
                skipReason = "Custom format has no transformable numeric placeholder.";
                return false;
            }
            return true;
        }

        private static bool HasUnquotedBackslash(string section)
        {
            bool inQuotes = false;
            for (int i = 0; i < section.Length; i++)
            {
                if (section[i] == '"') inQuotes = !inQuotes;
                else if (section[i] == '\\' && !inQuotes) return true;
            }
            return false;
        }

        private static string StripQuotedLiterals(string section)
        {
            if (string.IsNullOrEmpty(section)) return string.Empty;
            var sb = new StringBuilder(section.Length);
            bool inQuotes = false;
            foreach (char ch in section)
            {
                if (ch == '"') { inQuotes = !inQuotes; continue; }
                if (!inQuotes) sb.Append(ch);
            }
            return sb.ToString();
        }

        public static string GetExplicitFormat(ExplicitNumberFormatKind kind, string currencySymbol = "$")
        {
            string curr = string.IsNullOrWhiteSpace(currencySymbol) ? "$" : currencySymbol.Trim();
            switch (kind)
            {
                case ExplicitNumberFormatKind.FinanceDefault:
                    return DefaultFinanceFormat;
                case ExplicitNumberFormatKind.General:
                    return "General";
                case ExplicitNumberFormatKind.Number0Dp:
                    return "#,##0_);(#,##0);\"-\"_);@_)";
                case ExplicitNumberFormatKind.Number2Dp:
                    return DefaultFinanceFormat;
                case ExplicitNumberFormatKind.Currency0Dp:
                    return $"\"{curr}\"#,##0_);(\"{curr}\"#,##0);\"-\"_);@_)";
                case ExplicitNumberFormatKind.Currency2Dp:
                    return $"\"{curr}\"#,##0.00_);(\"{curr}\"#,##0.00);\"-\"_);@_)";
                case ExplicitNumberFormatKind.Percent0Dp:
                    return "0%_);(0%);\"-\"_);@_)";
                case ExplicitNumberFormatKind.Percent2Dp:
                    return "0.00%_);(0.00%);\"-\"_);@_)";
                case ExplicitNumberFormatKind.DateIso:
                    return "yyyy-mm-dd";
                default:
                    throw new ArgumentOutOfRangeException(nameof(kind));
            }
        }

        // -------------------------
        // DECIMALS (0 -> 1 -> 2 -> 0; mixed/General/other -> 2)
        // -------------------------

        public static int? DetectDecimalPlaces(string format)
        {
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }
            if (!IsSafeNumericFormat(format, out _))
            {
                return null;
            }
            var sections = SplitSections(format);
            string active = StripLiteralsAndBrackets(sections[0]);
            int dotIdx = active.IndexOf('.');
            if (dotIdx < 0) return 0;

            int count = 0;
            for (int i = dotIdx + 1; i < active.Length; i++)
            {
                char c = active[i];
                if (c == '0' || c == '#' || c == '?') count++;
                else break;
            }
            return count;
        }

        public static int GetNextDecimalTarget(IEnumerable<string> currentFormats)
        {
            int? first = null;
            bool hasAny = false;
            foreach (string fmt in currentFormats)
            {
                int? dp = DetectDecimalPlaces(fmt);
                if (!hasAny)
                {
                    first = dp;
                    hasAny = true;
                }
                else if (dp != first)
                {
                    return 2;
                }
            }
            if (hasAny)
            {
                if (first == 0) return 1;
                if (first == 1) return 2;
                if (first == 2) return 0;
            }
            return 2;
        }

        public static string GetNextDecimalLabel(IEnumerable<string> currentFormats)
        {
            int next = GetNextDecimalTarget(currentFormats);
            return next == 0 ? "Decimals (0)" : $"Decimals (.{new string('0', next)})";
        }

        public static FormatTransformResult SetDecimalPlaces(string format, int decimals)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                string core = decimals == 0 ? "#,##0" : "#,##0." + new string('0', decimals);
                return new FormatTransformResult
                {
                    Changed = true,
                    OutputFormat = $"{core}_);({core});\"-\"_);@_)"
                };
            }

            var sections = SplitSections(format);
            for (int i = 0; i < Math.Min(2, sections.Count); i++)
            {
                sections[i] = RewriteSectionDecimals(sections[i], decimals);
            }
            if (sections.Count >= 3 && DetectSectionZeroMode(sections[2]) == ZeroDisplayMode.Zero)
            {
                sections[2] = RewriteSectionDecimals(sections[2], decimals);
            }

            string result = JoinSections(sections);
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        private static string RewriteSectionDecimals(string section, int decimals)
        {
            if (string.IsNullOrWhiteSpace(section)) return section;
            bool inQuotes = false;
            bool inBrackets = false;
            bool escaped = false;
            int coreEnd = -1;
            int dotIndex = -1;
            int fracEnd = -1;

            for (int i = 0; i < section.Length; i++)
            {
                char ch = section[i];
                if (escaped) { escaped = false; continue; }
                if (ch == '\\' && !inQuotes) { escaped = true; continue; }
                if (ch == '"') { inQuotes = !inQuotes; continue; }
                if (!inQuotes && ch == '[') { inBrackets = true; continue; }
                if (!inQuotes && ch == ']') { inBrackets = false; continue; }
                if (inQuotes || inBrackets) continue;

                if (dotIndex < 0)
                {
                    if (ch == '0' || ch == '#' || ch == '?')
                    {
                        coreEnd = i;
                    }
                    else if (ch == '.' && coreEnd >= 0)
                    {
                        dotIndex = i;
                        fracEnd = i;
                    }
                }
                else
                {
                    if (ch == '0' || ch == '#' || ch == '?')
                    {
                        fracEnd = i;
                    }
                    else
                    {
                        break;
                    }
                }
            }

            if (coreEnd < 0) return section;

            string fracPart = decimals == 0 ? string.Empty : "." + new string('0', decimals);
            if (dotIndex >= 0)
            {
                return section.Substring(0, dotIndex) + fracPart + section.Substring(fracEnd + 1);
            }
            return section.Substring(0, coreEnd + 1) + fracPart + section.Substring(coreEnd + 1);
        }

        // -------------------------
        // SCALING (k / m / b / t / Unscaled) & SUFFIX CASE / SPACING
        // -------------------------

        public static string GetScaleSuffix(ScaleUnit unit, bool uppercase = false, bool leadingSpace = false, bool useLongBillionsSuffix = false)
        {
            string s;
            switch (unit)
            {
                case ScaleUnit.Thousands: s = "k"; break;
                case ScaleUnit.Millions: s = "m"; break;
                case ScaleUnit.Billions: s = useLongBillionsSuffix ? "bn" : "b"; break;
                case ScaleUnit.Trillions: s = "t"; break;
                default: return string.Empty;
            }
            if (uppercase) s = s.ToUpperInvariant();
            return leadingSpace ? " " + s : s;
        }

        public static ScaleInspection InspectScale(string format)
        {
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                return new ScaleInspection { Unit = ScaleUnit.None, HasVisibleSuffix = false, Compatible = true };
            }
            if (!IsSafeNumericFormat(format, out _))
            {
                return new ScaleInspection { Unit = ScaleUnit.None, HasVisibleSuffix = false, Compatible = false };
            }

            var sections = SplitSections(format);
            string pos = sections[0];
            int trailingCommas = CountScalingCommas(pos);
            ScaleUnit unit = trailingCommas >= 1 && trailingCommas <= 4 ? (ScaleUnit)trailingCommas : ScaleUnit.None;
            bool hasSuffix = HasScaleSuffixLiteral(pos, unit, out bool usesLongBn);
            return new ScaleInspection
            {
                Unit = unit,
                HasVisibleSuffix = hasSuffix,
                UsesLongBillionsSuffix = usesLongBn,
                Compatible = true
            };
        }

        public static ScaleTransition DetermineNextScaleTransition(IEnumerable<string> formats, ScaleUnit clickedUnit)
        {
            if (clickedUnit == ScaleUnit.None)
            {
                return new ScaleTransition { Unit = ScaleUnit.None, IncludeSuffix = false };
            }

            var inspections = formats.Select(InspectScale).Where(x => x.Compatible).ToList();
            if (inspections.Count == 0)
            {
                return new ScaleTransition { Unit = clickedUnit, IncludeSuffix = true };
            }

            if (clickedUnit == ScaleUnit.Billions)
            {
                bool allBillionsShortB = inspections.All(x => x.Unit == ScaleUnit.Billions && x.HasVisibleSuffix && !x.UsesLongBillionsSuffix);
                bool allBillionsLongBn = inspections.All(x => x.Unit == ScaleUnit.Billions && x.HasVisibleSuffix && x.UsesLongBillionsSuffix);
                bool allBillionsNoSuffix = inspections.All(x => x.Unit == ScaleUnit.Billions && !x.HasVisibleSuffix);

                if (allBillionsShortB)
                {
                    return new ScaleTransition { Unit = ScaleUnit.Billions, IncludeSuffix = true, UseLongBillionsSuffix = true }; // Step 2: bn
                }
                if (allBillionsLongBn)
                {
                    return new ScaleTransition { Unit = ScaleUnit.Billions, IncludeSuffix = false }; // Step 3: no suffix
                }
                if (allBillionsNoSuffix)
                {
                    return new ScaleTransition { Unit = ScaleUnit.None, IncludeSuffix = false }; // Step 4: unscaled
                }
                return new ScaleTransition { Unit = ScaleUnit.Billions, IncludeSuffix = true, UseLongBillionsSuffix = false }; // Step 1: b
            }

            bool allSameUnitWithSuffix = inspections.All(x => x.Unit == clickedUnit && x.HasVisibleSuffix);
            bool allSameUnitNoSuffix = inspections.All(x => x.Unit == clickedUnit && !x.HasVisibleSuffix);

            if (allSameUnitWithSuffix)
            {
                return new ScaleTransition { Unit = clickedUnit, IncludeSuffix = false }; // Step 2: scaled with no suffix
            }
            if (allSameUnitNoSuffix)
            {
                return new ScaleTransition { Unit = ScaleUnit.None, IncludeSuffix = false }; // Step 3: unscaled
            }
            return new ScaleTransition { Unit = clickedUnit, IncludeSuffix = true }; // Step 1: scaled with visible suffix
        }

        public static Tuple<ScaleUnit, bool> DetermineNextScaleState(IEnumerable<string> formats, ScaleUnit clickedUnit)
        {
            ScaleTransition next = DetermineNextScaleTransition(formats, clickedUnit);
            return Tuple.Create(next.Unit, next.IncludeSuffix);
        }

        public static string GetNextScaleLabel(IEnumerable<string> formats, ScaleUnit unit)
        {
            string baseName = unit.ToString();
            ScaleTransition next = DetermineNextScaleTransition(formats, unit);
            if (next.Unit == ScaleUnit.None) return $"{baseName} (unscaled)";
            if (!next.IncludeSuffix) return $"{baseName} (no suffix)";
            string suffix = GetScaleSuffix(next.Unit, useLongBillionsSuffix: next.UseLongBillionsSuffix);
            return $"{baseName} ({suffix})";
        }

        public static FormatTransformResult ApplyScale(string format, ScaleUnit targetUnit, bool includeSuffix, bool useLongBillionsSuffix = false)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                if (targetUnit == ScaleUnit.None)
                {
                    return new FormatTransformResult { Changed = false, OutputFormat = "General" };
                }
                string commas = new string(',', (int)targetUnit);
                string suf = includeSuffix ? $"\"{GetScaleSuffix(targetUnit, useLongBillionsSuffix: useLongBillionsSuffix)}\"" : string.Empty;
                return new FormatTransformResult
                {
                    Changed = true,
                    OutputFormat = $"#,##0.00{commas}{suf}_);(#,##0.00{commas}{suf});\"-\"_);@_)"
                };
            }

            var sections = SplitSections(format);
            for (int i = 0; i < Math.Min(2, sections.Count); i++)
            {
                sections[i] = RewriteSectionScale(sections[i], targetUnit, includeSuffix, useLongBillionsSuffix);
            }
            string result = JoinSections(sections);
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        /// <summary>
        /// Toggles case of quoted K/M/B/T scale suffixes across supported sections while preserving spacing and all other tokens.
        /// </summary>
        public static FormatTransformResult ToggleScaleSuffixCase(string format)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = "Format has no K/M/B/T scale suffix." };
            }

            var sections = SplitSections(format);
            bool anyFound = false;
            bool makeUpper = true;

            // Inspect first matching suffix to decide target case for the entire format
            Match first = FindScaleSuffixMatch(sections[0]);
            if (first != null)
            {
                string letter = first.Groups["letter"].Value;
                makeUpper = char.IsLower(letter[0]);
            }

            for (int i = 0; i < Math.Min(3, sections.Count); i++)
            {
                string updated = RewriteScaleSuffixStyle(sections[i], toggleCase: true, makeUpper: makeUpper, toggleSpace: false, addSpace: false, out bool matched);
                if (matched)
                {
                    sections[i] = updated;
                    anyFound = true;
                }
            }

            if (!anyFound)
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = "Format has no K/M/B/T scale suffix." };
            }
            string res = JoinSections(sections);
            return new FormatTransformResult { Changed = !string.Equals(res, format, StringComparison.Ordinal), OutputFormat = res };
        }

        /// <summary>
        /// Toggles leading space inside quoted K/M/B/T scale suffixes (e.g. "m" &lt;-&gt; " m", "M" &lt;-&gt; " M") while preserving case.
        /// </summary>
        public static FormatTransformResult ToggleScaleSuffixSpacing(string format)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = "Format has no K/M/B/T scale suffix." };
            }

            var sections = SplitSections(format);
            bool anyFound = false;
            bool addSpace = true;

            Match first = FindScaleSuffixMatch(sections[0]);
            if (first != null)
            {
                addSpace = first.Groups["space"].Value.Length == 0;
            }

            for (int i = 0; i < Math.Min(3, sections.Count); i++)
            {
                string updated = RewriteScaleSuffixStyle(sections[i], toggleCase: false, makeUpper: false, toggleSpace: true, addSpace: addSpace, out bool matched);
                if (matched)
                {
                    sections[i] = updated;
                    anyFound = true;
                }
            }

            if (!anyFound)
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = "Format has no K/M/B/T scale suffix." };
            }
            string res = JoinSections(sections);
            return new FormatTransformResult { Changed = !string.Equals(res, format, StringComparison.Ordinal), OutputFormat = res };
        }

        private static Match FindScaleSuffixMatch(string section)
        {
            FindNumericCoreBounds(section, out int lastDigitIdx, out int afterCommasIdx);
            if (lastDigitIdx < 0 || afterCommasIdx <= lastDigitIdx + 1) return null;
            string tail = section.Substring(afterCommasIdx);
            Match m = ScaleSuffixLiteralRegex.Match(tail);
            return (m.Success && m.Index == 0) ? m : null;
        }

        private static string RewriteScaleSuffixStyle(string section, bool toggleCase, bool makeUpper, bool toggleSpace, bool addSpace, out bool matched)
        {
            matched = false;
            FindNumericCoreBounds(section, out int lastDigitIdx, out int afterCommasIdx);
            if (lastDigitIdx < 0 || afterCommasIdx <= lastDigitIdx + 1) return section;

            string head = section.Substring(0, afterCommasIdx);
            string tail = section.Substring(afterCommasIdx);
            Match m = ScaleSuffixLiteralRegex.Match(tail);
            if (!m.Success || m.Index != 0) return section;

            matched = true;
            string space = m.Groups["space"].Value;
            string letter = m.Groups["letter"].Value;

            if (toggleCase)
            {
                letter = makeUpper ? letter.ToUpperInvariant() : letter.ToLowerInvariant();
            }
            if (toggleSpace)
            {
                space = addSpace ? " " : string.Empty;
            }

            string replacement = $"\"{space}{letter}\"";
            return head + replacement + tail.Substring(m.Length);
        }

        private static int CountScalingCommas(string section)
        {
            FindNumericCoreBounds(section, out int lastDigitIdx, out int afterCommasIdx);
            if (lastDigitIdx < 0) return 0;
            return afterCommasIdx - lastDigitIdx - 1;
        }

        private static void FindNumericCoreBounds(string section, out int lastDigitIdx, out int afterCommasIdx)
        {
            lastDigitIdx = -1;
            afterCommasIdx = -1;
            bool inQuotes = false;
            bool inBrackets = false;
            bool escaped = false;
            for (int i = 0; i < section.Length; i++)
            {
                char ch = section[i];
                if (escaped) { escaped = false; continue; }
                if (ch == '\\' && !inQuotes) { escaped = true; continue; }
                if (ch == '"') { inQuotes = !inQuotes; continue; }
                if (!inQuotes && ch == '[') { inBrackets = true; continue; }
                if (!inQuotes && ch == ']') { inBrackets = false; continue; }
                if (inQuotes || inBrackets) continue;

                if (ch == '0' || ch == '#' || ch == '?')
                {
                    lastDigitIdx = i;
                }
            }
            if (lastDigitIdx < 0) return;

            int j = lastDigitIdx + 1;
            while (j < section.Length && section[j] == ',')
            {
                j++;
            }
            afterCommasIdx = j;
        }

        private static bool HasScaleSuffixLiteral(string section, ScaleUnit unit, out bool usesLongBillionsSuffix)
        {
            usesLongBillionsSuffix = false;
            if (unit == ScaleUnit.None) return false;
            FindNumericCoreBounds(section, out int lastDigitIdx, out int afterCommasIdx);
            if (lastDigitIdx < 0) return false;
            string tail = section.Substring(afterCommasIdx);
            switch (unit)
            {
                case ScaleUnit.Billions:
                {
                    Match bm = BillionsSuffixMatchRegex.Match(tail);
                    if (!bm.Success) return false;
                    usesLongBillionsSuffix = string.Equals(bm.Groups[1].Value, "bn", StringComparison.OrdinalIgnoreCase);
                    return true;
                }
                case ScaleUnit.Thousands:
                    return ThousandsSuffixMatchRegex.IsMatch(tail);
                case ScaleUnit.Millions:
                    return MillionsSuffixMatchRegex.IsMatch(tail);
                case ScaleUnit.Trillions:
                    return TrillionsSuffixMatchRegex.IsMatch(tail);
                default:
                    return false;
            }
        }

        private static string RewriteSectionScale(string section, ScaleUnit targetUnit, bool includeSuffix, bool useLongBillionsSuffix = false)
        {
            FindNumericCoreBounds(section, out int lastDigitIdx, out int afterCommasIdx);
            if (lastDigitIdx < 0) return section;

            string prefix = section.Substring(0, lastDigitIdx + 1);
            string tail = section.Substring(afterCommasIdx);

            // Preserve existing suffix case & spacing preference if one was present
            bool preserveUpper = false;
            bool preserveSpace = false;
            Match existing = ScaleSuffixLiteralRegex.Match(tail);
            if (existing.Success && existing.Index == 0)
            {
                preserveUpper = char.IsUpper(existing.Groups["letter"].Value[0]);
                preserveSpace = existing.Groups["space"].Value.Length > 0;
                tail = tail.Substring(existing.Length);
            }

            string commas = targetUnit == ScaleUnit.None ? string.Empty : new string(',', (int)targetUnit);
            string suffix = (targetUnit != ScaleUnit.None && includeSuffix)
                ? $"\"{GetScaleSuffix(targetUnit, preserveUpper, preserveSpace, useLongBillionsSuffix)}\""
                : string.Empty;

            return prefix + commas + suffix + tail;
        }

        // -------------------------
        // NEGATIVES (Parentheses -> AdjacentMinus -> LeftAlignedMinus -> Parentheses)
        // -------------------------

        public static NegativeStyle DetectNegativeStyle(string format)
        {
            var sections = SplitSections(format);
            if (sections.Count < 2) return NegativeStyle.AdjacentMinus;
            string neg = sections[1];
            if (neg.Contains("\"- \" *") || neg.Contains("\"- \"*") || neg.Contains("-*"))
            {
                return NegativeStyle.LeftAlignedMinus;
            }
            string active = StripLiteralsAndBrackets(neg);
            if (active.Contains("(") && active.Contains(")")) return NegativeStyle.Parentheses;
            return NegativeStyle.AdjacentMinus;
        }

        public static FormatTransformResult ApplyNegativeStyle(string format, NegativeStyle targetStyle)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                string pos = "#,##0.00_)";
                string neg = BuildNegativeSectionFromPositive("#,##0.00", targetStyle);
                return new FormatTransformResult { Changed = true, OutputFormat = $"{pos};{neg};\"-\"_);@_)" };
            }

            var sections = SplitSections(format);
            string posSection = sections[0];
            string baseNeg = sections.Count >= 2 ? sections[1] : posSection;

            Match colorMatch = LeadingColorToken.Match(baseNeg);
            string negPrefixTokens = colorMatch.Success ? colorMatch.Value : string.Empty;
            string negBody = baseNeg.Substring(negPrefixTokens.Length);

            // Preserve leading left-aligned currency prefix outside negative markers if present ("$ " * )
            string leftCurrencyPrefix = string.Empty;
            Match leftCurrMatch = LeftCurrencyPrefixRegex.Match(negBody);
            if (leftCurrMatch.Success && !leftCurrMatch.Value.StartsWith("\"-", StringComparison.Ordinal))
            {
                leftCurrencyPrefix = leftCurrMatch.Groups[1].Value;
                negBody = negBody.Substring(leftCurrencyPrefix.Length);
            }

            negBody = StripNegativeMarkers(negBody);

            // Keep _) padding on positive section
            string cleanPos = posSection.EndsWith("_)", StringComparison.Ordinal) ? posSection : posSection + "_)";

            string newNeg;
            switch (targetStyle)
            {
                case NegativeStyle.Parentheses:
                    newNeg = $"{negPrefixTokens}{leftCurrencyPrefix}({negBody})";
                    break;
                case NegativeStyle.AdjacentMinus:
                    newNeg = $"{negPrefixTokens}{leftCurrencyPrefix}-{negBody}";
                    break;
                case NegativeStyle.LeftAlignedMinus:
                    newNeg = $"{negPrefixTokens}{leftCurrencyPrefix}\"- \" * {negBody}";
                    break;
                default:
                    throw new ArgumentOutOfRangeException(nameof(targetStyle));
            }

            sections[0] = cleanPos;
            if (sections.Count >= 2)
            {
                sections[1] = newNeg;
            }
            else
            {
                sections.Add(newNeg);
            }

            string result = JoinSections(sections);
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        private static string BuildNegativeSectionFromPositive(string posCore, NegativeStyle style)
        {
            switch (style)
            {
                case NegativeStyle.Parentheses: return $"({posCore})";
                case NegativeStyle.AdjacentMinus: return $"-{posCore}";
                case NegativeStyle.LeftAlignedMinus: return $"\"- \" * {posCore}";
                default: return $"-{posCore}";
            }
        }

        private static string StripNegativeMarkers(string negBody)
        {
            string s = negBody.Trim();
            if (s.StartsWith("(", StringComparison.Ordinal) && s.EndsWith(")", StringComparison.Ordinal) && s.Length >= 2)
            {
                s = s.Substring(1, s.Length - 2);
            }
            s = StripQuotedMinusStarRegex.Replace(s, string.Empty);
            s = StripDashStarRegex.Replace(s, string.Empty);
            s = StripLeadingMinusRegex.Replace(s, string.Empty);
            if (s.EndsWith("_)", StringComparison.Ordinal))
            {
                s = s.Substring(0, s.Length - 2);
            }
            return s;
        }

        // -------------------------
        // CURRENCY (Adjacent -> LeftAligned -> None)
        // -------------------------

        public static CurrencyStyle DetectCurrencyStyle(string format)
        {
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                return CurrencyStyle.None;
            }
            var sections = SplitSections(format);
            Match m = CurrencyTokenRegex.Match(sections[0]);
            if (!m.Success) return CurrencyStyle.None;
            if (m.Value.Contains("*")) return CurrencyStyle.LeftAligned;
            return CurrencyStyle.Adjacent;
        }

        public static CurrencyStyle GetNextCurrencyStyle(IEnumerable<string> formats)
        {
            CurrencyStyle first = CurrencyStyle.None;
            bool hasAny = false;
            foreach (string fmt in formats)
            {
                CurrencyStyle style = DetectCurrencyStyle(fmt);
                if (!hasAny)
                {
                    first = style;
                    hasAny = true;
                }
                else if (style != first)
                {
                    return CurrencyStyle.Adjacent;
                }
            }
            if (hasAny)
            {
                if (first == CurrencyStyle.Adjacent) return CurrencyStyle.LeftAligned;
                if (first == CurrencyStyle.LeftAligned) return CurrencyStyle.None;
            }
            return CurrencyStyle.Adjacent;
        }

        public static FormatTransformResult ApplyCurrencyStyle(string format, CurrencyStyle targetStyle, string defaultCurrencySymbol = "$")
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            string symbol = string.IsNullOrWhiteSpace(defaultCurrencySymbol) ? "$" : defaultCurrencySymbol.Trim();
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                if (targetStyle == CurrencyStyle.None)
                {
                    return new FormatTransformResult { Changed = false, OutputFormat = "General" };
                }
                if (targetStyle == CurrencyStyle.LeftAligned)
                {
                    return new FormatTransformResult
                    {
                        Changed = true,
                        OutputFormat = $"\"{symbol} \" * #,##0.00_);\"{symbol} \" * (#,##0.00);\"-\"_);@_)"
                    };
                }
                return new FormatTransformResult
                {
                    Changed = true,
                    OutputFormat = $"\"{symbol}\"#,##0.00_);(\"{symbol}\"#,##0.00);\"-\"_);@_)"
                };
            }

            var sections = SplitSections(format);
            for (int i = 0; i < Math.Min(2, sections.Count); i++)
            {
                sections[i] = RewriteSectionCurrency(sections[i], targetStyle, symbol, isNegativeSection: i == 1);
            }

            string result = JoinSections(sections);
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        private static string RewriteSectionCurrency(string section, CurrencyStyle style, string symbol, bool isNegativeSection)
        {
            string cleaned = CurrencyTokenRegex.Replace(section, string.Empty, 1);
            if (style == CurrencyStyle.None)
            {
                return cleaned;
            }

            if (style == CurrencyStyle.LeftAligned)
            {
                // Place "$ " * right after leading colour token (outside negative parentheses!)
                Match colorMatch = LeadingColorToken.Match(cleaned);
                int idx = colorMatch.Success ? colorMatch.Length : 0;
                return cleaned.Insert(idx, $"\"{symbol} \" * ");
            }

            // Adjacent: place "$" right after leading colour token and optional '(' or minus prefix
            Match lead = AdjacentCurrencyLeadRegex.Match(cleaned);
            int pos = lead.Success ? lead.Length : 0;
            return cleaned.Insert(pos, $"\"{symbol}\"");
        }

        // -------------------------
        // PERCENTAGE (0.00% -> 0% -> 0.0% -> 0.00%; non-percent/General/mixed -> 0.00%)
        // -------------------------

        public static bool IsPercentFormat(string format)
        {
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }
            if (!IsSafeNumericFormat(format, out _))
            {
                return false;
            }
            var sections = SplitSections(format);
            return StripLiteralsAndBrackets(sections[0]).Contains("%");
        }

        public static int GetNextPercentDecimalTarget(IEnumerable<string> currentFormats)
        {
            int? first = null;
            bool any = false;
            foreach (string fmt in currentFormats)
            {
                if (!IsPercentFormat(fmt))
                {
                    return 2;
                }
                int? dp = DetectDecimalPlaces(fmt);
                if (!any)
                {
                    first = dp;
                    any = true;
                }
                else if (dp != first)
                {
                    return 2;
                }
            }
            if (any)
            {
                if (first == 2) return 0;
                if (first == 0) return 1;
                if (first == 1) return 2;
            }
            return 2;
        }

        public static string GetNextPercentLabel(IEnumerable<string> currentFormats)
        {
            int next = GetNextPercentDecimalTarget(currentFormats);
            return next == 0 ? "Percent (0%)" : $"Percent (.{new string('0', next)}%)";
        }

        public static FormatTransformResult ApplyPercentStyle(string format, int decimals)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            string core = decimals == 0 ? "#,##0%" : "#,##0." + new string('0', decimals) + "%";
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                return new FormatTransformResult
                {
                    Changed = true,
                    OutputFormat = $"{core}_);({core});\"-\"_);@_)"
                };
            }

            var initialSections = SplitSections(format);
            if (IsPercentFormat(format))
            {
                if (initialSections.Count >= 2)
                {
                    return SetDecimalPlaces(format, decimals);
                }
                Match colorMatch = LeadingColorToken.Match(initialSections[0]);
                string colorPrefix = colorMatch.Success ? colorMatch.Value : string.Empty;
                string upgraded = $"{colorPrefix}{core}_);({core});\"-\"_);@_)";
                return new FormatTransformResult
                {
                    Changed = !string.Equals(upgraded, format, StringComparison.Ordinal),
                    OutputFormat = upgraded
                };
            }

            // Convert a non-percentage numeric format into percentage in a single split pass
            // while preserving colours, negatives, zeros, and text sections.
            if (initialSections.Count == 1)
            {
                Match colorMatch = LeadingColorToken.Match(initialSections[0]);
                string colorPrefix = colorMatch.Success ? colorMatch.Value : string.Empty;
                string singleResult = $"{colorPrefix}{core}_);({core});\"-\"_);@_)";
                return new FormatTransformResult
                {
                    Changed = !string.Equals(singleResult, format, StringComparison.Ordinal),
                    OutputFormat = singleResult
                };
            }

            for (int i = 0; i < Math.Min(2, initialSections.Count); i++)
            {
                string sec = RewriteSectionCurrency(initialSections[i], CurrencyStyle.None, "$", isNegativeSection: i == 1);
                sec = RewriteSectionScale(sec, ScaleUnit.None, includeSuffix: false);
                sec = RewriteSectionDecimals(sec, decimals);
                initialSections[i] = AppendPercentToSection(sec);
            }
            if (initialSections.Count >= 3 && DetectSectionZeroMode(initialSections[2]) == ZeroDisplayMode.Zero)
            {
                string zSec = RewriteSectionDecimals(initialSections[2], decimals);
                initialSections[2] = AppendPercentToSection(zSec);
            }

            string result = JoinSections(initialSections);
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        private static string AppendPercentToSection(string section)
        {
            if (string.IsNullOrWhiteSpace(section)) return section;
            if (StripLiteralsAndBrackets(section).Contains("%")) return section;
            FindNumericCoreBounds(section, out int lastDigitIdx, out _);
            if (lastDigitIdx < 0) return section;
            return section.Insert(lastDigitIdx + 1, "%");
        }

        // -------------------------
        // ZEROS (0 / Dash / Nil / Blank / Mixed)
        // -------------------------

        public static ZeroDisplayMode DetectZeroMode(IEnumerable<string> formats)
        {
            ZeroDisplayMode first = ZeroDisplayMode.Mixed;
            bool hasAny = false;
            foreach (string fmt in formats)
            {
                ZeroDisplayMode mode = DetectZeroModeSingle(fmt);
                if (!hasAny)
                {
                    first = mode;
                    hasAny = true;
                }
                else if (mode != first)
                {
                    return ZeroDisplayMode.Mixed;
                }
            }
            return hasAny ? first : ZeroDisplayMode.Mixed;
        }

        public static ZeroDisplayMode DetectZeroModeSingle(string format)
        {
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                return ZeroDisplayMode.Zero;
            }
            var sections = SplitSections(format);
            if (sections.Count < 3)
            {
                return ZeroDisplayMode.Zero;
            }
            return DetectSectionZeroMode(sections[2]);
        }

        private static ZeroDisplayMode DetectSectionZeroMode(string zeroSection)
        {
            string trimmed = (zeroSection ?? string.Empty).Trim();
            if (trimmed.Length == 0 || trimmed == "\"\"")
            {
                return ZeroDisplayMode.Blank;
            }
            if (ZeroNilRegex.IsMatch(trimmed))
            {
                return ZeroDisplayMode.Nil;
            }
            if (ZeroDashRegex.IsMatch(trimmed) || trimmed == "-" || trimmed == "\\-")
            {
                return ZeroDisplayMode.Dash;
            }
            string active = StripLiteralsAndBrackets(trimmed);
            if (active.Contains("0") || active.Contains("#"))
            {
                return ZeroDisplayMode.Zero;
            }
            return ZeroDisplayMode.Mixed;
        }

        public static FormatTransformResult SetZeroDisplayMode(string format, ZeroDisplayMode mode)
        {
            if (mode == ZeroDisplayMode.Mixed)
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = "Mixed is read-only; choose 0, Dash, Nil, or Blank." };
            }
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            List<string> sections;
            if (string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase))
            {
                sections = new List<string> { "#,##0.00_)", "(#,##0.00)", "\"-\"_)", "@_)" };
            }
            else
            {
                sections = SplitSections(format);
                if (sections.Count == 1)
                {
                    sections.Add("-" + sections[0]);
                }
                while (sections.Count < 3)
                {
                    sections.Add(sections[0]);
                }
            }

            Match zeroColorMatch = LeadingColorToken.Match(sections[2]);
            string zeroColorPrefix = zeroColorMatch.Success ? zeroColorMatch.Value : string.Empty;

            switch (mode)
            {
                case ZeroDisplayMode.Zero:
                    int dp = DetectDecimalPlaces(sections[0]) ?? 2;
                    string core = dp == 0 ? "#,##0" : "#,##0." + new string('0', dp);
                    sections[2] = zeroColorPrefix + core + "_)";
                    break;
                case ZeroDisplayMode.Dash:
                    sections[2] = zeroColorPrefix + "\"-\"_)";
                    break;
                case ZeroDisplayMode.Nil:
                    sections[2] = zeroColorPrefix + "\"nil\"_)";
                    break;
                case ZeroDisplayMode.Blank:
                    sections[2] = string.Empty;
                    if (sections.Count == 3)
                    {
                        sections.Add("@_)");
                    }
                    break;
            }

            if (sections.Count == 3)
            {
                sections.Add("@_)");
            }

            string result = JoinSections(sections);
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        // -------------------------
        // DEBIT / CREDIT LABELS & MOVEMENT ARROWS
        // -------------------------

        public static DebitCreditStyle DetectDebitCreditStyle(string format)
        {
            var sections = SplitSections(format);
            if (sections.Count < 2) return DebitCreditStyle.Off;
            string pos = sections[0];
            bool posDr = pos.IndexOf("\"DR", StringComparison.OrdinalIgnoreCase) >= 0 || pos.IndexOf(" DR\"", StringComparison.OrdinalIgnoreCase) >= 0;
            bool posCr = pos.IndexOf("\"CR", StringComparison.OrdinalIgnoreCase) >= 0 || pos.IndexOf(" CR\"", StringComparison.OrdinalIgnoreCase) >= 0;
            if (!posDr && !posCr) return DebitCreditStyle.Off;
            bool leftAligned = pos.Contains("\" *") || pos.Contains("\"*");
            if (posDr) return leftAligned ? DebitCreditStyle.LeftAlignedDrCr : DebitCreditStyle.AdjacentDrCr;
            return leftAligned ? DebitCreditStyle.LeftAlignedCrDr : DebitCreditStyle.AdjacentCrDr;
        }

        public static DebitCreditStyle NextDebitCreditStyle(DebitCreditStyle current)
        {
            switch (current)
            {
                case DebitCreditStyle.Off: return DebitCreditStyle.AdjacentDrCr;
                case DebitCreditStyle.AdjacentDrCr: return DebitCreditStyle.AdjacentCrDr;
                case DebitCreditStyle.AdjacentCrDr: return DebitCreditStyle.LeftAlignedDrCr;
                case DebitCreditStyle.LeftAlignedDrCr: return DebitCreditStyle.LeftAlignedCrDr;
                case DebitCreditStyle.LeftAlignedCrDr: return DebitCreditStyle.Off;
                default: return DebitCreditStyle.AdjacentDrCr;
            }
        }

        public static FormatTransformResult ApplyDebitCreditStyle(string format, DebitCreditStyle target)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            var sections = string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase)
                ? new List<string> { "#,##0.00_)", "(#,##0.00)", "\"-\"_)", "@_)" }
                : SplitSections(format);

            string posPrefix = LeadingColorToken.Match(sections[0]).Value;
            string negPrefix = sections.Count >= 2 ? LeadingColorToken.Match(sections[1]).Value : posPrefix;
            string posCore = StripDrCrAndArrows(sections[0].Substring(posPrefix.Length));
            if (!posCore.EndsWith("_)", StringComparison.Ordinal)) posCore += "_)";
            string negInner = sections.Count >= 2 ? StripNegativeMarkers(StripDrCrAndArrows(sections[1].Substring(negPrefix.Length))) : posCore.Substring(0, posCore.Length - 2);
            string zeroSec = sections.Count >= 3 ? sections[2] : "\"-\"_)";
            string textSec = sections.Count >= 4 ? sections[3] : "@_)";

            string newPos;
            string newNeg;
            switch (target)
            {
                case DebitCreditStyle.AdjacentDrCr:
                    newPos = $"\"DR \" {posCore}";
                    newNeg = $"\"CR \" ({negInner})";
                    break;
                case DebitCreditStyle.AdjacentCrDr:
                    newPos = $"\"CR \" {posCore}";
                    newNeg = $"\"DR \" ({negInner})";
                    break;
                case DebitCreditStyle.LeftAlignedDrCr:
                    newPos = $"\"DR \" * {posCore}";
                    newNeg = $"\"CR \" * ({negInner})";
                    break;
                case DebitCreditStyle.LeftAlignedCrDr:
                    newPos = $"\"CR \" * {posCore}";
                    newNeg = $"\"DR \" * ({negInner})";
                    break;
                case DebitCreditStyle.Off:
                default:
                    newPos = posCore;
                    newNeg = $"({negInner})";
                    break;
            }

            string result = JoinSections(new[] { posPrefix + newPos, negPrefix + newNeg, zeroSec, textSec });
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        public static MovementArrowStyle DetectMovementArrowStyle(string format)
        {
            var sections = SplitSections(format);
            if (sections.Count < 2) return MovementArrowStyle.Off;
            string pos = sections[0];
            bool posUp = pos.Contains("↑") || pos.Contains("▲");
            bool posDown = pos.Contains("↓") || pos.Contains("▼");
            if (!posUp && !posDown) return MovementArrowStyle.Off;
            bool leftAligned = pos.Contains("\" *") || pos.Contains("\"*");
            if (posUp) return leftAligned ? MovementArrowStyle.LeftAlignedUpDown : MovementArrowStyle.AdjacentUpDown;
            return leftAligned ? MovementArrowStyle.LeftAlignedDownUp : MovementArrowStyle.AdjacentDownUp;
        }

        public static MovementArrowStyle NextMovementArrowStyle(MovementArrowStyle current)
        {
            switch (current)
            {
                case MovementArrowStyle.Off: return MovementArrowStyle.AdjacentUpDown;
                case MovementArrowStyle.AdjacentUpDown: return MovementArrowStyle.LeftAlignedUpDown;
                case MovementArrowStyle.LeftAlignedUpDown: return MovementArrowStyle.AdjacentDownUp;
                case MovementArrowStyle.AdjacentDownUp: return MovementArrowStyle.LeftAlignedDownUp;
                case MovementArrowStyle.LeftAlignedDownUp: return MovementArrowStyle.Off;
                default: return MovementArrowStyle.AdjacentUpDown;
            }
        }

        public static FormatTransformResult ApplyMovementArrowStyle(string format, MovementArrowStyle target)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }

            var sections = string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase)
                ? new List<string> { "#,##0.00_)", "(#,##0.00)", "\"-\"_)", "@_)" }
                : SplitSections(format);

            string posPrefix = LeadingColorToken.Match(sections[0]).Value;
            string negPrefix = sections.Count >= 2 ? LeadingColorToken.Match(sections[1]).Value : posPrefix;
            string posCore = StripDrCrAndArrows(sections[0].Substring(posPrefix.Length));
            if (!posCore.EndsWith("_)", StringComparison.Ordinal)) posCore += "_)";
            string negInner = sections.Count >= 2 ? StripNegativeMarkers(StripDrCrAndArrows(sections[1].Substring(negPrefix.Length))) : posCore.Substring(0, posCore.Length - 2);
            string zeroSec = sections.Count >= 3 ? sections[2] : "\"-\"_)";
            string textSec = sections.Count >= 4 ? sections[3] : "@_)";

            string newPos;
            string newNeg;
            switch (target)
            {
                case MovementArrowStyle.AdjacentUpDown:
                    newPos = $"\"↑ \" {posCore}";
                    newNeg = $"\"↓ \" ({negInner})";
                    break;
                case MovementArrowStyle.LeftAlignedUpDown:
                    newPos = $"\"↑ \" * {posCore}";
                    newNeg = $"\"↓ \" * ({negInner})";
                    break;
                case MovementArrowStyle.AdjacentDownUp:
                    newPos = $"\"↓ \" {posCore}";
                    newNeg = $"\"↑ \" ({negInner})";
                    break;
                case MovementArrowStyle.LeftAlignedDownUp:
                    newPos = $"\"↓ \" * {posCore}";
                    newNeg = $"\"↑ \" * ({negInner})";
                    break;
                case MovementArrowStyle.Off:
                default:
                    newPos = posCore;
                    newNeg = $"({negInner})";
                    break;
            }

            string result = JoinSections(new[] { posPrefix + newPos, negPrefix + newNeg, zeroSec, textSec });
            return new FormatTransformResult
            {
                Changed = !string.Equals(result, format, StringComparison.Ordinal),
                OutputFormat = result
            };
        }

        // -------------------------
        // BASIS POINTS (Display + Bidirectional Formula Conversion)
        // -------------------------

        public static bool IsBasisPointsFormat(string format)
        {
            if (string.IsNullOrWhiteSpace(format)) return false;
            var sections = SplitSections(format);
            return sections[0].IndexOf("bps", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        public static FormatTransformResult ApplyBasisPointsDisplaySuffix(string format)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }
            int dp = DetectDecimalPlaces(format) ?? 2;
            string core = dp == 0 ? "#,##0" : "#,##0." + new string('0', dp);
            return BuildBasisPointFormat(format, core + "\" bps\"");
        }

        public static FormatTransformResult RemoveBasisPointsDisplaySuffix(string format)
        {
            if (!IsSafeNumericFormat(format, out string skipReason))
            {
                return new FormatTransformResult { Skipped = true, OutputFormat = format, Reason = skipReason };
            }
            int dp = DetectDecimalPlaces(format) ?? 2;
            string core = dp == 0 ? "0%" : "0." + new string('0', dp) + "%";
            return BuildBasisPointFormat(format, core);
        }

        private static FormatTransformResult BuildBasisPointFormat(string format, string numericCore)
        {
            bool general = string.IsNullOrWhiteSpace(format) || string.Equals(format.Trim(), "General", StringComparison.OrdinalIgnoreCase);
            var sections = SplitSections(general ? DefaultFinanceFormat : format);
            string positiveColor = LeadingColorToken.Match(sections[0]).Value;
            string negativeColor = sections.Count >= 2 ? LeadingColorToken.Match(sections[1]).Value : positiveColor;
            NegativeStyle style = general ? NegativeStyle.Parentheses : DetectNegativeStyle(format);
            string result = JoinSections(new[] {
                positiveColor + numericCore + "_)",
                negativeColor + BuildNegativeSectionFromPositive(numericCore, style),
                sections.Count >= 3 ? sections[2] : "\"-\"_)",
                sections.Count >= 4 ? sections[3] : "@_)"
            });
            return new FormatTransformResult { Changed = result != format, OutputFormat = result };
        }

        /// <summary>
        /// Extracts an explicit currency symbol/code from an Excel number format section (e.g. €, £, ¥, AUD, USD),
        /// falling back to <paramref name="defaultSymbol"/> when none is explicitly embedded.
        /// </summary>
        public static string ExtractCurrencySymbol(string format, string defaultSymbol)
        {
            string fallback = string.IsNullOrWhiteSpace(defaultSymbol) ? "$" : defaultSymbol;
            if (string.IsNullOrWhiteSpace(format)) return fallback;
            var sections = SplitSections(format);
            string pos = sections.Count > 0 ? sections[0] : format;

            // Check [$€-...] or [$£-...] or [$AUD-...] locale currency tokens first
            Match bracketCurr = BracketCurrencyRegex.Match(pos);
            if (bracketCurr.Success)
            {
                string sym = bracketCurr.Groups["sym"].Value.Trim();
                if (sym.Length > 0) return sym;
            }
            // Check quoted currency symbols/codes like "€ ", "£", "AUD ", "USD ", "$ "
            Match quotedCurr = QuotedCurrencyRegex.Match(pos);
            if (quotedCurr.Success)
            {
                string sym = quotedCurr.Groups["sym"].Value.Trim();
                if (sym.Length > 0) return sym.Length >= 3 ? sym + " " : sym;
            }
            // Check bare currency characters outside quotes/brackets
            string stripped = StripLiteralsAndBrackets(pos);
            if (stripped.IndexOf('€') >= 0) return "€";
            if (stripped.IndexOf('£') >= 0) return "£";
            if (stripped.IndexOf('¥') >= 0) return "¥";
            if (stripped.IndexOf('$') >= 0) return "$";
            return fallback;
        }

        private static bool TryUnwrapOuterBasisPointsFactor(string trimmedFormula, char expectedOp, out string inner)
        {
            inner = null;
            if (string.IsNullOrEmpty(trimmedFormula) || trimmedFormula.Length < 10) return false;
            if (trimmedFormula[0] != '=' || trimmedFormula[1] != '(') return false;

            // Walk balanced parentheses starting at index 1 to find the matching ')' of the leading '('
            int depth = 0;
            bool inQuotes = false;
            int closeIdx = -1;
            for (int i = 1; i < trimmedFormula.Length; i++)
            {
                char ch = trimmedFormula[i];
                if (ch == '"')
                {
                    if (inQuotes && i + 1 < trimmedFormula.Length && trimmedFormula[i + 1] == '"') { i++; continue; }
                    inQuotes = !inQuotes;
                    continue;
                }
                if (inQuotes) continue;
                if (ch == '(') depth++;
                else if (ch == ')')
                {
                    depth--;
                    if (depth == 0)
                    {
                        closeIdx = i;
                        break;
                    }
                }
            }
            if (closeIdx <= 2) return false;

            // Suffix after the matching ')' must be strictly: <ws> <expectedOp> <ws> (_BasisPoint | 10000)
            string suffix = trimmedFormula.Substring(closeIdx + 1).Trim();
            if (suffix.Length < 2 || suffix[0] != expectedOp) return false;
            string factor = suffix.Substring(1).Trim();
            if (!string.Equals(factor, "_BasisPoint", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(factor, "10000", StringComparison.Ordinal))
            {
                return false;
            }
            inner = trimmedFormula.Substring(2, closeIdx - 2).Trim();
            return inner.Length > 0;
        }

        public static string ConvertFormulaToBasisPoints(string formula, bool useBasisPointConstant)
        {
            return ConvertFormulaToBasisPoints(formula, useBasisPointConstant, out _);
        }

        public static string ConvertFormulaToBasisPoints(string formula, bool useBasisPointConstant, out bool alreadyWrapped)
        {
            if (string.IsNullOrWhiteSpace(formula) || !formula.StartsWith("=", StringComparison.Ordinal))
            {
                throw new ArgumentException("Formula must begin with '='.", nameof(formula));
            }
            string trimmed = formula.Trim();
            if (TryUnwrapOuterBasisPointsFactor(trimmed, '*', out _))
            {
                alreadyWrapped = true;
                return trimmed;
            }
            alreadyWrapped = false;
            if (TryUnwrapOuterBasisPointsFactor(trimmed, '/', out string inner))
            {
                return "=" + inner;
            }
            string expr = trimmed.Substring(1).Trim();
            string factor = useBasisPointConstant ? "_BasisPoint" : "10000";
            return $"=({expr})*{factor}";
        }

        public static string ConvertFormulaFromBasisPoints(string formula, bool useBasisPointConstant, out bool alreadyWrapped)
        {
            if (string.IsNullOrWhiteSpace(formula) || !formula.StartsWith("=", StringComparison.Ordinal))
            {
                throw new ArgumentException("Formula must begin with '='.", nameof(formula));
            }
            string trimmed = formula.Trim();
            if (TryUnwrapOuterBasisPointsFactor(trimmed, '/', out _))
            {
                alreadyWrapped = true;
                return trimmed;
            }
            alreadyWrapped = false;
            if (TryUnwrapOuterBasisPointsFactor(trimmed, '*', out string inner))
            {
                return "=" + inner;
            }
            string expr = trimmed.Substring(1).Trim();
            string factor = useBasisPointConstant ? "_BasisPoint" : "10000";
            return $"=({expr})/{factor}";
        }

        private static string StripDrCrAndArrows(string section)
        {
            string s = section;
            s = StripDrCrStarRegex.Replace(s, string.Empty);
            s = StripDrCrRightRegex.Replace(s, string.Empty);
            s = StripDrCrLeftRegex.Replace(s, string.Empty);
            s = StripArrowStarRegex.Replace(s, string.Empty);
            s = StripArrowPlainRegex.Replace(s, string.Empty);
            return s.Trim();
        }
    }
}
