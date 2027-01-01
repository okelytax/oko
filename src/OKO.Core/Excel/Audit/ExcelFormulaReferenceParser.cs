using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace OKO.Core.Excel.Audit
{
    public sealed class ParsedReference
    {
        public string ExternalWorkbook { get; set; } = string.Empty;
        public string SheetName { get; set; } = string.Empty;      // empty = current sheet
        public string EndSheetName { get; set; } = string.Empty;   // non-empty for 3D refs like Jan:Dec!A1
        public string DefinedName { get; set; } = string.Empty;    // non-empty for Sheet1!LocalName or [Book]!GlobalName
        public int StartRow { get; set; }
        public int StartCol { get; set; }
        public int EndRow { get; set; }
        public int EndCol { get; set; }
        public bool IsWholeColumn { get; set; }
        public bool IsWholeRow { get; set; }
        public bool IsSpillRange { get; set; }
        public string RawText { get; set; } = string.Empty;
        public string EnclosingFunction { get; set; } = string.Empty;
        public int ArgumentIndex { get; set; }
        public bool IsExternal => !string.IsNullOrEmpty(ExternalWorkbook);
    }

    public sealed class ParsedFunctionCall
    {
        public string Name { get; set; } = string.Empty;
        public int ArgumentCount { get; set; }
        public int NestingDepth { get; set; }
        public int IfNestingDepth { get; set; }
        public string LookupMatchArgText { get; set; } = string.Empty; // Tiny trimmed 3rd/4th arg for MATCH/VLOOKUP/HLOOKUP
        public int FirstArgFunctionCount { get; set; }                 // Direct/nested functions inside 1st argument (for IFERROR)
        public bool FirstArgHasLookup { get; set; }
        public bool FirstArgHasErrorLiteral { get; set; }
    }

    public sealed class ParsedNumericLiteral
    {
        public double Value { get; set; }
        public string RawText { get; set; } = string.Empty;
        public string EnclosingFunction { get; set; } = string.Empty;
        public int ArgumentIndex { get; set; }
        public bool IsStructuralArgument { get; set; }
    }

    public sealed class ParsedFormulaInfo
    {
        public string Formula { get; set; } = string.Empty;
        public List<ParsedReference> References { get; set; } = new List<ParsedReference>();
        public List<ParsedFunctionCall> Functions { get; set; } = new List<ParsedFunctionCall>();
        public List<ParsedNumericLiteral> NumericLiterals { get; set; } = new List<ParsedNumericLiteral>();
        public List<string> Identifiers { get; set; } = new List<string>();
        public List<string> LiteralErrors { get; set; } = new List<string>();
        public int MaxIfNestingDepth { get; set; }
        public bool HasExternalLink { get; set; }
    }

    /// <summary>
    /// Pure clean-room Excel formula lexer, reference extractor, LET/LAMBDA lexical scope tracker,
    /// structural-argument classifier, A1/R1C1 coordinate converter, shared-formula coordinate shifter,
    /// and contiguous rectangular range bundler. Zero Office COM or third-party dependencies.
    /// </summary>
    public static class ExcelFormulaReferenceParser
    {
        public const int MaxExcelRows = 1048576;
        public const int MaxExcelCols = 16384;
        private const int MaxParsedFormulaChars = 32768;
        private const int MaxNestingDepth = 128;
        private const int MaxM365NormalizeDepth = 64;

        private static readonly string[] SortedErrorLiterals =
        {
            "#GETTING_DATA", "#UNKNOWN!", "#BLOCKED!", "#CONNECT!", "#DIV/0!",
            "#VALUE!", "#SPILL!", "#FIELD!", "#NAME?", "#NULL!", "#CALC!", "#REF!", "#NUM!", "#N/A"
        };

        private static readonly HashSet<string> ErrorLiterals = new HashSet<string>(SortedErrorLiterals, StringComparer.OrdinalIgnoreCase);

        private static readonly HashSet<string> LookupFunctionNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "VLOOKUP", "HLOOKUP", "XLOOKUP", "LOOKUP", "INDEX", "MATCH", "XMATCH"
        };

        public static bool IsExactErrorLiteral(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            return ErrorLiterals.Contains(text.Trim());
        }

        public static bool NeedsSheetQuoting(string sheetName)
        {
            if (string.IsNullOrEmpty(sheetName)) return false;
            if (string.Equals(sheetName, "TRUE", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(sheetName, "FALSE", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(sheetName, "R", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(sheetName, "C", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
            if (char.IsDigit(sheetName[0]) || sheetName[0] == '.') return true;
            for (int i = 0; i < sheetName.Length; i++)
            {
                char c = sheetName[i];
                bool ok = (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_' || c == '.';
                if (!ok) return true;
            }
            // Quote sheet names that collide with valid A1 cell addresses (e.g. FY26, Q1) or R1C1 syntax
            if (TryParseCellAddress(sheetName, out _, out _, out _, out _)) return true;
            return false;
        }

        public static string FormatSheetPrefix(string sheetName)
        {
            if (string.IsNullOrEmpty(sheetName)) return string.Empty;
            if (!NeedsSheetQuoting(sheetName)) return sheetName;
            return "'" + sheetName.Replace("'", "''") + "'";
        }

        private static readonly string[] CachedColumnLetters = BuildColumnLetterCache();

        private static string[] BuildColumnLetterCache()
        {
            // Cache columns 1..702 (A..ZZ) once for zero-allocation hot-loop formatting
            var arr = new string[703];
            arr[0] = "A";
            for (int col = 1; col <= 702; col++)
            {
                int n = col - 1;
                arr[col] = n < 26
                    ? ((char)('A' + n)).ToString()
                    : new string(new[] { (char)('A' + (n / 26) - 1), (char)('A' + (n % 26)) });
            }
            return arr;
        }

        public static string ColumnIndexToLetters(int col)
        {
            if (col < 1) return "A";
            if (col < CachedColumnLetters.Length) return CachedColumnLetters[col];
            char[] buf = new char[3];
            int idx = 3;
            int n = col;
            while (n > 0 && idx > 0)
            {
                n--;
                buf[--idx] = (char)('A' + (n % 26));
                n /= 26;
            }
            return new string(buf, idx, 3 - idx);
        }

        public static int ColumnLettersToIndex(string letters)
        {
            if (string.IsNullOrEmpty(letters) || letters.Length > 3) return 0;
            int col = 0;
            for (int i = 0; i < letters.Length; i++)
            {
                char c = char.ToUpperInvariant(letters[i]);
                if (c < 'A' || c > 'Z') return 0;
                col = col * 26 + (c - 'A' + 1);
            }
            return col <= MaxExcelCols ? col : 0;
        }

        public static string FormatCellAddress(int row, int col)
        {
            return ColumnIndexToLetters(col) + row.ToString(CultureInfo.InvariantCulture);
        }

        public static string FormatRangeAddress(int startRow, int startCol, int endRow, int endCol)
        {
            int r1 = Math.Min(startRow, endRow);
            int r2 = Math.Max(startRow, endRow);
            int c1 = Math.Min(startCol, endCol);
            int c2 = Math.Max(startCol, endCol);
            string a = FormatCellAddress(r1, c1);
            if (r1 == r2 && c1 == c2) return a;
            return a + ":" + FormatCellAddress(r2, c2);
        }

        public static bool TryParseCellAddress(string token, out int row, out int col, out bool absRow, out bool absCol)
        {
            row = 0;
            col = 0;
            absRow = false;
            absCol = false;
            if (string.IsNullOrWhiteSpace(token)) return false;

            int i = 0;
            int len = token.Length;
            if (token[i] == '$') { absCol = true; i++; }
            int colStart = i;
            while (i < len && IsAsciiLetter(token[i])) i++;
            int colLen = i - colStart;
            if (colLen < 1 || colLen > 3) return false;

            if (i < len && token[i] == '$') { absRow = true; i++; }
            int rowStart = i;
            if (rowStart >= len || token[rowStart] == '0') return false; // Excel forbids leading zeros (Q01/M01 are Defined Names!)
            while (i < len && token[i] >= '0' && token[i] <= '9') i++;
            if (i != len || i == rowStart || (i - rowStart) > 7) return false;

            int colVal = 0;
            for (int k = colStart; k < colStart + colLen; k++)
            {
                char ch = token[k];
                int d = (ch >= 'a' && ch <= 'z') ? (ch - 'a' + 1) : (ch - 'A' + 1);
                colVal = colVal * 26 + d;
            }
            if (colVal < 1 || colVal > MaxExcelCols) return false;

            int rowVal = 0;
            for (int k = rowStart; k < len; k++)
            {
                rowVal = rowVal * 10 + (token[k] - '0');
            }
            if (rowVal < 1 || rowVal > MaxExcelRows) return false;
            col = colVal;
            row = rowVal;
            return true;
        }

        public static bool TryParseSimpleRange(string a1Range, out int startRow, out int startCol, out int endRow, out int endCol)
        {
            startRow = startCol = endRow = endCol = 0;
            if (string.IsNullOrWhiteSpace(a1Range)) return false;
            string clean = a1Range.Trim();
            int bang = clean.LastIndexOf('!');
            if (bang >= 0) clean = clean.Substring(bang + 1);
            int colon = clean.IndexOf(':');
            if (colon < 0)
            {
                if (!TryParseCellAddress(clean, out startRow, out startCol, out _, out _)) return false;
                endRow = startRow;
                endCol = startCol;
                return true;
            }
            if (clean.IndexOf(':', colon + 1) >= 0) return false;
            string left = clean.Substring(0, colon);
            string right = clean.Substring(colon + 1);
            if (!TryParseCellAddress(left, out startRow, out startCol, out _, out _) ||
                !TryParseCellAddress(right, out endRow, out endCol, out _, out _))
            {
                return false;
            }
            if (startRow > endRow) { int t = startRow; startRow = endRow; endRow = t; }
            if (startCol > endCol) { int t = startCol; startCol = endCol; endCol = t; }
            return true;
        }

        /// <summary>
        /// Strips Excel future-function (<c>_xlfn.</c>, <c>_xlfn._xlws.</c>) prefixes strictly OUTSIDE string literals.
        /// Optionally strips <c>_xlpm.</c> parameter prefixes too.
        /// </summary>
        public static string StripXlfnOutsideStrings(string formula, bool stripXlpm = true)
        {
            if (string.IsNullOrEmpty(formula) || formula.IndexOf("_xl", StringComparison.OrdinalIgnoreCase) < 0)
            {
                return formula ?? string.Empty;
            }

            var sb = new StringBuilder(formula.Length);
            bool inQuotes = false;
            int i = 0;
            int len = formula.Length;
            while (i < len)
            {
                char c = formula[i];
                if (c == '"')
                {
                    inQuotes = !inQuotes;
                    sb.Append(c);
                    i++;
                    continue;
                }
                if (!inQuotes)
                {
                    if (StartsWithIgnoreCaseAt(formula, i, "_xlfn._xlws."))
                    {
                        i += 12;
                        continue;
                    }
                    if (StartsWithIgnoreCaseAt(formula, i, "_xlfn."))
                    {
                        i += 6;
                        continue;
                    }
                    if (stripXlpm && StartsWithIgnoreCaseAt(formula, i, "_xlpm."))
                    {
                        i += 6;
                        continue;
                    }
                }
                sb.Append(c);
                i++;
            }
            return sb.ToString();
        }

        /// <summary>
        /// Converts an A1 formula into a canonical R1C1 signature relative to (<paramref name="originRow"/>, <paramref name="originCol"/>).
        /// Preserves scientific notation (<c>1E6</c>), leading-zero names (<c>Q01</c>), prefixed names (<c>_Q1</c>),
        /// 3D sheet spans (<c>Q1:Q4!B2</c>), structured table references with apostrophes, and converts whole-column (<c>B:B</c>) &amp; whole-row (<c>2:2</c>) ranges.
        /// </summary>
        public static string ConvertA1FormulaToR1C1(string formula, int originRow, int originCol)
        {
            if (string.IsNullOrWhiteSpace(formula) || !formula.StartsWith("=", StringComparison.Ordinal))
            {
                return formula ?? string.Empty;
            }
            string clean = StripXlfnOutsideStrings(formula, stripXlpm: true);
            return TransformA1Formula(clean, (kind, r1, c1, absR1, absC1, r2, c2, absR2, absC2) =>
            {
                if (kind == RefTransformKind.Cell)
                {
                    return FormatR1C1Coord(r1, absR1, originRow, 'R') + FormatR1C1Coord(c1, absC1, originCol, 'C');
                }
                if (kind == RefTransformKind.WholeCol)
                {
                    return FormatR1C1Coord(c1, absC1, originCol, 'C') + ":" + FormatR1C1Coord(c2, absC2, originCol, 'C');
                }
                return FormatR1C1Coord(r1, absR1, originRow, 'R') + ":" + FormatR1C1Coord(r2, absR2, originRow, 'R');
            });
        }

        /// <summary>
        /// Shifts relative A1 cell, whole-column, and whole-row references in a shared Open XML master formula
        /// by (<paramref name="rowDelta"/>, <paramref name="colDelta"/>) without corrupting scientific notation,
        /// defined names, 3D sheet spans, or structured table references.
        /// </summary>
        public static string ShiftA1Formula(string formula, int rowDelta, int colDelta)
        {
            if (string.IsNullOrWhiteSpace(formula) || (rowDelta == 0 && colDelta == 0))
            {
                return formula ?? string.Empty;
            }
            bool hadEquals = formula.StartsWith("=", StringComparison.Ordinal);
            string input = hadEquals ? formula : "=" + formula;
            string shifted = TransformA1Formula(input, (kind, r1, c1, absR1, absC1, r2, c2, absR2, absC2) =>
            {
                if (kind == RefTransformKind.Cell)
                {
                    int nr = absR1 ? r1 : ClampRow(r1 + rowDelta);
                    int nc = absC1 ? c1 : ClampCol(c1 + colDelta);
                    return (absC1 ? "$" : string.Empty) + ColumnIndexToLetters(nc) + (absR1 ? "$" : string.Empty) + nr.ToString(CultureInfo.InvariantCulture);
                }
                if (kind == RefTransformKind.WholeCol)
                {
                    int nc1 = absC1 ? c1 : ClampCol(c1 + colDelta);
                    int nc2 = absC2 ? c2 : ClampCol(c2 + colDelta);
                    return (absC1 ? "$" : string.Empty) + ColumnIndexToLetters(nc1) + ":" + (absC2 ? "$" : string.Empty) + ColumnIndexToLetters(nc2);
                }
                int nr1 = absR1 ? r1 : ClampRow(r1 + rowDelta);
                int nr2 = absR2 ? r2 : ClampRow(r2 + rowDelta);
                return (absR1 ? "$" : string.Empty) + nr1.ToString(CultureInfo.InvariantCulture) + ":" + (absR2 ? "$" : string.Empty) + nr2.ToString(CultureInfo.InvariantCulture);
            });
            return hadEquals ? shifted : shifted.Substring(1);
        }

        /// <summary>
        /// Projects cell, whole-column, and whole-row references in a baseline formula through matched
        /// row/column coordinate maps (including shifted <c>$</c>-absolute anchors across same-sheet and cross-sheet refs)
        /// so <see cref="WorkbookDiffEngine"/> can distinguish genuine logic edits from pure coordinate shifts.
        /// </summary>
        public static string ProjectFormulaThroughMaps(
            string formula,
            string currentSheetName,
            Func<string, int, int?> mapRow,
            Func<string, int, int?> mapCol)
        {
            if (string.IsNullOrWhiteSpace(formula) || !formula.StartsWith("=", StringComparison.Ordinal))
            {
                return formula ?? string.Empty;
            }
            string clean = StripXlfnOutsideStrings(formula, stripXlpm: true);
            return TransformA1FormulaWithSheet(clean, currentSheetName, (targetSheet, isExternal, is3D, kind, r1, c1, absR1, absC1, r2, c2, absR2, absC2) =>
            {
                if (isExternal || is3D) return null; // keep verbatim
                string sh = string.IsNullOrEmpty(targetSheet) ? currentSheetName : targetSheet;
                if (kind == RefTransformKind.Cell)
                {
                    int nr = mapRow(sh, r1) ?? r1;
                    int nc = mapCol(sh, c1) ?? c1;
                    return (absC1 ? "$" : string.Empty) + ColumnIndexToLetters(nc) + (absR1 ? "$" : string.Empty) + nr.ToString(CultureInfo.InvariantCulture);
                }
                if (kind == RefTransformKind.WholeCol)
                {
                    int nc1 = mapCol(sh, c1) ?? c1;
                    int nc2 = mapCol(sh, c2) ?? c2;
                    return (absC1 ? "$" : string.Empty) + ColumnIndexToLetters(nc1) + ":" + (absC2 ? "$" : string.Empty) + ColumnIndexToLetters(nc2);
                }
                int nr1 = mapRow(sh, r1) ?? r1;
                int nr2 = mapRow(sh, r2) ?? r2;
                return (absR1 ? "$" : string.Empty) + nr1.ToString(CultureInfo.InvariantCulture) + ":" + (absR2 ? "$" : string.Empty) + nr2.ToString(CultureInfo.InvariantCulture);
            });
        }

        /// <summary>
        /// Rewrites Open XML M365 operator functions outside string literals to match live Excel COM <c>Formula2</c>:
        /// <c>_xlfn.ANCHORARRAY(arg)</c> -&gt; <c>arg#</c> and <c>_xlfn.SINGLE(arg)</c> -&gt; <c>@arg</c>.
        /// </summary>
        public static string NormalizeM365OperatorsOutsideStrings(string formula)
        {
            return NormalizeM365OperatorsOutsideStringsCore(formula, 0);
        }

        private static string NormalizeM365OperatorsOutsideStringsCore(string formula, int depth)
        {
            if (string.IsNullOrEmpty(formula) || depth >= MaxM365NormalizeDepth ||
                (formula.IndexOf("ANCHORARRAY", StringComparison.OrdinalIgnoreCase) < 0 &&
                 formula.IndexOf("SINGLE", StringComparison.OrdinalIgnoreCase) < 0))
            {
                return formula ?? string.Empty;
            }

            var sb = new StringBuilder(formula.Length);
            bool inQuotes = false;
            int i = 0;
            int len = formula.Length;
            while (i < len)
            {
                char c = formula[i];
                if (c == '"')
                {
                    inQuotes = !inQuotes;
                    sb.Append(c);
                    i++;
                    continue;
                }
                if (!inQuotes)
                {
                    bool prevIsIdent = i > 0 && (char.IsLetterOrDigit(formula[i - 1]) || formula[i - 1] == '_' || formula[i - 1] == '.');
                    if (!prevIsIdent)
                    {
                        if (TryMatchCallPrefix(formula, i, "_xlfn.ANCHORARRAY(", out int argStart) ||
                            TryMatchCallPrefix(formula, i, "ANCHORARRAY(", out argStart))
                        {
                            int closeIdx = FindMatchingCloseParen(formula, argStart - 1);
                            if (closeIdx > argStart)
                            {
                                string inner = NormalizeM365OperatorsOutsideStringsCore(formula.Substring(argStart, closeIdx - argStart).Trim(), depth + 1);
                                sb.Append(inner).Append('#');
                                i = closeIdx + 1;
                                continue;
                            }
                        }
                        if (TryMatchCallPrefix(formula, i, "_xlfn.SINGLE(", out argStart) ||
                            TryMatchCallPrefix(formula, i, "SINGLE(", out argStart))
                        {
                            int closeIdx = FindMatchingCloseParen(formula, argStart - 1);
                            if (closeIdx > argStart)
                            {
                                string inner = NormalizeM365OperatorsOutsideStringsCore(formula.Substring(argStart, closeIdx - argStart).Trim(), depth + 1);
                                sb.Append('@').Append(inner);
                                i = closeIdx + 1;
                                continue;
                            }
                        }
                    }
                }
                sb.Append(c);
                i++;
            }
            return sb.ToString();
        }

        private static bool TryMatchCallPrefix(string formula, int start, string prefix, out int argStart)
        {
            argStart = -1;
            if (!StartsWithIgnoreCaseAt(formula, start, prefix)) return false;
            argStart = start + prefix.Length;
            return true;
        }

        private static int FindMatchingCloseParen(string formula, int openParenIndex)
        {
            int depth = 0;
            bool inQuotes = false;
            bool inSingle = false;
            int bracketDepth = 0;
            for (int i = openParenIndex; i < formula.Length; i++)
            {
                char c = formula[i];
                if (c == '"' && !inSingle && bracketDepth == 0)
                {
                    inQuotes = !inQuotes;
                    continue;
                }
                if (inQuotes) continue;
                if (c == '\'' && bracketDepth == 0)
                {
                    if (inSingle && i + 1 < formula.Length && formula[i + 1] == '\'') { i++; continue; }
                    inSingle = !inSingle;
                    continue;
                }
                if (inSingle) continue;
                if (c == '[') { bracketDepth++; continue; }
                if (c == ']' && bracketDepth > 0) { bracketDepth--; continue; }
                if (bracketDepth > 0)
                {
                    if (c == '\'' && i + 1 < formula.Length) i++;
                    continue;
                }
                if (c == '(') depth++;
                else if (c == ')')
                {
                    depth--;
                    if (depth == 0) return i;
                }
            }
            return -1;
        }

        /// <summary>
        /// Normalizes a formula for diff comparison: strips M365 prefixes (<c>_xlfn.</c>, <c>_xlpm.</c>,
        /// <c>ANCHORARRAY</c> -&gt; <c>#</c>, <c>SINGLE</c> -&gt; <c>@</c>), strips insignificant whitespace,
        /// canonicalizes redundant sheet quotes (<c>'Sheet1'!</c> -&gt; <c>SHEET1!</c>) and external workbook
        /// indices/paths (<c>[1]</c> / <c>'C:\Dir\[Ref.xlsx]Sheet1'!</c> -&gt; <c>[REF.XLSX]SHEET1!</c>),
        /// handles apostrophes inside structured table refs (<c>Table1[Client's Revenue]</c>),
        /// and preserves exact case inside double-quoted string literals (<c>"..."</c>).
        /// </summary>
        public static string NormalizeFormulaForDiff(string formula, IReadOnlyList<string> externalLinks = null)
        {
            if (string.IsNullOrWhiteSpace(formula)) return string.Empty;
            string clean = StripXlfnOutsideStrings(NormalizeM365OperatorsOutsideStrings(formula), stripXlpm: true);
            var sb = new StringBuilder(clean.Length);
            int i = 0;
            int len = clean.Length;
            while (i < len)
            {
                char c = clean[i];
                // 1. Double-quoted string literal: preserve verbatim including case and spaces
                if (c == '"')
                {
                    sb.Append(c);
                    i++;
                    while (i < len)
                    {
                        sb.Append(clean[i]);
                        if (clean[i] == '"')
                        {
                            if (i + 1 < len && clean[i + 1] == '"') { i++; sb.Append(clean[i]); }
                            else { i++; break; }
                        }
                        i++;
                    }
                    continue;
                }
                // 2. Single-quoted sheet or external workbook prefix: 'Sheet1'! or '[1]P&L'! or 'C:\Dir\[Ref.xlsx]P&L'!
                if (c == '\'')
                {
                    int j = i + 1;
                    var rawInner = new StringBuilder();
                    bool closed = false;
                    while (j < len)
                    {
                        if (clean[j] == '\'')
                        {
                            if (j + 1 < len && clean[j + 1] == '\'')
                            {
                                rawInner.Append('\'');
                                j += 2;
                                continue;
                            }
                            closed = true;
                            j++;
                            break;
                        }
                        rawInner.Append(clean[j]);
                        j++;
                    }
                    if (closed && j < len && clean[j] == '!')
                    {
                        string canonicalPrefix = CanonicalizeSheetOrExternalPrefix(rawInner.ToString(), externalLinks);
                        sb.Append(canonicalPrefix).Append('!');
                        i = j + 1;
                        continue;
                    }
                    // Unterminated or non-sheet single quote -> emit uppercased characters safely
                    sb.Append('\'');
                    i++;
                    continue;
                }
                // 3. Bracket block: either unquoted external book [1]Sheet1! / [Ref.xlsx]Sheet1! OR structured table ref Table1[Client's Revenue]
                if (c == '[')
                {
                    int endBracket = SkipBracketBlock(clean, i);
                    int contentLen = endBracket - i - 2;
                    if (endBracket > i + 1 && contentLen > 0)
                    {
                        bool isTableStruct = i > 0 && (char.IsLetterOrDigit(clean[i - 1]) || clean[i - 1] == '_' || clean[i - 1] == '.');
                        if (!isTableStruct)
                        {
                            string inside = clean.Substring(i + 1, contentLen);
                            string resolvedBook = ResolveExternalBookTokenForDiff(inside, externalLinks);
                            if (resolvedBook != null)
                            {
                                sb.Append('[').Append(resolvedBook.ToUpperInvariant()).Append(']');
                                i = endBracket;
                                continue;
                            }
                        }
                    }
                    for (int k = i; k < endBracket; k++)
                    {
                        if (!char.IsWhiteSpace(clean[k])) sb.Append(char.ToUpperInvariant(clean[k]));
                    }
                    i = endBracket;
                    continue;
                }
                if (char.IsWhiteSpace(c)) { i++; continue; }
                sb.Append(char.ToUpperInvariant(c));
                i++;
            }
            return sb.ToString();
        }

        private static string CanonicalizeSheetOrExternalPrefix(string unescapedPrefix, IReadOnlyList<string> externalLinks)
        {
            if (string.IsNullOrEmpty(unescapedPrefix)) return string.Empty;

            // External workbook prefix inside quotes: e.g. C:\Dir\[Ref.xlsx]Sheet 1  or  [1]P&L
            int openBr = unescapedPrefix.IndexOf('[');
            int closeBr = openBr >= 0 ? unescapedPrefix.IndexOf(']', openBr + 1) : -1;
            if (openBr >= 0 && closeBr > openBr + 1)
            {
                string bookToken = unescapedPrefix.Substring(openBr + 1, closeBr - openBr - 1);
                string resolvedBook = ResolveExternalBookTokenForDiff(bookToken, externalLinks) ?? bookToken;
                string sheetPart = unescapedPrefix.Substring(closeBr + 1);
                string combined = "[" + resolvedBook + "]" + sheetPart;
                return combined.ToUpperInvariant();
            }

            // Local sheet or 3D sheet span (e.g. 'Sheet1' vs Sheet1, 'Q1:Q4' vs Q1:Q4)
            int colon = unescapedPrefix.IndexOf(':');
            if (colon < 0)
            {
                return (!NeedsSheetQuoting(unescapedPrefix)
                    ? unescapedPrefix
                    : "'" + unescapedPrefix.Replace("'", "''") + "'").ToUpperInvariant();
            }
            string s1 = unescapedPrefix.Substring(0, colon);
            string s2 = unescapedPrefix.Substring(colon + 1);
            if (!NeedsSheetQuoting(s1) && !NeedsSheetQuoting(s2))
            {
                return (s1 + ":" + s2).ToUpperInvariant();
            }
            return ("'" + unescapedPrefix.Replace("'", "''") + "'").ToUpperInvariant();
        }

        private static string ResolveExternalBookTokenForDiff(string rawToken, IReadOnlyList<string> externalLinks)
        {
            if (string.IsNullOrWhiteSpace(rawToken)) return null;
            string t = rawToken.Trim();
            if (int.TryParse(t, NumberStyles.None, CultureInfo.InvariantCulture, out int oneBased) &&
                oneBased >= 1 && externalLinks != null && oneBased <= externalLinks.Count)
            {
                return ExtractWorkbookBasename(externalLinks[oneBased - 1]);
            }
            if (t.IndexOf('.') >= 0 || t.IndexOf('\\') >= 0 || t.IndexOf('/') >= 0)
            {
                return ExtractWorkbookBasename(t);
            }
            return null;
        }

        private static string ExtractWorkbookBasename(string pathOrUrl)
        {
            if (string.IsNullOrWhiteSpace(pathOrUrl)) return string.Empty;
            string s = pathOrUrl.Trim();
            try { s = Uri.UnescapeDataString(s); } catch { }
            int q = s.IndexOf('?');
            if (q >= 0) s = s.Substring(0, q);
            int sep = s.LastIndexOfAny(new[] { '\\', '/' });
            return sep >= 0 && sep + 1 < s.Length ? s.Substring(sep + 1) : s;
        }

        /// <summary>
        /// Returns true if a formula explicitly references any sheet in <paramref name="targetSheets"/>
        /// (including 3D sheet spans), used for hidden/very-hidden sheet formula redaction on export.
        /// </summary>
        public static bool FormulaTouchesAnySheet(string formula, HashSet<string> targetSheets)
        {
            if (string.IsNullOrWhiteSpace(formula) || targetSheets == null || targetSheets.Count == 0) return false;
            var parsed = Parse(formula);
            foreach (var r in parsed.References)
            {
                if (r.IsExternal) continue;
                if (!string.IsNullOrEmpty(r.SheetName) && targetSheets.Contains(r.SheetName)) return true;
                if (!string.IsNullOrEmpty(r.EndSheetName) && targetSheets.Contains(r.EndSheetName)) return true;
            }
            return false;
        }

        private enum RefTransformKind { Cell, WholeCol, WholeRow }

        private delegate string RefTransformFunc(RefTransformKind kind, int r1, int c1, bool absR1, bool absC1, int r2, int c2, bool absR2, bool absC2);
        private delegate string SheetAwareRefTransformFunc(string targetSheet, bool isExternal, bool is3D, RefTransformKind kind, int r1, int c1, bool absR1, bool absC1, int r2, int c2, bool absR2, bool absC2);

        private static string TransformA1Formula(string formula, RefTransformFunc transform)
        {
            return TransformA1FormulaWithSheet(formula, string.Empty, (sh, ext, is3D, kind, r1, c1, ar1, ac1, r2, c2, ar2, ac2) =>
                transform(kind, r1, c1, ar1, ac1, r2, c2, ar2, ac2));
        }

        private static string TransformA1FormulaWithSheet(string formula, string defaultSheet, SheetAwareRefTransformFunc transform)
        {
            var sb = new StringBuilder(formula.Length + 16);
            int i = 0;
            int len = formula.Length;

            string pendingSheet = null;
            bool pendingExternal = false;
            bool pending3D = false;

            while (i < len)
            {
                char ch = formula[i];

                // String literal: emit verbatim
                if (ch == '"')
                {
                    pendingSheet = null; pendingExternal = false; pending3D = false;
                    sb.Append(ch);
                    i++;
                    while (i < len)
                    {
                        char q = formula[i++];
                        sb.Append(q);
                        if (q == '"')
                        {
                            if (i < len && formula[i] == '"') { sb.Append(formula[i++]); continue; }
                            break;
                        }
                    }
                    continue;
                }

                // Quoted sheet / external prefix: 'Sheet Name'! or '[Book.xlsx]Sheet1'!
                if (ch == '\'')
                {
                    int qStart = i;
                    string quoted = ReadQuotedPrefix(formula, ref i);
                    sb.Append(formula, qStart, i - qStart);
                    if (i < len && formula[i] == '!')
                    {
                        sb.Append('!');
                        i++;
                        SplitExternalAndSheet(quoted, out string ext, out string s1, out string s2);
                        pendingSheet = s1;
                        pendingExternal = !string.IsNullOrEmpty(ext);
                        pending3D = !string.IsNullOrEmpty(s2);
                    }
                    else
                    {
                        pendingSheet = null; pendingExternal = false; pending3D = false;
                    }
                    continue;
                }

                // Bracketed structured reference or unquoted [Book.xlsx]Sheet!
                if (ch == '[')
                {
                    int bStart = i;
                    int afterClose = SkipBracketBlock(formula, i);
                    sb.Append(formula, bStart, afterClose - bStart);
                    string inner = afterClose > bStart + 1 ? formula.Substring(bStart + 1, afterClose - bStart - 2) : string.Empty;
                    i = afterClose;

                    // Check if immediately followed by unquoted Sheet! or !
                    if (bStart == 0 || !IsIdentContinueChar(formula[bStart - 1]))
                    {
                        if (!inner.StartsWith("@", StringComparison.Ordinal) &&
                            !inner.StartsWith("#", StringComparison.Ordinal) &&
                            !inner.StartsWith("[", StringComparison.Ordinal))
                        {
                            int bang = FindStrictUnquotedSheetBang(formula, i);
                            if (bang >= i)
                            {
                                string sheetPart = formula.Substring(i, bang - i);
                                sb.Append(sheetPart).Append('!');
                                i = bang + 1;
                                SplitSheetRange(sheetPart, out string s1, out string s2);
                                pendingSheet = s1;
                                pendingExternal = true;
                                pending3D = !string.IsNullOrEmpty(s2);
                                continue;
                            }
                        }
                    }
                    pendingSheet = null; pendingExternal = false; pending3D = false;
                    continue;
                }

                // Error literal (avoid corrupting #REF!, #DIV/0!, etc.)
                if (ch == '#')
                {
                    pendingSheet = null; pendingExternal = false; pending3D = false;
                    if (TryMatchErrorLiteral(formula, i, out string errLit))
                    {
                        sb.Append(formula, i, errLit.Length);
                        i += errLit.Length;
                    }
                    else
                    {
                        sb.Append(ch);
                        i++;
                    }
                    continue;
                }

                // Numeric literal OR whole-row reference like 2:5 / 10:$20 (MUST precede identifier scanning so 1E6 isn't misread as E6!)
                if (char.IsDigit(ch) || (ch == '.' && i + 1 < len && char.IsDigit(formula[i + 1])))
                {
                    // Check whole-row range first (digits:[$]digits)
                    if (char.IsDigit(ch) && TryReadWholeRowSpan(formula, i, out int wr1, out bool ar1, out int wr2, out bool ar2, out int endWr))
                    {
                        string mapped = transform(pendingSheet ?? defaultSheet, pendingExternal, pending3D, RefTransformKind.WholeRow, wr1, 1, ar1, false, wr2, MaxExcelCols, ar2, false);
                        sb.Append(mapped ?? formula.Substring(i, endWr - i));
                        i = endWr;
                        pendingSheet = null; pendingExternal = false; pending3D = false;
                        continue;
                    }

                    int numStart = i;
                    int numEnd = ScanNumericLiteralEnd(formula, i);
                    sb.Append(formula, numStart, numEnd - numStart);
                    i = numEnd;
                    pendingSheet = null; pendingExternal = false; pending3D = false;
                    continue;
                }

                // $row:$row whole-row reference (starts with '$' followed by digit)
                if (ch == '$' && i + 1 < len && char.IsDigit(formula[i + 1]))
                {
                    if (TryReadWholeRowSpan(formula, i, out int wr1, out bool ar1, out int wr2, out bool ar2, out int endWr))
                    {
                        string mapped = transform(pendingSheet ?? defaultSheet, pendingExternal, pending3D, RefTransformKind.WholeRow, wr1, 1, ar1, false, wr2, MaxExcelCols, ar2, false);
                        sb.Append(mapped ?? formula.Substring(i, endWr - i));
                        i = endWr;
                        pendingSheet = null; pendingExternal = false; pending3D = false;
                        continue;
                    }
                }

                // Identifiers, sheet qualifiers, 3D sheet spans, whole-column spans, and A1 cell addresses
                if (ch == '$' || ch == '_' || ch == '\\' || char.IsLetter(ch))
                {
                    int start = i;
                    while (i < len && (IsIdentContinueChar(formula[i]) || formula[i] == '$')) i++;
                    string tok = formula.Substring(start, i - start);
                    char next = i < len ? formula[i] : '\0';
                    char prev = start > 0 ? formula[start - 1] : '\0';

                    // Unquoted sheet qualifier: Sheet1!
                    if (next == '!')
                    {
                        sb.Append(tok).Append('!');
                        i++;
                        pendingSheet = tok;
                        pendingExternal = false;
                        pending3D = false;
                        continue;
                    }

                    // Colon following token: could be 3D sheet span (Q1:Q4!), whole-column (B:B / $A:$C), or cell range (A1:B5)
                    if (next == ':')
                    {
                        int tok2Start = i + 1;
                        int tok2End = tok2Start;
                        while (tok2End < len && (IsIdentContinueChar(formula[tok2End]) || formula[tok2End] == '$')) tok2End++;
                        string tok2 = formula.Substring(tok2Start, tok2End - tok2Start);

                        // 3D unquoted sheet span: Q1:Q4!B2
                        if (tok2End < len && formula[tok2End] == '!')
                        {
                            sb.Append(tok).Append(':').Append(tok2).Append('!');
                            i = tok2End + 1;
                            pendingSheet = tok;
                            pendingExternal = false;
                            pending3D = true;
                            continue;
                        }

                        // Whole-column span: B:B or $A:$C
                        if (TryParseWholeColToken(tok, out int wc1, out bool ac1) &&
                            TryParseWholeColToken(tok2, out int wc2, out bool ac2))
                        {
                            string mapped = transform(pendingSheet ?? defaultSheet, pendingExternal, pending3D, RefTransformKind.WholeCol, 1, wc1, false, ac1, MaxExcelRows, wc2, false, ac2);
                            sb.Append(mapped ?? formula.Substring(start, tok2End - start));
                            i = tok2End;
                            pendingSheet = null; pendingExternal = false; pending3D = false;
                            continue;
                        }

                        // Cell:Cell range (preserve pendingSheet for BOTH endpoints!)
                        if (prev != '.' &&
                            TryParseCellAddress(tok, out int cr1, out int cc1, out bool car1, out bool cac1))
                        {
                            string m1 = transform(pendingSheet ?? defaultSheet, pendingExternal, pending3D, RefTransformKind.Cell, cr1, cc1, car1, cac1, cr1, cc1, car1, cac1);
                            sb.Append(m1 ?? tok);
                            sb.Append(':');
                            // Check if right side is also a plain cell (leave pendingSheet active for right side!)
                            if (TryParseCellAddress(tok2, out int cr2, out int cc2, out bool car2, out bool cac2))
                            {
                                string m2 = transform(pendingSheet ?? defaultSheet, pendingExternal, pending3D, RefTransformKind.Cell, cr2, cc2, car2, cac2, cr2, cc2, car2, cac2);
                                sb.Append(m2 ?? tok2);
                                i = tok2End;
                                pendingSheet = null; pendingExternal = false; pending3D = false;
                                continue;
                            }
                            i = tok2Start; // let main loop handle right side (e.g. Sheet1!B5)
                            continue;
                        }
                    }

                    // Single cell address (not a function call, table prefix, dot-member, or _/\-prefixed name)
                    if (next != '(' && next != '[' && prev != '.' &&
                        tok[0] != '_' && tok[0] != '\\' &&
                        TryParseCellAddress(tok, out int sr, out int sc, out bool absR, out bool absC))
                    {
                        string mapped = transform(pendingSheet ?? defaultSheet, pendingExternal, pending3D, RefTransformKind.Cell, sr, sc, absR, absC, sr, sc, absR, absC);
                        sb.Append(mapped ?? tok);
                        pendingSheet = null; pendingExternal = false; pending3D = false;
                        continue;
                    }

                    sb.Append(tok);
                    pendingSheet = null; pendingExternal = false; pending3D = false;
                    continue;
                }

                // Clear pendingSheet on operators/delimiters (keep across whitespace)
                if (!char.IsWhiteSpace(ch))
                {
                    pendingSheet = null; pendingExternal = false; pending3D = false;
                }
                sb.Append(ch);
                i++;
            }

            return sb.ToString();
        }

        private sealed class CallFrame
        {
            public string FuncName;
            public int ArgIndex;
            public int IfDepth;
            public int ArgStartPos;
            public bool ArgHasContent;
            public bool IsArrayBrace;
            public ParsedFunctionCall Record;
            public HashSet<string> BoundLocals; // Lexical LET / LAMBDA bound variable names
            public bool PendingLetVarSlot;
            public string PendingLambdaParamCandidate;
        }

        public static ParsedFormulaInfo Parse(string formula)
        {
            var info = new ParsedFormulaInfo { Formula = formula ?? string.Empty };
            if (string.IsNullOrWhiteSpace(formula) || !formula.StartsWith("=", StringComparison.Ordinal))
            {
                return info;
            }
            if (formula.Length > MaxParsedFormulaChars)
            {
                return info;
            }

            string cleanFormula = StripXlfnOutsideStrings(formula, stripXlpm: true);
            int i = 1;
            int len = cleanFormula.Length;
            var stack = new Stack<CallFrame>();
            int ifDepth = 0;

            while (i < len)
            {
                char ch = cleanFormula[i];

                if (char.IsWhiteSpace(ch)) { i++; continue; }

                // String literal
                if (ch == '"')
                {
                    MarkCurrentArgHasContent(stack);
                    i++;
                    while (i < len)
                    {
                        if (cleanFormula[i] == '"')
                        {
                            i++;
                            if (i < len && cleanFormula[i] == '"') { i++; continue; }
                            break;
                        }
                        i++;
                    }
                    continue;
                }

                // Array constant delimiters { ... } — commas inside do NOT advance enclosing function ArgIndex
                if (ch == '{')
                {
                    MarkCurrentArgHasContent(stack);
                    if (stack.Count < MaxNestingDepth)
                    {
                        stack.Push(new CallFrame { FuncName = string.Empty, IsArrayBrace = true, ArgStartPos = i + 1 });
                    }
                    i++;
                    continue;
                }
                if (ch == '}')
                {
                    if (stack.Count > 0 && stack.Peek().IsArrayBrace) stack.Pop();
                    i++;
                    continue;
                }

                // Error literal (strict longest-match against known Excel errors so # spill operators never swallow /Ref!)
                if (ch == '#')
                {
                    MarkCurrentArgHasContent(stack);
                    if (TryMatchErrorLiteral(cleanFormula, i, out string errLit))
                    {
                        info.LiteralErrors.Add(errLit);
                        PropagateErrorToEnclosingIfError(stack);
                        i += errLit.Length;
                    }
                    else
                    {
                        i++;
                    }
                    continue;
                }

                // Parentheses & commas
                if (ch == '(')
                {
                    MarkCurrentArgHasContent(stack);
                    if (stack.Count < MaxNestingDepth)
                    {
                        stack.Push(new CallFrame { FuncName = string.Empty, ArgIndex = 0, IfDepth = ifDepth, ArgStartPos = i + 1 });
                    }
                    i++;
                    continue;
                }
                if (ch == ',')
                {
                    if (stack.Count > 0 && !stack.Peek().IsArrayBrace)
                    {
                        var top = stack.Peek();
                        FinalizeArgumentSlot(cleanFormula, top, i, isClosingParen: false);
                        top.ArgIndex++;
                        top.ArgStartPos = i + 1;
                        top.ArgHasContent = false;
                        // In LET(name1, val1, name2, val2, ..., body), even ArgIndex may hold a variable name
                        top.PendingLetVarSlot = string.Equals(top.FuncName, "LET", StringComparison.OrdinalIgnoreCase) && (top.ArgIndex % 2 == 0);
                    }
                    i++;
                    continue;
                }
                if (ch == ')')
                {
                    if (stack.Count > 0 && !stack.Peek().IsArrayBrace)
                    {
                        var popped = stack.Pop();
                        FinalizeArgumentSlot(cleanFormula, popped, i, isClosingParen: true);
                        if (popped.Record != null && string.Equals(popped.FuncName, "IF", StringComparison.OrdinalIgnoreCase))
                        {
                            ifDepth = Math.Max(0, ifDepth - 1);
                        }
                    }
                    i++;
                    continue;
                }

                MarkCurrentArgHasContent(stack);
                string enclosingFunc = GetEnclosingFunction(stack, out int argIdx);

                // Quoted sheet/workbook prefix: 'Sheet Name'!A1:B2 or '[Book.xlsx]Sheet 1'!A1
                if (ch == '\'')
                {
                    int refStart = i;
                    string quoted = ReadQuotedPrefix(cleanFormula, ref i);
                    if (i < len && cleanFormula[i] == '!')
                    {
                        i++; // consume '!'
                        SplitExternalAndSheet(quoted, out string extBook, out string startSheet, out string endSheet);
                        if (!string.IsNullOrEmpty(extBook)) info.HasExternalLink = true;
                        if (TryReadRefTargetAfterBang(cleanFormula, ref i, refStart, extBook, startSheet, endSheet, enclosingFunc, argIdx, out ParsedReference parsedRef))
                        {
                            info.References.Add(parsedRef);
                        }
                    }
                    continue;
                }

                // Bracket block: structured reference ([Col], [[#Data],[Col]]) OR unquoted external workbook ([Book.xlsx]Sheet1!A1 or [Book.xlsx]!Name)
                if (ch == '[')
                {
                    int refStart = i;
                    int afterClose = SkipBracketBlock(cleanFormula, i);
                    bool precededByTableIdent = refStart > 0 && IsIdentContinueChar(cleanFormula[refStart - 1]);
                    string inner = afterClose > refStart + 1 ? cleanFormula.Substring(refStart + 1, afterClose - refStart - 2) : string.Empty;

                    if (!precededByTableIdent &&
                        !string.IsNullOrEmpty(inner) &&
                        !inner.StartsWith("@", StringComparison.Ordinal) &&
                        !inner.StartsWith("#", StringComparison.Ordinal) &&
                        !inner.StartsWith("[", StringComparison.Ordinal))
                    {
                        int bang = FindStrictUnquotedSheetBang(cleanFormula, afterClose);
                        if (bang >= afterClose)
                        {
                            string sheetPart = cleanFormula.Substring(afterClose, bang - afterClose);
                            SplitSheetRange(sheetPart, out string s1, out string s2);
                            i = bang + 1;
                            info.HasExternalLink = true;
                            if (TryReadRefTargetAfterBang(cleanFormula, ref i, refStart, inner, s1, s2, enclosingFunc, argIdx, out ParsedReference parsedRef))
                            {
                                info.References.Add(parsedRef);
                            }
                            continue;
                        }
                    }

                    // Structured table reference bracket block — skip cleanly
                    i = afterClose;
                    continue;
                }

                // Numeric literal OR local whole-row range (5:5, 10:$20)
                if (char.IsDigit(ch) || (ch == '.' && i + 1 < len && char.IsDigit(cleanFormula[i + 1])))
                {
                    if (char.IsDigit(ch) && TryReadWholeRowSpan(cleanFormula, i, out int wr1, out _, out int wr2, out _, out int endWr))
                    {
                        info.References.Add(new ParsedReference
                        {
                            StartRow = Math.Min(wr1, wr2),
                            EndRow = Math.Max(wr1, wr2),
                            StartCol = 1,
                            EndCol = MaxExcelCols,
                            IsWholeRow = true,
                            RawText = cleanFormula.Substring(i, endWr - i),
                            EnclosingFunction = enclosingFunc,
                            ArgumentIndex = argIdx
                        });
                        i = endWr;
                        continue;
                    }

                    int numStart = i;
                    bool negUnary = IsPrecededByUnaryMinus(cleanFormula, numStart);
                    i = ScanNumericLiteralEnd(cleanFormula, numStart);
                    bool isPercent = false;
                    if (i < len && cleanFormula[i] == '%') { isPercent = true; i++; }

                    string rawNum = cleanFormula.Substring(numStart, i - numStart);
                    string parseNum = isPercent ? rawNum.Substring(0, rawNum.Length - 1) : rawNum;
                    if (double.TryParse(parseNum, NumberStyles.Float, CultureInfo.InvariantCulture, out double dVal) &&
                        !double.IsNaN(dVal) && !double.IsInfinity(dVal))
                    {
                        if (isPercent) dVal /= 100.0;
                        if (negUnary) dVal = -dVal;
                        info.NumericLiterals.Add(new ParsedNumericLiteral
                        {
                            Value = dVal,
                            RawText = (negUnary ? "-" : string.Empty) + rawNum,
                            EnclosingFunction = enclosingFunc,
                            ArgumentIndex = argIdx,
                            IsStructuralArgument = IsStructuralNumericArgument(enclosingFunc, argIdx)
                        });
                    }
                    continue;
                }

                // Local $1:$5 or $2:10 whole-row range starting with '$'
                if (ch == '$' && i + 1 < len && char.IsDigit(cleanFormula[i + 1]))
                {
                    if (TryReadWholeRowSpan(cleanFormula, i, out int wr1, out _, out int wr2, out _, out int endWr))
                    {
                        info.References.Add(new ParsedReference
                        {
                            StartRow = Math.Min(wr1, wr2),
                            EndRow = Math.Max(wr1, wr2),
                            StartCol = 1,
                            EndCol = MaxExcelCols,
                            IsWholeRow = true,
                            RawText = cleanFormula.Substring(i, endWr - i),
                            EnclosingFunction = enclosingFunc,
                            ArgumentIndex = argIdx
                        });
                        i = endWr;
                        continue;
                    }
                }

                // Identifier, function call, unquoted sheet ref, cell/range ref, or structured table name
                if (ch == '$' || ch == '_' || ch == '\\' || char.IsLetter(ch))
                {
                    int tokStart = i;
                    while (i < len && (IsIdentContinueChar(cleanFormula[i]) || cleanFormula[i] == '$')) i++;
                    string tok = cleanFormula.Substring(tokStart, i - tokStart);

                    // Function call: IDENT(
                    if (i < len && cleanFormula[i] == '(')
                    {
                        string fnName = tok.ToUpperInvariant();
                        bool isIf = string.Equals(fnName, "IF", StringComparison.OrdinalIgnoreCase);
                        if (isIf)
                        {
                            ifDepth++;
                            if (ifDepth > info.MaxIfNestingDepth) info.MaxIfNestingDepth = ifDepth;
                        }
                        var fnRec = new ParsedFunctionCall
                        {
                            Name = fnName,
                            NestingDepth = stack.Count + 1,
                            IfNestingDepth = ifDepth
                        };
                        info.Functions.Add(fnRec);
                        PropagateFunctionToEnclosingIfError(stack, fnName);

                        if (stack.Count < MaxNestingDepth)
                        {
                            bool isLet = string.Equals(fnName, "LET", StringComparison.OrdinalIgnoreCase);
                            bool isLambda = string.Equals(fnName, "LAMBDA", StringComparison.OrdinalIgnoreCase);
                            stack.Push(new CallFrame
                            {
                                FuncName = fnName,
                                ArgIndex = 0,
                                IfDepth = ifDepth,
                                ArgStartPos = i + 1,
                                Record = fnRec,
                                BoundLocals = (isLet || isLambda) ? new HashSet<string>(StringComparer.OrdinalIgnoreCase) : null,
                                PendingLetVarSlot = isLet
                            });
                        }
                        i++; // consume '('
                        continue;
                    }

                    // Unquoted sheet qualifier: Sheet1!A1:B2
                    if (i < len && cleanFormula[i] == '!')
                    {
                        i++; // consume '!'
                        if (TryReadRefTargetAfterBang(cleanFormula, ref i, tokStart, string.Empty, tok, string.Empty, enclosingFunc, argIdx, out ParsedReference sheetRef))
                        {
                            info.References.Add(sheetRef);
                        }
                        continue;
                    }

                    // Colon: 3D unquoted sheet range (Sheet1:Sheet3!A1), local A1:B5 (with optional # spill), or whole-column A:D
                    if (i < len && cleanFormula[i] == ':')
                    {
                        int afterColon = i + 1;
                        int endTok2 = afterColon;
                        while (endTok2 < len && (IsIdentContinueChar(cleanFormula[endTok2]) || cleanFormula[endTok2] == '$')) endTok2++;
                        string tok2 = cleanFormula.Substring(afterColon, endTok2 - afterColon);

                        if (endTok2 < len && cleanFormula[endTok2] == '!')
                        {
                            i = endTok2 + 1;
                            if (TryReadRefTargetAfterBang(cleanFormula, ref i, tokStart, string.Empty, tok, tok2, enclosingFunc, argIdx, out ParsedReference threeDRef))
                            {
                                info.References.Add(threeDRef);
                            }
                            continue;
                        }

                        if (TryParseCellAddress(tok, out int r1, out int c1, out _, out _) &&
                            TryParseCellAddress(tok2, out int r2, out int c2, out _, out _))
                        {
                            i = endTok2;
                            bool isSpill = false;
                            if (i < len && cleanFormula[i] == '#') { isSpill = true; i++; }
                            info.References.Add(new ParsedReference
                            {
                                StartRow = Math.Min(r1, r2),
                                StartCol = Math.Min(c1, c2),
                                EndRow = Math.Max(r1, r2),
                                EndCol = Math.Max(c1, c2),
                                IsSpillRange = isSpill,
                                RawText = cleanFormula.Substring(tokStart, i - tokStart),
                                EnclosingFunction = enclosingFunc,
                                ArgumentIndex = argIdx
                            });
                            continue;
                        }

                        if (TryParseWholeColToken(tok, out int wc1, out _) &&
                            TryParseWholeColToken(tok2, out int wc2, out _))
                        {
                            info.References.Add(new ParsedReference
                            {
                                StartRow = 1,
                                EndRow = MaxExcelRows,
                                StartCol = Math.Min(wc1, wc2),
                                EndCol = Math.Max(wc1, wc2),
                                IsWholeColumn = true,
                                RawText = cleanFormula.Substring(tokStart, endTok2 - tokStart),
                                EnclosingFunction = enclosingFunc,
                                ArgumentIndex = argIdx
                            });
                            i = endTok2;
                            continue;
                        }
                    }

                    // Single local cell reference: A1, $B$5, A1#, or A1#:B5
                    if (tok[0] != '_' && tok[0] != '\\' &&
                        TryParseCellAddress(tok, out int singleRow, out int singleCol, out _, out _))
                    {
                        bool isSpill = false;
                        if (i < len && cleanFormula[i] == '#')
                        {
                            isSpill = true;
                            i++;
                            // Support A1#:B5 dynamic spill range endpoint
                            if (i < len && cleanFormula[i] == ':')
                            {
                                int afterColon = i + 1;
                                int endTok2 = afterColon;
                                while (endTok2 < len && (IsIdentContinueChar(cleanFormula[endTok2]) || cleanFormula[endTok2] == '$')) endTok2++;
                                string tok2 = cleanFormula.Substring(afterColon, endTok2 - afterColon);
                                if (TryParseCellAddress(tok2, out int r2, out int c2, out _, out _))
                                {
                                    i = endTok2;
                                    if (i < len && cleanFormula[i] == '#') i++;
                                    info.References.Add(new ParsedReference
                                    {
                                        StartRow = Math.Min(singleRow, r2),
                                        StartCol = Math.Min(singleCol, c2),
                                        EndRow = Math.Max(singleRow, r2),
                                        EndCol = Math.Max(singleCol, c2),
                                        IsSpillRange = true,
                                        RawText = cleanFormula.Substring(tokStart, i - tokStart),
                                        EnclosingFunction = enclosingFunc,
                                        ArgumentIndex = argIdx
                                    });
                                    continue;
                                }
                            }
                        }

                        info.References.Add(new ParsedReference
                        {
                            StartRow = singleRow,
                            StartCol = singleCol,
                            EndRow = singleRow,
                            EndCol = singleCol,
                            IsSpillRange = isSpill,
                            RawText = cleanFormula.Substring(tokStart, i - tokStart),
                            EnclosingFunction = enclosingFunc,
                            ArgumentIndex = argIdx
                        });
                        continue;
                    }

                    // Structured table name immediately followed by '[' -> skip table name from Defined Name Identifiers
                    if (i < len && cleanFormula[i] == '[')
                    {
                        continue;
                    }

                    // Skip boolean literals TRUE / FALSE
                    if (string.Equals(tok, "TRUE", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(tok, "FALSE", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    // Check lexical LET / LAMBDA binding declarations and active local scopes
                    if (TryBindOrFilterLexicalLocal(stack, cleanFormula, tok, tokStart, i))
                    {
                        continue;
                    }

                    info.Identifiers.Add(tok);
                    continue;
                }

                i++;
            }

            return info;
        }

        /// <summary>
        /// Collapses a set of cell coordinates into minimal contiguous rectangular A1 blocks
        /// using a flat packed-key sort (zero per-cell red-black tree allocations).
        /// </summary>
        public static List<Tuple<int, int, int, int, int>> BundleCellsIntoRectangles(IEnumerable<Tuple<int, int>> coords)
        {
            var result = new List<Tuple<int, int, int, int, int>>(); // r1, c1, r2, c2, cellCount
            if (coords == null) return result;

            var packed = new List<long>();
            foreach (var pt in coords)
            {
                if (pt.Item1 < 1 || pt.Item2 < 1) continue;
                packed.Add(((long)pt.Item1 << 20) | (uint)pt.Item2);
            }
            if (packed.Count == 0) return result;
            packed.Sort();

            var activeRuns = new Dictionary<long, Tuple<int, int, int, int>>(); // key(c1,c2) -> (startRow, endRow, c1, c2)
            int prevRow = int.MinValue;
            int idx = 0;

            while (idx < packed.Count)
            {
                int row = (int)(packed[idx] >> 20);
                if (row != prevRow + 1 && activeRuns.Count > 0)
                {
                    FlushActiveRuns(activeRuns, result);
                }

                var rowRuns = new List<Tuple<int, int>>();
                int runStart = -1;
                int runPrev = -1;
                while (idx < packed.Count && (int)(packed[idx] >> 20) == row)
                {
                    int col = (int)(packed[idx] & 0xFFFFF);
                    idx++;
                    if (col == runPrev) continue; // deduplicate identical (row, col)
                    if (runStart < 0) { runStart = runPrev = col; }
                    else if (col == runPrev + 1) { runPrev = col; }
                    else { rowRuns.Add(Tuple.Create(runStart, runPrev)); runStart = runPrev = col; }
                }
                if (runStart >= 0) rowRuns.Add(Tuple.Create(runStart, runPrev));

                var nextActive = new Dictionary<long, Tuple<int, int, int, int>>();
                foreach (var rr in rowRuns)
                {
                    long spanKey = ((long)rr.Item1 << 20) | (uint)rr.Item2;
                    if (activeRuns.TryGetValue(spanKey, out var existing))
                    {
                        nextActive[spanKey] = Tuple.Create(existing.Item1, row, rr.Item1, rr.Item2);
                        activeRuns.Remove(spanKey);
                    }
                    else
                    {
                        nextActive[spanKey] = Tuple.Create(row, row, rr.Item1, rr.Item2);
                    }
                }
                FlushActiveRuns(activeRuns, result);
                activeRuns = nextActive;
                prevRow = row;
            }
            FlushActiveRuns(activeRuns, result);

            result.Sort((a, b) => a.Item1 != b.Item1 ? a.Item1.CompareTo(b.Item1) : a.Item2.CompareTo(b.Item2));
            return result;
        }

        private static void FlushActiveRuns(Dictionary<long, Tuple<int, int, int, int>> activeRuns, List<Tuple<int, int, int, int, int>> output)
        {
            foreach (var r in activeRuns.Values)
            {
                int count = (r.Item2 - r.Item1 + 1) * (r.Item4 - r.Item3 + 1);
                output.Add(Tuple.Create(r.Item1, r.Item3, r.Item2, r.Item4, count));
            }
            activeRuns.Clear();
        }

        private static void MarkCurrentArgHasContent(Stack<CallFrame> stack)
        {
            if (stack.Count > 0) stack.Peek().ArgHasContent = true;
        }

        private static void FinalizeArgumentSlot(string formula, CallFrame frame, int sepPos, bool isClosingParen)
        {
            if (frame == null) return;

            // If this was a LAMBDA parameter slot (followed by ',', never the final body before ')'), bind it!
            if (!isClosingParen &&
                string.Equals(frame.FuncName, "LAMBDA", StringComparison.OrdinalIgnoreCase) &&
                !string.IsNullOrEmpty(frame.PendingLambdaParamCandidate))
            {
                frame.BoundLocals?.Add(frame.PendingLambdaParamCandidate);
            }
            frame.PendingLambdaParamCandidate = null;

            if (frame.Record != null)
            {
                // Capture ONLY tiny lookup match-mode arg (VLOOKUP/HLOOKUP arg 3, MATCH arg 2) — zero O(D^2) slicing!
                bool isLookupMatchSlot =
                    ((string.Equals(frame.FuncName, "VLOOKUP", StringComparison.OrdinalIgnoreCase) ||
                      string.Equals(frame.FuncName, "HLOOKUP", StringComparison.OrdinalIgnoreCase)) && frame.ArgIndex == 3) ||
                    (string.Equals(frame.FuncName, "MATCH", StringComparison.OrdinalIgnoreCase) && frame.ArgIndex == 2);

                if (isLookupMatchSlot && sepPos >= frame.ArgStartPos)
                {
                    int sliceLen = Math.Min(sepPos - frame.ArgStartPos, 32);
                    frame.Record.LookupMatchArgText = formula.Substring(frame.ArgStartPos, sliceLen).Trim();
                }

                if (isClosingParen)
                {
                    if (frame.ArgHasContent || frame.ArgIndex > 0)
                    {
                        frame.Record.ArgumentCount = frame.ArgIndex + 1;
                    }
                    else
                    {
                        frame.Record.ArgumentCount = 0;
                    }
                }
            }
        }

        private static void PropagateFunctionToEnclosingIfError(Stack<CallFrame> stack, string fnName)
        {
            bool isLookup = LookupFunctionNames.Contains(fnName);
            foreach (var f in stack)
            {
                if (f.Record != null &&
                    string.Equals(f.FuncName, "IFERROR", StringComparison.OrdinalIgnoreCase) &&
                    f.ArgIndex == 0)
                {
                    f.Record.FirstArgFunctionCount++;
                    if (isLookup) f.Record.FirstArgHasLookup = true;
                }
            }
        }

        private static void PropagateErrorToEnclosingIfError(Stack<CallFrame> stack)
        {
            foreach (var f in stack)
            {
                if (f.Record != null &&
                    string.Equals(f.FuncName, "IFERROR", StringComparison.OrdinalIgnoreCase) &&
                    f.ArgIndex == 0)
                {
                    f.Record.FirstArgHasErrorLiteral = true;
                }
            }
        }

        private static bool TryBindOrFilterLexicalLocal(Stack<CallFrame> stack, string formula, string tok, int tokStart, int tokEnd)
        {
            if (stack.Count == 0) return false;
            var top = stack.Peek();

            // Check if token is the sole identifier in a LET variable declaration slot (followed by ',')
            if (!top.IsArrayBrace && top.BoundLocals != null)
            {
                int k = tokEnd;
                while (k < formula.Length && char.IsWhiteSpace(formula[k])) k++;
                bool soleInSlot = IsOnlyTokenSinceArgStart(formula, top.ArgStartPos, tokStart) && k < formula.Length && formula[k] == ',';

                if (soleInSlot && top.PendingLetVarSlot && string.Equals(top.FuncName, "LET", StringComparison.OrdinalIgnoreCase))
                {
                    top.BoundLocals.Add(tok);
                    return true;
                }
                if (soleInSlot && string.Equals(top.FuncName, "LAMBDA", StringComparison.OrdinalIgnoreCase))
                {
                    top.PendingLambdaParamCandidate = tok;
                    return true;
                }
            }

            // Check if token is already bound in any enclosing LET/LAMBDA frame
            foreach (var frame in stack)
            {
                if (frame.BoundLocals != null && frame.BoundLocals.Contains(tok))
                {
                    return true;
                }
            }
            return false;
        }

        private static bool IsOnlyTokenSinceArgStart(string s, int argStart, int tokStart)
        {
            for (int k = argStart; k < tokStart; k++)
            {
                if (!char.IsWhiteSpace(s[k])) return false;
            }
            return true;
        }

        private static bool IsStructuralNumericArgument(string funcName, int argIndex)
        {
            if (string.IsNullOrEmpty(funcName)) return false;
            switch (funcName.ToUpperInvariant())
            {
                case "ROUND":
                case "ROUNDUP":
                case "ROUNDDOWN":
                case "TRUNC":
                case "MROUND":
                case "CEILING":
                case "CEILING.MATH":
                case "CEILING.PRECISE":
                case "ISO.CEILING":
                case "FLOOR":
                case "FLOOR.MATH":
                case "FLOOR.PRECISE":
                case "FIXED":
                    return argIndex == 1; // precision / significance argument
                case "MATCH":
                    return argIndex == 2; // match_type (0, 1, -1)
                case "XMATCH":
                    return argIndex == 2 || argIndex == 3;
                case "VLOOKUP":
                case "HLOOKUP":
                    return argIndex == 2 || argIndex == 3; // col_index_num, range_lookup (0/1)
                case "XLOOKUP":
                    return argIndex == 4 || argIndex == 5; // match_mode, search_mode
                case "INDEX":
                case "OFFSET":
                    return argIndex >= 1;
                case "SUBTOTAL":
                    return argIndex == 0; // function_num only (arg 1 is ref1!)
                case "AGGREGATE":
                    return argIndex == 0 || argIndex == 1; // function_num, options
                case "LEFT":
                case "RIGHT":
                case "MID":
                    return argIndex >= 1;
                case "DATE":
                case "TIME":
                case "EDATE":
                case "EOMONTH":
                case "WEEKDAY":
                case "WEEKNUM":
                case "YEARFRAC":
                    return true;
                case "RANK":
                case "RANK.EQ":
                case "RANK.AVG":
                case "LARGE":
                case "SMALL":
                case "SORT":
                case "SORTBY":
                case "TAKE":
                case "DROP":
                case "CHOOSECOLS":
                case "CHOOSEROWS":
                    return argIndex >= 1;
                default:
                    return false;
            }
        }

        private static string GetEnclosingFunction(Stack<CallFrame> stack, out int argIndex)
        {
            foreach (var frame in stack)
            {
                if (!frame.IsArrayBrace && !string.IsNullOrEmpty(frame.FuncName))
                {
                    argIndex = frame.ArgIndex;
                    return frame.FuncName;
                }
            }
            argIndex = 0;
            return string.Empty;
        }

        private static bool IsPrecededByUnaryMinus(string s, int numStart)
        {
            int j = numStart - 1;
            while (j >= 0 && char.IsWhiteSpace(s[j])) j--;
            if (j < 0 || s[j] != '-') return false;
            int k = j - 1;
            while (k >= 0 && char.IsWhiteSpace(s[k])) k--;
            if (k < 0) return true;
            char before = s[k];
            return before == '=' || before == '(' || before == ',' || before == '{' || before == ';' ||
                   before == '+' || before == '-' || before == '*' || before == '/' || before == '^' ||
                   before == '<' || before == '>' || before == '&';
        }

        private static int ScanNumericLiteralEnd(string s, int start)
        {
            int i = start;
            int len = s.Length;
            while (i < len && char.IsDigit(s[i])) i++;
            if (i < len && s[i] == '.')
            {
                i++;
                while (i < len && char.IsDigit(s[i])) i++;
            }
            if (i < len && (s[i] == 'e' || s[i] == 'E'))
            {
                int expSave = i++;
                if (i < len && (s[i] == '+' || s[i] == '-')) i++;
                int expDigits = i;
                while (i < len && char.IsDigit(s[i])) i++;
                if (i == expDigits) i = expSave;
            }
            return i;
        }

        private static bool TryMatchErrorLiteral(string s, int index, out string matched)
        {
            matched = null;
            for (int k = 0; k < SortedErrorLiterals.Length; k++)
            {
                string lit = SortedErrorLiterals[k];
                if (StartsWithIgnoreCaseAt(s, index, lit))
                {
                    // For #N/A or #GETTING_DATA (no trailing !/?), ensure not immediately followed by ident letter
                    int after = index + lit.Length;
                    char last = lit[lit.Length - 1];
                    if (last != '!' && last != '?' && after < s.Length && (char.IsLetterOrDigit(s[after]) || s[after] == '_'))
                    {
                        continue;
                    }
                    matched = lit;
                    return true;
                }
            }
            return false;
        }

        private static bool StartsWithIgnoreCaseAt(string s, int index, string prefix)
        {
            if (index + prefix.Length > s.Length) return false;
            return string.Compare(s, index, prefix, 0, prefix.Length, StringComparison.OrdinalIgnoreCase) == 0;
        }

        private static int SkipBracketBlock(string s, int openIndex)
        {
            int depth = 0;
            int i = openIndex;
            int len = s.Length;
            while (i < len)
            {
                char c = s[i];
                // Excel structured-reference single-quote escape for special characters ('[ , '] , '' , '@ , '#)
                if (c == '\'' && depth > 0 && i + 1 < len)
                {
                    char nx = s[i + 1];
                    if (nx == '[' || nx == ']' || nx == '\'' || nx == '@' || nx == '#')
                    {
                        i += 2;
                        continue;
                    }
                }
                if (c == '[') depth++;
                else if (c == ']')
                {
                    depth--;
                    if (depth == 0) return i + 1;
                }
                i++;
            }
            return len;
        }

        private static int FindStrictUnquotedSheetBang(string s, int start)
        {
            for (int i = start; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '!') return i;
                // Only valid unquoted sheet-name characters (or ':' for 3D sheet span) may appear between ']' and '!'
                if (!(char.IsLetterOrDigit(c) || c == '_' || c == '.' || c == ':' || c == '\\'))
                {
                    return -1;
                }
            }
            return -1;
        }

        private static bool TryParseWholeColToken(string tok, out int col, out bool absCol)
        {
            col = 0;
            absCol = false;
            if (string.IsNullOrEmpty(tok)) return false;
            int start = 0;
            if (tok[0] == '$') { absCol = true; start = 1; }
            int len = tok.Length - start;
            if (len < 1 || len > 3) return false;
            for (int k = start; k < tok.Length; k++)
            {
                if (!IsAsciiLetter(tok[k])) return false;
            }
            col = ColumnLettersToIndex(tok.Substring(start));
            return col >= 1 && col <= MaxExcelCols;
        }

        private static bool TryReadWholeRowSpan(string s, int start, out int r1, out bool absR1, out int r2, out bool absR2, out int endPos)
        {
            r1 = r2 = endPos = 0;
            absR1 = absR2 = false;
            int len = s.Length;
            int i = start;

            if (i < len && s[i] == '$') { absR1 = true; i++; }
            int d1Start = i;
            if (d1Start >= len || s[d1Start] == '0' || !char.IsDigit(s[d1Start])) return false;
            while (i < len && char.IsDigit(s[i])) i++;
            int d1Len = i - d1Start;
            if (d1Len < 1 || d1Len > 7 || i >= len || s[i] != ':') return false;
            i++; // consume ':'

            if (i < len && s[i] == '$') { absR2 = true; i++; }
            int d2Start = i;
            if (d2Start >= len || s[d2Start] == '0' || !char.IsDigit(s[d2Start])) return false;
            while (i < len && char.IsDigit(s[i])) i++;
            int d2Len = i - d2Start;
            if (d2Len < 1 || d2Len > 7) return false;
            // Ensure not immediately followed by decimal point or letter (e.g. 5:5.5)
            if (i < len && (s[i] == '.' || char.IsLetter(s[i]))) return false;

            if (!int.TryParse(s.Substring(d1Start, d1Len), NumberStyles.None, CultureInfo.InvariantCulture, out r1) ||
                !int.TryParse(s.Substring(d2Start, d2Len), NumberStyles.None, CultureInfo.InvariantCulture, out r2))
            {
                return false;
            }
            if (r1 < 1 || r1 > MaxExcelRows || r2 < 1 || r2 > MaxExcelRows) return false;
            endPos = i;
            return true;
        }

        private static string FormatR1C1Coord(int coord, bool isAbs, int origin, char prefix)
        {
            if (isAbs) return prefix + coord.ToString(CultureInfo.InvariantCulture);
            if (coord == origin) return prefix.ToString();
            return prefix + "[" + (coord - origin).ToString(CultureInfo.InvariantCulture) + "]";
        }

        private static int ClampRow(int r) => Math.Max(1, Math.Min(MaxExcelRows, r));
        private static int ClampCol(int c) => Math.Max(1, Math.Min(MaxExcelCols, c));

        private static string ReadQuotedPrefix(string s, ref int i)
        {
            var sb = new StringBuilder();
            i++; // skip opening '\''
            while (i < s.Length)
            {
                char c = s[i++];
                if (c == '\'')
                {
                    if (i < s.Length && s[i] == '\'')
                    {
                        sb.Append('\'');
                        i++;
                        continue;
                    }
                    break;
                }
                sb.Append(c);
            }
            return sb.ToString();
        }

        private static void SplitExternalAndSheet(string raw, out string extBook, out string startSheet, out string endSheet)
        {
            extBook = string.Empty;
            startSheet = raw ?? string.Empty;
            endSheet = string.Empty;

            if (string.IsNullOrEmpty(raw)) return;
            // Use LastIndexOf('[') so folder paths containing brackets (e.g. 'C:\[Archive]\[Book.xlsx]Sheet1') work cleanly!
            int open = raw.LastIndexOf('[');
            int close = open >= 0 ? raw.IndexOf(']', open + 1) : -1;
            string sheetPart = raw;
            if (open >= 0 && close > open)
            {
                extBook = raw.Substring(open + 1, close - open - 1);
                sheetPart = raw.Substring(close + 1);
            }
            SplitSheetRange(sheetPart, out startSheet, out endSheet);
        }

        private static void SplitSheetRange(string sheetPart, out string startSheet, out string endSheet)
        {
            startSheet = sheetPart ?? string.Empty;
            endSheet = string.Empty;
            int colon = startSheet.IndexOf(':');
            if (colon > 0 && colon < startSheet.Length - 1)
            {
                endSheet = startSheet.Substring(colon + 1);
                startSheet = startSheet.Substring(0, colon);
            }
        }

        private static bool TryReadRefTargetAfterBang(
            string s,
            ref int i,
            int refStart,
            string extBook,
            string startSheet,
            string endSheet,
            string enclosingFunc,
            int argIdx,
            out ParsedReference parsed)
        {
            parsed = null;
            int len = s.Length;
            if (i >= len) return false;

            // Whole-row range after sheet qualifier: Sheet1!1:5 or Sheet1!$2:$10
            if ((s[i] == '$' && i + 1 < len && char.IsDigit(s[i + 1])) || char.IsDigit(s[i]))
            {
                if (TryReadWholeRowSpan(s, i, out int wr1, out _, out int wr2, out _, out int endWr))
                {
                    i = endWr;
                    parsed = new ParsedReference
                    {
                        ExternalWorkbook = extBook,
                        SheetName = startSheet,
                        EndSheetName = endSheet,
                        StartRow = Math.Min(wr1, wr2),
                        EndRow = Math.Max(wr1, wr2),
                        StartCol = 1,
                        EndCol = MaxExcelCols,
                        IsWholeRow = true,
                        RawText = s.Substring(refStart, i - refStart),
                        EnclosingFunction = enclosingFunc,
                        ArgumentIndex = argIdx
                    };
                    return true;
                }
            }

            int tok1Start = i;
            while (i < len && (IsIdentContinueChar(s[i]) || s[i] == '$')) i++;
            string tok1 = s.Substring(tok1Start, i - tok1Start);
            if (tok1.Length == 0) return false;

            bool firstSpill = false;
            if (i < len && s[i] == '#') { firstSpill = true; i++; }

            if (i < len && s[i] == ':')
            {
                int afterColon = i + 1;
                int j = afterColon;

                // Handle redundant same-sheet qualifier on right side: Sheet1!A1:Sheet1!B5 or 'Sheet 1'!A1:'Sheet 1'!B5
                if (j < len && s[j] == '\'')
                {
                    int qPos = j;
                    string rightQuoted = ReadQuotedPrefix(s, ref qPos);
                    if (qPos < len && s[qPos] == '!' &&
                        string.Equals(rightQuoted, startSheet, StringComparison.OrdinalIgnoreCase))
                    {
                        j = qPos + 1;
                    }
                }
                else
                {
                    int probe = j;
                    while (probe < len && (IsIdentContinueChar(s[probe]) || s[probe] == '$')) probe++;
                    if (probe < len && s[probe] == '!' &&
                        string.Equals(s.Substring(j, probe - j), startSheet, StringComparison.OrdinalIgnoreCase))
                    {
                        j = probe + 1;
                    }
                }

                int tok2Start = j;
                while (j < len && (IsIdentContinueChar(s[j]) || s[j] == '$')) j++;
                string tok2 = s.Substring(tok2Start, j - tok2Start);

                if (TryParseCellAddress(tok1, out int r1, out int c1, out _, out _) &&
                    TryParseCellAddress(tok2, out int r2, out int c2, out _, out _))
                {
                    i = j;
                    bool secondSpill = false;
                    if (i < len && s[i] == '#') { secondSpill = true; i++; }
                    parsed = new ParsedReference
                    {
                        ExternalWorkbook = extBook,
                        SheetName = startSheet,
                        EndSheetName = endSheet,
                        StartRow = Math.Min(r1, r2),
                        StartCol = Math.Min(c1, c2),
                        EndRow = Math.Max(r1, r2),
                        EndCol = Math.Max(c1, c2),
                        IsSpillRange = firstSpill || secondSpill,
                        RawText = s.Substring(refStart, i - refStart),
                        EnclosingFunction = enclosingFunc,
                        ArgumentIndex = argIdx
                    };
                    return true;
                }

                if (TryParseWholeColToken(tok1, out int wc1, out _) &&
                    TryParseWholeColToken(tok2, out int wc2, out _))
                {
                    i = j;
                    parsed = new ParsedReference
                    {
                        ExternalWorkbook = extBook,
                        SheetName = startSheet,
                        EndSheetName = endSheet,
                        StartRow = 1,
                        EndRow = MaxExcelRows,
                        StartCol = Math.Min(wc1, wc2),
                        EndCol = Math.Max(wc1, wc2),
                        IsWholeColumn = true,
                        RawText = s.Substring(refStart, i - refStart),
                        EnclosingFunction = enclosingFunc,
                        ArgumentIndex = argIdx
                    };
                    return true;
                }
            }

            if (tok1[0] != '_' && tok1[0] != '\\' &&
                TryParseCellAddress(tok1, out int sr, out int sc, out _, out _))
            {
                parsed = new ParsedReference
                {
                    ExternalWorkbook = extBook,
                    SheetName = startSheet,
                    EndSheetName = endSheet,
                    StartRow = sr,
                    StartCol = sc,
                    EndRow = sr,
                    EndCol = sc,
                    IsSpillRange = firstSpill,
                    RawText = s.Substring(refStart, i - refStart),
                    EnclosingFunction = enclosingFunc,
                    ArgumentIndex = argIdx
                };
                return true;
            }

            // Sheet-qualified defined name or workbook-scoped external name (e.g. Sheet1!LocalName or [Book.xlsx]!GlobalName)
            parsed = new ParsedReference
            {
                ExternalWorkbook = extBook,
                SheetName = startSheet,
                EndSheetName = endSheet,
                DefinedName = tok1,
                RawText = s.Substring(refStart, i - refStart),
                EnclosingFunction = enclosingFunc,
                ArgumentIndex = argIdx
            };
            return true;
        }

        private static bool IsAsciiLetter(char c) => (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z');
        private static bool IsIdentContinueChar(char c) => char.IsLetterOrDigit(c) || c == '_' || c == '.' || c == '\\';
    }
}
