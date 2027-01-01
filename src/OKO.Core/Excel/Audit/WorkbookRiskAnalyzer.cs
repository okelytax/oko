using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace OKO.Core.Excel.Audit
{
    /// <summary>
    /// Runs static, structural, and graph-based risk rules across a <see cref="WorkbookSnapshot"/>
    /// and smart-bundles adjacent identical findings into minimal rectangular A1 blocks.
    /// Uses dense integer formula-only adjacency for circular reference detection (zero edge string explosion).
    /// </summary>
    public static class WorkbookRiskAnalyzer
    {
        private const int MaxFormulaEdgesPerCell = 200;
        private const int MaxGlobalCircularEdges = 1000000;

        private static readonly HashSet<string> VolatileFunctions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "INDIRECT", "OFFSET", "TODAY", "NOW", "RAND", "RANDBETWEEN", "RANDARRAY", "CELL", "INFO"
        };

        private static readonly HashSet<string> AggregationFunctions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "SUM", "AVERAGE", "COUNT", "COUNTA", "MIN", "MAX", "SUBTOTAL"
        };

        private static readonly HashSet<string> TotalLikeFunctions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "SUM", "SUBTOTAL", "AVERAGE", "SUMIF", "SUMIFS", "SUMPRODUCT", "AGGREGATE", "COUNT", "COUNTA", "MIN", "MAX"
        };

        private static readonly HashSet<string> BuiltInExcelNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "_FilterDatabase", "Criteria", "Extract", "Database", "Consolidate_Area", "Sheet_Title",
            "Print_Area", "Print_Titles", "Auto_Open", "Auto_Close", "Auto_Activate", "Auto_Deactivate"
        };

        private sealed class FindingGroup
        {
            public string RuleId;
            public string Title;
            public AuditSeverity Severity;
            public AuditCategory Category;
            public string SheetName;
            public string SampleFormula;
            public string Explanation;
            public string Remediation;
            public string CyclePath;
            public bool IsNonCellFinding;
            public List<Tuple<int, int>> Coords = new List<Tuple<int, int>>();
        }

        private sealed class IndexedFormulaCell
        {
            public int Id;
            public int SheetIndex;
            public string SheetName;
            public int Row;
            public int Col;
            public string Formula;
        }

        public static bool IsBuiltInExcelName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return true;
            if (name.StartsWith("_xl", StringComparison.OrdinalIgnoreCase) ||
                name.StartsWith("Print_", StringComparison.OrdinalIgnoreCase) ||
                name.StartsWith("solver_", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
            return BuiltInExcelNames.Contains(name);
        }

        internal static ParsedFormulaInfo GetOrParseFormula(string formula, Dictionary<string, ParsedFormulaInfo> parseCache)
        {
            if (parseCache == null || string.IsNullOrEmpty(formula))
            {
                return ExcelFormulaReferenceParser.Parse(formula);
            }
            if (!parseCache.TryGetValue(formula, out ParsedFormulaInfo parsed))
            {
                parsed = ExcelFormulaReferenceParser.Parse(formula);
                parseCache[formula] = parsed;
            }
            return parsed;
        }

        /// <summary>
        /// Scope-aware Excel Defined Name resolution: prefers a sheet-scoped name matching
        /// <paramref name="currentSheet"/> before falling back to a workbook-scoped name.
        /// </summary>
        internal static DefinedNameSnapshot ResolveDefinedName(WorkbookSnapshot snapshot, string currentSheet, string name)
        {
            return snapshot?.ResolveDefinedNameFast(currentSheet, name);
        }

        public static WorkbookAuditReport Analyze(
            WorkbookSnapshot snapshot,
            WorkbookAuditOptions options = null,
            Dictionary<string, ParsedFormulaInfo> parseCache = null)
        {
            var opts = options ?? new WorkbookAuditOptions();
            var report = new WorkbookAuditReport
            {
                WorkbookName = snapshot?.WorkbookName ?? string.Empty,
                GeneratedUtc = DateTime.UtcNow
            };
            if (snapshot == null) return report;

            var targetSheets = GetTargetSheets(snapshot, opts);
            var targetSheetSet = new HashSet<string>(targetSheets.Select(s => s.Name), StringComparer.OrdinalIgnoreCase);
            var groups = new Dictionary<string, FindingGroup>(StringComparer.OrdinalIgnoreCase);

            // 1. Broken Defined Names (Workbook-wide; skip internal _xl* names and avoid string-literal false positives)
            foreach (var dn in snapshot.DefinedNames)
            {
                if (dn == null || string.IsNullOrWhiteSpace(dn.Name) || IsBuiltInExcelName(dn.Name)) continue;
                string refTo = dn.RefersTo ?? string.Empty;
                if (IsBrokenDefinedNameRefersTo(refTo))
                {
                    string scopeLabel = string.IsNullOrEmpty(dn.ScopeSheet) ? "(Workbook)" : dn.ScopeSheet;
                    AddFinding(groups, "BROKEN_NAME", $"Broken defined name: {dn.Name}",
                        AuditSeverity.HighRisk, AuditCategory.BrokenName, scopeLabel, 0, 0,
                        "NAME:" + scopeLabel + ":" + dn.Name, refTo,
                        $"Defined name '{dn.Name}' points to an invalid #REF! range.",
                        "Open Name Manager (Ctrl+F3) to repair or delete this broken name.");
                }
            }

            // 2. Per-cell formula & error checks (no full AST cache retained in RAM!)
            foreach (var sheet in targetSheets)
            {
                var summary = new SheetQualitySummary
                {
                    SheetName = sheet.Name,
                    Visibility = sheet.Visibility,
                    NonEmptyCells = sheet.Cells.Count
                };

                foreach (var cell in sheet.Cells.Values)
                {
                    if (cell.HasFormula) summary.FormulaCells++;

                    if (cell.ValueKind == CellValueKind.Error)
                    {
                        string errTxt = string.IsNullOrWhiteSpace(cell.ErrorText) ? "#ERROR!" : cell.ErrorText;
                        AddFinding(groups, "FORMULA_ERROR", $"Formula / cell error ({errTxt})",
                            AuditSeverity.HighRisk, AuditCategory.FormulaErrors, sheet.Name, cell.Row, cell.Col,
                            "ERR:" + errTxt, cell.HasFormula ? cell.Formula : errTxt,
                            $"Cell evaluates to Excel error {errTxt}.",
                            "Trace precedents to resolve the upstream divide-by-zero, broken reference, or lookup miss.");
                    }

                    if (!cell.HasFormula) continue;

                    ParsedFormulaInfo parsed = GetOrParseFormula(cell.Formula, parseCache);
                    string r1c1 = GetCanonicalR1C1(cell);

                    // Literal #REF! inside formula (even if wrapped in IFERROR!)
                    if (parsed.LiteralErrors.Any(e => string.Equals(e, "#REF!", StringComparison.OrdinalIgnoreCase)))
                    {
                        AddFinding(groups, "LITERAL_REF_ERROR", "Broken #REF! inside formula",
                            AuditSeverity.HighRisk, AuditCategory.FormulaErrors, sheet.Name, cell.Row, cell.Col,
                            "LITREF:" + r1c1, cell.Formula,
                            "Formula contains a literal #REF! reference (often caused by deleting a referenced row, column, or sheet).",
                            "Replace the broken #REF! target; if wrapped in IFERROR, the error may be silently hidden.");
                    }

                    CheckIncompleteAggregationRanges(sheet, cell, parsed, r1c1, groups);
                    CheckHardcodedConstants(sheet, cell, parsed, r1c1, opts, groups);

                    // Volatile functions
                    var volatiles = parsed.Functions
                        .Select(f => f.Name)
                        .Where(n => VolatileFunctions.Contains(n))
                        .Distinct(StringComparer.OrdinalIgnoreCase)
                        .ToList();
                    if (volatiles.Count > 0)
                    {
                        string vList = string.Join(", ", volatiles);
                        AddFinding(groups, "VOLATILE_FUNC", $"Volatile function ({vList})",
                            AuditSeverity.Weakness, AuditCategory.VolatileFunction, sheet.Name, cell.Row, cell.Col,
                            "VOL:" + vList + ":" + r1c1, cell.Formula,
                            $"{vList} recalculates on every workbook change, slowing large models and complicating audit reproducibility.",
                            "Consider replacing OFFSET/INDIRECT with INDEX/XMATCH or structured references where practical.");
                    }

                    CheckLookupRisks(sheet, cell, parsed, r1c1, groups);

                    // Broad IFERROR: inspect ONLY functions/errors inside IFERROR's 1st argument!
                    bool broadIfError = parsed.Functions.Any(f =>
                        string.Equals(f.Name, "IFERROR", StringComparison.OrdinalIgnoreCase) &&
                        (f.FirstArgHasErrorLiteral || f.FirstArgHasLookup || f.FirstArgFunctionCount >= 2));
                    if (broadIfError)
                    {
                        AddFinding(groups, "BROAD_IFERROR", "IFERROR masking complex formula or lookup",
                            AuditSeverity.Weakness, AuditCategory.ErrorMasking, sheet.Name, cell.Row, cell.Col,
                            "IFERR:" + r1c1, cell.Formula,
                            "IFERROR suppresses all error types (including #REF! and #NAME?), not just expected #DIV/0! or #N/A outcomes.",
                            "Prefer IFNA for lookups or explicit denominator zero-checks (e.g. IF(denom=0, 0, num/denom)) so structural errors stay visible.");
                    }

                    // Nested IF depth & formula length
                    if (parsed.MaxIfNestingDepth > opts.MaxNestedIfDepth)
                    {
                        AddFinding(groups, "NESTED_IF", $"Deep nested IF ({parsed.MaxIfNestingDepth} levels)",
                            AuditSeverity.Weakness, AuditCategory.ComplexFormula, sheet.Name, cell.Row, cell.Col,
                            "NIF:" + parsed.MaxIfNestingDepth + ":" + r1c1, cell.Formula,
                            $"Formula nests {parsed.MaxIfNestingDepth} IF statements (threshold: {opts.MaxNestedIfDepth}), increasing review error risk.",
                            "Simplify with IFS, SWITCH, XLOOKUP/INDEX-MATCH lookup tables, or helper rows.");
                    }
                    else if (cell.Formula.Length > opts.MaxFormulaLength)
                    {
                        AddFinding(groups, "LONG_FORMULA", $"Very long formula ({cell.Formula.Length} chars)",
                            AuditSeverity.Observation, AuditCategory.ComplexFormula, sheet.Name, cell.Row, cell.Col,
                            "LONG:" + r1c1, cell.Formula,
                            $"Formula exceeds {opts.MaxFormulaLength} characters, making manual review harder.",
                            "Split intermediate steps into labelled helper rows/columns or use LET().");
                    }

                    // External workbook link inside formula
                    if (parsed.HasExternalLink)
                    {
                        string extTarget = string.Join(", ", parsed.References
                            .Where(r => r.IsExternal)
                            .Select(r => ResolveExternalBookLabel(snapshot, r.ExternalWorkbook))
                            .Distinct(StringComparer.OrdinalIgnoreCase));
                        AddFinding(groups, "EXTERNAL_LINK",
                            string.IsNullOrEmpty(extTarget) ? "External workbook link" : $"External link to [{extTarget}]",
                            AuditSeverity.Observation, AuditCategory.ExternalLink, sheet.Name, cell.Row, cell.Col,
                            "EXT:" + extTarget + ":" + r1c1, cell.Formula,
                            "Formula references an external workbook which may break or show stale values when shared.",
                            "Verify the external dependency is intentional, or import required inputs into a dedicated Input tab before sharing.");
                    }
                }

                // 3. Inconsistent horizontal / vertical formula blocks (R1C1 pattern analysis)
                DetectInconsistentFormulasOnSheet(sheet, groups, report.InconsistentCellKeys, report.InconsistentCellKeysBySheet, parseCache);
                report.SheetSummaries.Add(summary);
            }

            // 4. Exact Circular Reference Path Detection (dense int formula-only graph, zero edge string explosion!)
            DetectCircularReferences(snapshot, targetSheetSet, groups, report.CircularPaths, parseCache);

            // 5. Smart Range Bundling
            report.Findings = MaterializeBundledFindings(groups);

            // 6. Roll up counts into report + per-sheet summaries (safe against duplicate sheet names)
            var summaryMap = new Dictionary<string, SheetQualitySummary>(StringComparer.OrdinalIgnoreCase);
            foreach (var sq in report.SheetSummaries)
            {
                if (!summaryMap.ContainsKey(sq.SheetName)) summaryMap[sq.SheetName] = sq;
            }
            foreach (var f in report.Findings)
            {
                if (f.Severity == AuditSeverity.HighRisk) report.HighRiskCount++;
                else if (f.Severity == AuditSeverity.Weakness) report.WeaknessCount++;
                else report.ObservationCount++;

                if (summaryMap.TryGetValue(f.SheetName, out SheetQualitySummary sq))
                {
                    if (f.Severity == AuditSeverity.HighRisk) sq.HighRiskCount++;
                    else if (f.Severity == AuditSeverity.Weakness) sq.WeaknessCount++;
                    else sq.ObservationCount++;
                }
            }

            return report;
        }

        internal static bool IsBrokenDefinedNameRefersTo(string refersTo)
        {
            if (string.IsNullOrWhiteSpace(refersTo)) return false;
            if (!refersTo.StartsWith("=", StringComparison.Ordinal))
            {
                return ExcelFormulaReferenceParser.IsExactErrorLiteral(refersTo) &&
                       string.Equals(refersTo.Trim(), "#REF!", StringComparison.OrdinalIgnoreCase);
            }
            var parsed = ExcelFormulaReferenceParser.Parse(refersTo);
            return parsed.LiteralErrors.Any(e => string.Equals(e, "#REF!", StringComparison.OrdinalIgnoreCase));
        }

        internal static string ResolveExternalBookLabel(WorkbookSnapshot snapshot, string rawExternalBook)
        {
            if (string.IsNullOrWhiteSpace(rawExternalBook)) return string.Empty;
            string trimmed = rawExternalBook.Trim();
            // Open XML stores external links as 1-based numeric indices like [1] -> map to ExternalLinkSources[0]
            if (int.TryParse(trimmed, NumberStyles.None, CultureInfo.InvariantCulture, out int extIdx) &&
                snapshot?.ExternalLinkSources != null &&
                extIdx >= 1 && extIdx <= snapshot.ExternalLinkSources.Count)
            {
                string target = snapshot.ExternalLinkSources[extIdx - 1];
                return NormalizeExternalFileName(target);
            }
            return NormalizeExternalFileName(trimmed);
        }

        internal static string NormalizeExternalFileName(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
            string s = raw.Trim();
            int slash = Math.Max(s.LastIndexOf('/'), s.LastIndexOf('\\'));
            if (slash >= 0 && slash + 1 < s.Length) s = s.Substring(slash + 1);
            try { s = Uri.UnescapeDataString(s); } catch { }
            return s;
        }

        private static void AddFinding(
            Dictionary<string, FindingGroup> groups,
            string ruleId,
            string title,
            AuditSeverity severity,
            AuditCategory category,
            string sheetName,
            int row,
            int col,
            string bundleKey,
            string sampleFormula,
            string explanation,
            string remediation,
            string cyclePath = "")
        {
            string key = (sheetName ?? string.Empty) + "|" + ruleId + "|" + (bundleKey ?? string.Empty);
            if (!groups.TryGetValue(key, out FindingGroup g))
            {
                g = new FindingGroup
                {
                    RuleId = ruleId,
                    Title = title,
                    Severity = severity,
                    Category = category,
                    SheetName = sheetName ?? string.Empty,
                    SampleFormula = sampleFormula ?? string.Empty,
                    Explanation = explanation ?? string.Empty,
                    Remediation = remediation ?? string.Empty,
                    CyclePath = cyclePath ?? string.Empty,
                    IsNonCellFinding = row <= 0 || col <= 0
                };
                groups[key] = g;
            }
            if (row > 0 && col > 0)
            {
                g.Coords.Add(Tuple.Create(row, col));
            }
        }

        private static List<SheetSnapshot> GetTargetSheets(WorkbookSnapshot snapshot, WorkbookAuditOptions opts)
        {
            if (opts.Scope == AuditScanScope.ActiveSheet && !string.IsNullOrWhiteSpace(opts.ActiveSheetName))
            {
                var found = snapshot.FindSheet(opts.ActiveSheetName);
                if (found != null) return new List<SheetSnapshot> { found };
            }
            return snapshot.Sheets.ToList();
        }

        private static void CheckIncompleteAggregationRanges(
            SheetSnapshot sheet,
            CellSnapshot cell,
            ParsedFormulaInfo parsed,
            string r1c1,
            Dictionary<string, FindingGroup> groups)
        {
            foreach (var r in parsed.References)
            {
                if (r.IsExternal || !string.IsNullOrEmpty(r.EndSheetName) || r.IsWholeColumn || r.IsWholeRow) continue;
                if (string.IsNullOrEmpty(r.EnclosingFunction) || !AggregationFunctions.Contains(r.EnclosingFunction)) continue;
                if (r.StartRow == r.EndRow && r.StartCol == r.EndCol) continue;

                // Only check same-sheet ranges
                if (!string.IsNullOrEmpty(r.SheetName) && !string.Equals(r.SheetName, sheet.Name, StringComparison.OrdinalIgnoreCase)) continue;

                // Vertical range (single column, multiple rows)
                if (r.StartCol == r.EndCol && r.EndRow > r.StartRow)
                {
                    // Suppress cumulative/YTD/rolling formulas copied vertically (same R1C1 in cell above or below)
                    if (SharesR1C1WithNeighbor(sheet, cell.Row - 1, cell.Col, r1c1) ||
                        SharesR1C1WithNeighbor(sheet, cell.Row + 1, cell.Col, r1c1))
                    {
                        continue;
                    }

                    int col = r.StartCol;
                    int belowRow = r.EndRow + 1;
                    if (!(belowRow == cell.Row && col == cell.Col) &&
                        sheet.TryGetCell(belowRow, col, out CellSnapshot below) &&
                        IsNumericDataCell(below) && !IsTotalLikeFormula(below))
                    {
                        AddIncompleteRangeFinding(sheet, cell, r, ExcelFormulaReferenceParser.FormatCellAddress(belowRow, col), r1c1, groups);
                        return;
                    }

                    int aboveRow = r.StartRow - 1;
                    if (aboveRow >= 1 && !(aboveRow == cell.Row && col == cell.Col) &&
                        sheet.TryGetCell(aboveRow, col, out CellSnapshot above) &&
                        IsNumericDataCell(above) && !LooksLikeYearOrDateHeader(sheet, above) && !IsTotalLikeFormula(above))
                    {
                        AddIncompleteRangeFinding(sheet, cell, r, ExcelFormulaReferenceParser.FormatCellAddress(aboveRow, col), r1c1, groups);
                        return;
                    }
                }
                // Horizontal range (single row, multiple columns)
                else if (r.StartRow == r.EndRow && r.EndCol > r.StartCol)
                {
                    // Suppress cumulative/YTD/rolling formulas copied horizontally (same R1C1 in cell left or right)
                    if (SharesR1C1WithNeighbor(sheet, cell.Row, cell.Col - 1, r1c1) ||
                        SharesR1C1WithNeighbor(sheet, cell.Row, cell.Col + 1, r1c1))
                    {
                        continue;
                    }

                    int row = r.StartRow;
                    int rightCol = r.EndCol + 1;
                    if (!(row == cell.Row && rightCol == cell.Col) &&
                        sheet.TryGetCell(row, rightCol, out CellSnapshot right) &&
                        IsNumericDataCell(right) && !IsTotalLikeFormula(right))
                    {
                        AddIncompleteRangeFinding(sheet, cell, r, ExcelFormulaReferenceParser.FormatCellAddress(row, rightCol), r1c1, groups);
                        return;
                    }

                    int leftCol = r.StartCol - 1;
                    if (leftCol >= 1 && !(row == cell.Row && leftCol == cell.Col) &&
                        sheet.TryGetCell(row, leftCol, out CellSnapshot left) &&
                        IsNumericDataCell(left) && !LooksLikeYearOrDateHeader(sheet, left) && !IsTotalLikeFormula(left))
                    {
                        AddIncompleteRangeFinding(sheet, cell, r, ExcelFormulaReferenceParser.FormatCellAddress(row, leftCol), r1c1, groups);
                        return;
                    }
                }
            }
        }

        private static bool SharesR1C1WithNeighbor(SheetSnapshot sheet, int row, int col, string r1c1)
        {
            if (row < 1 || col < 1) return false;
            if (!sheet.TryGetCell(row, col, out CellSnapshot nb) || !nb.HasFormula) return false;
            return string.Equals(GetCanonicalR1C1(nb), r1c1, StringComparison.OrdinalIgnoreCase);
        }

        private static void AddIncompleteRangeFinding(
            SheetSnapshot sheet,
            CellSnapshot cell,
            ParsedReference rangeRef,
            string omittedAddr,
            string r1c1,
            Dictionary<string, FindingGroup> groups)
        {
            AddFinding(groups, "INCOMPLETE_RANGE",
                $"Incomplete {rangeRef.EnclosingFunction} range (adjacent numeric cell omitted)",
                AuditSeverity.HighRisk, AuditCategory.IncompleteRange, sheet.Name, cell.Row, cell.Col,
                "INCRNG:" + rangeRef.EnclosingFunction + ":" + r1c1, cell.Formula,
                $"{rangeRef.EnclosingFunction}({rangeRef.RawText}) stops directly next to populated numeric cell {omittedAddr}.",
                $"Verify whether {omittedAddr} should be included in {rangeRef.EnclosingFunction}({rangeRef.RawText}).");
        }

        private static void CheckHardcodedConstants(
            SheetSnapshot sheet,
            CellSnapshot cell,
            ParsedFormulaInfo parsed,
            string r1c1,
            WorkbookAuditOptions opts,
            Dictionary<string, FindingGroup> groups)
        {
            var flagged = new List<string>();
            foreach (var lit in parsed.NumericLiterals)
            {
                if (lit.IsStructuralArgument) continue;
                if (opts.AllowedFormulaConstants.Contains(lit.Value) ||
                    opts.AllowedFormulaConstants.Contains(Math.Abs(lit.Value)))
                {
                    continue;
                }
                flagged.Add(lit.RawText);
            }
            if (flagged.Count > 0)
            {
                string sampleNums = string.Join(", ", flagged.Distinct().Take(4));
                AddFinding(groups, "HARDCODED_CONSTANT", $"Hardcoded constant in formula ({sampleNums})",
                    AuditSeverity.Weakness, AuditCategory.HardcodedConstant, sheet.Name, cell.Row, cell.Col,
                    "HARD:" + r1c1, cell.Formula,
                    $"Formula embeds literal numeric value(s) ({sampleNums}) instead of referencing a dedicated input cell.",
                    "Move model assumptions (tax rates, growth rates, scaling inputs) into dedicated Input cells and reference them.");
            }
        }

        private static void CheckLookupRisks(
            SheetSnapshot sheet,
            CellSnapshot cell,
            ParsedFormulaInfo parsed,
            string r1c1,
            Dictionary<string, FindingGroup> groups)
        {
            bool flaggedVlookup = false;
            bool flaggedMatch = false;
            bool flaggedLookup = false;

            foreach (var fn in parsed.Functions)
            {
                if (string.Equals(fn.Name, "VLOOKUP", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(fn.Name, "HLOOKUP", StringComparison.OrdinalIgnoreCase))
                {
                    bool omitted = fn.ArgumentCount > 0 && fn.ArgumentCount < 4;
                    bool explicitApprox = fn.ArgumentCount >= 4 && IsExplicitApproximateLookupArg(fn.LookupMatchArgText, allowMinusOne: false);
                    if ((omitted || explicitApprox) && !flaggedVlookup)
                    {
                        flaggedVlookup = true;
                        AddFinding(groups, "APPROX_LOOKUP",
                            omitted ? $"{fn.Name} defaults to approximate match" : $"{fn.Name} uses explicit approximate match ({fn.LookupMatchArgText})",
                            omitted ? AuditSeverity.Weakness : AuditSeverity.Observation,
                            AuditCategory.LookupRisk, sheet.Name, cell.Row, cell.Col,
                            "APX:" + fn.Name + ":" + (omitted ? "OMIT" : "EXP") + ":" + r1c1, cell.Formula,
                            omitted
                                ? $"{fn.Name} omits its 4th argument, defaulting to TRUE (approximate match) which returns silently wrong values on unsorted tables."
                                : $"{fn.Name} explicitly requests approximate matching ({fn.LookupMatchArgText}); confirm the lookup key column is strictly sorted ascending.",
                            $"Specify FALSE/0 as the 4th argument in {fn.Name} or migrate to XLOOKUP / INDEX-MATCH(..., 0).");
                    }
                    continue;
                }

                if (string.Equals(fn.Name, "MATCH", StringComparison.OrdinalIgnoreCase))
                {
                    bool omitted = fn.ArgumentCount > 0 && fn.ArgumentCount < 3;
                    bool explicitApprox = fn.ArgumentCount >= 3 && IsExplicitApproximateLookupArg(fn.LookupMatchArgText, allowMinusOne: true);
                    if ((omitted || explicitApprox) && !flaggedMatch)
                    {
                        flaggedMatch = true;
                        AddFinding(groups, "APPROX_MATCH",
                            omitted ? "MATCH defaults to approximate match" : $"MATCH uses approximate match ({fn.LookupMatchArgText})",
                            omitted ? AuditSeverity.Weakness : AuditSeverity.Observation,
                            AuditCategory.LookupRisk, sheet.Name, cell.Row, cell.Col,
                            "APX:MATCH:" + (omitted ? "OMIT" : "EXP") + ":" + r1c1, cell.Formula,
                            omitted
                                ? "MATCH omits its 3rd argument (match_type), defaulting to 1 (less-than approximate match requiring ascending sort)."
                                : $"MATCH specifies approximate match_type {fn.LookupMatchArgText}; confirm the lookup vector is sorted accordingly.",
                            "Pass 0 as the 3rd argument in MATCH for exact matching.");
                    }
                    continue;
                }

                if (string.Equals(fn.Name, "LOOKUP", StringComparison.OrdinalIgnoreCase) && !flaggedLookup)
                {
                    flaggedLookup = true;
                    AddFinding(groups, "APPROX_LOOKUP", "Legacy LOOKUP always uses approximate match",
                        AuditSeverity.Weakness, AuditCategory.LookupRisk, sheet.Name, cell.Row, cell.Col,
                        "APX:LOOKUP:" + r1c1, cell.Formula,
                        "Excel's legacy LOOKUP function always performs approximate matching and returns wrong results if the vector is unsorted.",
                        "Replace LOOKUP with XLOOKUP or INDEX/MATCH(..., 0).");
                }
            }
        }

        private static bool IsExplicitApproximateLookupArg(string argText, bool allowMinusOne)
        {
            if (string.IsNullOrWhiteSpace(argText)) return false;
            string t = argText.Trim();
            if (string.Equals(t, "TRUE", StringComparison.OrdinalIgnoreCase) || t == "1") return true;
            if (allowMinusOne && t == "-1") return true;
            return false;
        }

        private static void DetectInconsistentFormulasOnSheet(
            SheetSnapshot sheet,
            Dictionary<string, FindingGroup> groups,
            HashSet<string> inconsistentCellKeys,
            Dictionary<string, HashSet<long>> inconsistentBySheet,
            Dictionary<string, ParsedFormulaInfo> parseCache)
        {
            if (sheet.Cells.Count < 3) return;

            var flaggedHere = new HashSet<long>();
            var horizontalConsistentCells = new HashSet<long>();

            // A. Horizontal contiguous runs (same row, consecutive non-empty columns with >= 3 cells)
            foreach (var rowGrp in sheet.Cells.Values.GroupBy(c => c.Row))
            {
                var ordered = rowGrp.OrderBy(c => c.Col).ToList();
                var run = new List<CellSnapshot>();
                for (int i = 0; i < ordered.Count; i++)
                {
                    if (run.Count == 0 || ordered[i].Col == run[run.Count - 1].Col + 1)
                    {
                        run.Add(ordered[i]);
                    }
                    else
                    {
                        EvaluateRunForInconsistency(sheet.Name, run, "row", flaggedHere, horizontalConsistentCells, groups, inconsistentCellKeys, inconsistentBySheet, parseCache);
                        run.Clear();
                        run.Add(ordered[i]);
                    }
                }
                EvaluateRunForInconsistency(sheet.Name, run, "row", flaggedHere, horizontalConsistentCells, groups, inconsistentCellKeys, inconsistentBySheet, parseCache);
            }

            // B. Vertical contiguous runs (same column, consecutive non-empty rows with >= 3 cells)
            //    NEVER flag a cell that already participates in a consistent horizontal time-series row!
            foreach (var colGrp in sheet.Cells.Values.GroupBy(c => c.Col))
            {
                var ordered = colGrp.OrderBy(c => c.Row).ToList();
                var run = new List<CellSnapshot>();
                for (int i = 0; i < ordered.Count; i++)
                {
                    if (run.Count == 0 || ordered[i].Row == run[run.Count - 1].Row + 1)
                    {
                        run.Add(ordered[i]);
                    }
                    else
                    {
                        EvaluateRunForInconsistency(sheet.Name, run, "column", flaggedHere, horizontalConsistentCells, groups, inconsistentCellKeys, inconsistentBySheet, parseCache);
                        run.Clear();
                        run.Add(ordered[i]);
                    }
                }
                EvaluateRunForInconsistency(sheet.Name, run, "column", flaggedHere, horizontalConsistentCells, groups, inconsistentCellKeys, inconsistentBySheet, parseCache);
            }
        }

        private static void EvaluateRunForInconsistency(
            string sheetName,
            List<CellSnapshot> run,
            string axis,
            HashSet<long> flaggedHere,
            HashSet<long> horizontalConsistentCells,
            Dictionary<string, FindingGroup> groups,
            HashSet<string> inconsistentCellKeys,
            Dictionary<string, HashSet<long>> inconsistentBySheet,
            Dictionary<string, ParsedFormulaInfo> parseCache)
        {
            if (run.Count < 3) return;
            bool isRowPass = axis == "row";

            // Skip leading text label column(s) when locating the first data cell of a series
            int firstDataIdx = 0;
            while (firstDataIdx < run.Count && !run[firstDataIdx].HasFormula && run[firstDataIdx].ValueKind == CellValueKind.Text)
            {
                firstDataIdx++;
            }
            int dataLen = run.Count - firstDataIdx;
            if (dataLen < 3) return;

            var sigs = new string[run.Count];
            var formulaSigs = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            int totalFormulas = 0;
            for (int i = firstDataIdx; i < run.Count; i++)
            {
                if (!run[i].HasFormula) continue;
                totalFormulas++;
                string sig = GetCanonicalR1C1(run[i]);
                sigs[i] = sig;
                formulaSigs[sig] = formulaSigs.TryGetValue(sig, out int cnt) ? cnt + 1 : 1;
            }
            if (totalFormulas < 2 || totalFormulas * 5 < dataLen * 3) return;

            var dominant = formulaSigs.OrderByDescending(kv => kv.Value).First();
            if (dominant.Value < 2 || dominant.Value * 2 < dataLen) return;

            // Record horizontally consistent formula cells so the vertical pass never blasts horizontal rows (e.g. Gross Profit =B2-B3)
            if (isRowPass)
            {
                for (int i = firstDataIdx; i < run.Count; i++)
                {
                    if (sigs[i] == null) continue;
                    bool sameLeft = i > firstDataIdx && string.Equals(sigs[i], sigs[i - 1], StringComparison.OrdinalIgnoreCase);
                    bool sameRight = i + 1 < run.Count && string.Equals(sigs[i], sigs[i + 1], StringComparison.OrdinalIgnoreCase);
                    if (sameLeft || sameRight)
                    {
                        horizontalConsistentCells.Add(SheetSnapshot.CellKey(run[i].Row, run[i].Col));
                    }
                }
            }

            for (int i = firstDataIdx; i < run.Count; i++)
            {
                var cell = run[i];
                long ck = SheetSnapshot.CellKey(cell.Row, cell.Col);

                if (!isRowPass && horizontalConsistentCells.Contains(ck)) continue;

                // Skip summary/total cells at the start or end (including penultimate total followed by % / ratio column)
                if (cell.HasFormula && IsTotalLikeFormula(cell, parseCache) &&
                    (i == firstDataIdx || i == run.Count - 1 || (i == run.Count - 2 && isRowPass)))
                {
                    continue;
                }

                bool matchesDominant = cell.HasFormula && string.Equals(sigs[i], dominant.Key, StringComparison.OrdinalIgnoreCase);
                if (matchesDominant) continue;

                bool leftDom = i > firstDataIdx && run[i - 1].HasFormula && string.Equals(sigs[i - 1], dominant.Key, StringComparison.OrdinalIgnoreCase);
                bool rightDom = i + 1 < run.Count && run[i + 1].HasFormula && string.Equals(sigs[i + 1], dominant.Key, StringComparison.OrdinalIgnoreCase);
                bool twoLeftDom = i - 2 >= firstDataIdx && leftDom && run[i - 2].HasFormula && string.Equals(sigs[i - 2], dominant.Key, StringComparison.OrdinalIgnoreCase);

                bool isHardcodeOverride = !cell.HasFormula && cell.ValueKind == CellValueKind.Number &&
                    ((leftDom && rightDom) || (i == run.Count - 1 && twoLeftDom));

                bool isOpeningPeriod = (i == firstDataIdx && dataLen >= 3);
                bool isFormulaBreak = cell.HasFormula && (leftDom || rightDom) &&
                    (!isOpeningPeriod || (leftDom && rightDom));

                if (!isHardcodeOverride && !isFormulaBreak) continue;
                if (!flaggedHere.Add(ck)) continue;

                inconsistentCellKeys.Add(BuildCellKey(sheetName, cell.Row, cell.Col));
                if (inconsistentBySheet != null)
                {
                    if (!inconsistentBySheet.TryGetValue(sheetName, out var sheetSet))
                    {
                        sheetSet = new HashSet<long>();
                        inconsistentBySheet[sheetName] = sheetSet;
                    }
                    sheetSet.Add(ck);
                }
                string ruleId = isHardcodeOverride ? "HARDCODE_IN_FORMULA_BLOCK" : "INCONSISTENT_FORMULA";
                string title = isHardcodeOverride
                    ? $"Hardcoded number interrupting {axis} formula series"
                    : $"Inconsistent formula in {axis} series";
                string sample = cell.HasFormula ? cell.Formula : cell.DisplayValue;

                AddFinding(groups, ruleId, title, AuditSeverity.HighRisk, AuditCategory.InconsistentFormula,
                    sheetName, cell.Row, cell.Col,
                    ruleId + ":" + axis + ":" + (cell.HasFormula ? sigs[i] : "NUM"), sample,
                    isHardcodeOverride
                        ? $"Cell holds hardcoded value '{cell.DisplayValue}' interrupting identical formulas ({dominant.Key})."
                        : $"Formula pattern differs from adjacent {axis} neighbours (dominant R1C1: {dominant.Key}).",
                    "Confirm whether this override is intentional or restore the consistent formula across the block.");
            }
        }

        private static void DetectCircularReferences(
            WorkbookSnapshot snapshot,
            HashSet<string> targetSheetSet,
            Dictionary<string, FindingGroup> groups,
            List<string> circularPaths,
            Dictionary<string, ParsedFormulaInfo> parseCache)
        {
            // 1. Index ONLY formula cells with dense integer IDs (0 .. N-1). Constants can never participate in cycles!
            //    Index formulas per sheet by column -> row-sorted list so wide range lookups are O(log F_col) instead of O(F_sheet)!
            var formulaCells = new List<IndexedFormulaCell>();
            var sheetIndexByName = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var formulaIdBySheetAndKey = new List<Dictionary<long, int>>(snapshot.Sheets.Count);
            var formulaBySheetCol = new List<Dictionary<int, List<IndexedFormulaCell>>>(snapshot.Sheets.Count);
            var sortedColsBySheet = new List<int[]>(snapshot.Sheets.Count);

            for (int si = 0; si < snapshot.Sheets.Count; si++)
            {
                var sh = snapshot.Sheets[si];
                if (!sheetIndexByName.ContainsKey(sh.Name)) sheetIndexByName[sh.Name] = si;
                var cellIdMap = new Dictionary<long, int>();
                var byCol = new Dictionary<int, List<IndexedFormulaCell>>();

                foreach (var cell in sh.Cells.Values)
                {
                    if (!cell.HasFormula) continue;
                    int id = formulaCells.Count;
                    var item = new IndexedFormulaCell
                    {
                        Id = id,
                        SheetIndex = si,
                        SheetName = sh.Name,
                        Row = cell.Row,
                        Col = cell.Col,
                        Formula = cell.Formula
                    };
                    formulaCells.Add(item);
                    cellIdMap[SheetSnapshot.CellKey(cell.Row, cell.Col)] = id;
                    if (!byCol.TryGetValue(cell.Col, out var colList))
                    {
                        colList = new List<IndexedFormulaCell>();
                        byCol[cell.Col] = colList;
                    }
                    colList.Add(item);
                }

                int[] cols = new int[byCol.Count];
                int ci = 0;
                foreach (var kv in byCol)
                {
                    kv.Value.Sort((a, b) => a.Row.CompareTo(b.Row));
                    cols[ci++] = kv.Key;
                }
                Array.Sort(cols);

                formulaIdBySheetAndKey.Add(cellIdMap);
                formulaBySheetCol.Add(byCol);
                sortedColsBySheet.Add(cols);
            }

            int n = formulaCells.Count;
            if (n == 0) return;

            // Pre-parse Defined Name RefersTo once keyed by DefinedNameSnapshot reference
            var parsedNames = new Dictionary<DefinedNameSnapshot, ParsedFormulaInfo>();
            foreach (var dn in snapshot.DefinedNames)
            {
                if (dn != null && !string.IsNullOrWhiteSpace(dn.RefersTo) && dn.RefersTo.StartsWith("=", StringComparison.Ordinal))
                {
                    parsedNames[dn] = GetOrParseFormula(dn.RefersTo, parseCache);
                }
            }

            // 2. Build compact int[][] adjacency list with zero edge strings and strict global memory cap
            var adj = new List<int>[n];
            int totalEdges = 0;
            var scratchTargets = new HashSet<int>();
            var visitedNames = new HashSet<DefinedNameSnapshot>();

            for (int id = 0; id < n; id++)
            {
                var src = formulaCells[id];
                scratchTargets.Clear();
                visitedNames.Clear();

                ParsedFormulaInfo parsed = GetOrParseFormula(src.Formula, parseCache);
                CollectFormulaTargetsInt(
                    snapshot, src.SheetName, src.SheetIndex, src.Row, src.Col, id, parsed,
                    parsedNames, sheetIndexByName, formulaIdBySheetAndKey, formulaBySheetCol, sortedColsBySheet,
                    scratchTargets, visitedNames, depth: 0);

                if (scratchTargets.Count > 0)
                {
                    int take = Math.Min(scratchTargets.Count, MaxFormulaEdgesPerCell);
                    if (totalEdges + take > MaxGlobalCircularEdges) take = Math.Max(0, MaxGlobalCircularEdges - totalEdges);
                    if (take > 0)
                    {
                        var list = new List<int>(take);
                        foreach (int t in scratchTargets)
                        {
                            list.Add(t);
                            if (list.Count >= take) break;
                        }
                        adj[id] = list;
                        totalEdges += list.Count;
                    }
                }
            }

            // 3. Iterative Tarjan SCC over dense int indices (zero boxing, zero IEnumerator leaks)
            int[] indices = new int[n];
            int[] lowlink = new int[n];
            bool[] onStack = new bool[n];
            for (int i = 0; i < n; i++) indices[i] = -1;

            var tarjanStack = new Stack<int>();
            var callStack = new Stack<long>(); // pack (nodeId << 32) | edgeIdx
            var sccs = new List<List<int>>();
            int nextIndex = 0;

            for (int start = 0; start < n; start++)
            {
                if (indices[start] != -1 || adj[start] == null) continue;

                indices[start] = lowlink[start] = nextIndex++;
                tarjanStack.Push(start);
                onStack[start] = true;
                callStack.Push(((long)start << 32) | 0L);

                while (callStack.Count > 0)
                {
                    long frame = callStack.Pop();
                    int cur = (int)(frame >> 32);
                    int edgeIdx = (int)(frame & 0xFFFFFFFFL);
                    var edges = adj[cur];

                    if (edges != null && edgeIdx < edges.Count)
                    {
                        callStack.Push(((long)cur << 32) | (uint)(edgeIdx + 1));
                        int w = edges[edgeIdx];
                        if (indices[w] == -1)
                        {
                            indices[w] = lowlink[w] = nextIndex++;
                            tarjanStack.Push(w);
                            onStack[w] = true;
                            callStack.Push(((long)w << 32) | 0L);
                        }
                        else if (onStack[w])
                        {
                            if (indices[w] < lowlink[cur]) lowlink[cur] = indices[w];
                        }
                    }
                    else
                    {
                        if (lowlink[cur] == indices[cur])
                        {
                            var comp = new List<int>();
                            while (true)
                            {
                                int w = tarjanStack.Pop();
                                onStack[w] = false;
                                comp.Add(w);
                                if (w == cur) break;
                            }
                            sccs.Add(comp);
                        }
                        if (callStack.Count > 0)
                        {
                            int parent = (int)(callStack.Peek() >> 32);
                            if (lowlink[cur] < lowlink[parent]) lowlink[parent] = lowlink[cur];
                        }
                    }
                }
            }

            // 4. Emit shortest exact cycle path for every cyclic SCC touching targetSheetSet
            int cycleIdx = 0;
            foreach (var scc in sccs)
            {
                bool isCycle = scc.Count > 1 || (scc.Count == 1 && adj[scc[0]] != null && adj[scc[0]].Contains(scc[0]));
                if (!isCycle) continue;
                if (!scc.Any(id => targetSheetSet.Contains(formulaCells[id].SheetName))) continue;

                cycleIdx++;
                List<int> pathIds = ExtractShortestCyclePathInt(scc, adj);
                string formattedPath = string.Join(" -> ", pathIds.Select(id => FormatFriendlyCell(formulaCells[id])));
                circularPaths.Add(formattedPath);

                int anchorId = pathIds.FirstOrDefault(id => targetSheetSet.Contains(formulaCells[id].SheetName));
                var meta = formulaCells[anchorId];
                AddFinding(groups, "CIRCULAR_REF",
                    $"Circular reference loop ({Math.Max(1, pathIds.Count - 1)} cell(s))",
                    AuditSeverity.HighRisk, AuditCategory.CircularReference,
                    meta.SheetName, meta.Row, meta.Col,
                    "CIRC:" + cycleIdx, meta.Formula,
                    "Exact dependency cycle detected: " + formattedPath,
                    "Break the cycle by removing the self-reference or separating iterative logic (e.g. interest on opening balance).",
                    formattedPath);
            }
        }

        private static void CollectFormulaTargetsInt(
            WorkbookSnapshot snapshot,
            string currentSheet,
            int srcSheetIdx,
            int srcRow,
            int srcCol,
            int srcId,
            ParsedFormulaInfo parsed,
            Dictionary<DefinedNameSnapshot, ParsedFormulaInfo> parsedNames,
            Dictionary<string, int> sheetIndexByName,
            List<Dictionary<long, int>> formulaIdBySheetAndKey,
            List<Dictionary<int, List<IndexedFormulaCell>>> formulaBySheetCol,
            List<int[]> sortedColsBySheet,
            HashSet<int> targets,
            HashSet<DefinedNameSnapshot> visitedNames,
            int depth)
        {
            if (parsed == null || depth > 5 || targets.Count >= MaxFormulaEdgesPerCell) return;

            foreach (var r in parsed.References)
            {
                if (targets.Count >= MaxFormulaEdgesPerCell) break;
                if (r.IsExternal) continue;

                // Sheet-qualified Defined Name: Sheet1!LocalName
                if (!string.IsNullOrEmpty(r.DefinedName))
                {
                    var qualifiedDn = ResolveDefinedName(snapshot, string.IsNullOrEmpty(r.SheetName) ? currentSheet : r.SheetName, r.DefinedName);
                    if (qualifiedDn != null && visitedNames.Add(qualifiedDn) && parsedNames.TryGetValue(qualifiedDn, out var qParsed))
                    {
                        string dnSheet = string.IsNullOrEmpty(qualifiedDn.ScopeSheet) ? (string.IsNullOrEmpty(r.SheetName) ? currentSheet : r.SheetName) : qualifiedDn.ScopeSheet;
                        CollectFormulaTargetsInt(snapshot, dnSheet, srcSheetIdx, srcRow, srcCol, srcId, qParsed,
                            parsedNames, sheetIndexByName, formulaIdBySheetAndKey, formulaBySheetCol, sortedColsBySheet, targets, visitedNames, depth + 1);
                    }
                    continue;
                }

                if (r.StartRow <= 0 || r.StartCol <= 0) continue;

                var resolvedSheets = ResolveReferenceSheets(snapshot, currentSheet, r.SheetName, r.EndSheetName);
                foreach (var ts in resolvedSheets)
                {
                    if (!sheetIndexByName.TryGetValue(ts.Name, out int tsi)) continue;
                    var idMap = formulaIdBySheetAndKey[tsi];
                    if (idMap.Count == 0) continue;

                    // Always check exact direct self-containment regardless of range size!
                    if (tsi == srcSheetIdx &&
                        srcRow >= r.StartRow && srcRow <= r.EndRow &&
                        srcCol >= r.StartCol && srcCol <= r.EndCol)
                    {
                        targets.Add(srcId);
                    }

                    long area = (long)(r.EndRow - r.StartRow + 1) * (r.EndCol - r.StartCol + 1);
                    if (area <= 256)
                    {
                        for (int rr = r.StartRow; rr <= r.EndRow && targets.Count < MaxFormulaEdgesPerCell; rr++)
                        {
                            for (int cc = r.StartCol; cc <= r.EndCol && targets.Count < MaxFormulaEdgesPerCell; cc++)
                            {
                                if (idMap.TryGetValue(SheetSnapshot.CellKey(rr, cc), out int targetId))
                                {
                                    targets.Add(targetId);
                                }
                            }
                        }
                    }
                    else
                    {
                        // Binary-search only formula columns/rows intersecting [StartCol..EndCol] x [StartRow..EndRow]
                        int[] cols = sortedColsBySheet[tsi];
                        if (cols.Length == 0) continue;
                        var byCol = formulaBySheetCol[tsi];
                        int colPos = Array.BinarySearch(cols, r.StartCol);
                        if (colPos < 0) colPos = ~colPos;

                        for (int ci = colPos; ci < cols.Length && cols[ci] <= r.EndCol && targets.Count < MaxFormulaEdgesPerCell; ci++)
                        {
                            var colList = byCol[cols[ci]];
                            int lo = LowerBoundRow(colList, r.StartRow);
                            for (int k = lo; k < colList.Count && colList[k].Row <= r.EndRow && targets.Count < MaxFormulaEdgesPerCell; k++)
                            {
                                targets.Add(colList[k].Id);
                            }
                        }
                    }
                }
            }

            // Expand BOTH ordinary Defined Names (Identifiers) AND custom LAMBDA Defined Names (Functions)!
            foreach (string ident in parsed.Identifiers)
            {
                if (targets.Count >= MaxFormulaEdgesPerCell) break;
                var dn = ResolveDefinedName(snapshot, currentSheet, ident);
                if (dn != null && visitedNames.Add(dn) && parsedNames.TryGetValue(dn, out var dnParsed))
                {
                    string dnSheet = string.IsNullOrEmpty(dn.ScopeSheet) ? currentSheet : dn.ScopeSheet;
                    CollectFormulaTargetsInt(snapshot, dnSheet, srcSheetIdx, srcRow, srcCol, srcId, dnParsed,
                        parsedNames, sheetIndexByName, formulaIdBySheetAndKey, formulaBySheetCol, sortedColsBySheet, targets, visitedNames, depth + 1);
                }
            }
            foreach (var fn in parsed.Functions)
            {
                if (targets.Count >= MaxFormulaEdgesPerCell) break;
                var dn = ResolveDefinedName(snapshot, currentSheet, fn.Name);
                if (dn != null && visitedNames.Add(dn) && parsedNames.TryGetValue(dn, out var dnParsed))
                {
                    string dnSheet = string.IsNullOrEmpty(dn.ScopeSheet) ? currentSheet : dn.ScopeSheet;
                    CollectFormulaTargetsInt(snapshot, dnSheet, srcSheetIdx, srcRow, srcCol, srcId, dnParsed,
                        parsedNames, sheetIndexByName, formulaIdBySheetAndKey, formulaBySheetCol, sortedColsBySheet, targets, visitedNames, depth + 1);
                }
            }
        }

        private static int LowerBoundRow(List<IndexedFormulaCell> sortedByRow, int targetRow)
        {
            int lo = 0;
            int hi = sortedByRow.Count;
            while (lo < hi)
            {
                int mid = lo + ((hi - lo) >> 1);
                if (sortedByRow[mid].Row < targetRow) lo = mid + 1;
                else hi = mid;
            }
            return lo;
        }

        private static List<int> ExtractShortestCyclePathInt(List<int> scc, List<int>[] adj)
        {
            var sccSet = new HashSet<int>(scc);
            int start = scc.Min();
            if (adj[start] != null && adj[start].Contains(start))
            {
                return new List<int> { start, start };
            }

            var parent = new Dictionary<int, int>();
            var queue = new Queue<int>();
            if (adj[start] != null)
            {
                foreach (int nb in adj[start])
                {
                    if (sccSet.Contains(nb) && !parent.ContainsKey(nb))
                    {
                        parent[nb] = start;
                        queue.Enqueue(nb);
                    }
                }
            }

            while (queue.Count > 0)
            {
                int cur = queue.Dequeue();
                if (cur == start)
                {
                    var path = new List<int> { start };
                    int step = parent[start];
                    var seen = new HashSet<int> { start };
                    int limit = scc.Count + 2;
                    while (step != start && seen.Add(step) && limit-- > 0)
                    {
                        path.Add(step);
                        if (!parent.TryGetValue(step, out step)) break;
                    }
                    path.Add(start);
                    path.Reverse();
                    return path;
                }

                var nexts = adj[cur];
                if (nexts == null) continue;
                for (int i = 0; i < nexts.Count; i++)
                {
                    int nx = nexts[i];
                    if (sccSet.Contains(nx) && !parent.ContainsKey(nx))
                    {
                        parent[nx] = cur;
                        queue.Enqueue(nx);
                    }
                }
            }

            var fallback = scc.OrderBy(x => x).Take(8).ToList();
            fallback.Add(fallback[0]);
            return fallback;
        }

        private static string FormatFriendlyCell(IndexedFormulaCell c)
        {
            return $"{ExcelFormulaReferenceParser.FormatSheetPrefix(c.SheetName)}!{ExcelFormulaReferenceParser.FormatCellAddress(c.Row, c.Col)}";
        }

        internal static List<SheetSnapshot> ResolveReferenceSheets(WorkbookSnapshot snapshot, string currentSheet, string startSheet, string endSheet)
        {
            var list = new List<SheetSnapshot>();
            if (string.IsNullOrEmpty(startSheet))
            {
                var cur = snapshot.FindSheet(currentSheet);
                if (cur != null) list.Add(cur);
                return list;
            }
            if (string.IsNullOrEmpty(endSheet))
            {
                var target = snapshot.FindSheet(startSheet);
                if (target != null) list.Add(target);
                return list;
            }
            int idx1 = snapshot.Sheets.FindIndex(s => string.Equals(s.Name, startSheet, StringComparison.OrdinalIgnoreCase));
            int idx2 = snapshot.Sheets.FindIndex(s => string.Equals(s.Name, endSheet, StringComparison.OrdinalIgnoreCase));
            if (idx1 >= 0 && idx2 >= 0)
            {
                int lo = Math.Min(idx1, idx2);
                int hi = Math.Max(idx1, idx2);
                for (int i = lo; i <= hi; i++) list.Add(snapshot.Sheets[i]);
            }
            return list;
        }

        private static List<BundledAuditFinding> MaterializeBundledFindings(Dictionary<string, FindingGroup> groups)
        {
            var bundled = new List<BundledAuditFinding>();

            foreach (var g in groups.Values)
            {
                if (g.IsNonCellFinding || g.Coords.Count == 0)
                {
                    bundled.Add(new BundledAuditFinding
                    {
                        RuleId = g.RuleId,
                        Title = g.Title,
                        Severity = g.Severity,
                        Category = g.Category,
                        SheetName = g.SheetName,
                        RangeAddress = "(Workbook)",
                        CellCount = 1,
                        SampleFormula = g.SampleFormula,
                        Explanation = g.Explanation,
                        Remediation = g.Remediation,
                        CyclePath = g.CyclePath
                    });
                    continue;
                }

                var rects = ExcelFormulaReferenceParser.BundleCellsIntoRectangles(g.Coords);
                foreach (var rect in rects)
                {
                    bundled.Add(new BundledAuditFinding
                    {
                        RuleId = g.RuleId,
                        Title = g.Title,
                        Severity = g.Severity,
                        Category = g.Category,
                        SheetName = g.SheetName,
                        StartRow = rect.Item1,
                        StartCol = rect.Item2,
                        EndRow = rect.Item3,
                        EndCol = rect.Item4,
                        CellCount = rect.Item5,
                        RangeAddress = ExcelFormulaReferenceParser.FormatRangeAddress(rect.Item1, rect.Item2, rect.Item3, rect.Item4),
                        SampleFormula = g.SampleFormula,
                        Explanation = g.Explanation,
                        Remediation = g.Remediation,
                        CyclePath = g.CyclePath
                    });
                }
            }

            return bundled
                .OrderBy(f => (int)f.Severity)
                .ThenBy(f => f.SheetName, StringComparer.OrdinalIgnoreCase)
                .ThenBy(f => (int)f.Category)
                .ThenBy(f => f.StartRow)
                .ThenBy(f => f.StartCol)
                .ToList();
        }

        internal static string GetCanonicalR1C1(CellSnapshot cell)
        {
            if (cell == null) return string.Empty;
            if (!string.IsNullOrWhiteSpace(cell.FormulaR1C1))
            {
                return ExcelFormulaReferenceParser.StripXlfnOutsideStrings(cell.FormulaR1C1, stripXlpm: true).Trim();
            }
            return ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1(cell.Formula, cell.Row, cell.Col).Trim();
        }

        public static string BuildCellKey(string sheetName, int row, int col)
        {
            return $"{sheetName}!{row}:{col}";
        }

        private static bool IsNumericDataCell(CellSnapshot cell)
        {
            if (cell == null) return false;
            if (cell.ValueKind == CellValueKind.Number) return true;
            // For formulas, only count those evaluating to a numeric value (never boolean flags, errors, or blank strings)
            return false;
        }

        private static bool LooksLikeYearOrDateHeader(SheetSnapshot sheet, CellSnapshot cell)
        {
            if (cell == null || cell.HasFormula || !cell.NumericValue.HasValue) return false;
            double v = cell.NumericValue.Value;
            if (Math.Abs(v - Math.Round(v)) > 1e-9) return false;
            // Calendar year header (1990..2100)
            if (v >= 1990 && v <= 2100) return true;
            // Excel date serial (1970-01-01 = 25569 through 2100-12-31 = 73050) in header rows or next to another date serial
            if (v >= 25569 && v <= 73050)
            {
                if (cell.Row <= 5) return true;
                if (IsIntegerDateSerialNeighbor(sheet, cell.Row, cell.Col - 1) ||
                    IsIntegerDateSerialNeighbor(sheet, cell.Row, cell.Col + 1))
                {
                    return true;
                }
            }
            return false;
        }

        private static bool IsIntegerDateSerialNeighbor(SheetSnapshot sheet, int row, int col)
        {
            if (row < 1 || col < 1) return false;
            if (!sheet.TryGetCell(row, col, out CellSnapshot nb) || !nb.NumericValue.HasValue) return false;
            double v = nb.NumericValue.Value;
            return Math.Abs(v - Math.Round(v)) <= 1e-9 && v >= 25569 && v <= 73050;
        }

        private static bool IsTotalLikeFormula(CellSnapshot cell, Dictionary<string, ParsedFormulaInfo> parseCache = null)
        {
            if (cell == null || !cell.HasFormula) return false;
            var parsed = GetOrParseFormula(cell.Formula, parseCache);
            return parsed.Functions.Any(f => TotalLikeFunctions.Contains(f.Name));
        }
    }
}
