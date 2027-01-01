using System;
using System.Collections.Generic;
using System.Linq;

namespace OKO.Core.Excel.Audit
{
    /// <summary>
    /// Classifies every populated cell on a worksheet into compact visual Formula Map codes:
    /// F (unique formula), &gt; (copied across), v (copied down), + (copied both ways),
    /// C (numeric constant), T (text), L (cross-sheet / external / named-range link), E (error), ! (inconsistent anomaly).
    /// </summary>
    public static class FormulaMapBuilder
    {
        public static Dictionary<string, FormulaMapSheet> BuildAll(
            WorkbookSnapshot snapshot,
            WorkbookAuditOptions options = null,
            HashSet<string> inconsistentCellKeys = null,
            Dictionary<string, HashSet<long>> inconsistentBySheet = null,
            Dictionary<string, ParsedFormulaInfo> parseCache = null)
        {
            var result = new Dictionary<string, FormulaMapSheet>(StringComparer.OrdinalIgnoreCase);
            if (snapshot == null) return result;

            IEnumerable<SheetSnapshot> sheets = snapshot.Sheets;
            if (options != null && options.Scope == AuditScanScope.ActiveSheet && !string.IsNullOrWhiteSpace(options.ActiveSheetName))
            {
                var active = snapshot.FindSheet(options.ActiveSheetName);
                if (active != null) sheets = new[] { active };
            }

            foreach (var sheet in sheets)
            {
                HashSet<long> sheetInconsistent = null;
                if (inconsistentBySheet != null)
                {
                    inconsistentBySheet.TryGetValue(sheet.Name, out sheetInconsistent);
                }
                result[sheet.Name] = BuildSheet(sheet, inconsistentCellKeys, snapshot, sheetInconsistent, parseCache);
            }
            return result;
        }

        public static FormulaMapSheet BuildSheet(
            SheetSnapshot sheet,
            HashSet<string> inconsistentCellKeys = null,
            WorkbookSnapshot workbook = null,
            HashSet<long> sheetInconsistentKeys = null,
            Dictionary<string, ParsedFormulaInfo> parseCache = null)
        {
            var map = new FormulaMapSheet
            {
                SheetName = sheet?.Name ?? string.Empty,
                MinRow = sheet?.MinRow ?? 0,
                MaxRow = sheet?.MaxRow ?? 0,
                MinCol = sheet?.MinCol ?? 0,
                MaxCol = sheet?.MaxCol ?? 0
            };
            if (sheet == null || sheet.Cells.Count == 0) return map;

            // Pre-compute canonical R1C1 signatures for every formula cell on the sheet
            var r1c1Map = new Dictionary<long, string>();
            foreach (var kv in sheet.Cells)
            {
                if (kv.Value.HasFormula)
                {
                    r1c1Map[kv.Key] = WorkbookRiskAnalyzer.GetCanonicalR1C1(kv.Value);
                }
            }

            // Pre-compute which Defined Names point to another sheet or external workbook
            var crossSheetNameLookup = BuildCrossSheetDefinedNameLookup(workbook, sheet.Name, parseCache);
            bool useFastInconsistent = sheetInconsistentKeys != null;
            bool useStringInconsistent = !useFastInconsistent && inconsistentCellKeys != null && inconsistentCellKeys.Count > 0;

            foreach (var cell in sheet.Cells.Values)
            {
                long key = SheetSnapshot.CellKey(cell.Row, cell.Col);
                map.NonEmptyCount++;

                FormulaMapCellKind kind;
                if (cell.ValueKind == CellValueKind.Error)
                {
                    kind = FormulaMapCellKind.FormulaError;
                    map.ErrorCount++;
                    if (cell.HasFormula) map.FormulaCount++;
                }
                else if ((useFastInconsistent && sheetInconsistentKeys.Contains(key)) ||
                         (useStringInconsistent && inconsistentCellKeys.Contains(WorkbookRiskAnalyzer.BuildCellKey(sheet.Name, cell.Row, cell.Col))))
                {
                    kind = FormulaMapCellKind.InconsistentAnomaly;
                    map.AnomalyCount++;
                    if (cell.HasFormula) map.FormulaCount++;
                    else if (cell.ValueKind == CellValueKind.Number) map.ConstantCount++;
                }
                else if (cell.HasFormula)
                {
                    map.FormulaCount++;
                    string sig = r1c1Map[key];
                    bool sameLeft = cell.Col > 1 &&
                        r1c1Map.TryGetValue(SheetSnapshot.CellKey(cell.Row, cell.Col - 1), out string leftSig) &&
                        string.Equals(sig, leftSig, StringComparison.OrdinalIgnoreCase);
                    bool sameTop = cell.Row > 1 &&
                        r1c1Map.TryGetValue(SheetSnapshot.CellKey(cell.Row - 1, cell.Col), out string topSig) &&
                        string.Equals(sig, topSig, StringComparison.OrdinalIgnoreCase);

                    if (sameLeft && sameTop)
                    {
                        kind = FormulaMapCellKind.CopiedBoth;
                        map.CopiedFormulaCount++;
                    }
                    else if (sameLeft)
                    {
                        kind = FormulaMapCellKind.CopiedAcross;
                        map.CopiedFormulaCount++;
                    }
                    else if (sameTop)
                    {
                        kind = FormulaMapCellKind.CopiedDown;
                        map.CopiedFormulaCount++;
                    }
                    else
                    {
                        ParsedFormulaInfo parsed = WorkbookRiskAnalyzer.GetOrParseFormula(cell.Formula, parseCache);
                        bool hasCrossSheet = parsed.HasExternalLink ||
                            parsed.References.Any(r =>
                                !string.IsNullOrEmpty(r.EndSheetName) ||
                                (!string.IsNullOrEmpty(r.SheetName) &&
                                 !string.Equals(r.SheetName, sheet.Name, StringComparison.OrdinalIgnoreCase))) ||
                            (crossSheetNameLookup.Count > 0 &&
                             (parsed.Identifiers.Any(id => crossSheetNameLookup.Contains(id)) ||
                              parsed.Functions.Any(fn => crossSheetNameLookup.Contains(fn.Name))));

                        if (hasCrossSheet)
                        {
                            kind = FormulaMapCellKind.CrossSheetLink;
                            map.CrossSheetLinkCount++;
                            map.UniqueFormulaCount++;
                        }
                        else
                        {
                            kind = FormulaMapCellKind.UniqueFormula;
                            map.UniqueFormulaCount++;
                        }
                    }
                }
                else if (cell.ValueKind == CellValueKind.Number)
                {
                    kind = FormulaMapCellKind.NumericConstant;
                    map.ConstantCount++;
                }
                else
                {
                    kind = FormulaMapCellKind.TextConstant;
                }

                map.CellKinds[key] = kind;
            }

            return map;
        }

        private static HashSet<string> BuildCrossSheetDefinedNameLookup(
            WorkbookSnapshot workbook,
            string currentSheetName,
            Dictionary<string, ParsedFormulaInfo> parseCache = null)
        {
            var result = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (workbook == null || workbook.DefinedNames.Count == 0) return result;

            foreach (var dn in workbook.DefinedNames)
            {
                if (dn == null || string.IsNullOrWhiteSpace(dn.Name) || string.IsNullOrWhiteSpace(dn.RefersTo)) continue;
                var resolved = WorkbookRiskAnalyzer.ResolveDefinedName(workbook, currentSheetName, dn.Name);
                if (!ReferenceEquals(resolved, dn)) continue;

                var parsed = WorkbookRiskAnalyzer.GetOrParseFormula(dn.RefersTo, parseCache);
                bool crosses = parsed.HasExternalLink || parsed.References.Any(r =>
                    !string.IsNullOrEmpty(r.EndSheetName) ||
                    (!string.IsNullOrEmpty(r.SheetName) && !string.Equals(r.SheetName, currentSheetName, StringComparison.OrdinalIgnoreCase)));
                if (crosses) result.Add(dn.Name);
            }
            return result;
        }
    }
}
