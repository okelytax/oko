using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using OKO.ComInterop;
using OKO.Core;
using OKO.Core.Excel.Audit;

namespace OKO.Excel.Audit
{
    /// <summary>
    /// Exports OKO XL audit reports, 1:1 coordinate Formula Maps, and Open XML Workbook Compare diffs
    /// into brand-new unsaved single-sheet-template (<c>xlWBATWorksheet</c>) Excel workbooks so the user's
    /// real model is never modified. Centrally neutralizes every string cell against Excel Formula/DDE
    /// injection, suspends <c>EnableEvents</c>/<c>Calculation</c>, and deterministically releases COM RCWs.
    /// </summary>
    internal static class ExcelAuditReportExporter
    {
        private const int XlWbatWorksheet = -4167;
        private const int XlCalculationManual = -4135;
        private const int MaxExcelCellStringChars = 32000;
        private const int MaxMapExportRows = 2000;
        private const int MaxMapExportCols = 200;

        private static readonly Dictionary<FormulaMapCellKind, Color> MapFillColors = new Dictionary<FormulaMapCellKind, Color>
        {
            { FormulaMapCellKind.UniqueFormula, Color.FromArgb(0xDB, 0xEA, 0xFE) },
            { FormulaMapCellKind.CopiedAcross, Color.FromArgb(0xDC, 0xFC, 0xE7) },
            { FormulaMapCellKind.CopiedDown, Color.FromArgb(0xE0, 0xF2, 0xFE) },
            { FormulaMapCellKind.CopiedBoth, Color.FromArgb(0xD1, 0xFA, 0xE5) },
            { FormulaMapCellKind.NumericConstant, Color.FromArgb(0xFE, 0xF3, 0xC7) },
            { FormulaMapCellKind.TextConstant, Color.FromArgb(0xF1, 0xF5, 0xF9) },
            { FormulaMapCellKind.CrossSheetLink, Color.FromArgb(0xED, 0xE9, 0xFE) },
            { FormulaMapCellKind.FormulaError, Color.FromArgb(0xFE, 0xE2, 0xE2) },
            { FormulaMapCellKind.InconsistentAnomaly, Color.FromArgb(0xFD, 0xBA, 0x74) }
        };

        public static Color GetFormulaMapColor(FormulaMapCellKind kind)
        {
            return MapFillColors.TryGetValue(kind, out Color c) ? c : Color.White;
        }

        public static void ExportAuditReportWorkbook(dynamic app, OkoXlAnalysisBundle bundle, bool redactHiddenFormulas = false)
        {
            if (app == null || bundle == null) return;

            var hiddenSheets = new HashSet<string>(
                (bundle.Snapshot?.Sheets ?? new List<SheetSnapshot>())
                    .Where(s => s.Visibility != SheetVisibilityKind.Visible)
                    .Select(s => s.Name),
                StringComparer.OrdinalIgnoreCase);

            WithExcelExportGuard((object)app, () =>
            {
                dynamic workbooks = null;
                dynamic wb = null;
                dynamic worksheets = null;
                dynamic wsSum = null;
                dynamic wsFind = null;
                dynamic wsHyg = null;
                dynamic wsDep = null;
                try
                {
                    workbooks = app.Workbooks;
                    wb = workbooks.Add(XlWbatWorksheet);
                    worksheets = wb.Worksheets;

                    // Sheet 1: Quality Summary Matrix
                    wsSum = worksheets[1];
                    wsSum.Name = "Quality Matrix";
                    var sumRows = new List<object[]>
                    {
                        new object[] { "OKO XL Audit Report", bundle.Snapshot?.WorkbookName ?? "", "Generated UTC", bundle.RiskReport.GeneratedUtc.ToString("yyyy-MM-dd HH:mm:ss") },
                        new object[] { "High Risks", bundle.RiskReport.HighRiskCount, "Weaknesses", bundle.RiskReport.WeaknessCount, "Observations", bundle.RiskReport.ObservationCount },
                        new object[] { },
                        new object[] { "Worksheet", "Visibility", "Populated Cells", "Formula Cells", "High Risk", "Weakness", "Observation", "Total Findings" }
                    };
                    foreach (var sq in bundle.RiskReport.SheetSummaries)
                    {
                        sumRows.Add(new object[]
                        {
                            sq.SheetName, sq.Visibility.ToString(), sq.NonEmptyCells, sq.FormulaCells,
                            sq.HighRiskCount, sq.WeaknessCount, sq.ObservationCount, sq.TotalIssues
                        });
                    }
                    if (bundle.Snapshot?.Warnings != null && bundle.Snapshot.Warnings.Count > 0)
                    {
                        sumRows.Add(new object[] { });
                        sumRows.Add(new object[] { "Scan Warnings" });
                        foreach (string w in bundle.Snapshot.Warnings) sumRows.Add(new object[] { w });
                    }
                    WriteRowsBulk(wsSum, sumRows);
                    StyleHeaderRow(wsSum, 1, 4, Color.FromArgb(0x1E, 0x3A, 0x5F), Color.White);
                    StyleHeaderRow(wsSum, 4, 8, Color.FromArgb(0x1E, 0x3A, 0x5F), Color.White);
                    AutoFitSheetColumns(wsSum);

                    // Sheet 2: Bundled Findings
                    wsFind = worksheets.Add(After: wsSum);
                    wsFind.Name = "Risks & Findings";
                    var findRows = new List<object[]>
                    {
                        new object[] { "Severity", "Category", "Rule", "Sheet", "Range", "Cells", "Title", "Sample Formula", "Explanation", "Remediation" }
                    };
                    foreach (var f in bundle.RiskReport.Findings)
                    {
                        bool redact = redactHiddenFormulas &&
                            (hiddenSheets.Contains(f.SheetName) ||
                             ExcelFormulaReferenceParser.FormulaTouchesAnySheet(f.SampleFormula, hiddenSheets));
                        findRows.Add(new object[]
                        {
                            f.Severity.ToString(), f.Category.ToString(), f.RuleId, f.SheetName, f.RangeAddress,
                            f.CellCount, f.Title,
                            redact ? "[Formula redacted — hidden sheet]" : f.SampleFormula,
                            redact ? "[Detail redacted — hidden sheet]" : f.Explanation,
                            f.Remediation
                        });
                    }
                    WriteRowsBulk(wsFind, findRows);
                    StyleHeaderRow(wsFind, 1, 10, Color.FromArgb(0x1E, 0x3A, 0x5F), Color.White);
                    AutoFitSheetColumns(wsFind);

                    // Sheet 3: Pre-Share Hygiene
                    wsHyg = worksheets.Add(After: wsFind);
                    wsHyg.Name = "Pre-Share Hygiene";
                    var hygRows = new List<object[]>
                    {
                        new object[] { "Status", "Category", "Sheet", "Range", "Summary", "Detail" }
                    };
                    foreach (var h in bundle.HygieneReport.Items)
                    {
                        hygRows.Add(new object[] { h.Status.ToString(), h.Category, h.SheetName, h.RangeAddress, h.Summary, h.Detail });
                    }
                    WriteRowsBulk(wsHyg, hygRows);
                    StyleHeaderRow(wsHyg, 1, 6, Color.FromArgb(0x1E, 0x3A, 0x5F), Color.White);
                    AutoFitSheetColumns(wsHyg);

                    // Sheet 4: Sheet Dependencies
                    wsDep = worksheets.Add(After: wsHyg);
                    wsDep.Name = "Dependencies";
                    var depRows = new List<object[]>
                    {
                        new object[] { "Source", "Target", "Reference Count", "In Sheet Cycle", "Sample Link" }
                    };
                    var nodeLabel = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    foreach (var n in bundle.DependencyGraph.Nodes)
                    {
                        if (!nodeLabel.ContainsKey(n.Id)) nodeLabel[n.Id] = n.Label;
                    }
                    foreach (var e in bundle.DependencyGraph.Edges)
                    {
                        string sLbl = nodeLabel.TryGetValue(e.SourceId, out string sl) ? sl : e.SourceId;
                        string tLbl = nodeLabel.TryGetValue(e.TargetId, out string tl) ? tl : e.TargetId;
                        string sm = string.Empty;
                        if (e.Samples.Count > 0)
                        {
                            bool redact = redactHiddenFormulas &&
                                (hiddenSheets.Contains(sLbl) ||
                                 hiddenSheets.Contains(tLbl) ||
                                 ExcelFormulaReferenceParser.FormulaTouchesAnySheet(e.Samples[0].Formula, hiddenSheets));
                            sm = redact
                                ? "[Formula redacted — hidden sheet]"
                                : $"{e.Samples[0].TargetSheet}!{e.Samples[0].TargetAddress}: {e.Samples[0].Formula}";
                        }
                        depRows.Add(new object[] { sLbl, tLbl, e.ReferenceCount, e.IsPartOfSheetCycle ? "YES" : "No", sm });
                    }
                    WriteRowsBulk(wsDep, depRows);
                    StyleHeaderRow(wsDep, 1, 5, Color.FromArgb(0x1E, 0x3A, 0x5F), Color.White);
                    AutoFitSheetColumns(wsDep);

                    try { wsSum.Activate(); } catch { }
                }
                finally
                {
                    ComHelper.SafeRelease((object)wsDep);
                    ComHelper.SafeRelease((object)wsHyg);
                    ComHelper.SafeRelease((object)wsFind);
                    ComHelper.SafeRelease((object)wsSum);
                    ComHelper.SafeRelease((object)worksheets);
                    ComHelper.SafeRelease((object)wb);
                    ComHelper.SafeRelease((object)workbooks);
                }
            });
        }

        public static void ExportFormulaMapWorkbook(dynamic app, OkoXlAnalysisBundle bundle, string singleSheetOnly = null, bool redactHiddenSheets = false)
        {
            if (app == null || bundle == null || bundle.FormulaMaps.Count == 0) return;

            // Redact ALL non-visible sheets (Hidden and VeryHidden) when user approves hidden-sheet redaction!
            var hiddenSheets = new HashSet<string>(
                (bundle.Snapshot?.Sheets ?? new List<SheetSnapshot>())
                    .Where(s => s.Visibility != SheetVisibilityKind.Visible)
                    .Select(s => s.Name),
                StringComparer.OrdinalIgnoreCase);

            WithExcelExportGuard((object)app, () =>
            {
                dynamic workbooks = null;
                dynamic wb = null;
                dynamic worksheets = null;
                dynamic wsLeg = null;
                var createdSheets = new List<object>();
                try
                {
                    workbooks = app.Workbooks;
                    wb = workbooks.Add(XlWbatWorksheet);
                    worksheets = wb.Worksheets;
                    wsLeg = worksheets[1];
                    wsLeg.Name = "Legend & Summary";

                    var legRows = new List<object[]>
                    {
                        new object[] { "OKO XL Formula Map", bundle.Snapshot?.WorkbookName ?? "", "1:1 cell coordinates (read-only copy)" },
                        new object[] { },
                        new object[] { "Code", "Meaning", "Description" },
                        new object[] { "F", "Unique Formula", "Distinct R1C1 formula not matching left or top neighbour" },
                        new object[] { ">", "Copied Across", "Same R1C1 formula as cell to the left" },
                        new object[] { "v", "Copied Down", "Same R1C1 formula as cell above" },
                        new object[] { "+", "Copied Both", "Same R1C1 formula as both left and top neighbours" },
                        new object[] { "C", "Numeric Constant", "Hardcoded number" },
                        new object[] { "T", "Text", "Text label or string value" },
                        new object[] { "L", "Cross-Sheet Link", "Formula referencing another sheet, named range, or external workbook" },
                        new object[] { "E", "Error", "Cell evaluating to an Excel error (#REF!, #DIV/0!, #SPILL!, etc.)" },
                        new object[] { "!", "Inconsistent Anomaly", "Formula or hardcoded number breaking a surrounding formula series" },
                        new object[] { },
                        new object[] { "Worksheet", "Populated", "Formulas", "Unique", "Consistency %", "Constants", "Cross-Sheet", "Errors", "Anomalies", "Map Export Note" }
                    };

                    var targets = string.IsNullOrWhiteSpace(singleSheetOnly)
                        ? bundle.FormulaMaps.Values.ToList()
                        : bundle.FormulaMaps.Values.Where(m => string.Equals(m.SheetName, singleSheetOnly, StringComparison.OrdinalIgnoreCase)).ToList();

                    foreach (var m in targets)
                    {
                        string note = string.Empty;
                        if (redactHiddenSheets && hiddenSheets.Contains(m.SheetName))
                        {
                            note = "Hidden / Very Hidden sheet omitted from map export";
                        }
                        else if (m.MaxRow > MaxMapExportRows || m.MaxCol > MaxMapExportCols)
                        {
                            note = $"Map sheet capped at {MaxMapExportRows:N0}x{MaxMapExportCols:N0} (source extends to R{m.MaxRow}C{m.MaxCol})";
                        }
                        legRows.Add(new object[]
                        {
                            m.SheetName, m.NonEmptyCount, m.FormulaCount, m.UniqueFormulaCount,
                            m.ConsistencyPercent / 100.0, m.ConstantCount, m.CrossSheetLinkCount, m.ErrorCount, m.AnomalyCount, note
                        });
                    }

                    WriteRowsBulk(wsLeg, legRows);
                    StyleHeaderRow(wsLeg, 1, 3, Color.FromArgb(0x1E, 0x3A, 0x5F), Color.White);
                    StyleHeaderRow(wsLeg, 3, 3, Color.FromArgb(0x1E, 0x3A, 0x5F), Color.White);
                    StyleHeaderRow(wsLeg, 14, 10, Color.FromArgb(0x1E, 0x3A, 0x5F), Color.White);

                    if (targets.Count > 0)
                    {
                        dynamic pctRange = null;
                        try
                        {
                            pctRange = wsLeg.Range[$"E15:E{14 + targets.Count}"];
                            pctRange.NumberFormat = "0.0%";
                        }
                        catch { }
                        finally { ComHelper.SafeRelease((object)pctRange); }
                    }

                    FormulaMapCellKind[] legKinds =
                    {
                        FormulaMapCellKind.UniqueFormula, FormulaMapCellKind.CopiedAcross, FormulaMapCellKind.CopiedDown,
                        FormulaMapCellKind.CopiedBoth, FormulaMapCellKind.NumericConstant, FormulaMapCellKind.TextConstant,
                        FormulaMapCellKind.CrossSheetLink, FormulaMapCellKind.FormulaError, FormulaMapCellKind.InconsistentAnomaly
                    };
                    for (int i = 0; i < legKinds.Length; i++)
                    {
                        dynamic c = null;
                        dynamic intr = null;
                        try
                        {
                            c = wsLeg.Range[$"A{4 + i}"];
                            intr = c.Interior;
                            intr.Color = ColorPalette.ToOleColor(GetFormulaMapColor(legKinds[i]));
                            c.HorizontalAlignment = -4108;
                        }
                        catch { }
                        finally
                        {
                            ComHelper.SafeRelease((object)intr);
                            ComHelper.SafeRelease((object)c);
                        }
                    }
                    AutoFitSheetColumns(wsLeg);

                    var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "Legend & Summary" };
                    dynamic lastSheet = wsLeg;
                    foreach (var m in targets)
                    {
                        if (m.MaxRow <= 0 || m.MaxCol <= 0) continue;
                        if (redactHiddenSheets && hiddenSheets.Contains(m.SheetName)) continue;

                        dynamic wsMap = worksheets.Add(After: lastSheet);
                        createdSheets.Add((object)wsMap);
                        lastSheet = wsMap;
                        wsMap.Name = MakeSafeSheetName("Map_" + m.SheetName, usedNames);

                        int rows = Math.Min(m.MaxRow, MaxMapExportRows);
                        int cols = Math.Min(m.MaxCol, MaxMapExportCols);
                        var grid = new object[rows, cols];
                        var coordsByKind = new Dictionary<FormulaMapCellKind, List<Tuple<int, int>>>();

                        foreach (var kv in m.CellKinds)
                        {
                            int r = (int)(kv.Key >> 20);
                            int c = (int)(kv.Key & 0xFFFFF);
                            if (r < 1 || r > rows || c < 1 || c > cols) continue;
                            grid[r - 1, c - 1] = FormulaMapSheet.GetCode(kv.Value);
                            if (!coordsByKind.TryGetValue(kv.Value, out var list))
                            {
                                list = new List<Tuple<int, int>>();
                                coordsByKind[kv.Value] = list;
                            }
                            list.Add(Tuple.Create(r, c));
                        }

                        dynamic targetRange = null;
                        dynamic targetFont = null;
                        dynamic wsCols = null;
                        dynamic colRng = null;
                        try
                        {
                            string mapSpan = ExcelFormulaReferenceParser.FormatRangeAddress(1, 1, rows, cols);
                            targetRange = wsMap.Range[mapSpan];
                            // Force literal text format BEFORE writing "+" / ">" codes so Excel never parses them as formulas!
                            try { targetRange.NumberFormat = "@"; } catch { }
                            targetRange.Value2 = grid;
                            try
                            {
                                targetRange.HorizontalAlignment = -4108;
                                targetFont = targetRange.Font;
                                targetFont.Name = "Consolas";
                                targetFont.Size = 9;
                                wsCols = wsMap.Columns;
                                colRng = wsCols["A:" + ExcelFormulaReferenceParser.ColumnIndexToLetters(cols)];
                                colRng.ColumnWidth = 3.2;
                            }
                            catch { }
                        }
                        finally
                        {
                            ComHelper.SafeRelease((object)colRng);
                            ComHelper.SafeRelease((object)wsCols);
                            ComHelper.SafeRelease((object)targetFont);
                            ComHelper.SafeRelease((object)targetRange);
                        }

                        // Batch up to ~220 chars of multi-area rectangle addresses per COM call for fast colouring & minimal RCWs!
                        foreach (var kv in coordsByKind)
                        {
                            int ole = ColorPalette.ToOleColor(GetFormulaMapColor(kv.Key));
                            var rects = ExcelFormulaReferenceParser.BundleCellsIntoRectangles(kv.Value);
                            ApplyColorToRectanglesBatched(wsMap, rects, ole);
                        }
                    }

                    try { wsLeg.Activate(); } catch { }
                }
                finally
                {
                    foreach (object wsObj in createdSheets) ComHelper.SafeRelease(wsObj);
                    ComHelper.SafeRelease((object)wsLeg);
                    ComHelper.SafeRelease((object)worksheets);
                    ComHelper.SafeRelease((object)wb);
                    ComHelper.SafeRelease((object)workbooks);
                }
            });
        }

        public static void ExportCompareReportWorkbook(dynamic app, WorkbookDiffReport diff, bool redactHiddenSheets = false)
        {
            if (app == null || diff == null) return;

            var hiddenSheets = new HashSet<string>(
                (diff.SheetSummaries ?? new List<SheetDiffSummary>())
                    .Where(s => s.BaselineVisibility != SheetVisibilityKind.Visible || s.RevisedVisibility != SheetVisibilityKind.Visible)
                    .Select(s => s.SheetName),
                StringComparer.OrdinalIgnoreCase);

            WithExcelExportGuard((object)app, () =>
            {
                dynamic workbooks = null;
                dynamic wb = null;
                dynamic worksheets = null;
                dynamic wsSum = null;
                dynamic wsDiffs = null;
                dynamic wsMeta = null;
                try
                {
                    workbooks = app.Workbooks;
                    wb = workbooks.Add(XlWbatWorksheet);
                    worksheets = wb.Worksheets;
                    wsSum = worksheets[1];
                    wsSum.Name = "Compare Summary";

                    string compareMode = (diff.BaselineIsLiveSession || diff.RevisedIsLiveSession)
                        ? "Open XML File vs Active Live Excel Diff"
                        : "Open XML Offline Diff";
                    string baseId = FormatCompareExportWorkbookLabel(diff.BaselinePath, diff.BaselineWorkbookName, redactHiddenSheets);
                    string revId = FormatCompareExportWorkbookLabel(diff.RevisedPath, diff.RevisedWorkbookName, redactHiddenSheets);
                    string baseDisp = diff.BaselineIsLiveSession ? $"{baseId} (Active Live Excel)" : baseId;
                    string revDisp = diff.RevisedIsLiveSession ? $"{revId} (Active Live Excel)" : revId;

                    var sumRows = new List<object[]>
                    {
                        new object[] { "OKO XL Workbook Compare", compareMode },
                        new object[] { "Baseline", baseDisp },
                        new object[] { "Revised", revDisp },
                        new object[] { "VBA Project Status", diff.VbaStatus, "Total Differences", diff.TotalDifferences, diff.CellDiffsTruncated ? $"(Cell list capped at {diff.CellDiffs.Count:N0} of {diff.UncappedCellDiffCount:N0})" : "" },
                        new object[] { },
                        new object[] { "Worksheet", "Status", "Ins Rows", "Del Rows", "Ins Cols", "Del Cols", "Formula Diffs", "Value Diffs", "Added", "Removed", "Shift Notes" }
                    };
                    foreach (var s in diff.SheetSummaries)
                    {
                        sumRows.Add(new object[]
                        {
                            s.SheetName, s.Status, s.InsertedRows, s.DeletedRows, s.InsertedCols, s.DeletedCols,
                            s.FormulaChanges, s.ValueChanges, s.AddedCells, s.RemovedCells, string.Join("; ", s.ShiftNotes)
                        });
                    }
                    if (diff.Warnings != null && diff.Warnings.Count > 0)
                    {
                        sumRows.Add(new object[] { });
                        sumRows.Add(new object[] { "Compare Notes" });
                        foreach (string w in diff.Warnings) sumRows.Add(new object[] { w });
                    }
                    WriteRowsBulk(wsSum, sumRows);
                    StyleHeaderRow(wsSum, 1, 2, Color.FromArgb(0x1E, 0x3A, 0x5F), Color.White);
                    StyleHeaderRow(wsSum, 6, 11, Color.FromArgb(0x1E, 0x3A, 0x5F), Color.White);
                    AutoFitSheetColumns(wsSum);

                    wsDiffs = worksheets.Add(After: wsSum);
                    wsDiffs.Name = "Cell Differences";
                    var cellRows = new List<object[]>
                    {
                        new object[] { "Sheet", "Baseline Addr", "Revised Addr", "Change Type", "Baseline Formula", "Revised Formula", "Baseline Value", "Revised Value" }
                    };
                    foreach (var d in diff.CellDiffs)
                    {
                        bool redact = redactHiddenSheets &&
                            (hiddenSheets.Contains(d.SheetName) ||
                             ExcelFormulaReferenceParser.FormulaTouchesAnySheet(d.BaselineFormula, hiddenSheets) ||
                             ExcelFormulaReferenceParser.FormulaTouchesAnySheet(d.RevisedFormula, hiddenSheets));
                        cellRows.Add(new object[]
                        {
                            d.SheetName, d.BaselineAddress, d.RevisedAddress, d.Kind.ToString(),
                            redact ? "[Formula redacted — hidden sheet]" : d.BaselineFormula,
                            redact ? "[Formula redacted — hidden sheet]" : d.RevisedFormula,
                            redact ? "[Value redacted — hidden sheet]" : d.BaselineValue,
                            redact ? "[Value redacted — hidden sheet]" : d.RevisedValue
                        });
                    }
                    WriteRowsBulk(wsDiffs, cellRows);
                    StyleHeaderRow(wsDiffs, 1, 8, Color.FromArgb(0x1E, 0x3A, 0x5F), Color.White);
                    AutoFitSheetColumns(wsDiffs);

                    if (diff.StructuralDiffs.Count > 0 || diff.DefinedNameDiffs.Count > 0 || diff.ExternalLinkDiffs.Count > 0)
                    {
                        wsMeta = worksheets.Add(After: wsDiffs);
                        wsMeta.Name = "Structure, Names & Links";
                        var metaRows = new List<object[]> { new object[] { "Category", "Difference" } };
                        foreach (string st in diff.StructuralDiffs) metaRows.Add(new object[] { "Workbook Structure", st });
                        foreach (string n in diff.DefinedNameDiffs)
                        {
                            metaRows.Add(new object[] { "Defined Name", redactHiddenSheets && TextMentionsHiddenSheet(n, hiddenSheets) ? "[Defined name redacted — hidden sheet]" : n });
                        }
                        foreach (string l in diff.ExternalLinkDiffs)
                        {
                            metaRows.Add(new object[] { "External Link", redactHiddenSheets ? SanitizeExternalLinkForShare(l) : l });
                        }
                        WriteRowsBulk(wsMeta, metaRows);
                        StyleHeaderRow(wsMeta, 1, 2, Color.FromArgb(0x1E, 0x3A, 0x5F), Color.White);
                        AutoFitSheetColumns(wsMeta);
                    }

                    try { wsSum.Activate(); } catch { }
                }
                finally
                {
                    ComHelper.SafeRelease((object)wsMeta);
                    ComHelper.SafeRelease((object)wsDiffs);
                    ComHelper.SafeRelease((object)wsSum);
                    ComHelper.SafeRelease((object)worksheets);
                    ComHelper.SafeRelease((object)wb);
                    ComHelper.SafeRelease((object)workbooks);
                }
            });
        }

        private static string FormatCompareExportWorkbookLabel(string fullPath, string workbookName, bool redactPaths)
        {
            if (redactPaths || string.IsNullOrWhiteSpace(fullPath))
            {
                return !string.IsNullOrWhiteSpace(workbookName) ? workbookName : ExcelAuditCommands.SafeExtractWorkbookName(fullPath);
            }
            string s = fullPath.Trim();
            int q = s.IndexOf('?');
            if (q >= 0) s = s.Substring(0, q);
            return s;
        }

        private static bool TextMentionsHiddenSheet(string text, HashSet<string> hiddenSheets)
        {
            if (string.IsNullOrEmpty(text) || hiddenSheets.Count == 0) return false;
            foreach (string sh in hiddenSheets)
            {
                if (!string.IsNullOrEmpty(sh) && text.IndexOf(sh, StringComparison.OrdinalIgnoreCase) >= 0) return true;
            }
            return false;
        }

        private static string SanitizeExternalLinkForShare(string linkDiff)
        {
            if (string.IsNullOrEmpty(linkDiff)) return string.Empty;
            int close = linkDiff.IndexOf(']');
            if (close > 0 && close + 1 < linkDiff.Length)
            {
                string tag = linkDiff.Substring(0, close + 1);
                string rest = linkDiff.Substring(close + 1).Trim();
                return tag + " " + ExcelAuditCommands.SafeExtractWorkbookName(rest);
            }
            return ExcelAuditCommands.SafeExtractWorkbookName(linkDiff);
        }

        private static void WithExcelExportGuard(object appObj, Action body)
        {
            dynamic app = appObj;
            bool prevUpdating = true;
            bool prevEvents = true;
            object prevCalc = null;
            try { prevUpdating = Convert.ToBoolean(app.ScreenUpdating); app.ScreenUpdating = false; } catch { }
            try { prevEvents = Convert.ToBoolean(app.EnableEvents); app.EnableEvents = false; } catch { }
            try { prevCalc = app.Calculation; app.Calculation = XlCalculationManual; } catch { }
            try
            {
                body();
            }
            finally
            {
                if (prevCalc != null) { try { app.Calculation = prevCalc; } catch { } }
                try { app.EnableEvents = prevEvents; } catch { }
                try { app.ScreenUpdating = prevUpdating; } catch { }
            }
        }

        private static void ApplyColorToRectanglesBatched(dynamic wsMap, List<Tuple<int, int, int, int, int>> rects, int oleColor)
        {
            if (rects == null || rects.Count == 0) return;
            var batch = new StringBuilder(256);

            void Flush()
            {
                if (batch.Length == 0) return;
                dynamic block = null;
                dynamic intr = null;
                try
                {
                    block = wsMap.Range[batch.ToString()];
                    intr = block.Interior;
                    intr.Color = oleColor;
                }
                catch { }
                finally
                {
                    ComHelper.SafeRelease((object)intr);
                    ComHelper.SafeRelease((object)block);
                    batch.Clear();
                }
            }

            foreach (var rect in rects)
            {
                string addr = ExcelFormulaReferenceParser.FormatRangeAddress(rect.Item1, rect.Item2, rect.Item3, rect.Item4);
                if (batch.Length > 0 && batch.Length + 1 + addr.Length > 235)
                {
                    Flush();
                }
                if (batch.Length > 0) batch.Append(',');
                batch.Append(addr);
            }
            Flush();
        }

        private static void WriteRowsBulk(dynamic ws, List<object[]> rows)
        {
            if (rows == null || rows.Count == 0) return;
            int maxCols = rows.Max(r => r?.Length ?? 0);
            if (maxCols <= 0) return;

            var grid = new object[rows.Count, maxCols];
            for (int r = 0; r < rows.Count; r++)
            {
                if (rows[r] == null) continue;
                for (int c = 0; c < rows[r].Length; c++)
                {
                    object val = rows[r][c];
                    // Centralized Formula/DDE injection neutralization across EVERY string cell!
                    grid[r, c] = val is string s ? SanitizeSpreadsheetCellText(s) : (val ?? string.Empty);
                }
            }

            dynamic rng = null;
            try
            {
                string span = ExcelFormulaReferenceParser.FormatRangeAddress(1, 1, rows.Count, maxCols);
                rng = ws.Range[span];
                rng.Value2 = grid;
            }
            finally
            {
                ComHelper.SafeRelease((object)rng);
            }
        }

        private static void StyleHeaderRow(dynamic ws, int row, int cols, Color fill, Color fontColor)
        {
            dynamic rng = null;
            dynamic intr = null;
            dynamic font = null;
            try
            {
                string span = ExcelFormulaReferenceParser.FormatRangeAddress(row, 1, row, cols);
                rng = ws.Range[span];
                intr = rng.Interior;
                intr.Color = ColorPalette.ToOleColor(fill);
                font = rng.Font;
                font.Color = ColorPalette.ToOleColor(fontColor);
                font.Bold = true;
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)font);
                ComHelper.SafeRelease((object)intr);
                ComHelper.SafeRelease((object)rng);
            }
        }

        private static void AutoFitSheetColumns(dynamic ws)
        {
            dynamic cols = null;
            try
            {
                cols = ws.Columns;
                cols.AutoFit();
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)cols);
            }
        }

        /// <summary>
        /// Neutralizes any untrusted text string so Excel NEVER evaluates it as a live formula or DDE
        /// command when written via <c>Range.Value2</c> (skipping leading whitespace and C0/Unicode control chars,
        /// stripping NUL bytes, and guarding leading <c>'</c>), with zero substring allocation on the common path.
        /// </summary>
        internal static string SanitizeSpreadsheetCellText(string value)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            string s = value.IndexOf('\0') >= 0 ? value.Replace("\0", string.Empty) : value;
            if (s.Length == 0) return string.Empty;
            if (s.Length > MaxExcelCellStringChars)
            {
                s = s.Substring(0, MaxExcelCellStringChars) + "...";
            }

            char first = s[0];
            if (first == '\'' || char.IsControl(first))
            {
                return "'" + s;
            }

            int idx = 0;
            while (idx < s.Length && (char.IsWhiteSpace(s[idx]) || char.IsControl(s[idx]))) idx++;
            if (idx < s.Length)
            {
                char lead = s[idx];
                if (lead == '=' || lead == '+' || lead == '-' || lead == '@' || lead == '|')
                {
                    return "'" + s;
                }
            }
            return s;
        }

        internal static string MakeSafeSheetName(string desired, HashSet<string> usedNames)
        {
            var sb = new StringBuilder();
            foreach (char ch in desired ?? "Map")
            {
                if (ch < 0x20) continue; // strip control chars (\0, \r, \n, \t)
                if (ch == ':' || ch == '\\' || ch == '/' || ch == '?' || ch == '*') sb.Append('_');
                else if (ch == '[') sb.Append('(');
                else if (ch == ']') sb.Append(')');
                else sb.Append(ch);
            }

            string clean = TrimEdgeApostrophes(sb.ToString());
            if (string.IsNullOrEmpty(clean) || string.Equals(clean, "History", StringComparison.OrdinalIgnoreCase))
            {
                clean = "MapSheet";
            }
            if (clean.Length > 31) clean = TrimEdgeApostrophes(clean.Substring(0, 31));
            if (string.IsNullOrEmpty(clean)) clean = "MapSheet";

            string candidate = clean;
            int suffix = 2;
            while (!usedNames.Add(candidate))
            {
                string tag = "_" + suffix++;
                int maxBase = Math.Max(1, 31 - tag.Length);
                string basePart = clean.Length > maxBase ? clean.Substring(0, maxBase) : clean;
                basePart = TrimEdgeApostrophes(basePart);
                if (string.IsNullOrEmpty(basePart)) basePart = "Map";
                candidate = basePart + tag;
            }
            return candidate;
        }

        private static string TrimEdgeApostrophes(string s)
        {
            if (string.IsNullOrEmpty(s)) return string.Empty;
            return s.Trim().Trim('\'').Trim();
        }
    }
}
