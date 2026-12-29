using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace OKO.Core.Excel.Audit
{
    /// <summary>
    /// Compares two <see cref="WorkbookSnapshot"/> instances (typically read offline from <c>.xlsx</c>/<c>.xlsm</c>
    /// files via <see cref="OpenXmlWorkbookReader"/>) using axis-decoupled linear-space Hirschberg LCS
    /// row &amp; column alignment and projected formula comparison (separating pure coordinate shifts — including
    /// shifted <c>$</c>-absolute anchors — from genuine formula logic and value edits).
    /// </summary>
    public static class WorkbookDiffEngine
    {
        private const int MaxLcsRows = 5000;
        private const int MaxLcsCols = 500;
        private const int MaxReportedCellDiffs = 5000;

        private sealed class SheetAlignmentData
        {
            public SheetSnapshot Baseline;
            public SheetSnapshot Revised;
            public SheetDiffSummary Summary;
            public Dictionary<int, int> RowMap; // baseRow -> revRow
            public Dictionary<int, int> ColMap; // baseCol -> revCol
            public HashSet<int> MatchedBaseRows;
            public HashSet<int> MatchedRevRows;
            public HashSet<int> MatchedBaseCols;
            public HashSet<int> MatchedRevCols;
            public Dictionary<int, List<CellSnapshot>> BaseByRow;
            public Dictionary<int, List<CellSnapshot>> RevByRow;
        }

        public static WorkbookDiffReport Compare(WorkbookSnapshot baseline, WorkbookSnapshot revised, double numericTolerance = 1e-9)
        {
            if (baseline == null) throw new ArgumentNullException(nameof(baseline));
            if (revised == null) throw new ArgumentNullException(nameof(revised));
            if (double.IsNaN(numericTolerance) || double.IsInfinity(numericTolerance) || numericTolerance < 0)
            {
                numericTolerance = 1e-9;
            }

            var report = new WorkbookDiffReport
            {
                BaselinePath = string.IsNullOrEmpty(baseline.FullPath) ? baseline.WorkbookName : baseline.FullPath,
                RevisedPath = string.IsNullOrEmpty(revised.FullPath) ? revised.WorkbookName : revised.FullPath,
                BaselineWorkbookName = baseline.WorkbookName ?? string.Empty,
                RevisedWorkbookName = revised.WorkbookName ?? string.Empty,
                BaselineIsLiveSession = baseline.IsLiveSession,
                RevisedIsLiveSession = revised.IsLiveSession,
                VbaStatus = ClassifyVbaDiff(baseline, revised)
            };

            if (baseline.Warnings != null)
            {
                foreach (string w in baseline.Warnings)
                {
                    if (!string.IsNullOrWhiteSpace(w)) report.Warnings.Add("[Baseline] " + w);
                }
            }
            if (revised.Warnings != null)
            {
                foreach (string w in revised.Warnings)
                {
                    if (!string.IsNullOrWhiteSpace(w)) report.Warnings.Add("[Revised] " + w);
                }
            }

            if (report.VbaStatus != "None" &&
                report.VbaStatus != "Unchanged" &&
                !report.VbaStatus.StartsWith("Present (Live", StringComparison.Ordinal))
            {
                report.StructuralDiffs.Add($"[VBA Project] {report.VbaStatus}");
            }

            CompareDefinedNames(baseline, revised, report.DefinedNameDiffs);
            CompareExternalLinks(baseline, revised, report.ExternalLinkDiffs);

            // Safe sheet lookup (resilient against duplicate malformed sheet names)
            var revSheetMap = new Dictionary<string, SheetSnapshot>(StringComparer.OrdinalIgnoreCase);
            foreach (var rs in revised.Sheets)
            {
                if (!revSheetMap.ContainsKey(rs.Name)) revSheetMap[rs.Name] = rs;
            }

            // Phase 1: Align ALL matched sheets first so cross-sheet formula projection has every sheet's RowMap/ColMap!
            var alignments = new List<SheetAlignmentData>();
            var alignmentBySheet = new Dictionary<string, SheetAlignmentData>(StringComparer.OrdinalIgnoreCase);
            var seenRev = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var matchedBaseOrder = new List<string>();

            foreach (var bSheet in baseline.Sheets)
            {
                if (!revSheetMap.TryGetValue(bSheet.Name, out SheetSnapshot rSheet))
                {
                    report.SheetSummaries.Add(new SheetDiffSummary
                    {
                        SheetName = bSheet.Name,
                        Status = "Removed",
                        RemovedCells = bSheet.Cells.Count
                    });
                    report.StructuralDiffs.Add($"[Removed Sheet] {bSheet.Name} ({bSheet.Cells.Count:N0} populated cells)");
                    continue;
                }

                seenRev.Add(rSheet.Name);
                matchedBaseOrder.Add(bSheet.Name);
                var align = AlignSheet(bSheet, rSheet, numericTolerance);
                alignments.Add(align);
                alignmentBySheet[bSheet.Name] = align;
                report.SheetSummaries.Add(align.Summary);

                if (bSheet.Visibility != rSheet.Visibility)
                {
                    report.StructuralDiffs.Add($"[Sheet Visibility] {bSheet.Name}: {bSheet.Visibility} -> {rSheet.Visibility}");
                }
            }

            foreach (var rSheet in revised.Sheets)
            {
                if (seenRev.Contains(rSheet.Name)) continue;
                report.SheetSummaries.Add(new SheetDiffSummary
                {
                    SheetName = rSheet.Name,
                    Status = "Added",
                    AddedCells = rSheet.Cells.Count
                });
                report.StructuralDiffs.Add($"[Added Sheet] {rSheet.Name} ({rSheet.Cells.Count:N0} populated cells)");
            }

            // Detect worksheet tab reorder (important because 3D formulas depend on tab order!)
            var matchedRevOrder = revised.Sheets.Where(s => seenRev.Contains(s.Name)).Select(s => s.Name).ToList();
            if (matchedBaseOrder.Count == matchedRevOrder.Count &&
                !matchedBaseOrder.SequenceEqual(matchedRevOrder, StringComparer.OrdinalIgnoreCase))
            {
                report.HasSheetOrderChanged = true;
                report.StructuralDiffs.Add("[Sheet Order] Worksheet tab sequence changed (verify any 3D formulas).");
            }

            // Phase 2: Compare populated cells across aligned sheets with projected same-sheet & cross-sheet reference checking!
            int? MapRowForSheet(string sheetName, int baseRow)
            {
                if (alignmentBySheet.TryGetValue(sheetName, out var al) && al.RowMap.TryGetValue(baseRow, out int rr)) return rr;
                return null;
            }
            int? MapColForSheet(string sheetName, int baseCol)
            {
                if (alignmentBySheet.TryGetValue(sheetName, out var al) && al.ColMap.TryGetValue(baseCol, out int rc)) return rc;
                return null;
            }

            foreach (var al in alignments)
            {
                CompareAlignedSheetCells(al, numericTolerance, MapRowForSheet, MapColForSheet, report);
            }

            return report;
        }

        private static string ClassifyVbaDiff(WorkbookSnapshot b, WorkbookSnapshot r)
        {
            if (!b.HasVbaProject && !r.HasVbaProject) return "None";
            if (!b.HasVbaProject && r.HasVbaProject) return "Added";
            if (b.HasVbaProject && !r.HasVbaProject) return "Removed";

            // NEVER report "Unchanged" if either hash is an "OVERSIZED" sentinel!
            if ((!string.IsNullOrWhiteSpace(b.VbaProjectSha256) && b.VbaProjectSha256.StartsWith("OVERSIZED", StringComparison.OrdinalIgnoreCase)) ||
                (!string.IsNullOrWhiteSpace(r.VbaProjectSha256) && r.VbaProjectSha256.StartsWith("OVERSIZED", StringComparison.OrdinalIgnoreCase)))
            {
                return "Unverified (Oversized)";
            }

            // Live Excel COM snapshots intentionally avoid reading vbaProject.bin (zero VBA trust required)
            if ((b.IsLiveSession && string.IsNullOrWhiteSpace(b.VbaProjectSha256)) ||
                (r.IsLiveSession && string.IsNullOrWhiteSpace(r.VbaProjectSha256)))
            {
                return "Present (Live — not hashed)";
            }

            if (string.IsNullOrWhiteSpace(b.VbaProjectSha256) || string.IsNullOrWhiteSpace(r.VbaProjectSha256))
            {
                return "Unverified (Oversized)";
            }

            return string.Equals(b.VbaProjectSha256, r.VbaProjectSha256, StringComparison.OrdinalIgnoreCase)
                ? "Unchanged"
                : "Modified";
        }

        private static void CompareDefinedNames(WorkbookSnapshot b, WorkbookSnapshot r, List<string> diffs)
        {
            var bMap = new Dictionary<string, DefinedNameSnapshot>(StringComparer.OrdinalIgnoreCase);
            foreach (var n in b.DefinedNames.Where(x => x != null && !string.IsNullOrWhiteSpace(x.Name)))
            {
                string k = BuildDefinedNameKey(n);
                if (!bMap.ContainsKey(k)) bMap[k] = n;
            }
            var rMap = new Dictionary<string, DefinedNameSnapshot>(StringComparer.OrdinalIgnoreCase);
            foreach (var n in r.DefinedNames.Where(x => x != null && !string.IsNullOrWhiteSpace(x.Name)))
            {
                string k = BuildDefinedNameKey(n);
                if (!rMap.ContainsKey(k)) rMap[k] = n;
            }

            foreach (var kv in bMap)
            {
                if (!rMap.TryGetValue(kv.Key, out var rName))
                {
                    diffs.Add($"[Removed Name] {FormatNameLabel(kv.Value)}: {kv.Value.RefersTo}");
                }
                else
                {
                    string bRefNorm = NormalizeDefinedNameRefersTo(kv.Value.RefersTo);
                    string rRefNorm = NormalizeDefinedNameRefersTo(rName.RefersTo);
                    bool refChanged = !string.Equals(bRefNorm, rRefNorm, StringComparison.Ordinal);
                    bool visChanged = kv.Value.Visible != rName.Visible;
                    if (refChanged || visChanged)
                    {
                        string visNote = visChanged ? $" (Visibility: {(kv.Value.Visible ? "Visible" : "Hidden")} -> {(rName.Visible ? "Visible" : "Hidden")})" : string.Empty;
                        diffs.Add($"[Changed Name] {FormatNameLabel(kv.Value)}: {kv.Value.RefersTo}  -->  {rName.RefersTo}{visNote}");
                    }
                }
            }
            foreach (var kv in rMap)
            {
                if (!bMap.ContainsKey(kv.Key))
                {
                    diffs.Add($"[Added Name] {FormatNameLabel(kv.Value)}: {kv.Value.RefersTo}");
                }
            }
        }

        private static string BuildDefinedNameKey(DefinedNameSnapshot dn)
        {
            // Open XML prefixes built-in Excel names with "_xlnm." (e.g. _xlnm.Print_Area), whereas live Excel COM omits "_xlnm.".
            string cleanName = (dn.Name ?? string.Empty).Trim();
            if (cleanName.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase))
            {
                cleanName = cleanName.Substring(6);
            }
            return (dn.ScopeSheet ?? string.Empty) + "!" + cleanName;
        }

        private static string NormalizeDefinedNameRefersTo(string refersTo)
        {
            if (string.IsNullOrWhiteSpace(refersTo)) return string.Empty;
            string s = refersTo.Trim();
            if (!s.StartsWith("=", StringComparison.Ordinal)) s = "=" + s;
            return ExcelFormulaReferenceParser.NormalizeFormulaForDiff(s);
        }

        private static string FormatNameLabel(DefinedNameSnapshot dn)
        {
            return string.IsNullOrEmpty(dn.ScopeSheet) ? dn.Name : $"{dn.ScopeSheet}!{dn.Name}";
        }

        private static void CompareExternalLinks(WorkbookSnapshot b, WorkbookSnapshot r, List<string> diffs)
        {
            var bMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (string x in b.ExternalLinkSources ?? new List<string>())
            {
                if (string.IsNullOrWhiteSpace(x)) continue;
                string key = NormalizeExternalLinkKey(x, b.FullPath);
                if (!bMap.ContainsKey(key)) bMap[key] = x;
            }
            var rMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (string x in r.ExternalLinkSources ?? new List<string>())
            {
                if (string.IsNullOrWhiteSpace(x)) continue;
                string key = NormalizeExternalLinkKey(x, r.FullPath);
                if (!rMap.ContainsKey(key)) rMap[key] = x;
            }
            foreach (var kv in bMap)
            {
                if (!rMap.ContainsKey(kv.Key)) diffs.Add("[Removed External Link] " + kv.Value);
            }
            foreach (var kv in rMap)
            {
                if (!bMap.ContainsKey(kv.Key)) diffs.Add("[Added External Link] " + kv.Value);
            }
        }

        private static string NormalizeExternalLinkKey(string rawLink, string workbookFullPath)
        {
            string s = (rawLink ?? string.Empty).Trim();
            if (s.StartsWith("[DDE]", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("[OLE]", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                return s;
            }
            if (s.StartsWith("file:///", StringComparison.OrdinalIgnoreCase))
            {
                s = s.Substring(8);
            }
            else if (s.StartsWith("file://", StringComparison.OrdinalIgnoreCase))
            {
                s = @"\\" + s.Substring(7);
            }
            s = s.Replace('/', '\\');
            bool isRooted = (s.Length >= 2 && s[1] == ':') || s.StartsWith(@"\\", StringComparison.Ordinal);
            if (!isRooted && !string.IsNullOrWhiteSpace(workbookFullPath) &&
                !workbookFullPath.StartsWith("http://", StringComparison.OrdinalIgnoreCase) &&
                !workbookFullPath.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                try
                {
                    string dir = Path.GetDirectoryName(workbookFullPath);
                    if (!string.IsNullOrEmpty(dir)) s = Path.GetFullPath(Path.Combine(dir, s));
                }
                catch { }
            }
            return s;
        }

        private static SheetAlignmentData AlignSheet(SheetSnapshot bSheet, SheetSnapshot rSheet, double numericTolerance)
        {
            var summary = new SheetDiffSummary
            {
                SheetName = bSheet.Name,
                Status = bSheet.Visibility != rSheet.Visibility
                    ? $"VisibilityChanged ({bSheet.Visibility} -> {rSheet.Visibility})"
                    : "Matched"
            };

            // O(N) pre-grouping by row & column (eliminates O(R * Cells) quadratic scans!)
            var bByRow = GroupCellsByRow(bSheet);
            var rByRow = GroupCellsByRow(rSheet);
            var bByCol = GroupCellsByCol(bSheet);
            var rByCol = GroupCellsByCol(rSheet);

            var bRows = bByRow.Keys.OrderBy(x => x).ToList();
            var rRows = rByRow.Keys.OrderBy(x => x).ToList();
            var bCols = bByCol.Keys.OrderBy(x => x).ToList();
            var rCols = rByCol.Keys.OrderBy(x => x).ToList();

            // Axis-decoupled row signatures (no c.Col dependence!) & column signatures (no c.Row dependence!)
            var bRowSigs = bRows.Select(r => BuildAxisDecoupledRowSignature(bByRow[r], numericTolerance)).ToArray();
            var rRowSigs = rRows.Select(r => BuildAxisDecoupledRowSignature(rByRow[r], numericTolerance)).ToArray();
            var bColSigs = bCols.Select(c => BuildAxisDecoupledColSignature(bByCol[c], numericTolerance)).ToArray();
            var rColSigs = rCols.Select(c => BuildAxisDecoupledColSignature(rByCol[c], numericTolerance)).ToArray();

            bool rowDirectFallback;
            bool colDirectFallback;
            var rowPairs = AlignSequencesHirschberg(bRows, bRowSigs, rRows, rRowSigs, MaxLcsRows, out int insRows, out int delRows, out rowDirectFallback);
            var colPairs = AlignSequencesHirschberg(bCols, bColSigs, rCols, rColSigs, MaxLcsCols, out int insCols, out int delCols, out colDirectFallback);

            summary.InsertedRows = insRows;
            summary.DeletedRows = delRows;
            summary.InsertedCols = insCols;
            summary.DeletedCols = delCols;
            if (insRows > 0 || delRows > 0) summary.ShiftNotes.Add($"Rows: +{insRows} inserted, -{delRows} deleted");
            if (insCols > 0 || delCols > 0) summary.ShiftNotes.Add($"Cols: +{insCols} inserted, -{delCols} deleted");
            if (rowDirectFallback) summary.ShiftNotes.Add($"Row count exceeded {MaxLcsRows:N0}; fell back to direct row coordinate comparison.");
            if (colDirectFallback) summary.ShiftNotes.Add($"Col count exceeded {MaxLcsCols:N0}; fell back to direct col coordinate comparison.");

            return new SheetAlignmentData
            {
                Baseline = bSheet,
                Revised = rSheet,
                Summary = summary,
                RowMap = rowPairs,
                ColMap = colPairs,
                MatchedBaseRows = new HashSet<int>(rowPairs.Keys),
                MatchedRevRows = new HashSet<int>(rowPairs.Values),
                MatchedBaseCols = new HashSet<int>(colPairs.Keys),
                MatchedRevCols = new HashSet<int>(colPairs.Values),
                BaseByRow = bByRow,
                RevByRow = rByRow
            };
        }

        private static void CompareAlignedSheetCells(
            SheetAlignmentData al,
            double tolerance,
            Func<string, int, int?> mapRow,
            Func<string, int, int?> mapCol,
            WorkbookDiffReport report)
        {
            var summary = al.Summary;
            string sheetName = al.Baseline.Name;
            var pendingDiffs = new List<Tuple<int, int, CellDiffItem>>();

            // Reverse lookup for matched revised cells so we iterate O(|PopulatedCells|) instead of O(Rows * Cols)!
            var revToBaseCol = new Dictionary<int, int>();
            foreach (var kv in al.ColMap) revToBaseCol[kv.Value] = kv.Key;

            // 1. Walk all populated baseline rows in ascending row order
            foreach (int bRow in al.BaseByRow.Keys.OrderBy(x => x))
            {
                bool rowMatched = al.RowMap.TryGetValue(bRow, out int rRow);
                var rowCells = al.BaseByRow[bRow];

                if (!rowMatched)
                {
                    foreach (var bc in rowCells)
                    {
                        summary.RemovedCells++;
                        pendingDiffs.Add(Tuple.Create(bc.Row, bc.Col, new CellDiffItem
                        {
                            SheetName = sheetName,
                            BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bc.Row, bc.Col),
                            RevisedAddress = "(deleted row)",
                            Kind = CellDiffKind.Removed,
                            BaselineFormula = bc.Formula,
                            BaselineValue = FormatDiffValue(bc, null)
                        }));
                    }
                    continue;
                }

                // Matched row -> check each populated baseline cell
                foreach (var bc in rowCells)
                {
                    if (!al.ColMap.TryGetValue(bc.Col, out int rCol))
                    {
                        summary.RemovedCells++;
                        pendingDiffs.Add(Tuple.Create(bc.Row, bc.Col, new CellDiffItem
                        {
                            SheetName = sheetName,
                            BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bc.Row, bc.Col),
                            RevisedAddress = "(deleted col)",
                            Kind = CellDiffKind.Removed,
                            BaselineFormula = bc.Formula,
                            BaselineValue = FormatDiffValue(bc, null)
                        }));
                        continue;
                    }

                    al.Revised.TryGetCell(rRow, rCol, out CellSnapshot rc);
                    if (rc == null || rc.IsEmpty)
                    {
                        summary.RemovedCells++;
                        pendingDiffs.Add(Tuple.Create(rRow, rCol, new CellDiffItem
                        {
                            SheetName = sheetName,
                            BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bc.Row, bc.Col),
                            RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rRow, rCol),
                            Kind = CellDiffKind.Removed,
                            BaselineFormula = bc.Formula,
                            BaselineValue = FormatDiffValue(bc, null)
                        }));
                        continue;
                    }

                    // Both baseline & revised cells exist at aligned coordinates!
                    if (bc.HasFormula || rc.HasFormula)
                    {
                        if (bc.HasFormula != rc.HasFormula)
                        {
                            summary.FormulaChanges++;
                            pendingDiffs.Add(Tuple.Create(rRow, rCol, new CellDiffItem
                            {
                                SheetName = sheetName,
                                BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bc.Row, bc.Col),
                                RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rRow, rCol),
                                Kind = CellDiffKind.FormulaChanged,
                                BaselineFormula = bc.HasFormula ? bc.Formula : "(constant)",
                                RevisedFormula = rc.HasFormula ? rc.Formula : "(constant)",
                                BaselineValue = FormatDiffValue(bc, rc),
                                RevisedValue = FormatDiffValue(rc, bc)
                            }));
                        }
                        else
                        {
                            bool logicSame = AreFormulasLogicallyEquivalent(sheetName, bc, rc, mapRow, mapCol);
                            if (!logicSame)
                            {
                                summary.FormulaChanges++;
                                pendingDiffs.Add(Tuple.Create(rRow, rCol, new CellDiffItem
                                {
                                    SheetName = sheetName,
                                    BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bc.Row, bc.Col),
                                    RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rRow, rCol),
                                    Kind = CellDiffKind.FormulaChanged,
                                    BaselineFormula = bc.Formula,
                                    RevisedFormula = rc.Formula,
                                    BaselineValue = FormatDiffValue(bc, rc),
                                    RevisedValue = FormatDiffValue(rc, bc)
                                }));
                            }
                            else if (!ValuesEqual(bc, rc, tolerance))
                            {
                                summary.ValueChanges++;
                                pendingDiffs.Add(Tuple.Create(rRow, rCol, new CellDiffItem
                                {
                                    SheetName = sheetName,
                                    BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bc.Row, bc.Col),
                                    RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rRow, rCol),
                                    Kind = CellDiffKind.ValueChanged,
                                    BaselineFormula = bc.Formula,
                                    RevisedFormula = rc.Formula,
                                    BaselineValue = FormatDiffValue(bc, rc),
                                    RevisedValue = FormatDiffValue(rc, bc)
                                }));
                            }
                        }
                    }
                    else if (!ValuesEqual(bc, rc, tolerance))
                    {
                        summary.ValueChanges++;
                        pendingDiffs.Add(Tuple.Create(rRow, rCol, new CellDiffItem
                        {
                            SheetName = sheetName,
                            BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bc.Row, bc.Col),
                            RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rRow, rCol),
                            Kind = CellDiffKind.ValueChanged,
                            BaselineValue = FormatDiffValue(bc, rc),
                            RevisedValue = FormatDiffValue(rc, bc)
                        }));
                    }
                }
            }

            // 2. Walk all populated revised rows in ascending order to capture Added cells / inserted rows & columns
            var revToBaseRow = new Dictionary<int, int>();
            foreach (var kv in al.RowMap) revToBaseRow[kv.Value] = kv.Key;

            foreach (int rRow in al.RevByRow.Keys.OrderBy(x => x))
            {
                bool rowMatched = revToBaseRow.TryGetValue(rRow, out int bRow);
                var rowCells = al.RevByRow[rRow];

                if (!rowMatched)
                {
                    foreach (var rc in rowCells)
                    {
                        summary.AddedCells++;
                        pendingDiffs.Add(Tuple.Create(rc.Row, rc.Col, new CellDiffItem
                        {
                            SheetName = sheetName,
                            BaselineAddress = "(inserted row)",
                            RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rc.Row, rc.Col),
                            Kind = CellDiffKind.Added,
                            RevisedFormula = rc.Formula,
                            RevisedValue = FormatDiffValue(rc, null)
                        }));
                    }
                    continue;
                }

                foreach (var rc in rowCells)
                {
                    if (!revToBaseCol.TryGetValue(rc.Col, out int bCol))
                    {
                        summary.AddedCells++;
                        pendingDiffs.Add(Tuple.Create(rc.Row, rc.Col, new CellDiffItem
                        {
                            SheetName = sheetName,
                            BaselineAddress = "(inserted col)",
                            RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rc.Row, rc.Col),
                            Kind = CellDiffKind.Added,
                            RevisedFormula = rc.Formula,
                            RevisedValue = FormatDiffValue(rc, null)
                        }));
                        continue;
                    }

                    // If baseline cell was empty at aligned (bRow, bCol), it's a newly added cell
                    if (!al.Baseline.TryGetCell(bRow, bCol, out CellSnapshot bc) || bc.IsEmpty)
                    {
                        summary.AddedCells++;
                        pendingDiffs.Add(Tuple.Create(rc.Row, rc.Col, new CellDiffItem
                        {
                            SheetName = sheetName,
                            BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bRow, bCol),
                            RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rc.Row, rc.Col),
                            Kind = CellDiffKind.Added,
                            RevisedFormula = rc.Formula,
                            RevisedValue = FormatDiffValue(rc, null)
                        }));
                    }
                }
            }

            // Sort diffs deterministically by (Row, Col) and record uncapped totals + truncation flag
            pendingDiffs.Sort((a, b) => a.Item1 != b.Item1 ? a.Item1.CompareTo(b.Item1) : a.Item2.CompareTo(b.Item2));
            foreach (var item in pendingDiffs)
            {
                report.UncappedCellDiffCount++;
                if (report.CellDiffs.Count < MaxReportedCellDiffs)
                {
                    report.CellDiffs.Add(item.Item3);
                }
                else
                {
                    report.CellDiffsTruncated = true;
                }
            }
        }

        private static bool AreFormulasLogicallyEquivalent(
            string sheetName,
            CellSnapshot bc,
            CellSnapshot rc,
            Func<string, int, int?> mapRow,
            Func<string, int, int?> mapCol)
        {
            // Fast path 1: Normalized literal A1 match (preserves exact string-literal case!)
            string normBase = ExcelFormulaReferenceParser.NormalizeFormulaForDiff(bc.Formula);
            string normRev = ExcelFormulaReferenceParser.NormalizeFormulaForDiff(rc.Formula);
            if (string.Equals(normBase, normRev, StringComparison.Ordinal)) return true;

            // Fast path 2: Exact R1C1 match (relative refs shifted by same delta as cell itself; preserves string-literal case!)
            string normBaseR1C1 = ExcelFormulaReferenceParser.NormalizeFormulaForDiff(WorkbookRiskAnalyzer.GetCanonicalR1C1(bc));
            string normRevR1C1 = ExcelFormulaReferenceParser.NormalizeFormulaForDiff(WorkbookRiskAnalyzer.GetCanonicalR1C1(rc));
            if (string.Equals(normBaseR1C1, normRevR1C1, StringComparison.Ordinal)) return true;

            // Path 3: Project every baseline reference (relative AND $-absolute, same-sheet AND cross-sheet!) through matched maps!
            string projected = ExcelFormulaReferenceParser.ProjectFormulaThroughMaps(bc.Formula, sheetName, mapRow, mapCol);
            string normProjected = ExcelFormulaReferenceParser.NormalizeFormulaForDiff(projected);
            return string.Equals(normProjected, normRev, StringComparison.Ordinal);
        }

        private static bool ValuesEqual(CellSnapshot a, CellSnapshot b, double tolerance)
        {
            // Treat uncached formula empty value cleanly against empty string
            if (a.HasFormula && b.HasFormula &&
                string.IsNullOrEmpty(a.DisplayValue) && string.IsNullOrEmpty(b.DisplayValue) &&
                (a.ValueKind == CellValueKind.Empty || a.ValueKind == CellValueKind.Text) &&
                (b.ValueKind == CellValueKind.Empty || b.ValueKind == CellValueKind.Text))
            {
                return true;
            }

            if (a.ValueKind != b.ValueKind) return false;
            if (a.ValueKind == CellValueKind.Number && a.NumericValue.HasValue && b.NumericValue.HasValue)
            {
                double av = a.NumericValue.Value;
                double bv = b.NumericValue.Value;
                if (av == bv) return true; // handles exact equality including +Inf == +Inf, -Inf == -Inf
                if (double.IsNaN(av) && double.IsNaN(bv)) return true;
                if (double.IsInfinity(av) || double.IsInfinity(bv) || double.IsNaN(av) || double.IsNaN(bv)) return false;
                double diff = Math.Abs(av - bv);
                return !double.IsInfinity(diff) && diff <= tolerance;
            }
            return string.Equals(a.DisplayValue ?? string.Empty, b.DisplayValue ?? string.Empty, StringComparison.Ordinal);
        }

        private static string FormatDiffValue(CellSnapshot cell, CellSnapshot counterpart)
        {
            if (cell == null) return string.Empty;
            string disp = cell.DisplayValue ?? string.Empty;
            if (counterpart != null &&
                cell.ValueKind != counterpart.ValueKind &&
                string.Equals(disp, counterpart.DisplayValue ?? string.Empty, StringComparison.Ordinal))
            {
                return $"{disp} ({cell.ValueKind})";
            }
            return disp;
        }

        private static Dictionary<int, List<CellSnapshot>> GroupCellsByRow(SheetSnapshot sheet)
        {
            var map = new Dictionary<int, List<CellSnapshot>>();
            foreach (var c in sheet.Cells.Values)
            {
                if (!map.TryGetValue(c.Row, out var list))
                {
                    list = new List<CellSnapshot>();
                    map[c.Row] = list;
                }
                list.Add(c);
            }
            foreach (var list in map.Values) list.Sort((a, b) => a.Col.CompareTo(b.Col));
            return map;
        }

        private static Dictionary<int, List<CellSnapshot>> GroupCellsByCol(SheetSnapshot sheet)
        {
            var map = new Dictionary<int, List<CellSnapshot>>();
            foreach (var c in sheet.Cells.Values)
            {
                if (!map.TryGetValue(c.Col, out var list))
                {
                    list = new List<CellSnapshot>();
                    map[c.Col] = list;
                }
                list.Add(c);
            }
            foreach (var list in map.Values) list.Sort((a, b) => a.Row.CompareTo(b.Row));
            return map;
        }

        /// <summary>
        /// Axis-decoupled row signature (NO c.Col indices!) so inserting/deleting columns NEVER breaks row alignment!
        /// Uses ordered text labels first, falling back to coordinate-stripped formula skeletons or quantized numbers.
        /// </summary>
        private static string BuildAxisDecoupledRowSignature(List<CellSnapshot> cells, double tolerance)
        {
            var sb = new StringBuilder();
            int texts = 0;
            for (int i = 0; i < cells.Count && texts < 5; i++)
            {
                var c = cells[i];
                if (!c.HasFormula && c.ValueKind == CellValueKind.Text && !string.IsNullOrWhiteSpace(c.DisplayValue))
                {
                    if (sb.Length > 0) sb.Append('|');
                    sb.Append("T:").Append(c.DisplayValue.Trim());
                    texts++;
                }
            }
            if (texts > 0) return sb.ToString();

            // Formula-only row: use coordinate-independent formula skeleton (ignores shifted row/col numbers!)
            int forms = 0;
            for (int i = 0; i < cells.Count && forms < 4; i++)
            {
                var c = cells[i];
                if (c.HasFormula)
                {
                    if (sb.Length > 0) sb.Append('|');
                    sb.Append("F:").Append(BuildCoordinateIndependentFormulaSkeleton(c.Formula));
                    forms++;
                }
            }
            if (forms > 0) return sb.ToString();

            // Numeric-only row fallback
            for (int i = 0; i < Math.Min(cells.Count, 6); i++)
            {
                if (sb.Length > 0) sb.Append('|');
                sb.Append("V:").Append(FormatSignatureValue(cells[i], tolerance));
            }
            return sb.ToString();
        }

        /// <summary>
        /// Axis-decoupled column signature (NO c.Row indices!) so inserting/deleting rows NEVER breaks column alignment!
        /// </summary>
        private static string BuildAxisDecoupledColSignature(List<CellSnapshot> cells, double tolerance)
        {
            var sb = new StringBuilder();
            int texts = 0;
            for (int i = 0; i < Math.Min(cells.Count, 12) && texts < 4; i++)
            {
                var c = cells[i];
                if (!c.HasFormula && c.ValueKind == CellValueKind.Text && !string.IsNullOrWhiteSpace(c.DisplayValue))
                {
                    if (sb.Length > 0) sb.Append('|');
                    sb.Append("T:").Append(c.DisplayValue.Trim());
                    texts++;
                }
            }
            if (texts > 0) return sb.ToString();

            for (int i = 0; i < Math.Min(cells.Count, 6); i++)
            {
                if (sb.Length > 0) sb.Append('|');
                sb.Append(cells[i].HasFormula
                    ? "F:" + BuildCoordinateIndependentFormulaSkeleton(cells[i].Formula)
                    : "V:" + FormatSignatureValue(cells[i], tolerance));
            }
            return sb.ToString();
        }

        private static string BuildCoordinateIndependentFormulaSkeleton(string formula)
        {
            if (string.IsNullOrEmpty(formula)) return string.Empty;
            var p = ExcelFormulaReferenceParser.Parse(formula);
            var sb = new StringBuilder();
            foreach (var fn in p.Functions) sb.Append(fn.Name).Append('(').Append(fn.ArgumentCount).Append(')');
            foreach (var id in p.Identifiers) sb.Append('#').Append(id.ToUpperInvariant());
            sb.Append(":R").Append(p.References.Count);
            return sb.ToString();
        }

        private static string FormatSignatureValue(CellSnapshot c, double tolerance)
        {
            if (c.ValueKind == CellValueKind.Number && c.NumericValue.HasValue && tolerance > 0 && tolerance < 1.0)
            {
                double q = Math.Round(c.NumericValue.Value / Math.Max(tolerance * 10.0, 1e-9)) * Math.Max(tolerance * 10.0, 1e-9);
                return q.ToString("G10", CultureInfo.InvariantCulture);
            }
            return c.DisplayValue ?? string.Empty;
        }

        /// <summary>
        /// Aligns two sequences of indices using linear-space Hirschberg LCS (zero LOH <c>int[,]</c> allocations!)
        /// plus similarity-aware pairing of unmatched edit gaps.
        /// </summary>
        private static Dictionary<int, int> AlignSequencesHirschberg(
            List<int> baseIds,
            string[] baseSigs,
            List<int> revIds,
            string[] revSigs,
            int maxLen,
            out int insertedCount,
            out int deletedCount,
            out bool usedDirectFallback)
        {
            var matchedPairs = new Dictionary<int, int>();
            insertedCount = 0;
            deletedCount = 0;
            usedDirectFallback = false;

            int m = baseIds.Count;
            int n = revIds.Count;
            if (m == 0) { insertedCount = n; return matchedPairs; }
            if (n == 0) { deletedCount = m; return matchedPairs; }

            // Strip matching prefix & suffix in O(min(m, n))
            int prefix = 0;
            while (prefix < m && prefix < n && string.Equals(baseSigs[prefix], revSigs[prefix], StringComparison.Ordinal))
            {
                matchedPairs[baseIds[prefix]] = revIds[prefix];
                prefix++;
            }
            int suffix = 0;
            while (suffix < (m - prefix) && suffix < (n - prefix) &&
                   string.Equals(baseSigs[m - 1 - suffix], revSigs[n - 1 - suffix], StringComparison.Ordinal))
            {
                matchedPairs[baseIds[m - 1 - suffix]] = revIds[n - 1 - suffix];
                suffix++;
            }

            int midM = m - prefix - suffix;
            int midN = n - prefix - suffix;
            if (midM == 0) { insertedCount = midN; return matchedPairs; }
            if (midN == 0) { deletedCount = midM; return matchedPairs; }

            if (midM > maxLen || midN > maxLen)
            {
                usedDirectFallback = true;
                return AlignDirect(baseIds, revIds, out insertedCount, out deletedCount);
            }

            // Linear-space Hirschberg LCS returns matched (baseIdx, revIdx) pairs in strictly increasing order!
            var lcsIdxPairs = new List<Tuple<int, int>>();
            HirschbergLcs(baseSigs, prefix, midM, revSigs, prefix, midN, lcsIdxPairs);

            int curB = prefix;
            int curR = prefix;
            foreach (var pair in lcsIdxPairs)
            {
                PairGapBySimilarity(baseIds, baseSigs, curB, pair.Item1, revIds, revSigs, curR, pair.Item2, matchedPairs, ref insertedCount, ref deletedCount);
                matchedPairs[baseIds[pair.Item1]] = revIds[pair.Item2];
                curB = pair.Item1 + 1;
                curR = pair.Item2 + 1;
            }
            PairGapBySimilarity(baseIds, baseSigs, curB, m - suffix, revIds, revSigs, curR, n - suffix, matchedPairs, ref insertedCount, ref deletedCount);

            return matchedPairs;
        }

        private static void HirschbergLcs(
            string[] a, int aStart, int aLen,
            string[] b, int bStart, int bLen,
            List<Tuple<int, int>> output)
        {
            if (aLen <= 0 || bLen <= 0) return;
            if (aLen == 1)
            {
                string target = a[aStart];
                for (int j = 0; j < bLen; j++)
                {
                    if (string.Equals(target, b[bStart + j], StringComparison.Ordinal))
                    {
                        output.Add(Tuple.Create(aStart, bStart + j));
                        return;
                    }
                }
                return;
            }
            if (bLen == 1)
            {
                string target = b[bStart];
                for (int i = 0; i < aLen; i++)
                {
                    if (string.Equals(a[aStart + i], target, StringComparison.Ordinal))
                    {
                        output.Add(Tuple.Create(aStart + i, bStart));
                        return;
                    }
                }
                return;
            }

            int mid = aLen / 2;
            int[] leftScore = ComputeLcsScoreRow(a, aStart, mid, b, bStart, bLen, reverse: false);
            int[] rightScore = ComputeLcsScoreRow(a, aStart + mid, aLen - mid, b, bStart, bLen, reverse: true);

            int bestK = 0;
            int bestVal = -1;
            for (int k = 0; k <= bLen; k++)
            {
                int val = leftScore[k] + rightScore[bLen - k];
                if (val > bestVal)
                {
                    bestVal = val;
                    bestK = k;
                }
            }

            HirschbergLcs(a, aStart, mid, b, bStart, bestK, output);
            HirschbergLcs(a, aStart + mid, aLen - mid, b, bStart + bestK, bLen - bestK, output);
        }

        private static int[] ComputeLcsScoreRow(string[] a, int aStart, int aLen, string[] b, int bStart, int bLen, bool reverse)
        {
            int[] prev = new int[bLen + 1];
            int[] curr = new int[bLen + 1];

            for (int i = 1; i <= aLen; i++)
            {
                string ai = reverse ? a[aStart + aLen - i] : a[aStart + i - 1];
                curr[0] = 0;
                for (int j = 1; j <= bLen; j++)
                {
                    string bj = reverse ? b[bStart + bLen - j] : b[bStart + j - 1];
                    if (string.Equals(ai, bj, StringComparison.Ordinal))
                    {
                        curr[j] = prev[j - 1] + 1;
                    }
                    else
                    {
                        curr[j] = prev[j] >= curr[j - 1] ? prev[j] : curr[j - 1];
                    }
                }
                int[] swap = prev;
                prev = curr;
                curr = swap;
            }
            return prev;
        }

        /// <summary>
        /// Pairs unmatched gap segments between LCS anchors using token similarity (preserving monotonicity)
        /// so editing one row directly next to an inserted row matches the edited row to itself rather than
        /// blindly pairing index-0 with the newly inserted row.
        /// </summary>
        private static void PairGapBySimilarity(
            List<int> baseIds, string[] baseSigs, int bStart, int bEnd,
            List<int> revIds, string[] revSigs, int rStart, int rEnd,
            Dictionary<int, int> matchedPairs,
            ref int insertedCount,
            ref int deletedCount)
        {
            int bCount = bEnd - bStart;
            int rCount = rEnd - rStart;
            if (bCount == 0 && rCount == 0) return;
            if (bCount == 0) { insertedCount += rCount; return; }
            if (rCount == 0) { deletedCount += bCount; return; }

            // If small gap, match by highest token overlap (e.g. same label with edited value/formula!)
            int pairs = Math.Min(bCount, rCount);
            if (bCount <= 25 && rCount <= 25)
            {
                var usedR = new bool[rCount];
                int lastMatchedR = -1;
                int paired = 0;
                for (int bi = 0; bi < bCount; bi++)
                {
                    int bestR = -1;
                    int bestScore = 0;
                    for (int ri = lastMatchedR + 1; ri < rCount; ri++)
                    {
                        if (usedR[ri]) continue;
                        int score = SignatureSimilarity(baseSigs[bStart + bi], revSigs[rStart + ri]);
                        if (score > bestScore)
                        {
                            bestScore = score;
                            bestR = ri;
                        }
                    }
                    if (bestR >= 0 && bestScore >= 2)
                    {
                        matchedPairs[baseIds[bStart + bi]] = revIds[rStart + bestR];
                        usedR[bestR] = true;
                        lastMatchedR = bestR;
                        paired++;
                    }
                }
                if (paired > 0)
                {
                    deletedCount += (bCount - paired);
                    insertedCount += (rCount - paired);
                    return;
                }
            }

            // Default fallback for equal-size in-place edits with completely changed labels
            for (int k = 0; k < pairs; k++)
            {
                matchedPairs[baseIds[bStart + k]] = revIds[rStart + k];
            }
            if (rCount > bCount) insertedCount += (rCount - bCount);
            if (bCount > rCount) deletedCount += (bCount - rCount);
        }

        private static int SignatureSimilarity(string a, string b)
        {
            if (string.IsNullOrEmpty(a) || string.IsNullOrEmpty(b)) return 0;
            if (string.Equals(a, b, StringComparison.Ordinal)) return 100;
            var ta = a.Split('|');
            var tb = new HashSet<string>(b.Split('|'), StringComparer.OrdinalIgnoreCase);
            int shared = 0;
            for (int i = 0; i < ta.Length; i++)
            {
                if (tb.Contains(ta[i])) shared += ta[i].StartsWith("T:", StringComparison.Ordinal) ? 4 : 2;
            }
            return shared;
        }

        private static Dictionary<int, int> AlignDirect(List<int> baseIds, List<int> revIds, out int insertedCount, out int deletedCount)
        {
            var rSet = new HashSet<int>(revIds);
            var bSet = new HashSet<int>(baseIds);
            var matched = new Dictionary<int, int>();
            foreach (int b in baseIds)
            {
                if (rSet.Contains(b)) matched[b] = b;
            }
            insertedCount = revIds.Count(r => !bSet.Contains(r));
            deletedCount = baseIds.Count(b => !rSet.Contains(b));
            return matched;
        }
    }
}
