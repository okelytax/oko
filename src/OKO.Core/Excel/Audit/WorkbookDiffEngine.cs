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
        private const int MaxMyersD = 512;
        private const int MaxReportedCellDiffs = 5000;
        private const int MaxSignatureTokenChars = 128;

        private sealed class SheetAlignmentData
        {
            public SheetSnapshot Baseline;
            public SheetSnapshot Revised;
            public SheetDiffSummary Summary;
            public Dictionary<int, int> RowMap; // baseRow -> revRow
            public Dictionary<int, int> ColMap; // baseCol -> revCol
            public bool HasShift;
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
                HasHiddenSheets = baseline.Sheets.Any(s => s.Visibility != SheetVisibilityKind.Visible) ||
                                  revised.Sheets.Any(s => s.Visibility != SheetVisibilityKind.Visible),
                VbaStatus = ClassifyVbaDiff(baseline, revised)
            };

            if (baseline.IsDate1904 != revised.IsDate1904)
            {
                report.StructuralDiffs.Add($"[Date System] {(baseline.IsDate1904 ? "1904" : "1900")} -> {(revised.IsDate1904 ? "1904" : "1900")}");
            }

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
            var skeletonCache = new Dictionary<string, string>(StringComparer.Ordinal);
            bool anySheetHasShift = false;

            foreach (var bSheet in baseline.Sheets)
            {
                if (!revSheetMap.TryGetValue(bSheet.Name, out SheetSnapshot rSheet))
                {
                    report.SheetSummaries.Add(new SheetDiffSummary
                    {
                        SheetName = bSheet.Name,
                        Status = "Removed",
                        BaselineVisibility = bSheet.Visibility,
                        RevisedVisibility = bSheet.Visibility,
                        RemovedCells = bSheet.Cells.Count
                    });
                    report.StructuralDiffs.Add($"[Removed Sheet] {bSheet.Name} ({bSheet.Cells.Count:N0} populated cells)");
                    continue;
                }

                seenRev.Add(rSheet.Name);
                matchedBaseOrder.Add(bSheet.Name);
                var align = AlignSheet(bSheet, rSheet, numericTolerance, skeletonCache);
                if (align.HasShift) anySheetHasShift = true;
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
                    BaselineVisibility = rSheet.Visibility,
                    RevisedVisibility = rSheet.Visibility,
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
                CompareAlignedSheetCells(
                    al, numericTolerance, anySheetHasShift,
                    baseline.ExternalLinkSources, revised.ExternalLinkSources,
                    MapRowForSheet, MapColForSheet, report);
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
                    bool refChanged;
                    if (string.Equals(kv.Value.RefersTo, rName.RefersTo, StringComparison.Ordinal))
                    {
                        refChanged = false;
                    }
                    else
                    {
                        string bRefNorm = NormalizeDefinedNameRefersTo(kv.Value.RefersTo, b.ExternalLinkSources);
                        string rRefNorm = NormalizeDefinedNameRefersTo(rName.RefersTo, r.ExternalLinkSources);
                        refChanged = !string.Equals(bRefNorm, rRefNorm, StringComparison.Ordinal);
                    }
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

        private static string NormalizeDefinedNameRefersTo(string refersTo, IReadOnlyList<string> externalLinks)
        {
            if (string.IsNullOrWhiteSpace(refersTo)) return string.Empty;
            string s = refersTo.Trim();
            if (!s.StartsWith("=", StringComparison.Ordinal)) s = "=" + s;
            return ExcelFormulaReferenceParser.NormalizeFormulaForDiff(s, externalLinks);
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

        /// <summary>
        /// Purely lexical, zero-filesystem-I/O external link key normalizer (never invokes Win32
        /// <c>GetLongPathNameW</c> / SMB via <c>Path.GetFullPath</c> on untrusted workbook targets!).
        /// Handles <c>http(s)://</c> percent-encoding, relative SharePoint/OneDrive targets, 4-slash UNC
        /// <c>file:////server/share</c>, local <c>file:///</c> drive URIs, and lexical <c>.</c>/<c>..</c> collapsing.
        /// </summary>
        internal static string NormalizeExternalLinkKey(string rawLink, string workbookFullPath)
        {
            string s = (rawLink ?? string.Empty).Trim();
            if (s.StartsWith("[DDE]", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("[OLE]", StringComparison.OrdinalIgnoreCase))
            {
                return s;
            }
            if (s.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                return NormalizeHttpUrlKey(s);
            }

            if (s.StartsWith("file:////", StringComparison.OrdinalIgnoreCase))
            {
                // 4-slash file URI -> UNC \\server\share\...
                s = @"\\" + SafeUriUnescape(s.Substring(9));
            }
            else if (s.StartsWith("file:///", StringComparison.OrdinalIgnoreCase))
            {
                s = SafeUriUnescape(s.Substring(8));
            }
            else if (s.StartsWith("file://", StringComparison.OrdinalIgnoreCase))
            {
                s = @"\\" + SafeUriUnescape(s.Substring(7));
            }
            else
            {
                s = SafeUriUnescape(s);
            }

            bool isBackslashStyle = s.IndexOf('\\') >= 0 || (s.Length >= 2 && s[1] == ':');
            string wb = (workbookFullPath ?? string.Empty).Trim();

            // Relative Open XML target inside an OneDrive/SharePoint https:// workbook
            if (!isBackslashStyle &&
                !s.StartsWith("/", StringComparison.Ordinal) &&
                (wb.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                 wb.StartsWith("https://", StringComparison.OrdinalIgnoreCase)))
            {
                try
                {
                    if (Uri.TryCreate(wb, UriKind.Absolute, out Uri baseUri) &&
                        Uri.TryCreate(baseUri, s.Replace('\\', '/'), out Uri combinedUri))
                    {
                        return NormalizeHttpUrlKey(combinedUri.AbsoluteUri);
                    }
                }
                catch { }
            }

            string slashNorm = s.Replace('/', '\\');
            bool isUnc = slashNorm.StartsWith(@"\\", StringComparison.Ordinal);
            bool isDriveRooted = slashNorm.Length >= 2 && char.IsLetter(slashNorm[0]) && slashNorm[1] == ':';
            bool isSingleRooted = !isUnc && slashNorm.StartsWith(@"\", StringComparison.Ordinal);

            if (!isUnc && !isDriveRooted && !isSingleRooted &&
                !string.IsNullOrEmpty(wb) &&
                !wb.StartsWith("http://", StringComparison.OrdinalIgnoreCase) &&
                !wb.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                string wbNorm = wb.Replace('/', '\\');
                int lastSep = wbNorm.LastIndexOf('\\');
                if (lastSep > 0)
                {
                    string wbDir = wbNorm.Substring(0, lastSep);
                    slashNorm = wbDir + @"\" + slashNorm;
                    isUnc = slashNorm.StartsWith(@"\\", StringComparison.Ordinal);
                    isDriveRooted = slashNorm.Length >= 2 && char.IsLetter(slashNorm[0]) && slashNorm[1] == ':';
                }
            }

            return CollapseWindowsPathLexical(slashNorm, isUnc, isDriveRooted);
        }

        private static string NormalizeHttpUrlKey(string url)
        {
            string decoded = SafeUriUnescape(url).Replace('\\', '/');
            int q = decoded.IndexOf('?');
            if (q >= 0) decoded = decoded.Substring(0, q);
            return decoded;
        }

        private static string SafeUriUnescape(string value)
        {
            try { return Uri.UnescapeDataString(value); }
            catch { return value; }
        }

        private static string CollapseWindowsPathLexical(string path, bool isUnc, bool isDriveRooted)
        {
            string prefix = string.Empty;
            string rest = path;
            if (isUnc)
            {
                prefix = @"\\";
                rest = path.TrimStart('\\');
            }
            else if (isDriveRooted)
            {
                prefix = path.Substring(0, 2) + @"\";
                rest = path.Length > 2 ? path.Substring(2).TrimStart('\\') : string.Empty;
            }
            else if (path.StartsWith(@"\", StringComparison.Ordinal))
            {
                prefix = @"\";
                rest = path.TrimStart('\\');
            }

            int minProtectedSegments = isUnc ? 2 : 0; // preserve \\server\share
            var segs = new List<string>();
            foreach (string raw in rest.Split(new[] { '\\' }, StringSplitOptions.RemoveEmptyEntries))
            {
                if (raw == ".") continue;
                if (raw == "..")
                {
                    if (segs.Count > minProtectedSegments) segs.RemoveAt(segs.Count - 1);
                    else if (string.IsNullOrEmpty(prefix)) segs.Add(raw);
                    continue;
                }
                segs.Add(raw);
            }
            return prefix + string.Join(@"\", segs);
        }

        private static SheetAlignmentData AlignSheet(
            SheetSnapshot bSheet,
            SheetSnapshot rSheet,
            double numericTolerance,
            Dictionary<string, string> skeletonCache)
        {
            var summary = new SheetDiffSummary
            {
                SheetName = bSheet.Name,
                BaselineVisibility = bSheet.Visibility,
                RevisedVisibility = rSheet.Visibility,
                Status = bSheet.Visibility != rSheet.Visibility
                    ? $"VisibilityChanged ({bSheet.Visibility} -> {rSheet.Visibility})"
                    : "Matched"
            };

            // O(N) pre-grouping by row & top-12-per-column (eliminates O(N log N) full-column sorts!)
            var bByRow = GroupCellsByRow(bSheet);
            var rByRow = GroupCellsByRow(rSheet);

            var bRows = bByRow.Keys.OrderBy(x => x).ToList();
            var rRows = rByRow.Keys.OrderBy(x => x).ToList();

            var bTopByCol = BuildTopCellsByCol(bRows, bByRow, 12);
            var rTopByCol = BuildTopCellsByCol(rRows, rByRow, 12);
            var bCols = bTopByCol.Keys.OrderBy(x => x).ToList();
            var rCols = rTopByCol.Keys.OrderBy(x => x).ToList();

            // Axis-decoupled row signatures (no c.Col dependence!) & column signatures (no c.Row dependence!)
            var bRowSigs = bRows.Select(r => BuildAxisDecoupledRowSignature(bByRow[r], numericTolerance, skeletonCache)).ToArray();
            var rRowSigs = rRows.Select(r => BuildAxisDecoupledRowSignature(rByRow[r], numericTolerance, skeletonCache)).ToArray();
            var bColSigs = bCols.Select(c => BuildAxisDecoupledColSignature(bTopByCol[c], numericTolerance, skeletonCache)).ToArray();
            var rColSigs = rCols.Select(c => BuildAxisDecoupledColSignature(rTopByCol[c], numericTolerance, skeletonCache)).ToArray();

            bool rowDirectFallback;
            bool colDirectFallback;
            var rowPairs = AlignSequencesFast(bRows, bRowSigs, rRows, rRowSigs, MaxLcsRows, out int insRows, out int delRows, out rowDirectFallback);
            var colPairs = AlignSequencesFast(bCols, bColSigs, rCols, rColSigs, MaxLcsCols, out int insCols, out int delCols, out colDirectFallback);

            summary.InsertedRows = insRows;
            summary.DeletedRows = delRows;
            summary.InsertedCols = insCols;
            summary.DeletedCols = delCols;
            if (insRows > 0 || delRows > 0) summary.ShiftNotes.Add($"Rows: +{insRows} inserted, -{delRows} deleted");
            if (insCols > 0 || delCols > 0) summary.ShiftNotes.Add($"Cols: +{insCols} inserted, -{delCols} deleted");
            if (rowDirectFallback) summary.ShiftNotes.Add($"Row count exceeded {MaxLcsRows:N0}; fell back to direct row coordinate comparison.");
            if (colDirectFallback) summary.ShiftNotes.Add($"Col count exceeded {MaxLcsCols:N0}; fell back to direct col coordinate comparison.");

            bool hasShift = insRows > 0 || delRows > 0 || insCols > 0 || delCols > 0;
            if (!hasShift)
            {
                foreach (var kv in rowPairs) { if (kv.Key != kv.Value) { hasShift = true; break; } }
            }
            if (!hasShift)
            {
                foreach (var kv in colPairs) { if (kv.Key != kv.Value) { hasShift = true; break; } }
            }

            return new SheetAlignmentData
            {
                Baseline = bSheet,
                Revised = rSheet,
                Summary = summary,
                RowMap = rowPairs,
                ColMap = colPairs,
                HasShift = hasShift,
                BaseByRow = bByRow,
                RevByRow = rByRow
            };
        }

        private static void CompareAlignedSheetCells(
            SheetAlignmentData al,
            double tolerance,
            bool anySheetHasShift,
            IReadOnlyList<string> baseExternalLinks,
            IReadOnlyList<string> revExternalLinks,
            Func<string, int, int?> mapRow,
            Func<string, int, int?> mapCol,
            WorkbookDiffReport report)
        {
            var summary = al.Summary;
            string sheetName = al.Baseline.Name;
            bool collectDetails = report.CellDiffs.Count < MaxReportedCellDiffs;
            var pendingDiffs = collectDetails ? new List<Tuple<int, int, CellDiffItem>>() : null;

            void RecordDiff(int sortRow, int sortCol, Func<CellDiffItem> factory)
            {
                if (collectDetails)
                {
                    pendingDiffs.Add(Tuple.Create(sortRow, sortCol, factory()));
                }
                else
                {
                    report.UncappedCellDiffCount++;
                    report.CellDiffsTruncated = true;
                }
            }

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
                        RecordDiff(bc.Row, bc.Col, () => new CellDiffItem
                        {
                            SheetName = sheetName,
                            BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bc.Row, bc.Col),
                            RevisedAddress = "(deleted row)",
                            Kind = CellDiffKind.Removed,
                            BaselineFormula = bc.Formula,
                            BaselineValue = FormatDiffValue(bc, null)
                        });
                    }
                    continue;
                }

                // Matched row -> check each populated baseline cell
                foreach (var bc in rowCells)
                {
                    if (!al.ColMap.TryGetValue(bc.Col, out int rCol))
                    {
                        summary.RemovedCells++;
                        RecordDiff(bc.Row, bc.Col, () => new CellDiffItem
                        {
                            SheetName = sheetName,
                            BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bc.Row, bc.Col),
                            RevisedAddress = "(deleted col)",
                            Kind = CellDiffKind.Removed,
                            BaselineFormula = bc.Formula,
                            BaselineValue = FormatDiffValue(bc, null)
                        });
                        continue;
                    }

                    al.Revised.TryGetCell(rRow, rCol, out CellSnapshot rc);
                    if (rc == null || rc.IsEmpty)
                    {
                        summary.RemovedCells++;
                        RecordDiff(rRow, rCol, () => new CellDiffItem
                        {
                            SheetName = sheetName,
                            BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bc.Row, bc.Col),
                            RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rRow, rCol),
                            Kind = CellDiffKind.Removed,
                            BaselineFormula = bc.Formula,
                            BaselineValue = FormatDiffValue(bc, null)
                        });
                        continue;
                    }

                    // Both baseline & revised cells exist at aligned coordinates!
                    if (bc.HasFormula || rc.HasFormula)
                    {
                        if (bc.HasFormula != rc.HasFormula)
                        {
                            summary.FormulaChanges++;
                            RecordDiff(rRow, rCol, () => new CellDiffItem
                            {
                                SheetName = sheetName,
                                BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bc.Row, bc.Col),
                                RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rRow, rCol),
                                Kind = CellDiffKind.FormulaChanged,
                                BaselineFormula = bc.HasFormula ? bc.Formula : "(constant)",
                                RevisedFormula = rc.HasFormula ? rc.Formula : "(constant)",
                                BaselineValue = FormatDiffValue(bc, rc),
                                RevisedValue = FormatDiffValue(rc, bc)
                            });
                        }
                        else
                        {
                            bool logicSame = AreFormulasLogicallyEquivalent(
                                sheetName, bc, rc, al.HasShift, anySheetHasShift, baseExternalLinks, revExternalLinks, mapRow, mapCol);
                            if (!logicSame)
                            {
                                summary.FormulaChanges++;
                                RecordDiff(rRow, rCol, () => new CellDiffItem
                                {
                                    SheetName = sheetName,
                                    BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bc.Row, bc.Col),
                                    RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rRow, rCol),
                                    Kind = CellDiffKind.FormulaChanged,
                                    BaselineFormula = bc.Formula,
                                    RevisedFormula = rc.Formula,
                                    BaselineValue = FormatDiffValue(bc, rc),
                                    RevisedValue = FormatDiffValue(rc, bc)
                                });
                            }
                            else if (!ValuesEqual(bc, rc, tolerance))
                            {
                                summary.ValueChanges++;
                                RecordDiff(rRow, rCol, () => new CellDiffItem
                                {
                                    SheetName = sheetName,
                                    BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bc.Row, bc.Col),
                                    RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rRow, rCol),
                                    Kind = CellDiffKind.ValueChanged,
                                    BaselineFormula = bc.Formula,
                                    RevisedFormula = rc.Formula,
                                    BaselineValue = FormatDiffValue(bc, rc),
                                    RevisedValue = FormatDiffValue(rc, bc)
                                });
                            }
                        }
                    }
                    else if (!ValuesEqual(bc, rc, tolerance))
                    {
                        summary.ValueChanges++;
                        RecordDiff(rRow, rCol, () => new CellDiffItem
                        {
                            SheetName = sheetName,
                            BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bc.Row, bc.Col),
                            RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rRow, rCol),
                            Kind = CellDiffKind.ValueChanged,
                            BaselineValue = FormatDiffValue(bc, rc),
                            RevisedValue = FormatDiffValue(rc, bc)
                        });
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
                        RecordDiff(rc.Row, rc.Col, () => new CellDiffItem
                        {
                            SheetName = sheetName,
                            BaselineAddress = "(inserted row)",
                            RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rc.Row, rc.Col),
                            Kind = CellDiffKind.Added,
                            RevisedFormula = rc.Formula,
                            RevisedValue = FormatDiffValue(rc, null)
                        });
                    }
                    continue;
                }

                foreach (var rc in rowCells)
                {
                    if (!revToBaseCol.TryGetValue(rc.Col, out int bCol))
                    {
                        summary.AddedCells++;
                        RecordDiff(rc.Row, rc.Col, () => new CellDiffItem
                        {
                            SheetName = sheetName,
                            BaselineAddress = "(inserted col)",
                            RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rc.Row, rc.Col),
                            Kind = CellDiffKind.Added,
                            RevisedFormula = rc.Formula,
                            RevisedValue = FormatDiffValue(rc, null)
                        });
                        continue;
                    }

                    // If baseline cell was empty at aligned (bRow, bCol), it's a newly added cell
                    if (!al.Baseline.TryGetCell(bRow, bCol, out CellSnapshot bc) || bc.IsEmpty)
                    {
                        summary.AddedCells++;
                        RecordDiff(rc.Row, rc.Col, () => new CellDiffItem
                        {
                            SheetName = sheetName,
                            BaselineAddress = ExcelFormulaReferenceParser.FormatCellAddress(bRow, bCol),
                            RevisedAddress = ExcelFormulaReferenceParser.FormatCellAddress(rc.Row, rc.Col),
                            Kind = CellDiffKind.Added,
                            RevisedFormula = rc.Formula,
                            RevisedValue = FormatDiffValue(rc, null)
                        });
                    }
                }
            }

            if (pendingDiffs != null && pendingDiffs.Count > 0)
            {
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
        }

        private static bool AreFormulasLogicallyEquivalent(
            string sheetName,
            CellSnapshot bc,
            CellSnapshot rc,
            bool thisSheetHasShift,
            bool anySheetHasShift,
            IReadOnlyList<string> baseExternalLinks,
            IReadOnlyList<string> revExternalLinks,
            Func<string, int, int?> mapRow,
            Func<string, int, int?> mapCol)
        {
            bool canUseUnshiftedFastPath = !anySheetHasShift ||
                (!thisSheetHasShift && bc.Formula.IndexOf('!') < 0 && rc.Formula.IndexOf('!') < 0);

            if (canUseUnshiftedFastPath)
            {
                // Fast path 0: Exact ordinal match (zero allocations on 95%+ of unchanged formulas!)
                if (string.Equals(bc.Formula, rc.Formula, StringComparison.Ordinal)) return true;

                // Fast path 1: Normalized literal A1 match (canonicalizes _xlfn/M365 ops, redundant sheet quotes, external [1] vs [Ref.xlsx]!)
                string normBase = ExcelFormulaReferenceParser.NormalizeFormulaForDiff(bc.Formula, baseExternalLinks);
                string normRevNoShift = ExcelFormulaReferenceParser.NormalizeFormulaForDiff(rc.Formula, revExternalLinks);
                return string.Equals(normBase, normRevNoShift, StringComparison.Ordinal);
            }

            // When this sheet shifted OR formula references another sheet that shifted, project references FIRST!
            // Never short-circuit on bc.Formula == rc.Formula, or repointing a shifted formula back to an inserted row (e.g. =B2 staying =B2) would be missed!
            string projected = ExcelFormulaReferenceParser.ProjectFormulaThroughMaps(bc.Formula, sheetName, mapRow, mapCol);
            string normProjected = ExcelFormulaReferenceParser.NormalizeFormulaForDiff(projected, baseExternalLinks);
            string normRev = ExcelFormulaReferenceParser.NormalizeFormulaForDiff(rc.Formula, revExternalLinks);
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
            if (counterpart != null)
            {
                if (cell.ValueKind != counterpart.ValueKind &&
                    string.Equals(disp, counterpart.DisplayValue ?? string.Empty, StringComparison.Ordinal))
                {
                    return $"{disp} ({cell.ValueKind})";
                }
                // Surface sub-G15 floating-point differences when tolerance == 0
                if (cell.ValueKind == CellValueKind.Number &&
                    counterpart.ValueKind == CellValueKind.Number &&
                    cell.NumericValue.HasValue && counterpart.NumericValue.HasValue &&
                    cell.NumericValue.Value != counterpart.NumericValue.Value &&
                    string.Equals(disp, counterpart.DisplayValue ?? string.Empty, StringComparison.Ordinal))
                {
                    return cell.NumericValue.Value.ToString("G17", CultureInfo.InvariantCulture);
                }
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

        /// <summary>
        /// O(N) top-K-per-column collector walking already-sorted rows (avoids duplicating &amp; sorting every column!).
        /// </summary>
        private static Dictionary<int, List<CellSnapshot>> BuildTopCellsByCol(
            List<int> sortedRows,
            Dictionary<int, List<CellSnapshot>> byRow,
            int maxPerCol)
        {
            var map = new Dictionary<int, List<CellSnapshot>>();
            for (int ri = 0; ri < sortedRows.Count; ri++)
            {
                var rowCells = byRow[sortedRows[ri]];
                for (int ci = 0; ci < rowCells.Count; ci++)
                {
                    var c = rowCells[ci];
                    if (!map.TryGetValue(c.Col, out var list))
                    {
                        list = new List<CellSnapshot>(Math.Min(maxPerCol, 12));
                        map[c.Col] = list;
                    }
                    if (list.Count < maxPerCol) list.Add(c);
                }
            }
            return map;
        }

        private static string CapSignatureToken(string value)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            string t = value.Trim();
            return t.Length > MaxSignatureTokenChars ? t.Substring(0, MaxSignatureTokenChars) : t;
        }

        /// <summary>
        /// Axis-decoupled row signature (NO c.Col indices!) so inserting/deleting columns NEVER breaks row alignment!
        /// Caps each token at 128 chars to prevent shared-string memory amplification bombs.
        /// </summary>
        private static string BuildAxisDecoupledRowSignature(
            List<CellSnapshot> cells,
            double tolerance,
            Dictionary<string, string> skeletonCache)
        {
            var sb = new StringBuilder();
            int texts = 0;
            for (int i = 0; i < cells.Count && texts < 5; i++)
            {
                var c = cells[i];
                if (!c.HasFormula && c.ValueKind == CellValueKind.Text && !string.IsNullOrWhiteSpace(c.DisplayValue))
                {
                    if (sb.Length > 0) sb.Append('|');
                    sb.Append("T:").Append(CapSignatureToken(c.DisplayValue));
                    texts++;
                }
            }
            if (texts > 0) return sb.ToString();

            // Formula-only row: use coordinate-independent formula skeleton (memoized!)
            int forms = 0;
            for (int i = 0; i < cells.Count && forms < 4; i++)
            {
                var c = cells[i];
                if (c.HasFormula)
                {
                    if (sb.Length > 0) sb.Append('|');
                    sb.Append("F:").Append(BuildCoordinateIndependentFormulaSkeleton(c.Formula, skeletonCache));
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
        private static string BuildAxisDecoupledColSignature(
            List<CellSnapshot> cells,
            double tolerance,
            Dictionary<string, string> skeletonCache)
        {
            var sb = new StringBuilder();
            int texts = 0;
            for (int i = 0; i < Math.Min(cells.Count, 12) && texts < 4; i++)
            {
                var c = cells[i];
                if (!c.HasFormula && c.ValueKind == CellValueKind.Text && !string.IsNullOrWhiteSpace(c.DisplayValue))
                {
                    if (sb.Length > 0) sb.Append('|');
                    sb.Append("T:").Append(CapSignatureToken(c.DisplayValue));
                    texts++;
                }
            }
            if (texts > 0) return sb.ToString();

            for (int i = 0; i < Math.Min(cells.Count, 6); i++)
            {
                if (sb.Length > 0) sb.Append('|');
                sb.Append(cells[i].HasFormula
                    ? "F:" + BuildCoordinateIndependentFormulaSkeleton(cells[i].Formula, skeletonCache)
                    : "V:" + FormatSignatureValue(cells[i], tolerance));
            }
            return sb.ToString();
        }

        private static string BuildCoordinateIndependentFormulaSkeleton(string formula, Dictionary<string, string> cache)
        {
            if (string.IsNullOrEmpty(formula)) return string.Empty;
            if (cache != null && cache.TryGetValue(formula, out string cached)) return cached;
            var p = ExcelFormulaReferenceParser.Parse(formula);
            var sb = new StringBuilder();
            foreach (var fn in p.Functions) sb.Append(fn.Name).Append('(').Append(fn.ArgumentCount).Append(')');
            foreach (var id in p.Identifiers) sb.Append('#').Append(id.ToUpperInvariant());
            sb.Append(":R").Append(p.References.Count);
            string skel = sb.ToString();
            if (skel.Length > MaxSignatureTokenChars) skel = skel.Substring(0, MaxSignatureTokenChars);
            if (cache != null && cache.Count < 16384) cache[formula] = skel;
            return skel;
        }

        private static string FormatSignatureValue(CellSnapshot c, double tolerance)
        {
            if (c.ValueKind == CellValueKind.Number && c.NumericValue.HasValue)
            {
                double val = c.NumericValue.Value;
                if (tolerance > 0 && tolerance < 1.0)
                {
                    double step = Math.Max(tolerance * 10.0, 1e-9);
                    val = Math.Round(val / step) * step;
                }
                return val.ToString("G10", CultureInfo.InvariantCulture);
            }
            return CapSignatureToken(c.DisplayValue);
        }

        /// <summary>
        /// Aligns two sequences using integer-interned signatures + fast exact Myers <c>O((M+N)D)</c>
        /// (for typical models with &lt;= 512 row/col edits, 100x faster than quadratic LCS!) with linear-space
        /// integer-based Hirschberg fallback and similarity-aware gap pairing.
        /// </summary>
        private static Dictionary<int, int> AlignSequencesFast(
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

            // Intern middle signatures to dense int[] IDs for L1-cache-friendly integer comparison!
            var sigMap = new Dictionary<string, int>(midM + midN, StringComparer.Ordinal);
            var aInt = new int[midM];
            var bInt = new int[midN];
            int nextId = 1;
            for (int i = 0; i < midM; i++)
            {
                string s = baseSigs[prefix + i];
                if (!sigMap.TryGetValue(s, out int id)) { id = nextId++; sigMap[s] = id; }
                aInt[i] = id;
            }
            for (int j = 0; j < midN; j++)
            {
                string s = revSigs[prefix + j];
                if (!sigMap.TryGetValue(s, out int id)) { id = nextId++; sigMap[s] = id; }
                bInt[j] = id;
            }

            // Fast exact Myers O((M+N)D) for edit distance <= MaxMyersD, else linear-space Hirschberg int[] fallback!
            var lcsIdxPairs = TryMyersLcs(aInt, bInt, prefix, Math.Min(MaxMyersD, midM + midN));
            if (lcsIdxPairs == null)
            {
                lcsIdxPairs = new List<Tuple<int, int>>();
                var scratchPrevL = new int[midN + 1];
                var scratchCurrL = new int[midN + 1];
                var scratchPrevR = new int[midN + 1];
                var scratchCurrR = new int[midN + 1];
                HirschbergLcsInt(aInt, 0, midM, bInt, 0, midN, prefix, prefix, scratchPrevL, scratchCurrL, scratchPrevR, scratchCurrR, lcsIdxPairs);
            }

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

        private static List<Tuple<int, int>> TryMyersLcs(int[] a, int[] b, int offset, int maxD)
        {
            int n = a.Length;
            int m = b.Length;
            if (Math.Abs(n - m) > maxD) return null;

            int vOffset = maxD + 1;
            int vLen = 2 * maxD + 3;
            var v = new int[vLen];
            var trace = new List<int[]>(Math.Min(maxD + 1, 64));

            int foundD = -1;
            for (int d = 0; d <= maxD; d++)
            {
                var snap = new int[2 * d + 1];
                for (int k = -d; k <= d; k += 2)
                {
                    int x;
                    if (k == -d || (k != d && v[vOffset + k - 1] < v[vOffset + k + 1]))
                    {
                        x = v[vOffset + k + 1];
                    }
                    else
                    {
                        x = v[vOffset + k - 1] + 1;
                    }
                    int y = x - k;
                    while (x < n && y < m && a[x] == b[y]) { x++; y++; }
                    v[vOffset + k] = x;
                    snap[k + d] = x;
                    if (x >= n && y >= m)
                    {
                        foundD = d;
                        break;
                    }
                }
                trace.Add(snap);
                if (foundD >= 0) break;
            }

            if (foundD < 0) return null;

            // Backtrack matches in reverse, then reverse to strictly ascending order
            var matches = new List<Tuple<int, int>>(Math.Min(n, m));
            int curX = n;
            int curY = m;
            for (int d = foundD; d > 0; d--)
            {
                int k = curX - curY;
                int[] prevSnap = trace[d - 1];
                int prevD = d - 1;
                int prevK;
                if (k == -d || (k != d && prevSnap[(k - 1) + prevD] < prevSnap[(k + 1) + prevD]))
                {
                    prevK = k + 1;
                }
                else
                {
                    prevK = k - 1;
                }
                int prevX = prevSnap[prevK + prevD];
                int prevY = prevX - prevK;

                while (curX > prevX && curY > prevY)
                {
                    curX--;
                    curY--;
                    matches.Add(Tuple.Create(offset + curX, offset + curY));
                }
                curX = prevX;
                curY = prevY;
            }
            while (curX > 0 && curY > 0)
            {
                curX--;
                curY--;
                matches.Add(Tuple.Create(offset + curX, offset + curY));
            }
            matches.Reverse();
            return matches;
        }

        private static void HirschbergLcsInt(
            int[] a, int aStart, int aLen,
            int[] b, int bStart, int bLen,
            int baseOffsetA, int baseOffsetB,
            int[] prevL, int[] currL, int[] prevR, int[] currR,
            List<Tuple<int, int>> output)
        {
            if (aLen <= 0 || bLen <= 0) return;
            if (aLen == 1)
            {
                int target = a[aStart];
                for (int j = 0; j < bLen; j++)
                {
                    if (target == b[bStart + j])
                    {
                        output.Add(Tuple.Create(baseOffsetA + aStart, baseOffsetB + bStart + j));
                        return;
                    }
                }
                return;
            }
            if (bLen == 1)
            {
                int target = b[bStart];
                for (int i = 0; i < aLen; i++)
                {
                    if (a[aStart + i] == target)
                    {
                        output.Add(Tuple.Create(baseOffsetA + aStart + i, baseOffsetB + bStart));
                        return;
                    }
                }
                return;
            }

            int mid = aLen / 2;
            int[] leftScore = ComputeLcsScoreRowInt(a, aStart, mid, b, bStart, bLen, reverse: false, prevL, currL);
            int[] rightScore = ComputeLcsScoreRowInt(a, aStart + mid, aLen - mid, b, bStart, bLen, reverse: true, prevR, currR);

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

            HirschbergLcsInt(a, aStart, mid, b, bStart, bestK, baseOffsetA, baseOffsetB, prevL, currL, prevR, currR, output);
            HirschbergLcsInt(a, aStart + mid, aLen - mid, b, bStart + bestK, bLen - bestK, baseOffsetA, baseOffsetB, prevL, currL, prevR, currR, output);
        }

        private static int[] ComputeLcsScoreRowInt(
            int[] a, int aStart, int aLen,
            int[] b, int bStart, int bLen,
            bool reverse,
            int[] prev, int[] curr)
        {
            Array.Clear(prev, 0, bLen + 1);
            for (int i = 1; i <= aLen; i++)
            {
                int ai = reverse ? a[aStart + aLen - i] : a[aStart + i - 1];
                curr[0] = 0;
                for (int j = 1; j <= bLen; j++)
                {
                    int bj = reverse ? b[bStart + bLen - j] : b[bStart + j - 1];
                    if (ai == bj)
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
