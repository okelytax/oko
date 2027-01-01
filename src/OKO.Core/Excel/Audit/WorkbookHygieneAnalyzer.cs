using System;
using System.Collections.Generic;
using System.Linq;

namespace OKO.Core.Excel.Audit
{
    /// <summary>
    /// Runs a structured pre-share hygiene and workbook-structure checklist over <see cref="WorkbookSnapshot"/>:
    /// Very Hidden / Hidden sheets, hidden rows &amp; columns, comments/notes, external workbook links,
    /// unused &amp; broken defined names (aware of LAMBDA calls and built-in Excel names), bloated UsedRange
    /// (never falsely flagging scan-capped large sheets), merged cells, protection, tables &amp; pivots.
    /// </summary>
    public static class WorkbookHygieneAnalyzer
    {
        public static WorkbookHygieneReport Analyze(
            WorkbookSnapshot snapshot,
            Dictionary<string, ParsedFormulaInfo> parseCache = null)
        {
            var report = new WorkbookHygieneReport
            {
                WorkbookName = snapshot?.WorkbookName ?? string.Empty
            };
            if (snapshot == null) return report;

            // 1. Very Hidden & Hidden Worksheets
            var veryHidden = snapshot.Sheets.Where(s => s.Visibility == SheetVisibilityKind.VeryHidden).ToList();
            var hidden = snapshot.Sheets.Where(s => s.Visibility == SheetVisibilityKind.Hidden).ToList();

            foreach (var s in veryHidden)
            {
                report.Items.Add(new HygieneFinding
                {
                    Category = "Hidden Sheets",
                    Status = HygieneItemStatus.ActionNeeded,
                    Summary = $"Very Hidden worksheet: {s.Name}",
                    Detail = $"'{s.Name}' is xlSheetVeryHidden ({s.Cells.Count:N0} populated cells). Very Hidden sheets cannot be seen via Excel's Unhide dialog and can leak confidential working data when shared.",
                    SheetName = s.Name
                });
            }
            foreach (var s in hidden)
            {
                report.Items.Add(new HygieneFinding
                {
                    Category = "Hidden Sheets",
                    Status = HygieneItemStatus.Review,
                    Summary = $"Hidden worksheet: {s.Name}",
                    Detail = $"'{s.Name}' is hidden ({s.Cells.Count:N0} populated cells). Confirm it is safe to include before sharing externally.",
                    SheetName = s.Name
                });
            }
            if (veryHidden.Count == 0 && hidden.Count == 0)
            {
                report.Items.Add(new HygieneFinding
                {
                    Category = "Hidden Sheets",
                    Status = HygieneItemStatus.Clean,
                    Summary = "No hidden or very-hidden worksheets",
                    Detail = $"All {snapshot.Sheets.Count} worksheet(s) are visible."
                });
            }

            // 2. Hidden Rows & Columns
            var sheetsWithHiddenRc = snapshot.Sheets.Where(s => s.HiddenRowCount > 0 || s.HiddenColCount > 0).ToList();
            if (sheetsWithHiddenRc.Count > 0)
            {
                foreach (var s in sheetsWithHiddenRc)
                {
                    report.Items.Add(new HygieneFinding
                    {
                        Category = "Hidden Rows / Columns",
                        Status = HygieneItemStatus.Review,
                        Summary = $"{s.Name}: {s.HiddenRowCount:N0} hidden row(s), {s.HiddenColCount:N0} hidden col(s)",
                        Detail = "Hidden rows/columns can hold working assumptions or draft notes not immediately visible when printed or reviewed.",
                        SheetName = s.Name
                    });
                }
            }
            else
            {
                report.Items.Add(new HygieneFinding
                {
                    Category = "Hidden Rows / Columns",
                    Status = HygieneItemStatus.Clean,
                    Summary = "No hidden rows or columns detected within UsedRange",
                    Detail = "No hidden rows or columns were found across scanned sheets."
                });
            }

            // 3. Comments & Notes
            int totalComments = snapshot.Sheets.Sum(s => s.CommentCount);
            if (totalComments > 0)
            {
                foreach (var s in snapshot.Sheets.Where(x => x.CommentCount > 0))
                {
                    report.Items.Add(new HygieneFinding
                    {
                        Category = "Comments & Notes",
                        Status = HygieneItemStatus.Review,
                        Summary = $"{s.Name}: {s.CommentCount} comment(s)/note(s)",
                        Detail = "Review internal review threads or legacy notes before external handover.",
                        SheetName = s.Name
                    });
                }
            }
            else
            {
                report.Items.Add(new HygieneFinding
                {
                    Category = "Comments & Notes",
                    Status = HygieneItemStatus.Clean,
                    Summary = "No comments or notes found",
                    Detail = "Zero threaded comments or legacy notes detected."
                });
            }

            // 4 & 5. Single-pass scan for External Links + Defined Name reachability (including LAMBDA calls!)
            var extTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string rawSrc in snapshot.ExternalLinkSources ?? new List<string>())
            {
                string norm = WorkbookRiskAnalyzer.NormalizeExternalFileName(rawSrc);
                if (!string.IsNullOrEmpty(norm)) extTargets.Add(norm);
            }

            var rootUsedNames = new HashSet<DefinedNameSnapshot>();
            foreach (var s in snapshot.Sheets)
            {
                foreach (var c in s.Cells.Values)
                {
                    if (!c.HasFormula) continue;
                    var p = WorkbookRiskAnalyzer.GetOrParseFormula(c.Formula, parseCache);

                    foreach (var r in p.References)
                    {
                        if (r.IsExternal)
                        {
                            string lbl = WorkbookRiskAnalyzer.ResolveExternalBookLabel(snapshot, r.ExternalWorkbook);
                            if (!string.IsNullOrEmpty(lbl)) extTargets.Add(lbl);
                        }
                        else if (!string.IsNullOrEmpty(r.DefinedName))
                        {
                            var qDn = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, string.IsNullOrEmpty(r.SheetName) ? s.Name : r.SheetName, r.DefinedName);
                            if (qDn != null) rootUsedNames.Add(qDn);
                        }
                    }

                    foreach (string id in p.Identifiers)
                    {
                        var dn = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, s.Name, id);
                        if (dn != null) rootUsedNames.Add(dn);
                    }
                    foreach (var fn in p.Functions)
                    {
                        // Custom LAMBDA Defined Names (including OKO's 24 LAMBDA functions!) are invoked as functions!
                        var dn = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, s.Name, fn.Name);
                        if (dn != null) rootUsedNames.Add(dn);
                    }
                }
            }

            // Pre-parse Defined Names once for external links + transitive reachability from sheet formulas
            var parsedNameMap = new Dictionary<DefinedNameSnapshot, ParsedFormulaInfo>();
            foreach (var dn in snapshot.DefinedNames)
            {
                if (dn == null || string.IsNullOrEmpty(dn.RefersTo)) continue;
                var p = WorkbookRiskAnalyzer.GetOrParseFormula(dn.RefersTo, parseCache);
                parsedNameMap[dn] = p;
                foreach (var r in p.References.Where(x => x.IsExternal))
                {
                    string lbl = WorkbookRiskAnalyzer.ResolveExternalBookLabel(snapshot, r.ExternalWorkbook);
                    if (!string.IsNullOrEmpty(lbl)) extTargets.Add(lbl);
                }
            }

            // BFS transitive reachability so Dead1 -> Dead2 does not falsely mark Dead2 as used!
            var reachableNames = new HashSet<DefinedNameSnapshot>(rootUsedNames);
            var queue = new Queue<DefinedNameSnapshot>(rootUsedNames);
            while (queue.Count > 0)
            {
                var cur = queue.Dequeue();
                if (!parsedNameMap.TryGetValue(cur, out var p)) continue;
                string scope = cur.ScopeSheet ?? string.Empty;

                foreach (var r in p.References)
                {
                    if (!string.IsNullOrEmpty(r.DefinedName))
                    {
                        var nxt = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, string.IsNullOrEmpty(r.SheetName) ? scope : r.SheetName, r.DefinedName);
                        if (nxt != null && reachableNames.Add(nxt)) queue.Enqueue(nxt);
                    }
                }
                foreach (string id in p.Identifiers)
                {
                    var nxt = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, scope, id);
                    if (nxt != null && reachableNames.Add(nxt)) queue.Enqueue(nxt);
                }
                foreach (var fn in p.Functions)
                {
                    var nxt = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, scope, fn.Name);
                    if (nxt != null && reachableNames.Add(nxt)) queue.Enqueue(nxt);
                }
            }

            if (extTargets.Count > 0)
            {
                report.Items.Add(new HygieneFinding
                {
                    Category = "External Links",
                    Status = HygieneItemStatus.ActionNeeded,
                    Summary = $"{extTargets.Count} external workbook link(s) detected",
                    Detail = "Targets: " + string.Join("; ", extTargets.OrderBy(x => x, StringComparer.OrdinalIgnoreCase).Take(10))
                });
            }
            else
            {
                report.Items.Add(new HygieneFinding
                {
                    Category = "External Links",
                    Status = HygieneItemStatus.Clean,
                    Summary = "No external workbook links",
                    Detail = "All formulas and defined names stay within this workbook."
                });
            }

            var userNames = snapshot.DefinedNames
                .Where(n => n != null && !string.IsNullOrWhiteSpace(n.Name) && !WorkbookRiskAnalyzer.IsBuiltInExcelName(n.Name))
                .ToList();
            var brokenNames = userNames.Where(n => WorkbookRiskAnalyzer.IsBrokenDefinedNameRefersTo(n.RefersTo)).ToList();
            var brokenSet = new HashSet<DefinedNameSnapshot>(brokenNames);
            var unusedNames = userNames.Where(n => !brokenSet.Contains(n) && !reachableNames.Contains(n)).ToList();

            if (brokenNames.Count > 0)
            {
                report.Items.Add(new HygieneFinding
                {
                    Category = "Defined Names",
                    Status = HygieneItemStatus.ActionNeeded,
                    Summary = $"{brokenNames.Count} broken (#REF!) defined name(s)",
                    Detail = "Names: " + string.Join(", ", brokenNames.Select(FormatNameLabel).Take(15))
                });
            }
            if (unusedNames.Count > 0)
            {
                report.Items.Add(new HygieneFinding
                {
                    Category = "Defined Names",
                    Status = HygieneItemStatus.Review,
                    Summary = $"{unusedNames.Count} unused defined name(s)",
                    Detail = "Unused names can clutter Name Manager or preserve stale references: " + string.Join(", ", unusedNames.Select(FormatNameLabel).Take(15))
                });
            }
            if (brokenNames.Count == 0 && unusedNames.Count == 0)
            {
                report.Items.Add(new HygieneFinding
                {
                    Category = "Defined Names",
                    Status = HygieneItemStatus.Clean,
                    Summary = $"All {userNames.Count} user defined name(s) are valid and referenced",
                    Detail = "No broken or unused defined names detected."
                });
            }

            // 6. Bloated UsedRange (NEVER falsely flag clean large sheets truncated by COM scan caps!)
            var bloatedSheets = snapshot.Sheets
                .Where(s => !s.WasTruncated &&
                            (s.ScannedMaxRow <= 0 || s.UsedRangeRowCount <= s.ScannedMaxRow) &&
                            (s.ScannedMaxCol <= 0 || s.UsedRangeColCount <= s.ScannedMaxCol) &&
                            ((s.UsedRangeRowCount > s.MaxRow + 1000) || (s.UsedRangeColCount > s.MaxCol + 50)))
                .ToList();
            foreach (var s in bloatedSheets)
            {
                report.Items.Add(new HygieneFinding
                {
                    Category = "UsedRange Bloat",
                    Status = HygieneItemStatus.Review,
                    Summary = $"{s.Name}: UsedRange ({s.UsedRangeRowCount:N0}×{s.UsedRangeColCount:N0}) far exceeds populated data ({s.MaxRow:N0}×{s.MaxCol:N0})",
                    Detail = "Empty formatted trailing rows or columns inflate file size and scrollbar range. Delete blank trailing rows/columns and save to reset UsedRange.",
                    SheetName = s.Name
                });
            }

            // 7. Merged Cells & Workbook Inventory
            int totalMerged = snapshot.Sheets.Sum(s => s.MergedAreaCount);
            if (totalMerged > 0)
            {
                foreach (var s in snapshot.Sheets.Where(x => x.MergedAreaCount > 0))
                {
                    string sampleMerge = s.MergedAreas.Count > 0 ? s.MergedAreas[0] : string.Empty;
                    report.Items.Add(new HygieneFinding
                    {
                        Category = "Merged Cells",
                        Status = HygieneItemStatus.Review,
                        Summary = $"{s.Name}: {s.MergedAreaCount} merged range(s)",
                        Detail = "Merged cells can disrupt sorting, copying, and formula selection. Prefer OKO 'Centre Across Selection'.",
                        SheetName = s.Name,
                        RangeAddress = sampleMerge
                    });
                }
            }

            int totalTables = snapshot.Sheets.Sum(s => s.TableCount);
            int totalPivots = snapshot.Sheets.Sum(s => s.PivotTableCount);
            int totalCf = snapshot.Sheets.Sum(s => s.ConditionalFormatCount);
            int protectedSheets = snapshot.Sheets.Count(s => s.IsProtected);
            report.Items.Add(new HygieneFinding
            {
                Category = "Workbook Inventory",
                Status = HygieneItemStatus.Clean,
                Summary = $"{snapshot.Sheets.Count} sheet(s) | {totalTables} Table(s) | {totalPivots} Pivot(s) | {totalCf} CF rule(s) | {protectedSheets} protected",
                Detail = snapshot.HasVbaProject
                    ? "Workbook contains a VBA macro project (.xlsm)."
                    : "Workbook is macro-free (no VBA project)."
            });

            // Order urgent items first (ActionNeeded -> Review -> Clean) while preserving category order within each tier
            report.Items = report.Items
                .OrderBy(i => i.Status == HygieneItemStatus.ActionNeeded ? 0 : (i.Status == HygieneItemStatus.Review ? 1 : 2))
                .ToList();

            foreach (var item in report.Items)
            {
                if (item.Status == HygieneItemStatus.ActionNeeded) report.ActionNeededCount++;
                else if (item.Status == HygieneItemStatus.Review) report.ReviewCount++;
                else report.CleanCount++;
            }

            return report;
        }

        private static string FormatNameLabel(DefinedNameSnapshot dn)
        {
            string baseLbl = string.IsNullOrEmpty(dn.ScopeSheet) ? dn.Name : $"{dn.ScopeSheet}!{dn.Name}";
            return dn.Visible ? baseLbl : baseLbl + " (hidden)";
        }
    }
}
