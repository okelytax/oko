using System;
using System.Collections.Generic;
using System.Linq;

namespace OKO.Core.Excel.Audit
{
    public enum TraceDirection
    {
        Precedents = 0,
        Dependents = 1
    }

    /// <summary>
    /// Multi-level cross-sheet precedent &amp; dependent cell tracer over <see cref="WorkbookSnapshot"/>.
    /// Uses a compact bounding-box range index for Dependents (zero cell-key string explosion and 100% accurate
    /// on wide ranges like <c>A:A</c> / <c>A1:A10000</c>), expands scope-aware Defined Names &amp; custom LAMBDAs,
    /// guards circular cell &amp; Defined Name loops with <c>[Circular]</c> badges, and enforces a strict global node cap.
    /// </summary>
    public static class PrecedentDependentTracer
    {
        private const int MaxDirectRangeChildren = 25;
        private const int MaxDependentsPerLevel = 60;
        private const int MaxTotalTraceNodes = 2000;

        internal struct CellCoord : IEquatable<CellCoord>
        {
            public int SheetIndex;
            public int Row;
            public int Col;

            public bool Equals(CellCoord other)
            {
                return SheetIndex == other.SheetIndex && Row == other.Row && Col == other.Col;
            }

            public override bool Equals(object obj)
            {
                return obj is CellCoord other && Equals(other);
            }

            public override int GetHashCode()
            {
                unchecked
                {
                    int h = SheetIndex;
                    h = (h * 397) ^ Row;
                    h = (h * 397) ^ Col;
                    return h;
                }
            }
        }

        internal struct RangeDependency
        {
            public int StartRow;
            public int StartCol;
            public int EndRow;
            public int EndCol;
            public int DepSheetIndex;
            public int DepRow;
            public int DepCol;
        }

        public sealed class ReverseDependencyIndex
        {
            internal Dictionary<string, int> SheetIndexByName;
            internal Dictionary<long, List<CellCoord>>[] PointDependentsBySheet;
            internal Dictionary<int, List<RangeDependency>>[] SingleRowRangesBySheet;
            internal Dictionary<int, List<RangeDependency>>[] SingleColRangesBySheet;
            internal List<RangeDependency>[] MultiAreaRangesBySheet;
        }

        public static TraceTreeNode Trace(
            WorkbookSnapshot snapshot,
            string sheetName,
            int row,
            int col,
            TraceDirection direction,
            int maxDepth = 5,
            ReverseDependencyIndex prebuiltReverseIndex = null)
        {
            if (snapshot == null || string.IsNullOrWhiteSpace(sheetName) || row < 1 || col < 1)
            {
                return null;
            }
            maxDepth = Math.Max(1, Math.Min(10, maxDepth));

            var sheet = snapshot.FindSheet(sheetName);
            string resolvedSheetName = sheet?.Name ?? sheetName;
            string addr = ExcelFormulaReferenceParser.FormatCellAddress(row, col);
            CellSnapshot startCell = null;
            sheet?.TryGetCell(row, col, out startCell);

            var root = new TraceTreeNode
            {
                SheetName = resolvedSheetName,
                Address = addr,
                DisplayLabel = FormatNodeLabel(resolvedSheetName, addr, startCell),
                Formula = startCell?.Formula ?? string.Empty,
                ValueDisplay = startCell?.DisplayValue ?? string.Empty,
                Depth = 0
            };

            var ancestry = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                WorkbookRiskAnalyzer.BuildCellKey(root.SheetName, row, col)
            };
            int totalNodes = 1;

            if (direction == TraceDirection.Precedents)
            {
                ExpandPrecedents(snapshot, root, row, col, ancestry, maxDepth, ref totalNodes);
            }
            else
            {
                var reverseIndex = prebuiltReverseIndex ?? BuildReverseDependencyIndex(snapshot);
                ExpandDependents(snapshot, root, row, col, reverseIndex, ancestry, maxDepth, ref totalNodes);
            }

            return root;
        }

        private static bool TryReserveNode(TraceTreeNode parent, ref int totalNodes)
        {
            if (totalNodes < MaxTotalTraceNodes)
            {
                totalNodes++;
                return true;
            }
            if (!parent.Children.Any(c => c.IsRangeSummary && c.DisplayLabel.StartsWith("[Trace capped", StringComparison.Ordinal)))
            {
                parent.Children.Add(new TraceTreeNode
                {
                    SheetName = parent.SheetName,
                    Address = parent.Address,
                    DisplayLabel = $"[Trace capped at {MaxTotalTraceNodes:N0} nodes to keep Excel responsive]",
                    IsRangeSummary = true,
                    Depth = parent.Depth + 1
                });
            }
            return false;
        }

        private static void ExpandPrecedents(
            WorkbookSnapshot snapshot,
            TraceTreeNode node,
            int row,
            int col,
            HashSet<string> ancestry,
            int maxDepth,
            ref int totalNodes)
        {
            if (node.Depth >= maxDepth || string.IsNullOrWhiteSpace(node.Formula) || !node.Formula.StartsWith("=", StringComparison.Ordinal))
            {
                return;
            }

            ParsedFormulaInfo parsed = ExcelFormulaReferenceParser.Parse(node.Formula);
            var addedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var r in parsed.References)
            {
                if (totalNodes >= MaxTotalTraceNodes) { TryReserveNode(node, ref totalNodes); return; }

                if (r.IsExternal)
                {
                    if (!addedKeys.Add("EXT:" + r.RawText)) continue;
                    if (!TryReserveNode(node, ref totalNodes)) return;
                    node.Children.Add(new TraceTreeNode
                    {
                        SheetName = r.SheetName,
                        Address = r.RawText,
                        DisplayLabel = $"[External] {r.RawText}",
                        IsExternal = true,
                        Depth = node.Depth + 1
                    });
                    continue;
                }

                // Sheet-qualified Defined Name (Sheet1!LocalName)
                if (!string.IsNullOrEmpty(r.DefinedName))
                {
                    string qualSheet = string.IsNullOrEmpty(r.SheetName) ? node.SheetName : r.SheetName;
                    var qDn = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, qualSheet, r.DefinedName);
                    if (qDn != null)
                    {
                        AddDefinedNamePrecedent(snapshot, node, qDn, qualSheet, addedKeys, ancestry, maxDepth, ref totalNodes);
                    }
                    continue;
                }

                if (r.StartRow <= 0 || r.StartCol <= 0) continue;

                var targetSheets = WorkbookRiskAnalyzer.ResolveReferenceSheets(snapshot, node.SheetName, r.SheetName, r.EndSheetName);
                foreach (var ts in targetSheets)
                {
                    if (totalNodes >= MaxTotalTraceNodes) { TryReserveNode(node, ref totalNodes); return; }
                    long area = (long)(r.EndRow - r.StartRow + 1) * (r.EndCol - r.StartCol + 1);
                    if (area == 1)
                    {
                        AddPrecedentCellChild(snapshot, node, ts, r.StartRow, r.StartCol, addedKeys, ancestry, maxDepth, ref totalNodes);
                    }
                    else
                    {
                        var populated = new List<CellSnapshot>();
                        if (area <= 2000)
                        {
                            for (int rr = r.StartRow; rr <= r.EndRow && populated.Count <= MaxDirectRangeChildren; rr++)
                            {
                                for (int cc = r.StartCol; cc <= r.EndCol && populated.Count <= MaxDirectRangeChildren; cc++)
                                {
                                    if (ts.TryGetCell(rr, cc, out CellSnapshot c)) populated.Add(c);
                                }
                            }
                        }
                        else
                        {
                            foreach (var c in ts.Cells.Values)
                            {
                                if (c.Row >= r.StartRow && c.Row <= r.EndRow && c.Col >= r.StartCol && c.Col <= r.EndCol)
                                {
                                    populated.Add(c);
                                    if (populated.Count > MaxDirectRangeChildren) break;
                                }
                            }
                        }

                        if (populated.Count > 0 && populated.Count <= MaxDirectRangeChildren && area <= 40)
                        {
                            foreach (var c in populated.OrderBy(x => x.Row).ThenBy(x => x.Col))
                            {
                                AddPrecedentCellChild(snapshot, node, ts, c.Row, c.Col, addedKeys, ancestry, maxDepth, ref totalNodes);
                            }
                        }
                        else
                        {
                            string rangeAddr = r.IsWholeColumn
                                ? $"{ExcelFormulaReferenceParser.ColumnIndexToLetters(r.StartCol)}:{ExcelFormulaReferenceParser.ColumnIndexToLetters(r.EndCol)}"
                                : r.IsWholeRow
                                    ? $"{r.StartRow}:{r.EndRow}"
                                    : ExcelFormulaReferenceParser.FormatRangeAddress(r.StartRow, r.StartCol, r.EndRow, r.EndCol);
                            string sumKey = $"RNG:{ts.Name}!{rangeAddr}";
                            if (!addedKeys.Add(sumKey)) continue;
                            if (!TryReserveNode(node, ref totalNodes)) return;

                            var summaryNode = new TraceTreeNode
                            {
                                SheetName = ts.Name,
                                Address = rangeAddr,
                                DisplayLabel = $"{FormatSheetPrefix(ts.Name)}!{rangeAddr}  [Range: {(populated.Count > MaxDirectRangeChildren ? MaxDirectRangeChildren + "+" : populated.Count.ToString())} populated cell(s)]",
                                IsRangeSummary = true,
                                Depth = node.Depth + 1
                            };

                            foreach (var fc in populated.Where(x => x.HasFormula).OrderBy(x => x.Row).ThenBy(x => x.Col).Take(12))
                            {
                                AddPrecedentCellChild(snapshot, summaryNode, ts, fc.Row, fc.Col,
                                    new HashSet<string>(StringComparer.OrdinalIgnoreCase), ancestry, maxDepth, ref totalNodes);
                            }
                            node.Children.Add(summaryNode);
                        }
                    }
                }
            }

            // Expand BOTH ordinary Defined Names AND custom LAMBDA Defined Names (scope-aware + cycle-guarded!)
            foreach (string ident in parsed.Identifiers.Concat(parsed.Functions.Select(f => f.Name)))
            {
                if (totalNodes >= MaxTotalTraceNodes) { TryReserveNode(node, ref totalNodes); return; }
                var dn = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, node.SheetName, ident);
                if (dn != null)
                {
                    AddDefinedNamePrecedent(snapshot, node, dn, node.SheetName, addedKeys, ancestry, maxDepth, ref totalNodes);
                }
            }
        }

        private static void AddDefinedNamePrecedent(
            WorkbookSnapshot snapshot,
            TraceTreeNode parent,
            DefinedNameSnapshot dn,
            string fallbackSheet,
            HashSet<string> addedKeys,
            HashSet<string> ancestry,
            int maxDepth,
            ref int totalNodes)
        {
            string scopeSheet = string.IsNullOrEmpty(dn.ScopeSheet) ? fallbackSheet : dn.ScopeSheet;
            string dnKey = $"NAME:{dn.ScopeSheet}!{dn.Name}";
            if (!addedKeys.Add(dnKey)) return;
            if (!TryReserveNode(parent, ref totalNodes)) return;

            bool isCirc = ancestry.Contains(dnKey);
            var nameNode = new TraceTreeNode
            {
                SheetName = scopeSheet,
                Address = dn.Name,
                DisplayLabel = isCirc
                    ? $"[Name] {dn.Name} = {dn.RefersTo}  [Circular]"
                    : $"[Name] {dn.Name} = {dn.RefersTo}",
                Formula = dn.RefersTo,
                IsDefinedName = true,
                IsCircular = isCirc,
                Depth = parent.Depth + 1
            };
            parent.Children.Add(nameNode);

            if (!isCirc && nameNode.Depth < maxDepth)
            {
                ancestry.Add(dnKey);
                ExpandPrecedents(snapshot, nameNode, 0, 0, ancestry, maxDepth, ref totalNodes);
                ancestry.Remove(dnKey);
            }
        }

        private static void AddPrecedentCellChild(
            WorkbookSnapshot snapshot,
            TraceTreeNode parent,
            SheetSnapshot targetSheet,
            int row,
            int col,
            HashSet<string> addedKeys,
            HashSet<string> ancestry,
            int maxDepth,
            ref int totalNodes)
        {
            string key = WorkbookRiskAnalyzer.BuildCellKey(targetSheet.Name, row, col);
            if (!addedKeys.Add(key)) return;
            if (!TryReserveNode(parent, ref totalNodes)) return;

            targetSheet.TryGetCell(row, col, out CellSnapshot cell);
            string addr = ExcelFormulaReferenceParser.FormatCellAddress(row, col);
            bool isCircular = ancestry.Contains(key);

            var child = new TraceTreeNode
            {
                SheetName = targetSheet.Name,
                Address = addr,
                DisplayLabel = FormatNodeLabel(targetSheet.Name, addr, cell) + (isCircular ? "  [Circular]" : string.Empty),
                Formula = cell?.Formula ?? string.Empty,
                ValueDisplay = cell?.DisplayValue ?? string.Empty,
                IsCircular = isCircular,
                Depth = parent.Depth + 1
            };
            parent.Children.Add(child);

            if (!isCircular && cell != null && cell.HasFormula && child.Depth < maxDepth)
            {
                ancestry.Add(key);
                ExpandPrecedents(snapshot, child, row, col, ancestry, maxDepth, ref totalNodes);
                ancestry.Remove(key);
            }
        }

        public static ReverseDependencyIndex BuildReverseDependencyIndex(
            WorkbookSnapshot snapshot,
            Dictionary<string, ParsedFormulaInfo> parseCache = null)
        {
            int sheetCount = snapshot.Sheets.Count;
            var index = new ReverseDependencyIndex
            {
                SheetIndexByName = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase),
                PointDependentsBySheet = new Dictionary<long, List<CellCoord>>[sheetCount],
                SingleRowRangesBySheet = new Dictionary<int, List<RangeDependency>>[sheetCount],
                SingleColRangesBySheet = new Dictionary<int, List<RangeDependency>>[sheetCount],
                MultiAreaRangesBySheet = new List<RangeDependency>[sheetCount]
            };

            for (int si = 0; si < sheetCount; si++)
            {
                if (!index.SheetIndexByName.ContainsKey(snapshot.Sheets[si].Name))
                {
                    index.SheetIndexByName[snapshot.Sheets[si].Name] = si;
                }
                index.PointDependentsBySheet[si] = new Dictionary<long, List<CellCoord>>();
                index.SingleRowRangesBySheet[si] = new Dictionary<int, List<RangeDependency>>();
                index.SingleColRangesBySheet[si] = new Dictionary<int, List<RangeDependency>>();
                index.MultiAreaRangesBySheet[si] = new List<RangeDependency>();
            }

            var parsedNames = new Dictionary<DefinedNameSnapshot, ParsedFormulaInfo>();
            foreach (var dn in snapshot.DefinedNames)
            {
                if (dn != null && !string.IsNullOrWhiteSpace(dn.RefersTo) && dn.RefersTo.StartsWith("=", StringComparison.Ordinal))
                {
                    parsedNames[dn] = WorkbookRiskAnalyzer.GetOrParseFormula(dn.RefersTo, parseCache);
                }
            }

            var visitedDn = new HashSet<DefinedNameSnapshot>();
            for (int depSi = 0; depSi < sheetCount; depSi++)
            {
                var sheet = snapshot.Sheets[depSi];
                foreach (var cell in sheet.Cells.Values)
                {
                    if (!cell.HasFormula) continue;
                    visitedDn.Clear();
                    var parsed = WorkbookRiskAnalyzer.GetOrParseFormula(cell.Formula, parseCache);
                    IndexFormulaDependencies(snapshot, sheet.Name, depSi, cell.Row, cell.Col, parsed, parsedNames, index, visitedDn, depth: 0);
                }
            }
            return index;
        }

        private static void IndexFormulaDependencies(
            WorkbookSnapshot snapshot,
            string contextSheet,
            int depSi,
            int depRow,
            int depCol,
            ParsedFormulaInfo parsed,
            Dictionary<DefinedNameSnapshot, ParsedFormulaInfo> parsedNames,
            ReverseDependencyIndex index,
            HashSet<DefinedNameSnapshot> visitedDn,
            int depth)
        {
            if (parsed == null || depth > 5) return;

            foreach (var r in parsed.References)
            {
                if (r.IsExternal) continue;
                if (!string.IsNullOrEmpty(r.DefinedName))
                {
                    var qDn = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, string.IsNullOrEmpty(r.SheetName) ? contextSheet : r.SheetName, r.DefinedName);
                    if (qDn != null && visitedDn.Add(qDn) && parsedNames.TryGetValue(qDn, out var qParsed))
                    {
                        string dnSheet = string.IsNullOrEmpty(qDn.ScopeSheet) ? (string.IsNullOrEmpty(r.SheetName) ? contextSheet : r.SheetName) : qDn.ScopeSheet;
                        IndexFormulaDependencies(snapshot, dnSheet, depSi, depRow, depCol, qParsed, parsedNames, index, visitedDn, depth + 1);
                    }
                    continue;
                }
                if (r.StartRow <= 0 || r.StartCol <= 0) continue;

                var targetSheets = WorkbookRiskAnalyzer.ResolveReferenceSheets(snapshot, contextSheet, r.SheetName, r.EndSheetName);
                foreach (var ts in targetSheets)
                {
                    if (!index.SheetIndexByName.TryGetValue(ts.Name, out int tsi)) continue;
                    if (r.StartRow == r.EndRow && r.StartCol == r.EndCol)
                    {
                        long ck = SheetSnapshot.CellKey(r.StartRow, r.StartCol);
                        var ptMap = index.PointDependentsBySheet[tsi];
                        if (!ptMap.TryGetValue(ck, out var list))
                        {
                            list = new List<CellCoord>();
                            ptMap[ck] = list;
                        }
                        list.Add(new CellCoord { SheetIndex = depSi, Row = depRow, Col = depCol });
                    }
                    else
                    {
                        var rg = new RangeDependency
                        {
                            StartRow = r.StartRow,
                            StartCol = r.StartCol,
                            EndRow = r.EndRow,
                            EndCol = r.EndCol,
                            DepSheetIndex = depSi,
                            DepRow = depRow,
                            DepCol = depCol
                        };
                        if (r.StartRow == r.EndRow)
                        {
                            var rowMap = index.SingleRowRangesBySheet[tsi];
                            if (!rowMap.TryGetValue(r.StartRow, out var list))
                            {
                                list = new List<RangeDependency>();
                                rowMap[r.StartRow] = list;
                            }
                            list.Add(rg);
                        }
                        else if (r.StartCol == r.EndCol)
                        {
                            var colMap = index.SingleColRangesBySheet[tsi];
                            if (!colMap.TryGetValue(r.StartCol, out var list))
                            {
                                list = new List<RangeDependency>();
                                colMap[r.StartCol] = list;
                            }
                            list.Add(rg);
                        }
                        else
                        {
                            // Store 1 compact 28-byte bounding-box struct per 2D range
                            index.MultiAreaRangesBySheet[tsi].Add(rg);
                        }
                    }
                }
            }

            foreach (string ident in parsed.Identifiers.Concat(parsed.Functions.Select(f => f.Name)))
            {
                var dn = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, contextSheet, ident);
                if (dn != null && visitedDn.Add(dn) && parsedNames.TryGetValue(dn, out var dnParsed))
                {
                    string dnSheet = string.IsNullOrEmpty(dn.ScopeSheet) ? contextSheet : dn.ScopeSheet;
                    IndexFormulaDependencies(snapshot, dnSheet, depSi, depRow, depCol, dnParsed, parsedNames, index, visitedDn, depth + 1);
                }
            }
        }

        private static void ExpandDependents(
            WorkbookSnapshot snapshot,
            TraceTreeNode node,
            int row,
            int col,
            ReverseDependencyIndex index,
            HashSet<string> ancestry,
            int maxDepth,
            ref int totalNodes)
        {
            if (node.Depth >= maxDepth) return;
            if (!index.SheetIndexByName.TryGetValue(node.SheetName, out int tsi)) return;

            var matched = new List<CellCoord>();
            var seen = new HashSet<CellCoord>();

            if (index.PointDependentsBySheet[tsi].TryGetValue(SheetSnapshot.CellKey(row, col), out var pts))
            {
                for (int i = 0; i < pts.Count; i++)
                {
                    if (seen.Add(pts[i])) matched.Add(pts[i]);
                }
            }

            if (index.SingleRowRangesBySheet[tsi].TryGetValue(row, out var rowRanges))
            {
                for (int i = 0; i < rowRanges.Count; i++)
                {
                    var rg = rowRanges[i];
                    if (col >= rg.StartCol && col <= rg.EndCol)
                    {
                        var coord = new CellCoord { SheetIndex = rg.DepSheetIndex, Row = rg.DepRow, Col = rg.DepCol };
                        if (seen.Add(coord)) matched.Add(coord);
                    }
                }
            }

            if (index.SingleColRangesBySheet[tsi].TryGetValue(col, out var colRanges))
            {
                for (int i = 0; i < colRanges.Count; i++)
                {
                    var rg = colRanges[i];
                    if (row >= rg.StartRow && row <= rg.EndRow)
                    {
                        var coord = new CellCoord { SheetIndex = rg.DepSheetIndex, Row = rg.DepRow, Col = rg.DepCol };
                        if (seen.Add(coord)) matched.Add(coord);
                    }
                }
            }

            var ranges = index.MultiAreaRangesBySheet[tsi];
            for (int i = 0; i < ranges.Count; i++)
            {
                var rg = ranges[i];
                if (row >= rg.StartRow && row <= rg.EndRow && col >= rg.StartCol && col <= rg.EndCol)
                {
                    var coord = new CellCoord { SheetIndex = rg.DepSheetIndex, Row = rg.DepRow, Col = rg.DepCol };
                    if (seen.Add(coord)) matched.Add(coord);
                }
            }

            if (matched.Count == 0) return;

            int shown = 0;
            foreach (var dep in matched
                .OrderBy(d => snapshot.Sheets[d.SheetIndex].Name, StringComparer.OrdinalIgnoreCase)
                .ThenBy(d => d.Row)
                .ThenBy(d => d.Col))
            {
                if (shown >= MaxDependentsPerLevel)
                {
                    if (TryReserveNode(node, ref totalNodes))
                    {
                        node.Children.Add(new TraceTreeNode
                        {
                            SheetName = node.SheetName,
                            Address = node.Address,
                            DisplayLabel = $"... +{matched.Count - shown} more dependent cell(s)",
                            IsRangeSummary = true,
                            Depth = node.Depth + 1
                        });
                    }
                    break;
                }

                if (!TryReserveNode(node, ref totalNodes)) return;

                var depSheet = snapshot.Sheets[dep.SheetIndex];
                string depKey = WorkbookRiskAnalyzer.BuildCellKey(depSheet.Name, dep.Row, dep.Col);
                bool isCircular = ancestry.Contains(depKey);
                depSheet.TryGetCell(dep.Row, dep.Col, out CellSnapshot depCell);
                string depAddr = ExcelFormulaReferenceParser.FormatCellAddress(dep.Row, dep.Col);

                var child = new TraceTreeNode
                {
                    SheetName = depSheet.Name,
                    Address = depAddr,
                    DisplayLabel = FormatNodeLabel(depSheet.Name, depAddr, depCell) + (isCircular ? "  [Circular]" : string.Empty),
                    Formula = depCell?.Formula ?? string.Empty,
                    ValueDisplay = depCell?.DisplayValue ?? string.Empty,
                    IsCircular = isCircular,
                    Depth = node.Depth + 1
                };
                node.Children.Add(child);
                shown++;

                if (!isCircular && child.Depth < maxDepth)
                {
                    ancestry.Add(depKey);
                    ExpandDependents(snapshot, child, dep.Row, dep.Col, index, ancestry, maxDepth, ref totalNodes);
                    ancestry.Remove(depKey);
                }
            }
        }

        private static string FormatSheetPrefix(string sheet)
        {
            return ExcelFormulaReferenceParser.FormatSheetPrefix(sheet);
        }

        private static string FormatNodeLabel(string sheet, string addr, CellSnapshot cell)
        {
            string loc = $"{FormatSheetPrefix(sheet)}!{addr}";
            if (cell == null) return $"{loc}  (empty)";
            if (cell.HasFormula)
            {
                string f = cell.Formula.Length > 70 ? cell.Formula.Substring(0, 67) + "..." : cell.Formula;
                string v = string.IsNullOrEmpty(cell.DisplayValue) ? string.Empty : $"  => {cell.DisplayValue}";
                return $"{loc}  {f}{v}";
            }
            return $"{loc}  = {cell.DisplayValue}";
        }
    }
}
