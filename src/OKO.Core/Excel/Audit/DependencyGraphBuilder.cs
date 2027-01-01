using System;
using System.Collections.Generic;
using System.Linq;

namespace OKO.Core.Excel.Audit
{
    /// <summary>
    /// Builds the workbook-level directed sheet &amp; external-link dependency graph,
    /// classifies sheets into Input / Calculation / Output / Isolated roles, detects full sheet-level
    /// cycles via Tarjan's SCC, and computes deterministic layered layout coordinates.
    /// </summary>
    public static class DependencyGraphBuilder
    {
        private const int MaxSamplesPerEdge = 60;

        public static WorkbookDependencyGraph Build(
            WorkbookSnapshot snapshot,
            WorkbookAuditReport riskReport = null,
            Dictionary<string, ParsedFormulaInfo> parseCache = null)
        {
            var graph = new WorkbookDependencyGraph
            {
                WorkbookName = snapshot?.WorkbookName ?? string.Empty
            };
            if (snapshot == null) return graph;

            var riskCountsBySheet = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            if (riskReport != null)
            {
                foreach (var sq in riskReport.SheetSummaries)
                {
                    riskCountsBySheet[sq.SheetName] = sq.HighRiskCount;
                }
            }

            // Pre-parse every Defined Name once keyed by object reference (preserves sheet-scoped names!)
            var parsedNames = new Dictionary<DefinedNameSnapshot, ParsedFormulaInfo>();
            foreach (var dn in snapshot.DefinedNames)
            {
                if (dn == null || string.IsNullOrWhiteSpace(dn.Name) || string.IsNullOrWhiteSpace(dn.RefersTo)) continue;
                parsedNames[dn] = WorkbookRiskAnalyzer.GetOrParseFormula(dn.RefersTo, parseCache);
            }

            var nodeMap = new Dictionary<string, DependencyGraphNode>(StringComparer.OrdinalIgnoreCase);
            foreach (var sheet in snapshot.Sheets)
            {
                string id = "sheet:" + sheet.Name;
                if (nodeMap.ContainsKey(id)) continue; // guard duplicate malformed sheet names
                int formulaCount = sheet.Cells.Values.Count(c => c.HasFormula);
                riskCountsBySheet.TryGetValue(sheet.Name, out int hrCount);
                var node = new DependencyGraphNode
                {
                    Id = id,
                    Label = sheet.Name,
                    Visibility = sheet.Visibility,
                    FormulaCount = formulaCount,
                    NonEmptyCount = sheet.Cells.Count,
                    HighRiskCount = hrCount
                };
                nodeMap[node.Id] = node;
                graph.Nodes.Add(node);
            }

            var edgeMap = new Dictionary<string, DependencyGraphEdge>(StringComparer.OrdinalIgnoreCase);

            void RecordEdge(string sourceId, string sourceLabel, string targetId, string targetSheet, int row, int col, string srcRef, string formula)
            {
                if (string.Equals(sourceId, targetId, StringComparison.OrdinalIgnoreCase)) return;
                string edgeKey = sourceId + "->" + targetId;
                if (!edgeMap.TryGetValue(edgeKey, out DependencyGraphEdge edge))
                {
                    edge = new DependencyGraphEdge { SourceId = sourceId, TargetId = targetId };
                    edgeMap[edgeKey] = edge;
                    graph.Edges.Add(edge);
                }
                edge.ReferenceCount++;
                if (edge.Samples.Count < MaxSamplesPerEdge)
                {
                    edge.Samples.Add(new DependencyLinkSample
                    {
                        SourceSheet = sourceLabel,
                        SourceReference = srcRef,
                        TargetSheet = targetSheet,
                        TargetAddress = ExcelFormulaReferenceParser.FormatCellAddress(row, col),
                        Formula = formula
                    });
                }
            }

            string EnsureExternalNode(string rawExtBook, out string displayLabel)
            {
                string resolvedName = WorkbookRiskAnalyzer.ResolveExternalBookLabel(snapshot, rawExtBook);
                displayLabel = "[" + resolvedName + "]";
                string id = "ext:" + resolvedName;
                if (!nodeMap.TryGetValue(id, out _))
                {
                    var extNode = new DependencyGraphNode
                    {
                        Id = id,
                        Label = displayLabel,
                        Role = SheetDependencyRole.External,
                        Visibility = SheetVisibilityKind.Visible
                    };
                    nodeMap[id] = extNode;
                    graph.Nodes.Add(extNode);
                }
                return id;
            }

            void ResolveNameTargetsTransitive(
                DefinedNameSnapshot dn,
                string contextSheet,
                HashSet<DefinedNameSnapshot> visited,
                HashSet<string> targetSheetsOut,
                HashSet<string> targetExternalsOut,
                int depth)
            {
                if (dn == null || depth > 6 || !visited.Add(dn)) return;
                if (!parsedNames.TryGetValue(dn, out var p)) return;
                string dnSheet = string.IsNullOrEmpty(dn.ScopeSheet) ? contextSheet : dn.ScopeSheet;

                foreach (var r in p.References)
                {
                    if (r.IsExternal)
                    {
                        targetExternalsOut.Add(r.ExternalWorkbook);
                    }
                    else if (!string.IsNullOrEmpty(r.DefinedName))
                    {
                        var nextDn = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, string.IsNullOrEmpty(r.SheetName) ? dnSheet : r.SheetName, r.DefinedName);
                        ResolveNameTargetsTransitive(nextDn, dnSheet, visited, targetSheetsOut, targetExternalsOut, depth + 1);
                    }
                    else if (!string.IsNullOrEmpty(r.SheetName))
                    {
                        foreach (var resolved in WorkbookRiskAnalyzer.ResolveReferenceSheets(snapshot, dnSheet, r.SheetName, r.EndSheetName))
                        {
                            targetSheetsOut.Add(resolved.Name);
                        }
                    }
                }
                foreach (string id in p.Identifiers)
                {
                    var nextDn = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, dnSheet, id);
                    ResolveNameTargetsTransitive(nextDn, dnSheet, visited, targetSheetsOut, targetExternalsOut, depth + 1);
                }
                foreach (var fn in p.Functions)
                {
                    var nextDn = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, dnSheet, fn.Name);
                    ResolveNameTargetsTransitive(nextDn, dnSheet, visited, targetSheetsOut, targetExternalsOut, depth + 1);
                }
            }

            var visitedDn = new HashSet<DefinedNameSnapshot>();
            var resolvedSheetsBuf = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var resolvedExtBuf = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var sheet in snapshot.Sheets)
            {
                string targetId = "sheet:" + sheet.Name;
                foreach (var cell in sheet.Cells.Values)
                {
                    if (!cell.HasFormula) continue;
                    ParsedFormulaInfo parsed = WorkbookRiskAnalyzer.GetOrParseFormula(cell.Formula, parseCache);

                    foreach (var r in parsed.References)
                    {
                        if (r.IsExternal)
                        {
                            string extId = EnsureExternalNode(r.ExternalWorkbook, out string extLabel);
                            RecordEdge(extId, extLabel, targetId, sheet.Name, cell.Row, cell.Col, r.RawText, cell.Formula);
                        }
                        else if (!string.IsNullOrEmpty(r.DefinedName))
                        {
                            var qDn = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, string.IsNullOrEmpty(r.SheetName) ? sheet.Name : r.SheetName, r.DefinedName);
                            if (qDn != null)
                            {
                                visitedDn.Clear(); resolvedSheetsBuf.Clear(); resolvedExtBuf.Clear();
                                ResolveNameTargetsTransitive(qDn, sheet.Name, visitedDn, resolvedSheetsBuf, resolvedExtBuf, 0);
                                foreach (string srcName in resolvedSheetsBuf)
                                    RecordEdge("sheet:" + srcName, srcName, targetId, sheet.Name, cell.Row, cell.Col, r.RawText, cell.Formula);
                                foreach (string extBook in resolvedExtBuf)
                                {
                                    string extId = EnsureExternalNode(extBook, out string extLabel);
                                    RecordEdge(extId, extLabel, targetId, sheet.Name, cell.Row, cell.Col, r.RawText, cell.Formula);
                                }
                            }
                            else if (!string.IsNullOrEmpty(r.SheetName))
                            {
                                foreach (var src in WorkbookRiskAnalyzer.ResolveReferenceSheets(snapshot, sheet.Name, r.SheetName, r.EndSheetName))
                                    RecordEdge("sheet:" + src.Name, src.Name, targetId, sheet.Name, cell.Row, cell.Col, r.RawText, cell.Formula);
                            }
                        }
                        else if (!string.IsNullOrEmpty(r.SheetName))
                        {
                            foreach (var src in WorkbookRiskAnalyzer.ResolveReferenceSheets(snapshot, sheet.Name, r.SheetName, r.EndSheetName))
                            {
                                RecordEdge("sheet:" + src.Name, src.Name, targetId, sheet.Name, cell.Row, cell.Col, r.RawText, cell.Formula);
                            }
                        }
                    }

                    // Resolve both ordinary Defined Names and custom LAMBDA Defined Names (scope-aware + transitive!)
                    IEnumerable<string> nameCandidates = parsed.Identifiers.Concat(parsed.Functions.Select(f => f.Name));
                    foreach (string ident in nameCandidates)
                    {
                        var dn = WorkbookRiskAnalyzer.ResolveDefinedName(snapshot, sheet.Name, ident);
                        if (dn == null) continue;
                        visitedDn.Clear(); resolvedSheetsBuf.Clear(); resolvedExtBuf.Clear();
                        ResolveNameTargetsTransitive(dn, sheet.Name, visitedDn, resolvedSheetsBuf, resolvedExtBuf, 0);

                        foreach (string srcName in resolvedSheetsBuf)
                        {
                            RecordEdge("sheet:" + srcName, srcName, targetId, sheet.Name, cell.Row, cell.Col, ident, cell.Formula);
                        }
                        foreach (string extBook in resolvedExtBuf)
                        {
                            string extId = EnsureExternalNode(extBook, out string extLabel);
                            RecordEdge(extId, extLabel, targetId, sheet.Name, cell.Row, cell.Col, ident, cell.Formula);
                        }
                    }
                }
            }

            // Compute incoming/outgoing degrees & classify roles
            foreach (var edge in graph.Edges)
            {
                if (nodeMap.TryGetValue(edge.SourceId, out var src)) src.OutgoingEdges++;
                if (nodeMap.TryGetValue(edge.TargetId, out var dst)) dst.IncomingEdges++;
            }

            foreach (var node in graph.Nodes)
            {
                if (node.Role == SheetDependencyRole.External) continue;
                if (node.IncomingEdges == 0 && node.OutgoingEdges == 0) node.Role = SheetDependencyRole.Isolated;
                else if (node.IncomingEdges == 0 && node.OutgoingEdges > 0) node.Role = SheetDependencyRole.Input;
                else if (node.IncomingEdges > 0 && node.OutgoingEdges == 0) node.Role = SheetDependencyRole.Output;
                else node.Role = SheetDependencyRole.Calculation;
            }

            DetectSheetCyclesTarjan(graph, nodeMap);
            ComputeLayeredLayout(graph);
            return graph;
        }

        private static void DetectSheetCyclesTarjan(WorkbookDependencyGraph graph, Dictionary<string, DependencyGraphNode> nodeMap)
        {
            var adj = new Dictionary<string, List<DependencyGraphEdge>>(StringComparer.OrdinalIgnoreCase);
            foreach (var e in graph.Edges)
            {
                if (!adj.TryGetValue(e.SourceId, out var list))
                {
                    list = new List<DependencyGraphEdge>();
                    adj[e.SourceId] = list;
                }
                list.Add(e);
            }

            int idx = 0;
            var indices = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var lowlink = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var onStack = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var stack = new Stack<string>();
            var sccs = new List<List<string>>();

            void StrongConnect(string v)
            {
                indices[v] = lowlink[v] = idx++;
                stack.Push(v);
                onStack.Add(v);

                if (adj.TryGetValue(v, out var edges))
                {
                    foreach (var edge in edges)
                    {
                        string w = edge.TargetId;
                        if (!indices.ContainsKey(w))
                        {
                            StrongConnect(w);
                            lowlink[v] = Math.Min(lowlink[v], lowlink[w]);
                        }
                        else if (onStack.Contains(w))
                        {
                            lowlink[v] = Math.Min(lowlink[v], indices[w]);
                        }
                    }
                }

                if (lowlink[v] == indices[v])
                {
                    var comp = new List<string>();
                    while (true)
                    {
                        string w = stack.Pop();
                        onStack.Remove(w);
                        comp.Add(w);
                        if (string.Equals(w, v, StringComparison.OrdinalIgnoreCase)) break;
                    }
                    sccs.Add(comp);
                }
            }

            foreach (var node in graph.Nodes)
            {
                if (!indices.ContainsKey(node.Id)) StrongConnect(node.Id);
            }

            // Mark EVERY edge inside a cyclic SCC (scc.Count >= 2) as cyclic so all cycle legs turn red!
            foreach (var scc in sccs)
            {
                if (scc.Count < 2) continue;
                var sccSet = new HashSet<string>(scc, StringComparer.OrdinalIgnoreCase);
                foreach (var edge in graph.Edges)
                {
                    if (sccSet.Contains(edge.SourceId) && sccSet.Contains(edge.TargetId))
                    {
                        edge.IsPartOfSheetCycle = true;
                    }
                }

                var ordered = scc.OrderBy(id => nodeMap.TryGetValue(id, out var n) ? n.Label : id, StringComparer.OrdinalIgnoreCase).ToList();
                var labels = ordered.Select(id => nodeMap.TryGetValue(id, out var n) ? n.Label : id).ToList();
                labels.Add(labels[0]);
                graph.SheetCycles.Add(string.Join(" -> ", labels));
            }
        }

        private static void ComputeLayeredLayout(WorkbookDependencyGraph graph)
        {
            if (graph.Nodes.Count == 0) return;

            var layerMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (var n in graph.Nodes)
            {
                if (n.Role == SheetDependencyRole.External) layerMap[n.Id] = 0;
                else if (n.Role == SheetDependencyRole.Input) layerMap[n.Id] = 1;
                else if (n.Role == SheetDependencyRole.Isolated) layerMap[n.Id] = 1;
                else layerMap[n.Id] = 2;
            }

            int maxPasses = Math.Min(graph.Nodes.Count + 1, 12);
            for (int pass = 0; pass < maxPasses; pass++)
            {
                bool changed = false;
                foreach (var e in graph.Edges)
                {
                    if (e.IsPartOfSheetCycle) continue;
                    if (layerMap.TryGetValue(e.SourceId, out int sL) && layerMap.TryGetValue(e.TargetId, out int tL))
                    {
                        if (tL <= sL && sL < 7)
                        {
                            layerMap[e.TargetId] = sL + 1;
                            changed = true;
                        }
                    }
                }
                if (!changed) break;
            }

            int maxUsedLayer = layerMap.Values.Count > 0 ? layerMap.Values.Max() : 1;
            foreach (var n in graph.Nodes)
            {
                if (n.Role == SheetDependencyRole.Output && maxUsedLayer >= 2)
                {
                    layerMap[n.Id] = Math.Max(layerMap[n.Id], maxUsedLayer);
                }
            }

            var usedLayers = layerMap.Values.Distinct().OrderBy(x => x).ToList();
            var compactLayer = new Dictionary<int, int>();
            for (int i = 0; i < usedLayers.Count; i++) compactLayer[usedLayers[i]] = i;

            foreach (var n in graph.Nodes)
            {
                n.Layer = compactLayer[layerMap[n.Id]];
            }

            const float colStep = 260f;
            const float rowStep = 104f;
            const float marginX = 36f;
            const float marginY = 36f;

            foreach (var grp in graph.Nodes.GroupBy(n => n.Layer).OrderBy(g => g.Key))
            {
                var ordered = grp
                    .OrderBy(n => n.Role == SheetDependencyRole.Isolated ? 1 : 0)
                    .ThenByDescending(n => n.OutgoingEdges + n.IncomingEdges)
                    .ThenBy(n => n.Label, StringComparer.OrdinalIgnoreCase)
                    .ToList();

                for (int idx = 0; idx < ordered.Count; idx++)
                {
                    ordered[idx].OrderInLayer = idx;
                    ordered[idx].LayoutX = marginX + grp.Key * colStep;
                    ordered[idx].LayoutY = marginY + idx * rowStep;
                }
            }
        }
    }
}
