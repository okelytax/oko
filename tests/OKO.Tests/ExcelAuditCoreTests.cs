using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using OKO.Core;
using OKO.Core.Excel;
using OKO.Core.Excel.Audit;

namespace OKO.Tests
{
    public static class ExcelAuditCoreTests
    {
        [Test]
        public static void FormulaReferenceParserHandlesQuotedSheets3DExternalNamesR1C1ShiftAndBundling()
        {
            var info = ExcelFormulaReferenceParser.Parse("=SUM('FY26 O''Brien'!$B$2:$D$4, Jan:Dec!C5, '[Budget.xlsx]P&L'!A1, TaxRate) + ROUND(A1, 2) + 0.30");
            Assert.IsTrue(info.HasExternalLink);
            Assert.AreEqual(4, info.References.Count);

            var r0 = info.References[0];
            Assert.AreEqual("FY26 O'Brien", r0.SheetName);
            Assert.AreEqual(2, r0.StartRow);
            Assert.AreEqual(2, r0.StartCol);
            Assert.AreEqual(4, r0.EndRow);
            Assert.AreEqual(4, r0.EndCol);

            var r1 = info.References[1];
            Assert.AreEqual("Jan", r1.SheetName);
            Assert.AreEqual("Dec", r1.EndSheetName);
            Assert.AreEqual(5, r1.StartRow);
            Assert.AreEqual(3, r1.StartCol);

            var r2 = info.References[2];
            Assert.IsTrue(r2.IsExternal);
            Assert.AreEqual("Budget.xlsx", r2.ExternalWorkbook);
            Assert.AreEqual("P&L", r2.SheetName);

            Assert.IsTrue(info.Identifiers.Contains("TaxRate"));

            // Structural argument check: ROUND(A1, 2) -> 2 is structural; + 0.30 -> 0.30 is NOT structural
            var lit2 = info.NumericLiterals.Single(n => Math.Abs(n.Value - 2.0) < 1e-9);
            var lit030 = info.NumericLiterals.Single(n => Math.Abs(n.Value - 0.30) < 1e-9);
            Assert.IsTrue(lit2.IsStructuralArgument);
            Assert.IsFalse(lit030.IsStructuralArgument);

            // A1 -> R1C1 canonical signature matches across copied rows
            string r1c1Row2 = ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1("=B2*$C$1", 2, 4);
            string r1c1Row3 = ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1("=B3*$C$1", 3, 4);
            Assert.AreEqual(r1c1Row2, r1c1Row3);
            Assert.AreEqual("=RC[-2]*R1C3", r1c1Row2);

            // Shared formula A1 shift preserves absolute anchors and shifts relative coords
            Assert.AreEqual("=B4*$C$1+D$2+$A5", ExcelFormulaReferenceParser.ShiftA1Formula("=B2*$C$1+D$2+$A3", 2, 0));
            Assert.AreEqual("=C2*$C$1+E$2+$A3", ExcelFormulaReferenceParser.ShiftA1Formula("=B2*$C$1+D$2+$A3", 0, 1));

            // Rectangular range bundler collapses 2x3 block + isolated cell into 2 rectangles
            var coords = new List<Tuple<int, int>>
            {
                Tuple.Create(2, 2), Tuple.Create(2, 3), Tuple.Create(2, 4),
                Tuple.Create(3, 2), Tuple.Create(3, 3), Tuple.Create(3, 4),
                Tuple.Create(7, 5)
            };
            var rects = ExcelFormulaReferenceParser.BundleCellsIntoRectangles(coords);
            Assert.AreEqual(2, rects.Count);
            Assert.AreEqual("B2:D3", ExcelFormulaReferenceParser.FormatRangeAddress(rects[0].Item1, rects[0].Item2, rects[0].Item3, rects[0].Item4));
            Assert.AreEqual(6, rects[0].Item5);
            Assert.AreEqual("E7", ExcelFormulaReferenceParser.FormatRangeAddress(rects[1].Item1, rects[1].Item2, rects[1].Item3, rects[1].Item4));
        }

        [Test]
        public static void RiskAnalyzerDetectsAllKeyTiersExactCircularPathsSmartConstantsAndBundlesRanges()
        {
            var snap = new WorkbookSnapshot { WorkbookName = "Model.xlsx", ActiveSheetName = "Calc" };
            snap.ExternalLinkSources.Add("OtherBook.xlsx");
            snap.DefinedNames.Add(new DefinedNameSnapshot { Name = "BrokenRefName", RefersTo = "=#REF!A1", Visible = true });
            snap.DefinedNames.Add(new DefinedNameSnapshot { Name = "TaxRate", RefersTo = "=Assumptions!$B$2", Visible = true });

            var inputs = new SheetSnapshot { Name = "Assumptions", Index = 1 };
            SetNum(inputs, 2, 2, 0.30);
            SetFormula(inputs, 3, 2, "=Calc!B8", 0); // Creates cross-sheet circular loop Assumptions!B3 -> Calc!B8 -> Assumptions!B3
            snap.Sheets.Add(inputs);

            var calc = new SheetSnapshot { Name = "Calc", Index = 2 };
            // Row 1: numbers in B1:G1 (to feed formulas & incomplete SUM)
            for (int c = 2; c <= 7; c++) SetNum(calc, 1, c, 100 * c);

            // Row 2: 6-cell formula row B2:G2 where D2 is interrupted by a hardcoded constant (between dominant C2 & E2) and F2 has a different formula
            SetFormula(calc, 2, 2, "=B1*1.15", 230); // hardcoded 1.15 flagged
            SetFormula(calc, 2, 3, "=C1*1.15", 345);
            SetNum(calc, 2, 4, 460);                 // hardcoded break between dominant formulas!
            SetFormula(calc, 2, 5, "=E1*1.15", 575);
            SetFormula(calc, 2, 6, "=F1*2", 1200);   // inconsistent formula! (2 is safe constant)
            SetFormula(calc, 2, 7, "=G1*1.15", 805);

            // Row 3: 6 identical R1C1 volatile formulas across B3:G3 -> should smart-bundle into a single range B3:G3!
            for (int c = 2; c <= 7; c++)
            {
                string colLet = ExcelFormulaReferenceParser.ColumnIndexToLetters(c);
                SetFormula(calc, 3, c, $"=OFFSET({colLet}1, 0, 0)", 100);
            }

            // Row 4: Safe constants & structural args ONLY -> must NOT flag hardcoded constant!
            SetFormula(calc, 4, 2, "=ROUND(B1/12*100, 2) + MATCH(B1, B1:F1, 0) + VLOOKUP(B1, B1:F2, 2, FALSE)", 10);

            // Row 5: Formula error (#DIV/0!) and approximate VLOOKUP (missing 4th arg)
            SetFormulaError(calc, 5, 2, "=B1/0", "#DIV/0!");
            SetFormula(calc, 5, 3, "=VLOOKUP(B1, B1:F2, 2)", 100);

            // Row 6: Incomplete SUM (sums B1:E1 while F1 is an adjacent numeric cell!)
            SetFormula(calc, 6, 2, "=SUM(B1:E1)", 1400);

            // Row 7: Broad IFERROR + nested IF depth > 3
            SetFormula(calc, 7, 2, "=IFERROR(IF(B1>0,IF(C1>0,IF(D1>0,IF(E1>0,1,0),0),0),0),0)", 1);

            // Row 8: Circular reference back to Assumptions!B3
            SetFormula(calc, 8, 2, "=Assumptions!B3+1", 1);

            // Row 9: External link formula
            SetFormula(calc, 9, 2, "='[External.xlsx]Sheet1'!A1", 42);

            snap.Sheets.Add(calc);

            var report = WorkbookRiskAnalyzer.Analyze(snap, new WorkbookAuditOptions());

            Assert.IsTrue(report.Findings.Any(f => f.RuleId == "FORMULA_ERROR" && f.Severity == AuditSeverity.HighRisk && f.RangeAddress == "B5"));
            Assert.IsTrue(report.Findings.Any(f => f.RuleId == "CIRCULAR_REF" && f.Severity == AuditSeverity.HighRisk && f.CyclePath.Contains("Assumptions!B3") && f.CyclePath.Contains("Calc!B8")));
            Assert.IsTrue(report.Findings.Any(f => f.RuleId == "BROKEN_NAME" && f.Severity == AuditSeverity.HighRisk && f.Explanation.Contains("BrokenRefName")));
            Assert.IsTrue(report.Findings.Any(f => f.RuleId == "HARDCODE_IN_FORMULA_BLOCK" && f.Severity == AuditSeverity.HighRisk && f.RangeAddress == "D2"));
            Assert.IsTrue(report.Findings.Any(f => f.RuleId == "INCONSISTENT_FORMULA" && f.Severity == AuditSeverity.HighRisk && f.RangeAddress == "F2"));
            Assert.IsTrue(report.Findings.Any(f => f.RuleId == "INCOMPLETE_RANGE" && f.Severity == AuditSeverity.HighRisk && f.RangeAddress == "B6"));

            // Volatile bundling: 6 cells B3:G3 collapsed into 1 bundled finding with CellCount == 6
            var vol = report.Findings.Single(f => f.RuleId == "VOLATILE_FUNC");
            Assert.AreEqual("B3:G3", vol.RangeAddress);
            Assert.AreEqual(6, vol.CellCount);

            // Smart constants: B4 (ROUND(...,2), /12*100, MATCH(...,0), VLOOKUP(...,2,FALSE)) must NOT trigger HARDCODED_CONSTANT!
            Assert.IsFalse(report.Findings.Any(f => f.RuleId == "HARDCODED_CONSTANT" && f.RangeAddress.Contains("B4")));
            // Whereas 1.15 in B2:C2, E2, G2 DOES trigger HARDCODED_CONSTANT
            Assert.IsTrue(report.Findings.Any(f => f.RuleId == "HARDCODED_CONSTANT" && f.SheetName == "Calc"));

            // Lookup risk, broad IFERROR, deep nested IF, external link
            Assert.IsTrue(report.Findings.Any(f => f.RuleId == "APPROX_LOOKUP" && f.RangeAddress == "C5"));
            Assert.IsTrue(report.Findings.Any(f => f.RuleId == "BROAD_IFERROR" && f.RangeAddress == "B7"));
            Assert.IsTrue(report.Findings.Any(f => f.RuleId == "NESTED_IF" && f.RangeAddress == "B7"));
            Assert.IsTrue(report.Findings.Any(f => f.RuleId == "EXTERNAL_LINK" && f.RangeAddress == "B9"));
        }

        [Test]
        public static void FormulaMapBuilderClassifiesCopiedUniqueLinkErrorConstantTextAndAnomalyCodes()
        {
            var snap = new WorkbookSnapshot { WorkbookName = "MapTest.xlsx" };
            var s = new SheetSnapshot { Name = "Model", Index = 1 };

            SetText(s, 1, 1, "Metric");
            SetNum(s, 2, 1, 100);
            SetNum(s, 3, 1, 200);
            // 2x2 identical R1C1 formulas across B2:C3 -> B2='F', C2='>', B3='v', C3='+'
            SetFormula(s, 2, 2, "=A2*2", 200);
            SetFormula(s, 2, 3, "=B2*2", 400);
            SetFormula(s, 3, 2, "=A3*2", 400);
            SetFormula(s, 3, 3, "=B3*2", 800);
            // Cross-sheet link
            SetFormula(s, 4, 2, "=Inputs!A1", 10);
            // Formula error
            SetFormulaError(s, 4, 3, "=1/0", "#DIV/0!");
            // Inconsistent anomaly override
            SetFormula(s, 5, 2, "=A2+99", 199);

            snap.Sheets.Add(s);

            var anomalies = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { WorkbookRiskAnalyzer.BuildCellKey("Model", 5, 2) };
            var map = FormulaMapBuilder.BuildSheet(s, anomalies);

            Assert.AreEqual(FormulaMapCellKind.TextConstant, map.CellKinds[SheetSnapshot.CellKey(1, 1)]);
            Assert.AreEqual(FormulaMapCellKind.NumericConstant, map.CellKinds[SheetSnapshot.CellKey(2, 1)]);
            Assert.AreEqual(FormulaMapCellKind.UniqueFormula, map.CellKinds[SheetSnapshot.CellKey(2, 2)]);
            Assert.AreEqual(FormulaMapCellKind.CopiedAcross, map.CellKinds[SheetSnapshot.CellKey(2, 3)]);
            Assert.AreEqual(FormulaMapCellKind.CopiedDown, map.CellKinds[SheetSnapshot.CellKey(3, 2)]);
            Assert.AreEqual(FormulaMapCellKind.CopiedBoth, map.CellKinds[SheetSnapshot.CellKey(3, 3)]);
            Assert.AreEqual(FormulaMapCellKind.CrossSheetLink, map.CellKinds[SheetSnapshot.CellKey(4, 2)]);
            Assert.AreEqual(FormulaMapCellKind.FormulaError, map.CellKinds[SheetSnapshot.CellKey(4, 3)]);
            Assert.AreEqual(FormulaMapCellKind.InconsistentAnomaly, map.CellKinds[SheetSnapshot.CellKey(5, 2)]);
            Assert.AreEqual("+", FormulaMapSheet.GetCode(FormulaMapCellKind.CopiedBoth));
            Assert.IsTrue(map.ConsistencyPercent > 0);
        }

        [Test]
        public static void DependencyGraphAndOfflineHtmlExporterClassifyRolesResolveNamesAndEscapeXssSafely()
        {
            var snap = new WorkbookSnapshot { WorkbookName = "CorpModel</script><script>alert(1)</script>.xlsx" };
            snap.DefinedNames.Add(new DefinedNameSnapshot { Name = "WaccRate", RefersTo = "=Inputs!$B$1", Visible = true });

            var inputs = new SheetSnapshot { Name = "Inputs", Index = 1 };
            SetNum(inputs, 1, 2, 0.08);

            var calc = new SheetSnapshot { Name = "Calc", Index = 2 };
            SetFormula(calc, 1, 1, "=WaccRate*100", 8);
            SetFormula(calc, 2, 1, "='[ExtBook.xlsx]Rates'!B2", 5);

            var summary = new SheetSnapshot { Name = "Summary</script>", Index = 3 };
            SetFormula(summary, 1, 1, "=Calc!A1", 8);

            var notes = new SheetSnapshot { Name = "Notes", Index = 4 };
            SetText(notes, 1, 1, "Standalone documentation");

            snap.Sheets.AddRange(new[] { inputs, calc, summary, notes });

            var graph = DependencyGraphBuilder.Build(snap);
            Assert.AreEqual(SheetDependencyRole.Input, graph.Nodes.Single(n => n.Id == "sheet:Inputs").Role);
            Assert.AreEqual(SheetDependencyRole.Calculation, graph.Nodes.Single(n => n.Id == "sheet:Calc").Role);
            Assert.AreEqual(SheetDependencyRole.Output, graph.Nodes.Single(n => n.Id == "sheet:Summary</script>").Role);
            Assert.AreEqual(SheetDependencyRole.Isolated, graph.Nodes.Single(n => n.Id == "sheet:Notes").Role);
            Assert.IsTrue(graph.Nodes.Any(n => n.Role == SheetDependencyRole.External && n.Label.Contains("ExtBook.xlsx")));

            // Verify Defined Name bridge created Inputs -> Calc edge and Calc -> Summary edge
            Assert.IsTrue(graph.Edges.Any(e => e.SourceId == "sheet:Inputs" && e.TargetId == "sheet:Calc"));
            Assert.IsTrue(graph.Edges.Any(e => e.SourceId == "sheet:Calc" && e.TargetId == "sheet:Summary</script>"));

            // Verify 100%-offline HTML5/SVG export: strict CSP, zero external URLs (only W3C SVG xmlns), XSS-escaped JSON & title
            string html = OfflineDependencyHtmlExporter.BuildHtml(graph, ColorPalette.CreateNeutralDefault());
            Assert.Contains("default-src 'none'", html);
            Assert.DoesNotContain("https://", html);
            Assert.DoesNotContain("<script src", html);
            Assert.DoesNotContain("<link ", html);
            Assert.DoesNotContain("http://", html.Replace("http://www.w3.org/2000/svg", string.Empty));
            Assert.DoesNotContain("<script>alert(1)</script>", html);
            Assert.Contains("\\u003C/script\\u003E", html);
        }

        [Test]
        public static void PrecedentDependentTracerExpandsMultiLevelNamesCircularAndWideRanges()
        {
            var snap = new WorkbookSnapshot { WorkbookName = "Trace.xlsx" };
            snap.DefinedNames.Add(new DefinedNameSnapshot { Name = "BaseRate", RefersTo = "=Assumptions!$A$1", Visible = true });

            var assump = new SheetSnapshot { Name = "Assumptions", Index = 1 };
            SetNum(assump, 1, 1, 0.25);

            var calc = new SheetSnapshot { Name = "Calc", Index = 2 };
            SetFormula(calc, 1, 1, "=BaseRate*100", 25);
            SetFormula(calc, 2, 1, "=A1+10", 35);
            // Circular pair C1 <-> C2
            SetFormula(calc, 1, 3, "=C2+1", 0);
            SetFormula(calc, 2, 3, "=C1+1", 0);
            // Wide range SUM(D1:D200)
            for (int r = 1; r <= 60; r++) SetNum(calc, r, 4, 1);
            SetFormula(calc, 1, 5, "=SUM(D1:D200)", 60);

            snap.Sheets.AddRange(new[] { assump, calc });

            // Precedents from Calc!A2 -> Calc!A1 -> Defined Name BaseRate -> Assumptions!A1
            var prec = PrecedentDependentTracer.Trace(snap, "Calc", 2, 1, TraceDirection.Precedents, maxDepth: 5);
            Assert.AreEqual(1, prec.Children.Count);
            Assert.AreEqual("A1", prec.Children[0].Address);
            Assert.IsTrue(prec.Children[0].Children.Any(c => c.IsDefinedName && c.DisplayLabel.Contains("BaseRate")));
            var baseNameNode = prec.Children[0].Children.First(c => c.IsDefinedName);
            Assert.IsTrue(baseNameNode.Children.Any(c => c.SheetName == "Assumptions" && c.Address == "A1"));

            // Dependents from Assumptions!A1 -> Calc!A1 -> Calc!A2
            var deps = PrecedentDependentTracer.Trace(snap, "Assumptions", 1, 1, TraceDirection.Dependents, maxDepth: 5);
            Assert.IsTrue(deps.Children.Any(c => c.SheetName == "Calc" && c.Address == "A1"));
            var calcA1Dep = deps.Children.First(c => c.SheetName == "Calc" && c.Address == "A1");
            Assert.IsTrue(calcA1Dep.Children.Any(c => c.SheetName == "Calc" && c.Address == "A2"));

            // Circular termination
            var circ = PrecedentDependentTracer.Trace(snap, "Calc", 1, 3, TraceDirection.Precedents, maxDepth: 5);
            Assert.IsTrue(circ.Children[0].Children.Any(c => c.IsCircular && c.DisplayLabel.Contains("[Circular]")));

            // Wide range summary node
            var wide = PrecedentDependentTracer.Trace(snap, "Calc", 1, 5, TraceDirection.Precedents, maxDepth: 3);
            Assert.IsTrue(wide.Children.Any(c => c.IsRangeSummary && c.DisplayLabel.Contains("D1:D200")));
        }

        [Test]
        public static void HygieneAnalyzerDetectsHiddenSheetsHiddenRowsColsCommentsExternalLinksBrokenAndUnusedNamesAndBloatedUsedRange()
        {
            var snap = new WorkbookSnapshot { WorkbookName = "ShareCheck.xlsx" };
            snap.ExternalLinkSources.Add("ExternalPricing.xlsx");
            snap.DefinedNames.Add(new DefinedNameSnapshot { Name = "StaleRef", RefersTo = "=#REF!A1", Visible = true });
            snap.DefinedNames.Add(new DefinedNameSnapshot { Name = "NeverUsed", RefersTo = "=Summary!$A$1", Visible = true });

            var summary = new SheetSnapshot
            {
                Name = "Summary",
                Index = 1,
                Visibility = SheetVisibilityKind.Visible,
                HiddenRowCount = 4,
                HiddenColCount = 2,
                CommentCount = 3,
                UsedRangeRowCount = 10000,
                UsedRangeColCount = 20,
                MergedAreaCount = 2,
                MergedAreas = new List<string> { "A1:C1", "A2:C2" }
            };
            SetNum(summary, 1, 1, 123);

            var secret = new SheetSnapshot { Name = "Scratch", Index = 2, Visibility = SheetVisibilityKind.VeryHidden };
            SetText(secret, 1, 1, "Confidential draft");

            var hidden = new SheetSnapshot { Name = "Backup", Index = 3, Visibility = SheetVisibilityKind.Hidden };
            SetNum(hidden, 1, 1, 999);

            snap.Sheets.AddRange(new[] { summary, secret, hidden });

            var report = WorkbookHygieneAnalyzer.Analyze(snap);
            Assert.IsTrue(report.ActionNeededCount >= 3);
            Assert.IsTrue(report.Items.Any(i => i.Category == "Hidden Sheets" && i.Status == HygieneItemStatus.ActionNeeded && i.SheetName == "Scratch"));
            Assert.IsTrue(report.Items.Any(i => i.Category == "Hidden Sheets" && i.SheetName == "Backup"));
            Assert.IsTrue(report.Items.Any(i => i.Category == "Hidden Rows / Columns" && i.Summary.Contains("4 hidden row")));
            Assert.IsTrue(report.Items.Any(i => i.Category == "Comments & Notes" && i.Summary.Contains("3")));
            Assert.IsTrue(report.Items.Any(i => i.Category == "External Links"));
            Assert.IsTrue(report.Items.Any(i => i.Category == "Defined Names" && i.Status == HygieneItemStatus.ActionNeeded && i.Detail.Contains("StaleRef")));
            Assert.IsTrue(report.Items.Any(i => i.Category == "Defined Names" && i.Summary.Contains("unused")));
            Assert.IsTrue(report.Items.Any(i => i.Category == "UsedRange Bloat" && i.SheetName == "Summary"));
            Assert.IsTrue(report.Items.Any(i => i.Category == "Merged Cells" && i.SheetName == "Summary"));
        }

        [Test]
        public static void OpenXmlReaderAndWorkbookDiffEngineSeparateRowInsertShiftsFromLogicEditsCheckVbaAndBlockDtd()
        {
            // 1. Build Baseline .xlsm in memory with shared strings, shared formulas, defined name, and vbaProject.bin
            byte[] baseBytes = BuildSyntheticXlsx(
                sheetRowsXml:
                    "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\"><v>100</v></c><c r=\"C1\"><f t=\"shared\" ref=\"C1:C2\" si=\"0\">B1*2</f><v>200</v></c></row>" +
                    "<row r=\"2\"><c r=\"A2\" t=\"s\"><v>1</v></c><c r=\"B2\"><v>300</v></c><c r=\"C2\"><f t=\"shared\" si=\"0\"/><v>600</v></c></row>",
                sharedStrings: new[] { "Revenue", "Costs", "InsertedRow" },
                definedNameRefersTo: "Sheet1!$B$1",
                vbaPayload: "VBA-PAYLOAD-V1");

            // 2. Build Revised .xlsm: insert a brand-new Row 2 ("InsertedRow"), shift old Row 2 ("Costs") down to Row 3
            // with an IDENTICAL R1C1 formula (=B3*2, so shifted-only, NOT a logic diff!),
            // while changing Revenue B1 value from 100 -> 150 AND changing C1 formula logic from =B1*2 -> =B1*3!
            byte[] revBytes = BuildSyntheticXlsx(
                sheetRowsXml:
                    "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\"><v>150</v></c><c r=\"C1\"><f>B1*3</f><v>450</v></c></row>" +
                    "<row r=\"2\"><c r=\"A2\" t=\"s\"><v>2</v></c><c r=\"B2\"><v>50</v></c><c r=\"C2\"><f>B2*2</f><v>100</v></c></row>" +
                    "<row r=\"3\"><c r=\"A3\" t=\"s\"><v>1</v></c><c r=\"B3\"><v>300</v></c><c r=\"C3\"><f>B3*2</f><v>600</v></c></row>",
                sharedStrings: new[] { "Revenue", "Costs", "InsertedRow" },
                definedNameRefersTo: "Sheet1!$B$1",
                vbaPayload: "VBA-PAYLOAD-V2");

            WorkbookSnapshot baseSnap;
            WorkbookSnapshot revSnap;
            using (var ms1 = new MemoryStream(baseBytes)) baseSnap = OpenXmlWorkbookReader.ReadFromStream(ms1, "Base.xlsm");
            using (var ms2 = new MemoryStream(revBytes)) revSnap = OpenXmlWorkbookReader.ReadFromStream(ms2, "Rev.xlsm");

            // Shared formula expansion check on Base: C2 must resolve to "=B2*2"
            Assert.IsTrue(baseSnap.Sheets[0].TryGetCell(2, 3, out var baseC2));
            Assert.AreEqual("=B2*2", baseC2.Formula);
            Assert.IsTrue(baseSnap.HasVbaProject && !string.IsNullOrEmpty(baseSnap.VbaProjectSha256));

            var diff = WorkbookDiffEngine.Compare(baseSnap, revSnap, 1e-9);
            Assert.AreEqual("Modified", diff.VbaStatus);
            Assert.AreEqual(1, diff.SheetSummaries.Count);
            Assert.AreEqual(1, diff.SheetSummaries[0].InsertedRows);

            // Real value edit on B1 (100 -> 150) and real formula edit on C1 (=B1*2 -> =B1*3) detected:
            Assert.IsTrue(diff.CellDiffs.Any(d => d.Kind == CellDiffKind.ValueChanged && d.BaselineAddress == "B1" && d.RevisedAddress == "B1"));
            Assert.IsTrue(diff.CellDiffs.Any(d => d.Kind == CellDiffKind.FormulaChanged && d.BaselineAddress == "C1" && d.RevisedAddress == "C1"));

            // Old row 2 ("Costs") shifted to row 3 must NOT be misreported as a FormulaChanged or ValueChanged diff!
            Assert.IsFalse(diff.CellDiffs.Any(d => d.RevisedAddress == "C3" && d.Kind == CellDiffKind.FormulaChanged));
            Assert.IsFalse(diff.CellDiffs.Any(d => d.RevisedAddress == "B3" && d.Kind == CellDiffKind.ValueChanged));

            // Tolerance check: identical workbooks with 1e-12 floating-point drift show 0 diffs
            var t1 = new WorkbookSnapshot { WorkbookName = "T1.xlsx" };
            var ts1 = new SheetSnapshot { Name = "S", Index = 1 }; SetNum(ts1, 1, 1, 100.0); t1.Sheets.Add(ts1);
            var t2 = new WorkbookSnapshot { WorkbookName = "T2.xlsx" };
            var ts2 = new SheetSnapshot { Name = "S", Index = 1 }; SetNum(ts2, 1, 1, 100.0 + 1e-12); t2.Sheets.Add(ts2);
            Assert.AreEqual(0, WorkbookDiffEngine.Compare(t1, t2, 1e-9).TotalDifferences);

            // Security check: DTD injection in workbook.xml must be rejected
            byte[] dtdBytes = BuildSyntheticXlsx("<row r=\"1\"/>", new[] { "A" }, "Sheet1!$A$1", null, injectDtd: true);
            bool threw = false;
            try
            {
                using (var ms = new MemoryStream(dtdBytes)) OpenXmlWorkbookReader.ReadFromStream(ms, "Evil.xlsx");
            }
            catch
            {
                threw = true;
            }
            Assert.IsTrue(threw, "OpenXmlWorkbookReader must reject XML containing DTD declarations.");
        }

        [Test]
        public static void BuildCommentReferencePayloadPairsCachedRefWithLiveUrlsAndPreventsStaleCache()
        {
            // 1. CopyRefAndLink on SharePoint: clipboard holds https:// URL, cache holds sheet ref -> pairs cleanly on two lines
            string spUrl = "https://contoso.sharepoint.com/sites/tax/Model.xlsx?web=1&nav=MTV8";
            Assert.AreEqual(
                "'P&L'!B4:D10" + Environment.NewLine + spUrl,
                ReferenceFormatter.BuildCommentReferencePayload(spUrl, "'P&L'!B4:D10", spUrl, lastCopyWasRefAndLink: true));

            // 2. CopyRefAndLink on local workbook: clipboard holds ref text, cache holds file range URL -> pairs cleanly
            string fileUrl = ReferenceFormatter.BuildWorkbookRangeUrl(Path.Combine(Path.GetTempPath(), "Model.xlsx"), "P&L", "B4:D10");
            Assert.AreEqual(
                "'P&L'!B4:D10" + Environment.NewLine + fileUrl,
                ReferenceFormatter.BuildCommentReferencePayload("'P&L'!B4:D10", "'P&L'!B4:D10", fileUrl, lastCopyWasRefAndLink: true));

            // 3. CopySheetRef-only (multi-area): clipboard holds multi-area ref -> returns ref only (no stale URL!)
            Assert.AreEqual(
                "Sheet1!B2, Sheet1!D5",
                ReferenceFormatter.BuildCommentReferencePayload("Sheet1!B2, Sheet1!D5", "Sheet1!B2, Sheet1!D5", fileUrl, lastCopyWasRefAndLink: false));

            // 4. Fresh unrelated URL copied from browser after an earlier CopySheetRef -> uses fresh URL, NOT stale cached ref!
            string externalUrl = "https://example.invalid/ruling/2026";
            Assert.AreEqual(
                externalUrl,
                ReferenceFormatter.BuildCommentReferencePayload(externalUrl, "'OldSheet'!A1", fileUrl, lastCopyWasRefAndLink: false));

            // 5. Security: empty cache + unrelated prose, password with '!', or remote SMB NTLM URL MUST return empty (never leak clipboard secrets!)
            Assert.AreEqual(
                string.Empty,
                ReferenceFormatter.BuildCommentReferencePayload(string.Empty, string.Empty, string.Empty, lastCopyWasRefAndLink: false));
            Assert.AreEqual(
                string.Empty,
                ReferenceFormatter.BuildCommentReferencePayload("  Confidential review note  ", string.Empty, string.Empty, lastCopyWasRefAndLink: false));
            Assert.AreEqual(
                string.Empty,
                ReferenceFormatter.BuildCommentReferencePayload("MyP@ss!word123", string.Empty, string.Empty, lastCopyWasRefAndLink: false));
            Assert.AreEqual(
                "'P&L'!B4:D10",
                ReferenceFormatter.BuildCommentReferencePayload("MyP@ss!word123", "'P&L'!B4:D10", string.Empty, lastCopyWasRefAndLink: false));
            Assert.AreEqual(
                string.Empty,
                ReferenceFormatter.BuildCommentReferencePayload("file://untrusted-host/share/Model.xlsx#Sheet1!A1", string.Empty, string.Empty, lastCopyWasRefAndLink: false));

            // 6. Browser URL with '#' after SharePoint CopyRefAndLink must NOT stamp stale Excel ref onto unrelated Wikipedia URL!
            string wikiUrl = "https://example.invalid/wiki/EBITDA#Usage";
            Assert.AreEqual(
                wikiUrl,
                ReferenceFormatter.BuildCommentReferencePayload(wikiUrl, "'P&L'!B4:D10", string.Empty, lastCopyWasRefAndLink: true));

            // 7. Sovereign SharePoint (.sharepoint.us) pairs cleanly; SharePoint folder containing '#' is percent-encoded, not truncated
            string govUrl = "https://agency.sharepoint.us/sites/tax/Model.xlsx?web=1&nav=B1";
            Assert.AreEqual(
                "'P&L'!B1" + Environment.NewLine + govUrl,
                ReferenceFormatter.BuildCommentReferencePayload(govUrl, "'P&L'!B1", string.Empty, lastCopyWasRefAndLink: true));
            string hashPathUrl = ReferenceFormatter.BuildWorkbookRangeUrl("https://contoso.sharepoint.com/sites/Deal #1/Model.xlsx", "P&L", "B1");
            Assert.Contains("Deal%20%231/Model.xlsx#'P&L'!B1", hashPathUrl);
        }

        [Test]
        public static void FormulaParserHardeningHandlesScientificNotationWholeColsLeadingZeroNamesTablesSpillAndLetLambda()
        {
            // Scientific notation must NEVER mutate 1E6 -> 1E7 or break R1C1!
            Assert.AreEqual("=B3/1E6+2.5E5", ExcelFormulaReferenceParser.ShiftA1Formula("=B2/1E6+2.5E5", 1, 0));
            Assert.AreEqual(
                ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1("=B2/1E6", 2, 3),
                ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1("=B3/1E6", 3, 3));

            // Whole-column & whole-row shifting + R1C1
            Assert.AreEqual("=SUM(Data!C:C)+SUM(3:3)", ExcelFormulaReferenceParser.ShiftA1Formula("=SUM(Data!B:B)+SUM(2:2)", 1, 1));
            Assert.AreEqual(
                ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1("=SUM(Data!B:B)", 1, 2),
                ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1("=SUM(Data!C:C)", 1, 3));

            // Leading-zero names (Q01/M01), underscore-prefixed names (_Q1), 3D Q1:Q4!B2, and apostrophe inside structured table ref
            Assert.AreEqual(
                "=Q01*_Q1+SUM(Q1:Q4!B3)+Table1[Client's Revenue]+B3",
                ExcelFormulaReferenceParser.ShiftA1Formula("=Q01*_Q1+SUM(Q1:Q4!B2)+Table1[Client's Revenue]+B2", 1, 0));

            // Structured Table ref before '>' + Sheet2!A1 must NOT fabricate an external link [Amount]!
            var tblInfo = ExcelFormulaReferenceParser.Parse("=IF(Table1[Amount]>Sheet2!A1, 1, 0)");
            Assert.IsFalse(tblInfo.HasExternalLink);
            Assert.IsTrue(tblInfo.References.Any(r => r.SheetName == "Sheet2" && r.StartRow == 1 && r.StartCol == 1));

            // Nested structured table brackets & array constants must NOT shift VLOOKUP ArgumentCount!
            var nestedTbl = ExcelFormulaReferenceParser.Parse("=VLOOKUP(A1, Table1[[#Data],[Key]:[Val]], 3)");
            Assert.AreEqual(3, nestedTbl.Functions.Single(f => f.Name == "VLOOKUP").ArgumentCount);
            var arrLookup = ExcelFormulaReferenceParser.Parse("=VLOOKUP(A1, {\"A\",1;\"B\",2}, 2)");
            Assert.AreEqual(3, arrLookup.Functions.Single(f => f.Name == "VLOOKUP").ArgumentCount);

            // Dynamic array spill operator # followed by / must NOT swallow /B1 or /Sheet2!B1!
            var spill = ExcelFormulaReferenceParser.Parse("=A1#/Sheet2!B1");
            Assert.AreEqual(2, spill.References.Count);
            Assert.IsTrue(spill.References[0].IsSpillRange && spill.References[0].StartRow == 1 && spill.References[0].StartCol == 1);
            Assert.AreEqual("Sheet2", spill.References[1].SheetName);

            // LET & LAMBDA bound local variables must NOT leak into Identifiers; local $1:$5 parses as whole-row
            var letLam = ExcelFormulaReferenceParser.Parse("=LET(rate, TaxRate, LAMBDA(x, x*rate)(SUM($1:$5)))");
            Assert.IsTrue(letLam.Identifiers.Contains("TaxRate"));
            Assert.IsFalse(letLam.Identifiers.Contains("rate"));
            Assert.IsFalse(letLam.Identifiers.Contains("x"));
            Assert.IsTrue(letLam.References.Any(r => r.IsWholeRow && r.StartRow == 1 && r.EndRow == 5));
        }

        [Test]
        public static void RiskHygieneAndTracerHardeningEliminateFinancialFalsePositivesAndTraceWideRanges()
        {
            var snap = new WorkbookSnapshot { WorkbookName = "FinModel.xlsx", ActiveSheetName = "PL" };
            snap.DefinedNames.Add(new DefinedNameSnapshot { Name = "OKO_TaxCalc", RefersTo = "=LAMBDA(x, x*0.3)", Visible = true });
            snap.DefinedNames.Add(new DefinedNameSnapshot { Name = "_FilterDatabase", RefersTo = "=PL!$A$1:$E$10", Visible = false });

            var data = new SheetSnapshot { Name = "Data", Index = 1, WasTruncated = true, UsedRangeRowCount = 20000, MaxRow = 15000 };
            SetNum(data, 2000, 1, 500);
            snap.Sheets.Add(data);

            var pl = new SheetSnapshot { Name = "PL", Index = 2 };
            // Row 2: Excel date serial headers (31-Dec-2025 = 46022, 31-Dec-2026 = 46387, 31-Dec-2027 = 46752)
            SetText(pl, 2, 1, "Period");
            SetNum(pl, 2, 2, 46022); SetNum(pl, 2, 3, 46387); SetNum(pl, 2, 4, 46752);
            // Rows 3-4: 2 identical horizontal link rows, Row 5: Gross Profit (=B3-B4) -> MUST NOT trigger vertical INCONSISTENT_FORMULA!
            SetText(pl, 3, 1, "Rev"); SetFormula(pl, 3, 2, "=Data!A1", 100); SetFormula(pl, 3, 3, "=Data!B1", 110); SetFormula(pl, 3, 4, "=Data!C1", 120);
            SetText(pl, 4, 1, "COGS"); SetFormula(pl, 4, 2, "=Data!A2", 40); SetFormula(pl, 4, 3, "=Data!B2", 45); SetFormula(pl, 4, 4, "=Data!C2", 50);
            SetText(pl, 5, 1, "GP"); SetFormula(pl, 5, 2, "=B3-B4", 60); SetFormula(pl, 5, 3, "=C3-C4", 65); SetFormula(pl, 5, 4, "=D3-D4", 70);
            // Row 6: SUM(B3:B5) right below date header B2 (46022) -> MUST NOT trigger INCOMPLETE_RANGE!
            SetFormula(pl, 6, 2, "=SUM(B3:B5)", 200);
            // Row 7: Cumulative YTD SUM($B$3:B3) across B7:D7 -> MUST NOT trigger INCOMPLETE_RANGE!
            SetFormula(pl, 7, 2, "=SUM($B$3:B3)", 100); SetFormula(pl, 7, 3, "=SUM($B$3:C3)", 210); SetFormula(pl, 7, 4, "=SUM($B$3:D3)", 330);
            // Row 8: Custom LAMBDA call + negative allowed constant -100 + simple IFERROR alongside other funcs
            SetFormula(pl, 8, 2, "=OKO_TaxCalc(B5) + IF(B5<0, -100, 100)", 118);
            // Row 9: Wide whole-column SUM(Data!A:A) to test Dependents tracing of Data!A2000!
            SetFormula(pl, 9, 2, "=SUM(Data!A:A)", 500);
            // Row 10: Real incomplete SUM in C10 summing B3:B4 while B5 is numeric (tests fixed self-cell coord guard!)
            SetFormula(pl, 10, 3, "=SUM(B3:B4)", 140);
            // Row 11: Explicit approximate VLOOKUP(..., TRUE) & IFERROR wrapping VLOOKUP
            SetFormula(pl, 11, 2, "=IFERROR(VLOOKUP(B3, B3:D5, 2, TRUE), 0)", 60);
            snap.Sheets.Add(pl);

            var risk = WorkbookRiskAnalyzer.Analyze(snap, new WorkbookAuditOptions());
            // Horizontal Gross Profit row must NOT be flagged inconsistent
            Assert.IsFalse(risk.Findings.Any(f => f.RuleId == "INCONSISTENT_FORMULA" && f.SheetName == "PL" && f.StartRow == 5));
            // Date header B2 above SUM(B3:B5) and cumulative SUMs must NOT trigger INCOMPLETE_RANGE
            Assert.IsFalse(risk.Findings.Any(f => f.RuleId == "INCOMPLETE_RANGE" && f.RangeAddress == "B6"));
            Assert.IsFalse(risk.Findings.Any(f => f.RuleId == "INCOMPLETE_RANGE" && f.StartRow == 7));
            // Genuine incomplete SUM in C10 omitting B5 MUST be detected!
            Assert.IsTrue(risk.Findings.Any(f => f.RuleId == "INCOMPLETE_RANGE" && f.RangeAddress == "C10"));
            // -100 allowed when 100 is allowed
            Assert.IsFalse(risk.Findings.Any(f => f.RuleId == "HARDCODED_CONSTANT" && f.RangeAddress == "B8"));
            // Explicit approximate VLOOKUP(..., TRUE) + IFERROR wrapping lookup detected
            Assert.IsTrue(risk.Findings.Any(f => f.RuleId == "APPROX_LOOKUP" && f.RangeAddress == "B11"));
            Assert.IsTrue(risk.Findings.Any(f => f.RuleId == "BROAD_IFERROR" && f.RangeAddress == "B11"));

            // Hygiene: OKO_TaxCalc LAMBDA must be marked USED, _FilterDatabase ignored, and truncated 20k-row sheet NOT flagged UsedRange Bloat!
            var hyg = WorkbookHygieneAnalyzer.Analyze(snap);
            Assert.IsFalse(hyg.Items.Any(i => i.Category == "Defined Names" && i.Detail.Contains("OKO_TaxCalc")));
            Assert.IsFalse(hyg.Items.Any(i => i.Category == "Defined Names" && i.Detail.Contains("_FilterDatabase")));
            Assert.IsFalse(hyg.Items.Any(i => i.Category == "UsedRange Bloat" && i.SheetName == "Data"));

            // Wide-range Dependents tracer finds PL!B9 for Data!A2000 (beyond old 1,000-cell cap!)
            var deps = PrecedentDependentTracer.Trace(snap, "Data", 2000, 1, TraceDirection.Dependents, maxDepth: 3);
            Assert.IsTrue(deps.Children.Any(c => c.SheetName == "PL" && c.Address == "B9"));
        }

        [Test]
        public static void OpenXmlAndDiffHardeningHandlesOutOfOrderSharedPhoneticRunsShiftedAbsolutesAndVbaSentinel()
        {
            // 1. Out-of-order shared formula (slave C1 BEFORE master C2) + phonetic <rPh> inside <si>
            byte[] oofBytes = BuildSyntheticXlsx(
                sheetRowsXml:
                    "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\"><v>10</v></c><c r=\"C1\"><f t=\"shared\" si=\"0\"/><v>20</v></c></row>" +
                    "<row r=\"2\"><c r=\"A2\" t=\"s\"><v>1</v></c><c r=\"B2\"><v>30</v></c><c r=\"C2\"><f t=\"shared\" ref=\"C1:C2\" si=\"0\">B2*2</f><v>60</v></c></row>",
                sharedStrings: new[] { "Tokyo", "Costs" },
                definedNameRefersTo: "Sheet1!$B$1",
                vbaPayload: null,
                phoneticOnFirstString: true);
            WorkbookSnapshot oofSnap;
            using (var ms = new MemoryStream(oofBytes)) oofSnap = OpenXmlWorkbookReader.ReadFromStream(ms, "Oof.xlsx");
            Assert.IsTrue(oofSnap.Sheets[0].TryGetCell(1, 3, out var c1));
            Assert.AreEqual("=B1*2", c1.Formula);
            Assert.IsTrue(oofSnap.Sheets[0].TryGetCell(1, 1, out var a1));
            Assert.AreEqual("Tokyo", a1.DisplayValue); // Phonetic ruby text stripped!

            // 2. Simultaneous Row + Col insert AND shifted $-absolute anchor (=$B$1 -> =$C$2): ZERO false FormulaChanged!
            var baseWb = new WorkbookSnapshot { WorkbookName = "B.xlsm", HasVbaProject = true, VbaProjectSha256 = "OVERSIZED" };
            var bs = new SheetSnapshot { Name = "Model", Index = 1 };
            SetText(bs, 1, 1, "Rate"); SetNum(bs, 1, 2, 0.30);
            SetText(bs, 2, 1, "Revenue"); SetNum(bs, 2, 2, 100); SetFormula(bs, 2, 3, "=B2*$B$1", 30);
            baseWb.Sheets.Add(bs);
            var removedSh = new SheetSnapshot { Name = "OldTab", Index = 2 };
            SetNum(removedSh, 1, 1, 1);
            baseWb.Sheets.Add(removedSh);

            var revWb = new WorkbookSnapshot { WorkbookName = "R.xlsm", HasVbaProject = true, VbaProjectSha256 = "OVERSIZED" };
            var rs = new SheetSnapshot { Name = "Model", Index = 1 };
            // Inserted Row 1 (Title) AND Inserted Col A (Code): Rate moves to B2:C2, Revenue moves to B3:D3, formula becomes =C3*$C$2!
            SetText(rs, 1, 1, "Header");
            SetText(rs, 2, 2, "Rate"); SetNum(rs, 2, 3, 0.30);
            SetText(rs, 3, 2, "Revenue"); SetNum(rs, 3, 3, 100); SetFormula(rs, 3, 4, "=C3*$C$2", 30);
            revWb.Sheets.Add(rs);

            var diff = WorkbookDiffEngine.Compare(baseWb, revWb, 1e-9);
            // VBA OVERSIZED sentinel must NEVER report "Unchanged"!
            Assert.AreEqual("Unverified (Oversized)", diff.VbaStatus);
            // Removed sheet & VBA status counted in StructuralDiffs / TotalDifferences!
            Assert.IsTrue(diff.StructuralDiffs.Any(s => s.Contains("OldTab")));
            Assert.IsTrue(diff.TotalDifferences > 0);
            // Shifted $-absolute formula =C3*$C$2 must NOT be flagged as FormulaChanged!
            Assert.IsFalse(diff.CellDiffs.Any(d => d.RevisedAddress == "D3" && d.Kind == CellDiffKind.FormulaChanged));

            // 3. OLE2 encrypted file produces clear error message
            byte[] ole2 = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0, 0, 0, 0 };
            string oleErr = string.Empty;
            try { using (var ms = new MemoryStream(ole2)) OpenXmlWorkbookReader.ReadFromStream(ms, "Secret.xlsx"); }
            catch (Exception ex) { oleErr = ex.Message; }
            Assert.Contains("encrypted", oleErr);
        }

        [Test]
        public static void OpenXmlReaderResolvesOfficeDocumentWhenExtendedPropertiesAppearsFirstAndLiveCompareMaintainsParity()
        {
            string syntheticDir = Path.Combine(Path.GetTempPath(), "OkoTestModels");
            string syntheticRefPath = Path.Combine(syntheticDir, "Ref.xlsx");
            string syntheticRefUri = new Uri(syntheticRefPath).AbsoluteUri;
            string syntheticModelPath = Path.Combine(syntheticDir, "Model.xlsm");

            // 1. Real Excel 365 writes extended-properties ("docProps/app.xml") BEFORE officeDocument ("xl/workbook.xml") in _rels/.rels.
            // Both URIs contain "officeDocument", so DiscoverWorkbookPath MUST match the exact "/officeDocument" suffix!
            byte[] excel365Bytes;
            using (var ms = new MemoryStream())
            {
                using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
                {
                    WriteZipText(zip, "_rels/.rels",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties\" Target=\"docProps/app.xml\"/>" +
                        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/>" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                        "</Relationships>");
                    WriteZipText(zip, "docProps/app.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Properties/>");
                    WriteZipText(zip, "xl/workbook.xml",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                        "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                        "<sheets><sheet name=\"Model\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" +
                        "<definedNames>" +
                        "<definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">Model!$A$1:$C$5</definedName>" +
                        "<definedName name=\"TaxRate\">=Model!$B$1</definedName>" +
                        "</definedNames>" +
                        "</workbook>");
                    WriteZipText(zip, "xl/_rels/workbook.xml.rels",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink\" Target=\"externalLinks/externalLink1.xml\"/>" +
                        "</Relationships>");
                    WriteZipText(zip, "xl/externalLinks/externalLink1.xml",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?><externalLink xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"/>");
                    WriteZipText(zip, "xl/externalLinks/_rels/externalLink1.xml.rels",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath\" Target=\"" + syntheticRefUri + "\" TargetMode=\"External\"/>" +
                        "</Relationships>");
                    WriteZipText(zip, "xl/worksheets/sheet1.xml",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                        "<sheetData>" +
                        "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>Rate</t></is></c><c r=\"B1\"><v>0.3</v></c></row>" +
                        "<row r=\"2\"><c r=\"A2\" t=\"inlineStr\"><is><t>Tax</t></is></c><c r=\"B2\"><f>_xlfn.XLOOKUP(\"Rate\",A1:A1,B1:B1)*100</f><v>30</v></c></row>" +
                        "</sheetData></worksheet>");
                    WriteZipText(zip, "xl/vbaProject.bin", "MACRO-V1");
                }
                excel365Bytes = ms.ToArray();
            }

            WorkbookSnapshot fileSnap;
            using (var ms = new MemoryStream(excel365Bytes))
            {
                fileSnap = OpenXmlWorkbookReader.ReadFromStream(ms, "Model.xlsm");
            }
            fileSnap.FullPath = syntheticModelPath;

            Assert.AreEqual(1, fileSnap.Sheets.Count);
            Assert.AreEqual("Model", fileSnap.Sheets[0].Name);
            Assert.IsTrue(fileSnap.Sheets[0].TryGetCell(2, 2, out var fCell));
            Assert.AreEqual("=XLOOKUP(\"Rate\",A1:A1,B1:B1)*100", fCell.Formula);

            // 2. Identical live Excel COM snapshot (no _xlnm. prefix on Print_Area, Windows backslash ExternalLink, unhashed live VBA):
            // must produce 0 differences and transparent live VBA status (never "Unverified (Oversized)")!
            var liveSnap = new WorkbookSnapshot
            {
                WorkbookName = "Model.xlsm",
                FullPath = syntheticModelPath,
                IsLiveSession = true,
                HasVbaProject = true,
                VbaProjectSha256 = string.Empty
            };
            liveSnap.DefinedNames.Add(new DefinedNameSnapshot { Name = "Print_Area", ScopeSheet = "Model", RefersTo = "=Model!$A$1:$C$5", Visible = true });
            liveSnap.DefinedNames.Add(new DefinedNameSnapshot { Name = "TaxRate", ScopeSheet = string.Empty, RefersTo = "=Model!$B$1", Visible = true });
            liveSnap.ExternalLinkSources.Add(syntheticRefPath);
            var liveSheet = new SheetSnapshot { Name = "Model", Index = 1 };
            SetText(liveSheet, 1, 1, "Rate");
            SetNum(liveSheet, 1, 2, 0.3);
            SetText(liveSheet, 2, 1, "Tax");
            SetFormula(liveSheet, 2, 2, "=XLOOKUP(\"Rate\",A1:A1,B1:B1)*100", 30.0);
            liveSnap.Sheets.Add(liveSheet);

            var identicalDiff = WorkbookDiffEngine.Compare(fileSnap, liveSnap, 1e-9);
            Assert.AreEqual(0, identicalDiff.TotalDifferences);
            Assert.IsFalse(identicalDiff.BaselineIsLiveSession);
            Assert.IsTrue(identicalDiff.RevisedIsLiveSession);
            Assert.AreEqual("Present (Live — not hashed)", identicalDiff.VbaStatus);

            // 3. Simulate unsaved live edit in Excel (Rate 0.3 -> 0.35, Tax 30 -> 35) and compare in BOTH directions!
            SetNum(liveSheet, 1, 2, 0.35);
            SetFormula(liveSheet, 2, 2, "=XLOOKUP(\"Rate\",A1:A1,B1:B1)*100", 35.0);
            var liveRevDiff = WorkbookDiffEngine.Compare(fileSnap, liveSnap, 1e-9);
            Assert.AreEqual(2, liveRevDiff.TotalDifferences);
            Assert.IsTrue(liveRevDiff.CellDiffs.Any(d => d.RevisedAddress == "B1" && d.Kind == CellDiffKind.ValueChanged));
            Assert.IsTrue(liveRevDiff.CellDiffs.Any(d => d.RevisedAddress == "B2" && d.Kind == CellDiffKind.ValueChanged));

            var liveBaseDiff = WorkbookDiffEngine.Compare(liveSnap, fileSnap, 1e-9);
            Assert.AreEqual(2, liveBaseDiff.TotalDifferences);
            Assert.IsTrue(liveBaseDiff.BaselineIsLiveSession);
            Assert.IsFalse(liveBaseDiff.RevisedIsLiveSession);
        }

        [Test]
        public static void PathValidationAndLexicalExternalLinkNormalizationBlockUnsafePathsAndMatchUrls()
        {
            string localTemp = Path.Combine(Path.GetTempPath(), "OkoPathTest", "Model.xlsx");
            string quoted = "\"" + localTemp + "\"";
            Assert.AreEqual(Path.GetFullPath(localTemp), OpenXmlWorkbookReader.ValidateLocalWorkbookPath(quoted, requireWorkbookExtension: true));

            // Block device/pipe paths (both backslash and forward-slash variants), UNC/WebDAV, and DOS reserved names
            string[] blocked =
            {
                @"\\?\C:\Temp\a.xlsx",
                "//?/C:/Temp/a.xlsx",
                @"\\.\pipe\oko",
                "//./pipe/oko",
                @"\??\C:\Temp\a.xlsx",
                @"\\attacker.example\share\model.xlsx",
                "//attacker.example/share/model.xlsx",
                Path.Combine(Path.GetTempPath(), "CON.xlsx"),
                Path.Combine(Path.GetTempPath(), "NUL", "model.xlsx")
            };
            foreach (string bad in blocked)
            {
                Assert.IsFalse(OpenXmlWorkbookReader.TryValidateLocalWorkbookPath(bad, requireWorkbookExtension: false, out _));
            }

            // Lexical external-link normalization via Compare: 4-slash UNC URI, %20 SharePoint URL, relative URL, and lexical .. collapse
            var linkBase = new WorkbookSnapshot { WorkbookName = "Book.xlsx", FullPath = "https://contoso.sharepoint.com/sites/fin/sub/Book.xlsx" };
            linkBase.ExternalLinkSources.Add("https://contoso.sharepoint.com/sites/fin/Q1%20Model.xlsx");
            linkBase.ExternalLinkSources.Add("../Shared/Ref%201.xlsx");
            linkBase.ExternalLinkSources.Add("file:////filesrv/finance/Model%20v1.xlsx");

            var linkRev = new WorkbookSnapshot { WorkbookName = "Book.xlsx", FullPath = "https://contoso.sharepoint.com/sites/fin/sub/Book.xlsx" };
            linkRev.ExternalLinkSources.Add("https://contoso.sharepoint.com/sites/fin/Q1 Model.xlsx");
            linkRev.ExternalLinkSources.Add("https://contoso.sharepoint.com/sites/fin/Shared/Ref 1.xlsx");
            linkRev.ExternalLinkSources.Add(@"\\filesrv\finance\Model v1.xlsx");

            var linkDiff = WorkbookDiffEngine.Compare(linkBase, linkRev, 1e-9);
            Assert.AreEqual(0, linkDiff.ExternalLinkDiffs.Count);

            // Relative Windows lexical .. collapse (no OS filesystem hit even on non-existent subfolders)
            var winBase = new WorkbookSnapshot { WorkbookName = "Book.xlsx", FullPath = Path.Combine(Path.GetTempPath(), "DirA", "SubB", "Book.xlsx") };
            winBase.ExternalLinkSources.Add(@"..\Ref.xlsx");
            var winRev = new WorkbookSnapshot { WorkbookName = "Book.xlsx", FullPath = Path.Combine(Path.GetTempPath(), "DirA", "SubB", "Book.xlsx") };
            winRev.ExternalLinkSources.Add(Path.Combine(Path.GetTempPath(), "DirA", "Ref.xlsx"));
            Assert.AreEqual(0, WorkbookDiffEngine.Compare(winBase, winRev, 1e-9).ExternalLinkDiffs.Count);
        }

        [Test]
        public static void OpenXmlReaderRejectsDuplicateOpcPartsAndDetectsVbaBehindDecoyRel()
        {
            // 1. Duplicate canonical OPC ZIP part (xl/workbook.xml + xl/./workbook.xml) must be rejected
            byte[] dupBytes;
            using (var ms = new MemoryStream())
            {
                using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
                {
                    WriteZipText(zip, "xl/workbook.xml", "<?xml version=\"1.0\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheets/></workbook>");
                    WriteZipText(zip, "xl/./workbook.xml", "<?xml version=\"1.0\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheets/></workbook>");
                }
                dupBytes = ms.ToArray();
            }
            string dupErr = string.Empty;
            try
            {
                using (var ms = new MemoryStream(dupBytes)) OpenXmlWorkbookReader.ReadFromStream(ms, "Dup.xlsx");
            }
            catch (Exception ex) { dupErr = ex.Message; }
            Assert.Contains("duplicate", dupErr);

            // 2. Decoy /vbaProject relationship pointing to xl/decoy.bin alongside xl/vbaProject.bin must throw (multiple VBA parts)
            byte[] decoyBytes;
            using (var ms = new MemoryStream())
            {
                using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
                {
                    WriteZipText(zip, "xl/workbook.xml",
                        "<?xml version=\"1.0\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets><sheet name=\"S1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
                    WriteZipText(zip, "xl/_rels/workbook.xml.rels",
                        "<?xml version=\"1.0\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                        "<Relationship Id=\"rId2\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"decoyVba.bin\"/>" +
                        "</Relationships>");
                    WriteZipText(zip, "xl/worksheets/sheet1.xml", "<?xml version=\"1.0\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData/></worksheet>");
                    WriteZipText(zip, "xl/decoyVba.bin", "DECOY");
                    WriteZipText(zip, "xl/vbaProject.bin", "REAL-MACRO");
                }
                decoyBytes = ms.ToArray();
            }
            string decoyErr = string.Empty;
            try
            {
                using (var ms = new MemoryStream(decoyBytes)) OpenXmlWorkbookReader.ReadFromStream(ms, "Decoy.xlsm");
            }
            catch (Exception ex) { decoyErr = ex.Message; }
            Assert.Contains("multiple distinct VBA", decoyErr);
        }

        [Test]
        public static void OpenXmlReaderHandlesDynamicArraySpillsChartSheetsDate1904AndBlankSharedStrings()
        {
            byte[] zipBytes;
            using (var ms = new MemoryStream())
            {
                using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
                {
                    WriteZipText(zip, "xl/workbook.xml",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                        "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                        "<workbookPr date1904=\"1\"/>" +
                        "<sheets>" +
                        "<sheet name=\"Model\" sheetId=\"1\" r:id=\"rId1\"/>" +
                        "<sheet name=\"Chart1\" sheetId=\"2\" r:id=\"rId2\"/>" +
                        "<sheet name=\"Summary\" sheetId=\"3\" r:id=\"rId3\"/>" +
                        "</sheets>" +
                        "<definedNames><definedName name=\"SummaryScoped\" localSheetId=\"2\">Summary!$A$1</definedName></definedNames>" +
                        "</workbook>");
                    WriteZipText(zip, "xl/_rels/workbook.xml.rels",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet\" Target=\"chartsheets/sheet1.xml\"/>" +
                        "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet2.xml\"/>" +
                        "</Relationships>");
                    WriteZipText(zip, "xl/metadata.xml",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                        "<metadata xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                        "<metadataTypes count=\"1\"><metadataType name=\"XLDAPR\"/></metadataTypes>" +
                        "<cellMetadata count=\"1\"><bk><rc t=\"1\" v=\"0\"/></bk></cellMetadata>" +
                        "</metadata>");
                    WriteZipText(zip, "xl/sharedStrings.xml",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                        "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" uniqueCount=\"2\"><si><t></t></si><si><t>Keep</t></si></sst>");
                    WriteZipText(zip, "xl/worksheets/sheet1.xml",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" +
                        "<row r=\"1\">" +
                        "<c r=\"A1\" cm=\"1\"><f t=\"array\" ref=\"A1:A3\">_xlfn.ANCHORARRAY(B1)</f><v>10</v></c>" +
                        "<c r=\"C1\"><f t=\"array\" ref=\"C1:C2\">SUM(B1:B2)</f><v>30</v></c>" +
                        "<c r=\"D1\"><f>_xlfn.SINGLE(B1:B3)</f><v>10</v></c>" +
                        "<c r=\"E1\" t=\"s\"><v>0</v></c>" +
                        "<c r=\"F1\" t=\"d\"><v>2024-01-01</v></c>" +
                        "</row>" +
                        "<row r=\"2\"><c r=\"A2\"><v>20</v></c><c r=\"C2\"><v>30</v></c></row>" +
                        "<row r=\"3\"><c r=\"A3\"><v>30</v></c></row>" +
                        "</sheetData></worksheet>");
                    WriteZipText(zip, "xl/worksheets/sheet2.xml",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\"><c r=\"A1\"><v>99</v></c></row></sheetData></worksheet>");
                    WriteZipText(zip, "xl/chartsheets/sheet1.xml", "<?xml version=\"1.0\"?><chartsheet/>");
                }
                zipBytes = ms.ToArray();
            }

            WorkbookSnapshot snap;
            using (var ms = new MemoryStream(zipBytes))
            {
                snap = OpenXmlWorkbookReader.ReadFromStream(ms, "M365.xlsx");
            }

            Assert.IsTrue(snap.IsDate1904);
            Assert.AreEqual(2, snap.Sheets.Count); // Chart1 excluded!
            Assert.AreEqual("Model", snap.Sheets[0].Name);
            Assert.AreEqual("Summary", snap.Sheets[1].Name);
            Assert.AreEqual("Summary", snap.DefinedNames[0].ScopeSheet);

            var model = snap.Sheets[0];
            Assert.IsTrue(model.TryGetCell(1, 1, out var a1) && a1.Formula == "=B1#");
            Assert.IsTrue(model.TryGetCell(2, 1, out var a2) && !a2.HasFormula && a2.NumericValue == 20.0); // Dynamic array spill stays constant!
            Assert.IsTrue(model.TryGetCell(3, 1, out var a3) && !a3.HasFormula && a3.NumericValue == 30.0);
            Assert.IsTrue(model.TryGetCell(1, 3, out var c1) && c1.HasFormula);
            Assert.IsTrue(model.TryGetCell(2, 3, out var c2) && c2.HasFormula); // Legacy CSE still propagates!
            Assert.IsTrue(model.TryGetCell(1, 4, out var d1) && d1.Formula == "=@B1:B3");
            Assert.IsFalse(model.TryGetCell(1, 5, out _)); // Blank shared string dropped!
            Assert.IsTrue(model.TryGetCell(1, 6, out var f1) && Math.Abs(f1.NumericValue.Value - (new DateTime(2024, 1, 1).ToOADate() - 1462.0)) < 1e-6);

            // Comparing date1904=true vs date1904=false must surface a Structural diff
            var book1900 = new WorkbookSnapshot { WorkbookName = "M365_1900.xlsx", IsDate1904 = false };
            var dateDiff = WorkbookDiffEngine.Compare(snap, book1900, 1e-9);
            Assert.IsTrue(dateDiff.StructuralDiffs.Any(s => s.Contains("Date System")));
        }

        [Test]
        public static void DiffEngineHandlesExternalLinkCanonicalizationQuotedSheetsMyersFastPathAndInsertedRowRepointing()
        {
            // 1. External link index [1] in Open XML matches [Ref.xlsx] in live Excel, plus quoted sheet and Table1[Client's Revenue] apostrophe parity!
            string refPath = Path.Combine(Path.GetTempPath(), "Ref.xlsx");
            var wbFile = new WorkbookSnapshot { WorkbookName = "Book.xlsx" };
            wbFile.ExternalLinkSources.Add(refPath);
            var sf = new SheetSnapshot { Name = "Calc", Index = 1 };
            SetFormula(sf, 1, 1, "=[1]Data!$A$1 + 'Calc'!$B$1 + SUM(Table1[Client's Revenue])", 100.0);
            wbFile.Sheets.Add(sf);

            var wbLive = new WorkbookSnapshot { WorkbookName = "Book.xlsx", IsLiveSession = true };
            wbLive.ExternalLinkSources.Add(refPath);
            var sl = new SheetSnapshot { Name = "Calc", Index = 1 };
            SetFormula(sl, 1, 1, "=[Ref.xlsx]Data!$A$1 + Calc!$B$1 + SUM(Table1[Client's Revenue])", 100.0);
            wbLive.Sheets.Add(sl);

            var parityDiff = WorkbookDiffEngine.Compare(wbFile, wbLive, 1e-9);
            Assert.AreEqual(0, parityDiff.TotalDifferences);

            // 2. Inserted-row repointing bug: inserting row 2 shifts old row 2 (=B2) to row 3 (=B3),
            //    so if revised row 3 STILL says =B2 (pointing at the inserted row!), diff MUST catch FormulaChanged!
            var baseRepoint = new WorkbookSnapshot { WorkbookName = "Base.xlsx" };
            var bs = new SheetSnapshot { Name = "S1", Index = 1 };
            SetText(bs, 1, 1, "Metric"); SetText(bs, 1, 2, "Input"); SetText(bs, 1, 3, "Calc");
            SetText(bs, 2, 1, "Rev");    SetNum(bs, 2, 2, 10);       SetFormula(bs, 2, 3, "=B2", 10);
            SetText(bs, 3, 1, "Cost");   SetNum(bs, 3, 2, 20);       SetFormula(bs, 3, 3, "=B3", 20);
            SetText(bs, 4, 1, "Tax");    SetNum(bs, 4, 2, 30);       SetFormula(bs, 4, 3, "=B4", 30);
            baseRepoint.Sheets.Add(bs);

            var revRepoint = new WorkbookSnapshot { WorkbookName = "Rev.xlsx" };
            var rs = new SheetSnapshot { Name = "S1", Index = 1 };
            SetText(rs, 1, 1, "Metric");  SetText(rs, 1, 2, "Input"); SetText(rs, 1, 3, "Calc");
            SetText(rs, 2, 1, "NewLine"); SetNum(rs, 2, 2, 999);      SetFormula(rs, 2, 3, "=B2", 999);
            SetText(rs, 3, 1, "Rev");     SetNum(rs, 3, 2, 10);       SetFormula(rs, 3, 3, "=B2", 999); // Wrongly points to B2 instead of shifted B3!
            SetText(rs, 4, 1, "Cost");    SetNum(rs, 4, 2, 20);       SetFormula(rs, 4, 3, "=B4", 20);
            SetText(rs, 5, 1, "Tax");     SetNum(rs, 5, 2, 30);       SetFormula(rs, 5, 3, "=B5", 30);
            revRepoint.Sheets.Add(rs);

            var repointDiff = WorkbookDiffEngine.Compare(baseRepoint, revRepoint, 1e-9);
            Assert.IsTrue(repointDiff.CellDiffs.Any(d => d.RevisedAddress == "C3" && d.Kind == CellDiffKind.FormulaChanged));

            // 3. Bounded Myers O((M+N)D) fast-path on 600-row sheet with 2 inserted rows (row 250), 1 deleted row (row 500), + 1 edited value (row 400)
            var wbLarge1 = new WorkbookSnapshot { WorkbookName = "L1.xlsx" };
            var wbLarge2 = new WorkbookSnapshot { WorkbookName = "L2.xlsx" };
            var sl1 = new SheetSnapshot { Name = "Big", Index = 1 };
            var sl2 = new SheetSnapshot { Name = "Big", Index = 1 };
            int r2 = 1;
            for (int r = 1; r <= 600; r++)
            {
                SetText(sl1, r, 1, "Item_" + r);
                SetNum(sl1, r, 2, r * 10.0);
                if (r == 250)
                {
                    SetText(sl2, r2, 1, "NEW_ROW_A"); SetNum(sl2, r2, 2, 1.0); r2++;
                    SetText(sl2, r2, 1, "NEW_ROW_B"); SetNum(sl2, r2, 2, 2.0); r2++;
                }
                if (r == 500) continue; // deleted row forces non-empty middle slice through TryMyersLcs!
                SetText(sl2, r2, 1, "Item_" + r);
                SetNum(sl2, r2, 2, r == 400 ? 99999.0 : r * 10.0);
                r2++;
            }
            wbLarge1.Sheets.Add(sl1);
            wbLarge2.Sheets.Add(sl2);

            var largeDiff = WorkbookDiffEngine.Compare(wbLarge1, wbLarge2, 1e-9);
            Assert.AreEqual(2, largeDiff.SheetSummaries[0].InsertedRows);
            Assert.AreEqual(1, largeDiff.SheetSummaries[0].DeletedRows);
            Assert.AreEqual(1, largeDiff.SheetSummaries[0].ValueChanges);
            Assert.IsTrue(largeDiff.CellDiffs.Any(d => d.BaselineAddress == "B400" && d.RevisedAddress == "B402" && d.Kind == CellDiffKind.ValueChanged));

            // 4. Zero tolerance (tolerance == 0) catches sub-1e-9 change and displays distinct G17 values
            var wbZero1 = new WorkbookSnapshot { WorkbookName = "Z1.xlsx" };
            var wbZero2 = new WorkbookSnapshot { WorkbookName = "Z2.xlsx" };
            var sz1 = new SheetSnapshot { Name = "S", Index = 1 };
            var sz2 = new SheetSnapshot { Name = "S", Index = 1 };
            SetNum(sz1, 1, 1, 100.0);
            SetNum(sz2, 1, 1, 100.000000000001);
            wbZero1.Sheets.Add(sz1);
            wbZero2.Sheets.Add(sz2);
            var zeroDiff = WorkbookDiffEngine.Compare(wbZero1, wbZero2, 0.0);
            Assert.AreEqual(1, zeroDiff.TotalDifferences);
            Assert.IsTrue(!string.Equals(zeroDiff.CellDiffs[0].BaselineValue, zeroDiff.CellDiffs[0].RevisedValue, StringComparison.Ordinal));
        }

        [Test]
        public static void OfflineHtmlExporterRedactsCrossSheetFormulasTargetingHiddenSheets()
        {
            var wb = new WorkbookSnapshot { WorkbookName = "Confidential.xlsx" };
            var sInputs = new SheetSnapshot { Name = "Inputs", Index = 1, Visibility = SheetVisibilityKind.Visible };
            SetNum(sInputs, 1, 1, 100);
            var sHidden = new SheetSnapshot { Name = "SalarySecret", Index = 2, Visibility = SheetVisibilityKind.VeryHidden };
            SetNum(sHidden, 1, 1, 250000);
            var sSummary = new SheetSnapshot { Name = "Summary", Index = 3, Visibility = SheetVisibilityKind.Visible };
            // Visible-to-visible edge (Inputs -> Summary) whose formula ALSO references VeryHidden SalarySecret!
            SetFormula(sSummary, 1, 1, "=Inputs!A1+SalarySecret!A1*1.1", 275100);
            wb.Sheets.Add(sInputs);
            wb.Sheets.Add(sHidden);
            wb.Sheets.Add(sSummary);

            var graph = DependencyGraphBuilder.Build(wb);
            string html = OfflineDependencyHtmlExporter.BuildHtml(graph, redactHiddenFormulas: true);
            Assert.IsFalse(html.Contains("SalarySecret!A1"));
            Assert.IsTrue(html.Contains("Formula redacted"));
            Assert.IsTrue(html.Contains("Summary"));
        }

        private static void SetNum(SheetSnapshot s, int r, int c, double val)
        {
            s.SetCell(new CellSnapshot
            {
                Row = r,
                Col = c,
                NumericValue = val,
                DisplayValue = val.ToString(System.Globalization.CultureInfo.InvariantCulture),
                ValueKind = CellValueKind.Number
            });
        }

        private static void SetText(SheetSnapshot s, int r, int c, string text)
        {
            s.SetCell(new CellSnapshot
            {
                Row = r,
                Col = c,
                DisplayValue = text,
                ValueKind = CellValueKind.Text
            });
        }

        private static void SetFormula(SheetSnapshot s, int r, int c, string formula, double val)
        {
            s.SetCell(new CellSnapshot
            {
                Row = r,
                Col = c,
                Formula = formula,
                FormulaR1C1 = ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1(formula, r, c),
                NumericValue = val,
                DisplayValue = val.ToString(System.Globalization.CultureInfo.InvariantCulture),
                ValueKind = CellValueKind.Number
            });
        }

        private static void SetFormulaError(SheetSnapshot s, int r, int c, string formula, string err)
        {
            s.SetCell(new CellSnapshot
            {
                Row = r,
                Col = c,
                Formula = formula,
                FormulaR1C1 = ExcelFormulaReferenceParser.ConvertA1FormulaToR1C1(formula, r, c),
                DisplayValue = err,
                ErrorText = err,
                ValueKind = CellValueKind.Error
            });
        }

        private static byte[] BuildSyntheticXlsx(
            string sheetRowsXml,
            string[] sharedStrings,
            string definedNameRefersTo,
            string vbaPayload,
            bool injectDtd = false,
            bool phoneticOnFirstString = false)
        {
            using (var ms = new MemoryStream())
            {
                using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
                {
                    string dtd = injectDtd ? "<!DOCTYPE workbook [ <!ENTITY xxe \"boom\"> ]>" : string.Empty;
                    WriteZipText(zip, "xl/workbook.xml",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" + dtd +
                        "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                        "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" +
                        "<definedNames><definedName name=\"RevInput\">" + definedNameRefersTo + "</definedName></definedNames>" +
                        "</workbook>");
                    WriteZipText(zip, "xl/_rels/workbook.xml.rels",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                        "</Relationships>");

                    var sst = new StringBuilder();
                    sst.Append("<?xml version=\"1.0\" encoding=\"UTF-8\"?><sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
                    for (int si = 0; si < sharedStrings.Length; si++)
                    {
                        string str = sharedStrings[si];
                        if (si == 0 && phoneticOnFirstString)
                        {
                            sst.Append("<si><t>").Append(str).Append("</t><rPh sb=\"0\" eb=\"5\"><t>PHONETIC</t></rPh></si>");
                        }
                        else
                        {
                            sst.Append("<si><t>").Append(str).Append("</t></si>");
                        }
                    }
                    sst.Append("</sst>");
                    WriteZipText(zip, "xl/sharedStrings.xml", sst.ToString());

                    WriteZipText(zip, "xl/worksheets/sheet1.xml",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                        "<sheetData>" + sheetRowsXml + "</sheetData>" +
                        "</worksheet>");

                    if (vbaPayload != null)
                    {
                        WriteZipText(zip, "xl/vbaProject.bin", vbaPayload);
                    }
                }
                return ms.ToArray();
            }
        }

        private static void WriteZipText(ZipArchive zip, string path, string text)
        {
            var entry = zip.CreateEntry(path);
            using (var sw = new StreamWriter(entry.Open(), new UTF8Encoding(false)))
            {
                sw.Write(text);
            }
        }
    }
}
