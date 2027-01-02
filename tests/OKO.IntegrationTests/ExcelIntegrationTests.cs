using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;

namespace OKO.IntegrationTests
{
    internal static class ExcelIntegrationTests
    {
        public static void Run(IntegrationContext ctx)
        {
            Type excelType = Type.GetTypeFromProgID("Excel.Application");
            if (excelType == null)
            {
                ctx.Skip("Excel", "Desktop Excel host", "Excel.Application ProgID not registered on this machine.");
                return;
            }

            dynamic app = null;
            try
            {
                app = Activator.CreateInstance(excelType);
                app.Visible = false;
                app.DisplayAlerts = false;
                RunWorkbookTests(ctx, app);
            }
            catch (Exception ex)
            {
                ctx.Fail("Excel", "Unhandled exception during Excel integration test", ex.Message);
            }
            finally
            {
                // Release all child COM objects (Workbook/Worksheet/Range/COMAddIn) BEFORE calling app.Quit()!
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                try { if (app != null) app.Quit(); } catch { }
                try { if (app != null && Marshal.IsComObject(app)) Marshal.FinalReleaseComObject(app); } catch { }
                app = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                System.Threading.Thread.Sleep(800);
            }
        }

        private static void RunWorkbookTests(IntegrationContext ctx, dynamic app)
        {
            dynamic wb = null;
            dynamic addInEntry = null;
            dynamic addInObj = null;
            try
            {
                // 1. Verify COM Add-in loaded natively and exposes Ribbon XML
                if (ctx.DirectOffice) addInObj = ctx.CreateDirectAddIn("Excel", (object)app);
                else
                foreach (dynamic ca in app.COMAddIns)
                {
                    if (string.Equals(Convert.ToString(ca.ProgId), "OKO.ExcelAddIn", StringComparison.OrdinalIgnoreCase))
                    {
                        ctx.Check("Excel", "COM Add-in loads on startup", Convert.ToBoolean(ca.Connect), "COMAddIn.Connect was false.");
                        addInEntry = ca;
                        addInObj = ca.Object;
                        break;
                    }
                }
                if (addInObj == null)
                {
                    ctx.Fail("Excel", "COM Add-in bridge", "OKO.ExcelAddIn not found or Object null.");
                    return;
                }

                string xml = Convert.ToString(addInObj.GetRibbonXml());
                IntegrationContext.ValidateRibbonXml(xml);
                bool hasAll9Menus = xml.Contains("ContextMenuCell") && xml.Contains("ContextMenuCellLayout") &&
                    xml.Contains("ContextMenuRow") && xml.Contains("ContextMenuRowLayout") &&
                    xml.Contains("ContextMenuColumn") && xml.Contains("ContextMenuColumnLayout") &&
                    xml.Contains("ContextMenuListRange") && xml.Contains("ContextMenuListRangeLayout") &&
                    xml.Contains("ContextMenuPivotTable");
                ctx.Check("Excel", "Ribbon XML valid with 9 contextMenus, Suffix case/spacing, Import Names, Home insertAfterMso, keytips, and Wrap Text / First Sheet removed",
                    hasAll9Menus && xml.Contains("btnImportNames") && xml.Contains("insertAfterMso=\"GroupNumber\"") && xml.Contains("keytip=\"OK\"") &&
                    xml.Contains("GetBrandProfileVisible") && xml.Contains("SuffixCase") && xml.Contains("SuffixSpacing") &&
                    !xml.Contains("FirstSheet") && !xml.Contains("btnWrapText") && !xml.Contains("homeWrapText") && !xml.Contains("FullRightClick"),
                    "Missing expected context menus/suffix/import controls, or unexpected Wrap Text / First Sheet / FullRightClick controls.",
                    $"{xml.Length} chars");

                VerifyLegacyStyles(ctx, app, addInObj);
                VerifyFinanceSilentNative(ctx, app, addInObj);
                VerifyImportNamesWorkflow(ctx, app, addInObj);
                wb = app.Workbooks.Add();
                dynamic ws = wb.Worksheets[1];
                ws.Name = "O'Brien Summary";

                // Capture untouched fresh-workbook built-in style defaults BEFORE LoadModelStyles overwrites overlapping built-ins
                string defaultTitleFont = Convert.ToString(wb.Styles["Title"].Font.Name);
                double defaultTitleSize = Convert.ToDouble(wb.Styles["Title"].Font.Size);
                bool defaultTitleIncPat = Convert.ToBoolean(wb.Styles["Title"].IncludePatterns);
                bool defaultH1IncPat = Convert.ToBoolean(wb.Styles["Heading 1"].IncludePatterns);

                // Add a pre-existing custom style to prove preservation!
                dynamic customStyle = wb.Styles.Add("PreExisting_Custom");
                customStyle.Font.Italic = true;

                // 2. Load 27 _ Model Styles & verify preservation of value, formula, number format, alignment, and custom style
                ws.Range["B2"].Formula = "=1000000";
                ws.Range["B2"].NumberFormat = "$#,##0.00";
                ws.Range["B2"].HorizontalAlignment = -4152; // xlRight

                string r1 = Convert.ToString(addInObj.InvokeCommand("LoadModelStyles", ""));
                ctx.Check("Excel", "Load 27 _ Model Styles",
                    r1 == "OK" && HasStyle(wb, "_H1") && HasStyle(wb, "_Input") && HasStyle(wb, "_Note") && HasStyle(wb, "_Explanatory") && HasStyle(wb, "_WIP") && HasStyle(wb, "PreExisting_Custom"),
                    $"Result={r1}");
                foreach (var spec in OKO.Core.Excel.ModelStyleCatalog.All)
                {
                    dynamic sample = ws.Range["L1"];
                    sample.Style = spec.CompactName;
                    bool matches = Convert.ToString(sample.Font.Name) == Convert.ToString(wb.Styles["Normal"].Font.Name) &&
                        Math.Abs(Convert.ToDouble(sample.Font.Size) - Math.Max(6, Convert.ToDouble(wb.Styles["Normal"].Font.Size) + spec.SizeOffsetPt)) < 0.01;
                    var borders = new[] { spec.LeftBorder, spec.TopBorder, spec.BottomBorder, spec.RightBorder };
                    for (int edge = 0; edge < 4; edge++)
                    {
                        int actualLine = Convert.ToInt32(sample.Borders[edge + 7].LineStyle);
                        var border = borders[edge];
                        int expectedLine = border == OKO.Core.Excel.BorderEdgeStyle.None ? -4142 :
                            border == OKO.Core.Excel.BorderEdgeStyle.Double ? -4119 :
                            border == OKO.Core.Excel.BorderEdgeStyle.DottedThin ? -4118 :
                            border == OKO.Core.Excel.BorderEdgeStyle.DashedThin ? -4115 : 1;
                        matches &= actualLine == expectedLine;
                    }
                    ctx.Check("Excel", "Model font and four cell borders: " + spec.CompactName, matches, "Resulting cell does not match its style specification.");
                }

                ws.Range["B2"].Select();
                addInObj.InvokeCommand("ApplyModelRole", "Input");
                ctx.Check("Excel", "Apply _Input preserves formula, number format, and alignment",
                    Convert.ToString(ws.Range["B2"].Formula) == "=1000000" &&
                    Convert.ToString(ws.Range["B2"].NumberFormat) == "$#,##0.00" &&
                    Convert.ToInt32(ws.Range["B2"].HorizontalAlignment) == -4152,
                    $"Formula={ws.Range["B2"].Formula}, NumFmt={ws.Range["B2"].NumberFormat}, HAlign={ws.Range["B2"].HorizontalAlignment}");

                // 3. Load 26 __ Finance Styles & verify __ style modifies number format ONLY
                string rFin = Convert.ToString(addInObj.InvokeCommand("LoadFinanceStyles", ""));
                ctx.Check("Excel", "Load 26 __ Finance Styles",
                    rFin == "OK" && HasStyle(wb, "__YYYY-MM-DD") && HasStyle(wb, "__0.0m") && HasStyle(wb, "__0.00 bps") && HasStyle(wb, "__DR 0.00 CR (0.00)"),
                    $"Result={rFin}");

                // Read Excel's actual alphabetic collection, not a .NET surrogate comparer.
                var suiteNames = new List<string>();
                foreach (dynamic loadedStyle in wb.Styles)
                {
                    string name = Convert.ToString(loadedStyle.Name);
                    if (OKO.Core.Excel.FinanceStyleCatalog.FindByName(name) != null ||
                        OKO.Core.Excel.ModelStyleCatalog.All.Any(d => d.CompactName == name)) suiteNames.Add(name);
                }
                ctx.Check("Excel", "Native style ordering: all 26 financial formats before all 27 model styles",
                    suiteNames.Count == 53 && suiteNames.Take(26).All(n => n.StartsWith("__", StringComparison.Ordinal)) &&
                    suiteNames.Skip(26).All(n => n.StartsWith("_", StringComparison.Ordinal) && !n.StartsWith("__", StringComparison.Ordinal)),
                    string.Join(", ", suiteNames));

                int fontColorBefore = Convert.ToInt32(ws.Range["B2"].Font.Color);
                ws.Range["B2"].Style = "__0.0m";
                ctx.Check("Excel", "__ finance style changes only number format (preserves model font color)",
                    Convert.ToString(ws.Range["B2"].NumberFormat).Contains("\"m\"") && Convert.ToInt32(ws.Range["B2"].Font.Color) == fontColorBefore,
                    $"NumFmt={ws.Range["B2"].NumberFormat}");

                // 4. Number-format scaling cycle + Suffix Case/Spacing toggles
                ws.Range["C2"].Value2 = 1000000.0;
                ws.Range["C2"].NumberFormat = "#,##0.00_);(#,##0.00);\"-\"_);@_)";
                ws.Range["C2"].Select();
                addInObj.InvokeCommand("Format", "ScaleMillions");
                string fmtM1 = Convert.ToString(ws.Range["C2"].NumberFormat);
                addInObj.InvokeCommand("Format", "SuffixCase");
                string fmtM1Upper = Convert.ToString(ws.Range["C2"].NumberFormat);
                addInObj.InvokeCommand("Format", "SuffixSpacing");
                string fmtM1Spaced = Convert.ToString(ws.Range["C2"].NumberFormat);
                addInObj.InvokeCommand("Format", "ScaleMillions");
                string fmtM2 = Convert.ToString(ws.Range["C2"].NumberFormat);
                addInObj.InvokeCommand("Format", "ScaleMillions");
                string fmtM3 = Convert.ToString(ws.Range["C2"].NumberFormat);
                ctx.Check("Excel", "Millions scale 3-step cycle + Suffix Case/Spacing toggles",
                    fmtM1.Contains(",,\"m\"") && fmtM1Upper.Contains(",,\"M\"") && fmtM1Spaced.Contains(",,\" M\"") &&
                    fmtM2.Contains(",,") && !fmtM2.Contains("\"M\"") && !fmtM3.Contains(",,"),
                    $"Step1={fmtM1} | Upper={fmtM1Upper} | Spaced={fmtM1Spaced} | Step2={fmtM2} | Step3={fmtM3}");

                // 4b. Billions 4-step cycle (b -> bn -> hidden suffix -> unscaled) + case/spacing on bn
                ws.Range["C2"].Value2 = 2500000000.0;
                ws.Range["C2"].NumberFormat = "#,##0.00_);(#,##0.00);\"-\"_);@_)";
                ws.Range["C2"].Select();
                addInObj.InvokeCommand("Format", "ScaleBillions");
                string fmtB1 = Convert.ToString(ws.Range["C2"].NumberFormat);
                addInObj.InvokeCommand("Format", "ScaleBillions");
                string fmtB2 = Convert.ToString(ws.Range["C2"].NumberFormat);
                addInObj.InvokeCommand("Format", "SuffixCase");
                string fmtB2Upper = Convert.ToString(ws.Range["C2"].NumberFormat);
                addInObj.InvokeCommand("Format", "ScaleBillions");
                string fmtB3 = Convert.ToString(ws.Range["C2"].NumberFormat);
                addInObj.InvokeCommand("Format", "ScaleBillions");
                string fmtB4 = Convert.ToString(ws.Range["C2"].NumberFormat);
                ctx.Check("Excel", "Billions scale 4-step cycle (b -> bn -> no suffix -> unscaled) + Suffix Case on bn",
                    fmtB1.Contains(",,,\"b\"") && fmtB2.Contains(",,,\"bn\"") && fmtB2Upper.Contains(",,,\"BN\"") &&
                    fmtB3.Contains(",,,") && !fmtB3.Contains("\"BN\"") && !fmtB3.Contains("\"bn\"") && !fmtB4.Contains(",,,"),
                    $"Step1={fmtB1} | Step2={fmtB2} | Upper={fmtB2Upper} | Step3={fmtB3} | Step4={fmtB4}");

                // 5. Decimals mixed starts at 2 and preserves custom multi-section tokens
                ws.Range["D2"].Value2 = 123.45;
                ws.Range["D2"].NumberFormat = "[Blue]$#,##0;[Red]($#,##0);\"nil\";\"Txt: \"@";
                ws.Range["D3"].Value2 = 67.89;
                ws.Range["D3"].NumberFormat = "#,##0.00";
                ws.Range["D2:D3"].Select();
                addInObj.InvokeCommand("Format", "Decimals");
                ctx.Check("Excel", "Mixed precision starts at 2 dp and preserves custom sections",
                    Convert.ToString(ws.Range["D2"].NumberFormat) == "[Blue]$#,##0.00;[Red]($#,##0.00);\"nil\";\"Txt: \"@",
                    $"Actual D2={ws.Range["D2"].NumberFormat}");

                // 6. Excel Table Column scope applies across filtered data body excluding header
                ws.Range["F1"].Value2 = "Category";
                ws.Range["G1"].Value2 = "Amount";
                ws.Range["F2"].Value2 = "Alpha"; ws.Range["G2"].Value2 = 1000.0;
                ws.Range["F3"].Value2 = "Beta";  ws.Range["G3"].Value2 = 2000.0;
                ws.Range["F4"].Value2 = "Alpha"; ws.Range["G4"].Value2 = 3000.0;
                dynamic lo = ws.ListObjects.Add(1, ws.Range["F1:G4"], Type.Missing, 1);
                lo.Range.AutoFilter(1, "Alpha"); // Filter hides Beta row (G3)!
                ws.Range["G2"].Select();
                addInObj.InvokeCommand("SetScope", "TableColumn");
                addInObj.InvokeCommand("Format", "Currency2Dp");
                addInObj.InvokeCommand("SetScope", "Selection");
                ctx.Check("Excel", "Table Column scope formats filtered data body and preserves header",
                    Convert.ToString(ws.Range["G3"].NumberFormat).Contains("$") && Convert.ToString(ws.Range["G1"].NumberFormat) == "General",
                    $"G3={ws.Range["G3"].NumberFormat}, Header G1={ws.Range["G1"].NumberFormat}, Note={addInObj.GetLastNotification()}");

                // 7. Install all 29 defined names and evaluate live Excel formulas!
                string rNames = Convert.ToString(addInObj.InvokeCommand("InstallAll29NamesDirect", ""));
                string noteAfterNames = Convert.ToString(addInObj.GetLastNotification());
                ctx.Check("Excel", "Install 29 workbook names", rNames == "OK" && !noteAfterNames.Contains("[ERROR]"),
                    $"Names={rNames} ({noteAfterNames})");

                // Evaluate key live formulas in Excel's real calculation engine!
                ws.Range["A10"].Formula2 = "=_BasisPoint";
                ws.Range["A11"].Formula2 = "=OKO_Tax_Amount(110, 0.1)";
                ws.Range["A12"].Formula2 = "=OKO_SafeDivide(10, 0, \"DIV0\")";
                ws.Range["A13"].Formula2 = "=OKO_ETR(30, 100)";
                ws.Range["A14"].Formula2 = "=OKO_ETR(30, -50, \"Tax Loss\")";
                ws.Range["A15"].Formula2 = "=OKO_Format_Initials(\"  alex   rivera \")";
                ws.Range["A16"].Formula2 = "=OKO_TestThreshold(100, 0, 50, 0.1, \"DIFF\", \"ANY\")"; // Conclusive TRUE via amount test even though pct is from-zero!
                ws.Range["A17"].Formula2 = "=OKO_TestThreshold(100, 0, 500, 0.1, \"DIFF\", \"BOTH\")"; // Conclusive FALSE via amount test!
                ws.Range["A18"].Formula2 = "=OKO_SignificantMovement(100, 0, 50, 0.1, \"DIFF\", \"PERCENT\")"; // Indeterminate -> Review: from zero!
                ws.Range["A20"].Value2 = "Widget * Special";
                ws.Range["B20"].Value2 = "MatchedLiteralWildcard";
                ws.Range["A21"].Formula2 = "=OKO_SearchContains(\"*\", A20:A20, B20:B20)"; // Wildcard treated literally!
                ws.Range["A22"].Formula2 = "=OKO_Percent_Change(100, 0)";
                ws.Range["A23"].Formula2 = "=OKO_Percent_Change(0, 100)";
                ws.Range["A24"].Formula2 = "=OKO_Narrative_Analysis(120, 100, 50, 0.1)"; // ALL/ANY passes -> returns OKO_Percent_Change = 0.2
                ws.Range["A25"].Formula2 = "=OKO_Narrative_Movement(\"Revenue\", 100, 100, 50, 0.1)"; // Equal -> Immaterial unchanged
                ws.Range["A26"].Formula2 = "=OKO_Check(\"bad\", 100, 0)"; // Text input -> TEXT
                // Historical series for 6-param OKO_Forecast_WithinETSCI / DepartsFromETS
                ws.Range["H2"].Value2 = 100.0; ws.Range["H3"].Value2 = 105.0; ws.Range["H4"].Value2 = 110.0; ws.Range["H5"].Value2 = 115.0; ws.Range["H6"].Value2 = 120.0;
                ws.Range["I2"].Value2 = 2021; ws.Range["I3"].Value2 = 2022; ws.Range["I4"].Value2 = 2023; ws.Range["I5"].Value2 = 2024; ws.Range["I6"].Value2 = 2025;
                ws.Range["A27"].Formula2 = "=OKO_Forecast_WithinETSCI(2026, 125, 125, H2:H6, I2:I6, 0)";
                ws.Range["A28"].Formula2 = "=OKO_Forecast_DepartsFromETS(2026, 500, 125, H2:H6, I2:I6, 0)";
                app.CalculateFullRebuild();

                ctx.Check("Excel", "Live Excel LAMBDA evaluation: _BasisPoint & OKO_Tax_Amount(110,10%)=10",
                    Math.Abs(Convert.ToDouble(ws.Range["A10"].Value2) - 10000.0) < 1e-6 &&
                    Math.Abs(Convert.ToDouble(ws.Range["A11"].Value2) - 10.0) < 1e-6,
                    $"A10={ws.Range["A10"].Value2}, A11={ws.Range["A11"].Value2}");

                ctx.Check("Excel", "Live Excel LAMBDA evaluation: SafeDivide, ETR, Initials, SearchContains literal wildcard",
                    Convert.ToString(ws.Range["A12"].Value2) == "DIV0" &&
                    Math.Abs(Convert.ToDouble(ws.Range["A13"].Value2) - 0.3) < 1e-6 &&
                    Convert.ToString(ws.Range["A14"].Value2) == "Tax Loss" &&
                    Convert.ToString(ws.Range["A15"].Value2) == "AR" &&
                    Convert.ToString(ws.Range["A21"].Value2) == "MatchedLiteralWildcard",
                    $"A12={ws.Range["A12"].Value2}, A13={ws.Range["A13"].Value2}, A14={ws.Range["A14"].Value2}, A15={ws.Range["A15"].Value2}, A21={ws.Range["A21"].Value2}");

                ctx.Check("Excel", "Live Excel LAMBDA evaluation: Materiality, Narrative, & 6-param ETS Forecast",
                    Convert.ToBoolean(ws.Range["A16"].Value2) == true &&
                    Convert.ToBoolean(ws.Range["A17"].Value2) == false &&
                    Convert.ToString(ws.Range["A18"].Value2) == "Review: from zero" &&
                    Convert.ToString(ws.Range["A22"].Value2) == "Positive from Zero" &&
                    Convert.ToString(ws.Range["A23"].Value2) == "Zero from Positive" &&
                    Math.Abs(Convert.ToDouble(ws.Range["A24"].Value2) - 0.2) < 1e-6 &&
                    Convert.ToString(ws.Range["A25"].Value2).Contains("Immaterial: Revenue was unchanged at 100.0") &&
                    Convert.ToString(ws.Range["A26"].Value2) == "TEXT" &&
                    Convert.ToBoolean(ws.Range["A27"].Value2) == true &&
                    Convert.ToBoolean(ws.Range["A28"].Value2) == true,
                    $"A16={ws.Range["A16"].Value2}, A17={ws.Range["A17"].Value2}, A18={ws.Range["A18"].Value2}, A24={ws.Range["A24"].Value2}, A25={ws.Range["A25"].Value2}, A26={ws.Range["A26"].Value2}, A27={ws.Range["A27"].Value2}, A28={ws.Range["A28"].Value2}");

                // 7a. Show Names 8-column report & First Sheet navigation
                RunLibraryContractTests(ctx, app, wb, ws);

                // Recovery metadata must exist before changes, Title & Heading 1 must enable IncludePatterns for solid dark fill, and underline-only edits must be detected.
                if (!HasStyle(wb, "Hyperlink")) wb.Styles.Add("Hyperlink");
                addInObj.InvokeCommand("ToggleProfileQuickStyles", "true");
                string quickStyleNotice = Convert.ToString(addInObj.GetLastNotification());
                bool profiledTitleHasFill = Convert.ToBoolean(wb.Styles["Title"].IncludePatterns) && Convert.ToInt32(wb.Styles["Title"].Interior.Pattern) == 1 &&
                    Convert.ToInt32(wb.Styles["Title"].Interior.Color) != Convert.ToInt32(wb.Styles["Title"].Font.Color);
                bool profiledH1HasFill = Convert.ToBoolean(wb.Styles["Heading 1"].IncludePatterns) && Convert.ToInt32(wb.Styles["Heading 1"].Interior.Pattern) == 1 &&
                    Convert.ToInt32(wb.Styles["Heading 1"].Interior.Color) != Convert.ToInt32(wb.Styles["Heading 1"].Font.Color);
                int backupParts = Convert.ToInt32(wb.CustomXMLParts.Count);
                wb.Styles["Hyperlink"].Font.Underline = -4142;
                addInObj.InvokeCommand("ToggleProfileQuickStyles", "false");
                ctx.Check("Excel", "D5 profile backup, Title/Heading 1 solid fill (IncludePatterns), and fresh-default reset verified",
                    !quickStyleNotice.Contains("[ERROR]") && profiledTitleHasFill && profiledH1HasFill &&
                    backupParts > 0 && Convert.ToInt32(wb.CustomXMLParts.Count) < backupParts &&
                    Convert.ToString(addInObj.GetLastNotification()).Contains("modified since") &&
                    Convert.ToBoolean(wb.Styles["Title"].IncludePatterns) == defaultTitleIncPat &&
                    Convert.ToBoolean(wb.Styles["Heading 1"].IncludePatterns) == defaultH1IncPat &&
                    Convert.ToString(wb.Styles["Title"].Font.Name) == defaultTitleFont && Math.Abs(Convert.ToDouble(wb.Styles["Title"].Font.Size) - defaultTitleSize) < 0.01,
                    $"Apply={quickStyleNotice}; TitleFill={profiledTitleHasFill}; H1Fill={profiledH1HasFill}; Reset={addInObj.GetLastNotification()}");

                addInObj.InvokeCommand("Lambda", "ShowNames");
                dynamic namesWs = wb.Worksheets["OKO_Defined_Names"];
                string h1 = Convert.ToString(namesWs.Cells[1, 1].Value2);
                string h2 = Convert.ToString(namesWs.Cells[1, 2].Value2);
                string h6 = Convert.ToString(namesWs.Cells[1, 6].Value2);
                string h8 = Convert.ToString(namesWs.Cells[1, 8].Value2);
                ws.Activate();
                ctx.Check("Excel", "Show Names emits 8-column audit sheet",
                    h1 == "Name" && h2 == "Value" && h6 == "Installation Status" && h8 == "Used By",
                    $"Headers=({h1},{h2},{h6},{h8})");

                // 7b. Native Excel IconSetCondition (Flags) and 3-stop ColorScale 5-step cycles (+Green/-Red -> +Green/-Green -> +Red/-Red -> +Red/-Green -> Off -> wrap)
                ws.Range["E2"].Value2 = 0.12;  // +12% (verifies fractional > 0 values receive flag & green shading)
                ws.Range["E3"].Value2 = 0.0;   // 0 (no flag & white fill)
                ws.Range["E4"].Value2 = -0.08; // -8% (verifies fractional < 0 values receive flag & red shading)
                ws.Range["E5"].Value2 = "Positive from Zero";
                ws.Range["E2:E5"].Select();

                var expectedIconPairs = new[]
                {
                    Tuple.Create(19, 21), // Step 1: +Green / -Red
                    Tuple.Create(19, 19), // Step 2: +Green / -Green
                    Tuple.Create(21, 21), // Step 3: +Red   / -Red
                    Tuple.Create(21, 19)  // Step 4: +Red   / -Green
                };
                bool flagsCycleOk = true;
                string flagsDiag = "";
                for (int step = 0; step < 4; step++)
                {
                    addInObj.InvokeCommand("Conditional", "Flags");
                    int foundPos = 0, foundNeg = 0, foundNoIcon = 0, op2 = 0, op3 = 0;
                    double val2 = -999, val3 = -999;
                    for (int fcIdx = 1; fcIdx <= Convert.ToInt32(ws.Range["E2:E5"].FormatConditions.Count); fcIdx++)
                    {
                        dynamic fc = ws.Range["E2:E5"].FormatConditions[fcIdx];
                        if (Convert.ToInt32(fc.Type) == 6) // xlIconSets
                        {
                            foundNeg = Convert.ToInt32(fc.IconCriteria[1].Icon);
                            foundNoIcon = Convert.ToInt32(fc.IconCriteria[2].Icon);
                            op2 = Convert.ToInt32(fc.IconCriteria[2].Operator);
                            val2 = Convert.ToDouble(fc.IconCriteria[2].Value);
                            foundPos = Convert.ToInt32(fc.IconCriteria[3].Icon);
                            op3 = Convert.ToInt32(fc.IconCriteria[3].Operator);
                            val3 = Convert.ToDouble(fc.IconCriteria[3].Value);
                        }
                    }
                    bool stepMatch = foundPos == expectedIconPairs[step].Item1 &&
                                     foundNeg == expectedIconPairs[step].Item2 &&
                                     foundNoIcon == -1 && op2 == 7 && Math.Abs(val2) < 1e-9 &&
                                     op3 == 5 && Math.Abs(val3) < 1e-9;
                    flagsCycleOk &= stepMatch;
                    flagsDiag += $"S{step + 1}({foundPos}/{foundNeg},op={op2}/{op3},v={val2}/{val3}) ";
                }
                // Step 5 clears IconSet; Step 6 wraps back to Step 1 (+Green / -Red)
                addInObj.InvokeCommand("Conditional", "Flags");
                int iconRulesAfterClear = 0;
                for (int fcIdx = 1; fcIdx <= Convert.ToInt32(ws.Range["E2:E5"].FormatConditions.Count); fcIdx++)
                    if (Convert.ToInt32(ws.Range["E2:E5"].FormatConditions[fcIdx].Type) == 6) iconRulesAfterClear++;
                addInObj.InvokeCommand("Conditional", "Flags");
                int wrapPosIcon = 0, wrapNegIcon = 0;
                for (int fcIdx = 1; fcIdx <= Convert.ToInt32(ws.Range["E2:E5"].FormatConditions.Count); fcIdx++)
                {
                    dynamic fc = ws.Range["E2:E5"].FormatConditions[fcIdx];
                    if (Convert.ToInt32(fc.Type) == 6)
                    {
                        wrapNegIcon = Convert.ToInt32(fc.IconCriteria[1].Icon);
                        wrapPosIcon = Convert.ToInt32(fc.IconCriteria[3].Icon);
                    }
                }
                flagsCycleOk &= (iconRulesAfterClear == 0 && wrapPosIcon == 19 && wrapNegIcon == 21);
                ctx.Check("Excel", "Flags 5-step cycle (+Green/-Red, +Green/-Green, +Red/-Red, +Red/-Green, Off) with >0 / <0 thresholds",
                    flagsCycleOk,
                    $"{flagsDiag}ClearCount={iconRulesAfterClear} Wrap=({wrapPosIcon}/{wrapNegIcon})");

                // Verify all 5 steps + wrap-around of Colour Scale (plus preserving Flags on E2:E5 and shading all-positive ranges)
                var expectedColorPolarities = new[]
                {
                    Tuple.Create(true, false),  // Step 1: +Green / -Red
                    Tuple.Create(true, true),   // Step 2: +Green / -Green
                    Tuple.Create(false, false), // Step 3: +Red   / -Red
                    Tuple.Create(false, true)   // Step 4: +Red   / -Green
                };
                bool scaleCycleOk = true;
                string scaleDiag = "";
                for (int step = 0; step < 4; step++)
                {
                    addInObj.InvokeCommand("Conditional", "ColorScale");
                    System.Drawing.Color cPos = OKO.Core.ColorPalette.FromOleColor(Convert.ToInt32(ws.Range["E2"].DisplayFormat.Interior.Color));
                    System.Drawing.Color cZero = OKO.Core.ColorPalette.FromOleColor(Convert.ToInt32(ws.Range["E3"].DisplayFormat.Interior.Color));
                    System.Drawing.Color cNeg = OKO.Core.ColorPalette.FromOleColor(Convert.ToInt32(ws.Range["E4"].DisplayFormat.Interior.Color));
                    System.Drawing.Color cText = OKO.Core.ColorPalette.FromOleColor(Convert.ToInt32(ws.Range["E5"].DisplayFormat.Interior.Color));
                    bool posLooksGreen = cPos.G > cPos.R && cPos.G > cPos.B;
                    bool posLooksRed = cPos.R > cPos.G && cPos.R > cPos.B;
                    bool negLooksGreen = cNeg.G > cNeg.R && cNeg.G > cNeg.B;
                    bool negLooksRed = cNeg.R > cNeg.G && cNeg.R > cNeg.B;
                    bool zeroIsWhite = cZero.R == 255 && cZero.G == 255 && cZero.B == 255;
                    bool readableDarkText = OKO.Core.ColorPalette.ContrastRatio(cPos, System.Drawing.Color.Black) >= 4.5 &&
                                            OKO.Core.ColorPalette.ContrastRatio(cNeg, System.Drawing.Color.Black) >= 4.5;
                    bool stepMatch = (expectedColorPolarities[step].Item1 ? posLooksGreen : posLooksRed) &&
                                     (expectedColorPolarities[step].Item2 ? negLooksGreen : negLooksRed) &&
                                     zeroIsWhite && readableDarkText && cText == cPos;
                    scaleCycleOk &= stepMatch;
                    scaleDiag += $"S{step + 1}(+={OKO.Core.ColorPalette.ToHex(cPos)},0={OKO.Core.ColorPalette.ToHex(cZero)},-={OKO.Core.ColorPalette.ToHex(cNeg)}) ";
                }
                // Step 5 clears ColorScale + nil + text rules while leaving IconSet intact; Step 6 wraps back to +Green/-Red
                addInObj.InvokeCommand("Conditional", "ColorScale");
                int scaleRulesAfterClear = 0, iconRulesStillPresent = 0;
                for (int fcIdx = 1; fcIdx <= Convert.ToInt32(ws.Range["E2:E5"].FormatConditions.Count); fcIdx++)
                {
                    int t = Convert.ToInt32(ws.Range["E2:E5"].FormatConditions[fcIdx].Type);
                    if (t == 3 || t == 2) scaleRulesAfterClear++;
                    if (t == 6) iconRulesStillPresent++;
                }
                addInObj.InvokeCommand("Conditional", "ColorScale");
                System.Drawing.Color wrapPosFill = OKO.Core.ColorPalette.FromOleColor(Convert.ToInt32(ws.Range["E2"].DisplayFormat.Interior.Color));
                System.Drawing.Color wrapNegFill = OKO.Core.ColorPalette.FromOleColor(Convert.ToInt32(ws.Range["E4"].DisplayFormat.Interior.Color));

                // All-positive range check: smallest positive cell still receives a green tint rather than white or red
                ws.Range["J2"].Value2 = 10.0;
                ws.Range["J3"].Value2 = 50.0;
                ws.Range["J2:J3"].Select();
                addInObj.InvokeCommand("Conditional", "ColorScale");
                System.Drawing.Color smallPosFill = OKO.Core.ColorPalette.FromOleColor(Convert.ToInt32(ws.Range["J2"].DisplayFormat.Interior.Color));
                bool allPositiveShadedGreen = smallPosFill.G > smallPosFill.R && !(smallPosFill.R == 255 && smallPosFill.G == 255 && smallPosFill.B == 255);

                scaleCycleOk &= (scaleRulesAfterClear == 0 && iconRulesStillPresent == 1 &&
                                 wrapPosFill.G > wrapPosFill.R && wrapNegFill.R > wrapNegFill.G && allPositiveShadedGreen);
                ctx.Check("Excel", "Colour Scale 5-step cycle (+Green/-Red, +Green/-Green, +Red/-Red, +Red/-Green, Off) with readable dark-text contrast & all-positive shading",
                    scaleCycleOk,
                    $"{scaleDiag}ClearScale={scaleRulesAfterClear} IconsKept={iconRulesStillPresent} SmallPos={OKO.Core.ColorPalette.ToHex(smallPosFill)}");

                // 7c. Appearance resets clear direct fill/font/border overrides while preserving number format; prefix persisted
                ws.Range["B2"].Select();
                string numFmtBeforeDefault = Convert.ToString(ws.Range["B2"].NumberFormat);
                ws.Range["B2"].Interior.Color = 65535; // Direct yellow fill
                ws.Range["B2"].Font.Bold = true;
                addInObj.InvokeCommand("NormalAppearance", "");
                int patternAfterNormal = Convert.ToInt32(ws.Range["B2"].Interior.Pattern);
                bool boldAfterNormal = Convert.ToBoolean(ws.Range["B2"].Font.Bold);
                // Re-apply direct fill on top of OKO Workbook Normal to confirm repeated reset also clears overrides
                ws.Range["B2"].Interior.Color = 65535;
                ws.Range["B2"].Font.Bold = true;
                addInObj.InvokeCommand("ExcelDefaultAppearance", "");
                int patternAfterDefault = Convert.ToInt32(ws.Range["B2"].Interior.Pattern);
                bool boldAfterDefault = Convert.ToBoolean(ws.Range["B2"].Font.Bold);
                ws.Range["B2"].Interior.Color = 65535;
                ws.Range["B2"].Font.Bold = true;
                addInObj.InvokeCommand("ApplyModelRole", "Normal");
                int patternAfterRoleNormal = Convert.ToInt32(ws.Range["B2"].Interior.Pattern);
                bool boldAfterRoleNormal = Convert.ToBoolean(ws.Range["B2"].Font.Bold);
                string prefixProp = Convert.ToString(wb.CustomDocumentProperties["OKOModelStylePrefix"].Value);
                ctx.Check("Excel", "Normal (Style Options & Model Role) & ExcelDefaultAppearance clear direct overrides, preserve number format, and persist _ prefix property",
                    HasStyle(wb, "OKO Excel Default") &&
                    patternAfterNormal == -4142 && !boldAfterNormal &&
                    patternAfterDefault == -4142 && !boldAfterDefault &&
                    patternAfterRoleNormal == -4142 && !boldAfterRoleNormal &&
                    Convert.ToString(ws.Range["B2"].NumberFormat) == numFmtBeforeDefault &&
                    prefixProp == "_",
                    $"HasDefaultStyle={HasStyle(wb, "OKO Excel Default")}, Pat=({patternAfterNormal},{patternAfterDefault},{patternAfterRoleNormal}), Bold=({boldAfterNormal},{boldAfterDefault},{boldAfterRoleNormal}), NumFmt={ws.Range["B2"].NumberFormat}, PrefixProp={prefixProp}");

                // 8. Copy quoted sheet reference with embedded apostrophe + Copy sheet and cell reference & link
                ws.Range["B2:C3"].Select();
                addInObj.InvokeCommand("Tool", "CopyFormulaRef");
                string clip = System.Windows.Forms.Clipboard.GetText(System.Windows.Forms.TextDataFormat.UnicodeText);
                ctx.Check("Excel", "Copy formula reference quotes apostrophe sheet name",
                    clip == "='O''Brien Summary'!B2:C3",
                    $"Clipboard was '{clip}'");

                addInObj.InvokeCommand("Tool", "CopyRefAndLink");
                string clipUnsaved = System.Windows.Forms.Clipboard.GetText(System.Windows.Forms.TextDataFormat.UnicodeText);
                string unsavedWarn = Convert.ToString(addInObj.GetLastNotification());
                string savedLinkPath = Path.Combine(ctx.WorkDir, "Saved Link Test.xlsx");
                wb.SaveAs(savedLinkPath, 51); // xlOpenXMLWorkbook = 51
                ws.Range["B2:C3"].Select();
                addInObj.InvokeCommand("Tool", "CopyRefAndLink");
                string clipSavedUrl = System.Windows.Forms.Clipboard.GetText(System.Windows.Forms.TextDataFormat.UnicodeText);
                ctx.Check("Excel", "Copy sheet and cell reference & link handles unsaved fallback and saved file://#SubAddress URL",
                    clipUnsaved == "'O''Brien Summary'!B2:C3" &&
                    unsavedWarn.Contains("Save this workbook first") &&
                    clipSavedUrl.StartsWith("file:///", StringComparison.OrdinalIgnoreCase) &&
                    clipSavedUrl.EndsWith("/Saved%20Link%20Test.xlsx#'O''Brien%20Summary'!B2:C3", StringComparison.Ordinal) &&
                    !clipSavedUrl.Contains(" "),
                    $"Unsaved='{clipUnsaved}' ({unsavedWarn}); SavedUrl='{clipSavedUrl}'");

                // 9. Alignment preserves native WrapText + Gridlines toggle preserving hidden worksheet visibility
                ws.Range["A5"].Value2 = "Unwrapped alignment sample";
                ws.Range["A5"].WrapText = false;
                ws.Range["A5"].Select();
                addInObj.InvokeCommand("Align", "TopLeft");
                bool wrapPreservedFalse = !Convert.ToBoolean(ws.Range["A5"].WrapText);
                ws.Range["A5"].WrapText = true;
                addInObj.InvokeCommand("Align", "Centre");
                bool wrapPreservedTrue = Convert.ToBoolean(ws.Range["A5"].WrapText);
                dynamic hiddenWs = wb.Worksheets.Add();
                hiddenWs.Name = "HiddenSheet";
                hiddenWs.Visible = 0; // xlSheetHidden
                ws.Activate();
                addInObj.InvokeCommand("Tool", "Gridlines");
                bool gridAfter1 = Convert.ToBoolean(app.ActiveWindow.DisplayGridlines);
                addInObj.InvokeCommand("Tool", "Gridlines");
                bool gridAfter2 = Convert.ToBoolean(app.ActiveWindow.DisplayGridlines);
                int hiddenStillHidden = Convert.ToInt32(hiddenWs.Visible);
                ctx.Check("Excel", "Alignment preserves native cell WrapText & Gridlines toggle flips cleanly while preserving hidden worksheet visibility",
                    wrapPreservedFalse && wrapPreservedTrue && gridAfter1 != gridAfter2 && hiddenStillHidden == 0,
                    $"wrap=({wrapPreservedFalse},{wrapPreservedTrue}), g1={gridAfter1}, g2={gridAfter2}, hiddenVis={hiddenStillHidden}");
            }
            catch (Exception ex)
            {
                ctx.Fail("Excel", "Unhandled exception during Excel integration test", ex.Message);
            }
            finally
            {
                try { if (addInObj != null && Marshal.IsComObject(addInObj)) Marshal.FinalReleaseComObject(addInObj); } catch { }
                try { if (addInEntry != null) { addInEntry.Connect = false; if (Marshal.IsComObject(addInEntry)) Marshal.FinalReleaseComObject(addInEntry); } } catch { }
                try { if (wb != null) wb.Close(false); } catch { }
                try { if (wb != null && Marshal.IsComObject(wb)) Marshal.FinalReleaseComObject(wb); } catch { }
                addInObj = null;
                addInEntry = null;
                wb = null;
            }
        }

        private static void RunLibraryContractTests(IntegrationContext ctx, dynamic app, dynamic wb, dynamic ws)
        {
            ws.Range["K10:M12"].Clear();
            ws.Range["K10"].Value2 = 1.0; ws.Range["K11"].Value2 = 0.0;
            var cases = new[]
            {
                new[] { "constants", "=AND(_HUNDREDS=100,_THOUSANDS=1000,_MILLIONS=1000000,_BILLIONS=1000000000,_BasisPoint=10000)" },
                new[] { "KeepBlank", "=AND(INDEX(OKO_Format_KeepBlank(K10:L11),1,2)=\"\",INDEX(OKO_Format_KeepBlank(K10:L11),2,1)=0)" },
                new[] { "RemoveBlankRowsCols", "=AND(ROWS(OKO_Format_RemoveBlankRowsCols(K10:M12))=2,COLUMNS(OKO_Format_RemoveBlankRowsCols(K10:M12))=1)" },
                new[] { "SearchContains", "=OKO_SearchContains(\"*\",{\"plain\";\"literal*\"},{1;2})=2" },
                new[] { "SuperXLOOKUP optional arguments", "=OKO_SuperXLOOKUP(2,{1;2},{10;20})=20" },
                new[] { "CleanText", "=OKO_Format_CleanText(\"  test \"&CHAR(160)&\" text  \")=\"test text\"" },
                new[] { "Initials", "=OKO_Format_Initials(\"sample test\")=\"ST\"" },
                new[] { "PercentChange", "=OKO_Percent_Change(120,100)=0.2" },
                new[] { "Check optional precision", "=OKO_Check(100,100)=TRUE" },
                new[] { "Margin", "=OKO_Finance_MarginOnSellingPrice(100,80)=0.2" },
                new[] { "Markup", "=OKO_Finance_MarkupOnCost(100,80)=0.25" },
                new[] { "SafeDivide optional fallback", "=OKO_SafeDivide(1,0)=\"\"" },
                new[] { "IncreaseDecrease omitted rates", "=OKO_Percent_Increase_Decrease(100)=100" },
                new[] { "Reverse omitted rates", "=OKO_Percent_Increase_Decrease_Reverse(100)=100" },
                new[] { "RollingAverage", "=INDEX(OKO_Rolling_Average({1,2,3},2),1,3)=2.5" },
                new[] { "RollingSum", "=INDEX(OKO_Rolling_Sum({1,2,3},2),1,3)=5" },
                new[] { "ETR optional loss label", "=OKO_ETR(30,100)=0.3" },
                new[] { "TaxAmount", "=ABS(OKO_Tax_Amount(110,0.1)-10)<0.000001" },
                new[] { "TaxEffect optional rounding", "=OKO_Tax_Effect(100,0.3)=30" },
                new[] { "TestThreshold zero-base decisive amount", "=OKO_TestThreshold(100,0,50,0.1)=TRUE" },
                new[] { "SignificantMovement optional basis/mode", "=OKO_SignificantMovement(120,100,10)=\"Significant\"" },
                new[] { "NarrativeAnalysis default ALL", "=OKO_Narrative_Analysis(120,100,50,0.1)=0.2" },
                new[] { "NarrativeMovement from zero", "=ISNUMBER(SEARCH(\"Review: from zero\",OKO_Narrative_Movement(\"Amount\",100,0,500,0.1,\"DIFF\",\"PERCENT\")))" },
                new[] { "Audit: Check symmetric tolerance", "=AND(OKO_Check(100.49,100.51,0)=TRUE,ABS(OKO_Check(99.51,100.49,0)-0.98)<0.000001)" },
                new[] { "Audit: SearchContains empty text returns #N/A", "=ISNA(OKO_SearchContains(\"\",{\"alpha\";\"beta\"},{1;2}))" },
                new[] { "Audit: Rolling rejects fractional, zero, or text window", "=AND(ISNA(OKO_Rolling_Average({1,2,3},2.5)),ISNA(OKO_Rolling_Sum({1,2,3},0)),ISNA(OKO_Rolling_Average({1,2,3},\"bad\")))" },
                new[] { "Audit: Movement functions propagate #N/A instead of Review from zero", "=AND(ISNA(OKO_SignificantMovement(NA(),100,50,0.1)),ISNA(OKO_Narrative_Analysis(NA(),100,50,0.1)),ISNA(OKO_Narrative_Movement(\"Rev\",NA(),100,50,0.1)))" },
                new[] { "Audit: Margin/Markup/TaxEffect return TEXT on text inputs", "=AND(OKO_Finance_MarginOnSellingPrice(\"bad\",80)=\"TEXT\",OKO_Finance_MarkupOnCost(100,\"bad\")=\"TEXT\",OKO_Tax_Effect(100,0.3,\"bad\")=\"TEXT\")" },
                new[] { "Audit: RemoveBlankRowsCols preserves zeros and errors", "=AND(ROWS(OKO_Format_RemoveBlankRowsCols({1,\"\";0,\"\";\"\",\"\"}))=2,ISNA(INDEX(OKO_Format_RemoveBlankRowsCols({#N/A,\"\";\"\",\"\"}),1,1)))" }
            };
            foreach (var sample in cases)
            {
                try
                {
                    ws.Range["K1"].Formula2 = sample[1];
                    app.Calculate();
                    object value = ws.Range["K1"].Value2;
                    ctx.Check("Excel", "D3 contract: " + sample[0], value is bool boolean && boolean,
                        $"Formula={sample[1]}, result={value}");
                }
                catch (Exception ex) { ctx.Fail("Excel", "D3 contract: " + sample[0], ex.Message); }
            }
            // Compare against Excel's native interval using a different forecast horizon and noisy data.
            double[] history = { 100, 160, 80, 150, 110 };
            for (int row = 2; row <= 6; row++) { ws.Cells[row, 8].Value2 = history[row - 2]; ws.Cells[row, 9].Value2 = 2008 + row; }
            ws.Range["K1"].Formula2 = "=FORECAST.ETS.CONFINT(2026,H2:H6,I2:I6)";
            app.Calculate();
            double actualBand = Convert.ToDouble(ws.Range["K1"].Value2);
            ws.Range["K1"].Formula2 = "=FORECAST.ETS.CONFINT(2026,H2:H6,SEQUENCE(5,1,2021))";
            app.Calculate();
            double syntheticBand = Convert.ToDouble(ws.Range["K1"].Value2);
            double difference = (actualBand + syntheticBand) / 2.0;
            foreach (string name in new[] { "OKO_Forecast_DepartsFromETS", "OKO_Forecast_WithinETSCI" })
            {
                string delta = difference.ToString("R", System.Globalization.CultureInfo.InvariantCulture);
                string op = name.Contains("Departs") ? ">" : "<=";
                ws.Range["K1"].Formula2 = "=" + name + "(2026," + delta + ",0,H2:H6,I2:I6)=(ROUND(" + delta + ",0)" + op + "ROUND(FORECAST.ETS.CONFINT(2026,H2:H6,I2:I6),0))";
                app.Calculate();
                object value = ws.Range["K1"].Value2;
                ctx.Check("Excel", "D3 supplied timeline honoured: " + name, value is bool boolean && boolean && Math.Abs(actualBand - syntheticBand) > 1.0,
                    $"Result={value}, actual interval={actualBand}, synthetic interval={syntheticBand}");
            }
            for (int row = 2; row <= 6; row++) { ws.Cells[row, 8].Value2 = 90 + row * 5; ws.Cells[row, 9].Value2 = 2019 + row; }
        }

        private static void VerifyLegacyStyles(IntegrationContext ctx, dynamic app, dynamic addInObj)
        {
            dynamic legacy = app.Workbooks.Add();
            try
            {
                dynamic cells = legacy.Worksheets[1].Cells;
                dynamic legacyStyle = legacy.Styles.Add("A_Link Same");
                legacyStyle.IncludeNumber = false;
                legacy.CustomDocumentProperties.Add("OkelyModelStylePrefix", false, 4, "A_");
                cells[1, 1].Formula = "=1+1";
                cells[1, 1].NumberFormat = "0.00";
                cells[1, 1].Style = "A_Link Same";

                int origInputColor = Convert.ToInt32(legacy.Styles["Input"].Interior.Color);
                addInObj.InvokeCommand("LoadModelStyles", "");
                int newInputColor = Convert.ToInt32(legacy.Styles["Input"].Interior.Color);

                ctx.Check("Excel", "Insert model styles overwrites overlapping built-in styles, creates _* styles, migrates A_* cells, and removes legacy A_* styles",
                    HasStyle(legacy, "_Link Same") && !HasStyle(legacy, "A_Link Same") &&
                    Convert.ToString(legacy.CustomDocumentProperties["OKOModelStylePrefix"].Value) == "_" &&
                    Convert.ToString(cells[1, 1].Style.Name) == "_Link Same" &&
                    Convert.ToString(cells[1, 1].Formula) == "=1+1" &&
                    Convert.ToString(cells[1, 1].NumberFormat) == "0.00" &&
                    newInputColor != origInputColor,
                    $"Style={cells[1, 1].Style.Name}, HasLegacy={HasStyle(legacy, "A_Link Same")}, Formula={cells[1, 1].Formula}, Format={cells[1, 1].NumberFormat}, InputColor={origInputColor}->{newInputColor}");
            }
            finally { legacy.Close(false); }
        }

        private static void VerifyFinanceSilentNative(IntegrationContext ctx, dynamic app, dynamic addInObj)
        {
            dynamic silentWb = app.Workbooks.Add();
            string xlsPath = Path.Combine(Path.GetTempPath(), "okely-silent-check-" + Guid.NewGuid().ToString("N") + ".xls");
            try
            {
                int stylesBefore = Convert.ToInt32(silentWb.Styles.Count);
                int sheetsBefore = Convert.ToInt32(silentWb.Worksheets.Count);
                int color10Before = Convert.ToInt32(silentWb.Colors[10]);
                int color11Before = Convert.ToInt32(silentWb.Colors[11]);

                string res = Convert.ToString(addInObj.InvokeCommand("LoadFinanceSilent", ""));
                int stylesAfter = Convert.ToInt32(silentWb.Styles.Count);
                int sheetsAfter = Convert.ToInt32(silentWb.Worksheets.Count);
                int color10After = Convert.ToInt32(silentWb.Colors[10]);
                int color11After = Convert.ToInt32(silentWb.Colors[11]);
                string propVal = Convert.ToString(silentWb.CustomDocumentProperties["OKOFinanceFormatMode"].Value);

                // Apply an Okely Format on the workbook and confirm zero __* styles are introduced
                dynamic cell = silentWb.Worksheets[1].Range["A1"];
                cell.Value2 = 2500000.0;
                cell.Select();
                addInObj.InvokeCommand("Format", "ScaleMillions");
                string appliedFmt = Convert.ToString(cell.NumberFormat);
                int stylesAfterFormat = Convert.ToInt32(silentWb.Styles.Count);
                bool hasFinanceStyle = HasStyle(silentWb, "__0.0m");

                // Save as BIFF8 (.xls) and close before reading so Excel releases the file lock,
                // then verify live workbook FORMAT table contained the registered custom finance codes
                silentWb.SaveAs(xlsPath, 56);
                silentWb.Close(false);
                silentWb = null;

                byte[] biff = File.ReadAllBytes(xlsPath);
                string ascii = System.Text.Encoding.ASCII.GetString(biff);
                string utf16 = System.Text.Encoding.Unicode.GetString(biff);
                bool hasCustomFormat = ascii.Contains("\" bps\"") || utf16.Contains("\" bps\"");

                ctx.Check("Excel", "Finance Silent registers Ctrl+1 formats with zero styles, zero extra sheets, and untouched palette",
                    res == "OK" && stylesBefore == stylesAfter && stylesAfter == stylesAfterFormat &&
                    sheetsBefore == sheetsAfter && color10Before == color10After && color11Before == color11After &&
                    !hasFinanceStyle && propVal == "Silent" && hasCustomFormat && appliedFmt.Contains("\"m\""),
                    $"Res={res}, Styles={stylesBefore}->{stylesAfter}->{stylesAfterFormat}, Sheets={sheetsBefore}->{sheetsAfter}, C10={color10Before}->{color10After}, C11={color11Before}->{color11After}, Prop={propVal}, BIFF={hasCustomFormat}, Fmt={appliedFmt}");
            }
            finally
            {
                try { if (silentWb != null) silentWb.Close(false); } catch { }
                try { if (File.Exists(xlsPath)) File.Delete(xlsPath); } catch { }
            }
        }

        private static void VerifyImportNamesWorkflow(IntegrationContext ctx, dynamic app, dynamic addInObj)
        {
            string prevDataDir = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            string isolatedStoreDir = Path.Combine(ctx.WorkDir, "import-store-" + Guid.NewGuid().ToString("N"));
            string sourcePath = Path.Combine(ctx.WorkDir, "ImportSourcePack.xlsx");
            dynamic sourceWb = null;
            dynamic targetWb = null;
            try
            {
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", isolatedStoreDir);

                // 1. Build a realistic source .xlsx with an explanatory table sheet + standalone & table-backed LAMBDAs
                sourceWb = app.Workbooks.Add();
                dynamic srcWs = sourceWb.Worksheets[1];
                srcWs.Name = "Pack_Rules";
                srcWs.Range["A1"].Value2 = "Key";
                srcWs.Range["B1"].Value2 = "Outcome";
                srcWs.Range["A2"].Value2 = "REPAIR";
                srcWs.Range["B2"].Value2 = "Deductible";
                srcWs.Range["A3"].Value2 = "IMPROVE";
                srcWs.Range["B3"].Value2 = "Capital";
                dynamic lo = srcWs.ListObjects.Add(1, srcWs.Range["A1:B3"], Type.Missing, 1);
                lo.Name = "tbl_Pack_Rules";

                sourceWb.Names.Add("OKO_Pack_Double", "=LAMBDA(x, [mult], x * IF(ISOMITTED(mult), 2, mult))");
                sourceWb.Names.Add("OKO_Pack_Lookup", "=LAMBDA(k, XLOOKUP(k, tbl_Pack_Rules[[#Data],[Key]], tbl_Pack_Rules[[#Data],[Outcome]], \"Unknown\"))");
                sourceWb.SaveAs(sourcePath, 51); // xlOpenXMLWorkbook
                sourceWb.Close(false);
                sourceWb = null;

                // 2. Open a fresh workbook and import names + companion sheet + save standalone names to isolated library
                targetWb = app.Workbooks.Add();
                dynamic targetWs = targetWb.Worksheets[1];
                string res1 = Convert.ToString(addInObj.InvokeCommand("ImportNamesDirect", sourcePath + "|true|true"));
                string note1 = Convert.ToString(addInObj.GetLastNotification());

                bool hasCompanionSheet = false;
                foreach (dynamic s in targetWb.Worksheets)
                {
                    if (string.Equals(Convert.ToString(s.Name), "Pack_Rules", StringComparison.OrdinalIgnoreCase))
                    {
                        hasCompanionSheet = true;
                        break;
                    }
                }

                // Verify zero external workbook links were left behind after copying the companion sheet
                object linkSources = targetWb.LinkSources(1); // xlExcelLinks = 1
                bool zeroExternalLinks = linkSources == null || (linkSources is Array arr && arr.Length == 0);

                // Evaluate both imported LAMBDAs in live Excel
                targetWs.Range["A1"].Formula2 = "=OKO_Pack_Double(21)";
                targetWs.Range["A2"].Formula2 = "=OKO_Pack_Lookup(\"REPAIR\")";
                targetWs.Range["A3"].Formula2 = "=OKO_Pack_Lookup(\"IMPROVE\")";
                app.CalculateFullRebuild();

                double doubleVal = Convert.ToDouble(targetWs.Range["A1"].Value2);
                string lookup1 = Convert.ToString(targetWs.Range["A2"].Value2);
                string lookup2 = Convert.ToString(targetWs.Range["A3"].Value2);

                // Verify Show Names labels standalone saved name as "Installed (Imported library)"
                addInObj.InvokeCommand("Lambda", "ShowNames");
                dynamic namesWs = targetWb.Worksheets["OKO_Defined_Names"];
                string doubleStatus = string.Empty;
                string lookupStatus = string.Empty;
                int usedRows = Convert.ToInt32(namesWs.UsedRange.Rows.Count);
                for (int r = 2; r <= usedRows; r++)
                {
                    string n = Convert.ToString(namesWs.Cells[r, 1].Value2);
                    string st = Convert.ToString(namesWs.Cells[r, 6].Value2);
                    if (string.Equals(n, "OKO_Pack_Double", StringComparison.OrdinalIgnoreCase)) doubleStatus = st;
                    if (string.Equals(n, "OKO_Pack_Lookup", StringComparison.OrdinalIgnoreCase)) lookupStatus = st;
                }

                // Verify re-importing does not duplicate the companion sheet
                int sheetsBeforeReimport = Convert.ToInt32(targetWb.Worksheets.Count);
                string res2 = Convert.ToString(addInObj.InvokeCommand("ImportNamesDirect", sourcePath + "|true|false"));
                int sheetsAfterReimport = Convert.ToInt32(targetWb.Worksheets.Count);

                ctx.Check("Excel", "Import Names copies companion sheet with zero external links, evaluates imported LAMBDAs, persists standalone library, and avoids duplicate sheets on re-import",
                    res1.StartsWith("OK|", StringComparison.Ordinal) && !note1.Contains("[ERROR]") && res2.StartsWith("OK|", StringComparison.Ordinal) &&
                    hasCompanionSheet && zeroExternalLinks &&
                    Math.Abs(doubleVal - 42.0) < 1e-6 && lookup1 == "Deductible" && lookup2 == "Capital" &&
                    doubleStatus == "Installed (Imported library)" && lookupStatus == "Custom / Workbook" &&
                    sheetsBeforeReimport == sheetsAfterReimport,
                    $"Res=({res1},{res2}), Note={note1}, Sheet={hasCompanionSheet}, ZeroLinks={zeroExternalLinks}, Vals=({doubleVal},{lookup1},{lookup2}), Status=({doubleStatus},{lookupStatus}), Sheets={sheetsBeforeReimport}->{sheetsAfterReimport}");
            }
            finally
            {
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", prevDataDir);
                try { if (sourceWb != null) sourceWb.Close(false); } catch { }
                try { if (targetWb != null) targetWb.Close(false); } catch { }
                try { if (File.Exists(sourcePath)) File.Delete(sourcePath); } catch { }
                try { if (Directory.Exists(isolatedStoreDir)) Directory.Delete(isolatedStoreDir, true); } catch { }
            }
        }

        private static bool HasStyle(dynamic wb, string name)
        {
            try { dynamic _ = wb.Styles[name]; return true; } catch { return false; }
        }
    }
}
