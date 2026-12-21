using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Excel.Audit;

namespace OKO.Excel.Audit
{
    /// <summary>
    /// Coordinates all OKO XL Ribbon actions, manages the single Excel-owned modeless
    /// <see cref="OkoXlWorkbenchForm"/> instance, keeps snapshots fresh on edits/workbook switches,
    /// handles workbook-aware safe jump-to-cell navigation, cleans up per-user temp HTML graphs,
    /// and guarantees clean shutdown disposal on add-in disconnect.
    /// </summary>
    internal sealed class ExcelAuditCommands : IDisposable
    {
        private const int ExcelEditModeHResult = unchecked((int)0x800AC472);

        private readonly ExcelController _ctrl;
        private readonly List<string> _generatedTempGraphs = new List<string>();
        private OkoXlWorkbenchForm _workbench;
        private OkoXlAnalysisBundle _lastBundle;
        private WorkbookDiffReport _lastDiff;
        private bool _isBundleDirty;

        private sealed class ExcelOwnerWindow : IWin32Window
        {
            public IntPtr Handle { get; }
            public ExcelOwnerWindow(IntPtr handle) { Handle = handle; }
        }

        public ExcelAuditCommands(ExcelController ctrl)
        {
            _ctrl = ctrl ?? throw new ArgumentNullException(nameof(ctrl));
        }

        public OkoXlAnalysisBundle LastBundle => _lastBundle;
        public WorkbookDiffReport LastDiff => _lastDiff;

        public void MarkWorkbookDirty()
        {
            _isBundleDirty = true;
            try
            {
                if (_workbench != null && !_workbench.IsDisposed && _workbench.Visible && _lastBundle != null)
                {
                    _workbench.MarkDataStale();
                }
            }
            catch { }
        }

        public void OnWorkbookClosing(object wb)
        {
            if (_lastBundle?.Snapshot == null || wb == null) return;
            string closingFull = string.Empty;
            string closingName = string.Empty;
            try
            {
                dynamic dwb = wb;
                closingFull = Convert.ToString(dwb.FullName) ?? string.Empty;
                closingName = Convert.ToString(dwb.Name) ?? string.Empty;
            }
            catch { }

            bool matches =
                (!string.IsNullOrEmpty(closingFull) && string.Equals(closingFull, _lastBundle.Snapshot.FullPath, StringComparison.OrdinalIgnoreCase)) ||
                (!string.IsNullOrEmpty(closingName) && string.Equals(closingName, _lastBundle.Snapshot.WorkbookName, StringComparison.OrdinalIgnoreCase));

            if (matches)
            {
                _lastBundle = null;
                _isBundleDirty = false;
                try { _workbench?.ClearAnalysisData(); } catch { }
            }
        }

        public void Execute(string tag)
        {
            switch (tag)
            {
                case "ScanWorkbook":
                    RunScanAndOpen(AuditScanScope.WholeWorkbook, OkoXlTabPageKind.Risks);
                    break;
                case "ScanActiveSheet":
                    RunScanAndOpen(AuditScanScope.ActiveSheet, OkoXlTabPageKind.Risks);
                    break;
                case "PreShareHygiene":
                    RunScanAndOpen(AuditScanScope.WholeWorkbook, OkoXlTabPageKind.Hygiene);
                    break;
                case "CircularRefs":
                    RunScanAndOpen(AuditScanScope.WholeWorkbook, OkoXlTabPageKind.Risks, circularFilterOnly: true);
                    break;
                case "FormulaMap":
                    RunScanAndOpen(AuditScanScope.WholeWorkbook, OkoXlTabPageKind.FormulaMap);
                    break;
                case "DependencyGraph":
                    RunScanAndOpen(AuditScanScope.WholeWorkbook, OkoXlTabPageKind.DependencyGraph);
                    break;
                case "ExportHtmlGraph":
                    ExportAndOpenHtmlDependencyGraph();
                    break;
                case "ExportMapBook":
                    ExportFormulaMapWorkbook();
                    break;
                case "TracePrecedents":
                    RunTraceAndOpen(TraceDirection.Precedents);
                    break;
                case "TraceDependents":
                    RunTraceAndOpen(TraceDirection.Dependents);
                    break;
                case "CompareWorkbooks":
                    OpenCompareTab();
                    break;
                case "ExportAuditBook":
                    ExportAuditReportWorkbook();
                    break;
                case "OkoXlSettings":
                    ShowSettingsDialog();
                    break;
                case "OpenWorkbench":
                    ShowWorkbench(OkoXlTabPageKind.Risks);
                    break;
            }
        }

        public OkoXlAnalysisBundle RunAnalysis(AuditScanScope scope)
        {
            string activeSheet = string.Empty;
            try { activeSheet = Convert.ToString(_ctrl.App.ActiveSheet?.Name) ?? string.Empty; } catch { }
            WorkbookAuditOptions opts = _ctrl.BuildAuditOptions(scope, activeSheet);
            WorkbookSnapshot snap = ExcelWorkbookSnapshotter.CaptureActiveWorkbook(_ctrl.App, opts);

            // If ActiveSheet is a Chart sheet (not in snap.Sheets), switch cleanly to WholeWorkbook with a warning
            if (opts.Scope == AuditScanScope.ActiveSheet &&
                !string.IsNullOrWhiteSpace(opts.ActiveSheetName) &&
                snap.FindSheet(opts.ActiveSheetName) == null)
            {
                snap.Warnings.Add($"Active sheet '{opts.ActiveSheetName}' is not a worksheet (e.g. Chart sheet); scanned whole workbook instead.");
                opts.Scope = AuditScanScope.WholeWorkbook;
            }

            WorkbookAuditReport risk = WorkbookRiskAnalyzer.Analyze(snap, opts);
            var maps = FormulaMapBuilder.BuildAll(snap, opts, risk.InconsistentCellKeys);
            WorkbookDependencyGraph graph = DependencyGraphBuilder.Build(snap, risk);
            WorkbookHygieneReport hygiene = WorkbookHygieneAnalyzer.Analyze(snap);

            _lastBundle = new OkoXlAnalysisBundle
            {
                Snapshot = snap,
                Options = opts,
                RiskReport = risk,
                FormulaMaps = maps,
                DependencyGraph = graph,
                HygieneReport = hygiene
            };
            _isBundleDirty = false;
            return _lastBundle;
        }

        public TraceTreeNode TraceActiveCell(TraceDirection direction, int maxDepth = 5)
        {
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                throw new InvalidOperationException("Select a worksheet cell to trace first.");
            }
            string sheetName;
            int row;
            int col;
            dynamic ws = null;
            try
            {
                ws = rng.Worksheet;
                sheetName = Convert.ToString(ws.Name);
                row = Convert.ToInt32(rng.Row);
                col = Convert.ToInt32(rng.Column);
            }
            finally
            {
                ComHelper.SafeRelease((object)ws);
                ComHelper.SafeRelease((object)rng);
            }

            // Always recapture if dirty (formula edited) OR active workbook changed!
            if (_isBundleDirty || !MatchesActiveWorkbook(_lastBundle))
            {
                RunAnalysis(AuditScanScope.WholeWorkbook);
            }

            return PrecedentDependentTracer.Trace(_lastBundle.Snapshot, sheetName, row, col, direction, maxDepth);
        }

        public WorkbookDiffReport CompareOpenXmlFiles(string baselinePath, string revisedPath)
        {
            WorkbookSnapshot bSnap = OpenXmlWorkbookReader.ReadFromFile(baselinePath);
            WorkbookSnapshot rSnap = OpenXmlWorkbookReader.ReadFromFile(revisedPath);
            double tol = _ctrl.BuildAuditOptions(AuditScanScope.WholeWorkbook, string.Empty).CompareNumericTolerance;
            _lastDiff = WorkbookDiffEngine.Compare(bSnap, rSnap, tol);
            return _lastDiff;
        }

        public void RescanIntoWorkbench(AuditScanScope scope)
        {
            UseWorkbenchWaitCursor(() =>
            {
                try
                {
                    var bundle = RunAnalysis(scope);
                    if (_workbench != null && !_workbench.IsDisposed)
                    {
                        _workbench.LoadAnalysisBundle(bundle);
                    }
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowError("OKO XL - Scan", FormatComAwareError(ex));
                }
            });
        }

        public void TraceActiveCellIntoWorkbench(TraceDirection direction, int maxDepth)
        {
            UseWorkbenchWaitCursor(() =>
            {
                try
                {
                    TraceTreeNode root = TraceActiveCell(direction, maxDepth);
                    EnsureWorkbench();
                    // Only reload bundle tabs when the bundle actually changed (preserves Risk/Map/Graph UI state!)
                    if (_lastBundle != null && !ReferenceEquals(_workbench.CurrentBundle, _lastBundle))
                    {
                        _workbench.LoadAnalysisBundle(_lastBundle);
                    }
                    _workbench.LoadTraceTree(root, direction);
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowWarning("OKO XL - Tracer", FormatComAwareError(ex));
                }
            });
        }

        public void RetraceCellIntoWorkbench(string sheetName, int row, int col, TraceDirection direction, int maxDepth)
        {
            if (string.IsNullOrWhiteSpace(sheetName) || row < 1 || col < 1) return;
            UseWorkbenchWaitCursor(() =>
            {
                try
                {
                    EnsureBundleMatchesActiveWorkbook();
                    TraceTreeNode root = PrecedentDependentTracer.Trace(_lastBundle.Snapshot, sheetName, row, col, direction, maxDepth);
                    EnsureWorkbench();
                    if (_lastBundle != null && !ReferenceEquals(_workbench.CurrentBundle, _lastBundle))
                    {
                        _workbench.LoadAnalysisBundle(_lastBundle);
                    }
                    _workbench.LoadTraceTree(root, direction);
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowWarning("OKO XL - Tracer", FormatComAwareError(ex));
                }
            });
        }

        public void CompareOpenXmlFilesIntoWorkbench(string baselinePath, string revisedPath)
        {
            UseWorkbenchWaitCursor(() =>
            {
                try
                {
                    WorkbookDiffReport diff = CompareOpenXmlFiles(baselinePath, revisedPath);
                    EnsureWorkbench();
                    _workbench.LoadCompareReport(diff);
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowError("OKO XL - Compare", "Could not compare workbooks: " + ex.Message);
                }
            });
        }

        public void ExportAuditReportWorkbook()
        {
            UseWorkbenchWaitCursor(() =>
            {
                try
                {
                    EnsureBundleMatchesActiveWorkbook();
                    bool redactHidden = ShouldRedactHiddenSheetsForExport(_lastBundle, "Audit Report workbook");
                    ExcelAuditReportExporter.ExportAuditReportWorkbook(_ctrl.App, _lastBundle, redactHidden);
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowError("OKO XL - Export Audit Report", FormatComAwareError(ex));
                }
            });
        }

        public void ExportFormulaMapWorkbook(string singleSheetOnly = null)
        {
            UseWorkbenchWaitCursor(() =>
            {
                try
                {
                    EnsureBundleMatchesActiveWorkbook();
                    bool redactHidden = ShouldRedactHiddenSheetsForExport(_lastBundle, "Formula Map workbook");
                    ExcelAuditReportExporter.ExportFormulaMapWorkbook(_ctrl.App, _lastBundle, singleSheetOnly, redactHidden);
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowError("OKO XL - Export Formula Map", FormatComAwareError(ex));
                }
            });
        }

        public void ExportCompareReportWorkbook(WorkbookDiffReport diff)
        {
            UseWorkbenchWaitCursor(() =>
            {
                try
                {
                    ExcelAuditReportExporter.ExportCompareReportWorkbook(_ctrl.App, diff);
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowError("OKO XL - Export Compare Report", FormatComAwareError(ex));
                }
            });
        }

        public string ExportAndOpenHtmlDependencyGraph(string explicitOutputPath = null, bool launchBrowser = true)
        {
            try
            {
                EnsureBundleMatchesActiveWorkbook();
                bool redactHidden = string.IsNullOrWhiteSpace(explicitOutputPath)
                    ? ShouldRedactHiddenSheetsForExport(_lastBundle, "offline HTML dependency map")
                    : false;
                string html = OfflineDependencyHtmlExporter.BuildHtml(_lastBundle.DependencyGraph, _ctrl.Profile?.Palette, redactHidden);

                string outPath = explicitOutputPath;
                bool isAutoTempFile = string.IsNullOrWhiteSpace(outPath);
                if (isAutoTempFile)
                {
                    string safeWb = SanitizeFileStem(_lastBundle.Snapshot?.WorkbookName ?? "Workbook");
                    string dir = GetPerUserTempGraphDirectory();
                    Directory.CreateDirectory(dir);
                    PruneOldTempGraphs(dir);

                    // Guard against directory junction / reparse point hijacking
                    var di = new DirectoryInfo(dir);
                    if ((di.Attributes & FileAttributes.ReparsePoint) != 0)
                    {
                        throw new IOException("TempGraphs directory is a reparse point; refusing to write HTML report.");
                    }

                    string rand = Guid.NewGuid().ToString("N").Substring(0, 10);
                    outPath = Path.Combine(dir, $"OKO_XL_DepMap_{safeWb}_{rand}.html");

                    // FileMode.CreateNew prevents overwriting pre-existing targets or following symlinks
                    using (var fs = new FileStream(outPath, FileMode.CreateNew, FileAccess.Write, FileShare.Read))
                    using (var sw = new StreamWriter(fs, new UTF8Encoding(false)))
                    {
                        sw.Write(html);
                    }
                    _generatedTempGraphs.Add(outPath);
                }
                else
                {
                    string fullOut = Path.GetFullPath(outPath);
                    string parent = Path.GetDirectoryName(fullOut);
                    if (!string.IsNullOrEmpty(parent) && !Directory.Exists(parent)) Directory.CreateDirectory(parent);
                    File.WriteAllText(fullOut, html, new UTF8Encoding(false));
                    outPath = fullOut;
                }

                if (launchBrowser && !UiPrompts.IsHeadlessAutomation && UiPrompts.AutomationHook == null)
                {
                    if (IsSafeLocalHtmlFile(outPath))
                    {
                        try
                        {
                            using (Process.Start(new ProcessStartInfo(outPath) { UseShellExecute = true })) { }
                        }
                        catch
                        {
                            UiPrompts.ShowInfo("OKO XL - Dependency Graph", "Saved offline HTML graph to:\n" + outPath);
                        }
                    }
                }
                return outPath;
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO XL - Export HTML Graph", FormatComAwareError(ex));
                return string.Empty;
            }
        }

        public void ShowSettingsDialog(IWin32Window owner = null)
        {
            IWin32Window resolvedOwner = owner ?? GetExcelOwnerWindow();
            if (_ctrl.EditAuditSettings(resolvedOwner))
            {
                if (_workbench != null && !_workbench.IsDisposed && _workbench.Visible && _lastBundle != null)
                {
                    RescanIntoWorkbench(_lastBundle.Options?.Scope ?? AuditScanScope.WholeWorkbook);
                }
            }
        }

        public string TryGetActiveWorkbookSavedPath()
        {
            try
            {
                dynamic wb = _ctrl.App?.ActiveWorkbook;
                if (wb == null) return string.Empty;
                string full = Convert.ToString(wb.FullName) ?? string.Empty;
                if (!string.IsNullOrWhiteSpace(full) && File.Exists(full) &&
                    (full.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) || full.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase)))
                {
                    return full;
                }
            }
            catch { }
            return string.Empty;
        }

        public void JumpToCell(string sheetName, string rangeAddress, string preferredWorkbookPath = null, string preferredWorkbookName = null)
        {
            if (string.IsNullOrWhiteSpace(sheetName)) return;

            string cleanAddr = string.IsNullOrWhiteSpace(rangeAddress) ? "A1" : rangeAddress.Trim();
            if (!ExcelFormulaReferenceParser.TryParseSimpleRange(cleanAddr, out _, out _, out _, out _))
            {
                cleanAddr = "A1";
            }

            dynamic workbooks = null;
            dynamic targetWb = null;
            bool releaseTargetWb = false;
            dynamic worksheets = null;
            dynamic targetWs = null;
            dynamic targetRng = null;

            try
            {
                // Resolve exact matching open workbook first (never jump into the wrong workbook after switching or exporting!)
                string wantPath = preferredWorkbookPath ?? _lastBundle?.Snapshot?.FullPath ?? string.Empty;
                string wantName = preferredWorkbookName ?? _lastBundle?.Snapshot?.WorkbookName ?? string.Empty;

                if (!string.IsNullOrEmpty(wantPath) || !string.IsNullOrEmpty(wantName))
                {
                    workbooks = _ctrl.App?.Workbooks;
                    if (workbooks != null)
                    {
                        int wbCount = Convert.ToInt32(workbooks.Count);
                        for (int i = 1; i <= wbCount; i++)
                        {
                            dynamic candidate = null;
                            try
                            {
                                candidate = workbooks[i];
                                string cFull = Convert.ToString(candidate.FullName) ?? string.Empty;
                                string cName = Convert.ToString(candidate.Name) ?? string.Empty;
                                if ((!string.IsNullOrEmpty(wantPath) && string.Equals(cFull, wantPath, StringComparison.OrdinalIgnoreCase)) ||
                                    (!string.IsNullOrEmpty(wantName) && string.Equals(cName, wantName, StringComparison.OrdinalIgnoreCase)))
                                {
                                    targetWb = candidate;
                                    releaseTargetWb = true;
                                    candidate = null;
                                    break;
                                }
                            }
                            catch { }
                            finally
                            {
                                ComHelper.SafeRelease((object)candidate);
                            }
                        }
                    }

                    if (targetWb == null)
                    {
                        string displayWb = !string.IsNullOrEmpty(wantName) ? wantName : Path.GetFileName(wantPath);
                        UiPrompts.ShowInfo("OKO XL - Workbook Not Open",
                            $"Workbook '{displayWb}' is not currently open in Excel. Open it to jump directly to {sheetName}!{cleanAddr}.");
                        return;
                    }
                }
                else
                {
                    targetWb = _ctrl.App?.ActiveWorkbook;
                    if (targetWb == null)
                    {
                        UiPrompts.ShowInfo("OKO XL - Navigate", "No workbook is currently open in Excel.");
                        return;
                    }
                }

                worksheets = targetWb.Worksheets;
                int wsCount = Convert.ToInt32(worksheets.Count);
                for (int i = 1; i <= wsCount; i++)
                {
                    dynamic ws = null;
                    try
                    {
                        ws = worksheets[i];
                        if (string.Equals(Convert.ToString(ws.Name), sheetName, StringComparison.OrdinalIgnoreCase))
                        {
                            targetWs = ws;
                            ws = null;
                            break;
                        }
                    }
                    catch { }
                    finally
                    {
                        ComHelper.SafeRelease((object)ws);
                    }
                }

                if (targetWs == null)
                {
                    UiPrompts.ShowWarning("OKO XL - Navigate", $"Worksheet '{sheetName}' was not found in the target workbook.");
                    return;
                }

                // Fail CLOSED on visibility errors (default 0 = hidden, never -1 = visible!)
                int vis = 0;
                try { vis = Convert.ToInt32(targetWs.Visible); }
                catch
                {
                    UiPrompts.ShowWarning("OKO XL - Navigate", $"Could not verify visibility of worksheet '{sheetName}'.");
                    return;
                }

                if (vis != -1) // Hidden (0) or VeryHidden (2) -> NEVER silently unhide!
                {
                    UiPrompts.ShowInfo("OKO XL - Hidden Sheet",
                        $"Worksheet '{sheetName}' is currently {(vis == 2 ? "Very Hidden" : "Hidden")}. OKO XL will not silently unhide your sheet; unhide it in Excel if you want to inspect {cleanAddr}.");
                    return;
                }

                try { targetWb.Activate(); } catch { }
                targetWs.Activate();
                targetRng = targetWs.Range[cleanAddr];
                try
                {
                    _ctrl.App.Goto(targetRng, true);
                }
                catch
                {
                    try { targetRng.Select(); } catch { }
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowWarning("OKO XL - Navigate", FormatComAwareError(ex));
            }
            finally
            {
                ComHelper.SafeRelease((object)targetRng);
                ComHelper.SafeRelease((object)targetWs);
                ComHelper.SafeRelease((object)worksheets);
                if (releaseTargetWb) ComHelper.SafeRelease((object)targetWb);
                ComHelper.SafeRelease((object)workbooks);
            }
        }

        private void EnsureBundleMatchesActiveWorkbook()
        {
            if (_lastBundle == null || _isBundleDirty || !MatchesActiveWorkbook(_lastBundle))
            {
                RunAnalysis(AuditScanScope.WholeWorkbook);
            }
        }

        private bool MatchesActiveWorkbook(OkoXlAnalysisBundle bundle)
        {
            if (bundle?.Snapshot == null) return false;
            try
            {
                dynamic wb = _ctrl.App?.ActiveWorkbook;
                if (wb == null) return false;
                string activeFull = Convert.ToString(wb.FullName) ?? string.Empty;
                string activeName = Convert.ToString(wb.Name) ?? string.Empty;
                if (!string.IsNullOrEmpty(activeFull) && !string.IsNullOrEmpty(bundle.Snapshot.FullPath))
                {
                    return string.Equals(activeFull, bundle.Snapshot.FullPath, StringComparison.OrdinalIgnoreCase);
                }
                return string.Equals(activeName, bundle.Snapshot.WorkbookName, StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        private static bool ShouldRedactHiddenSheetsForExport(OkoXlAnalysisBundle bundle, string exportLabel)
        {
            if (bundle?.Snapshot == null || UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null)
            {
                return false;
            }
            int hiddenCount = bundle.Snapshot.Sheets.Count(s => s.Visibility != SheetVisibilityKind.Visible);
            if (hiddenCount == 0) return false;

            return UiPrompts.ShowConfirm("OKO XL - Hidden Worksheets Detected",
                $"This workbook contains {hiddenCount} hidden or very-hidden worksheet(s).\n\n" +
                $"Click YES to redact hidden/very-hidden sheet formulas in the exported {exportLabel} (recommended before external sharing).\n" +
                $"Click NO to include all hidden-sheet formulas for internal review.");
        }

        private void RunScanAndOpen(AuditScanScope scope, OkoXlTabPageKind targetTab, bool circularFilterOnly = false)
        {
            UseWorkbenchWaitCursor(() =>
            {
                try
                {
                    var bundle = RunAnalysis(scope);
                    if (UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null) return;

                    EnsureWorkbench();
                    _workbench.LoadAnalysisBundle(bundle);
                    ShowWorkbench(targetTab);
                    if (circularFilterOnly)
                    {
                        _workbench.FilterRisksToCircularOnly();
                    }
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowError("OKO XL - Scan", FormatComAwareError(ex));
                }
            });
        }

        private void RunTraceAndOpen(TraceDirection direction)
        {
            UseWorkbenchWaitCursor(() =>
            {
                try
                {
                    TraceTreeNode root = TraceActiveCell(direction, 5);
                    if (UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null) return;

                    EnsureWorkbench();
                    if (_lastBundle != null && !ReferenceEquals(_workbench.CurrentBundle, _lastBundle))
                    {
                        _workbench.LoadAnalysisBundle(_lastBundle);
                    }
                    _workbench.LoadTraceTree(root, direction);
                    ShowWorkbench(OkoXlTabPageKind.Tracer);
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowWarning("OKO XL - Tracer", FormatComAwareError(ex));
                }
            });
        }

        private void OpenCompareTab()
        {
            if (UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null) return;
            EnsureWorkbench();
            _workbench.SetDefaultCompareRevisedPath(TryGetActiveWorkbookSavedPath());
            ShowWorkbench(OkoXlTabPageKind.Compare);
        }

        private void EnsureWorkbench()
        {
            if (_workbench == null || _workbench.IsDisposed)
            {
                _workbench = new OkoXlWorkbenchForm(this);
            }
        }

        private IWin32Window GetExcelOwnerWindow()
        {
            try
            {
                long hwndVal = Convert.ToInt64(_ctrl.App.Hwnd);
                if (hwndVal != 0) return new ExcelOwnerWindow(new IntPtr(hwndVal));
            }
            catch { }
            return null;
        }

        private void ShowWorkbench(OkoXlTabPageKind tab)
        {
            if (UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null) return;
            EnsureWorkbench();
            _workbench.SelectTab(tab);

            if (!_workbench.Visible)
            {
                IWin32Window owner = GetExcelOwnerWindow();
                if (owner != null) _workbench.Show(owner);
                else _workbench.Show();
            }
            else
            {
                if (_workbench.WindowState == FormWindowState.Minimized)
                {
                    _workbench.WindowState = FormWindowState.Normal;
                }
                _workbench.BringToFront();
                _workbench.Activate();
            }
        }

        private void UseWorkbenchWaitCursor(Action action)
        {
            bool hadWb = _workbench != null && !_workbench.IsDisposed && _workbench.Visible;
            if (hadWb) _workbench.UseWaitCursor = true;
            try { action(); }
            finally
            {
                if (hadWb && _workbench != null && !_workbench.IsDisposed) _workbench.UseWaitCursor = false;
            }
        }

        private static string FormatComAwareError(Exception ex)
        {
            if (ex is COMException comEx && comEx.ErrorCode == ExcelEditModeHResult)
            {
                return "Excel is currently in cell Edit Mode. Press Esc or Enter in Excel first, then try again.";
            }
            return ex?.Message ?? "An unexpected Excel error occurred.";
        }

        private static string GetPerUserTempGraphDirectory()
        {
            string dataRoot = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            if (string.IsNullOrWhiteSpace(dataRoot))
            {
                dataRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OKO");
            }
            return Path.Combine(dataRoot, "TempGraphs");
        }

        private static void PruneOldTempGraphs(string dir)
        {
            try
            {
                DateTime cutoff = DateTime.UtcNow.AddHours(-24);
                foreach (string file in Directory.GetFiles(dir, "OKO_XL_DepMap_*.html"))
                {
                    try
                    {
                        if (File.GetLastWriteTimeUtc(file) < cutoff) File.Delete(file);
                    }
                    catch { }
                }
            }
            catch { }
        }

        private static bool IsSafeLocalHtmlFile(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return false;
            try
            {
                string full = Path.GetFullPath(path);
                if (full.StartsWith(@"\\", StringComparison.Ordinal)) return false;
                if (!File.Exists(full)) return false;
                if ((File.GetAttributes(full) & FileAttributes.ReparsePoint) != 0) return false;
                return full.EndsWith(".html", StringComparison.OrdinalIgnoreCase) ||
                       full.EndsWith(".htm", StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        private static string SanitizeFileStem(string name)
        {
            // Strip raw invalid chars FIRST before any extension trimming (avoids ArgumentException on crafted names!)
            string raw = name ?? "Workbook";
            int dot = raw.LastIndexOf('.');
            if (dot > 0)
            {
                string ext = raw.Substring(dot);
                if (string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(ext, ".xlsm", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(ext, ".xlsb", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(ext, ".xls", StringComparison.OrdinalIgnoreCase))
                {
                    raw = raw.Substring(0, dot);
                }
            }
            var sb = new StringBuilder();
            foreach (char c in raw)
            {
                if ((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '-' || c == '_')
                {
                    sb.Append(c);
                }
                else if (c == ' ')
                {
                    sb.Append('_');
                }
                if (sb.Length >= 40) break;
            }
            return sb.Length > 0 ? sb.ToString() : "Workbook";
        }

        public void Dispose()
        {
            _lastBundle = null;
            _lastDiff = null;
            _isBundleDirty = false;

            foreach (string tmp in _generatedTempGraphs)
            {
                try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
            }
            _generatedTempGraphs.Clear();

            if (_workbench != null)
            {
                try
                {
                    _workbench.ClearAnalysisData();
                    _workbench.ForceCloseForShutdown();
                    _workbench.Dispose();
                }
                catch { }
                _workbench = null;
            }
        }
    }
}
