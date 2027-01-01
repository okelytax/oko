using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Excel.Audit;
using OKO.Shared;

namespace OKO.Excel.Audit
{
    /// <summary>
    /// Hybrid OKO XL UI &amp; command coordinator:
    /// - Grid-companion workflows (Risks, Tracer, Pre-Share Hygiene) run inside a native dockable Excel
    ///   Custom Task Pane (<see cref="OkoXlSidePaneHost"/>, per SDI workbook window, with seamless fallback
    ///   to an Excel-owned modeless side window when ActiveX Custom Task Panes are unavailable).
    /// - Wide visual &amp; side-by-side workflows (2D Formula Map, Dependency Graph, Open XML Compare)
    ///   run inside the full-width Excel-owned <see cref="OkoXlWorkbenchForm"/> window.
    /// Guarantees full COM/task-pane/GDI+ disposal on workbook close and add-in disconnect.
    /// </summary>
    internal sealed class ExcelAuditCommands : IDisposable
    {
        private const int ExcelEditModeHResult = unchecked((int)0x800AC472);
        private const int RpcCallRejectedHResult = unchecked((int)0x80010001);
        private const string SidePaneProgId = "OKO.ExcelTaskPaneHost";
        private const string SidePaneTitle = "OKO XL — Audit / Trace";
        private const int DefaultSidePaneWidth = 430;
        public const string ActiveWorkbookCompareToken = "[Active Excel Workbook]";

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsWindow(IntPtr hWnd);

        private sealed class NativeSidePaneEntry
        {
            public long WindowHwnd;
            public dynamic TaskPane;
            public OkoXlSidePaneHost Control;
        }

        private sealed class ExcelOwnerWindow : IWin32Window
        {
            public IntPtr Handle { get; }
            public ExcelOwnerWindow(IntPtr handle) { Handle = handle; }
        }

        private readonly ExcelController _ctrl;
        private readonly List<string> _generatedTempGraphs = new List<string>();
        private readonly Dictionary<long, NativeSidePaneEntry> _nativeSidePanes = new Dictionary<long, NativeSidePaneEntry>();
        private ICTPFactory _ctpFactory;
        private OkoXlSidePaneFallbackForm _fallbackSidePaneForm;
        private OkoXlWorkbenchForm _workbench;
        private OkoXlAnalysisBundle _lastBundle;
        private WorkbookDiffReport _lastDiff;
        private bool _isBundleDirty;

        public ExcelAuditCommands(ExcelController ctrl)
        {
            _ctrl = ctrl ?? throw new ArgumentNullException(nameof(ctrl));
        }

        public OkoXlAnalysisBundle LastBundle => _lastBundle;
        public WorkbookDiffReport LastDiff => _lastDiff;

        public void SetCtpFactory(ICTPFactory factory)
        {
            _ctpFactory = factory;
        }

        public void MarkWorkbookDirty()
        {
            _isBundleDirty = true;
            try
            {
                if (_workbench != null && !_workbench.IsDisposed && _workbench.Visible && _lastBundle != null)
                {
                    _workbench.MarkDataStale();
                }
                foreach (var entry in _nativeSidePanes.Values)
                {
                    if (entry.Control != null && !entry.Control.IsDisposed)
                    {
                        entry.Control.MarkDataStale();
                    }
                }
                if (_fallbackSidePaneForm != null && !_fallbackSidePaneForm.IsDisposed && _fallbackSidePaneForm.Visible)
                {
                    _fallbackSidePaneForm.SidePaneControl?.MarkDataStale();
                }
            }
            catch { }
        }

        public void PruneClosedWindowPanes()
        {
            if (_nativeSidePanes.Count == 0) return;
            var deadKeys = new List<long>();
            foreach (var kv in _nativeSidePanes)
            {
                if (kv.Key != 0 && !IsWindow(new IntPtr(kv.Key)))
                {
                    deadKeys.Add(kv.Key);
                }
            }
            foreach (long key in deadKeys)
            {
                if (_nativeSidePanes.TryGetValue(key, out NativeSidePaneEntry entry))
                {
                    _nativeSidePanes.Remove(key);
                    ReleaseSidePaneEntry(entry, deletePane: false);
                }
            }
        }

        public void OnWorkbookActivated()
        {
            PruneClosedWindowPanes();
            try
            {
                if (_workbench != null && !_workbench.IsDisposed && _workbench.Visible)
                {
                    _workbench.SyncDefaultCompareActiveWorkbook(FormatActiveWorkbookCompareDisplay());
                }
            }
            catch { }
        }

        public void OnWorkbookClosing(object wb)
        {
            PruneClosedWindowPanes();
            if (wb == null) return;
            string closingFull = string.Empty;
            string closingName = string.Empty;
            try
            {
                dynamic dwb = wb;
                closingFull = Convert.ToString(dwb.FullName) ?? string.Empty;
                closingName = Convert.ToString(dwb.Name) ?? string.Empty;
            }
            catch { }

            if (_lastBundle?.Snapshot != null && WorkbookIdentityMatches(closingFull, closingName, _lastBundle.Snapshot.FullPath, _lastBundle.Snapshot.WorkbookName))
            {
                _lastBundle = null;
                _isBundleDirty = false;
                try { _workbench?.ClearAnalysisData(); } catch { }
            }

            // Independently evict closed workbook bundles held by any multi-window side pane (prevents 50-150 MB retention!)
            foreach (var entry in _nativeSidePanes.Values)
            {
                try
                {
                    var snap = entry.Control?.CurrentBundle?.Snapshot;
                    if (snap != null && WorkbookIdentityMatches(closingFull, closingName, snap.FullPath, snap.WorkbookName))
                    {
                        entry.Control.ClearAnalysisData();
                    }
                }
                catch { }
            }
            try
            {
                var fbSnap = _fallbackSidePaneForm?.SidePaneControl?.CurrentBundle?.Snapshot;
                if (fbSnap != null && WorkbookIdentityMatches(closingFull, closingName, fbSnap.FullPath, fbSnap.WorkbookName))
                {
                    _fallbackSidePaneForm.SidePaneControl.ClearAnalysisData();
                }
            }
            catch { }

            // Independently evict _lastDiff and Compare grid when a live-compared workbook closes (memory + client confidentiality!)
            if (_lastDiff != null)
            {
                bool matchesBase = _lastDiff.BaselineIsLiveSession &&
                    WorkbookIdentityMatches(closingFull, closingName, _lastDiff.BaselinePath, _lastDiff.BaselineWorkbookName);
                bool matchesRev = _lastDiff.RevisedIsLiveSession &&
                    WorkbookIdentityMatches(closingFull, closingName, _lastDiff.RevisedPath, _lastDiff.RevisedWorkbookName);
                if (matchesBase || matchesRev)
                {
                    _lastDiff = null;
                    try { _workbench?.ClearCompareData(); } catch { }
                }
            }

            try
            {
                if (_workbench != null && !_workbench.IsDisposed)
                {
                    // Refresh live label: if closing workbook is the active one, show "(no workbook open)" until another activates
                    string curActive = TryGetActiveWorkbookName();
                    string nextDisp = string.Equals(curActive, closingName, StringComparison.OrdinalIgnoreCase)
                        ? string.Empty
                        : FormatActiveWorkbookCompareDisplay();
                    _workbench.SyncDefaultCompareActiveWorkbook(nextDisp);
                }
            }
            catch { }
        }

        private static bool WorkbookIdentityMatches(string fullA, string nameA, string fullB, string nameB)
        {
            bool aRooted = IsQualifiedWorkbookPath(fullA);
            bool bRooted = IsQualifiedWorkbookPath(fullB);
            if (aRooted && bRooted)
            {
                return string.Equals(fullA.Trim(), fullB.Trim(), StringComparison.OrdinalIgnoreCase);
            }
            if (!string.IsNullOrEmpty(fullA) && !string.IsNullOrEmpty(fullB) &&
                string.Equals(fullA.Trim(), fullB.Trim(), StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
            return !string.IsNullOrEmpty(nameA) && !string.IsNullOrEmpty(nameB) &&
                   string.Equals(nameA.Trim(), nameB.Trim(), StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsQualifiedWorkbookPath(string pathOrUrl)
        {
            if (string.IsNullOrWhiteSpace(pathOrUrl)) return false;
            return pathOrUrl.IndexOf('\\') >= 0 || pathOrUrl.IndexOf('/') >= 0 || pathOrUrl.IndexOf(':') >= 0;
        }

        public void Execute(string tag)
        {
            switch (tag)
            {
                // Grid-companion audit & trace workflows -> Dockable Audit Side Pane
                case "ScanWorkbook":
                    RunScanIntoSidePane(AuditScanScope.WholeWorkbook, OkoXlSideTabKind.Risks);
                    break;
                case "ScanActiveSheet":
                    RunScanIntoSidePane(AuditScanScope.ActiveSheet, OkoXlSideTabKind.Risks);
                    break;
                case "PreShareHygiene":
                    RunScanIntoSidePane(AuditScanScope.WholeWorkbook, OkoXlSideTabKind.Hygiene);
                    break;
                case "CircularRefs":
                    RunScanIntoSidePane(AuditScanScope.WholeWorkbook, OkoXlSideTabKind.Risks, circularFilterOnly: true);
                    break;
                case "TracePrecedents":
                    RunTraceIntoSidePane(TraceDirection.Precedents);
                    break;
                case "TraceDependents":
                    RunTraceIntoSidePane(TraceDirection.Dependents);
                    break;
                case "OpenWorkbench":
                    ToggleOrShowSidePane();
                    break;

                // Wide visual & side-by-side comparison workflows -> Full-width Visualise & Compare window
                case "FormulaMap":
                    RunScanIntoVisualWindow(AuditScanScope.WholeWorkbook, OkoXlVisualTabKind.FormulaMap);
                    break;
                case "DependencyGraph":
                    RunScanIntoVisualWindow(AuditScanScope.WholeWorkbook, OkoXlVisualTabKind.DependencyGraph);
                    break;
                case "CompareWorkbooks":
                    OpenCompareTab();
                    break;

                // Standalone export & settings commands
                case "ExportHtmlGraph":
                    ExportAndOpenHtmlDependencyGraph();
                    break;
                case "ExportMapBook":
                    ExportFormulaMapWorkbook();
                    break;
                case "ExportAuditBook":
                    ExportAuditReportWorkbook();
                    break;
                case "OkoXlSettings":
                    ShowSettingsDialog();
                    break;
            }
        }

        public OkoXlAnalysisBundle RunAnalysis(AuditScanScope scope)
        {
            string activeSheet = string.Empty;
            dynamic activeSheetObj = null;
            try
            {
                activeSheetObj = _ctrl.App?.ActiveSheet;
                if (activeSheetObj != null) activeSheet = Convert.ToString(activeSheetObj.Name) ?? string.Empty;
            }
            catch { }
            finally { ComHelper.SafeRelease((object)activeSheetObj); }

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

            // Share one request-scoped formula parse cache across all 4 analyzers (eliminates 4x redundant lexing!)
            var parseCache = new Dictionary<string, ParsedFormulaInfo>(StringComparer.Ordinal);
            WorkbookAuditReport risk = WorkbookRiskAnalyzer.Analyze(snap, opts, parseCache);
            var maps = FormulaMapBuilder.BuildAll(snap, opts, risk.InconsistentCellKeys, risk.InconsistentCellKeysBySheet, parseCache);
            WorkbookDependencyGraph graph = DependencyGraphBuilder.Build(snap, risk, parseCache);
            WorkbookHygieneReport hygiene = WorkbookHygieneAnalyzer.Analyze(snap, parseCache);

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

        private PrecedentDependentTracer.ReverseDependencyIndex GetOrBuildReverseIndex(OkoXlAnalysisBundle bundle)
        {
            if (bundle?.Snapshot == null) return null;
            if (bundle.ReverseDependencyIndex == null)
            {
                bundle.ReverseDependencyIndex = PrecedentDependentTracer.BuildReverseDependencyIndex(bundle.Snapshot);
            }
            return bundle.ReverseDependencyIndex;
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

            // Always recapture if dirty (formula edited) OR active workbook changed OR previous scan was ActiveSheet-only!
            if (_isBundleDirty || !MatchesActiveWorkbook(_lastBundle) || _lastBundle?.Options?.Scope == AuditScanScope.ActiveSheet)
            {
                RunAnalysis(AuditScanScope.WholeWorkbook);
            }

            var reverseIdx = direction == TraceDirection.Dependents ? GetOrBuildReverseIndex(_lastBundle) : null;
            return PrecedentDependentTracer.Trace(_lastBundle.Snapshot, sheetName, row, col, direction, maxDepth, reverseIdx);
        }

        public static bool IsActiveWorkbookCompareInput(string input)
        {
            if (string.IsNullOrWhiteSpace(input)) return false;
            string s = input.Trim();
            return string.Equals(s, ActiveWorkbookCompareToken, StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(s, "ACTIVE", StringComparison.OrdinalIgnoreCase) ||
                   s.StartsWith(ActiveWorkbookCompareToken + " ", StringComparison.OrdinalIgnoreCase) ||
                   s.StartsWith(ActiveWorkbookCompareToken + ":", StringComparison.OrdinalIgnoreCase);
        }

        public string TryGetActiveWorkbookName()
        {
            dynamic wb = null;
            try
            {
                wb = _ctrl.App?.ActiveWorkbook;
                if (wb == null) return string.Empty;
                return (Convert.ToString(wb.Name) ?? string.Empty).Trim();
            }
            catch
            {
                return string.Empty;
            }
            finally
            {
                ComHelper.SafeRelease((object)wb);
            }
        }

        public string FormatActiveWorkbookCompareDisplay()
        {
            string name = TryGetActiveWorkbookName();
            return string.IsNullOrEmpty(name) ? string.Empty : $"{ActiveWorkbookCompareToken} — {name}";
        }

        public WorkbookDiffReport CompareOpenXmlFiles(string baselinePath, string revisedPath)
        {
            string baseInput = StripMatchingQuotes(baselinePath);
            string revInput = StripMatchingQuotes(revisedPath);
            bool baseActive = IsActiveWorkbookCompareInput(baseInput);
            bool revActive = IsActiveWorkbookCompareInput(revInput);

            if (baseActive && revActive)
            {
                throw new InvalidOperationException("Select a saved .xlsx or .xlsm file on one side to compare against the active Excel workbook.");
            }
            if (string.IsNullOrEmpty(baseInput) || string.IsNullOrEmpty(revInput))
            {
                throw new InvalidOperationException("Select both a Baseline workbook and a Revised workbook first.");
            }

            WorkbookAuditOptions opts = _ctrl.BuildAuditOptions(AuditScanScope.WholeWorkbook, string.Empty);
            // compareOnly=true skips unused hygiene COM probes, Formula2R1C1 3rd array read, and worksheet comment/table XML streams!
            WorkbookSnapshot bSnap = baseActive
                ? ExcelWorkbookSnapshotter.CaptureActiveWorkbook(_ctrl.App, opts, compareOnly: true)
                : OpenXmlWorkbookReader.ReadFromFile(baseInput, opts.MaxCellsPerSheet, compareOnly: true);
            WorkbookSnapshot rSnap = revActive
                ? ExcelWorkbookSnapshotter.CaptureActiveWorkbook(_ctrl.App, opts, compareOnly: true)
                : OpenXmlWorkbookReader.ReadFromFile(revInput, opts.MaxCellsPerSheet, compareOnly: true);

            _lastDiff = WorkbookDiffEngine.Compare(bSnap, rSnap, opts.CompareNumericTolerance);
            return _lastDiff;
        }

        private static string StripMatchingQuotes(string value)
        {
            string s = (value ?? string.Empty).Trim();
            if (s.Length >= 2 && s[0] == '"' && s[s.Length - 1] == '"')
            {
                s = s.Substring(1, s.Length - 2).Trim();
            }
            return s;
        }

        public void RescanIntoHybridUi(AuditScanScope scope)
        {
            UseWaitCursorOnActiveUi(() =>
            {
                try
                {
                    var bundle = RunAnalysis(scope);
                    SyncBundleToOpenSurfaces(bundle);
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowError("OKO XL - Scan", FormatComAwareError(ex));
                }
            });
        }

        public void TraceActiveCellIntoSidePane(TraceDirection direction, int maxDepth)
        {
            UseWaitCursorOnActiveUi(() =>
            {
                try
                {
                    TraceTreeNode root = TraceActiveCell(direction, maxDepth);
                    if (UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null) return;

                    OkoXlSidePaneHost sidePane = GetOrCreateAndShowSidePane(OkoXlSideTabKind.Tracer);
                    if (_lastBundle != null && sidePane != null && !ReferenceEquals(sidePane.CurrentBundle, _lastBundle))
                    {
                        sidePane.LoadAnalysisBundle(_lastBundle);
                    }
                    sidePane?.LoadTraceTree(root, direction);
                    SyncBundleToVisualWindowIfOpen(_lastBundle);
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowWarning("OKO XL - Tracer", FormatComAwareError(ex));
                }
            });
        }

        public void RetraceCellIntoSidePane(string sheetName, int row, int col, TraceDirection direction, int maxDepth)
        {
            if (string.IsNullOrWhiteSpace(sheetName) || row < 1 || col < 1) return;
            UseWaitCursorOnActiveUi(() =>
            {
                try
                {
                    EnsureBundleMatchesActiveWorkbook();
                    var reverseIdx = direction == TraceDirection.Dependents ? GetOrBuildReverseIndex(_lastBundle) : null;
                    TraceTreeNode root = PrecedentDependentTracer.Trace(_lastBundle.Snapshot, sheetName, row, col, direction, maxDepth, reverseIdx);
                    if (UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null) return;

                    OkoXlSidePaneHost sidePane = GetOrCreateAndShowSidePane(OkoXlSideTabKind.Tracer);
                    if (_lastBundle != null && sidePane != null && !ReferenceEquals(sidePane.CurrentBundle, _lastBundle))
                    {
                        sidePane.LoadAnalysisBundle(_lastBundle);
                    }
                    sidePane?.LoadTraceTree(root, direction);
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowWarning("OKO XL - Tracer", FormatComAwareError(ex));
                }
            });
        }

        public async void CompareOpenXmlFilesIntoWorkbench(string baselinePath, string revisedPath)
        {
            if (UiPrompts.IsHeadlessAutomation || UiPrompts.IsIsolatedTestSession || UiPrompts.AutomationHook != null)
            {
                UseWaitCursorOnActiveUi(() =>
                {
                    try
                    {
                        WorkbookDiffReport diff = CompareOpenXmlFiles(baselinePath, revisedPath);
                        EnsureVisualWindow();
                        _workbench.SyncDefaultCompareActiveWorkbook(FormatActiveWorkbookCompareDisplay());
                        _workbench.LoadCompareReport(diff);
                    }
                    catch (Exception ex)
                    {
                        UiPrompts.ShowError("OKO XL - Compare", "Could not compare workbooks: " + FormatComAwareError(ex));
                    }
                });
                return;
            }

            EnsureVisualWindow();
            bool hadWb = _workbench != null && !_workbench.IsDisposed && _workbench.Visible;
            if (hadWb) _workbench.UseWaitCursor = true;
            try
            {
                string baseInput = StripMatchingQuotes(baselinePath);
                string revInput = StripMatchingQuotes(revisedPath);
                bool baseActive = IsActiveWorkbookCompareInput(baseInput);
                bool revActive = IsActiveWorkbookCompareInput(revInput);

                if (baseActive && revActive)
                {
                    throw new InvalidOperationException("Select a saved .xlsx or .xlsm file on one side to compare against the active Excel workbook.");
                }
                if (string.IsNullOrEmpty(baseInput) || string.IsNullOrEmpty(revInput))
                {
                    throw new InvalidOperationException("Select both a Baseline workbook and a Revised workbook first.");
                }

                WorkbookAuditOptions opts = _ctrl.BuildAuditOptions(AuditScanScope.WholeWorkbook, string.Empty);

                // Capture any live Excel COM snapshot on Excel's STA UI thread, then offload Open XML ZIP reading + diffing!
                WorkbookSnapshot liveBase = baseActive
                    ? ExcelWorkbookSnapshotter.CaptureActiveWorkbook(_ctrl.App, opts, compareOnly: true)
                    : null;
                WorkbookSnapshot liveRev = revActive
                    ? ExcelWorkbookSnapshotter.CaptureActiveWorkbook(_ctrl.App, opts, compareOnly: true)
                    : null;

                WorkbookDiffReport diff = await Task.Run(() =>
                {
                    WorkbookSnapshot bSnap = liveBase ?? OpenXmlWorkbookReader.ReadFromFile(baseInput, opts.MaxCellsPerSheet, compareOnly: true);
                    WorkbookSnapshot rSnap = liveRev ?? OpenXmlWorkbookReader.ReadFromFile(revInput, opts.MaxCellsPerSheet, compareOnly: true);
                    return WorkbookDiffEngine.Compare(bSnap, rSnap, opts.CompareNumericTolerance);
                });

                _lastDiff = diff;
                if (_workbench != null && !_workbench.IsDisposed)
                {
                    _workbench.SyncDefaultCompareActiveWorkbook(FormatActiveWorkbookCompareDisplay());
                    _workbench.LoadCompareReport(diff);
                }
            }
            catch (Exception ex)
            {
                OkoDiagnostics.LogException("Excel.Audit.Compare", ex);
                UiPrompts.ShowError("OKO XL - Compare", "Could not compare workbooks: " + FormatComAwareError(ex));
            }
            finally
            {
                if (hadWb && _workbench != null && !_workbench.IsDisposed) _workbench.UseWaitCursor = false;
            }
        }

        public void ShowSidePane(OkoXlSideTabKind tab)
        {
            if (UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null) return;
            OkoXlSidePaneHost host = GetOrCreateAndShowSidePane(tab);
            if (host != null && _lastBundle != null && !ReferenceEquals(host.CurrentBundle, _lastBundle) && MatchesActiveWorkbook(_lastBundle))
            {
                host.LoadAnalysisBundle(_lastBundle);
            }
        }

        public void ExportAuditReportWorkbook()
        {
            UseWaitCursorOnActiveUi(() =>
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
            UseWaitCursorOnActiveUi(() =>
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
            if (diff == null) return;
            UseWaitCursorOnActiveUi(() =>
            {
                try
                {
                    bool redactHidden = ShouldRedactHiddenSheetsForCompareExport(diff);
                    ExcelAuditReportExporter.ExportCompareReportWorkbook(_ctrl.App, diff, redactHidden);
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
                    if (!LocalPathGuard.TryValidateLocalPath(outPath, out string fullOut, out string pathErr))
                    {
                        throw new ArgumentException(pathErr);
                    }
                    if (!fullOut.EndsWith(".html", StringComparison.OrdinalIgnoreCase) &&
                        !fullOut.EndsWith(".htm", StringComparison.OrdinalIgnoreCase))
                    {
                        throw new ArgumentException("HTML graph export target must be a local .html or .htm file.");
                    }
                    string parent = Path.GetDirectoryName(fullOut);
                    if (!string.IsNullOrEmpty(parent) && !Directory.Exists(parent)) Directory.CreateDirectory(parent);
                    LocalPathGuard.WriteAllTextAtomic(fullOut, html);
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
                if (_lastBundle != null && HasAnyVisibleSurface())
                {
                    RescanIntoHybridUi(_lastBundle.Options?.Scope ?? AuditScanScope.WholeWorkbook);
                }
            }
        }

        public string TryGetActiveWorkbookSavedPath()
        {
            dynamic wb = null;
            try
            {
                wb = _ctrl.App?.ActiveWorkbook;
                if (wb == null) return string.Empty;
                string full = Convert.ToString(wb.FullName) ?? string.Empty;
                if (OpenXmlWorkbookReader.TryValidateLocalWorkbookPath(full, requireWorkbookExtension: true, out string safePath) &&
                    File.Exists(safePath))
                {
                    return safePath;
                }
            }
            catch { }
            finally { ComHelper.SafeRelease((object)wb); }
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
                                if (WorkbookIdentityMatches(wantPath, wantName, cFull, cName))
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
                        string displayWb = !string.IsNullOrEmpty(wantName) ? wantName : SafeExtractWorkbookName(wantPath);
                        UiPrompts.ShowInfo("OKO XL - Workbook Not Open",
                            $"Workbook '{displayWb}' is not currently open in Excel. Open it to jump directly to {sheetName}!{cleanAddr}.");
                        return;
                    }
                }
                else
                {
                    targetWb = _ctrl.App?.ActiveWorkbook;
                    releaseTargetWb = targetWb != null;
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

        // ---- Hybrid Surface Routing & Native Custom Task Pane Management ----

        private void RunScanIntoSidePane(AuditScanScope scope, OkoXlSideTabKind targetTab, bool circularFilterOnly = false)
        {
            UseWaitCursorOnActiveUi(() =>
            {
                try
                {
                    var bundle = RunAnalysis(scope);
                    if (UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null) return;

                    OkoXlSidePaneHost host = GetOrCreateAndShowSidePane(targetTab);
                    host?.LoadAnalysisBundle(bundle);
                    if (circularFilterOnly)
                    {
                        host?.FilterRisksToCircularOnly();
                    }
                    SyncBundleToVisualWindowIfOpen(bundle);
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowError("OKO XL - Scan", FormatComAwareError(ex));
                }
            });
        }

        private void RunTraceIntoSidePane(TraceDirection direction)
        {
            TraceActiveCellIntoSidePane(direction, 5);
        }

        private void RunScanIntoVisualWindow(AuditScanScope scope, OkoXlVisualTabKind targetTab)
        {
            UseWaitCursorOnActiveUi(() =>
            {
                try
                {
                    OkoXlAnalysisBundle bundle = (_lastBundle != null && !_isBundleDirty && MatchesActiveWorkbook(_lastBundle) && _lastBundle.Options?.Scope == scope)
                        ? _lastBundle
                        : RunAnalysis(scope);

                    if (UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null) return;

                    EnsureVisualWindow();
                    _workbench.LoadAnalysisBundle(bundle);
                    ShowVisualWindow(targetTab);
                    SyncBundleToOpenSidePanes(bundle);
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowError("OKO XL - Scan", FormatComAwareError(ex));
                }
            });
        }

        private void OpenCompareTab()
        {
            if (UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null) return;
            EnsureVisualWindow();
            _workbench.SyncDefaultCompareActiveWorkbook(FormatActiveWorkbookCompareDisplay());
            ShowVisualWindow(OkoXlVisualTabKind.Compare);
        }

        private void ToggleOrShowSidePane()
        {
            if (UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null) return;
            PruneClosedWindowPanes();

            long hwnd = TryGetActiveWindowHwnd();
            if (hwnd != 0 && _nativeSidePanes.TryGetValue(hwnd, out NativeSidePaneEntry existing))
            {
                try
                {
                    bool currentlyVisible = Convert.ToBoolean(existing.TaskPane.Visible);
                    existing.TaskPane.Visible = !currentlyVisible;
                    if (!currentlyVisible && _lastBundle != null && !ReferenceEquals(existing.Control?.CurrentBundle, _lastBundle) && MatchesActiveWorkbook(_lastBundle))
                    {
                        existing.Control?.LoadAnalysisBundle(_lastBundle);
                    }
                    return;
                }
                catch
                {
                    _nativeSidePanes.Remove(hwnd);
                    ReleaseSidePaneEntry(existing, deletePane: false);
                }
            }

            if (_ctpFactory == null && _fallbackSidePaneForm != null && !_fallbackSidePaneForm.IsDisposed && _fallbackSidePaneForm.Visible)
            {
                _fallbackSidePaneForm.Hide();
                return;
            }

            ShowSidePane(OkoXlSideTabKind.Risks);
        }

        /// <summary>
        /// Gets or creates a native Excel Custom Task Pane anchored to the active SDI Excel window.
        /// Falls back seamlessly to <see cref="OkoXlSidePaneFallbackForm"/> if <see cref="ICTPFactory"/>
        /// is unavailable or blocked by enterprise ActiveX policy.
        /// </summary>
        private OkoXlSidePaneHost GetOrCreateAndShowSidePane(OkoXlSideTabKind targetTab)
        {
            PruneClosedWindowPanes();

            if (_ctpFactory != null)
            {
                dynamic activeWindow = null;
                try
                {
                    activeWindow = _ctrl.App?.ActiveWindow;
                    long hwnd = TryGetWindowHwnd(activeWindow);

                    if (hwnd != 0 && _nativeSidePanes.TryGetValue(hwnd, out NativeSidePaneEntry existing))
                    {
                        try
                        {
                            existing.Control?.SelectTab(targetTab);
                            existing.TaskPane.Visible = true;
                            return existing.Control;
                        }
                        catch
                        {
                            _nativeSidePanes.Remove(hwnd);
                            ReleaseSidePaneEntry(existing, deletePane: false);
                        }
                    }

                    if (activeWindow != null && hwnd != 0)
                    {
                        dynamic pane = _ctpFactory.CreateCTP(SidePaneProgId, SidePaneTitle, (object)activeWindow);
                        if (pane != null)
                        {
                            bool committed = false;
                            OkoXlSidePaneHost host = null;
                            try
                            {
                                host = pane.ContentControl as OkoXlSidePaneHost;
                                if (host != null)
                                {
                                    host.AttachCommands(this);
                                    host.SelectTab(targetTab);
                                    try { pane.DockPositionRestrict = (int)MsoCTPDockPositionRestrict.NoHorizontal; } catch { }
                                    try { pane.DockPosition = (int)MsoCTPDockPosition.Right; } catch { }
                                    try { pane.Width = DefaultSidePaneWidth; } catch { }
                                    pane.Visible = true;
                                    try { pane.Width = DefaultSidePaneWidth; } catch { }

                                    _nativeSidePanes[hwnd] = new NativeSidePaneEntry
                                    {
                                        WindowHwnd = hwnd,
                                        TaskPane = pane,
                                        Control = host
                                    };
                                    committed = true;
                                    return host;
                                }
                            }
                            finally
                            {
                                if (!committed)
                                {
                                    try { pane.Visible = false; } catch { }
                                    try { pane.Delete(); } catch { }
                                    if (host != null) { try { if (!host.IsDisposed) host.Dispose(); } catch { } }
                                    ComHelper.SafeRelease((object)pane);
                                }
                            }
                        }
                    }
                }
                catch
                {
                    // ActiveX / CTP unavailable or blocked by policy -> fall through to Excel-owned modeless side window
                }
                finally
                {
                    ComHelper.SafeRelease((object)activeWindow);
                }
            }

            return ShowFallbackSidePaneWindow(targetTab);
        }

        private OkoXlSidePaneHost ShowFallbackSidePaneWindow(OkoXlSideTabKind targetTab)
        {
            if (_fallbackSidePaneForm == null || _fallbackSidePaneForm.IsDisposed)
            {
                _fallbackSidePaneForm = new OkoXlSidePaneFallbackForm(this);
            }
            _fallbackSidePaneForm.SidePaneControl.SelectTab(targetTab);

            if (!_fallbackSidePaneForm.Visible)
            {
                IWin32Window owner = GetExcelOwnerWindow();
                if (owner != null) _fallbackSidePaneForm.Show(owner);
                else _fallbackSidePaneForm.Show();
            }
            else
            {
                if (_fallbackSidePaneForm.WindowState == FormWindowState.Minimized)
                {
                    _fallbackSidePaneForm.WindowState = FormWindowState.Normal;
                }
                _fallbackSidePaneForm.BringToFront();
            }
            return _fallbackSidePaneForm.SidePaneControl;
        }

        private void SyncBundleToOpenSurfaces(OkoXlAnalysisBundle bundle)
        {
            SyncBundleToVisualWindowIfOpen(bundle);
            SyncBundleToOpenSidePanes(bundle);
        }

        private void SyncBundleToVisualWindowIfOpen(OkoXlAnalysisBundle bundle)
        {
            if (bundle != null && _workbench != null && !_workbench.IsDisposed && _workbench.Visible)
            {
                _workbench.LoadAnalysisBundle(bundle);
            }
        }

        private void SyncBundleToOpenSidePanes(OkoXlAnalysisBundle bundle)
        {
            if (bundle == null) return;
            long activeHwnd = TryGetActiveWindowHwnd();
            if (activeHwnd != 0 && _nativeSidePanes.TryGetValue(activeHwnd, out NativeSidePaneEntry activeEntry))
            {
                try { activeEntry.Control?.LoadAnalysisBundle(bundle); } catch { }
            }
            if (_fallbackSidePaneForm != null && !_fallbackSidePaneForm.IsDisposed && _fallbackSidePaneForm.Visible)
            {
                try { _fallbackSidePaneForm.SidePaneControl?.LoadAnalysisBundle(bundle); } catch { }
            }
        }

        private bool HasAnyVisibleSurface()
        {
            if (_workbench != null && !_workbench.IsDisposed && _workbench.Visible) return true;
            if (_fallbackSidePaneForm != null && !_fallbackSidePaneForm.IsDisposed && _fallbackSidePaneForm.Visible) return true;
            foreach (var entry in _nativeSidePanes.Values)
            {
                try { if (Convert.ToBoolean(entry.TaskPane.Visible)) return true; } catch { }
            }
            return false;
        }

        private long TryGetActiveWindowHwnd()
        {
            dynamic win = null;
            try
            {
                win = _ctrl.App?.ActiveWindow;
                return TryGetWindowHwnd(win);
            }
            catch { return 0; }
            finally { ComHelper.SafeRelease((object)win); }
        }

        private static long TryGetWindowHwnd(dynamic window)
        {
            if (window == null) return 0;
            try { return Convert.ToInt64(window.Hwnd); }
            catch { return 0; }
        }

        private static void ReleaseSidePaneEntry(NativeSidePaneEntry entry, bool deletePane)
        {
            if (entry == null) return;
            if (deletePane && entry.TaskPane != null)
            {
                try { entry.TaskPane.Visible = false; } catch { }
                try { entry.TaskPane.Delete(); } catch { }
            }
            if (entry.Control != null)
            {
                try { if (!entry.Control.IsDisposed) entry.Control.Dispose(); } catch { }
                entry.Control = null;
            }
            ComHelper.SafeRelease((object)entry.TaskPane);
            entry.TaskPane = null;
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
            dynamic wb = null;
            try
            {
                wb = _ctrl.App?.ActiveWorkbook;
                if (wb == null) return false;
                string activeFull = Convert.ToString(wb.FullName) ?? string.Empty;
                string activeName = Convert.ToString(wb.Name) ?? string.Empty;
                return WorkbookIdentityMatches(activeFull, activeName, bundle.Snapshot.FullPath, bundle.Snapshot.WorkbookName);
            }
            catch
            {
                return false;
            }
            finally
            {
                ComHelper.SafeRelease((object)wb);
            }
        }

        private static bool ShouldRedactHiddenSheetsForCompareExport(WorkbookDiffReport diff)
        {
            if (diff == null || !diff.HasHiddenSheets || UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null)
            {
                return false;
            }
            int hiddenCount = diff.SheetSummaries.Count(s =>
                s.BaselineVisibility != SheetVisibilityKind.Visible || s.RevisedVisibility != SheetVisibilityKind.Visible);
            return UiPrompts.ShowConfirm("OKO XL - Hidden Worksheets Detected",
                $"One or both compared workbooks contain {Math.Max(1, hiddenCount)} hidden or very-hidden worksheet(s).\n\n" +
                $"Click YES to redact hidden/very-hidden sheet formulas/values and strip local folder paths in the exported Compare Report (recommended before external sharing).\n" +
                $"Click NO to include all hidden-sheet details and full file paths for internal review.");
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

        private void EnsureVisualWindow()
        {
            if (_workbench == null || _workbench.IsDisposed)
            {
                _workbench = new OkoXlWorkbenchForm(this);
            }
        }

        internal IntPtr TryGetExcelOwnerHwnd()
        {
            try
            {
                long hwndVal = Convert.ToInt64(_ctrl.App.Hwnd);
                if (hwndVal != 0) return new IntPtr(hwndVal);
            }
            catch { }
            return IntPtr.Zero;
        }

        private IWin32Window GetExcelOwnerWindow()
        {
            IntPtr hwnd = TryGetExcelOwnerHwnd();
            return hwnd != IntPtr.Zero ? new ExcelOwnerWindow(hwnd) : null;
        }

        private void ShowVisualWindow(OkoXlVisualTabKind tab)
        {
            if (UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null) return;
            EnsureVisualWindow();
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

        private void UseWaitCursorOnActiveUi(Action action)
        {
            bool hadWb = _workbench != null && !_workbench.IsDisposed && _workbench.Visible;
            bool hadFb = _fallbackSidePaneForm != null && !_fallbackSidePaneForm.IsDisposed && _fallbackSidePaneForm.Visible;
            if (hadWb) _workbench.UseWaitCursor = true;
            if (hadFb) _fallbackSidePaneForm.UseWaitCursor = true;
            try { action(); }
            finally
            {
                if (hadWb && _workbench != null && !_workbench.IsDisposed) _workbench.UseWaitCursor = false;
                if (hadFb && _fallbackSidePaneForm != null && !_fallbackSidePaneForm.IsDisposed) _fallbackSidePaneForm.UseWaitCursor = false;
            }
        }

        internal static string SafeExtractWorkbookName(string pathOrUrl)
        {
            if (string.IsNullOrWhiteSpace(pathOrUrl)) return string.Empty;
            string s = pathOrUrl.Trim();
            int qIdx = s.IndexOf('?');
            if (qIdx >= 0) s = s.Substring(0, qIdx);
            int sep = s.LastIndexOfAny(new[] { '\\', '/' });
            return sep >= 0 && sep + 1 < s.Length ? s.Substring(sep + 1) : s;
        }

        private static string FormatComAwareError(Exception ex)
        {
            if (ex is COMException comEx && (comEx.ErrorCode == ExcelEditModeHResult || comEx.ErrorCode == RpcCallRejectedHResult))
            {
                return "Excel is currently busy or in cell Edit Mode. Press Esc or Enter in Excel first, then try again.";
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

            // Cleanly hide, delete, dispose, and release every per-window native Excel Custom Task Pane
            var allEntries = _nativeSidePanes.Values.ToList();
            _nativeSidePanes.Clear();
            foreach (var entry in allEntries)
            {
                ReleaseSidePaneEntry(entry, deletePane: true);
            }
            _ctpFactory = null;

            if (_fallbackSidePaneForm != null)
            {
                try { _fallbackSidePaneForm.ForceCloseForShutdown(); } catch { }
                try { if (!_fallbackSidePaneForm.IsDisposed) _fallbackSidePaneForm.Dispose(); } catch { }
                _fallbackSidePaneForm = null;
            }

            if (_workbench != null)
            {
                try { _workbench.ForceCloseForShutdown(); } catch { }
                try { if (!_workbench.IsDisposed) _workbench.Dispose(); } catch { }
                _workbench = null;
            }
        }
    }
}
