using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Excel.Audit;

namespace OKO.Excel.Audit
{
    internal enum OkoXlVisualTabKind
    {
        FormulaMap = 0,
        DependencyGraph = 1,
        Compare = 2
    }

    /// <summary>
    /// High-DPI modeless WinForms window owned by Excel's HWND, dedicated to the wide visual &amp; side-by-side
    /// OKO XL views (1. 2D Formula Map, 2. Interactive GDI+ Dependency Graph, 3. Open XML Workbook Compare).
    /// Grid-companion workflows (Risks, Tracer, Hygiene) live in the native dockable <see cref="OkoXlSidePaneHost"/>.
    /// </summary>
    internal sealed class OkoXlWorkbenchForm : Form
    {
        private readonly ExcelAuditCommands _commands;
        private readonly Font _baseFont;
        private readonly Font _boldFont;
        private readonly Font _monoFont;
        private readonly ToolTip _toolTip = new ToolTip();

        private ContextMenuStrip _exportCtx;
        private bool _allowRealClose;
        private bool _disposed;
        private OkoXlAnalysisBundle _bundle;
        private WorkbookDiffReport _lastDiff;
        private string _compareSheetFilter;

        // Top bar
        private ComboBox _cmbScope;
        private Button _btnRescan;
        private ToolStripItem _mnuExportAudit;
        private ToolStripItem _mnuExportMap;
        private ToolStripItem _mnuExportHtml;
        private ToolStripItem _mnuExportCompare;
        private Label _lblStatusBadge;
        private Label _lblWarningsBadge;
        private TabControl _tabs;

        // Tab 1: Formula Map
        private ComboBox _cmbMapSheet;
        private TrackBar _trkMapZoom;
        private Label _lblMapStats;
        private Label _lblMapHover;
        private FormulaMapCanvas _mapCanvas;

        // Tab 2: Dependency Graph
        private DependencyGraphCanvas _graphCanvas;
        private Label _lblGraphSelection;
        private ListView _lvGraphLinks;

        // Tab 3: Compare
        private TextBox _txtBaseFile;
        private TextBox _txtRevFile;
        private Button _btnExportCompareTab;
        private Label _lblCompareSummary;
        private ComboBox _cmbCompareFilter;
        private ListView _lvCompareSheets;
        private ListView _lvCompareDiffs;

        public OkoXlWorkbenchForm(ExcelAuditCommands commands)
        {
            _commands = commands ?? throw new ArgumentNullException(nameof(commands));
            _baseFont = SystemFonts.MessageBoxFont;
            _boldFont = new Font(_baseFont, FontStyle.Bold);
            _monoFont = new Font("Consolas", 8.75f);

            UiPrompts.BeginDialogLayout(this, _baseFont);
            Text = "OKO XL — Visualise & Compare";
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new Size(860, 560);
            ShowInTaskbar = true;
            KeyPreview = true;

            BuildLayout();
            UiPrompts.EndDialogLayout(this, new Size(1104, 701));
            FormClosing += OnWorkbenchClosing;
            KeyDown += OnWorkbenchKeyDown;
        }

        public OkoXlAnalysisBundle CurrentBundle => _bundle;

        public void ForceCloseForShutdown()
        {
            _allowRealClose = true;
            try
            {
                if (!IsDisposed) Close();
            }
            catch { }
        }

        public void ClearAnalysisData()
        {
            _bundle = null;
            if (IsDisposed) return;
            try
            {
                Text = "OKO XL — Visualise & Compare";
                _lblStatusBadge.Text = "No scan loaded — click Rescan (F5) to inspect the active workbook.";
                _lblStatusBadge.ForeColor = Color.FromArgb(0x47, 0x55, 0x69);
                ResetRescanButtonStyle();
                _lblWarningsBadge.Visible = false;
                _cmbMapSheet?.Items.Clear();
                _mapCanvas?.SetData(null, null);
                _graphCanvas?.SetGraph(null);
                _lvGraphLinks?.Items.Clear();
            }
            catch { }
        }

        public void MarkDataStale()
        {
            if (IsDisposed || _bundle == null) return;
            try
            {
                _lblStatusBadge.Text = "Edited in Excel — press F5 or Rescan to refresh";
                _lblStatusBadge.ForeColor = Color.FromArgb(0xB4, 0x53, 0x09);
                if (_btnRescan != null)
                {
                    _btnRescan.BackColor = Color.FromArgb(0xFE, 0xF3, 0xC7);
                    _btnRescan.Font = _boldFont;
                }
            }
            catch { }
        }

        private void ResetRescanButtonStyle()
        {
            if (_btnRescan == null) return;
            _btnRescan.UseVisualStyleBackColor = true;
            _btnRescan.Font = _baseFont;
        }

        protected override void Dispose(bool disposing)
        {
            // Dispose child controls FIRST via base.Dispose(disposing) while fonts are still alive!
            base.Dispose(disposing);
            if (disposing && !_disposed)
            {
                _disposed = true;
                _bundle = null;
                _lastDiff = null;
                _exportCtx?.Dispose();
                _exportCtx = null;
                _toolTip?.Dispose();
                _boldFont?.Dispose();
                _monoFont?.Dispose();
                _baseFont?.Dispose();
            }
        }

        private void OnWorkbenchClosing(object sender, FormClosingEventArgs e)
        {
            if (!_allowRealClose && e.CloseReason == CloseReason.UserClosing)
            {
                e.Cancel = true;
                Hide();
            }
        }

        private void OnWorkbenchKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F5)
            {
                _commands.RescanIntoHybridUi(_cmbScope.SelectedIndex == 1 ? AuditScanScope.ActiveSheet : AuditScanScope.WholeWorkbook);
                e.Handled = true;
                return;
            }
            if (e.KeyCode == Keys.Escape && !(ActiveControl is TextBox))
            {
                Hide();
                e.Handled = true;
            }
        }

        public void SelectTab(OkoXlVisualTabKind kind)
        {
            int idx = (int)kind;
            if (idx >= 0 && idx < _tabs.TabCount)
            {
                _tabs.SelectedIndex = idx;
            }
        }

        public void LoadAnalysisBundle(OkoXlAnalysisBundle bundle)
        {
            _bundle = bundle;
            if (bundle == null || IsDisposed) return;

            Text = $"OKO XL — Visualise & Compare — {bundle.Snapshot?.WorkbookName ?? "Workbook"}";
            _cmbScope.SelectedIndex = bundle.Options?.Scope == AuditScanScope.ActiveSheet ? 1 : 0;
            ResetRescanButtonStyle();

            var rr = bundle.RiskReport;
            string scannedAt = DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
            _lblStatusBadge.Text = $"High Risk: {rr.HighRiskCount}  |  Weakness: {rr.WeaknessCount}  |  Observation: {rr.ObservationCount}  (scanned {scannedAt})";
            _lblStatusBadge.ForeColor = rr.HighRiskCount > 0 ? Color.FromArgb(0x99, 0x1B, 0x1B) : Color.FromArgb(0x16, 0x65, 0x34);

            var warnings = bundle.Snapshot?.Warnings;
            if (warnings != null && warnings.Count > 0)
            {
                _lblWarningsBadge.Text = $"⚠ {warnings.Count} scan note(s)";
                _lblWarningsBadge.Visible = true;
                _toolTip.SetToolTip(_lblWarningsBadge, string.Join(Environment.NewLine, warnings));
            }
            else
            {
                _lblWarningsBadge.Visible = false;
            }

            PopulateFormulaMapTab(bundle);
            PopulateDependencyGraphTab(bundle);
        }

        public void SyncDefaultCompareActiveWorkbook(string activeDisplay)
        {
            if (IsDisposed || _txtBaseFile == null || _txtRevFile == null) return;
            if (ExcelAuditCommands.IsActiveWorkbookCompareInput(_txtBaseFile.Text))
            {
                if (!string.IsNullOrEmpty(activeDisplay)) _txtBaseFile.Text = activeDisplay;
                return;
            }
            if (ExcelAuditCommands.IsActiveWorkbookCompareInput(_txtRevFile.Text))
            {
                if (!string.IsNullOrEmpty(activeDisplay)) _txtRevFile.Text = activeDisplay;
                return;
            }
            if (string.IsNullOrWhiteSpace(_txtRevFile.Text) && !string.IsNullOrEmpty(activeDisplay))
            {
                _txtRevFile.Text = activeDisplay;
            }
        }

        public void LoadCompareReport(WorkbookDiffReport diff)
        {
            _lastDiff = diff;
            _compareSheetFilter = null;
            if (_btnExportCompareTab != null) _btnExportCompareTab.Enabled = diff != null;
            SelectTab(OkoXlVisualTabKind.Compare);
            if (diff == null) return;

            UpdateCompareSummaryBanner();

            _lvCompareSheets.BeginUpdate();
            _lvCompareSheets.Items.Clear();
            foreach (var s in diff.SheetSummaries)
            {
                var lvi = new ListViewItem(new[]
                {
                    s.SheetName, s.Status,
                    s.InsertedRows.ToString(CultureInfo.InvariantCulture),
                    s.DeletedRows.ToString(CultureInfo.InvariantCulture),
                    s.InsertedCols.ToString(CultureInfo.InvariantCulture),
                    s.DeletedCols.ToString(CultureInfo.InvariantCulture),
                    s.FormulaChanges.ToString(CultureInfo.InvariantCulture),
                    s.ValueChanges.ToString(CultureInfo.InvariantCulture),
                    s.AddedCells.ToString(CultureInfo.InvariantCulture),
                    s.RemovedCells.ToString(CultureInfo.InvariantCulture),
                    string.Join("; ", s.ShiftNotes)
                })
                { Tag = s.SheetName };
                if (s.FormulaChanges > 0 || !string.Equals(s.Status, "Matched", StringComparison.Ordinal))
                {
                    lvi.ForeColor = Color.FromArgb(0x99, 0x1B, 0x1B);
                }
                _lvCompareSheets.Items.Add(lvi);
            }
            _lvCompareSheets.EndUpdate();

            RefreshCompareDiffsList();
        }

        private void UpdateCompareSummaryBanner()
        {
            if (_lastDiff == null || _lblCompareSummary == null) return;
            string modeNote = (_lastDiff.BaselineIsLiveSession || _lastDiff.RevisedIsLiveSession)
                ? "Live Excel vs File  |  "
                : string.Empty;
            string truncNote = _lastDiff.CellDiffsTruncated
                ? $"  |  (First {_lastDiff.CellDiffs.Count:N0} of {_lastDiff.UncappedCellDiffCount:N0})"
                : string.Empty;
            string sheetNote = string.IsNullOrEmpty(_compareSheetFilter)
                ? string.Empty
                : $"  |  Filtered to '{_compareSheetFilter}' (double-click sheet again to clear)";
            if (_lastDiff.TotalDifferences == 0)
            {
                _lblCompareSummary.Text = $"{modeNote}Workbooks are identical within tolerance (0 differences)   |   VBA: {_lastDiff.VbaStatus}{sheetNote}";
                _lblCompareSummary.ForeColor = Color.FromArgb(0x16, 0x65, 0x34);
            }
            else
            {
                _lblCompareSummary.Text =
                    $"{modeNote}Diffs: {_lastDiff.TotalDifferences:N0}  |  VBA: {_lastDiff.VbaStatus}  |  Structure: {_lastDiff.StructuralDiffs.Count}  |  Names: {_lastDiff.DefinedNameDiffs.Count}  |  Links: {_lastDiff.ExternalLinkDiffs.Count}{truncNote}{sheetNote}";
                _lblCompareSummary.ForeColor = Color.FromArgb(0x99, 0x1B, 0x1B);
            }
            string tip = _lastDiff.Warnings != null && _lastDiff.Warnings.Count > 0
                ? _lblCompareSummary.Text + Environment.NewLine + Environment.NewLine + string.Join(Environment.NewLine, _lastDiff.Warnings)
                : _lblCompareSummary.Text;
            _toolTip.SetToolTip(_lblCompareSummary, tip);
        }

        private void JumpToBundleCell(string sheetName, string rangeAddress)
        {
            _commands.JumpToCell(
                sheetName,
                rangeAddress,
                _bundle?.Snapshot?.FullPath,
                _bundle?.Snapshot?.WorkbookName);
        }

        private void BuildLayout()
        {
            // DPI-safe AutoSize TableLayoutPanel top bar (warnings column collapses to 0px when hidden — zero overlap at any width or DPI!)
            var topBar = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 8,
                RowCount = 1,
                BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9),
                Padding = new Padding(8, 6, 8, 6)
            };
            for (int c = 0; c < 7; c++) topBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            topBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            topBar.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var lblScope = new Label { Text = "Scope:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(2, 0, 4, 0) };
            int scopeWidth = Math.Max(126, TextRenderer.MeasureText("Whole Workbook", _baseFont).Width + SystemInformation.VerticalScrollBarWidth + 16);
            _cmbScope = new ComboBox { Width = scopeWidth, DropDownStyle = ComboBoxStyle.DropDownList, Anchor = AnchorStyles.Left, Margin = new Padding(0, 1, 6, 1) };
            _cmbScope.Items.AddRange(new object[] { "Whole Workbook", "Active Sheet" });
            _cmbScope.SelectedIndex = 0;
            _toolTip.SetToolTip(_cmbScope, "Choose whether Rescan inspects the whole workbook or only the active worksheet.");

            _btnRescan = new Button
            {
                Text = "Rescan",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(6, 2, 6, 2),
                Margin = new Padding(0, 0, 6, 0),
                Anchor = AnchorStyles.Left
            };
            _btnRescan.Click += (s, e) => _commands.RescanIntoHybridUi(_cmbScope.SelectedIndex == 1 ? AuditScanScope.ActiveSheet : AuditScanScope.WholeWorkbook);
            _toolTip.SetToolTip(_btnRescan, "Re-read the active workbook and refresh both the Visualise window and Audit Side Pane (F5).");

            var btnSidePane = new Button
            {
                Text = "Audit Side Pane",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(6, 2, 6, 2),
                Margin = new Padding(0, 0, 6, 0),
                Anchor = AnchorStyles.Left
            };
            btnSidePane.Click += (s, e) => _commands.ShowSidePane(OkoXlSideTabKind.Risks);
            _toolTip.SetToolTip(btnSidePane, "Open the dockable Audit Side Pane (Risks, Tracer & Pre-Share Hygiene) beside your Excel sheet.");

            var btnExportMenu = new Button
            {
                Text = "Export ▼",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(6, 2, 6, 2),
                Margin = new Padding(0, 0, 6, 0),
                Anchor = AnchorStyles.Left
            };
            _exportCtx = new ContextMenuStrip();
            _mnuExportAudit = _exportCtx.Items.Add("Export Audit Report Workbook (.xlsx)", null, (s, e) => _commands.ExportAuditReportWorkbook());
            _mnuExportMap = _exportCtx.Items.Add("Export 1:1 Formula Map Workbook (.xlsx)", null, (s, e) => _commands.ExportFormulaMapWorkbook());
            _mnuExportHtml = _exportCtx.Items.Add("Export Interactive Offline HTML Dependency Graph", null, (s, e) => _commands.ExportAndOpenHtmlDependencyGraph());
            _exportCtx.Items.Add(new ToolStripSeparator());
            _mnuExportCompare = _exportCtx.Items.Add("Export Workbook Compare Report (.xlsx)", null, (s, e) => { if (_lastDiff != null) _commands.ExportCompareReportWorkbook(_lastDiff); });
            _exportCtx.Opening += (s, e) =>
            {
                bool hasDiff = _lastDiff != null;
                _mnuExportCompare.Enabled = hasDiff;
                _mnuExportCompare.Text = hasDiff
                    ? "Export Workbook Compare Report (.xlsx)"
                    : "Export Workbook Compare Report (.xlsx) — run Compare first";
            };
            btnExportMenu.Click += (s, e) => _exportCtx.Show(btnExportMenu, new Point(0, btnExportMenu.Height));
            _toolTip.SetToolTip(btnExportMenu, "Export findings, 1:1 formula maps, offline HTML graph, or comparison diffs into a new unsaved file.");

            var btnSettings = new Button
            {
                Text = "Settings...",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(6, 2, 6, 2),
                Margin = new Padding(0, 0, 6, 0),
                Anchor = AnchorStyles.Left
            };
            btnSettings.Click += (s, e) => _commands.ShowSettingsDialog(this);
            _toolTip.SetToolTip(btnSettings, "Configure allowed formula constants, nested-IF/length limits, and compare tolerance.");

            _lblWarningsBadge = new Label
            {
                Text = string.Empty,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                ForeColor = Color.FromArgb(0xB4, 0x53, 0x09),
                Font = _boldFont,
                Visible = false,
                Cursor = Cursors.Help,
                Margin = new Padding(4, 0, 6, 0)
            };
            _lblWarningsBadge.Click += (s, e) =>
            {
                if (_bundle?.Snapshot?.Warnings != null && _bundle.Snapshot.Warnings.Count > 0)
                {
                    UiPrompts.ShowInfo("OKO XL - Scan Notes", string.Join("\n\n", _bundle.Snapshot.Warnings));
                }
            };

            _lblStatusBadge = new Label
            {
                Text = "Ready — click Rescan (F5) to inspect the active workbook.",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleRight,
                Font = _boldFont,
                ForeColor = Color.FromArgb(0x1E, 0x3A, 0x5F),
                AutoEllipsis = true,
                Margin = new Padding(6, 0, 2, 0)
            };

            topBar.Controls.Add(lblScope, 0, 0);
            topBar.Controls.Add(_cmbScope, 1, 0);
            topBar.Controls.Add(_btnRescan, 2, 0);
            topBar.Controls.Add(btnSidePane, 3, 0);
            topBar.Controls.Add(btnExportMenu, 4, 0);
            topBar.Controls.Add(btnSettings, 5, 0);
            topBar.Controls.Add(_lblWarningsBadge, 6, 0);
            topBar.Controls.Add(_lblStatusBadge, 7, 0);

            _tabs = new TabControl { Dock = DockStyle.Fill };
            _tabs.TabPages.Add(BuildFormulaMapTab());
            _tabs.TabPages.Add(BuildDependencyGraphTab());
            _tabs.TabPages.Add(BuildCompareTab());

            Controls.Add(_tabs);
            Controls.Add(topBar);
        }

        // ---- TAB 1: VISUAL SHEET FORMULA MAP (Virtual-Scrolled with Sticky Headers & Swatch Legend!) ----
        private TabPage BuildFormulaMapTab()
        {
            var tp = new TabPage("1. Formula Map") { Padding = new Padding(6) };

            var bar = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 2,
                Padding = new Padding(0, 2, 0, 4)
            };
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            bar.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            bar.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var controlsRow = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 6,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, 4),
                Padding = Padding.Empty
            };
            for (int c = 0; c < 5; c++) controlsRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            controlsRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            controlsRow.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var lblSh = new Label { Text = "Worksheet:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(2, 0, 4, 0) };
            int sheetWidth = Math.Max(176, TextRenderer.MeasureText("Worksheet_Name_01", _baseFont).Width + SystemInformation.VerticalScrollBarWidth + 16);
            _cmbMapSheet = new ComboBox { Width = sheetWidth, DropDownStyle = ComboBoxStyle.DropDownList, Anchor = AnchorStyles.Left, Margin = new Padding(0, 2, 10, 2) };
            _cmbMapSheet.SelectedIndexChanged += (s, e) => RefreshSelectedFormulaMap();

            var lblZoom = new Label { Text = "Zoom:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 0, 4, 0) };
            _trkMapZoom = new TrackBar
            {
                Width = 112,
                Height = Math.Max(28, _baseFont.Height + 12),
                Minimum = 8,
                Maximum = 26,
                Value = 16,
                TickStyle = TickStyle.None,
                AutoSize = false,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 1, 10, 1)
            };
            _trkMapZoom.ValueChanged += (s, e) => _mapCanvas.SetCellSize(_trkMapZoom.Value);
            _toolTip.SetToolTip(_trkMapZoom, "Zoom cell size (8 px overview to 26 px detailed codes).");

            var btnExportMap = new Button
            {
                Text = "Export 1:1 Map Book",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(6, 2, 6, 2),
                Margin = new Padding(0, 0, 10, 0),
                Anchor = AnchorStyles.Left
            };
            btnExportMap.Click += (s, e) => _commands.ExportFormulaMapWorkbook();
            _toolTip.SetToolTip(btnExportMap, "Export a brand-new unsaved workbook with 1:1 coordinate formula maps and colour Legend.");

            _lblMapStats = new Label
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "Select a sheet to view its formula pattern map.",
                ForeColor = Color.FromArgb(0x33, 0x41, 0x55),
                AutoEllipsis = true,
                Margin = new Padding(2, 0, 2, 0)
            };

            controlsRow.Controls.Add(lblSh, 0, 0);
            controlsRow.Controls.Add(_cmbMapSheet, 1, 0);
            controlsRow.Controls.Add(lblZoom, 2, 0);
            controlsRow.Controls.Add(_trkMapZoom, 3, 0);
            controlsRow.Controls.Add(btnExportMap, 4, 0);
            controlsRow.Controls.Add(_lblMapStats, 5, 0);

            var legendStrip = new FormulaMapLegendStrip
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(2, 0, 2, 0)
            };

            bar.Controls.Add(controlsRow, 0, 0);
            bar.Controls.Add(legendStrip, 0, 1);

            _mapCanvas = new FormulaMapCanvas { Dock = DockStyle.Fill };
            _mapCanvas.CellHovered += (sh, addr, cell, kind) =>
            {
                if (string.IsNullOrEmpty(addr)) { _lblMapHover.Text = "Hover over any cell to inspect formula/value; click to jump directly in Excel. Scroll wheel pans vertically (Shift+Wheel horizontally)."; return; }
                string code = FormulaMapSheet.GetCode(kind);
                string detail = cell == null ? "(empty)" : (cell.HasFormula ? $"{cell.Formula}  =>  {cell.DisplayValue}" : cell.DisplayValue);
                _lblMapHover.Text = $"{sh}!{addr}  [{code} - {kind}]   {detail}";
            };
            _mapCanvas.CellClicked += (sh, addr) => JumpToBundleCell(sh, addr);

            _lblMapHover = new Label
            {
                Dock = DockStyle.Bottom,
                Height = Math.Max(26, _monoFont.Height + 10),
                BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9),
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(6, 0, 6, 0),
                UseMnemonic = false,
                Font = _monoFont,
                Text = "Hover over any cell to inspect; click any cell to jump directly in Excel."
            };

            tp.Controls.Add(_mapCanvas);
            tp.Controls.Add(bar);
            tp.Controls.Add(_lblMapHover);
            return tp;
        }

        private void PopulateFormulaMapTab(OkoXlAnalysisBundle bundle)
        {
            _cmbMapSheet.BeginUpdate();
            _cmbMapSheet.Items.Clear();
            foreach (var name in bundle.FormulaMaps.Keys) _cmbMapSheet.Items.Add(name);
            if (_cmbMapSheet.Items.Count > 0) _cmbMapSheet.SelectedIndex = 0;
            _cmbMapSheet.EndUpdate();
            RefreshSelectedFormulaMap();
        }

        private void RefreshSelectedFormulaMap()
        {
            if (_bundle == null || _cmbMapSheet.SelectedItem == null) return;
            string name = Convert.ToString(_cmbMapSheet.SelectedItem);
            if (!_bundle.FormulaMaps.TryGetValue(name, out FormulaMapSheet map)) return;
            SheetSnapshot sheet = _bundle.Snapshot.FindSheet(name);
            _mapCanvas.SetData(map, sheet);
            _lblMapStats.Text = $"Formulas: {map.FormulaCount:N0} | Consistency: {map.ConsistencyPercent:0.0}% | Links: {map.CrossSheetLinkCount} | Errors: {map.ErrorCount} | Anomalies: {map.AnomalyCount}";
        }

        // ---- TAB 2: WORKBOOK DEPENDENCY GRAPH ----
        private TabPage BuildDependencyGraphTab()
        {
            var tp = new TabPage("2. Dependency Graph") { Padding = new Padding(6) };

            var bar = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 3,
                RowCount = 1,
                Padding = new Padding(0, 2, 0, 6)
            };
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            bar.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var btnHtml = new Button
            {
                Text = "Open Offline HTML/SVG...",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(6, 2, 6, 2),
                Margin = new Padding(0, 0, 6, 0),
                Anchor = AnchorStyles.Left
            };
            btnHtml.Click += (s, e) => _commands.ExportAndOpenHtmlDependencyGraph();
            _toolTip.SetToolTip(btnHtml, "Open a 100%-offline interactive HTML/SVG map in your browser with node dragging and SVG/PNG download.");

            var btnReset = new Button
            {
                Text = "Fit to Screen",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(6, 2, 6, 2),
                Margin = new Padding(0, 0, 10, 0),
                Anchor = AnchorStyles.Left
            };
            btnReset.Click += (s, e) => _graphCanvas.FitToViewport();
            _toolTip.SetToolTip(btnReset, "Re-centre and fit all sheet nodes into the canvas.");

            var lblHint = new Label
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "Green=Input · Blue=Calc · Navy=Output · Amber=External · Red=Cycle  |  Drag pan · Scroll zoom · Click node/arrow · Double-click sheet to jump",
                ForeColor = Color.FromArgb(0x47, 0x55, 0x69),
                AutoEllipsis = true,
                Margin = Padding.Empty
            };
            bar.Controls.Add(btnHtml, 0, 0);
            bar.Controls.Add(btnReset, 1, 0);
            bar.Controls.Add(lblHint, 2, 0);

            var split = new SplitContainer();
            ((System.ComponentModel.ISupportInitialize)split).BeginInit();
            split.Size = new Size(1060, 560);
            split.Orientation = Orientation.Vertical;
            split.Panel1MinSize = 340;
            split.Panel2MinSize = 220;
            split.SplitterDistance = 610;
            split.Dock = DockStyle.Fill;
            ((System.ComponentModel.ISupportInitialize)split).EndInit();

            _graphCanvas = new DependencyGraphCanvas { Dock = DockStyle.Fill };
            _graphCanvas.NodeSelected += ShowGraphNodeDrilldown;
            _graphCanvas.NodeDoubleClicked += node =>
            {
                if (node != null && node.Role != SheetDependencyRole.External && !string.IsNullOrEmpty(node.Label))
                {
                    JumpToBundleCell(node.Label, "A1");
                }
            };
            _graphCanvas.EdgeSelected += ShowGraphEdgeDrilldown;
            _graphCanvas.SelectionCleared += ShowGraphOverviewDrilldown;
            split.Panel1.Controls.Add(_graphCanvas);

            _lblGraphSelection = new Label
            {
                Dock = DockStyle.Top,
                Height = Math.Max(28, _boldFont.Height + 12),
                Font = _boldFont,
                BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9),
                TextAlign = ContentAlignment.MiddleLeft,
                UseMnemonic = false,
                Padding = new Padding(6, 0, 6, 0),
                AutoEllipsis = true,
                Text = "Click a sheet node or link arrow to inspect formulas"
            };
            _lvGraphLinks = CreateStandardListView();
            _lvGraphLinks.Columns.Add("Target Cell", 115);
            _lvGraphLinks.Columns.Add("Source Ref", 105);
            _lvGraphLinks.Columns.Add("Formula", 210);
            _lvGraphLinks.DoubleClick += (s, e) => JumpToSelectedGraphLink();
            _lvGraphLinks.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter) { JumpToSelectedGraphLink(); e.Handled = true; }
            };

            split.Panel2.Controls.Add(_lvGraphLinks);
            split.Panel2.Controls.Add(_lblGraphSelection);

            tp.Controls.Add(split);
            tp.Controls.Add(bar);
            return tp;
        }

        private void JumpToSelectedGraphLink()
        {
            if (_lvGraphLinks.SelectedItems.Count == 1 && _lvGraphLinks.SelectedItems[0].Tag is DependencyLinkSample sm)
            {
                JumpToBundleCell(sm.TargetSheet, sm.TargetAddress);
            }
        }

        private void PopulateDependencyGraphTab(OkoXlAnalysisBundle bundle)
        {
            _graphCanvas.SetGraph(bundle.DependencyGraph);
            ShowGraphOverviewDrilldown();
        }

        private void ShowGraphOverviewDrilldown()
        {
            _lvGraphLinks.Items.Clear();
            if (_bundle?.DependencyGraph == null)
            {
                _lblGraphSelection.Text = "Click a sheet node or link arrow to inspect formulas";
                return;
            }
            var g = _bundle.DependencyGraph;
            _lblGraphSelection.Text = g.Edges.Count == 0
                ? $"{g.Nodes.Count} sheet(s) — no cross-sheet formula links found"
                : $"{g.Nodes.Count} sheet/external node(s), {g.Edges.Count} link(s) — click any node or arrow";
        }

        private void ShowGraphNodeDrilldown(DependencyGraphNode node)
        {
            if (node == null || _bundle?.DependencyGraph == null) return;
            _lblGraphSelection.Text = $"{node.Label} ({node.Role}) — In: {node.IncomingEdges}, Out: {node.OutgoingEdges}";
            _lvGraphLinks.BeginUpdate();
            _lvGraphLinks.Items.Clear();
            foreach (var edge in _bundle.DependencyGraph.Edges.Where(e => e.SourceId == node.Id || e.TargetId == node.Id))
            {
                foreach (var sm in edge.Samples)
                {
                    _lvGraphLinks.Items.Add(new ListViewItem(new[] { $"{sm.TargetSheet}!{sm.TargetAddress}", sm.SourceReference, sm.Formula }) { Tag = sm });
                }
            }
            _lvGraphLinks.EndUpdate();
        }

        private void ShowGraphEdgeDrilldown(DependencyGraphEdge edge)
        {
            if (edge == null || _bundle?.DependencyGraph == null) return;
            string sLabel = _bundle.DependencyGraph.Nodes.FirstOrDefault(n => string.Equals(n.Id, edge.SourceId, StringComparison.OrdinalIgnoreCase))?.Label ?? edge.SourceId;
            string tLabel = _bundle.DependencyGraph.Nodes.FirstOrDefault(n => string.Equals(n.Id, edge.TargetId, StringComparison.OrdinalIgnoreCase))?.Label ?? edge.TargetId;
            _lblGraphSelection.Text = $"{sLabel} -> {tLabel} ({edge.ReferenceCount} ref(s), double-click to jump)";
            _lvGraphLinks.BeginUpdate();
            _lvGraphLinks.Items.Clear();
            foreach (var sm in edge.Samples)
            {
                _lvGraphLinks.Items.Add(new ListViewItem(new[] { $"{sm.TargetSheet}!{sm.TargetAddress}", sm.SourceReference, sm.Formula }) { Tag = sm });
            }
            _lvGraphLinks.EndUpdate();
        }

        // ---- TAB 3: WORKBOOK COMPARE (AutoSize TableLayoutPanel: zero DPI clipping; supports File vs Active Open Excel OR two files!) ----
        private TabPage BuildCompareTab()
        {
            var tp = new TabPage("3. Compare Workbooks") { Padding = new Padding(6) };

            var top = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 6,
                RowCount = 3,
                Padding = new Padding(0, 2, 0, 6)
            };
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            top.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            top.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            top.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // Row 1: Baseline file (supports drag-and-drop or Swap with Active Excel!)
            var lblBase = new Label { Text = "Baseline (.xlsx/.xlsm):", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(2, 4, 6, 4) };
            _txtBaseFile = new TextBox { Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(2, 4, 6, 4), AllowDrop = true };
            AttachExcelFileDrop(_txtBaseFile);
            var btnBrowseBase = new Button
            {
                Text = "Browse...",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                Padding = new Padding(8, 2, 8, 2),
                Margin = new Padding(2, 2, 2, 2)
            };
            btnBrowseBase.Click += (s, e) => PickWorkbookFile(_txtBaseFile);

            var btnSwap = new Button
            {
                Text = "⇄ Swap",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                Padding = new Padding(8, 2, 8, 2),
                Margin = new Padding(2, 2, 2, 2)
            };
            btnSwap.Click += (s, e) =>
            {
                string tmp = _txtBaseFile.Text;
                _txtBaseFile.Text = _txtRevFile.Text;
                _txtRevFile.Text = tmp;
            };
            _toolTip.SetToolTip(btnSwap, "Swap Baseline and Revised (also swaps Active Excel between Baseline and Revised).");

            var btnRunCompare = new Button
            {
                Text = "Compare",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 4, 12, 4),
                Margin = new Padding(4, 2, 2, 2),
                Font = _boldFont
            };
            btnRunCompare.Click += (s, e) =>
            {
                string bText = (_txtBaseFile.Text ?? string.Empty).Trim();
                string rText = (_txtRevFile.Text ?? string.Empty).Trim();
                if (string.IsNullOrWhiteSpace(bText) || string.IsNullOrWhiteSpace(rText))
                {
                    UiPrompts.ShowWarning("OKO XL - Compare", "Select a .xlsx/.xlsm file to compare against the active Excel workbook, or select two saved files.");
                    return;
                }
                if (ExcelAuditCommands.IsActiveWorkbookCompareInput(bText) && ExcelAuditCommands.IsActiveWorkbookCompareInput(rText))
                {
                    UiPrompts.ShowWarning("OKO XL - Compare", "Select a saved .xlsx or .xlsm file on one side to compare against the active Excel workbook.");
                    return;
                }
                _commands.CompareOpenXmlFilesIntoWorkbench(bText, rText);
            };

            // Row 2: Revised file or Active Open Excel Workbook (live!)
            var lblRev = new Label { Text = "Revised (.xlsx/.xlsm):", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(2, 4, 6, 4) };
            _txtRevFile = new TextBox { Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(2, 4, 6, 4), AllowDrop = true };
            AttachExcelFileDrop(_txtRevFile);
            var btnBrowseRev = new Button
            {
                Text = "Browse...",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                Padding = new Padding(8, 2, 8, 2),
                Margin = new Padding(2, 2, 2, 2)
            };
            btnBrowseRev.Click += (s, e) => PickWorkbookFile(_txtRevFile);
            var btnUseActive = new Button
            {
                Text = "Active",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                Padding = new Padding(8, 2, 8, 2),
                Margin = new Padding(2, 2, 2, 2)
            };
            btnUseActive.Click += (s, e) =>
            {
                string activeDisp = _commands.FormatActiveWorkbookCompareDisplay();
                if (!string.IsNullOrEmpty(activeDisp)) _txtRevFile.Text = activeDisp;
                else UiPrompts.ShowWarning("OKO XL - Compare", "No workbook is currently open in Excel.");
            };
            _toolTip.SetToolTip(btnUseActive, "Compare against the currently open Excel workbook live (includes unsaved edits, Book1, and OneDrive/SharePoint files).");

            // Row 3: Summary + Filter + Export Compare Book
            _lblCompareSummary = new Label
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = _boldFont,
                AutoEllipsis = true,
                UseMnemonic = false,
                Margin = new Padding(2, 4, 6, 2),
                Text = "Browse or drag & drop a .xlsx/.xlsm file to compare against the active Excel workbook, or compare any two files."
            };
            var lblFilter = new Label { Text = "Show:", AutoSize = true, Anchor = AnchorStyles.Right, Margin = new Padding(4, 4, 4, 2) };
            int filterWidth = Math.Max(175, TextRenderer.MeasureText("Structure, Names & Links", _baseFont).Width + SystemInformation.VerticalScrollBarWidth + 16);
            _cmbCompareFilter = new ComboBox
            {
                Dock = DockStyle.Fill,
                MinimumSize = new Size(filterWidth, 0),
                Margin = new Padding(2, 4, 2, 2),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            _cmbCompareFilter.Items.AddRange(new object[] { "All Differences", "Formula Changes", "Value Changes", "Added / Removed", "Structure, Names & Links" });
            _cmbCompareFilter.SelectedIndex = 0;
            _cmbCompareFilter.SelectedIndexChanged += (s, e) => RefreshCompareDiffsList();

            _btnExportCompareTab = new Button
            {
                Text = "Export Report",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Dock = DockStyle.Fill,
                Padding = new Padding(8, 2, 8, 2),
                Margin = new Padding(4, 2, 2, 2),
                Enabled = false
            };
            _btnExportCompareTab.Click += (s, e) => { if (_lastDiff != null) _commands.ExportCompareReportWorkbook(_lastDiff); };
            _toolTip.SetToolTip(_btnExportCompareTab, "Export comparison summary, structure/name/link diffs, and cell diffs to a new Excel workbook.");

            top.Controls.Add(lblBase, 0, 0);
            top.Controls.Add(_txtBaseFile, 1, 0);
            top.SetColumnSpan(_txtBaseFile, 2);
            top.Controls.Add(btnBrowseBase, 3, 0);
            top.Controls.Add(btnSwap, 4, 0);
            top.Controls.Add(btnRunCompare, 5, 0);
            top.SetRowSpan(btnRunCompare, 2);

            top.Controls.Add(lblRev, 0, 1);
            top.Controls.Add(_txtRevFile, 1, 1);
            top.SetColumnSpan(_txtRevFile, 2);
            top.Controls.Add(btnBrowseRev, 3, 1);
            top.Controls.Add(btnUseActive, 4, 1);

            top.Controls.Add(_lblCompareSummary, 0, 2);
            top.SetColumnSpan(_lblCompareSummary, 2);
            top.Controls.Add(lblFilter, 2, 2);
            top.Controls.Add(_cmbCompareFilter, 3, 2);
            top.SetColumnSpan(_cmbCompareFilter, 2);
            top.Controls.Add(_btnExportCompareTab, 5, 2);

            var split = new SplitContainer();
            ((System.ComponentModel.ISupportInitialize)split).BeginInit();
            split.Size = new Size(1060, 480);
            split.Orientation = Orientation.Horizontal;
            split.Panel1MinSize = 70;
            split.Panel2MinSize = 120;
            split.SplitterDistance = 135;
            split.Dock = DockStyle.Fill;
            ((System.ComponentModel.ISupportInitialize)split).EndInit();

            _lvCompareSheets = CreateStandardListView();
            _lvCompareSheets.Columns.Add("Sheet", 150);
            _lvCompareSheets.Columns.Add("Status", 120);
            _lvCompareSheets.Columns.Add("+Rows", 55, HorizontalAlignment.Right);
            _lvCompareSheets.Columns.Add("-Rows", 55, HorizontalAlignment.Right);
            _lvCompareSheets.Columns.Add("+Cols", 55, HorizontalAlignment.Right);
            _lvCompareSheets.Columns.Add("-Cols", 55, HorizontalAlignment.Right);
            _lvCompareSheets.Columns.Add("Formula", 65, HorizontalAlignment.Right);
            _lvCompareSheets.Columns.Add("Value", 65, HorizontalAlignment.Right);
            _lvCompareSheets.Columns.Add("Added", 60, HorizontalAlignment.Right);
            _lvCompareSheets.Columns.Add("Removed", 65, HorizontalAlignment.Right);
            _lvCompareSheets.Columns.Add("Notes (double-click sheet to filter)", 250);
            _lvCompareSheets.DoubleClick += (s, e) =>
            {
                if (_lvCompareSheets.SelectedItems.Count == 1)
                {
                    string clicked = Convert.ToString(_lvCompareSheets.SelectedItems[0].Tag);
                    _compareSheetFilter = string.Equals(_compareSheetFilter, clicked, StringComparison.OrdinalIgnoreCase) ? null : clicked;
                    UpdateCompareSummaryBanner();
                    RefreshCompareDiffsList();
                }
            };
            split.Panel1.Controls.Add(_lvCompareSheets);

            _lvCompareDiffs = CreateStandardListView();
            _lvCompareDiffs.Columns.Add("Sheet / Scope", 125);
            _lvCompareDiffs.Columns.Add("Base Addr", 80);
            _lvCompareDiffs.Columns.Add("Rev Addr", 80);
            _lvCompareDiffs.Columns.Add("Type", 120);
            _lvCompareDiffs.Columns.Add("Baseline Formula / Detail", 210);
            _lvCompareDiffs.Columns.Add("Revised Formula", 210);
            _lvCompareDiffs.Columns.Add("Base Val", 100);
            _lvCompareDiffs.Columns.Add("Rev Val", 100);
            _lvCompareDiffs.DoubleClick += (s, e) => JumpToSelectedCompareDiff();
            _lvCompareDiffs.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter) { JumpToSelectedCompareDiff(); e.Handled = true; }
            };
            split.Panel2.Controls.Add(_lvCompareDiffs);

            tp.Controls.Add(split);
            tp.Controls.Add(top);
            return tp;
        }

        private void JumpToSelectedCompareDiff()
        {
            if (_lvCompareDiffs.SelectedItems.Count == 1 && _lvCompareDiffs.SelectedItems[0].Tag is CellDiffItem d)
            {
                bool revIsTarget = !string.IsNullOrEmpty(d.RevisedAddress) && !d.RevisedAddress.StartsWith("(", StringComparison.Ordinal);
                string addr = revIsTarget ? d.RevisedAddress : d.BaselineAddress;
                string targetPath = revIsTarget ? _lastDiff?.RevisedPath : _lastDiff?.BaselinePath;
                string targetName = revIsTarget ? _lastDiff?.RevisedWorkbookName : _lastDiff?.BaselineWorkbookName;
                if (string.IsNullOrEmpty(targetName))
                {
                    targetName = ExcelAuditCommands.SafeExtractWorkbookName(targetPath);
                }
                _commands.JumpToCell(d.SheetName, addr, targetPath, targetName);
            }
        }

        private static void AttachExcelFileDrop(TextBox target)
        {
            target.DragEnter += (s, e) =>
            {
                if (e.Data != null && e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    var files = e.Data.GetData(DataFormats.FileDrop) as string[];
                    if (files != null && files.Length > 0 &&
                        (files[0].EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) ||
                         files[0].EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase)))
                    {
                        e.Effect = DragDropEffects.Copy;
                        return;
                    }
                }
                e.Effect = DragDropEffects.None;
            };
            target.DragDrop += (s, e) =>
            {
                var files = e.Data?.GetData(DataFormats.FileDrop) as string[];
                if (files != null && files.Length > 0) target.Text = files[0];
            };
        }

        private void RefreshCompareDiffsList()
        {
            _lvCompareDiffs.BeginUpdate();
            _lvCompareDiffs.Items.Clear();
            if (_lastDiff == null) { _lvCompareDiffs.EndUpdate(); return; }
            int filter = _cmbCompareFilter.SelectedIndex;

            // Show Structural, Defined Name, and External Link diffs in "All Differences" (0) or "Structure, Names & Links" (4)
            if (filter == 0 || filter == 4)
            {
                foreach (string st in _lastDiff.StructuralDiffs)
                {
                    var lvi = new ListViewItem(new[] { "(Workbook)", "", "", "Structure / VBA", st, "", "", "" });
                    lvi.BackColor = Color.FromArgb(0xFE, 0xF2, 0xF2);
                    _lvCompareDiffs.Items.Add(lvi);
                }
                foreach (string dn in _lastDiff.DefinedNameDiffs)
                {
                    var lvi = new ListViewItem(new[] { "(Workbook)", "", "", "Defined Name", dn, "", "", "" });
                    lvi.BackColor = Color.FromArgb(0xF5, 0xF3, 0xFF);
                    _lvCompareDiffs.Items.Add(lvi);
                }
                foreach (string el in _lastDiff.ExternalLinkDiffs)
                {
                    var lvi = new ListViewItem(new[] { "(Workbook)", "", "", "External Link", el, "", "", "" });
                    lvi.BackColor = Color.FromArgb(0xFF, 0xFB, 0xEB);
                    _lvCompareDiffs.Items.Add(lvi);
                }
            }

            if (filter != 4)
            {
                foreach (var d in _lastDiff.CellDiffs)
                {
                    if (!string.IsNullOrEmpty(_compareSheetFilter) && !string.Equals(d.SheetName, _compareSheetFilter, StringComparison.OrdinalIgnoreCase)) continue;
                    if (filter == 1 && d.Kind != CellDiffKind.FormulaChanged) continue;
                    if (filter == 2 && d.Kind != CellDiffKind.ValueChanged) continue;
                    if (filter == 3 && d.Kind != CellDiffKind.Added && d.Kind != CellDiffKind.Removed) continue;

                    var lvi = new ListViewItem(new[]
                    {
                        d.SheetName, d.BaselineAddress, d.RevisedAddress, d.Kind.ToString(),
                        d.BaselineFormula, d.RevisedFormula, d.BaselineValue, d.RevisedValue
                    })
                    { Tag = d };

                    if (d.Kind == CellDiffKind.FormulaChanged) lvi.BackColor = Color.FromArgb(0xFE, 0xF2, 0xF2);
                    else if (d.Kind == CellDiffKind.ValueChanged) lvi.BackColor = Color.FromArgb(0xFF, 0xFB, 0xEB);
                    else if (d.Kind == CellDiffKind.Added) lvi.BackColor = Color.FromArgb(0xF0, 0xFD, 0xF4);
                    else if (d.Kind == CellDiffKind.Removed) lvi.BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9);
                    _lvCompareDiffs.Items.Add(lvi);
                }
            }
            _lvCompareDiffs.EndUpdate();
        }

        private void PickWorkbookFile(TextBox target)
        {
            using (var ofd = new OpenFileDialog())
            {
                ofd.Title = "Select Excel Workbook (.xlsx or .xlsm)";
                ofd.Filter = "Excel Workbooks (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|All Files (*.*)|*.*";
                if (!ExcelAuditCommands.IsActiveWorkbookCompareInput(target.Text) &&
                    !string.IsNullOrWhiteSpace(target.Text) &&
                    File.Exists(target.Text))
                {
                    ofd.InitialDirectory = Path.GetDirectoryName(target.Text);
                }
                if (ofd.ShowDialog(this) == DialogResult.OK)
                {
                    target.Text = ofd.FileName;
                }
            }
        }

        private static ListView CreateStandardListView()
        {
            return new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                HideSelection = false,
                MultiSelect = false
            };
        }
    }

    /// <summary>
    /// Modeless Excel-owned right-aligned side window hosting <see cref="OkoXlSidePaneHost"/> as a
    /// seamless fallback when native Excel Custom Task Panes are unavailable (e.g. ActiveX restricted
    /// by enterprise policy or unregistered adapter test sessions).
    /// </summary>
    internal sealed class OkoXlSidePaneFallbackForm : Form
    {
        private bool _allowRealClose;

        public OkoXlSidePaneHost SidePaneControl { get; }

        public OkoXlSidePaneFallbackForm(ExcelAuditCommands commands)
        {
            Text = "OKO XL — Audit & Trace";
            FormBorderStyle = FormBorderStyle.SizableToolWindow;
            ShowInTaskbar = false;
            MinimumSize = new Size(340, 440);
            StartPosition = FormStartPosition.Manual;

            Rectangle wa = Screen.PrimaryScreen != null ? Screen.PrimaryScreen.WorkingArea : new Rectangle(0, 0, 1280, 720);
            int w = 440;
            int h = Math.Max(520, wa.Height - 120);
            Bounds = new Rectangle(Math.Max(wa.Left, wa.Right - w - 18), wa.Top + 60, w, h);

            SidePaneControl = new OkoXlSidePaneHost { Dock = DockStyle.Fill };
            SidePaneControl.AttachCommands(commands);
            Controls.Add(SidePaneControl);

            FormClosing += (s, e) =>
            {
                if (!_allowRealClose && e.CloseReason == CloseReason.UserClosing)
                {
                    e.Cancel = true;
                    Hide();
                }
            };
        }

        public void ForceCloseForShutdown()
        {
            _allowRealClose = true;
            try { if (!IsDisposed) Close(); } catch { }
        }
    }

    /// <summary>
    /// Colour-swatched chip legend for the 2D Formula Map showing each pastel cell colour next to its
    /// single-character code and plain-English label. Scales chip sizes with DPI font height and wraps
    /// cleanly onto a second row on narrow windows so legend items never clip or overlap.
    /// </summary>
    internal sealed class FormulaMapLegendStrip : Control
    {
        private static readonly Tuple<FormulaMapCellKind, string>[] LegendItems =
        {
            Tuple.Create(FormulaMapCellKind.UniqueFormula, "Unique"),
            Tuple.Create(FormulaMapCellKind.CopiedAcross, "Across"),
            Tuple.Create(FormulaMapCellKind.CopiedDown, "Down"),
            Tuple.Create(FormulaMapCellKind.CopiedBoth, "Both"),
            Tuple.Create(FormulaMapCellKind.NumericConstant, "Const"),
            Tuple.Create(FormulaMapCellKind.TextConstant, "Text"),
            Tuple.Create(FormulaMapCellKind.CrossSheetLink, "Link"),
            Tuple.Create(FormulaMapCellKind.FormulaError, "Error"),
            Tuple.Create(FormulaMapCellKind.InconsistentAnomaly, "Anomaly")
        };

        private readonly Dictionary<FormulaMapCellKind, SolidBrush> _brushes = new Dictionary<FormulaMapCellKind, SolidBrush>();
        private readonly SolidBrush _textBrush = new SolidBrush(Color.FromArgb(0x33, 0x41, 0x55));
        private readonly SolidBrush _codeBrush = new SolidBrush(Color.FromArgb(0x0F, 0x17, 0x2A));
        private readonly Pen _chipBorder = new Pen(Color.FromArgb(0x94, 0xA3, 0xB8));
        private readonly Font _labelFont = new Font("Segoe UI", 8.25f);
        private readonly Font _codeFont;
        private readonly int _chipSize;
        private readonly int _rowHeight;
        private readonly StringFormat _centerFmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
        private bool _disposed;

        public FormulaMapLegendStrip()
        {
            DoubleBuffered = true;
            SetStyle(ControlStyles.ResizeRedraw | ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint, true);
            _chipSize = Math.Max(18, _labelFont.Height + 3);
            _rowHeight = _chipSize + 6;
            _codeFont = new Font("Consolas", Math.Max(9f, _chipSize * 0.60f), FontStyle.Bold, GraphicsUnit.Pixel);
            Height = _rowHeight;
            foreach (var item in LegendItems)
            {
                _brushes[item.Item1] = new SolidBrush(ExcelAuditReportExporter.GetFormulaMapColor(item.Item1));
            }
        }

        public override Size GetPreferredSize(Size proposedSize)
        {
            int availW = proposedSize.Width > 0 ? proposedSize.Width : (Width > 0 ? Width : 800);
            int rows = ComputeRowCount(availW);
            return new Size(availW, rows * _rowHeight);
        }

        protected override void OnSizeChanged(EventArgs e)
        {
            base.OnSizeChanged(e);
            int neededH = ComputeRowCount(Math.Max(200, Width)) * _rowHeight;
            if (Height != neededH) Height = neededH;
        }

        private int ComputeRowCount(int maxWidth)
        {
            int x = 2;
            int rows = 1;
            foreach (var item in LegendItems)
            {
                int textW = TextRenderer.MeasureText(item.Item2, _labelFont).Width;
                int itemWidth = _chipSize + 4 + textW + 10;
                if (x > 2 && x + itemWidth > maxWidth)
                {
                    rows++;
                    x = 2;
                }
                x += itemWidth;
            }
            return rows;
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing && !_disposed)
            {
                _disposed = true;
                foreach (var b in _brushes.Values) b.Dispose();
                _brushes.Clear();
                _textBrush.Dispose();
                _codeBrush.Dispose();
                _chipBorder.Dispose();
                _codeFont.Dispose();
                _labelFont.Dispose();
                _centerFmt.Dispose();
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var g = e.Graphics;
            g.Clear(Parent?.BackColor ?? SystemColors.Control);

            int x = 2;
            int rowY = 0;

            foreach (var item in LegendItems)
            {
                string code = FormulaMapSheet.GetCode(item.Item1);
                string label = item.Item2;
                SizeF textSz = g.MeasureString(label, _labelFont);
                int itemWidth = _chipSize + 4 + (int)Math.Ceiling(textSz.Width) + 12;
                if (x > 2 && x + itemWidth > Width)
                {
                    x = 2;
                    rowY += _rowHeight;
                }

                int yChip = rowY + Math.Max(1, (_rowHeight - _chipSize) / 2);
                var rect = new Rectangle(x, yChip, _chipSize, _chipSize);
                if (_brushes.TryGetValue(item.Item1, out SolidBrush br))
                {
                    g.FillRectangle(br, rect);
                }
                g.DrawRectangle(_chipBorder, rect);
                g.DrawString(code, _codeFont, _codeBrush, rect, _centerFmt);

                float ty = rowY + Math.Max(0f, (_rowHeight - textSz.Height) / 2f);
                g.DrawString(label, _labelFont, _textBrush, x + _chipSize + 4, ty);
                x += itemWidth;
            }
        }
    }

    /// <summary>
    /// Virtual-scrolled 2D Formula Map viewport with DPI-scaled sticky column/row headers,
    /// pixel-exact cell code typography (zero overflow at 125%–200% DPI), cached GDI+ brushes/pens/fonts,
    /// mouse-wheel scrolling, hover cell inspection, and click-to-jump into live Excel.
    /// </summary>
    internal sealed class FormulaMapCanvas : UserControl
    {
        private readonly VScrollBar _vScroll;
        private readonly HScrollBar _hScroll;
        private readonly Dictionary<FormulaMapCellKind, SolidBrush> _cellBrushes = new Dictionary<FormulaMapCellKind, SolidBrush>();
        private readonly SolidBrush _headerBgBrush = new SolidBrush(Color.FromArgb(0xF1, 0xF5, 0xF9));
        private readonly SolidBrush _headerTextBrush = new SolidBrush(Color.FromArgb(0x33, 0x41, 0x55));
        private readonly SolidBrush _codeTextBrush = new SolidBrush(Color.FromArgb(0x0F, 0x17, 0x2A));
        private readonly Pen _gridPen = new Pen(Color.FromArgb(0xE2, 0xE8, 0xF0));
        private readonly Pen _headerBorderPen = new Pen(Color.FromArgb(0xCB, 0xD5, 0xE1));
        private readonly Pen _hoverPen = new Pen(Color.FromArgb(0x1E, 0x3A, 0x5F), 2f);
        private readonly Font _headerFont = new Font("Segoe UI", 8f);
        private readonly int _headerColWidth;
        private readonly int _headerRowHeight;
        private readonly StringFormat _centerFormat = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center, FormatFlags = StringFormatFlags.NoWrap };

        private Font _codeFont;
        private FormulaMapSheet _map;
        private SheetSnapshot _sheet;
        private int _cellSize = 16;
        private int _hoverRow = -1;
        private int _hoverCol = -1;
        private int _totalRows;
        private int _totalCols;
        private bool _disposed;

        public event Action<string, string, CellSnapshot, FormulaMapCellKind> CellHovered;
        public event Action<string, string> CellClicked;

        public FormulaMapCanvas()
        {
            DoubleBuffered = true;
            SetStyle(ControlStyles.Selectable | ControlStyles.ResizeRedraw | ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint, true);
            BackColor = Color.White;
            Cursor = Cursors.Hand;

            _headerRowHeight = Math.Max(22, _headerFont.Height + 8);
            _headerColWidth = Math.Max(52, TextRenderer.MeasureText("999999", _headerFont).Width + 12);

            foreach (FormulaMapCellKind k in Enum.GetValues(typeof(FormulaMapCellKind)))
            {
                if (k == FormulaMapCellKind.Empty) continue;
                _cellBrushes[k] = new SolidBrush(ExcelAuditReportExporter.GetFormulaMapColor(k));
            }
            // GraphicsUnit.Pixel keeps code glyphs strictly inside _cellSize x _cellSize at 100%-200% DPI!
            _codeFont = new Font("Consolas", Math.Max(8f, _cellSize * 0.68f), FontStyle.Bold, GraphicsUnit.Pixel);

            _vScroll = new VScrollBar { Dock = DockStyle.Right, Visible = false };
            _hScroll = new HScrollBar { Dock = DockStyle.Bottom, Visible = false };
            _vScroll.Scroll += (s, e) => Invalidate();
            _hScroll.Scroll += (s, e) => Invalidate();
            _vScroll.ValueChanged += (s, e) => Invalidate();
            _hScroll.ValueChanged += (s, e) => Invalidate();

            Controls.Add(_vScroll);
            Controls.Add(_hScroll);
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing && !_disposed)
            {
                _disposed = true;
                foreach (var b in _cellBrushes.Values) b.Dispose();
                _cellBrushes.Clear();
                _headerBgBrush.Dispose();
                _headerTextBrush.Dispose();
                _codeTextBrush.Dispose();
                _gridPen.Dispose();
                _headerBorderPen.Dispose();
                _hoverPen.Dispose();
                _headerFont.Dispose();
                _codeFont?.Dispose();
                _centerFormat.Dispose();
            }
        }

        public void SetData(FormulaMapSheet map, SheetSnapshot sheet)
        {
            _map = map;
            _sheet = sheet;
            _hoverRow = -1;
            _hoverCol = -1;
            _totalRows = map != null ? Math.Max(1, map.MaxRow) : 0;
            _totalCols = map != null ? Math.Max(1, map.MaxCol) : 0;
            UpdateScrollBars(resetPosition: true);
            Invalidate();
        }

        public void SetCellSize(int size)
        {
            int clamped = Math.Max(8, Math.Min(28, size));
            if (clamped == _cellSize) return;
            _cellSize = clamped;
            var oldFont = _codeFont;
            _codeFont = new Font("Consolas", Math.Max(8f, _cellSize * 0.68f), FontStyle.Bold, GraphicsUnit.Pixel);
            oldFont?.Dispose();
            UpdateScrollBars(resetPosition: false);
            Invalidate();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            UpdateScrollBars(resetPosition: false);
        }

        private int ViewportWidth => Math.Max(1, ClientSize.Width - _headerColWidth - (_vScroll.Visible ? _vScroll.Width : 0));
        private int ViewportHeight => Math.Max(1, ClientSize.Height - _headerRowHeight - (_hScroll.Visible ? _hScroll.Height : 0));

        private void UpdateScrollBars(bool resetPosition)
        {
            if (_totalRows <= 0 || _totalCols <= 0)
            {
                _vScroll.Visible = false;
                _hScroll.Visible = false;
                return;
            }

            int visibleCols = Math.Max(1, (ClientSize.Width - _headerColWidth - SystemInformation.VerticalScrollBarWidth) / _cellSize);
            int visibleRows = Math.Max(1, (ClientSize.Height - _headerRowHeight - SystemInformation.HorizontalScrollBarHeight) / _cellSize);

            _vScroll.Visible = _totalRows > visibleRows;
            _hScroll.Visible = _totalCols > visibleCols;

            if (_vScroll.Visible)
            {
                _vScroll.Minimum = 0;
                _vScroll.Maximum = Math.Max(0, _totalRows - 1);
                _vScroll.LargeChange = Math.Max(1, visibleRows);
                _vScroll.SmallChange = 3;
                int maxVal = Math.Max(0, _totalRows - visibleRows);
                _vScroll.Value = resetPosition ? Math.Min(maxVal, Math.Max(0, (_map?.MinRow ?? 1) - 1)) : Math.Min(_vScroll.Value, maxVal);
            }
            else
            {
                _vScroll.Value = 0;
            }

            if (_hScroll.Visible)
            {
                _hScroll.Minimum = 0;
                _hScroll.Maximum = Math.Max(0, _totalCols - 1);
                _hScroll.LargeChange = Math.Max(1, visibleCols);
                _hScroll.SmallChange = 2;
                int maxVal = Math.Max(0, _totalCols - visibleCols);
                _hScroll.Value = resetPosition ? Math.Min(maxVal, Math.Max(0, (_map?.MinCol ?? 1) - 1)) : Math.Min(_hScroll.Value, maxVal);
            }
            else
            {
                _hScroll.Value = 0;
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var g = e.Graphics;
            g.Clear(Color.White);

            if (_map == null || _totalRows <= 0 || _totalCols <= 0)
            {
                g.DrawString("No populated cells on this worksheet.", _headerFont, _headerTextBrush, 16, 16);
                return;
            }

            int vpW = ViewportWidth;
            int vpH = ViewportHeight;
            int firstRow = (_vScroll.Visible ? _vScroll.Value : 0) + 1;
            int firstCol = (_hScroll.Visible ? _hScroll.Value : 0) + 1;
            int visRows = Math.Min(_totalRows - firstRow + 1, (vpH / _cellSize) + 2);
            int visCols = Math.Min(_totalCols - firstCol + 1, (vpW / _cellSize) + 2);

            int gridRight = Math.Min(_headerColWidth + vpW, _headerColWidth + visCols * _cellSize);
            int gridBottom = Math.Min(_headerRowHeight + vpH, _headerRowHeight + visRows * _cellSize);

            // Sticky header bands
            g.FillRectangle(_headerBgBrush, 0, 0, ClientSize.Width, _headerRowHeight);
            g.FillRectangle(_headerBgBrush, 0, 0, _headerColWidth, ClientSize.Height);

            // 1. Clipped cell grid viewport (prevents cell fills/codes from ever bleeding over headers or scrollbars)
            var state = g.Save();
            g.SetClip(new Rectangle(_headerColWidth, _headerRowHeight, vpW, vpH));

            for (int ci = 0; ci < visCols; ci++)
            {
                int x = _headerColWidth + ci * _cellSize;
                g.DrawLine(_gridPen, x, _headerRowHeight, x, gridBottom);
            }

            for (int ri = 0; ri < visRows; ri++)
            {
                int row = firstRow + ri;
                int y = _headerRowHeight + ri * _cellSize;
                g.DrawLine(_gridPen, _headerColWidth, y, gridRight, y);

                for (int ci = 0; ci < visCols; ci++)
                {
                    int col = firstCol + ci;
                    if (_map.CellKinds.TryGetValue(SheetSnapshot.CellKey(row, col), out FormulaMapCellKind kind) &&
                        kind != FormulaMapCellKind.Empty)
                    {
                        int x = _headerColWidth + ci * _cellSize;
                        var rect = new Rectangle(x + 1, y + 1, _cellSize - 1, _cellSize - 1);
                        if (_cellBrushes.TryGetValue(kind, out SolidBrush b))
                        {
                            g.FillRectangle(b, rect);
                        }
                        if (_cellSize >= 12)
                        {
                            g.DrawString(FormulaMapSheet.GetCode(kind), _codeFont, _codeTextBrush, rect, _centerFormat);
                        }
                    }
                }
            }

            // Highlight currently hovered cell with a crisp dark border for pinpoint click-to-jump accuracy
            if (_hoverRow >= firstRow && _hoverRow < firstRow + visRows &&
                _hoverCol >= firstCol && _hoverCol < firstCol + visCols)
            {
                int hx = _headerColWidth + (_hoverCol - firstCol) * _cellSize;
                int hy = _headerRowHeight + (_hoverRow - firstRow) * _cellSize;
                g.DrawRectangle(_hoverPen, hx + 1, hy + 1, Math.Max(2, _cellSize - 2), Math.Max(2, _cellSize - 2));
            }
            g.Restore(state);

            // 2. Column headers (clipped cleanly to header strip; centered strictly on each column!)
            int colStepLabel = _cellSize >= 14 ? 1 : (_cellSize >= 10 ? 2 : 5);
            state = g.Save();
            g.SetClip(new Rectangle(_headerColWidth, 0, vpW, _headerRowHeight));
            for (int ci = 0; ci < visCols; ci++)
            {
                int col = firstCol + ci;
                int x = _headerColWidth + ci * _cellSize;
                if (colStepLabel == 1 || (col - 1) % colStepLabel == 0)
                {
                    float labelW = Math.Max(_cellSize, 26f);
                    float labelX = x + (_cellSize - labelW) / 2f;
                    g.DrawString(ExcelFormulaReferenceParser.ColumnIndexToLetters(col), _headerFont, _headerTextBrush,
                        new RectangleF(labelX, 0, labelW, _headerRowHeight), _centerFormat);
                }
            }
            g.Restore(state);

            // 3. Row headers (clipped cleanly to left strip; centered vertically on each row!)
            int minRowLabelPx = _headerFont.Height + 2;
            int rowStepLabel = Math.Max(1, (int)Math.Ceiling((double)minRowLabelPx / _cellSize));
            state = g.Save();
            g.SetClip(new Rectangle(0, _headerRowHeight, _headerColWidth, vpH));
            for (int ri = 0; ri < visRows; ri++)
            {
                int row = firstRow + ri;
                int y = _headerRowHeight + ri * _cellSize;
                if (rowStepLabel == 1 || (row - 1) % rowStepLabel == 0)
                {
                    float labelH = Math.Max(_cellSize, minRowLabelPx);
                    float labelY = y + (_cellSize - labelH) / 2f;
                    g.DrawString(row.ToString(CultureInfo.InvariantCulture), _headerFont, _headerTextBrush,
                        new RectangleF(0, labelY, _headerColWidth - 4, labelH), _centerFormat);
                }
            }
            g.Restore(state);

            // Top-left corner + crisp header dividers
            g.FillRectangle(_headerBgBrush, 0, 0, _headerColWidth, _headerRowHeight);
            g.DrawLine(_headerBorderPen, _headerColWidth, 0, _headerColWidth, ClientSize.Height);
            g.DrawLine(_headerBorderPen, 0, _headerRowHeight, ClientSize.Width, _headerRowHeight);
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            base.OnMouseEnter(e);
            if (!Focused && CanFocus) Focus();
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            int step = e.Delta > 0 ? -4 : 4;
            if ((ModifierKeys & Keys.Shift) == Keys.Shift && _hScroll.Visible)
            {
                int maxH = Math.Max(0, _hScroll.Maximum - _hScroll.LargeChange + 1);
                _hScroll.Value = Math.Max(0, Math.Min(maxH, _hScroll.Value + step));
            }
            else if (_vScroll.Visible)
            {
                int maxV = Math.Max(0, _vScroll.Maximum - _vScroll.LargeChange + 1);
                _vScroll.Value = Math.Max(0, Math.Min(maxV, _vScroll.Value + step));
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (!HitTestCell(e.X, e.Y, out int r, out int c))
            {
                if (_hoverRow != -1) { _hoverRow = _hoverCol = -1; Invalidate(); CellHovered?.Invoke(null, null, null, FormulaMapCellKind.Empty); }
                return;
            }
            if (r == _hoverRow && c == _hoverCol) return;
            _hoverRow = r;
            _hoverCol = c;
            Invalidate();
            CellSnapshot cell = null;
            _sheet?.TryGetCell(r, c, out cell);
            FormulaMapCellKind kind = FormulaMapCellKind.Empty;
            _map?.CellKinds.TryGetValue(SheetSnapshot.CellKey(r, c), out kind);
            CellHovered?.Invoke(_map?.SheetName ?? string.Empty, ExcelFormulaReferenceParser.FormatCellAddress(r, c), cell, kind);
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            base.OnMouseClick(e);
            Focus();
            if (HitTestCell(e.X, e.Y, out int r, out int c) && _map != null)
            {
                CellClicked?.Invoke(_map.SheetName, ExcelFormulaReferenceParser.FormatCellAddress(r, c));
            }
        }

        private bool HitTestCell(int x, int y, out int row, out int col)
        {
            row = col = 0;
            if (_map == null || x < _headerColWidth || y < _headerRowHeight ||
                x >= _headerColWidth + ViewportWidth || y >= _headerRowHeight + ViewportHeight)
            {
                return false;
            }
            int firstRow = (_vScroll.Visible ? _vScroll.Value : 0) + 1;
            int firstCol = (_hScroll.Visible ? _hScroll.Value : 0) + 1;
            col = firstCol + (x - _headerColWidth) / _cellSize;
            row = firstRow + (y - _headerRowHeight) / _cellSize;
            return row >= 1 && row <= _totalRows && col >= 1 && col <= _totalCols;
        }
    }

    /// <summary>
    /// Interactive GDI+ Workbook Dependency Graph with pixel-exact canvas typography (never double-scales or
    /// overlaps inside 192x66 nodes at 125%–200% DPI), cached GDI+ handles (zero AdjustableArrowCap leak!),
    /// cursor-centered zoom, non-overlapping curved arrows, foreground count pills, and auto-fit framing.
    /// </summary>
    internal sealed class DependencyGraphCanvas : Control
    {
        private const float NodeW = 192f;
        private const float NodeH = 66f;

        // GraphicsUnit.Pixel ensures text sizes stay strictly proportional to NodeW x NodeH across 100%-250% DPI!
        private readonly Font _titleFont = new Font("Segoe UI", 12.5f, FontStyle.Bold, GraphicsUnit.Pixel);
        private readonly Font _roleFont = new Font("Segoe UI", 10.5f, FontStyle.Bold, GraphicsUnit.Pixel);
        private readonly Font _statsFont = new Font("Segoe UI", 10.5f, FontStyle.Regular, GraphicsUnit.Pixel);
        private readonly Font _pillFont = new Font("Segoe UI", 10f, FontStyle.Bold, GraphicsUnit.Pixel);
        private readonly AdjustableArrowCap _arrowCap = new AdjustableArrowCap(4.5f, 5.5f, true);
        private readonly SolidBrush _titleBrush = new SolidBrush(Color.FromArgb(0x0F, 0x17, 0x2A));
        private readonly SolidBrush _statsBrush = new SolidBrush(Color.FromArgb(0x47, 0x55, 0x69));
        private readonly SolidBrush _badgeRedBrush = new SolidBrush(Color.FromArgb(0xDC, 0x26, 0x26));
        private readonly StringFormat _centerFmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center, FormatFlags = StringFormatFlags.NoWrap };
        private readonly StringFormat _ellipsisFmt = new StringFormat { Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap };

        private WorkbookDependencyGraph _graph;
        private Dictionary<string, DependencyGraphNode> _nodeMap = new Dictionary<string, DependencyGraphNode>(StringComparer.OrdinalIgnoreCase);
        private HashSet<string> _edgeDirSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private float _scale = 1.0f;
        private float _panX = 24f;
        private float _panY = 24f;
        private bool _isAutoFit = true;
        private bool _isPanning;
        private bool _wasDragged;
        private Point _panStart;
        private Point _mouseDownPoint;
        private string _selectedNodeId;
        private int _selectedEdgeIndex = -1;
        private bool _disposed;

        public event Action<DependencyGraphNode> NodeSelected;
        public event Action<DependencyGraphNode> NodeDoubleClicked;
        public event Action<DependencyGraphEdge> EdgeSelected;
        public event Action SelectionCleared;

        public DependencyGraphCanvas()
        {
            DoubleBuffered = true;
            SetStyle(ControlStyles.Selectable | ControlStyles.ResizeRedraw | ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint, true);
            BackColor = Color.FromArgb(0xF8, 0xFA, 0xFC);
            Cursor = Cursors.Hand;
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing && !_disposed)
            {
                _disposed = true;
                _arrowCap.Dispose();
                _titleFont.Dispose();
                _roleFont.Dispose();
                _statsFont.Dispose();
                _pillFont.Dispose();
                _titleBrush.Dispose();
                _statsBrush.Dispose();
                _badgeRedBrush.Dispose();
                _centerFmt.Dispose();
                _ellipsisFmt.Dispose();
            }
        }

        public void SetGraph(WorkbookDependencyGraph graph)
        {
            _graph = graph;
            _selectedNodeId = null;
            _selectedEdgeIndex = -1;
            _nodeMap = new Dictionary<string, DependencyGraphNode>(StringComparer.OrdinalIgnoreCase);
            _edgeDirSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (_graph != null)
            {
                foreach (var n in _graph.Nodes)
                {
                    if (!_nodeMap.ContainsKey(n.Id)) _nodeMap[n.Id] = n;
                }
                foreach (var e in _graph.Edges) _edgeDirSet.Add(e.SourceId + "->" + e.TargetId);
            }
            FitToViewport();
        }

        public void FitToViewport()
        {
            _isAutoFit = true;
            if (_graph == null || _graph.Nodes.Count == 0 || ClientSize.Width <= 40 || ClientSize.Height <= 40)
            {
                _scale = 1.0f;
                _panX = 24f;
                _panY = 24f;
                Invalidate();
                return;
            }

            float minX = _graph.Nodes.Min(n => n.LayoutX) - 48f;
            float minY = _graph.Nodes.Min(n => n.LayoutY) - 64f;
            float maxX = _graph.Nodes.Max(n => n.LayoutX + NodeW) + 48f;
            float maxY = _graph.Nodes.Max(n => n.LayoutY + NodeH) + 48f;
            float bw = Math.Max(200f, maxX - minX);
            float bh = Math.Max(140f, maxY - minY);

            float sx = ClientSize.Width / bw;
            float sy = ClientSize.Height / bh;
            _scale = Math.Max(0.30f, Math.Min(1.20f, Math.Min(sx, sy)));
            _panX = (ClientSize.Width - bw * _scale) / 2f - minX * _scale;
            _panY = (ClientSize.Height - bh * _scale) / 2f - minY * _scale;
            Invalidate();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            if (_isAutoFit) FitToViewport();
        }

        private struct EdgeCurve
        {
            public PointF P0, P1, P2, P3, Mid;
        }

        private bool TryComputeEdgeCurve(DependencyGraphEdge edge, out EdgeCurve curve)
        {
            curve = default(EdgeCurve);
            if (!_nodeMap.TryGetValue(edge.SourceId, out var s) || !_nodeMap.TryGetValue(edge.TargetId, out var t)) return false;

            bool hasReverse = _edgeDirSet.Contains(edge.TargetId + "->" + edge.SourceId);
            bool backward = t.LayoutX + NodeW * 0.5f < s.LayoutX + NodeW * 0.5f;
            bool sameCol = Math.Abs(t.LayoutX - s.LayoutX) < NodeW * 0.6f;
            bool skipLayer = Math.Abs(t.LayoutX - s.LayoutX) > 360f && Math.Abs(t.LayoutY - s.LayoutY) < 30f;

            PointF p0, p1, p2, p3;
            if (sameCol)
            {
                p0 = new PointF(s.LayoutX + NodeW, s.LayoutY + NodeH / 2f + (hasReverse ? -10f : 0f));
                p3 = new PointF(t.LayoutX + NodeW, t.LayoutY + NodeH / 2f + (hasReverse ? 10f : 0f));
                float bulge = 64f + Math.Abs(p3.Y - p0.Y) * 0.15f;
                p1 = new PointF(p0.X + bulge, p0.Y);
                p2 = new PointF(p3.X + bulge, p3.Y);
            }
            else if (backward)
            {
                p0 = new PointF(s.LayoutX, s.LayoutY + NodeH / 2f + (hasReverse ? 14f : 0f));
                p3 = new PointF(t.LayoutX + NodeW, t.LayoutY + NodeH / 2f + (hasReverse ? 14f : 0f));
                float arc = hasReverse ? 54f : 44f;
                float dx = Math.Max(42f, Math.Abs(p0.X - p3.X) * 0.35f);
                p1 = new PointF(p0.X - dx, p0.Y + arc);
                p2 = new PointF(p3.X + dx, p3.Y + arc);
            }
            else
            {
                float yOff = hasReverse ? -14f : (skipLayer ? -68f : 0f);
                p0 = new PointF(s.LayoutX + NodeW, s.LayoutY + NodeH / 2f + (hasReverse ? -10f : 0f));
                p3 = new PointF(t.LayoutX, t.LayoutY + NodeH / 2f + (hasReverse ? -10f : 0f));
                float dx = Math.Max(38f, Math.Abs(p3.X - p0.X) * 0.42f);
                p1 = new PointF(p0.X + dx, p0.Y + yOff);
                p2 = new PointF(p3.X - dx, p3.Y + yOff);
            }

            // Exact cubic Bezier midpoint at t = 0.5
            float mx = 0.125f * p0.X + 0.375f * p1.X + 0.375f * p2.X + 0.125f * p3.X;
            float my = 0.125f * p0.Y + 0.375f * p1.Y + 0.375f * p2.Y + 0.125f * p3.Y;
            curve = new EdgeCurve { P0 = p0, P1 = p1, P2 = p2, P3 = p3, Mid = new PointF(mx, my) };
            return true;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(BackColor);

            if (_graph == null || _graph.Nodes.Count == 0)
            {
                g.DrawString("Run a workbook scan to visualise sheet dependencies.", _titleFont, _statsBrush, 20, 20);
                return;
            }

            g.TranslateTransform(_panX, _panY);
            g.ScaleTransform(_scale, _scale);

            var edgeCurves = new List<Tuple<int, DependencyGraphEdge, EdgeCurve, Color>>();

            // 1. Draw curved edge paths first (reusing single cached _arrowCap — zero GDI+ leak!)
            for (int i = 0; i < _graph.Edges.Count; i++)
            {
                var edge = _graph.Edges[i];
                if (!TryComputeEdgeCurve(edge, out EdgeCurve curve)) continue;

                bool isSel = _selectedEdgeIndex == i ||
                    (_selectedNodeId != null && (string.Equals(edge.SourceId, _selectedNodeId, StringComparison.OrdinalIgnoreCase) ||
                                                 string.Equals(edge.TargetId, _selectedNodeId, StringComparison.OrdinalIgnoreCase)));
                Color col = edge.IsPartOfSheetCycle ? Color.FromArgb(0xDC, 0x26, 0x26)
                          : isSel ? Color.FromArgb(0x1D, 0x4E, 0xD8)
                          : Color.FromArgb(0x94, 0xA3, 0xB8);
                float width = Math.Min(4f, 1.4f + (float)Math.Log10(edge.ReferenceCount + 1) * 1.2f) + (isSel ? 1f : 0f);

                using (var pen = new Pen(col, width))
                {
                    pen.CustomEndCap = _arrowCap;
                    g.DrawBezier(pen, curve.P0, curve.P1, curve.P2, curve.P3);
                }
                edgeCurves.Add(Tuple.Create(i, edge, curve, col));
            }

            // 2. Draw worksheet / external nodes
            foreach (var n in _graph.Nodes)
            {
                bool isSel = string.Equals(_selectedNodeId, n.Id, StringComparison.OrdinalIgnoreCase);
                Color fill;
                Color stroke;
                switch (n.Role)
                {
                    case SheetDependencyRole.Input: fill = Color.FromArgb(0xEC, 0xFD, 0xF5); stroke = Color.FromArgb(0x16, 0x65, 0x34); break;
                    case SheetDependencyRole.Calculation: fill = Color.FromArgb(0xEF, 0xF6, 0xFF); stroke = Color.FromArgb(0x2B, 0x6C, 0xB0); break;
                    case SheetDependencyRole.Output: fill = Color.FromArgb(0xEE, 0xF2, 0xFF); stroke = Color.FromArgb(0x1E, 0x3A, 0x5F); break;
                    case SheetDependencyRole.External: fill = Color.FromArgb(0xFF, 0xFB, 0xEB); stroke = Color.FromArgb(0xB4, 0x53, 0x09); break;
                    default: fill = Color.FromArgb(0xF8, 0xFA, 0xFC); stroke = Color.FromArgb(0x64, 0x74, 0x8B); break;
                }

                var rect = new RectangleF(n.LayoutX, n.LayoutY, NodeW, NodeH);
                using (var fillBr = new SolidBrush(fill))
                using (var borderPen = new Pen(isSel ? Color.FromArgb(0x1D, 0x4E, 0xD8) : stroke, isSel ? 2.8f : 1.5f))
                using (var roleBr = new SolidBrush(stroke))
                {
                    if (n.Visibility != SheetVisibilityKind.Visible) borderPen.DashStyle = DashStyle.Dash;
                    g.FillRectangle(fillBr, rect);
                    g.DrawRectangle(borderPen, rect.X, rect.Y, rect.Width, rect.Height);

                    float badgeReserve = 0f;
                    if (n.HighRiskCount > 0)
                    {
                        string badgeTxt = n.HighRiskCount.ToString(CultureInfo.InvariantCulture);
                        float bw = Math.Max(22f, badgeTxt.Length * 7f + 8f);
                        badgeReserve = bw + 6f;
                        var badgeRect = new RectangleF(rect.Right - bw - 6f, rect.Y + 6f, bw, 17f);
                        g.FillRectangle(_badgeRedBrush, badgeRect);
                        g.DrawString(badgeTxt, _pillFont, Brushes.White, badgeRect, _centerFmt);
                    }

                    var titleRect = new RectangleF(rect.X + 8f, rect.Y + 7f, Math.Max(40f, rect.Width - 16f - badgeReserve), 18f);
                    g.DrawString(n.Label, _titleFont, _titleBrush, titleRect, _ellipsisFmt);

                    string roleText = n.Role + (n.Visibility != SheetVisibilityKind.Visible ? $" ({n.Visibility})" : string.Empty);
                    var roleRect = new RectangleF(rect.X + 8f, rect.Y + 27f, rect.Width - 16f, 16f);
                    g.DrawString(roleText, _roleFont, roleBr, roleRect, _ellipsisFmt);

                    string stats = n.Role == SheetDependencyRole.External
                        ? $"Linked by {n.OutgoingEdges} sheet(s)"
                        : $"{n.FormulaCount} formulas · {n.IncomingEdges} in / {n.OutgoingEdges} out";
                    var statsRect = new RectangleF(rect.X + 8f, rect.Y + 45f, rect.Width - 16f, 16f);
                    g.DrawString(stats, _statsFont, _statsBrush, statsRect, _ellipsisFmt);
                }
            }

            // 3. Draw edge count pills IN FOREGROUND above nodes so skip-layer & cycle pills stay readable & clickable!
            foreach (var item in edgeCurves)
            {
                string cntText = item.Item2.ReferenceCount.ToString(CultureInfo.InvariantCulture);
                float pw = Math.Max(28f, cntText.Length * 6.5f + 12f);
                var pillRect = new RectangleF(item.Item3.Mid.X - pw / 2f, item.Item3.Mid.Y - 8.5f, pw, 17f);
                using (var pillPen = new Pen(item.Item4, 1.2f))
                using (var pillTxtBr = new SolidBrush(item.Item4))
                {
                    g.FillRectangle(Brushes.White, pillRect);
                    g.DrawRectangle(pillPen, pillRect.X, pillRect.Y, pillRect.Width, pillRect.Height);
                    g.DrawString(cntText, _pillFont, pillTxtBr, pillRect, _centerFmt);
                }
            }
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            base.OnMouseEnter(e);
            if (!Focused && CanFocus) Focus();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            Focus();
            if (e.Button == MouseButtons.Left)
            {
                _isPanning = true;
                _wasDragged = false;
                _mouseDownPoint = e.Location;
                _panStart = new Point((int)(e.X - _panX), (int)(e.Y - _panY));
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (_isPanning)
            {
                int dx = e.X - _mouseDownPoint.X;
                int dy = e.Y - _mouseDownPoint.Y;
                if (dx * dx + dy * dy > 16)
                {
                    _wasDragged = true;
                    _isAutoFit = false;
                }
                _panX = e.X - _panStart.X;
                _panY = e.Y - _panStart.Y;
                Invalidate();
            }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            _isPanning = false;
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            _isAutoFit = false;
            float prevScale = _scale;
            float factor = e.Delta > 0 ? 1.12f : 0.89f;
            _scale = Math.Max(0.25f, Math.Min(2.5f, _scale * factor));
            // Zoom smoothly around cursor location (e.X, e.Y)
            _panX = e.X - (e.X - _panX) * (_scale / prevScale);
            _panY = e.Y - (e.Y - _panY) * (_scale / prevScale);
            Invalidate();
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            base.OnMouseClick(e);
            if (_wasDragged || _graph == null) return;
            float gx = (e.X - _panX) / _scale;
            float gy = (e.Y - _panY) / _scale;

            // 1. Hit-test foreground edge count pills first (always on top!)
            for (int i = _graph.Edges.Count - 1; i >= 0; i--)
            {
                if (!TryComputeEdgeCurve(_graph.Edges[i], out EdgeCurve curve)) continue;
                var pillHit = new RectangleF(curve.Mid.X - 20f, curve.Mid.Y - 12f, 40f, 24f);
                if (pillHit.Contains(gx, gy))
                {
                    _selectedEdgeIndex = i;
                    _selectedNodeId = null;
                    Invalidate();
                    EdgeSelected?.Invoke(_graph.Edges[i]);
                    return;
                }
            }

            // 2. Hit-test nodes
            foreach (var n in _graph.Nodes)
            {
                if (gx >= n.LayoutX && gx <= n.LayoutX + NodeW && gy >= n.LayoutY && gy <= n.LayoutY + NodeH)
                {
                    _selectedNodeId = n.Id;
                    _selectedEdgeIndex = -1;
                    Invalidate();
                    NodeSelected?.Invoke(n);
                    return;
                }
            }

            // 3. Hit-test edge Bezier curves (sampled distance <= 8px)
            for (int i = _graph.Edges.Count - 1; i >= 0; i--)
            {
                if (!TryComputeEdgeCurve(_graph.Edges[i], out EdgeCurve curve)) continue;
                if (IsNearCubicBezier(gx, gy, curve, 8f))
                {
                    _selectedEdgeIndex = i;
                    _selectedNodeId = null;
                    Invalidate();
                    EdgeSelected?.Invoke(_graph.Edges[i]);
                    return;
                }
            }

            // 4. Clicked empty background -> clear selection
            _selectedNodeId = null;
            _selectedEdgeIndex = -1;
            Invalidate();
            SelectionCleared?.Invoke();
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);
            if (_graph == null) return;
            float gx = (e.X - _panX) / _scale;
            float gy = (e.Y - _panY) / _scale;
            foreach (var n in _graph.Nodes)
            {
                if (gx >= n.LayoutX && gx <= n.LayoutX + NodeW && gy >= n.LayoutY && gy <= n.LayoutY + NodeH)
                {
                    NodeDoubleClicked?.Invoke(n);
                    return;
                }
            }
        }

        private static bool IsNearCubicBezier(float px, float py, EdgeCurve c, float maxDist)
        {
            float maxDistSq = maxDist * maxDist;
            for (int step = 1; step < 20; step++)
            {
                float t = step / 20f;
                float u = 1f - t;
                float bx = u * u * u * c.P0.X + 3f * u * u * t * c.P1.X + 3f * u * t * t * c.P2.X + t * t * t * c.P3.X;
                float by = u * u * u * c.P0.Y + 3f * u * u * t * c.P1.Y + 3f * u * t * t * c.P2.Y + t * t * t * c.P3.Y;
                float dx = px - bx;
                float dy = py - by;
                if (dx * dx + dy * dy <= maxDistSq) return true;
            }
            return false;
        }
    }

    /// <summary>
    /// Modal dialog to configure OKO XL risk thresholds, allowed formula constants, and compare numeric tolerance.
    /// Validates numeric tolerance before closing (rejecting NaN, Infinity, negative, or non-numeric entries).
    /// </summary>
    internal static class OkoXlSettingsDialog
    {
        public static bool Show(OkoSettings settings, IWin32Window owner = null)
        {
            if (settings == null || UiPrompts.IsHeadlessAutomation) return false;

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var boldFont = new Font(baseFont, FontStyle.Bold))
            using (var form = new Form())
            {
                UiPrompts.BeginDialogLayout(form, baseFont);
                form.Text = "OKO XL — Audit & Compare Settings";
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.MaximizeBox = false;
                form.MinimizeBox = false;
                form.StartPosition = owner != null ? FormStartPosition.CenterParent : FormStartPosition.CenterScreen;

                var layout = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    ColumnCount = 2,
                    RowCount = 8,
                    Padding = new Padding(14)
                };
                layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
                layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                for (int r = 0; r < 8; r++) layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

                var lblConst = new Label
                {
                    Text = "Allowed constants inside formulas (comma-separated):",
                    AutoSize = true,
                    Font = boldFont,
                    Margin = new Padding(0, 0, 0, 4)
                };
                var txtConst = new TextBox
                {
                    Dock = DockStyle.Fill,
                    MinimumSize = new Size(460, 0),
                    Text = settings.ExcelAuditAllowedConstants ?? WorkbookAuditOptions.DefaultAllowedConstantsCsv,
                    Margin = new Padding(0, 0, 0, 3)
                };
                var lblConstHint = new Label
                {
                    Text = "Numbers ignored by Hardcoded Constant checks (negatives like -1 or -100 match automatically).",
                    AutoSize = true,
                    MaximumSize = new Size(480, 0),
                    ForeColor = Color.FromArgb(0x47, 0x55, 0x69),
                    Margin = new Padding(0, 0, 0, 12)
                };

                var lblIf = new Label { Text = "Flag nested IF deeper than:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 4, 12, 8) };
                var numIf = new NumericUpDown
                {
                    Width = 90,
                    Minimum = 1,
                    Maximum = 20,
                    Value = Math.Max(1, Math.Min(20, settings.ExcelAuditMaxNestedIfDepth)),
                    Anchor = AnchorStyles.Right,
                    Margin = new Padding(0, 2, 0, 8)
                };

                var lblLen = new Label { Text = "Flag formulas longer than (chars):", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 4, 12, 8) };
                var numLen = new NumericUpDown
                {
                    Width = 90,
                    Minimum = 50,
                    Maximum = 8192,
                    Value = Math.Max(50, Math.Min(8192, settings.ExcelAuditMaxFormulaLength)),
                    Anchor = AnchorStyles.Right,
                    Margin = new Padding(0, 2, 0, 8)
                };

                var lblTol = new Label { Text = "Compare numeric tolerance:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 4, 12, 4) };
                double safeInitTol = (!double.IsNaN(settings.ExcelCompareNumericTolerance) && !double.IsInfinity(settings.ExcelCompareNumericTolerance) && settings.ExcelCompareNumericTolerance >= 0.0)
                    ? settings.ExcelCompareNumericTolerance
                    : 1e-9;
                var txtTol = new TextBox
                {
                    Width = 120,
                    Text = safeInitTol.ToString("G", CultureInfo.InvariantCulture),
                    Anchor = AnchorStyles.Right,
                    Margin = new Padding(0, 2, 0, 4)
                };
                var lblTolHint = new Label
                {
                    Text = "Numeric differences <= tolerance count as unchanged (1E-09 ignores floating-point noise).",
                    AutoSize = true,
                    MaximumSize = new Size(480, 0),
                    ForeColor = Color.FromArgb(0x47, 0x55, 0x69),
                    Margin = new Padding(0, 0, 0, 14)
                };

                var btnBar = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    ColumnCount = 4,
                    RowCount = 1,
                    Margin = Padding.Empty,
                    Padding = Padding.Empty
                };
                btnBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                btnBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
                btnBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                btnBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                btnBar.RowStyles.Add(new RowStyle(SizeType.AutoSize));

                var btnReset = new Button
                {
                    Text = "Reset Defaults",
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    Padding = new Padding(8, 3, 8, 3),
                    Margin = Padding.Empty
                };
                btnReset.Click += (s, e) =>
                {
                    txtConst.Text = WorkbookAuditOptions.DefaultAllowedConstantsCsv;
                    numIf.Value = 3;
                    numLen.Value = 250;
                    txtTol.Text = "1E-09";
                };

                var btnOk = new Button
                {
                    Text = "Save",
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    Padding = new Padding(14, 3, 14, 3),
                    Margin = new Padding(0, 0, 8, 0)
                };
                var btnCancel = new Button
                {
                    Text = "Cancel",
                    DialogResult = DialogResult.Cancel,
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    Padding = new Padding(12, 3, 12, 3),
                    Margin = Padding.Empty
                };

                btnBar.Controls.Add(btnReset, 0, 0);
                btnBar.Controls.Add(btnOk, 2, 0);
                btnBar.Controls.Add(btnCancel, 3, 0);

                double parsedTol = safeInitTol;
                btnOk.Click += (s, e) =>
                {
                    if (!double.TryParse(txtTol.Text.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double tol) ||
                        double.IsNaN(tol) || double.IsInfinity(tol) || tol < 0.0)
                    {
                        MessageBox.Show(form, "Compare numeric tolerance must be a finite number >= 0 (e.g. 1E-09 or 0.0001).",
                            "Invalid Tolerance", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        txtTol.Focus();
                        txtTol.SelectAll();
                        return;
                    }
                    parsedTol = tol;
                    form.DialogResult = DialogResult.OK;
                    form.Close();
                };

                layout.Controls.Add(lblConst, 0, 0);
                layout.SetColumnSpan(lblConst, 2);
                layout.Controls.Add(txtConst, 0, 1);
                layout.SetColumnSpan(txtConst, 2);
                layout.Controls.Add(lblConstHint, 0, 2);
                layout.SetColumnSpan(lblConstHint, 2);
                layout.Controls.Add(lblIf, 0, 3);
                layout.Controls.Add(numIf, 1, 3);
                layout.Controls.Add(lblLen, 0, 4);
                layout.Controls.Add(numLen, 1, 4);
                layout.Controls.Add(lblTol, 0, 5);
                layout.Controls.Add(txtTol, 1, 5);
                layout.Controls.Add(lblTolHint, 0, 6);
                layout.SetColumnSpan(lblTolHint, 2);
                layout.Controls.Add(btnBar, 0, 7);
                layout.SetColumnSpan(btnBar, 2);

                form.AcceptButton = btnOk;
                form.CancelButton = btnCancel;
                form.Controls.Add(layout);
                form.AutoSize = true;
                form.AutoSizeMode = AutoSizeMode.GrowAndShrink;
                UiPrompts.EndDialogLayout(form, layout.PreferredSize);

                if (form.ShowDialog(owner) != DialogResult.OK) return false;

                settings.ExcelAuditAllowedConstants = string.IsNullOrWhiteSpace(txtConst.Text)
                    ? WorkbookAuditOptions.DefaultAllowedConstantsCsv
                    : txtConst.Text.Trim();
                settings.ExcelAuditMaxNestedIfDepth = (int)numIf.Value;
                settings.ExcelAuditMaxFormulaLength = (int)numLen.Value;
                settings.ExcelCompareNumericTolerance = parsedTol;
                return true;
            }
        }
    }
}
