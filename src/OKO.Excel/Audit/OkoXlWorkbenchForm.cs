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
        private bool _useModernUi = UiPrompts.ActiveModernUi;
        private FluentWinFormsPalette _palette;
        private bool _isStale;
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
        private FormulaMapLegendStrip _legendStrip;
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
            UiPrompts.EndDialogLayout(this, new Size(1104, 701), OfficeHostAccent.Excel);
            ApplyUiTheme(UiPrompts.ActiveModernUi);
            FormClosing += OnWorkbenchClosing;
            KeyDown += OnWorkbenchKeyDown;
        }

        public OkoXlAnalysisBundle CurrentBundle => _bundle;

        private FluentWinFormsPalette ActivePalette => _palette ?? (_palette = FluentWinFormsPalette.Create(OfficeHostAccent.Excel));

        public void ApplyUiTheme(bool useModernUi, OfficeUiThemeMode? themeOverride = null)
        {
            if (IsDisposed) return;
            _useModernUi = useModernUi;
            _palette = ModernWinFormsTheme.Apply(this, OfficeHostAccent.Excel, useModernUi, themeOverride);

            if (_exportCtx != null)
            {
                if (useModernUi && _palette.IsDark)
                {
                    _exportCtx.BackColor = _palette.Surface;
                    _exportCtx.ForeColor = _palette.Ink;
                }
                else
                {
                    _exportCtx.BackColor = SystemColors.Menu;
                    _exportCtx.ForeColor = SystemColors.MenuText;
                }
            }

            _legendStrip?.ApplyUiTheme(useModernUi, _palette);
            _mapCanvas?.ApplyUiTheme(useModernUi, _palette);
            _graphCanvas?.ApplyUiTheme(useModernUi, _palette);

            if (_isStale)
            {
                ApplyStaleVisualState();
            }
            else
            {
                ResetRescanButtonStyle();
            }

            ApplyDynamicColors();
        }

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
            _isStale = false;
            if (IsDisposed) return;
            try
            {
                Text = "OKO XL — Visualise & Compare";
                _lblStatusBadge.Text = "No scan loaded — click Rescan (F5) to inspect the active workbook.";
                _lblStatusBadge.ForeColor = _useModernUi ? ActivePalette.Muted : Color.FromArgb(0x47, 0x55, 0x69);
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
            _isStale = true;
            try
            {
                ApplyStaleVisualState();
            }
            catch { }
        }

        private void ApplyStaleVisualState()
        {
            FluentWinFormsPalette p = ActivePalette;
            _lblStatusBadge.Text = "Edited in Excel — press F5 or Rescan to refresh";
            _lblStatusBadge.ForeColor = _useModernUi ? p.WarnFg : Color.FromArgb(0xB4, 0x53, 0x09);
            if (_btnRescan != null)
            {
                _btnRescan.UseVisualStyleBackColor = false;
                _btnRescan.BackColor = _useModernUi ? p.WarnBg : Color.FromArgb(0xFE, 0xF3, 0xC7);
                _btnRescan.ForeColor = _useModernUi ? p.WarnFg : Color.FromArgb(0x78, 0x35, 0x0F);
                _btnRescan.Font = _boldFont;
            }
        }

        private void ResetRescanButtonStyle()
        {
            if (_btnRescan == null) return;
            ModernWinFormsTheme.StyleButton(_btnRescan, ActivePalette, isPrimary: true, useModernUi: _useModernUi);
            _btnRescan.Font = _useModernUi ? _boldFont : _baseFont;
        }

        private void ApplyDynamicColors()
        {
            FluentWinFormsPalette p = ActivePalette;
            if (_bundle?.RiskReport != null && !_isStale)
            {
                _lblStatusBadge.ForeColor = _bundle.RiskReport.HighRiskCount > 0
                    ? (_useModernUi ? p.DangerFg : Color.FromArgb(0x99, 0x1B, 0x1B))
                    : (_useModernUi ? p.SuccessFg : Color.FromArgb(0x16, 0x65, 0x34));
            }
            if (_lastDiff != null)
            {
                UpdateCompareSummaryBanner();
                if (_lvCompareSheets != null)
                {
                    foreach (ListViewItem lvi in _lvCompareSheets.Items)
                    {
                        bool hasChanges = false;
                        if (lvi.SubItems.Count > 6)
                        {
                            int fc = 0;
                            int.TryParse(lvi.SubItems[6].Text, out fc);
                            hasChanges = fc > 0 || !string.Equals(lvi.SubItems[1].Text, "Matched", StringComparison.Ordinal);
                        }
                        lvi.BackColor = _useModernUi ? p.Surface : SystemColors.Window;
                        lvi.ForeColor = hasChanges
                            ? (_useModernUi ? p.DangerFg : Color.FromArgb(0x99, 0x1B, 0x1B))
                            : (_useModernUi ? p.Ink : SystemColors.WindowText);
                    }
                }
                RefreshCompareDiffsList();
            }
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
            _isStale = false;
            if (bundle == null || IsDisposed) return;

            Text = $"OKO XL — Visualise & Compare — {bundle.Snapshot?.WorkbookName ?? "Workbook"}";
            _cmbScope.SelectedIndex = bundle.Options?.Scope == AuditScanScope.ActiveSheet ? 1 : 0;
            ResetRescanButtonStyle();

            var rr = bundle.RiskReport;
            string scannedAt = DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
            _lblStatusBadge.Text = $"High Risk: {rr.HighRiskCount}  |  Weakness: {rr.WeaknessCount}  |  Observation: {rr.ObservationCount}  (scanned {scannedAt})";
            _lblStatusBadge.ForeColor = rr.HighRiskCount > 0
                ? (_useModernUi ? ActivePalette.DangerFg : Color.FromArgb(0x99, 0x1B, 0x1B))
                : (_useModernUi ? ActivePalette.SuccessFg : Color.FromArgb(0x16, 0x65, 0x34));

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

        public void SetDefaultCompareRevisedPath(string path)
        {
            if (!string.IsNullOrWhiteSpace(path) && string.IsNullOrWhiteSpace(_txtRevFile.Text))
            {
                _txtRevFile.Text = path;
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
                    lvi.ForeColor = _useModernUi ? ActivePalette.DangerFg : Color.FromArgb(0x99, 0x1B, 0x1B);
                }
                else
                {
                    lvi.ForeColor = _useModernUi ? ActivePalette.Ink : SystemColors.WindowText;
                }
                _lvCompareSheets.Items.Add(lvi);
            }
            _lvCompareSheets.EndUpdate();

            RefreshCompareDiffsList();
        }

        private void UpdateCompareSummaryBanner()
        {
            if (_lastDiff == null || _lblCompareSummary == null) return;
            string truncNote = _lastDiff.CellDiffsTruncated
                ? $"  |  (First {_lastDiff.CellDiffs.Count:N0} of {_lastDiff.UncappedCellDiffCount:N0})"
                : string.Empty;
            string sheetNote = string.IsNullOrEmpty(_compareSheetFilter)
                ? string.Empty
                : $"  |  Filtered to '{_compareSheetFilter}' (double-click sheet again to clear)";
            if (_lastDiff.TotalDifferences == 0)
            {
                _lblCompareSummary.Text = $"Workbooks are identical within tolerance (0 differences)   |   VBA: {_lastDiff.VbaStatus}{sheetNote}";
                _lblCompareSummary.ForeColor = _useModernUi ? ActivePalette.SuccessFg : Color.FromArgb(0x16, 0x65, 0x34);
            }
            else
            {
                _lblCompareSummary.Text =
                    $"Diffs: {_lastDiff.TotalDifferences:N0}  |  VBA: {_lastDiff.VbaStatus}  |  Structure: {_lastDiff.StructuralDiffs.Count}  |  Names: {_lastDiff.DefinedNameDiffs.Count}  |  Links: {_lastDiff.ExternalLinkDiffs.Count}{truncNote}{sheetNote}";
                _lblCompareSummary.ForeColor = _useModernUi ? ActivePalette.DangerFg : Color.FromArgb(0x99, 0x1B, 0x1B);
            }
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
            // Top bar (explicit design width BEFORE adding Right-anchored controls so anchors map cleanly at every width!)
            var topBar = new Panel { Size = new Size(1080, 46), Dock = DockStyle.Top, BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9), Padding = new Padding(10, 8, 10, 8) };
            var lblScope = new Label { Text = "Scope:", Left = 10, Top = 14, Width = 44, AutoSize = false };
            _cmbScope = new ComboBox { Left = 56, Top = 10, Width = 126, DropDownStyle = ComboBoxStyle.DropDownList };
            _cmbScope.Items.AddRange(new object[] { "Whole Workbook", "Active Sheet" });
            _cmbScope.SelectedIndex = 0;
            _toolTip.SetToolTip(_cmbScope, "Choose whether Rescan inspects the whole workbook or only the active worksheet.");

            _btnRescan = new Button { Text = "Rescan", Left = 188, Top = 9, Width = 72, Height = 27, Tag = ModernWinFormsTheme.PrimaryButtonTag };
            _btnRescan.Click += (s, e) => _commands.RescanIntoHybridUi(_cmbScope.SelectedIndex == 1 ? AuditScanScope.ActiveSheet : AuditScanScope.WholeWorkbook);
            _toolTip.SetToolTip(_btnRescan, "Re-read the active workbook and refresh both the Visualise window and Audit Side Pane (F5).");

            var btnSidePane = new Button { Text = "Audit Side Pane", Left = 266, Top = 9, Width = 112, Height = 27 };
            btnSidePane.Click += (s, e) => _commands.ShowSidePane(OkoXlSideTabKind.Risks);
            _toolTip.SetToolTip(btnSidePane, "Open the dockable Audit Side Pane (Risks, Tracer & Pre-Share Hygiene) beside your Excel sheet.");

            var btnExportMenu = new Button { Text = "Export ▼", Left = 384, Top = 9, Width = 84, Height = 27 };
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

            var btnSettings = new Button { Text = "Settings...", Left = 474, Top = 9, Width = 78, Height = 27 };
            btnSettings.Click += (s, e) => _commands.ShowSettingsDialog(this);
            _toolTip.SetToolTip(btnSettings, "Configure allowed formula constants, nested-IF/length limits, and compare tolerance.");

            _lblWarningsBadge = new Label
            {
                Text = string.Empty,
                Left = 560,
                Top = 14,
                Width = 114,
                ForeColor = Color.FromArgb(0xB4, 0x53, 0x09),
                Font = _boldFont,
                Visible = false,
                Cursor = Cursors.Help,
                AutoEllipsis = true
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
                Left = 678,
                Top = 14,
                Width = 390,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                TextAlign = ContentAlignment.MiddleRight,
                Font = _boldFont,
                ForeColor = Color.FromArgb(0x1E, 0x3A, 0x5F),
                AutoEllipsis = true
            };

            topBar.Controls.AddRange(new Control[] { lblScope, _cmbScope, _btnRescan, btnSidePane, btnExportMenu, btnSettings, _lblWarningsBadge, _lblStatusBadge });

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

            var bar = new Panel { Size = new Size(1060, 68), Dock = DockStyle.Top };
            var lblSh = new Label { Text = "Worksheet:", Left = 4, Top = 10, Width = 70 };
            _cmbMapSheet = new ComboBox { Left = 76, Top = 6, Width = 176, DropDownStyle = ComboBoxStyle.DropDownList };
            _cmbMapSheet.SelectedIndexChanged += (s, e) => RefreshSelectedFormulaMap();

            var lblZoom = new Label { Text = "Zoom:", Left = 260, Top = 10, Width = 42 };
            _trkMapZoom = new TrackBar { Left = 304, Top = 4, Width = 112, Minimum = 8, Maximum = 26, Value = 16, TickStyle = TickStyle.None, AutoSize = false, Height = 26 };
            _trkMapZoom.ValueChanged += (s, e) => _mapCanvas.SetCellSize(_trkMapZoom.Value);
            _toolTip.SetToolTip(_trkMapZoom, "Zoom cell size (8 px overview to 26 px detailed codes).");

            var btnExportMap = new Button { Text = "Export 1:1 Map Book", Left = 424, Top = 5, Width = 148, Height = 26 };
            btnExportMap.Click += (s, e) => _commands.ExportFormulaMapWorkbook();
            _toolTip.SetToolTip(btnExportMap, "Export a brand-new unsaved workbook with 1:1 coordinate formula maps and colour Legend.");

            _lblMapStats = new Label
            {
                Left = 580,
                Top = 10,
                Width = 474,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Text = "Select a sheet to view its formula pattern map.",
                ForeColor = Color.FromArgb(0x33, 0x41, 0x55),
                AutoEllipsis = true
            };

            _legendStrip = new FormulaMapLegendStrip
            {
                Left = 4,
                Top = 37,
                Width = 1050,
                Height = 26,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Tag = ModernWinFormsTheme.PreserveColorsTag
            };
            bar.Controls.AddRange(new Control[] { lblSh, _cmbMapSheet, lblZoom, _trkMapZoom, btnExportMap, _lblMapStats, _legendStrip });

            _mapCanvas = new FormulaMapCanvas { Dock = DockStyle.Fill, Tag = ModernWinFormsTheme.PreserveColorsTag };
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
                Height = 26,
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

            var bar = new Panel { Size = new Size(1060, 38), Dock = DockStyle.Top };
            var btnHtml = new Button { Text = "Open Offline HTML/SVG...", Left = 4, Top = 5, Width = 176, Height = 26 };
            btnHtml.Click += (s, e) => _commands.ExportAndOpenHtmlDependencyGraph();
            _toolTip.SetToolTip(btnHtml, "Open a 100%-offline interactive HTML/SVG map in your browser with node dragging and SVG/PNG download.");

            var btnReset = new Button { Text = "Fit to Screen", Left = 186, Top = 5, Width = 92, Height = 26 };
            btnReset.Click += (s, e) => _graphCanvas.FitToViewport();
            _toolTip.SetToolTip(btnReset, "Re-centre and fit all sheet nodes into the canvas.");

            var lblHint = new Label
            {
                Left = 286,
                Top = 10,
                Width = 768,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Text = "Green=Input · Blue=Calc · Navy=Output · Amber=External · Red=Cycle  |  Drag pan · Scroll zoom · Click node/arrow · Double-click sheet to jump",
                ForeColor = Color.FromArgb(0x47, 0x55, 0x69),
                AutoEllipsis = true
            };
            bar.Controls.AddRange(new Control[] { btnHtml, btnReset, lblHint });

            var split = new SplitContainer();
            ((System.ComponentModel.ISupportInitialize)split).BeginInit();
            split.Size = new Size(1060, 560);
            split.Orientation = Orientation.Vertical;
            split.Panel1MinSize = 340;
            split.Panel2MinSize = 220;
            split.SplitterDistance = 610;
            split.Dock = DockStyle.Fill;
            ((System.ComponentModel.ISupportInitialize)split).EndInit();

            _graphCanvas = new DependencyGraphCanvas { Dock = DockStyle.Fill, Tag = ModernWinFormsTheme.PreserveColorsTag };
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
                Height = 28,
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

        // ---- TAB 3: OPEN XML WORKBOOK COMPARE (TableLayoutPanel: never collapses across TabPage resizes or DPI) ----
        private TabPage BuildCompareTab()
        {
            var tp = new TabPage("3. Compare Workbooks") { Padding = new Padding(6) };

            var top = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 106,
                ColumnCount = 6,
                RowCount = 3,
                Padding = new Padding(0, 2, 0, 4)
            };
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 146f));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 48f));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 96f));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 96f));
            top.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 130f));
            top.RowStyles.Add(new RowStyle(SizeType.Absolute, 33f));
            top.RowStyles.Add(new RowStyle(SizeType.Absolute, 33f));
            top.RowStyles.Add(new RowStyle(SizeType.Absolute, 34f));

            // Row 1: Baseline file (supports drag-and-drop!)
            var lblBase = new Label { Text = "Baseline (.xlsx/.xlsm):", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
            _txtBaseFile = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(3, 5, 6, 3), AllowDrop = true };
            AttachExcelFileDrop(_txtBaseFile);
            var btnBrowseBase = new Button { Text = "Browse...", Dock = DockStyle.Fill, Margin = new Padding(3, 3, 3, 3) };
            btnBrowseBase.Click += (s, e) => PickWorkbookFile(_txtBaseFile);

            var btnSwap = new Button { Text = "⇄ Swap", Dock = DockStyle.Fill, Margin = new Padding(3, 3, 3, 3) };
            btnSwap.Click += (s, e) =>
            {
                string tmp = _txtBaseFile.Text;
                _txtBaseFile.Text = _txtRevFile.Text;
                _txtRevFile.Text = tmp;
            };
            _toolTip.SetToolTip(btnSwap, "Swap the Baseline and Revised workbook paths.");

            var btnRunCompare = new Button { Text = "Compare Files", Dock = DockStyle.Fill, Margin = new Padding(4, 3, 2, 3), Font = _boldFont, Tag = ModernWinFormsTheme.PrimaryButtonTag };
            btnRunCompare.Click += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(_txtBaseFile.Text) || string.IsNullOrWhiteSpace(_txtRevFile.Text))
                {
                    UiPrompts.ShowWarning("OKO XL - Compare", "Select both a Baseline file and a Revised .xlsx/.xlsm file first.");
                    return;
                }
                _commands.CompareOpenXmlFilesIntoWorkbench(_txtBaseFile.Text.Trim(), _txtRevFile.Text.Trim());
            };

            // Row 2: Revised file (supports drag-and-drop!)
            var lblRev = new Label { Text = "Revised (.xlsx/.xlsm):", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
            _txtRevFile = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(3, 5, 6, 3), AllowDrop = true };
            AttachExcelFileDrop(_txtRevFile);
            var btnBrowseRev = new Button { Text = "Browse...", Dock = DockStyle.Fill, Margin = new Padding(3, 3, 3, 3) };
            btnBrowseRev.Click += (s, e) => PickWorkbookFile(_txtRevFile);
            var btnUseActive = new Button { Text = "Active", Dock = DockStyle.Fill, Margin = new Padding(3, 3, 3, 3) };
            btnUseActive.Click += (s, e) =>
            {
                string p = _commands.TryGetActiveWorkbookSavedPath();
                if (!string.IsNullOrEmpty(p)) _txtRevFile.Text = p;
                else UiPrompts.ShowWarning("OKO XL - Compare", "Active workbook is not saved locally as an .xlsx or .xlsm file.");
            };
            _toolTip.SetToolTip(btnUseActive, "Use the currently active saved Excel workbook as the Revised file.");

            // Row 3: Summary + Filter + Export Compare Book
            _lblCompareSummary = new Label
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = _boldFont,
                AutoEllipsis = true,
                UseMnemonic = false,
                Text = "Offline Open XML diff — drag & drop or browse closed .xlsx/.xlsm files."
            };
            var lblFilter = new Label { Text = "Show:", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleRight, Margin = new Padding(0, 0, 4, 0) };
            _cmbCompareFilter = new ComboBox { Dock = DockStyle.Fill, Margin = new Padding(3, 5, 3, 3), DropDownStyle = ComboBoxStyle.DropDownList };
            _cmbCompareFilter.Items.AddRange(new object[] { "All Differences", "Formula Changes", "Value Changes", "Added / Removed", "Structure, Names & Links" });
            _cmbCompareFilter.SelectedIndex = 0;
            _cmbCompareFilter.SelectedIndexChanged += (s, e) => RefreshCompareDiffsList();

            _btnExportCompareTab = new Button { Text = "Export Report", Dock = DockStyle.Fill, Margin = new Padding(4, 3, 2, 3), Enabled = false };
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
                string targetName = string.IsNullOrEmpty(targetPath) ? null : Path.GetFileName(targetPath);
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
            FluentWinFormsPalette p = ActivePalette;
            Color inkFg = _useModernUi ? p.Ink : SystemColors.WindowText;
            if (filter == 0 || filter == 4)
            {
                foreach (string st in _lastDiff.StructuralDiffs)
                {
                    var lvi = new ListViewItem(new[] { "(Workbook)", "", "", "Structure / VBA", st, "", "", "" });
                    lvi.BackColor = _useModernUi ? p.DangerBg : Color.FromArgb(0xFE, 0xF2, 0xF2);
                    lvi.ForeColor = inkFg;
                    _lvCompareDiffs.Items.Add(lvi);
                }
                foreach (string dn in _lastDiff.DefinedNameDiffs)
                {
                    var lvi = new ListViewItem(new[] { "(Workbook)", "", "", "Defined Name", dn, "", "", "" });
                    lvi.BackColor = _useModernUi ? p.VioletBg : Color.FromArgb(0xF5, 0xF3, 0xFF);
                    lvi.ForeColor = inkFg;
                    _lvCompareDiffs.Items.Add(lvi);
                }
                foreach (string el in _lastDiff.ExternalLinkDiffs)
                {
                    var lvi = new ListViewItem(new[] { "(Workbook)", "", "", "External Link", el, "", "", "" });
                    lvi.BackColor = _useModernUi ? p.WarnBg : Color.FromArgb(0xFF, 0xFB, 0xEB);
                    lvi.ForeColor = inkFg;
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
                    { Tag = d, ForeColor = inkFg };

                    if (d.Kind == CellDiffKind.FormulaChanged) lvi.BackColor = _useModernUi ? p.DangerBg : Color.FromArgb(0xFE, 0xF2, 0xF2);
                    else if (d.Kind == CellDiffKind.ValueChanged) lvi.BackColor = _useModernUi ? p.WarnBg : Color.FromArgb(0xFF, 0xFB, 0xEB);
                    else if (d.Kind == CellDiffKind.Added) lvi.BackColor = _useModernUi ? p.SuccessBg : Color.FromArgb(0xF0, 0xFD, 0xF4);
                    else if (d.Kind == CellDiffKind.Removed) lvi.BackColor = _useModernUi ? p.Subtle : Color.FromArgb(0xF1, 0xF5, 0xF9);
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
                if (!string.IsNullOrWhiteSpace(target.Text) && File.Exists(target.Text))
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
            ApplyUiTheme(UiPrompts.ActiveModernUi);

            FormClosing += (s, e) =>
            {
                if (!_allowRealClose && e.CloseReason == CloseReason.UserClosing)
                {
                    e.Cancel = true;
                    Hide();
                }
            };
        }

        public void ApplyUiTheme(bool useModernUi, OfficeUiThemeMode? themeOverride = null)
        {
            if (IsDisposed) return;
            ModernWinFormsTheme.Apply(this, OfficeHostAccent.Excel, useModernUi, themeOverride);
            SidePaneControl?.ApplyUiTheme(useModernUi, themeOverride);
        }

        public void ForceCloseForShutdown()
        {
            _allowRealClose = true;
            try { if (!IsDisposed) Close(); } catch { }
        }
    }

    /// <summary>
    /// Colour-swatched chip legend for the 2D Formula Map showing each pastel cell colour next to its
    /// single-character code and plain-English label (cached GDI+ handles, cleanly disposed).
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
        private readonly Font _codeFont = new Font("Consolas", 8f, FontStyle.Bold);
        private readonly Font _labelFont = new Font("Segoe UI", 8.25f);
        private readonly StringFormat _centerFmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
        private bool _disposed;

        public FormulaMapLegendStrip()
        {
            DoubleBuffered = true;
            SetStyle(ControlStyles.ResizeRedraw | ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint, true);
            foreach (var item in LegendItems)
            {
                _brushes[item.Item1] = new SolidBrush(ExcelAuditReportExporter.GetFormulaMapColor(item.Item1));
            }
        }

        public void ApplyUiTheme(bool useModernUi, FluentWinFormsPalette palette)
        {
            if (useModernUi && palette != null && palette.IsDark)
            {
                _textBrush.Color = palette.Ink;
                _chipBorder.Color = palette.Border;
            }
            else
            {
                _textBrush.Color = Color.FromArgb(0x33, 0x41, 0x55);
                _chipBorder.Color = Color.FromArgb(0x94, 0xA3, 0xB8);
            }
            Invalidate();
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
            int chipSize = 18;
            int yChip = Math.Max(1, (Height - chipSize) / 2);

            foreach (var item in LegendItems)
            {
                string code = FormulaMapSheet.GetCode(item.Item1);
                string label = item.Item2;
                SizeF textSz = g.MeasureString(label, _labelFont);
                int itemWidth = chipSize + 4 + (int)Math.Ceiling(textSz.Width) + 12;
                if (x + chipSize > Width) break;

                var rect = new Rectangle(x, yChip, chipSize, chipSize);
                if (_brushes.TryGetValue(item.Item1, out SolidBrush br))
                {
                    g.FillRectangle(br, rect);
                }
                g.DrawRectangle(_chipBorder, rect);
                g.DrawString(code, _codeFont, _codeBrush, rect, _centerFmt);

                float ty = Math.Max(0f, (Height - textSz.Height) / 2f);
                g.DrawString(label, _labelFont, _textBrush, x + chipSize + 4, ty);
                x += itemWidth;
            }
        }
    }

    /// <summary>
    /// Virtual-scrolled 2D Formula Map viewport with pinned sticky column/row headers,
    /// cached GDI+ brushes/pens/fonts (zero per-cell brush churn), mouse-wheel scrolling,
    /// hover cell inspection, and click-to-jump into live Excel without hitting Win32's 32,767px ceiling.
    /// </summary>
    internal sealed class FormulaMapCanvas : UserControl
    {
        private const int HeaderColWidth = 52;
        private const int HeaderRowHeight = 22;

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
        private readonly StringFormat _centerFormat = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };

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

            foreach (FormulaMapCellKind k in Enum.GetValues(typeof(FormulaMapCellKind)))
            {
                if (k == FormulaMapCellKind.Empty) continue;
                _cellBrushes[k] = new SolidBrush(ExcelAuditReportExporter.GetFormulaMapColor(k));
            }
            _codeFont = new Font("Consolas", Math.Max(6.5f, _cellSize * 0.56f), FontStyle.Bold);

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

        public void ApplyUiTheme(bool useModernUi, FluentWinFormsPalette palette)
        {
            if (useModernUi && palette != null && palette.IsDark)
            {
                BackColor = palette.Surface;
                _headerBgBrush.Color = palette.Subtle;
                _headerTextBrush.Color = palette.Ink;
                _gridPen.Color = Color.FromArgb(0x35, 0x3D, 0x4D);
                _headerBorderPen.Color = palette.Border;
                _hoverPen.Color = palette.AccentText;
            }
            else if (useModernUi && palette != null)
            {
                BackColor = Color.White;
                _headerBgBrush.Color = palette.Subtle;
                _headerTextBrush.Color = Color.FromArgb(0x33, 0x41, 0x55);
                _gridPen.Color = Color.FromArgb(0xE2, 0xE8, 0xF0);
                _headerBorderPen.Color = palette.Border;
                _hoverPen.Color = palette.PrimaryFill;
            }
            else
            {
                BackColor = Color.White;
                _headerBgBrush.Color = Color.FromArgb(0xF1, 0xF5, 0xF9);
                _headerTextBrush.Color = Color.FromArgb(0x33, 0x41, 0x55);
                _gridPen.Color = Color.FromArgb(0xE2, 0xE8, 0xF0);
                _headerBorderPen.Color = Color.FromArgb(0xCB, 0xD5, 0xE1);
                _hoverPen.Color = Color.FromArgb(0x1E, 0x3A, 0x5F);
            }
            Invalidate();
        }

        public void SetCellSize(int size)
        {
            int clamped = Math.Max(8, Math.Min(28, size));
            if (clamped == _cellSize) return;
            _cellSize = clamped;
            var oldFont = _codeFont;
            _codeFont = new Font("Consolas", Math.Max(6.5f, _cellSize * 0.56f), FontStyle.Bold);
            oldFont?.Dispose();
            UpdateScrollBars(resetPosition: false);
            Invalidate();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            UpdateScrollBars(resetPosition: false);
        }

        private int ViewportWidth => Math.Max(1, ClientSize.Width - HeaderColWidth - (_vScroll.Visible ? _vScroll.Width : 0));
        private int ViewportHeight => Math.Max(1, ClientSize.Height - HeaderRowHeight - (_hScroll.Visible ? _hScroll.Height : 0));

        private void UpdateScrollBars(bool resetPosition)
        {
            if (_totalRows <= 0 || _totalCols <= 0)
            {
                _vScroll.Visible = false;
                _hScroll.Visible = false;
                return;
            }

            int visibleCols = Math.Max(1, (ClientSize.Width - HeaderColWidth - SystemInformation.VerticalScrollBarWidth) / _cellSize);
            int visibleRows = Math.Max(1, (ClientSize.Height - HeaderRowHeight - SystemInformation.HorizontalScrollBarHeight) / _cellSize);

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
            g.Clear(BackColor);

            if (_map == null || _totalRows <= 0 || _totalCols <= 0)
            {
                g.DrawString("No populated cells on this worksheet.", _headerFont, _headerTextBrush, 16, 16);
                return;
            }

            int firstRow = (_vScroll.Visible ? _vScroll.Value : 0) + 1;
            int firstCol = (_hScroll.Visible ? _hScroll.Value : 0) + 1;
            int visRows = Math.Min(_totalRows - firstRow + 1, (ViewportHeight / _cellSize) + 2);
            int visCols = Math.Min(_totalCols - firstCol + 1, (ViewportWidth / _cellSize) + 2);

            int gridRight = HeaderColWidth + visCols * _cellSize;
            int gridBottom = HeaderRowHeight + visRows * _cellSize;

            // Sticky top-left corner + headers
            g.FillRectangle(_headerBgBrush, 0, 0, ClientSize.Width, HeaderRowHeight);
            g.FillRectangle(_headerBgBrush, 0, 0, HeaderColWidth, ClientSize.Height);

            // Column headers
            for (int ci = 0; ci < visCols; ci++)
            {
                int col = firstCol + ci;
                int x = HeaderColWidth + ci * _cellSize;
                g.DrawLine(_gridPen, x, HeaderRowHeight, x, gridBottom);
                if (_cellSize >= 12 || col % 5 == 1)
                {
                    g.DrawString(ExcelFormulaReferenceParser.ColumnIndexToLetters(col), _headerFont, _headerTextBrush,
                        new RectangleF(x, 0, _cellSize, HeaderRowHeight), _centerFormat);
                }
            }

            // Row headers + visible cells
            for (int ri = 0; ri < visRows; ri++)
            {
                int row = firstRow + ri;
                int y = HeaderRowHeight + ri * _cellSize;
                g.DrawLine(_gridPen, HeaderColWidth, y, gridRight, y);
                if (_cellSize >= 11 || row % 5 == 1)
                {
                    g.DrawString(row.ToString(CultureInfo.InvariantCulture), _headerFont, _headerTextBrush,
                        new RectangleF(0, y, HeaderColWidth - 4, _cellSize), _centerFormat);
                }

                for (int ci = 0; ci < visCols; ci++)
                {
                    int col = firstCol + ci;
                    if (_map.CellKinds.TryGetValue(SheetSnapshot.CellKey(row, col), out FormulaMapCellKind kind) &&
                        kind != FormulaMapCellKind.Empty)
                    {
                        int x = HeaderColWidth + ci * _cellSize;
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
                int hx = HeaderColWidth + (_hoverCol - firstCol) * _cellSize;
                int hy = HeaderRowHeight + (_hoverRow - firstRow) * _cellSize;
                g.DrawRectangle(_hoverPen, hx + 1, hy + 1, Math.Max(2, _cellSize - 2), Math.Max(2, _cellSize - 2));
            }

            g.DrawLine(_headerBorderPen, HeaderColWidth, 0, HeaderColWidth, ClientSize.Height);
            g.DrawLine(_headerBorderPen, 0, HeaderRowHeight, ClientSize.Width, HeaderRowHeight);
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
            if (_map == null || x < HeaderColWidth || y < HeaderRowHeight ||
                x >= HeaderColWidth + ViewportWidth || y >= HeaderRowHeight + ViewportHeight)
            {
                return false;
            }
            int firstRow = (_vScroll.Visible ? _vScroll.Value : 0) + 1;
            int firstCol = (_hScroll.Visible ? _hScroll.Value : 0) + 1;
            col = firstCol + (x - HeaderColWidth) / _cellSize;
            row = firstRow + (y - HeaderRowHeight) / _cellSize;
            return row >= 1 && row <= _totalRows && col >= 1 && col <= _totalCols;
        }
    }

    /// <summary>
    /// Interactive GDI+ Workbook Dependency Graph with cached GDI+ handles (zero AdjustableArrowCap leak!),
    /// working cursor-centered mouse-wheel zoom, drag-vs-click separation, non-overlapping curved
    /// bidirectional &amp; skip-layer arrows, foreground count pills, and auto-fit viewport framing.
    /// </summary>
    internal sealed class DependencyGraphCanvas : Control
    {
        private const float NodeW = 192f;
        private const float NodeH = 66f;

        private readonly Font _titleFont = new Font("Segoe UI", 9.5f, FontStyle.Bold);
        private readonly Font _roleFont = new Font("Segoe UI", 8f, FontStyle.Bold);
        private readonly Font _statsFont = new Font("Segoe UI", 8f);
        private readonly Font _pillFont = new Font("Segoe UI", 7.5f, FontStyle.Bold);
        private readonly AdjustableArrowCap _arrowCap = new AdjustableArrowCap(4.5f, 5.5f, true);
        private readonly SolidBrush _titleBrush = new SolidBrush(Color.FromArgb(0x0F, 0x17, 0x2A));
        private readonly SolidBrush _statsBrush = new SolidBrush(Color.FromArgb(0x47, 0x55, 0x69));
        private readonly SolidBrush _badgeRedBrush = new SolidBrush(Color.FromArgb(0xDC, 0x26, 0x26));
        private readonly StringFormat _centerFmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };

        private WorkbookDependencyGraph _graph;
        private Dictionary<string, DependencyGraphNode> _nodeMap = new Dictionary<string, DependencyGraphNode>(StringComparer.OrdinalIgnoreCase);
        private HashSet<string> _edgeDirSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private float _scale = 1.0f;
        private float _panX = 24f;
        private float _panY = 24f;
        private bool _isPanning;
        private bool _wasDragged;
        private Point _panStart;
        private Point _mouseDownPoint;
        private string _selectedNodeId;
        private int _selectedEdgeIndex = -1;
        private bool _isDarkModern;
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

        public void ApplyUiTheme(bool useModernUi, FluentWinFormsPalette palette)
        {
            _isDarkModern = useModernUi && palette != null && palette.IsDark;
            if (_isDarkModern)
            {
                BackColor = palette.Canvas;
                _titleBrush.Color = palette.Ink;
                _statsBrush.Color = palette.Muted;
                _badgeRedBrush.Color = Color.FromArgb(0xEF, 0x44, 0x44);
            }
            else
            {
                BackColor = Color.FromArgb(0xF8, 0xFA, 0xFC);
                _titleBrush.Color = Color.FromArgb(0x0F, 0x17, 0x2A);
                _statsBrush.Color = Color.FromArgb(0x47, 0x55, 0x69);
                _badgeRedBrush.Color = Color.FromArgb(0xDC, 0x26, 0x26);
            }
            Invalidate();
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
            if (_graph == null || _graph.Nodes.Count == 0 || ClientSize.Width <= 40 || ClientSize.Height <= 40)
            {
                _scale = 1.0f;
                _panX = 24f;
                _panY = 24f;
                Invalidate();
                return;
            }

            float minX = _graph.Nodes.Min(n => n.LayoutX) - 48f;
            float minY = _graph.Nodes.Min(n => n.LayoutY) - 48f;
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
                float yOff = hasReverse ? -14f : (skipLayer ? -46f : 0f);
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
                Color col = edge.IsPartOfSheetCycle ? (_isDarkModern ? Color.FromArgb(0xF8, 0x71, 0x71) : Color.FromArgb(0xDC, 0x26, 0x26))
                          : isSel ? (_isDarkModern ? Color.FromArgb(0x60, 0xA5, 0xFA) : Color.FromArgb(0x1D, 0x4E, 0xD8))
                          : (_isDarkModern ? Color.FromArgb(0x64, 0x74, 0x8B) : Color.FromArgb(0x94, 0xA3, 0xB8));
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
                    case SheetDependencyRole.Input:
                        fill = _isDarkModern ? Color.FromArgb(0x16, 0x32, 0x27) : Color.FromArgb(0xEC, 0xFD, 0xF5);
                        stroke = _isDarkModern ? Color.FromArgb(0x34, 0xD3, 0x99) : Color.FromArgb(0x16, 0x65, 0x34);
                        break;
                    case SheetDependencyRole.Calculation:
                        fill = _isDarkModern ? Color.FromArgb(0x1A, 0x2B, 0x42) : Color.FromArgb(0xEF, 0xF6, 0xFF);
                        stroke = _isDarkModern ? Color.FromArgb(0x60, 0xA5, 0xFA) : Color.FromArgb(0x2B, 0x6C, 0xB0);
                        break;
                    case SheetDependencyRole.Output:
                        fill = _isDarkModern ? Color.FromArgb(0x22, 0x25, 0x46) : Color.FromArgb(0xEE, 0xF2, 0xFF);
                        stroke = _isDarkModern ? Color.FromArgb(0xA5, 0xB4, 0xFC) : Color.FromArgb(0x1E, 0x3A, 0x5F);
                        break;
                    case SheetDependencyRole.External:
                        fill = _isDarkModern ? Color.FromArgb(0x38, 0x2C, 0x16) : Color.FromArgb(0xFF, 0xFB, 0xEB);
                        stroke = _isDarkModern ? Color.FromArgb(0xFB, 0xBF, 0x24) : Color.FromArgb(0xB4, 0x53, 0x09);
                        break;
                    default:
                        fill = _isDarkModern ? Color.FromArgb(0x27, 0x2B, 0x34) : Color.FromArgb(0xF8, 0xFA, 0xFC);
                        stroke = _isDarkModern ? Color.FromArgb(0x94, 0xA3, 0xB8) : Color.FromArgb(0x64, 0x74, 0x8B);
                        break;
                }

                var rect = new RectangleF(n.LayoutX, n.LayoutY, NodeW, NodeH);
                Color selStroke = _isDarkModern ? Color.FromArgb(0x38, 0xBD, 0xF8) : Color.FromArgb(0x1D, 0x4E, 0xD8);
                using (var fillBr = new SolidBrush(fill))
                using (var borderPen = new Pen(isSel ? selStroke : stroke, isSel ? 2.8f : 1.5f))
                using (var roleBr = new SolidBrush(stroke))
                {
                    if (n.Visibility != SheetVisibilityKind.Visible) borderPen.DashStyle = DashStyle.Dash;
                    g.FillRectangle(fillBr, rect);
                    g.DrawRectangle(borderPen, rect.X, rect.Y, rect.Width, rect.Height);

                    int maxTitle = n.HighRiskCount > 0 ? 18 : 22;
                    string title = n.Label.Length > maxTitle ? n.Label.Substring(0, maxTitle - 1) + "…" : n.Label;
                    g.DrawString(title, _titleFont, _titleBrush, rect.X + 8, rect.Y + 7);
                    string roleText = n.Role + (n.Visibility != SheetVisibilityKind.Visible ? $" ({n.Visibility})" : string.Empty);
                    g.DrawString(roleText, _roleFont, roleBr, rect.X + 8, rect.Y + 27);
                    string stats = n.Role == SheetDependencyRole.External
                        ? $"Linked by {n.OutgoingEdges} sheet(s)"
                        : $"{n.FormulaCount} formulas · {n.IncomingEdges} in / {n.OutgoingEdges} out";
                    g.DrawString(stats, _statsFont, _statsBrush, rect.X + 8, rect.Y + 44);

                    if (n.HighRiskCount > 0)
                    {
                        string badgeTxt = n.HighRiskCount.ToString(CultureInfo.InvariantCulture);
                        float bw = Math.Max(22f, badgeTxt.Length * 7f + 8f);
                        var badgeRect = new RectangleF(rect.Right - bw - 6, rect.Y + 6, bw, 17);
                        g.FillRectangle(_badgeRedBrush, badgeRect);
                        g.DrawString(badgeTxt, _pillFont, Brushes.White, badgeRect, _centerFmt);
                    }
                }
            }

            // 3. Draw edge count pills IN FOREGROUND above nodes so skip-layer & cycle pills stay readable & clickable!
            foreach (var item in edgeCurves)
            {
                string cntText = item.Item2.ReferenceCount.ToString(CultureInfo.InvariantCulture);
                float pw = Math.Max(28f, cntText.Length * 6.5f + 12f);
                var pillRect = new RectangleF(item.Item3.Mid.X - pw / 2f, item.Item3.Mid.Y - 8.5f, pw, 17f);
                using (var pillBg = new SolidBrush(_isDarkModern ? Color.FromArgb(0x22, 0x26, 0x30) : Color.White))
                using (var pillPen = new Pen(item.Item4, 1.2f))
                using (var pillTxtBr = new SolidBrush(item.Item4))
                {
                    g.FillRectangle(pillBg, pillRect);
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
                if (dx * dx + dy * dy > 16) _wasDragged = true;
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

                var lblConst = new Label { Text = "Allowed constants inside formulas (comma-separated):", Left = 16, Top = 14, Width = 480, Font = boldFont };
                var txtConst = new TextBox { Left = 16, Top = 36, Width = 484, Text = settings.ExcelAuditAllowedConstants ?? WorkbookAuditOptions.DefaultAllowedConstantsCsv };
                var lblConstHint = new Label { Text = "Numbers ignored by Hardcoded Constant checks (negatives like -1 or -100 match automatically).", Left = 16, Top = 62, Width = 484, ForeColor = Color.FromArgb(0x47, 0x55, 0x69) };

                var lblIf = new Label { Text = "Flag nested IF deeper than:", Left = 16, Top = 96, Width = 220 };
                var numIf = new NumericUpDown { Left = 240, Top = 93, Width = 80, Minimum = 1, Maximum = 20, Value = Math.Max(1, Math.Min(20, settings.ExcelAuditMaxNestedIfDepth)) };

                var lblLen = new Label { Text = "Flag formulas longer than (chars):", Left = 16, Top = 130, Width = 220 };
                var numLen = new NumericUpDown { Left = 240, Top = 127, Width = 80, Minimum = 50, Maximum = 8192, Value = Math.Max(50, Math.Min(8192, settings.ExcelAuditMaxFormulaLength)) };

                var lblTol = new Label { Text = "Compare numeric tolerance:", Left = 16, Top = 164, Width = 220 };
                double safeInitTol = (!double.IsNaN(settings.ExcelCompareNumericTolerance) && !double.IsInfinity(settings.ExcelCompareNumericTolerance) && settings.ExcelCompareNumericTolerance >= 0.0)
                    ? settings.ExcelCompareNumericTolerance
                    : 1e-9;
                var txtTol = new TextBox { Left = 240, Top = 161, Width = 120, Text = safeInitTol.ToString("G", CultureInfo.InvariantCulture) };
                var lblTolHint = new Label { Text = "Numeric differences <= tolerance count as unchanged (1E-09 ignores floating-point noise).", Left = 16, Top = 188, Width = 484, ForeColor = Color.FromArgb(0x47, 0x55, 0x69) };

                var btnReset = new Button { Text = "Reset Defaults", Left = 16, Top = 226, Width = 115, Height = 30 };
                btnReset.Click += (s, e) =>
                {
                    txtConst.Text = WorkbookAuditOptions.DefaultAllowedConstantsCsv;
                    numIf.Value = 3;
                    numLen.Value = 250;
                    txtTol.Text = "1E-09";
                };

                var btnOk = new Button { Text = "Save", Left = 326, Top = 226, Width = 82, Height = 30 };
                var btnCancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, Left = 416, Top = 226, Width = 84, Height = 30 };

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

                form.AcceptButton = btnOk;
                form.CancelButton = btnCancel;
                form.Controls.AddRange(new Control[] { lblConst, txtConst, lblConstHint, lblIf, numIf, lblLen, numLen, lblTol, txtTol, lblTolHint, btnReset, btnOk, btnCancel });
                UiPrompts.EndDialogLayout(form, new Size(520, 276), OfficeHostAccent.Excel);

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
