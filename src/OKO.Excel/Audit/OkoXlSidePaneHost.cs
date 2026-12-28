using System;
using System.Drawing;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Excel.Audit;

namespace OKO.Excel.Audit
{
    internal enum OkoXlSideTabKind
    {
        Risks = 0,
        Tracer = 1,
        Hygiene = 2
    }

    /// <summary>
    /// Native Excel Custom Task Pane ActiveX host (ProgId: OKO.ExcelTaskPaneHost) providing a
    /// compact, vertical dockable side pane for side-by-side audit workflows:
    /// Risks &amp; Sheet Matrix, Multi-Level Precedent/Dependent Tracer, and Pre-Share Hygiene.
    /// Can also be hosted inside a modeless fallback window when Custom Task Panes are unavailable.
    /// </summary>
    [ComVisible(true)]
    [Guid("E220D4B2-8C3E-4D9F-8B22-000100000011")]
    [ProgId("OKO.ExcelTaskPaneHost")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public sealed class OkoXlSidePaneHost : UserControl
    {
        private ExcelAuditCommands _commands;
        private readonly Font _baseFont;
        private readonly Font _boldFont;
        private readonly Font _monoFont;
        private readonly ToolTip _toolTip = new ToolTip();

        private ContextMenuStrip _visualiseMenu;
        private OkoXlAnalysisBundle _bundle;
        private TraceTreeNode _lastTraceRoot;
        private bool _updatingTraceControls;
        private bool _useModernUi = UiPrompts.ActiveModernUi;
        private FluentWinFormsPalette _palette;
        private bool _isStale;
        private bool _disposed;

        // Top header bar
        private ComboBox _cmbScope;
        private Button _btnRescan;
        private Label _lblStatusBadge;
        private Label _lblWarningsBadge;
        private TabControl _tabs;

        // Tab 1: Risks
        private ListView _lvSheetMatrix;
        private ComboBox _cmbRiskSeverity;
        private ComboBox _cmbRiskSheet;
        private TextBox _txtRiskSearch;
        private Label _lblRiskFilterCount;
        private ListView _lvFindings;
        private TextBox _txtFindingDetail;

        // Tab 2: Tracer
        private RadioButton _radTracePrec;
        private RadioButton _radTraceDep;
        private NumericUpDown _numTraceDepth;
        private Label _lblTraceRoot;
        private TreeView _tvTrace;
        private TextBox _txtTraceFormula;

        // Tab 3: Hygiene
        private Label _lblHygieneSummary;
        private ListView _lvHygiene;
        private TextBox _txtHygieneDetail;

        public OkoXlSidePaneHost()
        {
            _baseFont = SystemFonts.MessageBoxFont;
            _boldFont = new Font(_baseFont, FontStyle.Bold);
            _monoFont = new Font("Consolas", 8.5f);

            SuspendLayout();
            AutoScaleMode = AutoScaleMode.Font;
            Font = _baseFont;
            BackColor = SystemColors.Window;
            Size = new Size(420, 680);
            MinimumSize = new Size(300, 360);

            BuildLayout();
            ApplyUiTheme(UiPrompts.ActiveModernUi);
            ResumeLayout(performLayout: true);
        }

        internal OkoXlAnalysisBundle CurrentBundle => _bundle;

        internal void AttachCommands(ExcelAuditCommands commands)
        {
            _commands = commands;
        }

        internal void ApplyUiTheme(bool useModernUi, OfficeUiThemeMode? themeOverride = null)
        {
            if (IsDisposed) return;
            _useModernUi = useModernUi;
            _palette = ModernWinFormsTheme.Apply(this, OfficeHostAccent.Excel, useModernUi, themeOverride);

            if (_visualiseMenu != null)
            {
                if (useModernUi && _palette.IsDark)
                {
                    _visualiseMenu.BackColor = _palette.Surface;
                    _visualiseMenu.ForeColor = _palette.Ink;
                }
                else
                {
                    _visualiseMenu.BackColor = SystemColors.Menu;
                    _visualiseMenu.ForeColor = SystemColors.MenuText;
                }
            }

            if (_isStale)
            {
                ApplyStaleVisualState();
            }
            else
            {
                ResetRescanButtonStyle();
            }

            ApplyDynamicStatusAndListColors();
        }

        private bool IsDarkModern => _useModernUi && _palette != null && _palette.IsDark;

        private FluentWinFormsPalette ActivePalette => _palette ?? (_palette = FluentWinFormsPalette.Create(OfficeHostAccent.Excel));

        protected override void Dispose(bool disposing)
        {
            // Dispose child controls FIRST while fonts are still alive
            base.Dispose(disposing);
            if (disposing && !_disposed)
            {
                _disposed = true;
                _bundle = null;
                _lastTraceRoot = null;
                _commands = null;
                _visualiseMenu?.Dispose();
                _visualiseMenu = null;
                _toolTip?.Dispose();
                _boldFont?.Dispose();
                _monoFont?.Dispose();
                _baseFont?.Dispose();
            }
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.F5 && _commands != null)
            {
                _commands.RescanIntoHybridUi(_cmbScope.SelectedIndex == 1 ? AuditScanScope.ActiveSheet : AuditScanScope.WholeWorkbook);
                return true;
            }
            if (keyData == Keys.Escape && ActiveControl == _txtRiskSearch && !string.IsNullOrEmpty(_txtRiskSearch.Text))
            {
                _txtRiskSearch.Clear();
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        internal void SelectTab(OkoXlSideTabKind kind)
        {
            int idx = (int)kind;
            if (_tabs != null && idx >= 0 && idx < _tabs.TabCount)
            {
                _tabs.SelectedIndex = idx;
            }
        }

        internal void FilterRisksToCircularOnly()
        {
            SelectTab(OkoXlSideTabKind.Risks);
            if (_cmbRiskSeverity != null) _cmbRiskSeverity.SelectedIndex = 0;
            if (_cmbRiskSheet != null) _cmbRiskSheet.SelectedIndex = 0;
            if (_txtRiskSearch != null) _txtRiskSearch.Text = "Circular";
            RefreshFindingsList();
        }

        internal void ClearAnalysisData()
        {
            _bundle = null;
            _lastTraceRoot = null;
            _isStale = false;
            if (IsDisposed) return;
            try
            {
                _lblStatusBadge.Text = "No scan loaded — click Rescan (F5).";
                _lblStatusBadge.ForeColor = _useModernUi ? ActivePalette.Muted : Color.FromArgb(0x47, 0x55, 0x69);
                ResetRescanButtonStyle();
                _lblWarningsBadge.Visible = false;
                _lvSheetMatrix?.Items.Clear();
                _lvFindings?.Items.Clear();
                if (_lblRiskFilterCount != null) _lblRiskFilterCount.Text = string.Empty;
                if (_txtFindingDetail != null) _txtFindingDetail.Text = string.Empty;
                _tvTrace?.Nodes.Clear();
                if (_txtTraceFormula != null) _txtTraceFormula.Text = string.Empty;
                _lvHygiene?.Items.Clear();
                if (_txtHygieneDetail != null) _txtHygieneDetail.Text = string.Empty;
            }
            catch { }
        }

        internal void MarkDataStale()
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

        internal void LoadAnalysisBundle(OkoXlAnalysisBundle bundle)
        {
            _bundle = bundle;
            _isStale = false;
            if (bundle == null || IsDisposed) return;

            _cmbScope.SelectedIndex = bundle.Options?.Scope == AuditScanScope.ActiveSheet ? 1 : 0;
            ResetRescanButtonStyle();

            var rr = bundle.RiskReport;
            string scannedAt = DateTime.Now.ToString("HH:mm", CultureInfo.InvariantCulture);
            _lblStatusBadge.Text = $"HR: {rr.HighRiskCount} · Warn: {rr.WeaknessCount} · Obs: {rr.ObservationCount}  ({scannedAt})";
            FluentWinFormsPalette p = ActivePalette;
            _lblStatusBadge.ForeColor = rr.HighRiskCount > 0
                ? (_useModernUi ? p.DangerFg : Color.FromArgb(0x99, 0x1B, 0x1B))
                : (_useModernUi ? p.SuccessFg : Color.FromArgb(0x16, 0x65, 0x34));

            var warnings = bundle.Snapshot?.Warnings;
            if (warnings != null && warnings.Count > 0)
            {
                _lblWarningsBadge.Text = $"⚠ {warnings.Count} note(s)";
                _lblWarningsBadge.Visible = true;
                _toolTip.SetToolTip(_lblWarningsBadge, string.Join(Environment.NewLine, warnings));
            }
            else
            {
                _lblWarningsBadge.Visible = false;
            }

            PopulateRisksTab(bundle);
            PopulateHygieneTab(bundle);
        }

        internal void LoadTraceTree(TraceTreeNode root, TraceDirection direction)
        {
            SelectTab(OkoXlSideTabKind.Tracer);
            _lastTraceRoot = root;
            _updatingTraceControls = true;
            try
            {
                _radTracePrec.Checked = direction == TraceDirection.Precedents;
                _radTraceDep.Checked = direction == TraceDirection.Dependents;
            }
            finally
            {
                _updatingTraceControls = false;
            }

            _tvTrace.BeginUpdate();
            _tvTrace.Nodes.Clear();
            if (root != null)
            {
                _lblTraceRoot.Text = $"{(direction == TraceDirection.Precedents ? "Precedents" : "Dependents")} of {root.SheetName}!{root.Address}";
                TreeNode uiRoot = BuildUiTreeNode(root);
                if (uiRoot.Nodes.Count == 0)
                {
                    uiRoot.Nodes.Add(new TreeNode(direction == TraceDirection.Precedents
                        ? "(No upstream precedents — constant or self-contained)"
                        : "(No downstream dependents found in scanned sheets)")
                    {
                        ForeColor = _useModernUi ? ActivePalette.Muted : Color.FromArgb(0x64, 0x74, 0x8B)
                    });
                }
                _tvTrace.Nodes.Add(uiRoot);
                uiRoot.Expand();
                foreach (TreeNode child in uiRoot.Nodes) child.Expand();
                _tvTrace.SelectedNode = uiRoot;
                _txtTraceFormula.Text = string.IsNullOrEmpty(root.Formula)
                    ? $"{root.SheetName}!{root.Address} = {root.ValueDisplay}"
                    : $"{root.SheetName}!{root.Address}:  {root.Formula}  =>  {root.ValueDisplay}";
            }
            _tvTrace.EndUpdate();
        }

        private void JumpToBundleCell(string sheetName, string rangeAddress)
        {
            _commands?.JumpToCell(
                sheetName,
                rangeAddress,
                _bundle?.Snapshot?.FullPath,
                _bundle?.Snapshot?.WorkbookName);
        }

        private void BuildLayout()
        {
            // Compact 2-row header designed for 320–550px docked width (explicit Size before Right-anchored controls!)
            var header = new Panel
            {
                Size = new Size(420, 62),
                Dock = DockStyle.Top,
                BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9),
                Padding = new Padding(6, 5, 6, 4)
            };

            _cmbScope = new ComboBox { Left = 6, Top = 7, Width = 104, DropDownStyle = ComboBoxStyle.DropDownList };
            _cmbScope.Items.AddRange(new object[] { "Whole Book", "Active Sheet" });
            _cmbScope.SelectedIndex = 0;
            _toolTip.SetToolTip(_cmbScope, "Choose whether Rescan inspects the whole workbook or only the active worksheet.");

            _btnRescan = new Button { Text = "Rescan", Left = 114, Top = 6, Width = 66, Height = 25, Tag = ModernWinFormsTheme.PrimaryButtonTag };
            _btnRescan.Click += (s, e) => _commands?.RescanIntoHybridUi(_cmbScope.SelectedIndex == 1 ? AuditScanScope.ActiveSheet : AuditScanScope.WholeWorkbook);
            _toolTip.SetToolTip(_btnRescan, "Re-read active workbook and refresh audit tabs (Shortcut: F5).");

            var btnVisualise = new Button { Text = "Visualise ▼", Left = 184, Top = 6, Width = 90, Height = 25 };
            _visualiseMenu = new ContextMenuStrip();
            _visualiseMenu.Items.Add("Formula Map (Wide Window)", null, (s, e) => _commands?.Execute("FormulaMap"));
            _visualiseMenu.Items.Add("Dependency Graph (Wide Window)", null, (s, e) => _commands?.Execute("DependencyGraph"));
            _visualiseMenu.Items.Add("Compare Workbooks (Wide Window)", null, (s, e) => _commands?.Execute("CompareWorkbooks"));
            _visualiseMenu.Items.Add(new ToolStripSeparator());
            _visualiseMenu.Items.Add("Export Audit Report Workbook (.xlsx)", null, (s, e) => _commands?.ExportAuditReportWorkbook());
            _visualiseMenu.Items.Add("Export 1:1 Formula Map Workbook (.xlsx)", null, (s, e) => _commands?.ExportFormulaMapWorkbook());
            _visualiseMenu.Items.Add("Open Offline HTML Dependency Graph", null, (s, e) => _commands?.ExportAndOpenHtmlDependencyGraph());
            btnVisualise.Click += (s, e) => _visualiseMenu.Show(btnVisualise, new Point(0, btnVisualise.Height));
            _toolTip.SetToolTip(btnVisualise, "Open wide Formula Map, Dependency Graph, Compare Workbooks, or export reports.");

            var btnSettings = new Button { Text = "Settings", Left = 348, Top = 6, Width = 64, Height = 25, Anchor = AnchorStyles.Top | AnchorStyles.Right };
            btnSettings.Click += (s, e) => _commands?.ShowSettingsDialog();
            _toolTip.SetToolTip(btnSettings, "Configure allowed formula constants, thresholds, and compare tolerance.");

            _lblStatusBadge = new Label
            {
                Text = "Ready — click Rescan (F5) to inspect workbook.",
                Left = 6,
                Top = 37,
                Width = 310,
                Height = 20,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = _boldFont,
                ForeColor = Color.FromArgb(0x1E, 0x3A, 0x5F),
                AutoEllipsis = true
            };

            _lblWarningsBadge = new Label
            {
                Text = string.Empty,
                Left = 320,
                Top = 37,
                Width = 92,
                Height = 20,
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                TextAlign = ContentAlignment.TopRight,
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

            header.Controls.AddRange(new Control[] { _cmbScope, _btnRescan, btnVisualise, btnSettings, _lblStatusBadge, _lblWarningsBadge });

            _tabs = new TabControl { Dock = DockStyle.Fill };
            _tabs.TabPages.Add(BuildRisksTab());
            _tabs.TabPages.Add(BuildTracerTab());
            _tabs.TabPages.Add(BuildHygieneTab());

            Controls.Add(_tabs);
            Controls.Add(header);
        }

        // ---- SIDEBAR TAB 1: RISKS & COMPACT SHEET MATRIX ----
        private TabPage BuildRisksTab()
        {
            var tp = new TabPage("Risks") { Padding = new Padding(4) };
            var split = new SplitContainer();
            ((System.ComponentModel.ISupportInitialize)split).BeginInit();
            split.Size = new Size(404, 560);
            split.Orientation = Orientation.Horizontal;
            split.Panel1MinSize = 64;
            split.Panel2MinSize = 160;
            split.SplitterDistance = 112;
            split.Dock = DockStyle.Fill;
            ((System.ComponentModel.ISupportInitialize)split).EndInit();

            // Top: Compact per-sheet matrix (fits ~380px width cleanly!)
            _lvSheetMatrix = CreateCompactListView();
            _lvSheetMatrix.Columns.Add("Sheet (2x-click filter)", 152);
            _lvSheetMatrix.Columns.Add("Form", 52, HorizontalAlignment.Right);
            _lvSheetMatrix.Columns.Add("HR", 44, HorizontalAlignment.Right);
            _lvSheetMatrix.Columns.Add("Warn", 48, HorizontalAlignment.Right);
            _lvSheetMatrix.Columns.Add("Obs", 44, HorizontalAlignment.Right);
            _lvSheetMatrix.DoubleClick += (s, e) =>
            {
                if (_lvSheetMatrix.SelectedItems.Count == 1)
                {
                    string sh = Convert.ToString(_lvSheetMatrix.SelectedItems[0].Tag);
                    int idx = _cmbRiskSheet.FindStringExact(sh);
                    if (idx >= 0) _cmbRiskSheet.SelectedIndex = idx;
                }
            };
            split.Panel1.Controls.Add(_lvSheetMatrix);

            // Bottom: Compact 2-row filter + 3-col findings + detail + actions
            var filterPanel = new Panel { Size = new Size(404, 60), Dock = DockStyle.Top };
            _cmbRiskSeverity = new ComboBox { Left = 2, Top = 4, Width = 122, DropDownStyle = ComboBoxStyle.DropDownList };
            _cmbRiskSeverity.Items.AddRange(new object[] { "All Severities", "High Risk", "Weakness", "Observation" });
            _cmbRiskSeverity.SelectedIndex = 0;
            _cmbRiskSeverity.SelectedIndexChanged += (s, e) => RefreshFindingsList();

            _cmbRiskSheet = new ComboBox
            {
                Left = 128,
                Top = 4,
                Width = 272,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            _cmbRiskSheet.Items.Add("All Sheets");
            _cmbRiskSheet.SelectedIndex = 0;
            _cmbRiskSheet.SelectedIndexChanged += (s, e) => RefreshFindingsList();

            _txtRiskSearch = new TextBox
            {
                Left = 2,
                Top = 32,
                Width = 248,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            };
            _txtRiskSearch.TextChanged += (s, e) => RefreshFindingsList();
            _toolTip.SetToolTip(_txtRiskSearch, "Filter findings by rule, formula, range, or explanation (Esc clears).");

            var btnClear = new Button { Text = "Clear", Left = 254, Top = 31, Width = 50, Height = 23, Anchor = AnchorStyles.Top | AnchorStyles.Right };
            btnClear.Click += (s, e) =>
            {
                _cmbRiskSeverity.SelectedIndex = 0;
                _cmbRiskSheet.SelectedIndex = 0;
                _txtRiskSearch.Clear();
            };

            _lblRiskFilterCount = new Label
            {
                Left = 308,
                Top = 35,
                Width = 92,
                Height = 18,
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                TextAlign = ContentAlignment.MiddleRight,
                ForeColor = Color.FromArgb(0x47, 0x55, 0x69),
                AutoEllipsis = true
            };

            filterPanel.Controls.AddRange(new Control[] { _cmbRiskSeverity, _cmbRiskSheet, _txtRiskSearch, btnClear, _lblRiskFilterCount });

            _lvFindings = CreateCompactListView();
            _lvFindings.Columns.Add("Sev", 54);
            _lvFindings.Columns.Add("Location", 112);
            _lvFindings.Columns.Add("Finding", 220);
            _lvFindings.SelectedIndexChanged += (s, e) => ShowSelectedFindingDetail();
            _lvFindings.DoubleClick += (s, e) => JumpToSelectedFinding();
            _lvFindings.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter) { JumpToSelectedFinding(); e.Handled = true; }
                else if (e.Control && e.KeyCode == Keys.C) { CopySelectedFinding(); e.Handled = true; }
            };

            var detailContainer = new Panel { Dock = DockStyle.Bottom, Height = 132 };
            var actionBar = new Panel { Size = new Size(404, 28), Dock = DockStyle.Top, BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9) };
            var btnJump = new Button { Text = "Jump to Cell", Left = 2, Top = 2, Width = 96, Height = 24, Font = _boldFont, Tag = ModernWinFormsTheme.PrimaryButtonTag };
            btnJump.Click += (s, e) => JumpToSelectedFinding();
            var btnCopy = new Button { Text = "Copy", Left = 102, Top = 2, Width = 54, Height = 24 };
            btnCopy.Click += (s, e) => CopySelectedFinding();
            var lblHint = new Label
            {
                Text = "Enter or double-click jumps in Excel",
                Left = 162,
                Top = 6,
                Width = 238,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                TextAlign = ContentAlignment.MiddleRight,
                ForeColor = Color.FromArgb(0x64, 0x74, 0x8B),
                AutoEllipsis = true
            };
            actionBar.Controls.AddRange(new Control[] { btnJump, btnCopy, lblHint });

            _txtFindingDetail = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(0xF8, 0xFA, 0xFC),
                Font = _monoFont
            };
            detailContainer.Controls.Add(_txtFindingDetail);
            detailContainer.Controls.Add(actionBar);

            split.Panel2.Controls.Add(_lvFindings);
            split.Panel2.Controls.Add(filterPanel);
            split.Panel2.Controls.Add(detailContainer);

            tp.Controls.Add(split);
            return tp;
        }

        private void PopulateRisksTab(OkoXlAnalysisBundle bundle)
        {
            _lvSheetMatrix.BeginUpdate();
            _lvSheetMatrix.Items.Clear();
            foreach (var sq in bundle.RiskReport.SheetSummaries)
            {
                string sheetDisp = sq.Visibility == SheetVisibilityKind.Visible
                    ? sq.SheetName
                    : $"{sq.SheetName} ({(sq.Visibility == SheetVisibilityKind.VeryHidden ? "VH" : "H")})";
                var lvi = new ListViewItem(new[]
                {
                    sheetDisp,
                    sq.FormulaCells.ToString("N0"),
                    sq.HighRiskCount.ToString("N0"),
                    sq.WeaknessCount.ToString("N0"),
                    sq.ObservationCount.ToString("N0")
                })
                { Tag = sq.SheetName };
                if (sq.HighRiskCount > 0) lvi.ForeColor = _useModernUi ? ActivePalette.DangerFg : Color.FromArgb(0x99, 0x1B, 0x1B);
                else lvi.ForeColor = _useModernUi ? ActivePalette.Ink : SystemColors.WindowText;
                _lvSheetMatrix.Items.Add(lvi);
            }
            _lvSheetMatrix.EndUpdate();

            _cmbRiskSheet.BeginUpdate();
            _cmbRiskSheet.Items.Clear();
            _cmbRiskSheet.Items.Add("All Sheets");
            foreach (var sq in bundle.RiskReport.SheetSummaries) _cmbRiskSheet.Items.Add(sq.SheetName);
            _cmbRiskSheet.SelectedIndex = 0;
            _cmbRiskSheet.EndUpdate();

            RefreshFindingsList();
        }

        private void RefreshFindingsList()
        {
            _lvFindings.BeginUpdate();
            _lvFindings.Items.Clear();
            if (_bundle?.RiskReport == null) { _lvFindings.EndUpdate(); return; }

            int sevIdx = _cmbRiskSeverity.SelectedIndex;
            string sheetFilter = _cmbRiskSheet.SelectedIndex > 0 ? Convert.ToString(_cmbRiskSheet.SelectedItem) : null;
            string query = (_txtRiskSearch.Text ?? string.Empty).Trim();

            foreach (var f in _bundle.RiskReport.Findings)
            {
                if (sevIdx == 1 && f.Severity != AuditSeverity.HighRisk) continue;
                if (sevIdx == 2 && f.Severity != AuditSeverity.Weakness) continue;
                if (sevIdx == 3 && f.Severity != AuditSeverity.Observation) continue;
                if (!string.IsNullOrEmpty(sheetFilter) && !string.Equals(f.SheetName, sheetFilter, StringComparison.OrdinalIgnoreCase)) continue;
                if (!string.IsNullOrEmpty(query) &&
                    f.Title.IndexOf(query, StringComparison.OrdinalIgnoreCase) < 0 &&
                    f.Explanation.IndexOf(query, StringComparison.OrdinalIgnoreCase) < 0 &&
                    f.SampleFormula.IndexOf(query, StringComparison.OrdinalIgnoreCase) < 0 &&
                    f.RangeAddress.IndexOf(query, StringComparison.OrdinalIgnoreCase) < 0)
                {
                    continue;
                }

                string sevShort = f.Severity == AuditSeverity.HighRisk ? "HIGH"
                                : f.Severity == AuditSeverity.Weakness ? "WARN"
                                : "INFO";
                string loc = string.IsNullOrEmpty(f.SheetName) ? f.RangeAddress : $"{f.SheetName}!{f.RangeAddress}";
                string findingLabel = f.CellCount > 1 ? $"{f.Title} ({f.CellCount:N0})" : f.Title;

                var lvi = new ListViewItem(new[] { sevShort, loc, findingLabel }) { Tag = f };
                ApplyFindingRowColors(lvi, f.Severity);
                _lvFindings.Items.Add(lvi);
            }
            _lvFindings.EndUpdate();

            int totalAll = _bundle.RiskReport.Findings.Count;
            int shown = _lvFindings.Items.Count;
            _lblRiskFilterCount.Text = shown == totalAll ? $"{shown:N0} total" : $"{shown:N0} / {totalAll:N0}";

            if (shown > 0)
            {
                _lvFindings.Items[0].Selected = true;
                ShowSelectedFindingDetail();
            }
            else
            {
                _txtFindingDetail.Text = totalAll == 0
                    ? "No risks detected — this scope passed all active OKO XL checks."
                    : "No findings match the current filter. Click 'Clear' to reset.";
            }
        }

        private void ShowSelectedFindingDetail()
        {
            if (_lvFindings.SelectedItems.Count != 1) { _txtFindingDetail.Text = string.Empty; return; }
            var f = _lvFindings.SelectedItems[0].Tag as BundledAuditFinding;
            if (f == null) return;
            string sampleLine = string.IsNullOrWhiteSpace(f.SampleFormula) ? string.Empty : $"{Environment.NewLine}Formula: {f.SampleFormula}";
            string cycleLine = string.IsNullOrWhiteSpace(f.CyclePath) ? string.Empty : $"{Environment.NewLine}Cycle: {f.CyclePath}";
            _txtFindingDetail.Text =
                $"[{f.Severity}] {f.SheetName}!{f.RangeAddress} ({f.CellCount} cell(s)) — {f.Title}" +
                sampleLine +
                $"{Environment.NewLine}Why: {f.Explanation}" +
                $"{Environment.NewLine}Fix: {f.Remediation}" +
                cycleLine;
        }

        private void JumpToSelectedFinding()
        {
            if (_lvFindings.SelectedItems.Count != 1) return;
            var f = _lvFindings.SelectedItems[0].Tag as BundledAuditFinding;
            if (f == null || f.StartRow <= 0) return;
            JumpToBundleCell(f.SheetName, f.RangeAddress);
        }

        private void CopySelectedFinding()
        {
            if (!string.IsNullOrWhiteSpace(_txtFindingDetail?.Text))
            {
                ClipboardHelper.TrySetUnicodeText(_txtFindingDetail.Text, out _);
            }
        }

        // ---- SIDEBAR TAB 2: MULTI-LEVEL TRACER ----
        private TabPage BuildTracerTab()
        {
            var tp = new TabPage("Tracer") { Padding = new Padding(4) };

            var bar = new Panel { Size = new Size(404, 62), Dock = DockStyle.Top };
            _radTracePrec = new RadioButton { Text = "Precedents", Left = 4, Top = 6, Width = 92, Checked = true };
            _radTraceDep = new RadioButton { Text = "Dependents", Left = 100, Top = 6, Width = 96 };
            _radTracePrec.CheckedChanged += (s, e) => { if (!_updatingTraceControls && _radTracePrec.Checked) RetraceLastRootIfLoaded(); };
            _radTraceDep.CheckedChanged += (s, e) => { if (!_updatingTraceControls && _radTraceDep.Checked) RetraceLastRootIfLoaded(); };

            var lblDepth = new Label { Text = "Depth:", Left = 286, Top = 8, Width = 44, Anchor = AnchorStyles.Top | AnchorStyles.Right };
            _numTraceDepth = new NumericUpDown { Left = 334, Top = 5, Width = 52, Minimum = 1, Maximum = 10, Value = 5, Anchor = AnchorStyles.Top | AnchorStyles.Right };
            _numTraceDepth.ValueChanged += (s, e) => { if (!_updatingTraceControls) RetraceLastRootIfLoaded(); };

            var btnTraceNow = new Button { Text = "Trace Active Cell", Left = 4, Top = 33, Width = 128, Height = 25, Font = _boldFont, Tag = ModernWinFormsTheme.PrimaryButtonTag };
            btnTraceNow.Click += (s, e) => _commands?.TraceActiveCellIntoSidePane(
                _radTracePrec.Checked ? TraceDirection.Precedents : TraceDirection.Dependents,
                (int)_numTraceDepth.Value);

            var btnExpand = new Button { Text = "Expand", Left = 138, Top = 33, Width = 64, Height = 25 };
            btnExpand.Click += (s, e) => _tvTrace.ExpandAll();

            var btnCollapse = new Button { Text = "Collapse", Left = 206, Top = 33, Width = 68, Height = 25 };
            btnCollapse.Click += (s, e) =>
            {
                _tvTrace.CollapseAll();
                if (_tvTrace.Nodes.Count > 0) _tvTrace.Nodes[0].Expand();
            };

            bar.Controls.AddRange(new Control[] { _radTracePrec, _radTraceDep, lblDepth, _numTraceDepth, btnTraceNow, btnExpand, btnCollapse });

            _lblTraceRoot = new Label
            {
                Dock = DockStyle.Top,
                Height = 24,
                BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9),
                Font = _boldFont,
                TextAlign = ContentAlignment.MiddleLeft,
                UseMnemonic = false,
                Padding = new Padding(4, 0, 4, 0),
                AutoEllipsis = true,
                Text = "Select any cell in Excel and click 'Trace Active Cell'."
            };

            _tvTrace = new TreeView { Dock = DockStyle.Fill, HideSelection = false, Font = _monoFont };
            _tvTrace.AfterSelect += (s, e) =>
            {
                if (e.Node?.Tag is TraceTreeNode tn)
                {
                    _txtTraceFormula.Text = string.IsNullOrEmpty(tn.Formula)
                        ? $"{tn.SheetName}!{tn.Address} = {tn.ValueDisplay}"
                        : $"{tn.SheetName}!{tn.Address}:  {tn.Formula}  =>  {tn.ValueDisplay}";
                }
            };
            _tvTrace.NodeMouseDoubleClick += (s, e) => JumpToTraceNode(e.Node?.Tag as TraceTreeNode);
            _tvTrace.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter) { JumpToTraceNode(_tvTrace.SelectedNode?.Tag as TraceTreeNode); e.Handled = true; }
                else if (e.Control && e.KeyCode == Keys.C && !string.IsNullOrEmpty(_txtTraceFormula.Text))
                {
                    ClipboardHelper.TrySetUnicodeText(_txtTraceFormula.Text, out _);
                    e.Handled = true;
                }
            };

            _txtTraceFormula = new TextBox
            {
                Dock = DockStyle.Bottom,
                Height = 62,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(0xF8, 0xFA, 0xFC),
                Font = _monoFont
            };

            tp.Controls.Add(_tvTrace);
            tp.Controls.Add(_lblTraceRoot);
            tp.Controls.Add(bar);
            tp.Controls.Add(_txtTraceFormula);
            return tp;
        }

        private void RetraceLastRootIfLoaded()
        {
            if (_lastTraceRoot == null || string.IsNullOrEmpty(_lastTraceRoot.SheetName) ||
                !ExcelFormulaReferenceParser.TryParseCellAddress(_lastTraceRoot.Address, out int row, out int col, out _, out _))
            {
                return;
            }
            _commands?.RetraceCellIntoSidePane(
                _lastTraceRoot.SheetName,
                row,
                col,
                _radTracePrec.Checked ? TraceDirection.Precedents : TraceDirection.Dependents,
                (int)_numTraceDepth.Value);
        }

        private void JumpToTraceNode(TraceTreeNode tn)
        {
            if (tn != null && !tn.IsExternal && !tn.IsDefinedName && !string.IsNullOrEmpty(tn.SheetName))
            {
                JumpToBundleCell(tn.SheetName, tn.Address);
            }
        }

        private TreeNode BuildUiTreeNode(TraceTreeNode tn)
        {
            var ui = new TreeNode(tn.DisplayLabel) { Tag = tn };
            ApplyTraceNodeColor(ui, tn);
            foreach (var child in tn.Children) ui.Nodes.Add(BuildUiTreeNode(child));
            return ui;
        }

        private void ApplyTraceNodeColor(TreeNode ui, TraceTreeNode tn)
        {
            if (ui == null) return;
            FluentWinFormsPalette p = ActivePalette;
            if (tn == null)
            {
                ui.ForeColor = _useModernUi ? p.Muted : Color.FromArgb(0x64, 0x74, 0x8B);
                return;
            }
            if (tn.IsCircular) ui.ForeColor = _useModernUi ? p.DangerFg : Color.FromArgb(0xB9, 0x1C, 0x1C);
            else if (tn.IsExternal) ui.ForeColor = _useModernUi ? p.WarnFg : Color.FromArgb(0xB4, 0x53, 0x09);
            else if (tn.IsDefinedName) ui.ForeColor = _useModernUi ? p.VioletFg : Color.FromArgb(0x6D, 0x28, 0xD9);
            else ui.ForeColor = _useModernUi ? p.Ink : SystemColors.WindowText;
        }

        private void ApplyFindingRowColors(ListViewItem lvi, AuditSeverity severity)
        {
            FluentWinFormsPalette p = ActivePalette;
            lvi.ForeColor = _useModernUi ? p.Ink : SystemColors.WindowText;
            if (severity == AuditSeverity.HighRisk) lvi.BackColor = _useModernUi ? p.DangerBg : Color.FromArgb(0xFE, 0xF2, 0xF2);
            else if (severity == AuditSeverity.Weakness) lvi.BackColor = _useModernUi ? p.WarnBg : Color.FromArgb(0xFF, 0xFB, 0xEB);
            else lvi.BackColor = _useModernUi ? p.Surface : SystemColors.Window;
        }

        private void ApplyHygieneRowColors(ListViewItem lvi, HygieneItemStatus status)
        {
            FluentWinFormsPalette p = ActivePalette;
            lvi.ForeColor = _useModernUi ? p.Ink : SystemColors.WindowText;
            if (status == HygieneItemStatus.ActionNeeded) lvi.BackColor = _useModernUi ? p.DangerBg : Color.FromArgb(0xFE, 0xF2, 0xF2);
            else if (status == HygieneItemStatus.Review) lvi.BackColor = _useModernUi ? p.WarnBg : Color.FromArgb(0xFF, 0xFB, 0xEB);
            else lvi.BackColor = _useModernUi ? p.SuccessBg : Color.FromArgb(0xF0, 0xFD, 0xF4);
        }

        private void ApplyDynamicStatusAndListColors()
        {
            FluentWinFormsPalette p = ActivePalette;

            if (_bundle?.RiskReport != null && !_isStale)
            {
                _lblStatusBadge.ForeColor = _bundle.RiskReport.HighRiskCount > 0
                    ? (_useModernUi ? p.DangerFg : Color.FromArgb(0x99, 0x1B, 0x1B))
                    : (_useModernUi ? p.SuccessFg : Color.FromArgb(0x16, 0x65, 0x34));
            }
            if (_bundle?.HygieneReport != null && _lblHygieneSummary != null)
            {
                _lblHygieneSummary.ForeColor = _bundle.HygieneReport.ActionNeededCount > 0
                    ? (_useModernUi ? p.DangerFg : Color.FromArgb(0x99, 0x1B, 0x1B))
                    : (_useModernUi ? p.SuccessFg : Color.FromArgb(0x16, 0x65, 0x34));
            }

            if (_lvSheetMatrix != null)
            {
                foreach (ListViewItem lvi in _lvSheetMatrix.Items)
                {
                    int hr = 0;
                    if (lvi.SubItems.Count > 2) int.TryParse(lvi.SubItems[2].Text.Replace(",", ""), out hr);
                    lvi.BackColor = _useModernUi ? p.Surface : SystemColors.Window;
                    lvi.ForeColor = hr > 0
                        ? (_useModernUi ? p.DangerFg : Color.FromArgb(0x99, 0x1B, 0x1B))
                        : (_useModernUi ? p.Ink : SystemColors.WindowText);
                }
            }

            if (_lvFindings != null)
            {
                foreach (ListViewItem lvi in _lvFindings.Items)
                {
                    if (lvi.Tag is BundledAuditFinding f) ApplyFindingRowColors(lvi, f.Severity);
                }
            }

            if (_lvHygiene != null)
            {
                foreach (ListViewItem lvi in _lvHygiene.Items)
                {
                    if (lvi.Tag is HygieneFinding h) ApplyHygieneRowColors(lvi, h.Status);
                }
            }

            if (_tvTrace != null)
            {
                ApplyTraceTreeColorsRecursive(_tvTrace.Nodes);
            }
        }

        private void ApplyTraceTreeColorsRecursive(TreeNodeCollection nodes)
        {
            foreach (TreeNode node in nodes)
            {
                ApplyTraceNodeColor(node, node.Tag as TraceTreeNode);
                if (node.Nodes.Count > 0) ApplyTraceTreeColorsRecursive(node.Nodes);
            }
        }

        // ---- SIDEBAR TAB 3: PRE-SHARE HYGIENE ----
        private TabPage BuildHygieneTab()
        {
            var tp = new TabPage("Hygiene") { Padding = new Padding(4) };

            var bar = new Panel { Size = new Size(404, 32), Dock = DockStyle.Top, BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9) };
            _lblHygieneSummary = new Label
            {
                Left = 4,
                Top = 6,
                Width = 310,
                Height = 20,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = _boldFont,
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true,
                Text = "Pre-share hygiene checklist"
            };
            var btnJump = new Button { Text = "Jump", Left = 322, Top = 3, Width = 76, Height = 24, Anchor = AnchorStyles.Top | AnchorStyles.Right };
            btnJump.Click += (s, e) => JumpToSelectedHygieneItem();
            bar.Controls.AddRange(new Control[] { _lblHygieneSummary, btnJump });

            _lvHygiene = CreateCompactListView();
            _lvHygiene.Columns.Add("Status", 64);
            _lvHygiene.Columns.Add("Category", 112);
            _lvHygiene.Columns.Add("Summary", 210);
            _lvHygiene.SelectedIndexChanged += (s, e) =>
            {
                if (_lvHygiene.SelectedItems.Count == 1 && _lvHygiene.SelectedItems[0].Tag is HygieneFinding h)
                {
                    _txtHygieneDetail.Text = $"{h.Category} — {h.Summary}{Environment.NewLine}{h.Detail}";
                }
            };
            _lvHygiene.DoubleClick += (s, e) => JumpToSelectedHygieneItem();
            _lvHygiene.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter) { JumpToSelectedHygieneItem(); e.Handled = true; }
                else if (e.Control && e.KeyCode == Keys.C && !string.IsNullOrEmpty(_txtHygieneDetail.Text))
                {
                    ClipboardHelper.TrySetUnicodeText(_txtHygieneDetail.Text, out _);
                    e.Handled = true;
                }
            };

            _txtHygieneDetail = new TextBox
            {
                Dock = DockStyle.Bottom,
                Height = 80,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(0xF8, 0xFA, 0xFC),
                Font = _monoFont
            };

            tp.Controls.Add(_lvHygiene);
            tp.Controls.Add(bar);
            tp.Controls.Add(_txtHygieneDetail);
            return tp;
        }

        private void PopulateHygieneTab(OkoXlAnalysisBundle bundle)
        {
            var h = bundle.HygieneReport;
            _lblHygieneSummary.Text = $"Action: {h.ActionNeededCount} · Review: {h.ReviewCount} · Clean: {h.CleanCount}";
            _lblHygieneSummary.ForeColor = h.ActionNeededCount > 0
                ? (_useModernUi ? ActivePalette.DangerFg : Color.FromArgb(0x99, 0x1B, 0x1B))
                : (_useModernUi ? ActivePalette.SuccessFg : Color.FromArgb(0x16, 0x65, 0x34));

            _lvHygiene.BeginUpdate();
            _lvHygiene.Items.Clear();
            foreach (var item in h.Items)
            {
                string st = item.Status == HygieneItemStatus.ActionNeeded ? "ACTION"
                          : item.Status == HygieneItemStatus.Review ? "REVIEW"
                          : "CLEAN";
                var lvi = new ListViewItem(new[] { st, item.Category, item.Summary }) { Tag = item };
                ApplyHygieneRowColors(lvi, item.Status);
                _lvHygiene.Items.Add(lvi);
            }
            _lvHygiene.EndUpdate();
            if (_lvHygiene.Items.Count > 0)
            {
                _lvHygiene.Items[0].Selected = true;
            }
        }

        private void JumpToSelectedHygieneItem()
        {
            if (_lvHygiene.SelectedItems.Count == 1 && _lvHygiene.SelectedItems[0].Tag is HygieneFinding h && !string.IsNullOrEmpty(h.SheetName))
            {
                JumpToBundleCell(h.SheetName, string.IsNullOrEmpty(h.RangeAddress) ? "A1" : h.RangeAddress);
            }
        }

        private static ListView CreateCompactListView()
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
}
