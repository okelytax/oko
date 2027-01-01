using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core.Excel.Audit;

namespace OKO.Excel.Audit
{
    internal enum OkoXlSideTabKind
    {
        Risks = 0,
        Tracer = 1,
        Hygiene = 2
    }

    [ComVisible(true)]
    [Guid("E220D4B2-8C3E-4D9F-8B22-000100000111")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IOkoXlSidePaneHost
    {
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
    [ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IOkoXlSidePaneHost))]
    public sealed class OkoXlSidePaneHost : UserControl, IOkoXlSidePaneHost
    {
        private ExcelAuditCommands _commands;
        private readonly Font _baseFont;
        private readonly Font _boldFont;
        private readonly Font _monoFont;
        private readonly ToolTip _toolTip = new ToolTip();
        private readonly Timer _riskSearchTimer;

        private ContextMenuStrip _visualiseMenu;
        private OkoXlAnalysisBundle _bundle;
        private TraceTreeNode _lastTraceRoot;
        private bool _updatingTraceControls;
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
        private readonly List<BundledAuditFinding> _filteredFindings = new List<BundledAuditFinding>();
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
            _riskSearchTimer = new Timer { Interval = 150 };
            _riskSearchTimer.Tick += (s, e) =>
            {
                _riskSearchTimer.Stop();
                if (!IsDisposed) RefreshFindingsList();
            };

            SuspendLayout();
            Font = _baseFont;
            BackColor = SystemColors.Window;
            Size = new Size(420, 680);
            MinimumSize = new Size(300, 360);

            BuildLayout();
            AutoScaleDimensions = new SizeF(7f, 15f);
            AutoScaleMode = AutoScaleMode.Font;
            ResumeLayout(performLayout: true);
        }

        internal OkoXlAnalysisBundle CurrentBundle => _bundle;

        internal void AttachCommands(ExcelAuditCommands commands)
        {
            _commands = commands;
        }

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
                _riskSearchTimer?.Stop();
                _riskSearchTimer?.Dispose();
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
            _riskSearchTimer.Stop();
            if (_cmbRiskSeverity != null) _cmbRiskSeverity.SelectedIndex = 0;
            if (_cmbRiskSheet != null) _cmbRiskSheet.SelectedIndex = 0;
            if (_txtRiskSearch != null) _txtRiskSearch.Text = "Circular";
            _riskSearchTimer.Stop();
            RefreshFindingsList();
        }

        internal void ClearAnalysisData()
        {
            _bundle = null;
            _lastTraceRoot = null;
            _riskSearchTimer?.Stop();
            if (IsDisposed) return;
            try
            {
                _lblStatusBadge.Text = "No scan loaded — click Rescan (F5).";
                _lblStatusBadge.ForeColor = Color.FromArgb(0x47, 0x55, 0x69);
                ResetRescanButtonStyle();
                _lblWarningsBadge.Visible = false;
                _lvSheetMatrix?.Items.Clear();
                if (_cmbRiskSheet != null)
                {
                    _cmbRiskSheet.BeginUpdate();
                    _cmbRiskSheet.Items.Clear();
                    _cmbRiskSheet.Items.Add("All Sheets");
                    _cmbRiskSheet.SelectedIndex = 0;
                    _cmbRiskSheet.EndUpdate();
                }
                _filteredFindings.Clear();
                if (_lvFindings != null)
                {
                    _lvFindings.SelectedIndices.Clear();
                    _lvFindings.VirtualListSize = 0;
                    _lvFindings.Invalidate();
                }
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

        internal void LoadAnalysisBundle(OkoXlAnalysisBundle bundle)
        {
            _bundle = bundle;
            if (bundle == null || IsDisposed) return;

            _cmbScope.SelectedIndex = bundle.Options?.Scope == AuditScanScope.ActiveSheet ? 1 : 0;
            ResetRescanButtonStyle();

            var rr = bundle.RiskReport;
            string scannedAt = DateTime.Now.ToString("HH:mm", CultureInfo.InvariantCulture);
            _lblStatusBadge.Text = $"HR: {rr.HighRiskCount} · Warn: {rr.WeaknessCount} · Obs: {rr.ObservationCount}  ({scannedAt})";
            _lblStatusBadge.ForeColor = rr.HighRiskCount > 0 ? Color.FromArgb(0x99, 0x1B, 0x1B) : Color.FromArgb(0x16, 0x65, 0x34);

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
                        ForeColor = Color.FromArgb(0x64, 0x74, 0x8B)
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
            // Responsive 2-row header using direct Dock=Top stacking so wrapped FlowLayoutPanel expands height cleanly at narrow widths & high DPI.
            var header = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9),
                Padding = new Padding(6, 5, 6, 5)
            };

            var toolRow = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = Padding.Empty,
                Padding = Padding.Empty
            };

            _cmbScope = new ComboBox
            {
                Width = 112,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Margin = new Padding(0, 2, 4, 2)
            };
            _cmbScope.Items.AddRange(new object[] { "Whole Book", "Active Sheet" });
            _cmbScope.SelectedIndex = 0;
            _toolTip.SetToolTip(_cmbScope, "Choose whether Rescan inspects the whole workbook or only the active worksheet.");

            _btnRescan = new Button
            {
                Text = "Rescan",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(5, 1, 5, 1),
                Margin = new Padding(0, 1, 4, 2)
            };
            _btnRescan.Click += (s, e) => _commands?.RescanIntoHybridUi(_cmbScope.SelectedIndex == 1 ? AuditScanScope.ActiveSheet : AuditScanScope.WholeWorkbook);
            _toolTip.SetToolTip(_btnRescan, "Re-read active workbook and refresh audit tabs (Shortcut: F5).");

            var btnVisualise = new Button
            {
                Text = "Visualise ▼",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(5, 1, 5, 1),
                Margin = new Padding(0, 1, 4, 2)
            };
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

            var btnSettings = new Button
            {
                Text = "Settings",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(5, 1, 5, 1),
                Margin = new Padding(0, 1, 0, 2)
            };
            btnSettings.Click += (s, e) => _commands?.ShowSettingsDialog();
            _toolTip.SetToolTip(btnSettings, "Configure allowed formula constants, thresholds, and compare tolerance.");

            toolRow.Controls.AddRange(new Control[] { _cmbScope, _btnRescan, btnVisualise, btnSettings });

            var statusRow = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Margin = Padding.Empty,
                Padding = new Padding(0, 3, 0, 0)
            };
            statusRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            statusRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            statusRow.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _lblStatusBadge = new Label
            {
                Text = "Ready — click Rescan (F5) to inspect workbook.",
                Dock = DockStyle.Fill,
                AutoSize = true,
                Font = _boldFont,
                ForeColor = Color.FromArgb(0x1E, 0x3A, 0x5F),
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true,
                Margin = new Padding(0, 1, 4, 1)
            };

            _lblWarningsBadge = new Label
            {
                Text = string.Empty,
                Dock = DockStyle.Fill,
                AutoSize = true,
                TextAlign = ContentAlignment.MiddleRight,
                ForeColor = Color.FromArgb(0xB4, 0x53, 0x09),
                Font = _boldFont,
                Visible = false,
                Cursor = Cursors.Help,
                AutoEllipsis = true,
                Margin = new Padding(4, 1, 0, 1)
            };
            _lblWarningsBadge.Click += (s, e) =>
            {
                if (_bundle?.Snapshot?.Warnings != null && _bundle.Snapshot.Warnings.Count > 0)
                {
                    UiPrompts.ShowInfo("OKO XL - Scan Notes", string.Join("\n\n", _bundle.Snapshot.Warnings));
                }
            };

            statusRow.Controls.Add(_lblStatusBadge, 0, 0);
            statusRow.Controls.Add(_lblWarningsBadge, 1, 0);

            header.SizeChanged += (s, e) =>
            {
                int availW = Math.Max(120, header.ClientSize.Width - header.Padding.Horizontal);
                if (toolRow.MaximumSize.Width != availW)
                {
                    toolRow.MaximumSize = new Size(availW, 0);
                }
            };
            // WinForms Dock=Top z-order: add bottom-most row first, top-most row last
            header.Controls.Add(statusRow);
            header.Controls.Add(toolRow);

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
            split.Panel2MinSize = 180;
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

            // Bottom: DPI-safe 2-row filter TableLayoutPanel (zero vertical or horizontal overlap!)
            var filterPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 2,
                Padding = new Padding(0, 3, 0, 4)
            };
            filterPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            filterPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            filterPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var filterRow1 = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, 4),
                Padding = Padding.Empty
            };
            filterRow1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 44f));
            filterRow1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 56f));
            filterRow1.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _cmbRiskSeverity = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, 0, 4, 0) };
            _cmbRiskSeverity.Items.AddRange(new object[] { "All Severities", "High Risk", "Weakness", "Observation" });
            _cmbRiskSeverity.SelectedIndex = 0;
            _cmbRiskSeverity.SelectedIndexChanged += (s, e) => RefreshFindingsList();

            _cmbRiskSheet = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, Margin = Padding.Empty };
            _cmbRiskSheet.Items.Add("All Sheets");
            _cmbRiskSheet.SelectedIndex = 0;
            _cmbRiskSheet.SelectedIndexChanged += (s, e) => RefreshFindingsList();

            filterRow1.Controls.Add(_cmbRiskSeverity, 0, 0);
            filterRow1.Controls.Add(_cmbRiskSheet, 1, 0);

            var filterRow2 = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 3,
                RowCount = 1,
                Margin = Padding.Empty,
                Padding = Padding.Empty
            };
            filterRow2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            filterRow2.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            filterRow2.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            filterRow2.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _txtRiskSearch = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, 2, 4, 1) };
            _txtRiskSearch.TextChanged += (s, e) =>
            {
                if (IsHandleCreated && !UiPrompts.IsHeadlessAutomation)
                {
                    _riskSearchTimer.Stop();
                    _riskSearchTimer.Start();
                }
                else
                {
                    RefreshFindingsList();
                }
            };
            _toolTip.SetToolTip(_txtRiskSearch, "Filter findings by rule, formula, range, or explanation (Esc clears).");

            var btnClear = new Button
            {
                Text = "Clear",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(5, 0, 5, 0),
                Margin = new Padding(0, 1, 4, 1)
            };
            btnClear.Click += (s, e) =>
            {
                _riskSearchTimer.Stop();
                _cmbRiskSeverity.SelectedIndex = 0;
                _cmbRiskSheet.SelectedIndex = 0;
                _txtRiskSearch.Clear();
                _riskSearchTimer.Stop();
                RefreshFindingsList();
            };

            _lblRiskFilterCount = new Label
            {
                AutoSize = true,
                Anchor = AnchorStyles.Right,
                TextAlign = ContentAlignment.MiddleRight,
                ForeColor = Color.FromArgb(0x47, 0x55, 0x69),
                Margin = new Padding(2, 0, 0, 0)
            };

            filterRow2.Controls.Add(_txtRiskSearch, 0, 0);
            filterRow2.Controls.Add(btnClear, 1, 0);
            filterRow2.Controls.Add(_lblRiskFilterCount, 2, 0);

            filterPanel.Controls.Add(filterRow1, 0, 0);
            filterPanel.Controls.Add(filterRow2, 0, 1);

            _lvFindings = CreateCompactListView();
            _lvFindings.VirtualMode = true;
            _lvFindings.Columns.Add("Sev", 54);
            _lvFindings.Columns.Add("Location", 112);
            _lvFindings.Columns.Add("Finding", 220);
            _lvFindings.RetrieveVirtualItem += (s, e) =>
            {
                if (e.ItemIndex >= 0 && e.ItemIndex < _filteredFindings.Count)
                {
                    var f = _filteredFindings[e.ItemIndex];
                    string sevShort = f.Severity == AuditSeverity.HighRisk ? "HIGH"
                                    : f.Severity == AuditSeverity.Weakness ? "WARN"
                                    : "INFO";
                    string loc = string.IsNullOrEmpty(f.SheetName) ? f.RangeAddress : $"{f.SheetName}!{f.RangeAddress}";
                    string findingLabel = f.CellCount > 1 ? $"{f.Title} ({f.CellCount:N0})" : f.Title;
                    var lvi = new ListViewItem(new[] { sevShort, loc, findingLabel }) { Tag = f };
                    if (f.Severity == AuditSeverity.HighRisk) lvi.BackColor = Color.FromArgb(0xFE, 0xF2, 0xF2);
                    else if (f.Severity == AuditSeverity.Weakness) lvi.BackColor = Color.FromArgb(0xFF, 0xFB, 0xEB);
                    e.Item = lvi;
                }
                else
                {
                    e.Item = new ListViewItem(new[] { string.Empty, string.Empty, string.Empty });
                }
            };
            _lvFindings.SelectedIndexChanged += (s, e) => ShowSelectedFindingDetail();
            _lvFindings.DoubleClick += (s, e) => JumpToSelectedFinding();
            _lvFindings.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter) { JumpToSelectedFinding(); e.Handled = true; }
                else if (e.Control && e.KeyCode == Keys.C) { CopySelectedFinding(); e.Handled = true; }
            };

            var detailContainer = new Panel { Dock = DockStyle.Bottom, Height = 142 };
            var actionBar = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 3,
                RowCount = 1,
                BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9),
                Padding = new Padding(2, 3, 4, 3)
            };
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            actionBar.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var btnJump = new Button
            {
                Text = "Jump to Cell",
                Font = _boldFont,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(5, 1, 5, 1),
                Margin = new Padding(0, 0, 4, 0)
            };
            btnJump.Click += (s, e) => JumpToSelectedFinding();
            var btnCopy = new Button
            {
                Text = "Copy",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(5, 1, 5, 1),
                Margin = new Padding(0, 0, 6, 0)
            };
            btnCopy.Click += (s, e) => CopySelectedFinding();
            var lblHint = new Label
            {
                Text = "Enter / 2x-click jumps",
                Dock = DockStyle.Fill,
                AutoSize = true,
                TextAlign = ContentAlignment.MiddleRight,
                ForeColor = Color.FromArgb(0x64, 0x74, 0x8B),
                AutoEllipsis = true,
                Margin = Padding.Empty
            };
            actionBar.Controls.Add(btnJump, 0, 0);
            actionBar.Controls.Add(btnCopy, 1, 0);
            actionBar.Controls.Add(lblHint, 2, 0);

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
                if (sq.HighRiskCount > 0) lvi.ForeColor = Color.FromArgb(0x99, 0x1B, 0x1B);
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
            _lvFindings.SelectedIndices.Clear();
            _filteredFindings.Clear();
            if (_bundle?.RiskReport == null)
            {
                _lvFindings.VirtualListSize = 0;
                _lvFindings.EndUpdate();
                return;
            }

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
                _filteredFindings.Add(f);
            }
            _lvFindings.VirtualListSize = _filteredFindings.Count;
            _lvFindings.EndUpdate();
            _lvFindings.Invalidate();

            int totalAll = _bundle.RiskReport.Findings.Count;
            int shown = _filteredFindings.Count;
            _lblRiskFilterCount.Text = shown == totalAll ? $"{shown:N0} total" : $"{shown:N0} / {totalAll:N0}";

            if (shown > 0)
            {
                _lvFindings.SelectedIndices.Add(0);
                ShowSelectedFindingDetail();
            }
            else
            {
                _txtFindingDetail.Text = totalAll == 0
                    ? "No risks detected — this scope passed all active OKO XL checks."
                    : "No findings match the current filter. Click 'Clear' to reset.";
            }
        }

        private BundledAuditFinding GetSelectedFinding()
        {
            if (_lvFindings == null || _lvFindings.SelectedIndices.Count != 1) return null;
            int idx = _lvFindings.SelectedIndices[0];
            return idx >= 0 && idx < _filteredFindings.Count ? _filteredFindings[idx] : null;
        }

        private void ShowSelectedFindingDetail()
        {
            var f = GetSelectedFinding();
            if (f == null) { _txtFindingDetail.Text = string.Empty; return; }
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
            var f = GetSelectedFinding();
            if (f == null || f.StartRow <= 0) return;
            JumpToBundleCell(f.SheetName, f.RangeAddress);
        }

        private void CopySelectedFinding()
        {
            if (!string.IsNullOrWhiteSpace(_txtFindingDetail?.Text))
            {
                ClipboardHelper.TrySetUnicodeText(SanitizeClipboardText(_txtFindingDetail.Text), out _);
            }
        }

        /// <summary>
        /// Sanitizes untrusted workbook-derived text before placing it on the clipboard so embedded
        /// tabs or leading formula triggers cannot split columns or execute formulas if pasted back into Excel.
        /// </summary>
        internal static string SanitizeClipboardText(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            string normalized = text.Replace("\r\n", "\n").Replace('\r', '\n');
            string[] lines = normalized.Split('\n');
            var sb = new StringBuilder(text.Length + 8);
            for (int i = 0; i < lines.Length; i++)
            {
                if (i > 0) sb.Append(Environment.NewLine);
                string line = lines[i];
                var cleanLine = new StringBuilder(line.Length);
                for (int j = 0; j < line.Length; j++)
                {
                    char c = line[j];
                    if (c == '\t') cleanLine.Append("  ");
                    else if (c >= 0x20) cleanLine.Append(c);
                }
                string s = cleanLine.ToString();
                int firstNonWs = 0;
                while (firstNonWs < s.Length && char.IsWhiteSpace(s[firstNonWs])) firstNonWs++;
                if (firstNonWs < s.Length)
                {
                    char lead = s[firstNonWs];
                    if (lead == '=' || lead == '+' || lead == '-' || lead == '@' || lead == '|' || lead == '\'')
                    {
                        sb.Append('\'');
                    }
                }
                sb.Append(s);
            }
            return sb.ToString();
        }

        // ---- SIDEBAR TAB 2: MULTI-LEVEL TRACER ----
        private TabPage BuildTracerTab()
        {
            var tp = new TabPage("Tracer") { Padding = new Padding(4) };

            var bar = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(2, 3, 2, 4)
            };

            var modeRow = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = Padding.Empty,
                Padding = new Padding(0, 0, 0, 4)
            };

            _radTracePrec = new RadioButton { Text = "Precedents", AutoSize = true, Checked = true, Margin = new Padding(0, 3, 8, 2) };
            _radTraceDep = new RadioButton { Text = "Dependents", AutoSize = true, Margin = new Padding(0, 3, 12, 2) };
            _radTracePrec.CheckedChanged += (s, e) => { if (!_updatingTraceControls && _radTracePrec.Checked) RetraceLastRootIfLoaded(); };
            _radTraceDep.CheckedChanged += (s, e) => { if (!_updatingTraceControls && _radTraceDep.Checked) RetraceLastRootIfLoaded(); };

            var depthGroup = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Margin = Padding.Empty,
                Padding = Padding.Empty
            };
            var lblDepth = new Label { Text = "Depth:", AutoSize = true, Margin = new Padding(0, 4, 4, 0) };
            _numTraceDepth = new NumericUpDown { Width = 56, Minimum = 1, Maximum = 10, Value = 5, Margin = new Padding(0, 1, 0, 0) };
            _numTraceDepth.ValueChanged += (s, e) => { if (!_updatingTraceControls) RetraceLastRootIfLoaded(); };
            depthGroup.Controls.AddRange(new Control[] { lblDepth, _numTraceDepth });

            modeRow.Controls.AddRange(new Control[] { _radTracePrec, _radTraceDep, depthGroup });

            var actionRow = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = Padding.Empty,
                Padding = Padding.Empty
            };

            var btnTraceNow = new Button
            {
                Text = "Trace Active Cell",
                Font = _boldFont,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(6, 1, 6, 1),
                Margin = new Padding(0, 0, 4, 2)
            };
            btnTraceNow.Click += (s, e) => _commands?.TraceActiveCellIntoSidePane(
                _radTracePrec.Checked ? TraceDirection.Precedents : TraceDirection.Dependents,
                (int)_numTraceDepth.Value);

            var btnExpand = new Button
            {
                Text = "Expand",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(5, 1, 5, 1),
                Margin = new Padding(0, 0, 4, 2)
            };
            btnExpand.Click += (s, e) =>
            {
                _tvTrace.BeginUpdate();
                try { _tvTrace.ExpandAll(); }
                finally { _tvTrace.EndUpdate(); }
            };

            var btnCollapse = new Button
            {
                Text = "Collapse",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(5, 1, 5, 1),
                Margin = new Padding(0, 0, 0, 2)
            };
            btnCollapse.Click += (s, e) =>
            {
                _tvTrace.BeginUpdate();
                try
                {
                    _tvTrace.CollapseAll();
                    if (_tvTrace.Nodes.Count > 0) _tvTrace.Nodes[0].Expand();
                }
                finally { _tvTrace.EndUpdate(); }
            };

            actionRow.Controls.AddRange(new Control[] { btnTraceNow, btnExpand, btnCollapse });
            bar.SizeChanged += (s, e) =>
            {
                int availW = Math.Max(120, bar.ClientSize.Width - bar.Padding.Horizontal);
                if (modeRow.MaximumSize.Width != availW) modeRow.MaximumSize = new Size(availW, 0);
                if (actionRow.MaximumSize.Width != availW) actionRow.MaximumSize = new Size(availW, 0);
            };
            // WinForms Dock=Top z-order: add bottom row first, top row last
            bar.Controls.Add(actionRow);
            bar.Controls.Add(modeRow);

            _lblTraceRoot = new Label
            {
                Dock = DockStyle.Top,
                Height = 26,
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
                    ClipboardHelper.TrySetUnicodeText(SanitizeClipboardText(_txtTraceFormula.Text), out _);
                    e.Handled = true;
                }
            };

            _txtTraceFormula = new TextBox
            {
                Dock = DockStyle.Bottom,
                Height = 68,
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

        private static TreeNode BuildUiTreeNode(TraceTreeNode tn)
        {
            var ui = new TreeNode(tn.DisplayLabel) { Tag = tn };
            if (tn.IsCircular) ui.ForeColor = Color.FromArgb(0xB9, 0x1C, 0x1C);
            else if (tn.IsExternal) ui.ForeColor = Color.FromArgb(0xB4, 0x53, 0x09);
            else if (tn.IsDefinedName) ui.ForeColor = Color.FromArgb(0x6D, 0x28, 0xD9);
            foreach (var child in tn.Children) ui.Nodes.Add(BuildUiTreeNode(child));
            return ui;
        }

        // ---- SIDEBAR TAB 3: PRE-SHARE HYGIENE ----
        private TabPage BuildHygieneTab()
        {
            var tp = new TabPage("Hygiene") { Padding = new Padding(4) };

            var bar = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9),
                Padding = new Padding(4, 3, 4, 3)
            };
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            bar.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _lblHygieneSummary = new Label
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                Font = _boldFont,
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true,
                Text = "Pre-share hygiene checklist",
                Margin = new Padding(0, 1, 6, 1)
            };
            var btnJump = new Button
            {
                Text = "Jump",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(8, 1, 8, 1),
                Margin = Padding.Empty
            };
            btnJump.Click += (s, e) => JumpToSelectedHygieneItem();
            bar.Controls.Add(_lblHygieneSummary, 0, 0);
            bar.Controls.Add(btnJump, 1, 0);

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
                    ClipboardHelper.TrySetUnicodeText(SanitizeClipboardText(_txtHygieneDetail.Text), out _);
                    e.Handled = true;
                }
            };

            _txtHygieneDetail = new TextBox
            {
                Dock = DockStyle.Bottom,
                Height = 86,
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
            _lblHygieneSummary.ForeColor = h.ActionNeededCount > 0 ? Color.FromArgb(0x99, 0x1B, 0x1B) : Color.FromArgb(0x16, 0x65, 0x34);

            _lvHygiene.BeginUpdate();
            _lvHygiene.Items.Clear();
            foreach (var item in h.Items)
            {
                string st = item.Status == HygieneItemStatus.ActionNeeded ? "ACTION"
                          : item.Status == HygieneItemStatus.Review ? "REVIEW"
                          : "CLEAN";
                var lvi = new ListViewItem(new[] { st, item.Category, item.Summary }) { Tag = item };
                if (item.Status == HygieneItemStatus.ActionNeeded) lvi.BackColor = Color.FromArgb(0xFE, 0xF2, 0xF2);
                else if (item.Status == HygieneItemStatus.Review) lvi.BackColor = Color.FromArgb(0xFF, 0xFB, 0xEB);
                else lvi.BackColor = Color.FromArgb(0xF0, 0xFD, 0xF4);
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
            return new DoubleBufferedListView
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
