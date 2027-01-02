using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core.Excel;

namespace OKO.Excel.Lambda
{
    [ComVisible(true)]
    [Guid("E220D4B2-8C3E-4D9F-8B22-000100000112")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IOkoLambdaSidePaneHost
    {
    }

    /// <summary>
    /// Native Excel Custom Task Pane ActiveX host (ProgId: OKO.ExcelLambdaPaneHost) providing a
    /// dockable side panel to browse, search, install, and insert built-in, custom, and extension-pack
    /// LAMBDA functions with live argument builders and Excel selection pickers.
    /// </summary>
    [ComVisible(true)]
    [Guid("E220D4B2-8C3E-4D9F-8B22-000100000012")]
    [ProgId("OKO.ExcelLambdaPaneHost")]
    [ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IOkoLambdaSidePaneHost))]
    public sealed class OkoLambdaSidePaneHost : UserControl, IOkoLambdaSidePaneHost
    {
        private ExcelLambdaCommands _commands;
        private readonly Font _baseFont;
        private readonly Font _boldFont;
        private readonly Font _italicMutedFont;
        private readonly Font _monoFont;
        private readonly ToolTip _toolTip = new ToolTip();
        private readonly Timer _searchTimer;

        private List<DefinedNameSpec> _catalog = new List<DefinedNameSpec>();
        private HashSet<string> _installedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly List<DefinedNameSpec> _filteredSpecs = new List<DefinedNameSpec>();
        private DefinedNameSpec _selectedSpec;
        private readonly List<TextBox> _paramTextBoxes = new List<TextBox>();
        private bool _disposed;

        // Top search / filter controls
        private TextBox _txtSearch;
        private ComboBox _cmbCategory;
        private Button _btnRefresh;
        private Label _lblSummary;

        // Function list
        private ListView _lvFunctions;

        // Inspector & Argument Builder
        private Label _lblSelectedTitle;
        private Label _lblSelectedMeta;
        private Label _lblSignature;
        private Label _lblDescription;
        private Panel _paramScrollPanel;
        private TextBox _txtPreviewFormula;
        private CheckBox _chkShowDefinition;
        private TextBox _txtDefinition;
        private Button _btnInsert;
        private Button _btnInstallOnly;
        private Button _btnCopy;

        public OkoLambdaSidePaneHost()
        {
            _baseFont = SystemFonts.MessageBoxFont;
            _boldFont = new Font(_baseFont, FontStyle.Bold);
            _italicMutedFont = new Font(_baseFont, FontStyle.Italic);
            _monoFont = new Font("Consolas", 8.5f);
            _searchTimer = new Timer { Interval = 120 };
            _searchTimer.Tick += (s, e) =>
            {
                _searchTimer.Stop();
                if (!IsDisposed) RefreshFilteredList();
            };

            SuspendLayout();
            Font = _baseFont;
            BackColor = SystemColors.Window;
            Size = new Size(420, 680);
            MinimumSize = new Size(320, 420);

            BuildLayout();
            AutoScaleDimensions = new SizeF(7f, 15f);
            AutoScaleMode = AutoScaleMode.Font;
            ResumeLayout(performLayout: true);
        }

        internal void AttachCommands(ExcelLambdaCommands commands)
        {
            _commands = commands;
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing && !_disposed)
            {
                _disposed = true;
                _commands = null;
                _selectedSpec = null;
                _paramTextBoxes.Clear();
                _searchTimer?.Stop();
                _searchTimer?.Dispose();
                _toolTip?.Dispose();
                _boldFont?.Dispose();
                _italicMutedFont?.Dispose();
                _monoFont?.Dispose();
                _baseFont?.Dispose();
            }
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.F5 && _commands != null)
            {
                _commands.RefreshOpenFunctionPanels();
                return true;
            }
            if (keyData == Keys.Escape && ActiveControl == _txtSearch && !string.IsNullOrEmpty(_txtSearch.Text))
            {
                _txtSearch.Clear();
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        internal void ReloadCatalog(IReadOnlyList<DefinedNameSpec> catalog, ISet<string> installedNames)
        {
            if (IsDisposed) return;
            _catalog = catalog != null ? catalog.ToList() : new List<DefinedNameSpec>();
            _installedNames = installedNames != null
                ? new HashSet<string>(installedNames, StringComparer.OrdinalIgnoreCase)
                : new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            string previousCategory = _cmbCategory.SelectedItem as string;
            string previousSelectedName = _selectedSpec?.Name;

            var categories = new List<string> { "All Categories", "Installed in Workbook" };
            foreach (string cat in _catalog
                .Select(s => string.IsNullOrWhiteSpace(s.Category) ? "Other" : s.Category.Trim())
                .Distinct(StringComparer.OrdinalIgnoreCase))
            {
                categories.Add(cat);
            }

            _cmbCategory.BeginUpdate();
            _cmbCategory.Items.Clear();
            foreach (string cat in categories) _cmbCategory.Items.Add(cat);
            int restoredIdx = !string.IsNullOrEmpty(previousCategory) ? _cmbCategory.FindStringExact(previousCategory) : -1;
            _cmbCategory.SelectedIndex = restoredIdx >= 0 ? restoredIdx : 0;
            _cmbCategory.EndUpdate();

            RefreshFilteredList(previousSelectedName);
        }

        private void BuildLayout()
        {
            // Header bar: Search + Category + Refresh + Status
            var header = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9),
                Padding = new Padding(8, 6, 8, 6)
            };

            var row1 = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, 4)
            };
            row1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            row1.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            row1.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _txtSearch = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, 1, 6, 1) };
            _txtSearch.TextChanged += (s, e) =>
            {
                if (IsHandleCreated && !UiPrompts.IsHeadlessAutomation)
                {
                    _searchTimer.Stop();
                    _searchTimer.Start();
                }
                else
                {
                    RefreshFilteredList();
                }
            };
            _toolTip.SetToolTip(_txtSearch, "Search LAMBDAs by name, description, pack, or parameter (Esc clears).");

            _btnRefresh = new Button
            {
                Text = "Refresh",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(6, 1, 6, 1),
                Margin = Padding.Empty
            };
            _btnRefresh.Click += (s, e) => _commands?.RefreshOpenFunctionPanels();
            _toolTip.SetToolTip(_btnRefresh, "Reload active workbook names, saved library, and extension packs (F5).");

            row1.Controls.Add(_txtSearch, 0, 0);
            row1.Controls.Add(_btnRefresh, 1, 0);

            var row2 = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 2,
                Margin = Padding.Empty
            };
            row2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            row2.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            row2.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _cmbCategory = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Margin = new Padding(0, 0, 0, 4)
            };
            _cmbCategory.Items.Add("All Categories");
            _cmbCategory.SelectedIndex = 0;
            _cmbCategory.SelectedIndexChanged += (s, e) => RefreshFilteredList();

            _lblSummary = new Label
            {
                Text = "Loading LAMBDA catalog...",
                Dock = DockStyle.Fill,
                AutoSize = true,
                Font = _boldFont,
                ForeColor = Color.FromArgb(0x1E, 0x3A, 0x5F),
                AutoEllipsis = true,
                Margin = Padding.Empty
            };

            row2.Controls.Add(_cmbCategory, 0, 0);
            row2.Controls.Add(_lblSummary, 0, 1);

            // WinForms Dock=Top order: add bottom-most row first
            header.Controls.Add(row2);
            header.Controls.Add(row1);

            // Main SplitContainer: Function list (top) + Argument Builder (bottom)
            var split = new SplitContainer();
            ((System.ComponentModel.ISupportInitialize)split).BeginInit();
            split.Size = new Size(404, 560);
            split.Orientation = Orientation.Horizontal;
            split.Panel1MinSize = 110;
            split.Panel2MinSize = 230;
            split.SplitterDistance = 210;
            split.Dock = DockStyle.Fill;
            ((System.ComponentModel.ISupportInitialize)split).EndInit();

            _lvFunctions = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                HideSelection = false,
                MultiSelect = false,
                GridLines = true
            };
            _lvFunctions.Columns.Add("Function / Name", 190);
            _lvFunctions.Columns.Add("Status", 82);
            _lvFunctions.Columns.Add("Category", 116);
            _lvFunctions.SelectedIndexChanged += (s, e) => OnFunctionSelectionChanged();
            _lvFunctions.DoubleClick += (s, e) =>
            {
                if (_paramTextBoxes.Count > 0)
                {
                    _paramTextBoxes[0].Focus();
                }
                else
                {
                    InsertSelectedFunction();
                }
            };
            split.Panel1.Controls.Add(_lvFunctions);

            // Bottom inspector panel
            var inspector = new Panel { Dock = DockStyle.Fill, Padding = new Padding(8, 6, 8, 6) };

            var metaPanel = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(0, 0, 0, 6)
            };

            _lblSelectedTitle = new Label
            {
                Text = "Select a function above",
                Dock = DockStyle.Top,
                AutoSize = true,
                Font = _boldFont,
                ForeColor = Color.FromArgb(0x0F, 0x17, 0x2A),
                Padding = new Padding(0, 0, 0, 2)
            };
            _lblSelectedMeta = new Label
            {
                Text = string.Empty,
                Dock = DockStyle.Top,
                AutoSize = true,
                ForeColor = Color.FromArgb(0x47, 0x55, 0x69),
                Padding = new Padding(0, 0, 0, 2)
            };
            _lblSignature = new Label
            {
                Text = string.Empty,
                Dock = DockStyle.Top,
                AutoSize = true,
                Font = _monoFont,
                ForeColor = Color.FromArgb(0x1D, 0x4E, 0xD8),
                Padding = new Padding(0, 0, 0, 3)
            };
            _lblDescription = new Label
            {
                Text = string.Empty,
                Dock = DockStyle.Top,
                AutoSize = true,
                ForeColor = Color.FromArgb(0x33, 0x41, 0x55)
            };

            metaPanel.SizeChanged += (s, e) =>
            {
                int maxW = Math.Max(160, metaPanel.ClientSize.Width - 4);
                _lblSelectedTitle.MaximumSize = new Size(maxW, 0);
                _lblSelectedMeta.MaximumSize = new Size(maxW, 0);
                _lblSignature.MaximumSize = new Size(maxW, 0);
                _lblDescription.MaximumSize = new Size(maxW, 0);
            };

            metaPanel.Controls.Add(_lblDescription);
            metaPanel.Controls.Add(_lblSignature);
            metaPanel.Controls.Add(_lblSelectedMeta);
            metaPanel.Controls.Add(_lblSelectedTitle);

            // Scrollable arguments area
            _paramScrollPanel = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.FromArgb(0xF8, 0xFA, 0xFC),
                Padding = new Padding(6)
            };

            // Bottom formula preview + action buttons + quick footer
            var actionContainer = new Panel
            {
                Dock = DockStyle.Bottom,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(0, 6, 0, 0)
            };

            var lblPreview = new Label
            {
                Text = "Formula preview:",
                Dock = DockStyle.Top,
                AutoSize = true,
                Font = _boldFont,
                Padding = new Padding(0, 0, 0, 2)
            };

            _txtPreviewFormula = new TextBox
            {
                Dock = DockStyle.Top,
                ReadOnly = true,
                Font = _monoFont,
                BackColor = Color.FromArgb(0xF8, 0xFA, 0xFC),
                Margin = new Padding(0, 0, 0, 4)
            };

            _chkShowDefinition = new CheckBox
            {
                Text = "Show underlying LAMBDA definition",
                Dock = DockStyle.Top,
                AutoSize = true,
                Padding = new Padding(0, 4, 0, 2)
            };
            _chkShowDefinition.CheckedChanged += (s, e) =>
            {
                _txtDefinition.Visible = _chkShowDefinition.Checked;
            };

            _txtDefinition = new TextBox
            {
                Dock = DockStyle.Top,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                Height = 64,
                Font = _monoFont,
                BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9),
                Visible = false
            };

            var btnRow = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Padding = new Padding(0, 6, 0, 2)
            };

            _btnInsert = new Button
            {
                Text = "Insert Function",
                Font = _boldFont,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(8, 3, 8, 3),
                Margin = new Padding(0, 0, 6, 4),
                Enabled = false
            };
            _btnInsert.Click += (s, e) => InsertSelectedFunction();
            _toolTip.SetToolTip(_btnInsert, "Install this name into the workbook if missing, then insert the formula into the active Excel cell.");

            _btnInstallOnly = new Button
            {
                Text = "Install Name",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(6, 3, 6, 3),
                Margin = new Padding(0, 0, 6, 4),
                Enabled = false
            };
            _btnInstallOnly.Click += (s, e) =>
            {
                if (_selectedSpec != null) _commands?.QuickInstallSingleName(_selectedSpec.Name, interactive: true);
            };
            _toolTip.SetToolTip(_btnInstallOnly, "Install this defined name (and dependencies) into the active workbook without editing the active cell.");

            _btnCopy = new Button
            {
                Text = "Copy",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(6, 3, 6, 3),
                Margin = new Padding(0, 0, 0, 4),
                Enabled = false
            };
            _btnCopy.Click += (s, e) =>
            {
                if (!string.IsNullOrWhiteSpace(_txtPreviewFormula.Text))
                {
                    ClipboardHelper.TrySetUnicodeText(_txtPreviewFormula.Text, out _);
                }
            };

            btnRow.Controls.AddRange(new Control[] { _btnInsert, _btnInstallOnly, _btnCopy });

            var footerRow = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Padding = new Padding(0, 2, 0, 0)
            };

            var btnAddFromWb = new Button
            {
                Text = "+ Add from Workbook...",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(5, 1, 5, 1),
                Margin = new Padding(0, 0, 6, 2)
            };
            btnAddFromWb.Click += (s, e) => _commands?.RunAddNameFromWorkbook();

            var btnPacks = new Button
            {
                Text = "Extension Packs...",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(5, 1, 5, 1),
                Margin = new Padding(0, 0, 0, 2)
            };
            btnPacks.Click += (s, e) => _commands?.RunManagePacks();

            footerRow.Controls.AddRange(new Control[] { btnAddFromWb, btnPacks });

            // Dock=Top stacking: bottom-most first
            actionContainer.Controls.Add(footerRow);
            actionContainer.Controls.Add(btnRow);
            actionContainer.Controls.Add(_txtDefinition);
            actionContainer.Controls.Add(_chkShowDefinition);
            actionContainer.Controls.Add(_txtPreviewFormula);
            actionContainer.Controls.Add(lblPreview);

            inspector.Controls.Add(_paramScrollPanel);
            inspector.Controls.Add(metaPanel);
            inspector.Controls.Add(actionContainer);

            split.Panel2.Controls.Add(inspector);

            Controls.Add(split);
            Controls.Add(header);
        }

        private void RefreshFilteredList(string preferSelectedName = null)
        {
            if (IsDisposed) return;

            string query = (_txtSearch?.Text ?? string.Empty).Trim();
            string selectedCat = _cmbCategory?.SelectedItem as string ?? "All Categories";

            _filteredSpecs.Clear();
            foreach (DefinedNameSpec spec in _catalog)
            {
                bool isInstalled = _installedNames.Contains(spec.Name);
                if (string.Equals(selectedCat, "Installed in Workbook", StringComparison.OrdinalIgnoreCase))
                {
                    if (!isInstalled) continue;
                }
                else if (!string.Equals(selectedCat, "All Categories", StringComparison.OrdinalIgnoreCase))
                {
                    string cat = string.IsNullOrWhiteSpace(spec.Category) ? "Other" : spec.Category.Trim();
                    if (!string.Equals(cat, selectedCat, StringComparison.OrdinalIgnoreCase)) continue;
                }

                if (!string.IsNullOrEmpty(query))
                {
                    bool hit =
                        (spec.Name != null && spec.Name.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0) ||
                        (spec.Description != null && spec.Description.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0) ||
                        (spec.Category != null && spec.Category.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0) ||
                        (spec.PackDisplayName != null && spec.PackDisplayName.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0) ||
                        (spec.Parameters != null && spec.Parameters.Any(p => p.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0));
                    if (!hit) continue;
                }

                _filteredSpecs.Add(spec);
            }

            _lvFunctions.BeginUpdate();
            _lvFunctions.Items.Clear();
            int selectIdx = -1;
            for (int i = 0; i < _filteredSpecs.Count; i++)
            {
                DefinedNameSpec spec = _filteredSpecs[i];
                bool isInstalled = _installedNames.Contains(spec.Name);
                string statusText = isInstalled
                    ? "Installed"
                    : (spec.RequiresCompanionSheet ? "With Sheet" : (spec.IsFromPack ? "Pack" : "Available"));
                var lvi = new ListViewItem(new[]
                {
                    spec.Name,
                    statusText,
                    spec.Category ?? string.Empty
                })
                { Tag = spec };

                if (isInstalled)
                {
                    lvi.BackColor = Color.FromArgb(0xF0, 0xFD, 0xF4);
                    lvi.ForeColor = Color.FromArgb(0x16, 0x65, 0x34);
                }
                else if (spec.RequiresCompanionSheet)
                {
                    lvi.BackColor = Color.FromArgb(0xFF, 0xFB, 0xEB);
                }

                _lvFunctions.Items.Add(lvi);
                if (!string.IsNullOrEmpty(preferSelectedName) &&
                    string.Equals(spec.Name, preferSelectedName, StringComparison.OrdinalIgnoreCase))
                {
                    selectIdx = i;
                }
            }
            _lvFunctions.EndUpdate();

            int installedInCatalog = _catalog.Count(s => _installedNames.Contains(s.Name));
            _lblSummary.Text = $"{_filteredSpecs.Count} shown of {_catalog.Count} available ({installedInCatalog} installed in workbook)";

            if (_lvFunctions.Items.Count > 0)
            {
                int target = selectIdx >= 0 ? selectIdx : 0;
                _lvFunctions.Items[target].Selected = true;
                _lvFunctions.Items[target].EnsureVisible();
            }
            else
            {
                BindSelectedSpec(null);
            }
        }

        private void OnFunctionSelectionChanged()
        {
            if (_lvFunctions.SelectedItems.Count != 1)
            {
                BindSelectedSpec(null);
                return;
            }
            BindSelectedSpec(_lvFunctions.SelectedItems[0].Tag as DefinedNameSpec);
        }

        private void BindSelectedSpec(DefinedNameSpec spec)
        {
            _selectedSpec = spec;
            _paramTextBoxes.Clear();
            _paramScrollPanel.SuspendLayout();
            _paramScrollPanel.Controls.Clear();

            if (spec == null)
            {
                _lblSelectedTitle.Text = "No function selected";
                _lblSelectedMeta.Text = string.Empty;
                _lblSignature.Text = string.Empty;
                _lblDescription.Text = string.Empty;
                _txtPreviewFormula.Text = string.Empty;
                _txtDefinition.Text = string.Empty;
                _btnInsert.Enabled = false;
                _btnInstallOnly.Enabled = false;
                _btnCopy.Enabled = false;
                _paramScrollPanel.ResumeLayout(true);
                return;
            }

            bool isInstalled = _installedNames.Contains(spec.Name);
            _lblSelectedTitle.Text = spec.Name + (isInstalled ? "  [Installed]" : "  [Not Installed]");
            _lblSelectedTitle.ForeColor = isInstalled ? Color.FromArgb(0x16, 0x65, 0x34) : Color.FromArgb(0x0F, 0x17, 0x2A);

            var metaParts = new List<string>();
            if (!string.IsNullOrWhiteSpace(spec.PackDisplayName)) metaParts.Add("Pack: " + spec.PackDisplayName);
            else if (spec.IsImportedCustom) metaParts.Add("Saved library" + (string.IsNullOrWhiteSpace(spec.SourceWorkbook) ? string.Empty : " (" + spec.SourceWorkbook + ")"));
            else metaParts.Add("Built-in OKO");

            if (spec.Dependencies != null && spec.Dependencies.Length > 0)
            {
                metaParts.Add("Requires: " + string.Join(", ", spec.Dependencies));
            }
            if (spec.RequiresCompanionSheet)
            {
                metaParts.Add("Copies sheet: " + string.Join(", ", spec.RequiredCompanionSheets));
            }
            else if (spec.HasOptionalCompanionSheet)
            {
                metaParts.Add("Standalone or sheet: " + string.Join(", ", spec.RequiredCompanionSheets));
            }
            _lblSelectedMeta.Text = string.Join(" | ", metaParts);
            _lblSignature.Text = DefinedNameCatalog.FormatSignature(spec);
            _lblDescription.Text = string.IsNullOrWhiteSpace(spec.ExampleFormula)
                ? (spec.Description ?? string.Empty)
                : (spec.Description + "\nExample: " + spec.ExampleFormula);
            _txtDefinition.Text = FormulaTransformer.StripXlfnPrefixesForDisplay(spec.Formula ?? string.Empty);

            List<LambdaParameterInfo> parms = DefinedNameCatalog.GetEffectiveParameters(spec);
            if (parms.Count == 0)
            {
                var lblNone = new Label
                {
                    Text = spec.IsLambda
                        ? "This LAMBDA takes no arguments. Click 'Insert Function' to place it into the active cell."
                        : "Workbook constant (no arguments required). Click 'Insert Function' to place it into the active cell.",
                    Dock = DockStyle.Top,
                    AutoSize = true,
                    ForeColor = Color.FromArgb(0x47, 0x55, 0x69),
                    Padding = new Padding(2, 4, 2, 4)
                };
                _paramScrollPanel.Controls.Add(lblNone);
            }
            else
            {
                var tbl = new TableLayoutPanel
                {
                    Dock = DockStyle.Top,
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    ColumnCount = 3,
                    RowCount = parms.Count,
                    Margin = Padding.Empty,
                    Padding = Padding.Empty
                };
                tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 42f));
                tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 58f));
                tbl.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

                for (int i = 0; i < parms.Count; i++)
                {
                    LambdaParameterInfo p = parms[i];
                    tbl.RowStyles.Add(new RowStyle(SizeType.AutoSize));

                    var lbl = new Label
                    {
                        Text = p.DisplayName,
                        Dock = DockStyle.Fill,
                        AutoSize = true,
                        Font = p.IsOptional ? _italicMutedFont : _boldFont,
                        ForeColor = p.IsOptional ? Color.FromArgb(0x64, 0x74, 0x8B) : Color.FromArgb(0x0F, 0x17, 0x2A),
                        TextAlign = ContentAlignment.MiddleLeft,
                        AutoEllipsis = true,
                        Margin = new Padding(0, 3, 4, 3)
                    };
                    _toolTip.SetToolTip(lbl, p.IsOptional ? $"Optional parameter '{p.Name}'" : $"Required parameter '{p.Name}'");

                    var txt = new TextBox
                    {
                        Dock = DockStyle.Fill,
                        Font = _monoFont,
                        Margin = new Padding(0, 2, 4, 2)
                    };
                    txt.TextChanged += (s, e) => UpdatePreviewFormula();

                    var btnPick = new Button
                    {
                        Text = "Sel",
                        AutoSize = true,
                        AutoSizeMode = AutoSizeMode.GrowAndShrink,
                        Padding = new Padding(4, 0, 4, 0),
                        Margin = new Padding(0, 1, 0, 1)
                    };
                    TextBox targetBox = txt;
                    btnPick.Click += (s, e) =>
                    {
                        string selRef = _commands?.GetActiveSelectionFormulaReference();
                        if (!string.IsNullOrEmpty(selRef))
                        {
                            targetBox.Text = selRef;
                        }
                    };
                    _toolTip.SetToolTip(btnPick, "Use the current Excel cell/range selection for this argument.");

                    _paramTextBoxes.Add(txt);
                    tbl.Controls.Add(lbl, 0, i);
                    tbl.Controls.Add(txt, 1, i);
                    tbl.Controls.Add(btnPick, 2, i);
                }

                _paramScrollPanel.Controls.Add(tbl);
            }

            _paramScrollPanel.ResumeLayout(true);

            _btnInsert.Enabled = true;
            _btnInstallOnly.Enabled = true;
            _btnInstallOnly.Text = isInstalled ? "Reinstall Name" : "Install Name";
            _btnCopy.Enabled = true;
            UpdatePreviewFormula();
        }

        private void UpdatePreviewFormula()
        {
            if (_selectedSpec == null)
            {
                _txtPreviewFormula.Text = string.Empty;
                return;
            }
            var args = _paramTextBoxes.Select(tb => tb.Text ?? string.Empty).ToList();
            _txtPreviewFormula.Text = DefinedNameCatalog.BuildFunctionCallFormula(
                _selectedSpec.Name,
                args,
                !_selectedSpec.IsLambda);
        }

        private void InsertSelectedFunction()
        {
            if (_selectedSpec == null || _commands == null) return;
            var args = _paramTextBoxes.Select(tb => tb.Text ?? string.Empty).ToList();
            _commands.InsertFunctionFromPanel(_selectedSpec, args);
        }
    }

    /// <summary>
    /// Modeless Excel-owned fallback window when native ActiveX Custom Task Panes are unavailable.
    /// </summary>
    internal sealed class OkoLambdaSidePaneFallbackForm : Form
    {
        public OkoLambdaSidePaneHost SidePaneControl { get; }

        public OkoLambdaSidePaneFallbackForm(ExcelLambdaCommands commands)
        {
            Text = "OKO LAMBDA - Insert Function";
            FormBorderStyle = FormBorderStyle.SizableToolWindow;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            Size = new Size(440, 700);
            MinimumSize = new Size(340, 440);

            Rectangle wa = Screen.PrimaryScreen != null ? Screen.PrimaryScreen.WorkingArea : new Rectangle(0, 0, 1280, 760);
            Location = new Point(Math.Max(wa.Left, wa.Right - Width - 16), wa.Top + 60);

            SidePaneControl = new OkoLambdaSidePaneHost { Dock = DockStyle.Fill };
            SidePaneControl.AttachCommands(commands);
            Controls.Add(SidePaneControl);
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (e.CloseReason == CloseReason.UserClosing)
            {
                e.Cancel = true;
                Hide();
                return;
            }
            base.OnFormClosing(e);
        }
    }
}
