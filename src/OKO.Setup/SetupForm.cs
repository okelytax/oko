using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OKO.Setup
{
    public sealed class SetupForm : Form
    {
        private const int DwmwaUseImmersiveDarkModeBefore20H1 = 19;
        private const int DwmwaUseImmersiveDarkMode = 20;
        private const int DwmwaWindowCornerPreference = 33;
        private const int DwmwcpDefault = 0;
        private const int DwmwcpRound = 2;

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int dwAttribute, ref int pvAttribute, int cbAttribute);

        private sealed class TimeZoneChoiceItem
        {
            public string Id { get; set; }
            public string Display { get; set; }
            public override string ToString() => Display;
        }

        private readonly TextBox _txtInstallDir;
        private readonly CheckedListBox _chkHosts;
        private readonly CheckBox _chkExcelAudit;
        private readonly Label _lblExcelAuditHint;
        private readonly CheckBox _chkModernUi;
        private readonly Label _lblModernUiHint;
        private readonly ComboBox _cmbTimeZone;
        private readonly TextBox _txtTimeZoneLabel;
        private readonly Label _lblAutoZoneHint;
        private readonly Button _btnInstall;
        private readonly TextBox _txtLog;
        private readonly Font _uiFont;
        private readonly Font _titleFont;
        private readonly Font _logFont;
        private readonly List<Label> _mutedLabels = new List<Label>();
        private readonly List<Button> _secondaryButtons = new List<Button>();
        private readonly bool _isDarkMode;

        public SetupForm()
        {
            SuspendLayout();
            _isDarkMode = InstallerEngine.DetectOfficeDarkMode();
            _uiFont = SystemFonts.MessageBoxFont;
            Font = _uiFont;
            Text = "OKO Setup";
            StartPosition = FormStartPosition.CenterScreen;
            MinimizeBox = true;
            MaximizeBox = false;
            FormBorderStyle = FormBorderStyle.FixedDialog;

            _titleFont = new Font(_uiFont.FontFamily, 12f, FontStyle.Bold);
            _logFont = new Font("Consolas", 9f);

            var lblTitle = new Label
            {
                Text = "OKO — Per-User Desktop Installer",
                Font = _titleFont,
                Left = 16,
                Top = 12,
                Width = 600,
                Height = 26
            };

            var lblGuide = new Label
            {
                Text = "Close Excel, Word, PowerPoint, and Classic Outlook first, then click Install. No administrator rights required.",
                Left = 16,
                Top = 38,
                Width = 602,
                Height = 20
            };

            var lblDir = new Label { Text = "Install folder (per-user):", Left = 16, Top = 68, Width = 155 };
            _txtInstallDir = new TextBox { Left = 175, Top = 65, Width = 355, Text = InstallerEngine.DefaultInstallDir };
            var btnBrowse = new Button { Text = "Browse...", Left = 538, Top = 63, Width = 80, Height = 25 };
            btnBrowse.Click += (s, e) =>
            {
                using (var fbd = new FolderBrowserDialog { SelectedPath = _txtInstallDir.Text })
                {
                    if (fbd.ShowDialog(this) == DialogResult.OK) _txtInstallDir.Text = fbd.SelectedPath;
                }
            };

            var lblHosts = new Label { Text = "Desktop apps:", Left = 16, Top = 102, Width = 155 };
            _chkHosts = new CheckedListBox { Left = 175, Top = 100, Width = 443, Height = 80, CheckOnClick = true };
            _chkHosts.Items.Add("Excel", true);
            _chkHosts.Items.Add("Word", true);
            _chkHosts.Items.Add("PowerPoint", true);
            _chkHosts.Items.Add("Outlook", true);

            var lblExcelOpt = new Label { Text = "Excel audit tools:", Left = 16, Top = 190, Width = 155 };
            _chkExcelAudit = new CheckBox
            {
                Text = "Enable Excel audit && visualisation (OKO XL tab)",
                Left = 175,
                Top = 188,
                Width = 443,
                Height = 22,
                Checked = InstallerEngine.LoadExcelAuditPreference(null)
            };
            _lblExcelAuditHint = new Label
            {
                Text = "Optional (off by default): risk checks, maps, graph, tracer & compare.",
                Left = 193,
                Top = 211,
                Width = 425,
                Height = 18,
                ForeColor = Color.DimGray,
                UseMnemonic = false,
                AutoEllipsis = true
            };
            _chkHosts.ItemCheck += (s, e) =>
            {
                if (e.Index == 0) // Excel
                {
                    bool excelEnabled = e.NewValue == CheckState.Checked;
                    _chkExcelAudit.Enabled = excelEnabled;
                    _lblExcelAuditHint.Enabled = excelEnabled;
                }
            };

            var lblUiOpt = new Label { Text = "UI appearance:", Left = 16, Top = 238, Width = 155 };
            _chkModernUi = new CheckBox
            {
                Text = "Modern UI (custom Fluent Ribbon icons && themed dialogs)",
                Left = 175,
                Top = 236,
                Width = 443,
                Height = 22,
                Checked = InstallerEngine.LoadModernUiPreference(null)
            };
            _lblModernUiHint = new Label
            {
                Text = "Auto-adapts to Office Light/Dark theme. Uncheck for Classic UI.",
                Left = 193,
                Top = 259,
                Width = 425,
                Height = 18,
                ForeColor = Color.DimGray,
                UseMnemonic = false,
                AutoEllipsis = true
            };
            _chkModernUi.CheckedChanged += (s, e) => ApplySetupTheme(_chkModernUi.Checked);

            var lblTz = new Label { Text = "Time zone:", Left = 16, Top = 286, Width = 155 };
            _cmbTimeZone = new ComboBox
            {
                Left = 175,
                Top = 282,
                Width = 443,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            _cmbTimeZone.Items.Add(new TimeZoneChoiceItem
            {
                Id = string.Empty,
                Display = $"Follow Windows system time zone (Automatic — {TimeZoneInfo.Local.DisplayName})"
            });
            foreach (TimeZoneInfo tz in TimeZoneInfo.GetSystemTimeZones())
            {
                _cmbTimeZone.Items.Add(new TimeZoneChoiceItem
                {
                    Id = tz.Id,
                    Display = tz.DisplayName
                });
            }

            var lblTzLabel = new Label { Text = "Time label (optional):", Left = 16, Top = 318, Width = 155 };
            _txtTimeZoneLabel = new TextBox { Left = 175, Top = 314, Width = 220 };
            _lblAutoZoneHint = new Label
            {
                Left = 403,
                Top = 318,
                Width = 215,
                ForeColor = Color.DimGray,
                AutoEllipsis = true
            };

            InstallerEngine.LoadTimeZonePreference(null, out string savedTzId, out string savedTzLabel);
            int selectedTzIdx = 0;
            if (!string.IsNullOrWhiteSpace(savedTzId))
            {
                for (int i = 1; i < _cmbTimeZone.Items.Count; i++)
                {
                    if (string.Equals(((TimeZoneChoiceItem)_cmbTimeZone.Items[i]).Id, savedTzId, StringComparison.OrdinalIgnoreCase))
                    {
                        selectedTzIdx = i;
                        break;
                    }
                }
            }
            _cmbTimeZone.SelectedIndex = selectedTzIdx;
            _txtTimeZoneLabel.Text = savedTzLabel ?? string.Empty;
            UpdateAutoZoneHint();
            _cmbTimeZone.SelectedIndexChanged += (s, e) => UpdateAutoZoneHint();
            _txtTimeZoneLabel.TextChanged += (s, e) => UpdateAutoZoneHint();

            var btnValidate = new Button { Text = "Validate Only", Left = 16, Top = 354, Width = 134, Height = 32 };
            _btnInstall = new Button { Text = "Install", Left = 162, Top = 354, Width = 134, Height = 32 };
            var btnUninstall = new Button { Text = "Uninstall", Left = 308, Top = 354, Width = 134, Height = 32 };
            var btnStatus = new Button { Text = "Status", Left = 454, Top = 354, Width = 164, Height = 32 };

            var btnImportProfile = new Button { Text = "Import Brand Profile (.json)...", Left = 16, Top = 394, Width = 280, Height = 30 };
            var btnResetProfile = new Button { Text = "Reset Brand Profile to Neutral", Left = 308, Top = 394, Width = 310, Height = 30 };

            _txtLog = new TextBox
            {
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Both,
                WordWrap = false,
                Font = _logFont,
                Left = 16,
                Top = 436,
                Width = 602,
                Height = 220
            };

            _mutedLabels.AddRange(new[] { lblGuide, _lblExcelAuditHint, _lblModernUiHint, _lblAutoZoneHint });
            _secondaryButtons.AddRange(new[] { btnBrowse, btnValidate, btnUninstall, btnStatus, btnImportProfile, btnResetProfile });

            btnValidate.Click += (s, e) => RunAndDisplay(() => InstallerEngine.ValidateOnly(_txtInstallDir.Text));
            _btnInstall.Click += (s, e) => RunAndDisplay(() => InstallerEngine.Install(
                _txtInstallDir.Text,
                GetSelectedHosts(),
                GetSelectedTimeZoneId(),
                _txtTimeZoneLabel.Text,
                applyTimeZone: true,
                enableExcelAudit: _chkExcelAudit.Checked,
                applyExcelAudit: true,
                useModernUi: _chkModernUi.Checked,
                applyModernUi: true));
            btnUninstall.Click += (s, e) =>
            {
                if (MessageBox.Show(this,
                    "Uninstall OKO add-ins and remove installed binaries?\n\nYour personal settings, custom prompts, and brand profile will be kept.",
                    "OKO Setup — Confirm Uninstall",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    RunAndDisplay(() => InstallerEngine.Uninstall(_txtInstallDir.Text));
                }
            };
            btnStatus.Click += (s, e) => RunAndDisplay(() => InstallerEngine.GetStatus(_txtInstallDir.Text));
            btnImportProfile.Click += (s, e) =>
            {
                using (var ofd = new OpenFileDialog
                {
                    Title = "Select an OKO Brand Profile (profile.json or OfficeProfile.ini)",
                    Filter = "OKO Brand Profile (*.json;*.ini)|*.json;*.ini|JSON files (*.json)|*.json|INI files (*.ini)|*.ini|All files (*.*)|*.*",
                    RestoreDirectory = true
                })
                {
                    if (ofd.ShowDialog(this) == DialogResult.OK)
                    {
                        RunAndDisplay(() => InstallerEngine.ImportProfile(ofd.FileName));
                    }
                }
            };
            btnResetProfile.Click += (s, e) => RunAndDisplay(() => InstallerEngine.RemoveImportedProfile());

            Controls.AddRange(new Control[]
            {
                lblTitle, lblGuide, lblDir, _txtInstallDir, btnBrowse, lblHosts, _chkHosts,
                lblExcelOpt, _chkExcelAudit, _lblExcelAuditHint,
                lblUiOpt, _chkModernUi, _lblModernUiHint,
                lblTz, _cmbTimeZone, lblTzLabel, _txtTimeZoneLabel, _lblAutoZoneHint,
                btnValidate, _btnInstall, btnUninstall, btnStatus,
                btnImportProfile, btnResetProfile, _txtLog
            });
            AcceptButton = _btnInstall;
            ClientSize = new Size(634, 672);
            AutoScaleDimensions = new SizeF(7f, 15f);
            AutoScaleMode = AutoScaleMode.Font;
            HandleCreated += (s, e) => ApplyDwmWindowChrome(_chkModernUi.Checked);
            ApplySetupTheme(_chkModernUi.Checked);
            ResumeLayout(false);
            PerformLayout();
        }

        private void ApplySetupTheme(bool useModernUi)
        {
            ApplyDwmWindowChrome(useModernUi);

            if (!useModernUi)
            {
                BackColor = SystemColors.Control;
                ForeColor = SystemColors.ControlText;
                foreach (Control c in Controls)
                {
                    if (c is Label lbl)
                    {
                        lbl.ForeColor = _mutedLabels.Contains(lbl) ? Color.DimGray : SystemColors.ControlText;
                    }
                    else if (c is CheckBox chk)
                    {
                        chk.ForeColor = SystemColors.ControlText;
                    }
                    else if (c is TextBox tb)
                    {
                        tb.BackColor = tb.ReadOnly ? SystemColors.Control : SystemColors.Window;
                        tb.ForeColor = SystemColors.WindowText;
                        tb.BorderStyle = BorderStyle.Fixed3D;
                    }
                    else if (c is CheckedListBox clb)
                    {
                        clb.BackColor = SystemColors.Window;
                        clb.ForeColor = SystemColors.WindowText;
                        clb.BorderStyle = BorderStyle.Fixed3D;
                    }
                    else if (c is ComboBox cb)
                    {
                        cb.BackColor = SystemColors.Window;
                        cb.ForeColor = SystemColors.WindowText;
                        cb.FlatStyle = FlatStyle.Standard;
                    }
                    else if (c is Button btn)
                    {
                        btn.FlatStyle = FlatStyle.Standard;
                        btn.UseVisualStyleBackColor = true;
                        btn.ForeColor = SystemColors.ControlText;
                    }
                }
                return;
            }

            Color canvas = _isDarkMode ? Color.FromArgb(0x1E, 0x21, 0x28) : Color.FromArgb(0xF8, 0xFA, 0xFC);
            Color surface = _isDarkMode ? Color.FromArgb(0x27, 0x2B, 0x34) : Color.White;
            Color subtle = _isDarkMode ? Color.FromArgb(0x2D, 0x32, 0x3E) : Color.FromArgb(0xF1, 0xF5, 0xF9);
            Color border = _isDarkMode ? Color.FromArgb(0x45, 0x4E, 0x60) : Color.FromArgb(0xCB, 0xD5, 0xE1);
            Color ink = _isDarkMode ? Color.FromArgb(0xF1, 0xF5, 0xF9) : Color.FromArgb(0x0F, 0x17, 0x2A);
            Color muted = _isDarkMode ? Color.FromArgb(0x94, 0xA3, 0xB8) : Color.FromArgb(0x64, 0x74, 0x8B);

            Color primaryFill = _isDarkMode ? Color.FromArgb(0x25, 0x63, 0xEB) : Color.FromArgb(0x1E, 0x3A, 0x5F);
            Color primaryHover = _isDarkMode ? Color.FromArgb(0x3B, 0x82, 0xF6) : Color.FromArgb(0x17, 0x2E, 0x4C);
            Color primaryDown = _isDarkMode ? Color.FromArgb(0x1D, 0x4E, 0xD8) : Color.FromArgb(0x11, 0x22, 0x3A);
            Color primaryBorder = _isDarkMode ? Color.FromArgb(0x60, 0xA5, 0xFA) : Color.FromArgb(0x14, 0x29, 0x44);

            Color secFill = _isDarkMode ? Color.FromArgb(0x2E, 0x34, 0x42) : Color.White;
            Color secHover = _isDarkMode ? Color.FromArgb(0x3B, 0x43, 0x54) : Color.FromArgb(0xF1, 0xF5, 0xF9);
            Color secDown = _isDarkMode ? Color.FromArgb(0x46, 0x50, 0x64) : Color.FromArgb(0xE2, 0xE8, 0xF0);

            BackColor = canvas;
            ForeColor = ink;

            foreach (Control c in Controls)
            {
                if (c is Label lbl)
                {
                    lbl.ForeColor = _mutedLabels.Contains(lbl) ? muted : ink;
                }
                else if (c is CheckBox chk)
                {
                    chk.ForeColor = ink;
                }
                else if (c is TextBox tb)
                {
                    tb.BackColor = tb.ReadOnly ? subtle : surface;
                    tb.ForeColor = ink;
                    tb.BorderStyle = BorderStyle.FixedSingle;
                }
                else if (c is CheckedListBox clb)
                {
                    clb.BackColor = surface;
                    clb.ForeColor = ink;
                    clb.BorderStyle = BorderStyle.FixedSingle;
                }
                else if (c is ComboBox cb)
                {
                    cb.BackColor = surface;
                    cb.ForeColor = ink;
                    cb.FlatStyle = _isDarkMode ? FlatStyle.Flat : FlatStyle.Standard;
                }
            }

            _btnInstall.FlatStyle = FlatStyle.Flat;
            _btnInstall.UseVisualStyleBackColor = false;
            _btnInstall.BackColor = primaryFill;
            _btnInstall.ForeColor = Color.White;
            _btnInstall.FlatAppearance.BorderSize = 1;
            _btnInstall.FlatAppearance.BorderColor = primaryBorder;
            _btnInstall.FlatAppearance.MouseOverBackColor = primaryHover;
            _btnInstall.FlatAppearance.MouseDownBackColor = primaryDown;

            foreach (Button btn in _secondaryButtons)
            {
                btn.FlatStyle = FlatStyle.Flat;
                btn.UseVisualStyleBackColor = false;
                btn.BackColor = secFill;
                btn.ForeColor = ink;
                btn.FlatAppearance.BorderSize = 1;
                btn.FlatAppearance.BorderColor = border;
                btn.FlatAppearance.MouseOverBackColor = secHover;
                btn.FlatAppearance.MouseDownBackColor = secDown;
            }
        }

        private void ApplyDwmWindowChrome(bool useModernUi)
        {
            if (!IsHandleCreated) return;
            try
            {
                int darkFlag = (useModernUi && _isDarkMode) ? 1 : 0;
                int hr = DwmSetWindowAttribute(Handle, DwmwaUseImmersiveDarkMode, ref darkFlag, sizeof(int));
                if (hr != 0)
                {
                    DwmSetWindowAttribute(Handle, DwmwaUseImmersiveDarkModeBefore20H1, ref darkFlag, sizeof(int));
                }
            }
            catch { }

            try
            {
                int corner = useModernUi ? DwmwcpRound : DwmwcpDefault;
                DwmSetWindowAttribute(Handle, DwmwaWindowCornerPreference, ref corner, sizeof(int));
            }
            catch { }
        }

        private string GetSelectedTimeZoneId()
        {
            var item = _cmbTimeZone.SelectedItem as TimeZoneChoiceItem;
            return item?.Id ?? string.Empty;
        }

        private void UpdateAutoZoneHint()
        {
            string autoLabel = InstallerEngine.ResolveAutoTimeZoneLabel(GetSelectedTimeZoneId());
            _lblAutoZoneHint.Text = string.IsNullOrWhiteSpace(_txtTimeZoneLabel.Text)
                ? $"Blank = auto ({autoLabel})"
                : $"Custom label: {_txtTimeZoneLabel.Text.Trim()}";
        }

        private HashSet<string> GetSelectedHosts()
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (object item in _chkHosts.CheckedItems)
            {
                set.Add(item.ToString());
            }
            return set;
        }

        private void RunAndDisplay(Func<SetupReport> op)
        {
            try
            {
                SetupReport rep = op();
                _txtLog.Text = rep.FormatText();
            }
            catch (Exception ex)
            {
                _txtLog.Text = "ERROR: " + ex.Message;
            }
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing)
            {
                _uiFont?.Dispose();
                _titleFont?.Dispose();
                _logFont?.Dispose();
            }
        }
    }
}
