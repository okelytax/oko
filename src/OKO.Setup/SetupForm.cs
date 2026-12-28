using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace OKO.Setup
{
    public sealed class SetupForm : Form
    {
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
        private readonly ComboBox _cmbTimeZone;
        private readonly TextBox _txtTimeZoneLabel;
        private readonly Label _lblAutoZoneHint;
        private readonly TextBox _txtLog;
        private readonly Font _uiFont;
        private readonly Font _titleFont;
        private readonly Font _logFont;

        public SetupForm()
        {
            SuspendLayout();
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
            var btnBrowse = new Button { Text = "Browse...", Left = 538, Top = 63, Width = 80 };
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

            var lblTz = new Label { Text = "Time zone:", Left = 16, Top = 238, Width = 155 };
            _cmbTimeZone = new ComboBox
            {
                Left = 175,
                Top = 234,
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

            var lblTzLabel = new Label { Text = "Time label (optional):", Left = 16, Top = 270, Width = 155 };
            _txtTimeZoneLabel = new TextBox { Left = 175, Top = 266, Width = 220 };
            _lblAutoZoneHint = new Label
            {
                Left = 403,
                Top = 270,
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

            var btnValidate = new Button { Text = "Validate Only", Left = 16, Top = 306, Width = 134, Height = 32 };
            var btnInstall = new Button { Text = "Install", Left = 162, Top = 306, Width = 134, Height = 32 };
            var btnUninstall = new Button { Text = "Uninstall", Left = 308, Top = 306, Width = 134, Height = 32 };
            var btnStatus = new Button { Text = "Status", Left = 454, Top = 306, Width = 164, Height = 32 };

            var btnImportProfile = new Button { Text = "Import Brand Profile (.json)...", Left = 16, Top = 346, Width = 280, Height = 30 };
            var btnResetProfile = new Button { Text = "Reset Brand Profile to Neutral", Left = 308, Top = 346, Width = 310, Height = 30 };

            _txtLog = new TextBox
            {
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Both,
                WordWrap = false,
                Font = _logFont,
                Left = 16,
                Top = 388,
                Width = 602,
                Height = 220
            };

            btnValidate.Click += (s, e) => RunAndDisplay(() => InstallerEngine.ValidateOnly(_txtInstallDir.Text));
            btnInstall.Click += (s, e) => RunAndDisplay(() => InstallerEngine.Install(
                _txtInstallDir.Text,
                GetSelectedHosts(),
                GetSelectedTimeZoneId(),
                _txtTimeZoneLabel.Text,
                applyTimeZone: true,
                enableExcelAudit: _chkExcelAudit.Checked,
                applyExcelAudit: true));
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
                lblTz, _cmbTimeZone, lblTzLabel, _txtTimeZoneLabel, _lblAutoZoneHint,
                btnValidate, btnInstall, btnUninstall, btnStatus,
                btnImportProfile, btnResetProfile, _txtLog
            });
            AcceptButton = btnInstall;
            ClientSize = new Size(634, 624);
            AutoScaleDimensions = new SizeF(7f, 15f);
            AutoScaleMode = AutoScaleMode.Font;
            ResumeLayout(false);
            PerformLayout();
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
