using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using OKO.Core;

namespace OKO.ComInterop.Dialogs
{
    public sealed class OkoSettingsDialogResult
    {
        public bool Changed { get; set; }
        public bool ProfileChanged { get; set; }
        public bool TimeZoneChanged { get; set; }
        public ProfileConfig ActiveProfile { get; set; }
        public OkoSettings Settings { get; set; }
    }

    /// <summary>
    /// High-DPI shared WinForms dialog accessible directly inside Excel, Word, PowerPoint, and Classic Outlook
    /// so users who install OKO without OKOSetup.exe (via COM Add-ins -&gt; Add...) can still import/reset
    /// Brand Profiles (.json / .ini) and configure their civil time zone with live Ribbon refresh.
    /// </summary>
    public static class OkoSettingsDialog
    {
        private sealed class TimeZoneChoice
        {
            public string Id { get; set; }
            public string Display { get; set; }
            public override string ToString() => Display;
        }

        public static OkoSettingsDialogResult Show(SettingsStore store, ProfileConfig currentProfile, OkoSettings currentSettings, IWin32Window owner = null)
        {
            var result = new OkoSettingsDialogResult
            {
                ActiveProfile = currentProfile ?? ProfileConfig.CreateDefault(),
                Settings = currentSettings ?? new OkoSettings()
            };
            if (store == null || UiPrompts.IsHeadlessAutomation)
            {
                return result;
            }

            OkoSettings latestSettings = store.Load();
            ProfileConfig activeProfile = store.LoadActiveProfile(latestSettings);
            bool profileMutated = false;

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var boldFont = new Font(baseFont, FontStyle.Bold))
            using (var form = new Form())
            {
                float dpiScale = 1.0f;
                try
                {
                    using (Graphics g = form.CreateGraphics()) dpiScale = Math.Max(1.0f, g.DpiX / 96f);
                }
                catch { }

                int minInputW = (int)Math.Round(440 * dpiScale);
                int maxHintW = (int)Math.Round(460 * dpiScale);

                form.SuspendLayout();
                form.AutoScaleMode = AutoScaleMode.None;
                form.Font = baseFont;
                form.Text = "OKO — Settings (Brand Profile & Time Zone)";
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.MaximizeBox = false;
                form.MinimizeBox = false;
                form.StartPosition = owner != null ? FormStartPosition.CenterParent : FormStartPosition.CenterScreen;

                var root = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    ColumnCount = 1,
                    RowCount = 3,
                    Padding = new Padding(14)
                };
                root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
                root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

                // ---- Section 1: Brand Profile ----
                var grpProfile = new GroupBox
                {
                    Text = "Brand Profile (Colours, Typography & Bullet Defaults)",
                    Font = boldFont,
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    Dock = DockStyle.Fill,
                    Padding = new Padding(10, 6, 10, 10),
                    Margin = new Padding(0, 0, 0, 10)
                };
                var profLayout = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    Font = baseFont,
                    ColumnCount = 1,
                    RowCount = 3,
                    Margin = Padding.Empty
                };
                profLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
                for (int r = 0; r < 3; r++) profLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

                var lblProfileStatus = new Label
                {
                    AutoSize = true,
                    MaximumSize = new Size(maxHintW, 0),
                    Font = boldFont,
                    Margin = new Padding(0, 2, 0, 4)
                };
                var lblProfileHint = new Label
                {
                    Text = "Import a local profile.json (or Schema=1 OfficeProfile.ini) to enable your organisation's Brand Colours and style defaults. Changes apply immediately in this app.",
                    AutoSize = true,
                    MaximumSize = new Size(maxHintW, 0),
                    ForeColor = Color.FromArgb(0x47, 0x55, 0x69),
                    Margin = new Padding(0, 0, 0, 8)
                };

                var profButtons = new FlowLayoutPanel
                {
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    FlowDirection = FlowDirection.LeftToRight,
                    WrapContents = false,
                    Margin = Padding.Empty,
                    Padding = Padding.Empty
                };
                var btnImportProfile = new Button
                {
                    Text = "Import Brand Profile (.json)...",
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    Padding = new Padding(8, 3, 8, 3),
                    Margin = new Padding(0, 0, 8, 0)
                };
                var btnResetProfile = new Button
                {
                    Text = "Reset to Neutral",
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    Padding = new Padding(8, 3, 8, 3),
                    Margin = Padding.Empty
                };
                profButtons.Controls.AddRange(new Control[] { btnImportProfile, btnResetProfile });

                void RefreshProfileUi()
                {
                    if (activeProfile != null && activeProfile.HasBrandProfile)
                    {
                        string srcName = !string.IsNullOrEmpty(activeProfile.SourcePath)
                            ? Path.GetFileName(activeProfile.SourcePath)
                            : "profile.json";
                        lblProfileStatus.Text = $"Active: {activeProfile.Label} ({srcName})";
                        lblProfileStatus.ForeColor = Color.FromArgb(0x16, 0x65, 0x34);
                        btnResetProfile.Enabled = true;
                    }
                    else
                    {
                        lblProfileStatus.Text = "Active: Neutral Default (Brand Colour buttons hidden)";
                        lblProfileStatus.ForeColor = Color.FromArgb(0x33, 0x41, 0x55);
                        btnResetProfile.Enabled = false;
                    }
                }
                RefreshProfileUi();

                btnImportProfile.Click += (s, e) =>
                {
                    using (var ofd = new OpenFileDialog())
                    {
                        ofd.Title = "Import OKO Brand Profile (.json or .ini)";
                        ofd.Filter = "OKO Brand Profiles (*.json;*.ini)|*.json;*.ini|JSON Profiles (*.json)|*.json|INI Profiles (*.ini)|*.ini";
                        ofd.CheckFileExists = true;
                        ofd.DereferenceLinks = false;
                        ofd.Multiselect = false;
                        if (ofd.ShowDialog(form) != DialogResult.OK || string.IsNullOrWhiteSpace(ofd.FileName)) return;

                        ProfileImportResult imp = store.ImportProfileFile(ofd.FileName);
                        if (!imp.Success)
                        {
                            MessageBox.Show(form, imp.Message, "OKO — Import Brand Profile", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                        }
                        activeProfile = imp.Profile;
                        latestSettings = store.Load();
                        profileMutated = true;
                        RefreshProfileUi();
                        MessageBox.Show(form,
                            imp.Message + Environment.NewLine + Environment.NewLine +
                            "This Office window will update immediately. Reopen any other running Office apps to apply there too.",
                            "OKO — Brand Profile Imported", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                };

                btnResetProfile.Click += (s, e) =>
                {
                    DialogResult confirm = MessageBox.Show(
                        form,
                        "Remove your local brand profile and revert to OKO's Neutral Default palette?",
                        "OKO — Reset Brand Profile",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question);
                    if (confirm != DialogResult.Yes) return;

                    ProfileImportResult rst = store.ResetProfileToNeutral();
                    if (!rst.Success)
                    {
                        MessageBox.Show(form, rst.Message, "OKO — Reset Brand Profile", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    activeProfile = rst.Profile;
                    latestSettings = store.Load();
                    profileMutated = true;
                    RefreshProfileUi();
                };

                profLayout.Controls.Add(lblProfileStatus, 0, 0);
                profLayout.Controls.Add(lblProfileHint, 0, 1);
                profLayout.Controls.Add(profButtons, 0, 2);
                grpProfile.Controls.Add(profLayout);

                // ---- Section 2: Civil Time Zone ----
                var grpTz = new GroupBox
                {
                    Text = "Time Zone (Timestamps & Outlook Copy Details)",
                    Font = boldFont,
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    Dock = DockStyle.Fill,
                    Padding = new Padding(10, 6, 10, 10),
                    Margin = new Padding(0, 0, 0, 12)
                };
                var tzLayout = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    Font = baseFont,
                    ColumnCount = 2,
                    RowCount = 4,
                    Margin = Padding.Empty
                };
                tzLayout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                tzLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
                for (int r = 0; r < 4; r++) tzLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

                string localAutoLabel = TimeService.ResolveDisplayLabel(TimeZoneInfo.Local);
                bool initialAuto = string.IsNullOrWhiteSpace(latestSettings.TimeZoneId) ||
                                   string.Equals(latestSettings.TimeZoneId, TimeService.SystemTimeZoneToken, StringComparison.OrdinalIgnoreCase);

                var chkSystemTz = new CheckBox
                {
                    Text = $"Follow Windows system time zone (Automatic — currently {localAutoLabel})",
                    AutoSize = true,
                    Checked = initialAuto,
                    Margin = new Padding(0, 2, 0, 8)
                };

                var lblZone = new Label { Text = "Pinned zone:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 4, 8, 8) };
                var cmbZones = new ComboBox
                {
                    Dock = DockStyle.Fill,
                    MinimumSize = new Size(minInputW - (int)Math.Round(95 * dpiScale), 0),
                    DropDownStyle = ComboBoxStyle.DropDownList,
                    Margin = new Padding(0, 1, 0, 8)
                };

                var zones = new List<TimeZoneChoice>();
                int selectedZoneIdx = 0;
                string desiredZoneId = initialAuto ? TimeZoneInfo.Local.Id : latestSettings.TimeZoneId;
                foreach (TimeZoneInfo tz in TimeZoneInfo.GetSystemTimeZones())
                {
                    int idx = zones.Count;
                    zones.Add(new TimeZoneChoice { Id = tz.Id, Display = tz.DisplayName });
                    if (string.Equals(tz.Id, desiredZoneId, StringComparison.OrdinalIgnoreCase))
                    {
                        selectedZoneIdx = idx;
                    }
                }
                foreach (var z in zones) cmbZones.Items.Add(z);
                if (cmbZones.Items.Count > 0) cmbZones.SelectedIndex = selectedZoneIdx;

                var lblCustom = new Label { Text = "Short label:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 4, 8, 6) };
                var txtLabel = new TextBox
                {
                    Dock = DockStyle.Fill,
                    MaxLength = 24,
                    Text = latestSettings.TimeZoneLabel ?? string.Empty,
                    Margin = new Padding(0, 1, 0, 6)
                };

                var lblPreview = new Label
                {
                    AutoSize = true,
                    ForeColor = Color.FromArgb(0x1E, 0x3A, 0x5F),
                    Font = boldFont,
                    Margin = new Padding(0, 2, 0, 2)
                };

                void RefreshTzPreview()
                {
                    cmbZones.Enabled = !chkSystemTz.Checked;
                    string selId = chkSystemTz.Checked ? string.Empty : ((cmbZones.SelectedItem as TimeZoneChoice)?.Id ?? string.Empty);
                    TimeZoneInfo resolved = TimeService.ResolveTimeZone(selId);
                    string shortLbl = TimeService.ResolveDisplayLabel(resolved, txtLabel.Text);
                    lblPreview.Text = $"Ribbon button preview: Time ({shortLbl})   |   Leave short label blank for automatic name";
                }
                chkSystemTz.CheckedChanged += (s, e) => RefreshTzPreview();
                cmbZones.SelectedIndexChanged += (s, e) => RefreshTzPreview();
                txtLabel.TextChanged += (s, e) => RefreshTzPreview();
                RefreshTzPreview();

                tzLayout.Controls.Add(chkSystemTz, 0, 0);
                tzLayout.SetColumnSpan(chkSystemTz, 2);
                tzLayout.Controls.Add(lblZone, 0, 1);
                tzLayout.Controls.Add(cmbZones, 1, 1);
                tzLayout.Controls.Add(lblCustom, 0, 2);
                tzLayout.Controls.Add(txtLabel, 1, 2);
                tzLayout.Controls.Add(lblPreview, 0, 3);
                tzLayout.SetColumnSpan(lblPreview, 2);
                grpTz.Controls.Add(tzLayout);

                // ---- Bottom Action Bar ----
                var btnBar = new FlowLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    FlowDirection = FlowDirection.RightToLeft,
                    WrapContents = false,
                    Margin = Padding.Empty,
                    Padding = Padding.Empty
                };
                var btnClose = new Button
                {
                    Text = "Cancel",
                    DialogResult = DialogResult.Cancel,
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    Padding = new Padding(12, 3, 12, 3),
                    Margin = Padding.Empty
                };
                var btnSave = new Button
                {
                    Text = "Save & Apply",
                    AutoSize = true,
                    AutoSizeMode = AutoSizeMode.GrowAndShrink,
                    Padding = new Padding(14, 3, 14, 3),
                    Margin = new Padding(0, 0, 8, 0)
                };
                btnBar.Controls.Add(btnClose);
                btnBar.Controls.Add(btnSave);

                bool tzSaved = false;
                btnSave.Click += (s, e) =>
                {
                    string chosenId = chkSystemTz.Checked ? string.Empty : ((cmbZones.SelectedItem as TimeZoneChoice)?.Id ?? string.Empty);
                    string chosenLabel = (txtLabel.Text ?? string.Empty).Trim();
                    try
                    {
                        bool tzDiffers = !string.Equals(latestSettings.TimeZoneId ?? string.Empty, chosenId, StringComparison.OrdinalIgnoreCase) ||
                                         !string.Equals(latestSettings.TimeZoneLabel ?? string.Empty, chosenLabel, StringComparison.Ordinal);
                        latestSettings = store.SaveTimeZonePreference(chosenId, chosenLabel);
                        tzSaved = tzDiffers;
                        form.DialogResult = DialogResult.OK;
                        form.Close();
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(form, "Could not save time zone setting: " + ex.Message,
                            "OKO — Settings", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                };

                root.Controls.Add(grpProfile, 0, 0);
                root.Controls.Add(grpTz, 0, 1);
                root.Controls.Add(btnBar, 0, 2);

                form.AcceptButton = btnSave;
                form.CancelButton = btnClose;
                form.Controls.Add(root);
                form.AutoSize = true;
                form.AutoSizeMode = AutoSizeMode.GrowAndShrink;
                form.ResumeLayout(false);
                form.PerformLayout();
                form.ClientSize = root.PreferredSize;

                form.ShowDialog(owner);

                result.ProfileChanged = profileMutated;
                result.TimeZoneChanged = tzSaved;
                result.Changed = profileMutated || tzSaved;
                result.ActiveProfile = activeProfile;
                result.Settings = latestSettings;
                return result;
            }
        }
    }
}
