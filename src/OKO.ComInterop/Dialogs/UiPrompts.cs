using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using OKO.Core;
using OKO.Core.Excel;
using OKO.Core.Outlook;

namespace OKO.ComInterop.Dialogs
{
    public enum BasisPointsChoice
    {
        Cancel,
        ConvertRate,
        ConvertBpsToRate,
        DisplaySuffixOnly
    }

    public sealed class ConvertAmountsOptions
    {
        public bool Confirmed { get; set; }
        public AmountScaleUnit ScaleUnit { get; set; } = AmountScaleUnit.M;
        public int Decimals { get; set; } = 1;
        public bool IncludePlainGeneralNumbers { get; set; }
    }

    public sealed class SaveFolderChoice
    {
        public bool Cancelled { get; set; }
        public bool ResetToDownloads { get; set; }
        public string SelectedFolder { get; set; }
    }

    public sealed class ImportNamesChoice
    {
        public bool Cancelled { get; set; } = true;
        public WorkbookNameScanResult Scan { get; set; }
        public List<string> SelectedNames { get; set; } = new List<string>();
        public bool CopyCompanionSheets { get; set; }
        public bool SaveStandaloneToLibrary { get; set; }
    }

    public enum FinanceFormatPromptAction
    {
        Cancel = 0,
        NumberFormatsOnly = 1,
        FinanceStyles = 2,
        FormatSelectionOnly = 3
    }

    public sealed class FinanceFormatPromptResult
    {
        public FinanceFormatPromptAction Action { get; set; } = FinanceFormatPromptAction.Cancel;
        public bool RememberForFutureWorkbooks { get; set; }
    }

    /// <summary>
    /// Optional non-interactive automation hook used strictly by automated integration tests
    /// so modal dialogs can be exercised deterministically without manual clicks.
    /// </summary>
    public interface IUiAutomationHook
    {
        bool? Confirm(string title, string message);
        string PromptText(string title, string prompt, string defaultValue);
        ConvertAmountsOptions PromptConvertAmounts(bool showPlainGeneralOptIn);
        BasisPointsChoice PromptBasisPoints();
        List<string> PromptNamePicker(IReadOnlyList<DefinedNameSpec> names);
        SaveFolderChoice PromptSaveFolder(string currentFolder, string defaultDownloads);
        FinanceFormatPromptResult PromptFinanceFormatMode();
        void Notify(string level, string title, string message);
    }

    /// <summary>
    /// Clean, neutral WinForms dialogs shared across all four OKO desktop add-ins.
    /// </summary>
    public static class UiPrompts
    {
        public static IUiAutomationHook AutomationHook { get; set; }
        public static Func<ProfileConfig, WorkbookThemeColors, ModelStylesColorChoice> AutomationModelStylesColorHandler { get; set; }
        public static string LastNotification { get; private set; }

        /// <summary>
        /// True only when both headless automation AND an isolated temp OKO_DATA_DIR (under %TEMP%) are configured.
        /// Prevents a stray OKO_HEADLESS=1 environment variable from silently auto-approving destructive prompts
        /// or exposing COM test-harness hooks against a live user Office session.
        /// </summary>
        public static bool IsIsolatedTestSession
        {
            get
            {
                bool headless =
                    string.Equals(Environment.GetEnvironmentVariable("OKO_HEADLESS"), "1", StringComparison.Ordinal) ||
                    string.Equals(Environment.GetEnvironmentVariable("OKELY_OFFICE_HEADLESS"), "1", StringComparison.Ordinal);
                if (!headless) return false;
                string dataDir = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
                if (string.IsNullOrWhiteSpace(dataDir))
                {
                    dataDir = Environment.GetEnvironmentVariable("OKELY_OFFICE_DATA_DIR");
                }
                if (string.IsNullOrWhiteSpace(dataDir)) return false;
                try
                {
                    string fullData = Path.GetFullPath(dataDir).TrimEnd('\\') + "\\";
                    string fullTemp = Path.GetFullPath(Path.GetTempPath()).TrimEnd('\\') + "\\";
                    return fullData.Length > fullTemp.Length &&
                           fullData.StartsWith(fullTemp, StringComparison.OrdinalIgnoreCase);
                }
                catch
                {
                    return false;
                }
            }
        }

        public static bool IsHeadlessAutomation => IsIsolatedTestSession;

        private static System.Diagnostics.ProcessStartInfo BuildSafeExplorerLaunch(string path, bool selectFile)
        {
            string explorerExe = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "explorer.exe");
            string clean = (path ?? string.Empty).Replace("\"", string.Empty);
            if (!selectFile && clean.Length > 3)
            {
                clean = clean.TrimEnd('\\');
            }
            string args = selectFile ? "/select,\"" + clean + "\"" : "\"" + clean + "\"";
            return new System.Diagnostics.ProcessStartInfo(explorerExe, args) { UseShellExecute = false };
        }

        public static void ClearLastNotification() => LastNotification = null;

        public static void BeginDialogLayout(Form form, Font baseFont)
        {
            form.SuspendLayout();
            form.Font = baseFont;
        }

        public static void EndDialogLayout(Form form, Size clientSize)
        {
            form.ClientSize = clientSize;
            form.AutoScaleDimensions = new SizeF(7f, 15f);
            form.AutoScaleMode = AutoScaleMode.Font;
            form.ResumeLayout(false);
            form.PerformLayout();
        }

        public static void ShowInfo(string title, string message)
        {
            LastNotification = $"[INFO] {title}: {message}";
            if (AutomationHook != null)
            {
                AutomationHook.Notify("INFO", title, message);
                return;
            }
            if (IsHeadlessAutomation) return;
            MessageBox.Show(message, title, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        public static void ShowWarning(string title, string message)
        {
            LastNotification = $"[WARN] {title}: {message}";
            if (AutomationHook != null)
            {
                AutomationHook.Notify("WARN", title, message);
                return;
            }
            if (IsHeadlessAutomation) return;
            MessageBox.Show(message, title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        public static void ShowExportResult(string title, string report, string folder, string singleFile)
        {
            if (AutomationHook != null || IsHeadlessAutomation) { ShowInfo(title, report); return; }
            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var form = new Form { Text = title, StartPosition = FormStartPosition.CenterScreen, MinimizeBox = false, MinimumSize = new Size(460, 240) })
            using (var text = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Both, Dock = DockStyle.Fill, Text = report })
            using (var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 44, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(8, 6, 8, 6) })
            using (var close = new Button { Text = "Close", DialogResult = DialogResult.OK, Width = 88, Height = 28 })
            using (var explore = new Button { Text = "Show in Explorer", Width = 128, Height = 28 })
            {
                BeginDialogLayout(form, baseFont);
                explore.Click += (sender, args) =>
                {
                    try
                    {
                        ExportLocationTarget target = ExportLocationTarget.Resolve(folder, singleFile);
                        var start = BuildSafeExplorerLaunch(target.Path, target.SelectFile);
                        using (System.Diagnostics.Process.Start(start)) { }
                    }
                    catch (Exception ex) { ShowError("OKO - Export Location", ex.Message); }
                };
                buttons.Controls.Add(close); buttons.Controls.Add(explore);
                form.Controls.Add(text); form.Controls.Add(buttons); form.AcceptButton = close; form.CancelButton = close;
                EndDialogLayout(form, new Size(704, 360));
                form.ShowDialog();
            }
        }

        public static void ShowError(string title, string message)
        {
            OkoDiagnostics.LogWarning(title ?? "UiPrompts.ShowError", message);
            LastNotification = $"[ERROR] {title}: {message}";
            if (AutomationHook != null)
            {
                AutomationHook.Notify("ERROR", title, message);
                return;
            }
            if (IsHeadlessAutomation) return;
            MessageBox.Show(message, title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        public static bool ShowConfirm(string title, string message, bool isWarning = true)
        {
            LastNotification = $"[CONFIRM] {title}: {message}";
            if (AutomationHook != null)
            {
                bool? hookResult = AutomationHook.Confirm(title, message);
                if (hookResult.HasValue) return hookResult.Value;
            }
            if (IsHeadlessAutomation) return true;
            DialogResult res = MessageBox.Show(
                message,
                title,
                MessageBoxButtons.OKCancel,
                isWarning ? MessageBoxIcon.Warning : MessageBoxIcon.Question,
                MessageBoxDefaultButton.Button2);
            return res == DialogResult.OK;
        }

        public static void ShowBuildInfo(string title, string buildInfoText, string hostName)
        {
            LastNotification = $"[INSPECT] {title}: {buildInfoText}";
            if (AutomationHook != null)
            {
                AutomationHook.Notify("INSPECT", title, buildInfoText);
                return;
            }
            if (IsHeadlessAutomation) return;

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var monoFont = new Font("Consolas", 9.5f))
            using (var form = new Form())
            {
                BeginDialogLayout(form, baseFont);
                form.Text = title;
                form.StartPosition = FormStartPosition.CenterScreen;
                form.MinimizeBox = false;
                form.MinimumSize = new Size(460, 280);

                var box = new TextBox
                {
                    Multiline = true,
                    ReadOnly = true,
                    ScrollBars = ScrollBars.Both,
                    WordWrap = false,
                    Font = monoFont,
                    Dock = DockStyle.Fill,
                    Text = buildInfoText
                };

                var btnPanel = new FlowLayoutPanel
                {
                    Dock = DockStyle.Bottom,
                    FlowDirection = FlowDirection.RightToLeft,
                    Height = 44,
                    Padding = new Padding(8, 6, 8, 6)
                };
                var okBtn = new Button { Text = "Close", DialogResult = DialogResult.OK, Width = 88, Height = 28 };
                var copyBtn = new Button { Text = "Copy Info", Width = 92, Height = 28 };
                copyBtn.Click += (s, e) => ClipboardHelper.TrySetUnicodeText(buildInfoText, out _);
                var copyDiagBtn = new Button { Text = "Copy Diagnostics", Width = 128, Height = 28 };
                copyDiagBtn.Click += (s, e) =>
                {
                    string report = buildInfoText + Environment.NewLine + Environment.NewLine + OkoDiagnostics.FormatReport(hostName);
                    if (ClipboardHelper.TrySetUnicodeText(report, out _))
                    {
                        MessageBox.Show(form, "Copied build info and in-memory session diagnostics to the clipboard (zero files written).",
                            title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                };

                btnPanel.Controls.Add(okBtn);
                btnPanel.Controls.Add(copyBtn);
                btnPanel.Controls.Add(copyDiagBtn);
                form.Controls.Add(box);
                form.Controls.Add(btnPanel);
                form.AcceptButton = okBtn;
                form.CancelButton = okBtn;
                EndDialogLayout(form, new Size(580, 400));
                form.ShowDialog();
            }
        }

        public static void ShowInspectReport(string title, string reportText)
        {
            LastNotification = $"[INSPECT] {title}: {reportText}";
            if (AutomationHook != null)
            {
                AutomationHook.Notify("INSPECT", title, reportText);
                return;
            }
            if (IsHeadlessAutomation) return;

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var monoFont = new Font("Consolas", 9.5f))
            using (var form = new Form())
            {
                BeginDialogLayout(form, baseFont);
                form.Text = title;
                form.StartPosition = FormStartPosition.CenterScreen;
                form.MinimizeBox = false;
                form.MinimumSize = new Size(420, 260);

                var box = new TextBox
                {
                    Multiline = true,
                    ReadOnly = true,
                    ScrollBars = ScrollBars.Both,
                    WordWrap = false,
                    Font = monoFont,
                    Dock = DockStyle.Fill,
                    Text = reportText
                };

                var btnPanel = new FlowLayoutPanel
                {
                    Dock = DockStyle.Bottom,
                    FlowDirection = FlowDirection.RightToLeft,
                    Height = 44,
                    Padding = new Padding(8, 6, 8, 6)
                };
                var okBtn = new Button { Text = "Close", DialogResult = DialogResult.OK, Width = 88, Height = 28 };
                var copyBtn = new Button { Text = "Copy", Width = 88, Height = 28 };
                copyBtn.Click += (s, e) => ClipboardHelper.TrySetUnicodeText(reportText, out _);

                btnPanel.Controls.Add(okBtn);
                btnPanel.Controls.Add(copyBtn);
                form.Controls.Add(box);
                form.Controls.Add(btnPanel);
                form.AcceptButton = okBtn;
                form.CancelButton = okBtn;
                EndDialogLayout(form, new Size(560, 400));
                form.ShowDialog();
            }
        }

        public static string PromptTextInput(string title, string prompt, string defaultValue = "")
        {
            if (AutomationHook != null)
            {
                return AutomationHook.PromptText(title, prompt, defaultValue);
            }
            if (IsHeadlessAutomation) return null;

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var form = new Form())
            {
                BeginDialogLayout(form, baseFont);
                form.Text = title;
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.StartPosition = FormStartPosition.CenterScreen;
                form.MaximizeBox = false;
                form.MinimizeBox = false;

                var lbl = new Label { Text = prompt, Left = 14, Top = 14, Width = 392, Height = 38 };
                var txt = new TextBox { Text = defaultValue ?? string.Empty, Left = 14, Top = 56, Width = 392 };
                var ok = new Button { Text = "OK", Left = 240, Top = 96, Width = 78, Height = 28, DialogResult = DialogResult.OK };
                var cancel = new Button { Text = "Cancel", Left = 328, Top = 96, Width = 78, Height = 28, DialogResult = DialogResult.Cancel };

                form.Controls.AddRange(new Control[] { lbl, txt, ok, cancel });
                form.AcceptButton = ok;
                form.CancelButton = cancel;
                EndDialogLayout(form, new Size(420, 140));

                return form.ShowDialog() == DialogResult.OK ? txt.Text : null;
            }
        }

        public static bool ShowPreviewConfirm(string title, string summaryText, string detailText)
        {
            LastNotification = $"[PREVIEW] {title}: {summaryText}";
            if (AutomationHook != null)
            {
                bool? hookResult = AutomationHook.Confirm(title, summaryText + Environment.NewLine + detailText);
                if (hookResult.HasValue) return hookResult.Value;
            }
            if (IsHeadlessAutomation) return true;

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var monoFont = new Font("Consolas", 9.0f))
            using (var form = new Form())
            {
                BeginDialogLayout(form, baseFont);
                form.Text = title;
                form.StartPosition = FormStartPosition.CenterScreen;
                form.MinimizeBox = false;
                form.MinimumSize = new Size(460, 280);

                var lbl = new Label
                {
                    Text = summaryText,
                    Dock = DockStyle.Top,
                    Height = 60,
                    Padding = new Padding(10, 8, 10, 4)
                };
                var box = new TextBox
                {
                    Multiline = true,
                    ReadOnly = true,
                    ScrollBars = ScrollBars.Both,
                    WordWrap = false,
                    Font = monoFont,
                    Dock = DockStyle.Fill,
                    Text = detailText
                };
                var btnPanel = new FlowLayoutPanel
                {
                    Dock = DockStyle.Bottom,
                    FlowDirection = FlowDirection.RightToLeft,
                    Height = 44,
                    Padding = new Padding(8, 6, 8, 6)
                };
                var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, Width = 92, Height = 28 };
                var apply = new Button { Text = "Apply", DialogResult = DialogResult.OK, Width = 92, Height = 28 };

                btnPanel.Controls.Add(cancel);
                btnPanel.Controls.Add(apply);
                form.Controls.Add(box);
                form.Controls.Add(lbl);
                form.Controls.Add(btnPanel);
                form.AcceptButton = apply;
                form.CancelButton = cancel;
                EndDialogLayout(form, new Size(600, 420));

                return form.ShowDialog() == DialogResult.OK;
            }
        }

        public static ConvertAmountsOptions PromptConvertAmounts(bool showPlainGeneralOptIn)
        {
            if (AutomationHook != null)
            {
                return AutomationHook.PromptConvertAmounts(showPlainGeneralOptIn) ?? new ConvertAmountsOptions { Confirmed = false };
            }
            if (IsHeadlessAutomation) return new ConvertAmountsOptions { Confirmed = false };

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var form = new Form())
            {
                BeginDialogLayout(form, baseFont);
                form.Text = "OKO - Convert Amounts";
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.StartPosition = FormStartPosition.CenterScreen;
                form.MaximizeBox = false;
                form.MinimizeBox = false;

                var lblScale = new Label { Text = "Scale unit (lowercase suffix):", Left = 14, Top = 16, Width = 180 };
                var cmbScale = new ComboBox { Left = 200, Top = 14, Width = 180, DropDownStyle = ComboBoxStyle.DropDownList };
                cmbScale.Items.AddRange(new object[] { "K (thousands)", "M (millions)", "B (billions)", "T (trillions)" });
                cmbScale.SelectedIndex = 1;

                var lblDec = new Label { Text = "Decimal places (0 to 6):", Left = 14, Top = 54, Width = 180 };
                var numDec = new NumericUpDown { Left = 200, Top = 52, Width = 80, Minimum = 0, Maximum = 6, Value = 1 };

                CheckBox chkGeneral = null;
                if (showPlainGeneralOptIn)
                {
                    chkGeneral = new CheckBox
                    {
                        Text = "One-use opt-in: also convert plain General-format numbers",
                        Left = 14,
                        Top = 94,
                        Width = 370,
                        Checked = false
                    };
                    form.Controls.Add(chkGeneral);
                }

                int btnTop = showPlainGeneralOptIn ? 158 : 124;
                var ok = new Button { Text = "Preview...", Left = 210, Top = btnTop, Width = 82, Height = 28, DialogResult = DialogResult.OK };
                var cancel = new Button { Text = "Cancel", Left = 300, Top = btnTop, Width = 82, Height = 28, DialogResult = DialogResult.Cancel };

                form.Controls.AddRange(new Control[] { lblScale, cmbScale, lblDec, numDec, ok, cancel });
                form.AcceptButton = ok;
                form.CancelButton = cancel;
                EndDialogLayout(form, new Size(400, showPlainGeneralOptIn ? 204 : 170));

                if (form.ShowDialog() != DialogResult.OK)
                {
                    return new ConvertAmountsOptions { Confirmed = false };
                }

                return new ConvertAmountsOptions
                {
                    Confirmed = true,
                    ScaleUnit = (AmountScaleUnit)cmbScale.SelectedIndex,
                    Decimals = (int)numDec.Value,
                    IncludePlainGeneralNumbers = chkGeneral != null && chkGeneral.Checked
                };
            }
        }

        public static BasisPointsChoice PromptBasisPoints()
        {
            if (AutomationHook != null)
            {
                return AutomationHook.PromptBasisPoints();
            }
            if (IsHeadlessAutomation) return BasisPointsChoice.Cancel;

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var form = new Form())
            {
                BeginDialogLayout(form, baseFont);
                form.Text = "OKO - Basis Points";
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.StartPosition = FormStartPosition.CenterScreen;
                form.MaximizeBox = false;
                form.MinimizeBox = false;

                var lbl = new Label
                {
                    Text = "Choose how to format or convert the selected values as basis points:\n\n" +
                           "- Rate -> bps: multiplies eligible decimal rates/formulas by 10,000 (_BasisPoint).\n" +
                           "- bps -> Rate: divides eligible bps values/formulas by 10,000 (_BasisPoint).\n" +
                           "- Display suffix only: preserves existing values and formulas and displays 'bps'.",
                    Left = 14,
                    Top = 14,
                    Width = 492,
                    Height = 114
                };

                BasisPointsChoice choice = BasisPointsChoice.Cancel;
                var btnToBps = new Button { Text = "Rate -> bps", Left = 14, Top = 146, Width = 108, Height = 30 };
                var btnToRate = new Button { Text = "bps -> Rate", Left = 130, Top = 146, Width = 108, Height = 30 };
                var btnDisplay = new Button { Text = "Display suffix only", Left = 246, Top = 146, Width = 144, Height = 30 };
                var btnCancel = new Button { Text = "Cancel", Left = 422, Top = 146, Width = 84, Height = 30, DialogResult = DialogResult.Cancel };

                btnToBps.Click += (s, e) => { choice = BasisPointsChoice.ConvertRate; form.DialogResult = DialogResult.OK; form.Close(); };
                btnToRate.Click += (s, e) => { choice = BasisPointsChoice.ConvertBpsToRate; form.DialogResult = DialogResult.OK; form.Close(); };
                btnDisplay.Click += (s, e) => { choice = BasisPointsChoice.DisplaySuffixOnly; form.DialogResult = DialogResult.OK; form.Close(); };

                form.Controls.AddRange(new Control[] { lbl, btnToBps, btnToRate, btnDisplay, btnCancel });
                form.CancelButton = btnCancel;
                EndDialogLayout(form, new Size(520, 194));
                form.ShowDialog();
                return choice;
            }
        }

        public static ModelStylesColorChoice PromptModelStylesColorSource(ProfileConfig profile, WorkbookThemeColors workbookTheme)
        {
            if (AutomationModelStylesColorHandler != null)
            {
                return AutomationModelStylesColorHandler(profile, workbookTheme);
            }
            if (AutomationHook != null || IsHeadlessAutomation)
            {
                return ModelStylesColorChoice.OverwriteWorkbookTheme;
            }

            ProfileConfig effectiveProfile = profile ?? ProfileConfig.CreateDefault();
            WorkbookThemeColors okoTheme = WorkbookThemeColors.FromProfile(effectiveProfile);
            string profileDesc = effectiveProfile.HasBrandProfile && !string.IsNullOrWhiteSpace(effectiveProfile.Label)
                ? effectiveProfile.Label
                : "OKO Neutral Default";
            bool hasWbTheme = workbookTheme != null;

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var boldFont = new Font(baseFont, FontStyle.Bold))
            using (var smallFont = new Font(baseFont.FontFamily, Math.Max(7.5f, baseFont.SizeInPoints - 0.75f)))
            using (var form = new Form())
            {
                BeginDialogLayout(form, baseFont);
                form.Text = "OKO - Model Styles Colour Source";
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.StartPosition = FormStartPosition.CenterScreen;
                form.MaximizeBox = false;
                form.MinimizeBox = false;

                var lblIntro = new Label
                {
                    Text = "Choose which colours to use when installing OKO Financial Model Styles (27 _* styles + 15 built-in Excel styles):",
                    Font = boldFont,
                    Left = 16,
                    Top = 14,
                    Width = 578,
                    Height = 20
                };

                var grpPreview = new GroupBox
                {
                    Text = "Colour Preview (Page Layout -> Colors)",
                    Left = 16,
                    Top = 42,
                    Width = 578,
                    Height = 112
                };

                var lblOkoSwatches = new Label
                {
                    Text = $"OKO Profile ({profileDesc}):",
                    Left = 12,
                    Top = 24,
                    Width = 225,
                    Height = 22,
                    AutoEllipsis = true
                };
                var pnlOkoSwatches = BuildThemeSwatchStrip(okoTheme.ToSlotArray(), 242, 22);

                var lblWbSwatches = new Label
                {
                    Text = hasWbTheme ? "This Workbook (Page Layout -> Colors):" : "This Workbook (theme unavailable):",
                    Left = 12,
                    Top = 64,
                    Width = 225,
                    Height = 22,
                    AutoEllipsis = true
                };
                Control wbPreviewControl = hasWbTheme
                    ? (Control)BuildThemeSwatchStrip(workbookTheme.ToSlotArray(), 242, 62)
                    : new Label
                    {
                        Text = "Could not read this workbook's theme colour scheme.",
                        ForeColor = Color.DimGray,
                        Font = smallFont,
                        Left = 242,
                        Top = 65,
                        Width = 320,
                        Height = 20
                    };

                var lblSwatchCaption = new Label
                {
                    Text = "Slots shown: Dark 1, Light 1, Dark 2, Light 2, Accents 1–6, Hyperlink, Followed Link",
                    ForeColor = Color.DimGray,
                    Font = smallFont,
                    Left = 12,
                    Top = 90,
                    Width = 554,
                    Height = 16
                };

                grpPreview.Controls.AddRange(new Control[]
                {
                    lblOkoSwatches, pnlOkoSwatches, lblWbSwatches, wbPreviewControl, lblSwatchCaption
                });

                var radOverwrite = new RadioButton
                {
                    Text = $"Overwrite workbook colours (Page Layout -> Colors) with {profileDesc}",
                    Font = boldFont,
                    Left = 18,
                    Top = 168,
                    Width = 574,
                    Height = 22,
                    Checked = true
                };
                var lblOverwriteDesc = new Label
                {
                    Text = "Updates this workbook's Page Layout -> Colors theme and applies OKO profile colours to all model styles. A restore backup is saved automatically.",
                    ForeColor = Color.DimGray,
                    Font = smallFont,
                    Left = 36,
                    Top = 190,
                    Width = 552,
                    Height = 28
                };

                var radAdopt = new RadioButton
                {
                    Text = "Adopt this workbook's existing colours instead of OKO profile colours",
                    Font = boldFont,
                    Left = 18,
                    Top = 226,
                    Width = 574,
                    Height = 22,
                    Enabled = hasWbTheme
                };
                var lblAdoptDesc = new Label
                {
                    Text = "Leaves Page Layout -> Colors untouched and builds Headings, Table, Output/Export, Borders & Accents from this workbook's theme (keeping Good/Bad/Neutral/Input/Links readable).",
                    ForeColor = Color.DimGray,
                    Font = smallFont,
                    Left = 36,
                    Top = 248,
                    Width = 552,
                    Height = 32
                };

                var radStylesOnly = new RadioButton
                {
                    Text = $"Apply {profileDesc} to model styles only (leave Page Layout -> Colors unchanged)",
                    Font = boldFont,
                    Left = 18,
                    Top = 288,
                    Width = 574,
                    Height = 22
                };
                var lblStylesOnlyDesc = new Label
                {
                    Text = "Applies OKO profile colours to the 27 _* model styles and 15 built-in model styles without modifying the workbook's Page Layout -> Colors theme.",
                    ForeColor = Color.DimGray,
                    Font = smallFont,
                    Left = 36,
                    Top = 310,
                    Width = 552,
                    Height = 28
                };

                var btnInstall = new Button { Text = "Install Model Styles", Left = 374, Top = 360, Width = 132, Height = 32, DialogResult = DialogResult.OK };
                var btnCancel = new Button { Text = "Cancel", Left = 512, Top = 360, Width = 82, Height = 32, DialogResult = DialogResult.Cancel };

                form.Controls.AddRange(new Control[]
                {
                    lblIntro, grpPreview,
                    radOverwrite, lblOverwriteDesc,
                    radAdopt, lblAdoptDesc,
                    radStylesOnly, lblStylesOnlyDesc,
                    btnInstall, btnCancel
                });
                form.AcceptButton = btnInstall;
                form.CancelButton = btnCancel;
                EndDialogLayout(form, new Size(610, 412));

                if (form.ShowDialog() != DialogResult.OK)
                {
                    return ModelStylesColorChoice.Cancel;
                }
                if (radAdopt.Checked && hasWbTheme) return ModelStylesColorChoice.AdoptWorkbookColors;
                if (radStylesOnly.Checked) return ModelStylesColorChoice.OkoProfileStylesOnly;
                return ModelStylesColorChoice.OverwriteWorkbookTheme;
            }
        }

        private static Panel BuildThemeSwatchStrip(Color[] colors, int left, int top)
        {
            var panel = new Panel
            {
                Left = left,
                Top = top,
                Width = 322,
                Height = 24
            };
            int x = 0;
            for (int i = 0; i < colors.Length && i < 12; i++)
            {
                var tile = new Panel
                {
                    Left = x,
                    Top = 1,
                    Width = 22,
                    Height = 20,
                    BackColor = colors[i],
                    BorderStyle = BorderStyle.FixedSingle
                };
                panel.Controls.Add(tile);
                x += 26;
            }
            return panel;
        }

        public static FinanceFormatPromptResult PromptFinanceFormatMode()
        {
            if (AutomationHook != null)
            {
                return AutomationHook.PromptFinanceFormatMode() ?? new FinanceFormatPromptResult { Action = FinanceFormatPromptAction.Cancel };
            }
            if (IsHeadlessAutomation)
            {
                return new FinanceFormatPromptResult
                {
                    Action = FinanceFormatPromptAction.FormatSelectionOnly,
                    RememberForFutureWorkbooks = false
                };
            }

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var boldFont = new Font(baseFont, FontStyle.Bold))
            using (var smallFont = new Font(baseFont.FontFamily, Math.Max(7.5f, baseFont.SizeInPoints - 0.75f)))
            using (var form = new Form())
            {
                BeginDialogLayout(form, baseFont);
                form.Text = "OKO - Finance Formats Setup";
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.StartPosition = FormStartPosition.CenterScreen;
                form.MaximizeBox = false;
                form.MinimizeBox = false;

                var lblIntro = new Label
                {
                    Text = "Choose how OKO Formats should prepare this workbook:",
                    Font = boldFont,
                    Left = 16,
                    Top = 14,
                    Width = 554,
                    Height = 22
                };

                var radSilent = new RadioButton
                {
                    Text = "Number Formats Only (Ctrl+1) — Recommended",
                    Font = boldFont,
                    Left = 18,
                    Top = 44,
                    Width = 550,
                    Height = 22,
                    Checked = true
                };
                int silentCount = OKO.Core.Excel.FinanceStyleCatalog.BuildDistinctNumberFormats().Count;
                var lblSilentDesc = new Label
                {
                    Text = $"Registers {silentCount} custom finance number formats into Format Cells (Ctrl+1 -> Custom) for this session without adding Cell Styles or changing workbook palette colours.",
                    ForeColor = Color.DimGray,
                    Font = smallFont,
                    Left = 36,
                    Top = 66,
                    Width = 532,
                    Height = 30
                };

                var radStyles = new RadioButton
                {
                    Text = "Finance Styles (__*)",
                    Font = boldFont,
                    Left = 18,
                    Top = 104,
                    Width = 550,
                    Height = 22
                };
                var lblStylesDesc = new Label
                {
                    Text = "Adds all 26 __ number-format-only styles to the Cell Styles gallery without changing workbook palette colours.",
                    ForeColor = Color.DimGray,
                    Font = smallFont,
                    Left = 36,
                    Top = 126,
                    Width = 532,
                    Height = 28
                };

                var radSkip = new RadioButton
                {
                    Text = "Format Selection Only",
                    Font = boldFont,
                    Left = 18,
                    Top = 162,
                    Width = 550,
                    Height = 22
                };
                var lblSkipDesc = new Label
                {
                    Text = "Formats only the current selection without pre-loading custom formats or styles.",
                    ForeColor = Color.DimGray,
                    Font = smallFont,
                    Left = 36,
                    Top = 184,
                    Width = 532,
                    Height = 22
                };

                var sep = new Label
                {
                    BorderStyle = BorderStyle.Fixed3D,
                    Left = 16,
                    Top = 216,
                    Width = 554,
                    Height = 2
                };

                var chkRemember = new CheckBox
                {
                    Text = "Remember my choice for future workbooks",
                    Left = 16,
                    Top = 228,
                    Width = 360,
                    Height = 22,
                    Checked = false
                };

                var btnApply = new Button { Text = "Apply", Left = 388, Top = 264, Width = 92, Height = 30, DialogResult = DialogResult.OK };
                var btnCancel = new Button { Text = "Cancel", Left = 486, Top = 264, Width = 84, Height = 30, DialogResult = DialogResult.Cancel };

                form.Controls.AddRange(new Control[]
                {
                    lblIntro,
                    radSilent, lblSilentDesc,
                    radStyles, lblStylesDesc,
                    radSkip, lblSkipDesc,
                    sep, chkRemember,
                    btnApply, btnCancel
                });
                form.AcceptButton = btnApply;
                form.CancelButton = btnCancel;
                EndDialogLayout(form, new Size(586, 310));

                if (form.ShowDialog() != DialogResult.OK)
                {
                    return new FinanceFormatPromptResult { Action = FinanceFormatPromptAction.Cancel };
                }

                FinanceFormatPromptAction chosenAction = radStyles.Checked
                    ? FinanceFormatPromptAction.FinanceStyles
                    : radSkip.Checked
                        ? FinanceFormatPromptAction.FormatSelectionOnly
                        : FinanceFormatPromptAction.NumberFormatsOnly;

                return new FinanceFormatPromptResult
                {
                    Action = chosenAction,
                    RememberForFutureWorkbooks = chkRemember.Checked
                };
            }
        }

        public static List<string> PromptNamePicker(IReadOnlyList<DefinedNameSpec> names, ISet<string> alreadyInstalledNames = null)
        {
            if (AutomationHook != null)
            {
                return AutomationHook.PromptNamePicker(names);
            }
            if (IsHeadlessAutomation) return null;

            // Compute dependencies locked in because dependent analysis functions are already installed in the workbook
            var lockedByInstalled = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (alreadyInstalledNames != null && alreadyInstalledNames.Count > 0)
            {
                foreach (string installed in alreadyInstalledNames)
                {
                    DefinedNameSpec spec = names.FirstOrDefault(n => string.Equals(n.Name, installed, StringComparison.OrdinalIgnoreCase))
                        ?? DefinedNameCatalog.FindByName(installed);
                    if (spec == null) continue;
                    foreach (string dep in spec.Dependencies)
                    {
                        lockedByInstalled.Add(dep);
                    }
                }
            }

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var form = new Form())
            {
                BeginDialogLayout(form, baseFont);
                form.Text = $"OKO - Add Workbook Defined Names ({names.Count})";
                form.StartPosition = FormStartPosition.CenterScreen;
                form.MinimizeBox = false;
                form.MinimumSize = new Size(480, 320);

                var statusLabel = new Label
                {
                    Text = lockedByInstalled.Count > 0
                        ? $"Select names to install at workbook scope. Required by existing workbook names: {string.Join(", ", lockedByInstalled)}."
                        : "Select names to install at workbook scope. Required dependencies are kept checked automatically.",
                    Dock = DockStyle.Top,
                    Height = 38,
                    Padding = new Padding(10, 8, 10, 4)
                };

                var list = new CheckedListBox
                {
                    Dock = DockStyle.Fill,
                    CheckOnClick = true
                };
                for (int i = 0; i < names.Count; i++)
                {
                    string prefixTag = names[i].IsImportedCustom ? "[Imported] " : string.Empty;
                    string depText = names[i].Dependencies.Length > 0
                        ? $" [requires: {string.Join(", ", names[i].Dependencies)}]"
                        : string.Empty;
                    list.Items.Add($"{prefixTag}{names[i].Name} — {names[i].Description}{depText}", true);
                }

                bool suppressEvents = false;
                list.ItemCheck += (s, e) =>
                {
                    if (suppressEvents) return;
                    string toggledName = names[e.Index].Name;
                    var currentSelected = new List<string>();
                    for (int i = 0; i < names.Count; i++)
                    {
                        bool willBeChecked = i == e.Index ? (e.NewValue == CheckState.Checked) : list.GetItemChecked(i);
                        if (willBeChecked) currentSelected.Add(names[i].Name);
                    }

                    if (e.NewValue == CheckState.Checked)
                    {
                        // Auto-select dependencies
                        var required = DefinedNameCatalog.ResolveInstallOrder(new[] { toggledName }, names)
                            .Select(x => x.Name)
                            .ToList();
                        suppressEvents = true;
                        for (int i = 0; i < names.Count; i++)
                        {
                            if (required.Contains(names[i].Name, StringComparer.OrdinalIgnoreCase))
                            {
                                list.SetItemChecked(i, true);
                            }
                        }
                        suppressEvents = false;
                        statusLabel.Text = $"Selected {toggledName} and its required dependencies.";
                    }
                    else
                    {
                        // Block unchecking if another checked item or already-installed workbook name depends on this one
                        var dependents = DefinedNameCatalog.FindSelectedDependents(toggledName, currentSelected, names);
                        if (dependents.Count > 0)
                        {
                            e.NewValue = CheckState.Checked;
                            statusLabel.Text = $"Cannot clear '{toggledName}' while required by: {string.Join(", ", dependents)}.";
                        }
                        else if (lockedByInstalled.Contains(toggledName))
                        {
                            e.NewValue = CheckState.Checked;
                            statusLabel.Text = $"'{toggledName}' stays selected because an already-installed analysis function requires it.";
                        }
                    }
                };

                var bottomPanel = new FlowLayoutPanel
                {
                    Dock = DockStyle.Bottom,
                    Height = 44,
                    Padding = new Padding(8, 6, 8, 6)
                };

                var btnAll = new Button { Text = "Select All", Width = 90, Height = 28 };
                var btnNone = new Button { Text = "Select None", Width = 96, Height = 28 };
                var btnApply = new Button { Text = "Apply", Width = 88, Height = 28, DialogResult = DialogResult.OK };
                var btnCancel = new Button { Text = "Cancel", Width = 88, Height = 28, DialogResult = DialogResult.Cancel };

                btnAll.Click += (s, e) =>
                {
                    suppressEvents = true;
                    for (int i = 0; i < list.Items.Count; i++) list.SetItemChecked(i, true);
                    suppressEvents = false;
                    statusLabel.Text = $"All {names.Count} names selected.";
                };
                btnNone.Click += (s, e) =>
                {
                    suppressEvents = true;
                    for (int i = 0; i < list.Items.Count; i++)
                    {
                        list.SetItemChecked(i, lockedByInstalled.Contains(names[i].Name));
                    }
                    suppressEvents = false;
                    statusLabel.Text = lockedByInstalled.Count > 0
                        ? $"Cleared optional names; retained required dependencies ({string.Join(", ", lockedByInstalled)})."
                        : "No names selected.";
                };

                bottomPanel.Controls.AddRange(new Control[] { btnAll, btnNone, btnApply, btnCancel });
                form.Controls.Add(list);
                form.Controls.Add(statusLabel);
                form.Controls.Add(bottomPanel);
                form.AcceptButton = btnApply;
                form.CancelButton = btnCancel;
                EndDialogLayout(form, new Size(640, 488));

                if (form.ShowDialog() != DialogResult.OK)
                {
                    return null;
                }

                var selected = new List<string>();
                for (int i = 0; i < names.Count; i++)
                {
                    if (list.GetItemChecked(i)) selected.Add(names[i].Name);
                }
                return selected;
            }
        }

        public static ImportNamesChoice PromptImportNames(IList<Tuple<string, string>> openWorkbookSources)
        {
            if (AutomationHook != null || IsHeadlessAutomation)
            {
                return new ImportNamesChoice { Cancelled = true };
            }

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var form = new Form())
            {
                BeginDialogLayout(form, baseFont);
                form.Text = "OKO - Import Workbook Names & LAMBDAs";
                form.StartPosition = FormStartPosition.CenterScreen;
                form.MinimizeBox = false;
                form.MinimumSize = new Size(560, 420);

                var topPanel = new Panel { Dock = DockStyle.Top, Height = 72, Padding = new Padding(10, 8, 10, 4) };
                var lblSource = new Label { Text = "Source workbook (.xlsx / .xlsm):", Left = 10, Top = 10, Width = 200, Height = 20 };
                var cmbSource = new ComboBox { Left = 10, Top = 34, Width = 470, DropDownStyle = ComboBoxStyle.DropDownList, Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right };
                var btnBrowse = new Button { Text = "Browse...", Left = 488, Top = 32, Width = 92, Height = 26, Anchor = AnchorStyles.Top | AnchorStyles.Right };
                topPanel.Controls.AddRange(new Control[] { lblSource, cmbSource, btnBrowse });

                var sourcePaths = new List<string>();
                if (openWorkbookSources != null)
                {
                    foreach (var src in openWorkbookSources)
                    {
                        sourcePaths.Add(src.Item2);
                        cmbSource.Items.Add($"[Open] {src.Item1}");
                    }
                }

                var statusLabel = new Label
                {
                    Text = sourcePaths.Count > 0
                        ? "Select an open workbook above or click Browse... to scan a downloaded .xlsx / .xlsm workbook."
                        : "Click Browse... to select a downloaded .xlsx / .xlsm workbook containing LAMBDAs or Defined Names.",
                    Dock = DockStyle.Top,
                    Height = 36,
                    Padding = new Padding(10, 4, 10, 4)
                };

                var list = new CheckedListBox { Dock = DockStyle.Fill, CheckOnClick = true };

                var optPanel = new Panel { Dock = DockStyle.Bottom, Height = 58, Padding = new Padding(10, 4, 10, 4) };
                var chkCopySheets = new CheckBox
                {
                    Text = "Copy companion explanatory sheet(s) if missing from active workbook",
                    Left = 10,
                    Top = 6,
                    Width = 560,
                    Height = 22,
                    Checked = true
                };
                var chkSaveLibrary = new CheckBox
                {
                    Text = "Also save standalone LAMBDAs to my OKO Add Names library (for future workbooks)",
                    Left = 10,
                    Top = 30,
                    Width = 560,
                    Height = 22,
                    Checked = false
                };
                optPanel.Controls.AddRange(new Control[] { chkCopySheets, chkSaveLibrary });

                var bottomPanel = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 44, Padding = new Padding(8, 6, 8, 6) };
                var btnAll = new Button { Text = "Select All", Width = 88, Height = 28 };
                var btnNone = new Button { Text = "Select None", Width = 92, Height = 28 };
                var btnImport = new Button { Text = "Import", Width = 92, Height = 28, DialogResult = DialogResult.OK, Enabled = false };
                var btnCancel = new Button { Text = "Cancel", Width = 88, Height = 28, DialogResult = DialogResult.Cancel };
                bottomPanel.Controls.AddRange(new Control[] { btnAll, btnNone, btnImport, btnCancel });

                WorkbookNameScanResult currentScan = null;
                bool suppressEvents = false;

                Action updateOptionLabels = () =>
                {
                    if (currentScan == null || currentScan.Names.Count == 0)
                    {
                        btnImport.Enabled = false;
                        return;
                    }
                    var checkedNames = new List<string>();
                    for (int i = 0; i < currentScan.Names.Count && i < list.Items.Count; i++)
                    {
                        if (list.GetItemChecked(i)) checkedNames.Add(currentScan.Names[i].Name);
                    }
                    btnImport.Enabled = checkedNames.Count > 0;
                    var ordered = WorkbookNameImporter.ResolveImportOrder(checkedNames, currentScan.Names);
                    var reqSheets = WorkbookNameImporter.ResolveRequiredSheets(ordered);
                    if (reqSheets.Count > 0)
                    {
                        chkCopySheets.Text = $"Copy required companion sheet(s) if missing: {string.Join(", ", reqSheets)}";
                        chkCopySheets.Checked = true;
                    }
                    else if (currentScan.SheetNames.Count == 1)
                    {
                        chkCopySheets.Text = $"Also copy explanatory sheet '{currentScan.SheetNames[0]}' if missing from active workbook";
                    }
                    else
                    {
                        chkCopySheets.Text = "Copy companion explanatory sheet(s) if missing from active workbook";
                    }
                };

                Action<string> loadWorkbookPath = path =>
                {
                    try
                    {
                        currentScan = WorkbookNameImporter.ScanOpenXmlFile(path);
                        suppressEvents = true;
                        list.Items.Clear();
                        foreach (var spec in currentScan.Names)
                        {
                            string kind = spec.RequiresCompanionSheet
                                ? $"[uses sheet: {string.Join(", ", spec.ReferencedSheets)}]"
                                : (spec.IsLambda ? "[standalone LAMBDA]" : "[Defined Name]");
                            string depTag = spec.Dependencies.Length > 0
                                ? $" [requires: {string.Join(", ", spec.Dependencies)}]"
                                : string.Empty;
                            string desc = string.IsNullOrWhiteSpace(spec.Comment) ? string.Empty : $" — {spec.Comment}";
                            list.Items.Add($"{spec.Name}{desc} {kind}{depTag}", true);
                        }
                        suppressEvents = false;
                        if (currentScan.Names.Count == 0)
                        {
                            statusLabel.Text = $"No importable workbook-scoped Defined Names or LAMBDAs were found in '{currentScan.SourceDisplayName}'.";
                        }
                        else
                        {
                            statusLabel.Text = $"Found {currentScan.Names.Count} name(s) in '{currentScan.SourceDisplayName}' ({currentScan.SheetNames.Count} sheet(s)).";
                        }
                        chkCopySheets.Checked = currentScan.Names.Any(n => n.RequiresCompanionSheet) || currentScan.SheetNames.Count == 1;
                        updateOptionLabels();
                    }
                    catch (Exception ex)
                    {
                        currentScan = null;
                        list.Items.Clear();
                        btnImport.Enabled = false;
                        statusLabel.Text = "Could not scan workbook: " + ex.Message;
                    }
                };

                cmbSource.SelectedIndexChanged += (s, e) =>
                {
                    if (cmbSource.SelectedIndex >= 0 && cmbSource.SelectedIndex < sourcePaths.Count)
                    {
                        loadWorkbookPath(sourcePaths[cmbSource.SelectedIndex]);
                    }
                };

                btnBrowse.Click += (s, e) =>
                {
                    using (var ofd = new OpenFileDialog())
                    {
                        ofd.Title = "Select Excel Workbook to Import Names From";
                        ofd.Filter = "Excel Workbooks (*.xlsx;*.xlsm)|*.xlsx;*.xlsm";
                        ofd.CheckFileExists = true;
                        ofd.Multiselect = false;
                        if (ofd.ShowDialog(form) == DialogResult.OK && !string.IsNullOrWhiteSpace(ofd.FileName))
                        {
                            int existingIdx = sourcePaths.FindIndex(p => string.Equals(p, ofd.FileName, StringComparison.OrdinalIgnoreCase));
                            if (existingIdx < 0)
                            {
                                sourcePaths.Add(ofd.FileName);
                                cmbSource.Items.Add(Path.GetFileName(ofd.FileName) + "  (" + Path.GetDirectoryName(ofd.FileName) + ")");
                                existingIdx = sourcePaths.Count - 1;
                            }
                            cmbSource.SelectedIndex = existingIdx;
                        }
                    }
                };

                list.ItemCheck += (s, e) =>
                {
                    if (suppressEvents || currentScan == null) return;
                    string toggled = currentScan.Names[e.Index].Name;
                    var currentSel = new List<string>();
                    for (int i = 0; i < currentScan.Names.Count; i++)
                    {
                        bool willBeChecked = i == e.Index ? (e.NewValue == CheckState.Checked) : list.GetItemChecked(i);
                        if (willBeChecked) currentSel.Add(currentScan.Names[i].Name);
                    }
                    if (e.NewValue == CheckState.Checked)
                    {
                        var req = WorkbookNameImporter.ResolveImportOrder(new[] { toggled }, currentScan.Names).Select(x => x.Name).ToList();
                        suppressEvents = true;
                        for (int i = 0; i < currentScan.Names.Count; i++)
                        {
                            if (req.Contains(currentScan.Names[i].Name, StringComparer.OrdinalIgnoreCase)) list.SetItemChecked(i, true);
                        }
                        suppressEvents = false;
                    }
                    else
                    {
                        var deps = WorkbookNameImporter.FindSelectedDependents(toggled, currentSel, currentScan.Names);
                        if (deps.Count > 0)
                        {
                            e.NewValue = CheckState.Checked;
                            statusLabel.Text = $"Cannot clear '{toggled}' while required by: {string.Join(", ", deps)}.";
                        }
                    }
                    form.BeginInvoke(updateOptionLabels);
                };

                btnAll.Click += (s, e) =>
                {
                    suppressEvents = true;
                    for (int i = 0; i < list.Items.Count; i++) list.SetItemChecked(i, true);
                    suppressEvents = false;
                    updateOptionLabels();
                };
                btnNone.Click += (s, e) =>
                {
                    suppressEvents = true;
                    for (int i = 0; i < list.Items.Count; i++) list.SetItemChecked(i, false);
                    suppressEvents = false;
                    updateOptionLabels();
                };

                form.Controls.Add(list);
                form.Controls.Add(statusLabel);
                form.Controls.Add(topPanel);
                form.Controls.Add(optPanel);
                form.Controls.Add(bottomPanel);
                form.AcceptButton = btnImport;
                form.CancelButton = btnCancel;
                EndDialogLayout(form, new Size(620, 500));

                if (sourcePaths.Count > 0)
                {
                    cmbSource.SelectedIndex = 0;
                }

                if (form.ShowDialog() != DialogResult.OK || currentScan == null)
                {
                    return new ImportNamesChoice { Cancelled = true };
                }

                var selected = new List<string>();
                for (int i = 0; i < currentScan.Names.Count && i < list.Items.Count; i++)
                {
                    if (list.GetItemChecked(i)) selected.Add(currentScan.Names[i].Name);
                }
                return new ImportNamesChoice
                {
                    Cancelled = selected.Count == 0,
                    Scan = currentScan,
                    SelectedNames = selected,
                    CopyCompanionSheets = chkCopySheets.Checked,
                    SaveStandaloneToLibrary = chkSaveLibrary.Checked
                };
            }
        }

        public static List<string> PromptSimpleMultiSelect(string title, string description, IList<string> items, bool preselectAll = true)
        {
            if (AutomationHook != null)
            {
                bool? ok = AutomationHook.Confirm(title, description);
                return ok == true ? items.ToList() : null;
            }
            if (IsHeadlessAutomation) return null;

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var form = new Form())
            {
                BeginDialogLayout(form, baseFont);
                form.Text = title;
                form.StartPosition = FormStartPosition.CenterScreen;
                form.MinimizeBox = false;
                form.MinimumSize = new Size(420, 280);

                var lbl = new Label { Text = description, Dock = DockStyle.Top, Height = 40, Padding = new Padding(10, 8, 10, 4) };
                var list = new CheckedListBox { Dock = DockStyle.Fill, CheckOnClick = true };
                foreach (string item in items)
                {
                    list.Items.Add(item, preselectAll);
                }

                var panel = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 44, Padding = new Padding(8, 6, 8, 6) };
                var btnAll = new Button { Text = "Select All", Width = 88, Height = 28 };
                var btnNone = new Button { Text = "Select None", Width = 92, Height = 28 };
                var btnOk = new Button { Text = "Apply", Width = 88, Height = 28, DialogResult = DialogResult.OK };
                var btnCancel = new Button { Text = "Cancel", Width = 88, Height = 28, DialogResult = DialogResult.Cancel };

                btnAll.Click += (s, e) => { for (int i = 0; i < list.Items.Count; i++) list.SetItemChecked(i, true); };
                btnNone.Click += (s, e) => { for (int i = 0; i < list.Items.Count; i++) list.SetItemChecked(i, false); };

                panel.Controls.AddRange(new Control[] { btnAll, btnNone, btnOk, btnCancel });
                form.Controls.Add(list);
                form.Controls.Add(lbl);
                form.Controls.Add(panel);
                form.AcceptButton = btnOk;
                form.CancelButton = btnCancel;
                EndDialogLayout(form, new Size(540, 408));

                if (form.ShowDialog() != DialogResult.OK) return null;

                var chosen = new List<string>();
                for (int i = 0; i < items.Count; i++)
                {
                    if (list.GetItemChecked(i)) chosen.Add(items[i]);
                }
                return chosen;
            }
        }

        public static SaveFolderChoice PromptSaveFolder(string currentFolder, string defaultDownloads)
        {
            if (AutomationHook != null)
            {
                return AutomationHook.PromptSaveFolder(currentFolder, defaultDownloads) ?? new SaveFolderChoice { Cancelled = true };
            }
            if (IsHeadlessAutomation) return new SaveFolderChoice { Cancelled = true };

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var form = new Form())
            {
                BeginDialogLayout(form, baseFont);
                form.Text = "OKO - Session Export Folder";
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.StartPosition = FormStartPosition.CenterScreen;
                form.MaximizeBox = false;
                form.MinimizeBox = false;

                var lbl = new Label
                {
                    Text = $"Current session export folder:\n{currentFolder}\n\nDefault Downloads folder:\n{defaultDownloads}",
                    Left = 14,
                    Top = 14,
                    Width = 452,
                    Height = 90,
                    AutoEllipsis = true
                };

                var choice = new SaveFolderChoice { Cancelled = true };
                var btnBrowse = new Button { Text = "Choose Folder...", Left = 14, Top = 118, Width = 130, Height = 30 };
                var btnReset = new Button { Text = "Reset to Downloads", Left = 154, Top = 118, Width = 148, Height = 30 };
                var btnCancel = new Button { Text = "Cancel", Left = 380, Top = 118, Width = 86, Height = 30, DialogResult = DialogResult.Cancel };

                btnBrowse.Click += (s, e) =>
                {
                    if (WindowsFolderPicker.TryPickFolder(
                        form.Handle,
                        currentFolder,
                        defaultDownloads,
                        "Select export folder for this Outlook session",
                        out string selectedPath) &&
                        !string.IsNullOrWhiteSpace(selectedPath))
                    {
                        choice = new SaveFolderChoice { Cancelled = false, SelectedFolder = selectedPath };
                        form.DialogResult = DialogResult.OK;
                        form.Close();
                    }
                };
                btnReset.Click += (s, e) =>
                {
                    choice = new SaveFolderChoice { Cancelled = false, ResetToDownloads = true, SelectedFolder = defaultDownloads };
                    form.DialogResult = DialogResult.OK;
                    form.Close();
                };

                form.Controls.AddRange(new Control[] { lbl, btnBrowse, btnReset, btnCancel });
                form.AcceptButton = btnBrowse;
                form.CancelButton = btnCancel;
                EndDialogLayout(form, new Size(480, 166));
                form.ShowDialog();
                return choice;
            }
        }

        public static void ShowManagePromptsDialog(
            string userPromptsDir,
            Func<PromptExportKind, PromptSlotStatus> getStatus,
            Func<PromptExportKind, string, Tuple<bool, string>> onImport,
            Func<PromptExportKind, bool> onReset)
        {
            if (AutomationHook != null || IsHeadlessAutomation)
            {
                return;
            }

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var boldFont = new Font(baseFont, FontStyle.Bold))
            using (var form = new Form())
            {
                BeginDialogLayout(form, baseFont);
                form.Text = "OKO - Load Outlook Prompts";
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.StartPosition = FormStartPosition.CenterScreen;
                form.MaximizeBox = false;
                form.MinimizeBox = false;

                var intro = new Label
                {
                    Text = "Choose a custom .txt or .md prompt file for Respond, Review draft, or Change draft.\n" +
                           "Loaded files are copied locally into your OKO Prompts folder and survive updates.\n" +
                           "If no custom file is loaded for a slot, OKO uses its built-in default prompt.",
                    Left = 16,
                    Top = 14,
                    Width = 578,
                    Height = 52
                };
                form.Controls.Add(intro);

                var slots = new[]
                {
                    Tuple.Create(PromptExportKind.Respond, "Respond", "Draft a reply to a received email"),
                    Tuple.Create(PromptExportKind.ReviewDraft, "Review draft", "Light-touch review of a working draft"),
                    Tuple.Create(PromptExportKind.ChangeDraft, "Change draft", "Revise a working draft into a replacement")
                };

                int rowTop = 78;
                foreach (var slot in slots)
                {
                    PromptExportKind kind = slot.Item1;
                    string titleText = slot.Item2;
                    string subtitleText = slot.Item3;

                    var lblTitle = new Label
                    {
                        Text = titleText,
                        Font = boldFont,
                        Left = 16,
                        Top = rowTop,
                        Width = 110,
                        Height = 20
                    };
                    var lblSub = new Label
                    {
                        Text = subtitleText,
                        ForeColor = Color.DimGray,
                        Left = 16,
                        Top = rowTop + 20,
                        Width = 220,
                        Height = 18
                    };
                    var lblStatus = new Label
                    {
                        Left = 242,
                        Top = rowTop + 8,
                        Width = 175,
                        Height = 24,
                        AutoEllipsis = true
                    };
                    var btnLoad = new Button
                    {
                        Text = "Load .txt / .md...",
                        Left = 422,
                        Top = rowTop + 4,
                        Width = 108,
                        Height = 28
                    };
                    var btnReset = new Button
                    {
                        Text = "Reset",
                        Left = 536,
                        Top = rowTop + 4,
                        Width = 58,
                        Height = 28
                    };

                    Action refreshRow = () =>
                    {
                        PromptSlotStatus st = getStatus(kind);
                        if (st != null && st.IsCustom)
                        {
                            lblStatus.Text = "Custom: " + st.DisplayName;
                            lblStatus.ForeColor = Color.FromArgb(22, 101, 52);
                            btnReset.Enabled = true;
                        }
                        else
                        {
                            lblStatus.Text = "Built-in default";
                            lblStatus.ForeColor = Color.DimGray;
                            btnReset.Enabled = false;
                        }
                    };
                    refreshRow();

                    btnLoad.Click += (s, e) =>
                    {
                        using (var ofd = new OpenFileDialog())
                        {
                            ofd.Title = $"Select .txt or .md prompt file for {titleText}";
                            ofd.Filter = "Prompt files (*.txt;*.md)|*.txt;*.md|Text files (*.txt)|*.txt|Markdown files (*.md)|*.md";
                            ofd.CheckFileExists = true;
                            ofd.DereferenceLinks = false;
                            ofd.Multiselect = false;
                            ofd.RestoreDirectory = true;
                            if (ofd.ShowDialog(form) == DialogResult.OK && !string.IsNullOrWhiteSpace(ofd.FileName))
                            {
                                Tuple<bool, string> res = onImport(kind, ofd.FileName);
                                if (res == null || !res.Item1)
                                {
                                    MessageBox.Show(form, res?.Item2 ?? "Could not load prompt file.",
                                        "OKO - Load Prompt", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                                }
                                refreshRow();
                            }
                        }
                    };

                    btnReset.Click += (s, e) =>
                    {
                        onReset(kind);
                        refreshRow();
                    };

                    form.Controls.AddRange(new Control[] { lblTitle, lblSub, lblStatus, btnLoad, btnReset });
                    rowTop += 58;
                }

                var sep = new Label
                {
                    BorderStyle = BorderStyle.Fixed3D,
                    Left = 16,
                    Top = 254,
                    Width = 578,
                    Height = 2
                };
                var btnOpenFolder = new Button
                {
                    Text = "Open Prompts Folder",
                    Left = 16,
                    Top = 266,
                    Width = 152,
                    Height = 30
                };
                var btnClose = new Button
                {
                    Text = "Close",
                    Left = 508,
                    Top = 266,
                    Width = 86,
                    Height = 30,
                    DialogResult = DialogResult.Cancel
                };

                btnOpenFolder.Click += (s, e) =>
                {
                    try
                    {
                        if (!string.IsNullOrWhiteSpace(userPromptsDir))
                        {
                            Directory.CreateDirectory(userPromptsDir);
                            using (Process.Start(BuildSafeExplorerLaunch(userPromptsDir, selectFile: false))) { }
                        }
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(form, "Could not open prompts folder: " + ex.Message,
                            "OKO - Prompts Folder", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                };

                form.Controls.AddRange(new Control[] { sep, btnOpenFolder, btnClose });
                form.AcceptButton = btnClose;
                form.CancelButton = btnClose;
                EndDialogLayout(form, new Size(610, 310));
                form.ShowDialog();
            }
        }
    }
}
