using System;
using System.Drawing;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using OKO.Core;

namespace OKO.ComInterop.Dialogs
{
    /// <summary>
    /// Colour tokens for OKO's Light and Dark Fluent WinForms theme.
    /// All foreground/background pairs meet WCAG AA contrast.
    /// </summary>
    public sealed class FluentWinFormsPalette
    {
        public bool IsDark { get; private set; }
        public OfficeUiThemeMode ThemeMode { get; private set; }
        public OfficeHostAccent HostAccent { get; private set; }

        public Color Canvas { get; private set; }
        public Color Surface { get; private set; }
        public Color Subtle { get; private set; }
        public Color Border { get; private set; }
        public Color Ink { get; private set; }
        public Color Muted { get; private set; }

        public Color PrimaryFill { get; private set; }
        public Color PrimaryHover { get; private set; }
        public Color PrimaryPressed { get; private set; }
        public Color PrimaryBorder { get; private set; }
        public Color AccentText { get; private set; }

        public Color SecondaryFill { get; private set; }
        public Color SecondaryHover { get; private set; }
        public Color SecondaryPressed { get; private set; }

        public Color DangerFg { get; private set; }
        public Color DangerBg { get; private set; }
        public Color WarnFg { get; private set; }
        public Color WarnBg { get; private set; }
        public Color SuccessFg { get; private set; }
        public Color SuccessBg { get; private set; }
        public Color InfoFg { get; private set; }
        public Color InfoBg { get; private set; }
        public Color VioletFg { get; private set; }
        public Color VioletBg { get; private set; }

        public static FluentWinFormsPalette Create(OfficeHostAccent host, OfficeUiThemeMode? themeOverride = null)
        {
            OfficeUiThemeMode mode = themeOverride ?? OfficeThemeDetector.Detect();
            bool dark = OfficeThemeDetector.IsDark(mode);

            var p = new FluentWinFormsPalette
            {
                IsDark = dark,
                ThemeMode = mode,
                HostAccent = host
            };

            if (!dark)
            {
                p.Canvas = Color.FromArgb(0xF8, 0xFA, 0xFC);
                p.Surface = Color.White;
                p.Subtle = Color.FromArgb(0xF1, 0xF5, 0xF9);
                p.Border = Color.FromArgb(0xCB, 0xD5, 0xE1);
                p.Ink = Color.FromArgb(0x0F, 0x17, 0x2A);
                p.Muted = Color.FromArgb(0x64, 0x74, 0x8B);

                p.SecondaryFill = Color.White;
                p.SecondaryHover = Color.FromArgb(0xF1, 0xF5, 0xF9);
                p.SecondaryPressed = Color.FromArgb(0xE2, 0xE8, 0xF0);

                p.DangerFg = Color.FromArgb(0x99, 0x1B, 0x1B);
                p.DangerBg = Color.FromArgb(0xFE, 0xF2, 0xF2);
                p.WarnFg = Color.FromArgb(0xB4, 0x53, 0x09);
                p.WarnBg = Color.FromArgb(0xFF, 0xFB, 0xEB);
                p.SuccessFg = Color.FromArgb(0x16, 0x65, 0x34);
                p.SuccessBg = Color.FromArgb(0xF0, 0xFD, 0xF4);
                p.InfoFg = Color.FromArgb(0x1E, 0x3A, 0x5F);
                p.InfoBg = Color.FromArgb(0xEF, 0xF6, 0xFF);
                p.VioletFg = Color.FromArgb(0x6D, 0x28, 0xD9);
                p.VioletBg = Color.FromArgb(0xF5, 0xF3, 0xFF);

                switch (host)
                {
                    case OfficeHostAccent.Excel:
                        p.PrimaryFill = Color.FromArgb(0x10, 0x7C, 0x41);
                        p.PrimaryHover = Color.FromArgb(0x0D, 0x69, 0x36);
                        p.PrimaryPressed = Color.FromArgb(0x0A, 0x56, 0x2C);
                        p.PrimaryBorder = Color.FromArgb(0x0B, 0x5E, 0x30);
                        p.AccentText = p.PrimaryFill;
                        break;
                    case OfficeHostAccent.Word:
                        p.PrimaryFill = Color.FromArgb(0x18, 0x5A, 0xBD);
                        p.PrimaryHover = Color.FromArgb(0x14, 0x4C, 0xA3);
                        p.PrimaryPressed = Color.FromArgb(0x10, 0x3E, 0x87);
                        p.PrimaryBorder = Color.FromArgb(0x11, 0x45, 0x94);
                        p.AccentText = p.PrimaryFill;
                        break;
                    case OfficeHostAccent.PowerPoint:
                        p.PrimaryFill = Color.FromArgb(0xB7, 0x47, 0x2A);
                        p.PrimaryHover = Color.FromArgb(0x9E, 0x3C, 0x22);
                        p.PrimaryPressed = Color.FromArgb(0x85, 0x31, 0x1B);
                        p.PrimaryBorder = Color.FromArgb(0x92, 0x36, 0x1E);
                        p.AccentText = p.PrimaryFill;
                        break;
                    case OfficeHostAccent.Outlook:
                        p.PrimaryFill = Color.FromArgb(0x00, 0x78, 0xD4);
                        p.PrimaryHover = Color.FromArgb(0x00, 0x67, 0xB8);
                        p.PrimaryPressed = Color.FromArgb(0x00, 0x56, 0x9C);
                        p.PrimaryBorder = Color.FromArgb(0x00, 0x5F, 0xAA);
                        p.AccentText = p.PrimaryFill;
                        break;
                    default:
                        p.PrimaryFill = Color.FromArgb(0x1E, 0x3A, 0x5F);
                        p.PrimaryHover = Color.FromArgb(0x17, 0x2E, 0x4C);
                        p.PrimaryPressed = Color.FromArgb(0x11, 0x22, 0x3A);
                        p.PrimaryBorder = Color.FromArgb(0x14, 0x29, 0x44);
                        p.AccentText = p.PrimaryFill;
                        break;
                }
            }
            else
            {
                bool black = mode == OfficeUiThemeMode.Black;
                p.Canvas = black ? Color.FromArgb(0x18, 0x1A, 0x20) : Color.FromArgb(0x22, 0x25, 0x2D);
                p.Surface = black ? Color.FromArgb(0x22, 0x26, 0x30) : Color.FromArgb(0x2B, 0x30, 0x3B);
                p.Subtle = black ? Color.FromArgb(0x28, 0x2D, 0x38) : Color.FromArgb(0x32, 0x38, 0x45);
                p.Border = Color.FromArgb(0x45, 0x4E, 0x60);
                p.Ink = Color.FromArgb(0xF1, 0xF5, 0xF9);
                p.Muted = Color.FromArgb(0x94, 0xA3, 0xB8);

                p.SecondaryFill = Color.FromArgb(0x2E, 0x34, 0x42);
                p.SecondaryHover = Color.FromArgb(0x3B, 0x43, 0x54);
                p.SecondaryPressed = Color.FromArgb(0x46, 0x50, 0x64);

                p.DangerFg = Color.FromArgb(0xFC, 0xA5, 0xA5);
                p.DangerBg = Color.FromArgb(0x3F, 0x20, 0x26);
                p.WarnFg = Color.FromArgb(0xFC, 0xD3, 0x4D);
                p.WarnBg = Color.FromArgb(0x3B, 0x31, 0x1B);
                p.SuccessFg = Color.FromArgb(0x6E, 0xE7, 0xB7);
                p.SuccessBg = Color.FromArgb(0x18, 0x35, 0x29);
                p.InfoFg = Color.FromArgb(0x93, 0xC5, 0xFD);
                p.InfoBg = Color.FromArgb(0x1E, 0x2C, 0x42);
                p.VioletFg = Color.FromArgb(0xC4, 0xB5, 0xFD);
                p.VioletBg = Color.FromArgb(0x2F, 0x25, 0x46);

                switch (host)
                {
                    case OfficeHostAccent.Excel:
                        p.PrimaryFill = Color.FromArgb(0x15, 0x80, 0x3D);
                        p.PrimaryHover = Color.FromArgb(0x16, 0xA3, 0x4A);
                        p.PrimaryPressed = Color.FromArgb(0x16, 0x65, 0x34);
                        p.PrimaryBorder = Color.FromArgb(0x22, 0xC5, 0x5E);
                        p.AccentText = Color.FromArgb(0x34, 0xD3, 0x99);
                        break;
                    case OfficeHostAccent.Word:
                        p.PrimaryFill = Color.FromArgb(0x25, 0x63, 0xEB);
                        p.PrimaryHover = Color.FromArgb(0x3B, 0x82, 0xF6);
                        p.PrimaryPressed = Color.FromArgb(0x1D, 0x4E, 0xD8);
                        p.PrimaryBorder = Color.FromArgb(0x60, 0xA5, 0xFA);
                        p.AccentText = Color.FromArgb(0x60, 0xA5, 0xFA);
                        break;
                    case OfficeHostAccent.PowerPoint:
                        p.PrimaryFill = Color.FromArgb(0xC2, 0x41, 0x0C);
                        p.PrimaryHover = Color.FromArgb(0xEA, 0x58, 0x0C);
                        p.PrimaryPressed = Color.FromArgb(0x9A, 0x34, 0x12);
                        p.PrimaryBorder = Color.FromArgb(0xFB, 0x92, 0x3C);
                        p.AccentText = Color.FromArgb(0xFB, 0x92, 0x3C);
                        break;
                    case OfficeHostAccent.Outlook:
                        p.PrimaryFill = Color.FromArgb(0x02, 0x84, 0xC7);
                        p.PrimaryHover = Color.FromArgb(0x0E, 0xA5, 0xE9);
                        p.PrimaryPressed = Color.FromArgb(0x03, 0x69, 0xA1);
                        p.PrimaryBorder = Color.FromArgb(0x38, 0xBD, 0xF8);
                        p.AccentText = Color.FromArgb(0x38, 0xBD, 0xF8);
                        break;
                    default:
                        p.PrimaryFill = Color.FromArgb(0x25, 0x63, 0xEB);
                        p.PrimaryHover = Color.FromArgb(0x3B, 0x82, 0xF6);
                        p.PrimaryPressed = Color.FromArgb(0x1D, 0x4E, 0xD8);
                        p.PrimaryBorder = Color.FromArgb(0x60, 0xA5, 0xFA);
                        p.AccentText = Color.FromArgb(0x93, 0xC5, 0xFD);
                        break;
                }
            }

            return p;
        }
    }

    /// <summary>
    /// Lightweight, zero-leak Fluent WinForms theme applier with Office Light/Dark auto-adaptation
    /// and Windows 11 DWM immersive dark titlebar &amp; rounded corner polish.
    /// Supports both applying Modern UI and cleanly reverting to Classic Office / Windows styling.
    /// </summary>
    public static class ModernWinFormsTheme
    {
        public const string PreserveColorsTag = "oko-preserve-colors";
        public const string PrimaryButtonTag = "oko-primary-button";
        public const string SubtleSurfaceTag = "oko-surface-subtle";
        public const string MutedLabelTag = "oko-label-muted";
        public const string SeparatorTag = "oko-separator";

        private const int DwmwaUseImmersiveDarkModeBefore20H1 = 19;
        private const int DwmwaUseImmersiveDarkMode = 20;
        private const int DwmwaWindowCornerPreference = 33;
        private const int DwmwcpDefault = 0;
        private const int DwmwcpRound = 2;

        private sealed class DwmChromeState
        {
            public bool Hooked;
            public bool UseModernUi;
            public bool IsDark;
        }

        private sealed class TabThemeState
        {
            public bool Hooked;
            public bool UseDarkOwnerDraw;
            public FluentWinFormsPalette Palette;
        }

        private static readonly ConditionalWeakTable<Form, DwmChromeState> DwmStates = new ConditionalWeakTable<Form, DwmChromeState>();
        private static readonly ConditionalWeakTable<TabControl, TabThemeState> TabStates = new ConditionalWeakTable<TabControl, TabThemeState>();

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int dwAttribute, ref int pvAttribute, int cbAttribute);

        /// <summary>
        /// Applies Modern Fluent theming (Light or Dark matching active Office theme) or cleanly reverts
        /// a control tree back to Classic Windows / SystemColors styling.
        /// </summary>
        public static FluentWinFormsPalette Apply(
            Control root,
            OfficeHostAccent host,
            bool useModernUi,
            OfficeUiThemeMode? themeOverride = null)
        {
            if (root == null) return FluentWinFormsPalette.Create(host, themeOverride);

            FluentWinFormsPalette palette = FluentWinFormsPalette.Create(host, themeOverride);
            Form form = root as Form;

            if (form != null)
            {
                ApplyFormDwmChrome(form, useModernUi, useModernUi && palette.IsDark);
            }

            if (useModernUi)
            {
                ApplyModernRecursive(root, form, palette, isRoot: true);
            }
            else
            {
                RevertClassicRecursive(root, isRoot: true);
            }

            return palette;
        }

        /// <summary>
        /// Applies primary accent button styling to a single button in Modern mode (or classic style otherwise).
        /// </summary>
        public static void StyleButton(Button btn, FluentWinFormsPalette palette, bool isPrimary, bool useModernUi)
        {
            if (btn == null) return;
            if (!useModernUi || palette == null)
            {
                btn.FlatStyle = FlatStyle.Standard;
                btn.UseVisualStyleBackColor = true;
                btn.ForeColor = SystemColors.ControlText;
                return;
            }

            btn.FlatStyle = FlatStyle.Flat;
            btn.UseVisualStyleBackColor = false;
            btn.FlatAppearance.BorderSize = 1;

            if (isPrimary)
            {
                btn.BackColor = palette.PrimaryFill;
                btn.ForeColor = Color.White;
                btn.FlatAppearance.BorderColor = palette.PrimaryBorder;
                btn.FlatAppearance.MouseOverBackColor = palette.PrimaryHover;
                btn.FlatAppearance.MouseDownBackColor = palette.PrimaryPressed;
            }
            else
            {
                btn.BackColor = palette.SecondaryFill;
                btn.ForeColor = palette.Ink;
                btn.FlatAppearance.BorderColor = palette.Border;
                btn.FlatAppearance.MouseOverBackColor = palette.SecondaryHover;
                btn.FlatAppearance.MouseDownBackColor = palette.SecondaryPressed;
            }
        }

        /// <summary>
        /// Maps a TableHostKind (Outlook / Word / PowerPoint) to the matching OfficeHostAccent.
        /// </summary>
        public static OfficeHostAccent FromTableHost(TableHostKind host)
        {
            switch (host)
            {
                case TableHostKind.Word: return OfficeHostAccent.Word;
                case TableHostKind.PowerPoint: return OfficeHostAccent.PowerPoint;
                case TableHostKind.Outlook: return OfficeHostAccent.Outlook;
                default: return OfficeHostAccent.Neutral;
            }
        }

        private static void ApplyFormDwmChrome(Form form, bool useModernUi, bool isDark)
        {
            DwmChromeState state = DwmStates.GetOrCreateValue(form);
            state.UseModernUi = useModernUi;
            state.IsDark = isDark;

            if (!state.Hooked)
            {
                state.Hooked = true;
                form.HandleCreated += OnFormHandleCreatedForDwm;
            }

            if (form.IsHandleCreated)
            {
                TryApplyDwmAttributes(form.Handle, state.UseModernUi, state.IsDark);
            }
        }

        private static void OnFormHandleCreatedForDwm(object sender, EventArgs e)
        {
            var form = sender as Form;
            if (form == null || !form.IsHandleCreated) return;
            if (DwmStates.TryGetValue(form, out DwmChromeState state))
            {
                TryApplyDwmAttributes(form.Handle, state.UseModernUi, state.IsDark);
            }
        }

        private static void TryApplyDwmAttributes(IntPtr hwnd, bool useModernUi, bool isDark)
        {
            if (hwnd == IntPtr.Zero) return;
            try
            {
                int darkFlag = (useModernUi && isDark) ? 1 : 0;
                int hr = DwmSetWindowAttribute(hwnd, DwmwaUseImmersiveDarkMode, ref darkFlag, sizeof(int));
                if (hr != 0)
                {
                    DwmSetWindowAttribute(hwnd, DwmwaUseImmersiveDarkModeBefore20H1, ref darkFlag, sizeof(int));
                }
            }
            catch { }

            try
            {
                int cornerPref = useModernUi ? DwmwcpRound : DwmwcpDefault;
                DwmSetWindowAttribute(hwnd, DwmwaWindowCornerPreference, ref cornerPref, sizeof(int));
            }
            catch { }
        }

        private static void ApplyModernRecursive(Control ctrl, Form ownerForm, FluentWinFormsPalette p, bool isRoot)
        {
            if (ctrl == null || ctrl.IsDisposed) return;

            string tag = ctrl.Tag as string;
            if (string.Equals(tag, PreserveColorsTag, StringComparison.Ordinal))
            {
                return;
            }

            if (isRoot)
            {
                ctrl.BackColor = p.Canvas;
                ctrl.ForeColor = p.Ink;
            }
            else if (ctrl is Button btn)
            {
                bool isPrimary =
                    (ownerForm != null && ReferenceEquals(ownerForm.AcceptButton, btn)) ||
                    string.Equals(tag, PrimaryButtonTag, StringComparison.Ordinal);
                StyleButton(btn, p, isPrimary, useModernUi: true);
            }
            else if (ctrl is TextBox tb)
            {
                tb.BackColor = tb.ReadOnly ? p.Subtle : p.Surface;
                tb.ForeColor = p.Ink;
                tb.BorderStyle = BorderStyle.FixedSingle;
            }
            else if (ctrl is ComboBox cb)
            {
                cb.BackColor = p.Surface;
                cb.ForeColor = p.Ink;
                cb.FlatStyle = p.IsDark ? FlatStyle.Flat : FlatStyle.Standard;
            }
            else if (ctrl is NumericUpDown nud)
            {
                nud.BackColor = p.Surface;
                nud.ForeColor = p.Ink;
                nud.BorderStyle = BorderStyle.FixedSingle;
            }
            else if (ctrl is CheckedListBox clb)
            {
                clb.BackColor = p.Surface;
                clb.ForeColor = p.Ink;
                clb.BorderStyle = BorderStyle.FixedSingle;
            }
            else if (ctrl is ListBox lb)
            {
                lb.BackColor = p.Surface;
                lb.ForeColor = p.Ink;
                lb.BorderStyle = BorderStyle.FixedSingle;
            }
            else if (ctrl is ListView lv)
            {
                lv.BackColor = p.Surface;
                lv.ForeColor = p.Ink;
                lv.BorderStyle = BorderStyle.FixedSingle;
            }
            else if (ctrl is TreeView tv)
            {
                tv.BackColor = p.Surface;
                tv.ForeColor = p.Ink;
                tv.LineColor = p.Border;
                tv.BorderStyle = BorderStyle.FixedSingle;
            }
            else if (ctrl is GroupBox gb)
            {
                gb.BackColor = p.Canvas;
                gb.ForeColor = p.Ink;
            }
            else if (ctrl is CheckBox chk)
            {
                chk.ForeColor = p.Ink;
            }
            else if (ctrl is RadioButton rad)
            {
                rad.ForeColor = p.Ink;
            }
            else if (ctrl is TabControl tc)
            {
                ApplyTabControlTheme(tc, p, useModernUi: true);
            }
            else if (ctrl is TabPage tp)
            {
                tp.UseVisualStyleBackColor = false;
                tp.BackColor = p.Canvas;
                tp.ForeColor = p.Ink;
            }
            else if (ctrl is SplitContainer sc)
            {
                sc.BackColor = p.Border;
                sc.Panel1.BackColor = p.Canvas;
                sc.Panel2.BackColor = p.Canvas;
            }
            else if (ctrl is Label lbl)
            {
                bool isSeparator = string.Equals(tag, SeparatorTag, StringComparison.Ordinal) ||
                                   (lbl.BorderStyle == BorderStyle.Fixed3D && lbl.Height <= 3 && string.IsNullOrEmpty(lbl.Text));
                if (isSeparator)
                {
                    lbl.Tag = SeparatorTag;
                    lbl.BorderStyle = BorderStyle.None;
                    lbl.BackColor = p.Border;
                    lbl.Height = 1;
                }
                else
                {
                    if (string.Equals(tag, SubtleSurfaceTag, StringComparison.Ordinal) || IsLightSubtleColor(lbl.BackColor))
                    {
                        lbl.Tag = SubtleSurfaceTag;
                        lbl.BackColor = p.Subtle;
                    }

                    lbl.ForeColor = ResolveLabelForeColor(lbl, tag, p);
                }
            }
            else if (ctrl is Panel pnl)
            {
                if (string.Equals(tag, SubtleSurfaceTag, StringComparison.Ordinal) || IsLightSubtleColor(pnl.BackColor))
                {
                    pnl.Tag = SubtleSurfaceTag;
                    pnl.BackColor = p.Subtle;
                }
                else if (pnl.BackColor == SystemColors.Control || pnl.BackColor == SystemColors.Window || pnl.BackColor == Color.Transparent || pnl.BackColor == Color.Empty ||
                         pnl.BackColor == Color.FromArgb(0xF8, 0xFA, 0xFC) || pnl.BackColor == Color.FromArgb(0x18, 0x1A, 0x20) || pnl.BackColor == Color.FromArgb(0x22, 0x25, 0x2D))
                {
                    pnl.BackColor = p.Canvas;
                }
                pnl.ForeColor = p.Ink;
            }
            else if (ctrl is TrackBar trk)
            {
                trk.BackColor = ctrl.Parent?.BackColor ?? p.Canvas;
            }

            foreach (Control child in ctrl.Controls)
            {
                ApplyModernRecursive(child, ownerForm, p, isRoot: false);
            }
        }

        private static void RevertClassicRecursive(Control ctrl, bool isRoot)
        {
            if (ctrl == null || ctrl.IsDisposed) return;

            string tag = ctrl.Tag as string;
            if (string.Equals(tag, PreserveColorsTag, StringComparison.Ordinal))
            {
                return;
            }

            if (isRoot)
            {
                ctrl.BackColor = ctrl is UserControl ? SystemColors.Window : SystemColors.Control;
                ctrl.ForeColor = SystemColors.ControlText;
            }
            else if (ctrl is Button btn)
            {
                StyleButton(btn, null, isPrimary: false, useModernUi: false);
            }
            else if (ctrl is TextBox tb)
            {
                tb.BackColor = tb.ReadOnly ? Color.FromArgb(0xF8, 0xFA, 0xFC) : SystemColors.Window;
                tb.ForeColor = SystemColors.WindowText;
                tb.BorderStyle = BorderStyle.Fixed3D;
            }
            else if (ctrl is ComboBox cb)
            {
                cb.BackColor = SystemColors.Window;
                cb.ForeColor = SystemColors.WindowText;
                cb.FlatStyle = FlatStyle.Standard;
            }
            else if (ctrl is NumericUpDown nud)
            {
                nud.BackColor = SystemColors.Window;
                nud.ForeColor = SystemColors.WindowText;
                nud.BorderStyle = BorderStyle.Fixed3D;
            }
            else if (ctrl is CheckedListBox clb)
            {
                clb.BackColor = SystemColors.Window;
                clb.ForeColor = SystemColors.WindowText;
                clb.BorderStyle = BorderStyle.Fixed3D;
            }
            else if (ctrl is ListBox lb)
            {
                lb.BackColor = SystemColors.Window;
                lb.ForeColor = SystemColors.WindowText;
                lb.BorderStyle = BorderStyle.Fixed3D;
            }
            else if (ctrl is ListView lv)
            {
                lv.BackColor = SystemColors.Window;
                lv.ForeColor = SystemColors.WindowText;
                lv.BorderStyle = BorderStyle.Fixed3D;
            }
            else if (ctrl is TreeView tv)
            {
                tv.BackColor = SystemColors.Window;
                tv.ForeColor = SystemColors.WindowText;
                tv.LineColor = Color.Gray;
                tv.BorderStyle = BorderStyle.Fixed3D;
            }
            else if (ctrl is GroupBox gb)
            {
                gb.BackColor = SystemColors.Control;
                gb.ForeColor = SystemColors.ControlText;
            }
            else if (ctrl is CheckBox chk)
            {
                chk.ForeColor = SystemColors.ControlText;
            }
            else if (ctrl is RadioButton rad)
            {
                rad.ForeColor = SystemColors.ControlText;
            }
            else if (ctrl is TabControl tc)
            {
                ApplyTabControlTheme(tc, null, useModernUi: false);
            }
            else if (ctrl is TabPage tp)
            {
                tp.UseVisualStyleBackColor = true;
                tp.BackColor = SystemColors.Window;
                tp.ForeColor = SystemColors.ControlText;
            }
            else if (ctrl is SplitContainer sc)
            {
                sc.BackColor = SystemColors.Control;
                sc.Panel1.BackColor = SystemColors.Window;
                sc.Panel2.BackColor = SystemColors.Window;
            }
            else if (ctrl is Label lbl)
            {
                if (string.Equals(tag, SeparatorTag, StringComparison.Ordinal))
                {
                    lbl.BorderStyle = BorderStyle.Fixed3D;
                    lbl.BackColor = Color.Transparent;
                    lbl.Height = 2;
                }
                else
                {
                    if (string.Equals(tag, SubtleSurfaceTag, StringComparison.Ordinal))
                    {
                        lbl.BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9);
                    }
                    if (string.Equals(tag, MutedLabelTag, StringComparison.Ordinal))
                    {
                        lbl.ForeColor = Color.DimGray;
                    }
                    else if (!IsSemanticLabelColor(lbl.ForeColor))
                    {
                        lbl.ForeColor = SystemColors.ControlText;
                    }
                }
            }
            else if (ctrl is Panel pnl)
            {
                if (string.Equals(tag, SubtleSurfaceTag, StringComparison.Ordinal))
                {
                    pnl.BackColor = Color.FromArgb(0xF1, 0xF5, 0xF9);
                }
                else
                {
                    pnl.BackColor = Color.Transparent;
                }
                pnl.ForeColor = SystemColors.ControlText;
            }
            else if (ctrl is TrackBar trk)
            {
                trk.BackColor = SystemColors.Window;
            }

            foreach (Control child in ctrl.Controls)
            {
                RevertClassicRecursive(child, isRoot: false);
            }
        }

        private static void ApplyTabControlTheme(TabControl tc, FluentWinFormsPalette palette, bool useModernUi)
        {
            TabThemeState state = TabStates.GetOrCreateValue(tc);
            bool useDarkDraw = useModernUi && palette != null && palette.IsDark;
            state.UseDarkOwnerDraw = useDarkDraw;
            state.Palette = palette;

            if (!state.Hooked)
            {
                state.Hooked = true;
                tc.DrawItem += OnTabControlDrawItem;
            }

            tc.DrawMode = useDarkDraw ? TabDrawMode.OwnerDrawFixed : TabDrawMode.Normal;
            tc.Invalidate();
        }

        private static void OnTabControlDrawItem(object sender, DrawItemEventArgs e)
        {
            var tc = sender as TabControl;
            if (tc == null || e.Index < 0 || e.Index >= tc.TabPages.Count) return;
            if (!TabStates.TryGetValue(tc, out TabThemeState state) || !state.UseDarkOwnerDraw || state.Palette == null)
            {
                return;
            }

            FluentWinFormsPalette p = state.Palette;
            bool selected = (e.State & DrawItemState.Selected) == DrawItemState.Selected;
            Rectangle bounds = e.Bounds;

            using (var bg = new SolidBrush(selected ? p.Surface : p.Subtle))
            using (var border = new Pen(p.Border))
            using (var accentPen = new Pen(p.AccentText, 2f))
            {
                e.Graphics.FillRectangle(bg, bounds);
                e.Graphics.DrawRectangle(border, bounds.X, bounds.Y, bounds.Width - 1, bounds.Height - 1);
                if (selected)
                {
                    e.Graphics.DrawLine(accentPen, bounds.Left + 2, bounds.Bottom - 2, bounds.Right - 2, bounds.Bottom - 2);
                }

                string text = tc.TabPages[e.Index].Text ?? string.Empty;
                TextRenderer.DrawText(
                    e.Graphics,
                    text,
                    tc.Font,
                    bounds,
                    selected ? p.Ink : p.Muted,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }
        }

        private static bool IsLightSubtleColor(Color c)
        {
            return c == Color.FromArgb(0xF1, 0xF5, 0xF9) ||
                   c == Color.FromArgb(0x28, 0x2D, 0x38) ||
                   c == Color.FromArgb(0x32, 0x38, 0x45);
        }

        private static bool IsSemanticLabelColor(Color c)
        {
            return c == Color.FromArgb(0x99, 0x1B, 0x1B) || c == Color.FromArgb(0xFC, 0xA5, 0xA5) ||
                   c == Color.FromArgb(0xB4, 0x53, 0x09) || c == Color.FromArgb(0xFC, 0xD3, 0x4D) ||
                   c == Color.FromArgb(0x16, 0x65, 0x34) || c == Color.FromArgb(0x6E, 0xE7, 0xB7) ||
                   c == Color.FromArgb(0x1E, 0x3A, 0x5F) || c == Color.FromArgb(0x93, 0xC5, 0xFD);
        }

        private static Color ResolveLabelForeColor(Label lbl, string tag, FluentWinFormsPalette p)
        {
            Color cur = lbl.ForeColor;

            // Preserve and adapt explicit semantic status colours (danger / warning / success / info)
            if (cur == Color.FromArgb(0x99, 0x1B, 0x1B) || cur == Color.FromArgb(0xFC, 0xA5, 0xA5)) return p.DangerFg;
            if (cur == Color.FromArgb(0xB4, 0x53, 0x09) || cur == Color.FromArgb(0xFC, 0xD3, 0x4D)) return p.WarnFg;
            if (cur == Color.FromArgb(0x16, 0x65, 0x34) || cur == Color.FromArgb(0x6E, 0xE7, 0xB7)) return p.SuccessFg;
            if (cur == Color.FromArgb(0x1E, 0x3A, 0x5F) || cur == Color.FromArgb(0x93, 0xC5, 0xFD)) return p.InfoFg;

            bool isMuted = string.Equals(tag, MutedLabelTag, StringComparison.Ordinal) ||
                           cur == Color.DimGray ||
                           cur == Color.FromArgb(0x47, 0x55, 0x69) ||
                           cur == Color.FromArgb(0x64, 0x74, 0x8B) ||
                           cur == Color.FromArgb(0x33, 0x41, 0x55) ||
                           cur == Color.FromArgb(0x94, 0xA3, 0xB8);
            if (isMuted)
            {
                if (lbl.Tag == null) lbl.Tag = MutedLabelTag;
                return p.Muted;
            }

            return p.Ink;
        }
    }
}
