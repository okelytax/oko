using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using OKO.Core;
using OKO.Core.Excel;

namespace OKO.ComInterop.Ribbon
{
    public enum FluentIconKind
    {
        Unknown = 0,
        // Live dynamic swatches & Excel Model Styles
        BrandSwatch,
        ModelStylePreview,
        // Typographic finance / number badges
        BadgeThousands,
        BadgeMillions,
        BadgeBillions,
        BadgeTrillions,
        BadgeUnscaled,
        BadgeDecimals,
        BadgeNegatives,
        BadgePercent,
        BadgeCurrency,
        BadgeZeros,
        BadgeFinanceSilent,
        BadgeFinanceStyles,
        // Alignment & paragraph geometry
        AlignCentreAcross,
        AlignLeft,
        AlignCentre,
        AlignRight,
        AlignColsLR,
        AlignColsLRL,
        SpacingZero,
        IndentZero,
        // Margins & bullets
        MarginAllZero,
        MarginAllSmall,
        MarginCustom,
        MarginTopInc,
        MarginBottomInc,
        MarginLRInc,
        BulletReset,
        BulletInc,
        BulletDec,
        BulletGapInc,
        BulletGapDec,
        BulletOff,
        BulletProfile,
        // Colours & cell paint
        ColorTextMode,
        ColorFillMode,
        ColorSwatchesMenu,
        PaintCellFill,
        PaintCellFillText,
        // Styles, Conditional formats & LAMBDA
        InsertModelStyles,
        StyleOptionsMenu,
        OtherModelRolesMenu,
        CondFlags,
        CondColorScale,
        CondClearAll,
        LambdaAdd,
        LambdaShow,
        LambdaRemove,
        LambdaRemoveOko,
        LambdaEmbed,
        // Tables
        TableApplyDefault,
        TableSetDefault,
        TableCopyFormat,
        TablePasteFormat,
        TablePresetsMenu,
        TableClean,
        TableFixedLayout,
        TableCellIndentsZero,
        TablePaddingMenu,
        TableSavePreset,
        TableManagePresets,
        TableSavedPresetItem,
        // Excel Tools & References
        ToolInspect,
        ToolPrepareSave,
        ToolZulu,
        ToolGridlines,
        ToolBreaks,
        ToolDate,
        ToolTime,
        ToolAdvanced,
        ToolBuildInfo,
        ToolWorkbookPalette,
        ToolCopySheetRef,
        ToolCopyRefAndLink,
        ToolCopyFormulaRef,
        ToolPasteRefComment,
        ToolFormatPane,
        ToolConvertCurrency,
        ToolMoreFormats,
        // OKO XL
        XlScanWorkbook,
        XlScanSheet,
        XlPreShareHygiene,
        XlCircularRefs,
        XlFormulaMap,
        XlDependencyGraph,
        XlExportHtmlGraph,
        XlExportMapBook,
        XlTracePrecedents,
        XlTraceDependents,
        XlCompareWorkbooks,
        XlExportAuditBook,
        XlSettings,
        XlSidePane,
        // Classic Outlook
        OlPasteFormat,
        OlPasteOverwrite,
        OlFormatSelection,
        OlApproval,
        OlSafeReplyAll,
        OlRespond,
        OlReviewDraft,
        OlChangeDraft,
        OlLoadPrompts,
        OlSaveEmail,
        OlSaveSubject,
        OlSaveFolder,
        OlCopyItemTime,
        OlCopyPersonDay,
        OlCopyPersonTime,
        OlClearTaskbarBadge
    }

    /// <summary>
    /// Zero-dependency GDI+ Fluent Duotone vector icon renderer for all four OKO desktop Office add-ins.
    /// Produces crisp 32bpp premultiplied-alpha bitmaps adapted to host accent colours, Office Light/Dark
    /// themes, active Brand Profile swatches, and live Excel Model Style definitions.
    /// </summary>
    public static class FluentRibbonIconRenderer
    {
        public static object CreateRibbonPictureDisp(
            OfficeHostAccent host,
            string controlId,
            string controlTag,
            ProfileConfig profile = null,
            OfficeUiThemeMode? themeOverride = null)
        {
            bool isLarge = RibbonUiModeHelper.IsKnownLargeControlId(controlId);
            int px = RibbonPictureHost.GetTargetIconPixels(isLarge);
            OfficeUiThemeMode theme = themeOverride ?? OfficeThemeDetector.Detect();
            using (Bitmap bmp = RenderIconBitmap(host, controlId, controlTag, isLarge, profile, theme, px))
            {
                return RibbonPictureHost.CreatePictureDispFromBitmap(bmp);
            }
        }

        public static bool TryResolveIconKind(
            OfficeHostAccent host,
            string controlId,
            string controlTag,
            out FluentIconKind kind)
        {
            string tag = (controlTag ?? string.Empty).Trim();
            string id = (controlId ?? string.Empty).Trim();

            // 1. Dynamic Table Presets items
            if (tag.StartsWith("ApplyTablePreset:", StringComparison.Ordinal))
            {
                kind = FluentIconKind.TableSavedPresetItem;
                return true;
            }

            // 2. Brand Swatches (9 exact tags)
            if (TryParseSwatchKind(tag, out _))
            {
                kind = FluentIconKind.BrandSwatch;
                return true;
            }

            // 3. Excel Model Roles & Headings (exact ModelStyleCatalog keys)
            if (host == OfficeHostAccent.Excel &&
                (ModelStyleCatalog.FindByRoleKey(tag) != null || string.Equals(tag, "Normal", StringComparison.Ordinal)))
            {
                kind = FluentIconKind.ModelStylePreview;
                return true;
            }

            // 4. Tag-based exact semantic resolution
            switch (tag)
            {
                case "ScaleThousands": kind = FluentIconKind.BadgeThousands; return true;
                case "ScaleMillions": kind = FluentIconKind.BadgeMillions; return true;
                case "ScaleBillions": kind = FluentIconKind.BadgeBillions; return true;
                case "ScaleTrillions": kind = FluentIconKind.BadgeTrillions; return true;
                case "Unscaled": kind = FluentIconKind.BadgeUnscaled; return true;
                case "Decimals": kind = FluentIconKind.BadgeDecimals; return true;
                case "Negatives": kind = FluentIconKind.BadgeNegatives; return true;
                case "Percent": kind = FluentIconKind.BadgePercent; return true;
                case "Currency": kind = FluentIconKind.BadgeCurrency; return true;
                case "DateFormat":
                case "CopyDate":
                case "Date": kind = FluentIconKind.ToolDate; return true;
                case "CopyTime":
                case "Time": kind = FluentIconKind.ToolTime; return true;
                case "UtcFixed": kind = FluentIconKind.ToolZulu; return true;
                case "LoadFinanceSilent": kind = FluentIconKind.BadgeFinanceSilent; return true;
                case "LoadFinanceStyles": kind = FluentIconKind.BadgeFinanceStyles; return true;
                case "LoadModelStyles": kind = FluentIconKind.InsertModelStyles; return true;
                case "CentreAcross": kind = FluentIconKind.AlignCentreAcross; return true;
                case "TopLeft": kind = FluentIconKind.AlignLeft; return true;
                case "Centre": kind = FluentIconKind.AlignCentre; return true;
                case "TopRight": kind = FluentIconKind.AlignRight; return true;
                case "FirstLRestR": kind = FluentIconKind.AlignColsLR; return true;
                case "FirstLRestRLastL": kind = FluentIconKind.AlignColsLRL; return true;
                case "Spacing0": kind = FluentIconKind.SpacingZero; return true;
                case "Indent0": kind = FluentIconKind.IndentZero; return true;
                case "All0": kind = FluentIconKind.MarginAllZero; return true;
                case "All001": kind = FluentIconKind.MarginAllSmall; return true;
                case "Set": kind = FluentIconKind.MarginCustom; return true;
                case "TopInc": kind = FluentIconKind.MarginTopInc; return true;
                case "BottomInc": kind = FluentIconKind.MarginBottomInc; return true;
                case "LRInc": kind = FluentIconKind.MarginLRInc; return true;
                case "Reset": kind = FluentIconKind.BulletReset; return true;
                case "MbInc":
                case "BulletInc": kind = FluentIconKind.BulletInc; return true;
                case "MbDec":
                case "BulletDec": kind = FluentIconKind.BulletDec; return true;
                case "BtInc":
                case "GapInc": kind = FluentIconKind.BulletGapInc; return true;
                case "BtDec":
                case "GapDec": kind = FluentIconKind.BulletGapDec; return true;
                case "Off": kind = FluentIconKind.BulletOff; return true;
                case "ProfileDefault": kind = FluentIconKind.BulletProfile; return true;
                case "FillOnly": kind = FluentIconKind.PaintCellFill; return true;
                case "FillAndText": kind = FluentIconKind.PaintCellFillText; return true;
                case "Flags": kind = FluentIconKind.CondFlags; return true;
                case "ColorScale": kind = FluentIconKind.CondColorScale; return true;
                case "ClearAll": kind = FluentIconKind.CondClearAll; return true;
                case "AddNames": kind = FluentIconKind.LambdaAdd; return true;
                case "ShowNames": kind = FluentIconKind.LambdaShow; return true;
                case "RemoveNames": kind = FluentIconKind.LambdaRemove; return true;
                case "RemoveOKO": kind = FluentIconKind.LambdaRemoveOko; return true;
                case "EmbedNames": kind = FluentIconKind.LambdaEmbed; return true;
                case "ApplyDefaultTable": kind = FluentIconKind.TableApplyDefault; return true;
                case "SetDefaultTable": kind = FluentIconKind.TableSetDefault; return true;
                case "CopyTableFormat": kind = FluentIconKind.TableCopyFormat; return true;
                case "PasteTableFormat": kind = FluentIconKind.TablePasteFormat; return true;
                case "CleanTable": kind = FluentIconKind.TableClean; return true;
                case "FixedLayout": kind = FluentIconKind.TableFixedLayout; return true;
                case "CellIndents0": kind = FluentIconKind.TableCellIndentsZero; return true;
                case "SaveTablePreset": kind = FluentIconKind.TableSavePreset; return true;
                case "ManageTablePresets": kind = FluentIconKind.TableManagePresets; return true;
                case "Inspect": kind = FluentIconKind.ToolInspect; return true;
                case "PrepareAndSave": kind = FluentIconKind.ToolPrepareSave; return true;
                case "Gridlines": kind = FluentIconKind.ToolGridlines; return true;
                case "Breaks": kind = FluentIconKind.ToolBreaks; return true;
                case "BuildInfo": kind = FluentIconKind.ToolBuildInfo; return true;
                case "WorkbookPalette": kind = FluentIconKind.ToolWorkbookPalette; return true;
                case "CopySheetRef": kind = FluentIconKind.ToolCopySheetRef; return true;
                case "CopyRefAndLink": kind = FluentIconKind.ToolCopyRefAndLink; return true;
                case "CopyFormulaRef": kind = FluentIconKind.ToolCopyFormulaRef; return true;
                case "PasteRefToComment": kind = FluentIconKind.ToolPasteRefComment; return true;
                case "Pane": kind = FluentIconKind.ToolFormatPane; return true;
                case "Convert": kind = FluentIconKind.ToolConvertCurrency; return true;
                // OKO XL
                case "ScanWorkbook": kind = FluentIconKind.XlScanWorkbook; return true;
                case "ScanActiveSheet": kind = FluentIconKind.XlScanSheet; return true;
                case "PreShareHygiene": kind = FluentIconKind.XlPreShareHygiene; return true;
                case "CircularRefs": kind = FluentIconKind.XlCircularRefs; return true;
                case "FormulaMap": kind = FluentIconKind.XlFormulaMap; return true;
                case "DependencyGraph": kind = FluentIconKind.XlDependencyGraph; return true;
                case "ExportHtmlGraph": kind = FluentIconKind.XlExportHtmlGraph; return true;
                case "ExportMapBook": kind = FluentIconKind.XlExportMapBook; return true;
                case "TracePrecedents": kind = FluentIconKind.XlTracePrecedents; return true;
                case "TraceDependents": kind = FluentIconKind.XlTraceDependents; return true;
                case "CompareWorkbooks": kind = FluentIconKind.XlCompareWorkbooks; return true;
                case "ExportAuditBook": kind = FluentIconKind.XlExportAuditBook; return true;
                case "OkoXlSettings": kind = FluentIconKind.XlSettings; return true;
                case "OpenWorkbench": kind = FluentIconKind.XlSidePane; return true;
                // Outlook
                case "PasteFormat": kind = FluentIconKind.OlPasteFormat; return true;
                case "PasteFormatOverwrite": kind = FluentIconKind.OlPasteOverwrite; return true;
                case "FormatSelection": kind = FluentIconKind.OlFormatSelection; return true;
                case "Approval": kind = FluentIconKind.OlApproval; return true;
                case "SafeReplyAll": kind = FluentIconKind.OlSafeReplyAll; return true;
                case "Respond": kind = FluentIconKind.OlRespond; return true;
                case "ReviewDraft": kind = FluentIconKind.OlReviewDraft; return true;
                case "ChangeDraft": kind = FluentIconKind.OlChangeDraft; return true;
                case "ManagePrompts": kind = FluentIconKind.OlLoadPrompts; return true;
                case "SaveEmail": kind = FluentIconKind.OlSaveEmail; return true;
                case "SaveEmailSubject": kind = FluentIconKind.OlSaveSubject; return true;
                case "SaveFolder": kind = FluentIconKind.OlSaveFolder; return true;
                case "ItemTime": kind = FluentIconKind.OlCopyItemTime; return true;
                case "PersonDay": kind = FluentIconKind.OlCopyPersonDay; return true;
                case "PersonTime": kind = FluentIconKind.OlCopyPersonTime; return true;
                case "ClearTaskbarBadge": kind = FluentIconKind.OlClearTaskbarBadge; return true;
            }

            // 5. Tagless menu / toggleButton IDs
            switch (id)
            {
                case "homeZerosMenu":
                case "mnuZeros": kind = FluentIconKind.BadgeZeros; return true;
                case "homeAlignMenu": kind = FluentIconKind.AlignCentre; return true;
                case "homeMoreFormats":
                case "mnuMoreFormats": kind = FluentIconKind.ToolMoreFormats; return true;
                case "homeColorText": kind = FluentIconKind.ColorTextMode; return true;
                case "homeColorFill": kind = FluentIconKind.ColorFillMode; return true;
                case "homeColorSwatches":
                case "pptHomeSwatches":
                case "mnuExpSwatches": kind = FluentIconKind.ColorSwatchesMenu; return true;
                case "mnuFinanceFormats": kind = FluentIconKind.BadgeFinanceStyles; return true;
                case "mnuStyleOptions": kind = FluentIconKind.StyleOptionsMenu; return true;
                case "mnuOtherModelRoles": kind = FluentIconKind.OtherModelRolesMenu; return true;
                case "mnuAdvanced": kind = FluentIconKind.ToolAdvanced; return true;
                case "tglZulu": kind = FluentIconKind.ToolZulu; return true;
                case "mnuWordTablePresets":
                case "mnuPptTablePresets":
                case "mnuOlTablePresets":
                case "mnuExpTablePresets": kind = FluentIconKind.TablePresetsMenu; return true;
                case "mnuExpTableMargin": kind = FluentIconKind.TablePaddingMenu; return true;
            }

            kind = FluentIconKind.Unknown;
            return false;
        }

        public static object RenderControlPictureDisp(
            OfficeHostAccent host,
            string controlId,
            string controlTag,
            ProfileConfig profile,
            OfficeUiThemeMode? themeOverride = null)
        {
            try
            {
                bool isLarge = RibbonUiModeHelper.IsKnownLargeControlId(controlId);
                int pixelSize = RibbonPictureHost.GetTargetIconPixels(isLarge);
                OfficeUiThemeMode theme = themeOverride ?? OfficeThemeDetector.Detect();
                using (Bitmap bmp = RenderIconBitmap(host, controlId, controlTag, isLarge, profile, theme, pixelSize))
                {
                    return RibbonPictureHost.CreatePictureDispFromBitmap(bmp);
                }
            }
            catch
            {
                return null;
            }
        }

        public static Bitmap RenderIconBitmap(
            OfficeHostAccent host,
            string controlId,
            string controlTag,
            bool isLarge,
            ProfileConfig profile,
            OfficeUiThemeMode theme,
            int pixelSize)
        {
            int size = Math.Max(16, Math.Min(128, pixelSize));
            var bmp = new Bitmap(size, size, PixelFormat.Format32bppPArgb);

            ProfileConfig effectiveProfile = profile ?? ProfileConfig.CreateDefault();
            bool dark = OfficeThemeDetector.IsDark(theme);
            Color ink = dark ? Color.FromArgb(0xF1, 0xF5, 0xF9) : Color.FromArgb(0x1F, 0x29, 0x37);
            Color muted = dark ? Color.FromArgb(0x94, 0xA3, 0xB8) : Color.FromArgb(0x64, 0x74, 0x8B);
            Color accent = GetHostAccent(host, dark);
            Color tint = Color.FromArgb(dark ? 68 : 42, accent);
            Color green = dark ? Color.FromArgb(0x34, 0xD3, 0x99) : Color.FromArgb(0x15, 0x80, 0x3D);
            Color red = dark ? Color.FromArgb(0xF8, 0x71, 0x71) : Color.FromArgb(0xC8, 0x1E, 0x1E);
            Color amber = dark ? Color.FromArgb(0xFB, 0xBF, 0x24) : Color.FromArgb(0xC2, 0x6D, 0x05);
            Color purple = dark ? Color.FromArgb(0xA7, 0x8B, 0xFA) : Color.FromArgb(0x6D, 0x28, 0xD9);

            TryResolveIconKind(host, controlId, controlTag, out FluentIconKind kind);

            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.Transparent);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.CompositingQuality = CompositingQuality.HighQuality;
                g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                g.ScaleTransform(size / 24f, size / 24f);

                float sw = isLarge ? 1.65f : 1.85f;

                if (kind == FluentIconKind.BrandSwatch && TryParseSwatchKind(controlTag, out SwatchKind swatchKind))
                {
                    DrawBrandSwatch(g, effectiveProfile, swatchKind, dark);
                    return bmp;
                }

                if (kind == FluentIconKind.ModelStylePreview)
                {
                    DrawModelStylePreview(g, effectiveProfile, controlTag, dark);
                    return bmp;
                }

                DrawSemanticGlyph(g, kind, sw, ink, muted, accent, tint, green, red, amber, purple, dark);
            }

            return bmp;
        }

        public static Color GetHostAccent(OfficeHostAccent host, bool dark)
        {
            switch (host)
            {
                case OfficeHostAccent.Excel:
                    return dark ? Color.FromArgb(0x34, 0xD3, 0x99) : Color.FromArgb(0x10, 0x7C, 0x41);
                case OfficeHostAccent.Word:
                    return dark ? Color.FromArgb(0x60, 0xA5, 0xFA) : Color.FromArgb(0x18, 0x5A, 0xBD);
                case OfficeHostAccent.PowerPoint:
                    return dark ? Color.FromArgb(0xFB, 0x92, 0x3C) : Color.FromArgb(0xB7, 0x47, 0x2A);
                case OfficeHostAccent.Outlook:
                    return dark ? Color.FromArgb(0x38, 0xBD, 0xF8) : Color.FromArgb(0x00, 0x78, 0xD4);
                default:
                    return dark ? Color.FromArgb(0x60, 0xA5, 0xFA) : Color.FromArgb(0x1E, 0x3A, 0x5F);
            }
        }

        private static bool TryParseSwatchKind(string tag, out SwatchKind kind)
        {
            switch (tag)
            {
                case "Primary": kind = SwatchKind.Primary; return true;
                case "Accent": kind = SwatchKind.Accent; return true;
                case "Highlight": kind = SwatchKind.Highlight; return true;
                case "DarkAccent": kind = SwatchKind.DarkAccent; return true;
                case "LightAccent": kind = SwatchKind.LightAccent; return true;
                case "BrightAccent": kind = SwatchKind.BrightAccent; return true;
                case "Positive": kind = SwatchKind.Positive; return true;
                case "Negative": kind = SwatchKind.Negative; return true;
                case "Ink": kind = SwatchKind.Ink; return true;
                default: kind = SwatchKind.Primary; return false;
            }
        }

        private static void DrawBrandSwatch(Graphics g, ProfileConfig profile, SwatchKind kind, bool dark)
        {
            Color fill = profile.Palette.GetColor(kind);
            Color border = dark ? Color.FromArgb(140, 255, 255, 255) : Color.FromArgb(90, 15, 23, 42);
            using (GraphicsPath rr = RoundedRect(3f, 3f, 18f, 18f, 4.2f))
            using (var br = new SolidBrush(fill))
            using (var pen = new Pen(border, 1.4f))
            {
                g.FillPath(br, rr);
                g.DrawPath(pen, rr);
            }
        }

        private static void DrawModelStylePreview(Graphics g, ProfileConfig profile, string roleKey, bool dark)
        {
            if (string.Equals(roleKey, "Normal", StringComparison.Ordinal))
            {
                Color bg = dark ? Color.FromArgb(0x2B, 0x30, 0x3B) : Color.White;
                Color brd = dark ? Color.FromArgb(0x94, 0xA3, 0xB8) : Color.FromArgb(0x64, 0x74, 0x8B);
                using (GraphicsPath rr = RoundedRect(2.2f, 4.2f, 19.6f, 15.6f, 2.6f))
                using (var b = new SolidBrush(bg))
                using (var p = new Pen(brd, 1.4f))
                {
                    g.FillPath(b, rr);
                    g.DrawPath(p, rr);
                }
                DrawCenteredText(g, "Aa", dark ? Color.FromArgb(0xE2, 0xE8, 0xF0) : Color.FromArgb(0x33, 0x41, 0x55), 8.2f, FontStyle.Regular, 12f, 12f);
                return;
            }

            ModelStyleDefinition def = ModelStyleCatalog.FindByRoleKey(roleKey);
            Color? resolvedFill = def?.ResolveFillColor(profile);
            Color fill = resolvedFill ?? (dark ? Color.FromArgb(0xF1, 0xF5, 0xF9) : Color.White);
            Color txt = def?.ResolveFontColor(profile) ?? Color.FromArgb(0x11, 0x18, 0x27);
            Color borderCol = def?.ResolveBorderColor(profile) ?? Color.FromArgb(0x1E, 0x3A, 0x5F);
            Color frameBorder = dark ? Color.FromArgb(145, 255, 255, 255) : Color.FromArgb(85, 15, 23, 42);

            using (GraphicsPath rr = RoundedRect(2f, 4f, 20f, 16f, 2.5f))
            using (var fb = new SolidBrush(fill))
            using (var fp = new Pen(frameBorder, 1.1f))
            {
                g.FillPath(fb, rr);
                g.DrawPath(fp, rr);
            }

            // Draw real top/bottom accounting rules from ModelStyleDefinition
            if (def != null)
            {
                if (def.TopBorder != BorderEdgeStyle.None)
                {
                    using (var bp = new Pen(borderCol, def.TopBorder == BorderEdgeStyle.Medium ? 1.8f : 1.2f))
                        g.DrawLine(bp, 2.8f, 4.6f, 21.2f, 4.6f);
                }
                if (def.BottomBorder == BorderEdgeStyle.Double)
                {
                    using (var bp = new Pen(borderCol, 1.1f))
                    {
                        g.DrawLine(bp, 2.8f, 17.6f, 21.2f, 17.6f);
                        g.DrawLine(bp, 2.8f, 19.8f, 21.2f, 19.8f);
                    }
                }
                else if (def.BottomBorder != BorderEdgeStyle.None)
                {
                    using (var bp = new Pen(borderCol, def.BottomBorder == BorderEdgeStyle.Medium ? 2.0f : 1.3f))
                        g.DrawLine(bp, 2.8f, 19.2f, 21.2f, 19.2f);
                }
            }

            string glyph = GetModelRoleGlyph(roleKey);
            FontStyle fs = FontStyle.Regular;
            if (def != null && def.Bold) fs |= FontStyle.Bold;
            if (def != null && def.Italic) fs |= FontStyle.Italic;
            float fontPt = glyph.Length >= 2 ? 7.4f : 8.8f;
            DrawCenteredText(g, glyph, txt, fontPt, fs, 12f, 12.1f);
        }

        private static string GetModelRoleGlyph(string roleKey)
        {
            switch (roleKey)
            {
                case "Title": return "Ti";
                case "H1": return "H1";
                case "H2": return "H2";
                case "H3": return "H3";
                case "H4": return "H4";
                case "Table": return "Tb";
                case "Input": return "12";
                case "Output": return "Out";
                case "Calculation": return "fx";
                case "LinkSame": return "→";
                case "LinkSheet": return "↗";
                case "LinkBook": return "⤤";
                case "CheckCell": return "✓";
                case "Note": return "Nt";
                case "Explanatory": return "Aa";
                case "Total": return "Σ";
                case "Good": return "+";
                case "Neutral": return "~";
                case "Bad": return "!";
                default: return "Aa";
            }
        }

        private static void DrawSemanticGlyph(
            Graphics g, FluentIconKind kind, float sw,
            Color ink, Color muted, Color accent, Color tint,
            Color green, Color red, Color amber, Color purple, bool dark)
        {
            using (var penInk = new Pen(ink, sw) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round })
            using (var penAcc = new Pen(accent, sw) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round })
            using (var penMuted = new Pen(muted, sw * 0.85f) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round })
            using (var penRed = new Pen(red, sw) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round })
            using (var penGreen = new Pen(green, sw) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round })
            using (var penAmber = new Pen(amber, sw) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round })
            using (var penPurple = new Pen(purple, sw) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round })
            using (var brTint = new SolidBrush(tint))
            using (var brAcc = new SolidBrush(accent))
            using (var brInk = new SolidBrush(ink))
            {
                switch (kind)
                {
                    // ---- Typographic Finance & Number Badges ----
                    case FluentIconKind.BadgeThousands: DrawPillBadge(g, "k", accent, tint, dark, 10.2f); break;
                    case FluentIconKind.BadgeMillions: DrawPillBadge(g, "m", accent, tint, dark, 9.6f); break;
                    case FluentIconKind.BadgeBillions: DrawPillBadge(g, "b", accent, tint, dark, 10.2f); break;
                    case FluentIconKind.BadgeTrillions: DrawPillBadge(g, "t", accent, tint, dark, 10.4f); break;
                    case FluentIconKind.BadgeDecimals: DrawPillBadge(g, ".00", ink, tint, dark, 7.6f); break;
                    case FluentIconKind.BadgeNegatives: DrawPillBadge(g, "( )", red, Color.FromArgb(dark ? 52 : 32, red), dark, 8.2f); break;
                    case FluentIconKind.BadgePercent: DrawPillBadge(g, "%", accent, tint, dark, 10.2f); break;
                    case FluentIconKind.BadgeCurrency: DrawPillBadge(g, "$", accent, tint, dark, 10.4f); break;
                    case FluentIconKind.BadgeZeros: DrawPillBadge(g, "0/-", muted, Color.FromArgb(dark ? 50 : 28, muted), dark, 7.2f); break;
                    case FluentIconKind.BadgeFinanceSilent: DrawPillBadge(g, "123", accent, tint, dark, 7.4f); break;
                    case FluentIconKind.BadgeFinanceStyles: DrawPillBadge(g, "_$", accent, tint, dark, 8.2f); break;
                    case FluentIconKind.BadgeUnscaled:
                        DrawPillBadge(g, "#", muted, Color.FromArgb(dark ? 45 : 24, muted), dark, 9.2f);
                        g.DrawLine(penRed, 5.5f, 18.5f, 18.5f, 5.5f);
                        break;

                    // ---- Alignment & Paragraph ----
                    case FluentIconKind.AlignCentreAcross:
                        FillRounded(g, 2.5f, 5f, 19f, 14f, 2.5f, brTint, penMuted);
                        g.DrawLine(penAcc, 7f, 12f, 17f, 12f);
                        g.DrawLine(penAcc, 5f, 12f, 8f, 9.5f); g.DrawLine(penAcc, 5f, 12f, 8f, 14.5f);
                        g.DrawLine(penAcc, 19f, 12f, 16f, 9.5f); g.DrawLine(penAcc, 19f, 12f, 16f, 14.5f);
                        break;
                    case FluentIconKind.AlignLeft:
                        g.DrawLine(penAcc, 4f, 6f, 20f, 6f);
                        g.DrawLine(penInk, 4f, 11f, 15f, 11f);
                        g.DrawLine(penInk, 4f, 16f, 18f, 16f);
                        break;
                    case FluentIconKind.AlignCentre:
                        g.DrawLine(penAcc, 4f, 6f, 20f, 6f);
                        g.DrawLine(penInk, 7f, 11f, 17f, 11f);
                        g.DrawLine(penInk, 5.5f, 16f, 18.5f, 16f);
                        break;
                    case FluentIconKind.AlignRight:
                        g.DrawLine(penAcc, 4f, 6f, 20f, 6f);
                        g.DrawLine(penInk, 9f, 11f, 20f, 11f);
                        g.DrawLine(penInk, 6f, 16f, 20f, 16f);
                        break;
                    case FluentIconKind.AlignColsLR:
                        FillRounded(g, 3f, 4f, 8f, 16f, 2f, brTint, penAcc);
                        g.DrawLine(penInk, 14f, 7f, 21f, 7f); g.DrawLine(penInk, 16f, 12f, 21f, 12f); g.DrawLine(penInk, 15f, 17f, 21f, 17f);
                        break;
                    case FluentIconKind.AlignColsLRL:
                        FillRounded(g, 2.5f, 4f, 5.5f, 16f, 1.5f, brTint, penAcc);
                        FillRounded(g, 16f, 4f, 5.5f, 16f, 1.5f, brTint, penAcc);
                        g.DrawLine(penInk, 10f, 8f, 14f, 8f); g.DrawLine(penInk, 10f, 12f, 14f, 12f); g.DrawLine(penInk, 10f, 16f, 14f, 16f);
                        break;
                    case FluentIconKind.SpacingZero:
                        g.DrawLine(penInk, 10f, 7f, 20f, 7f); g.DrawLine(penInk, 10f, 12f, 20f, 12f); g.DrawLine(penInk, 10f, 17f, 20f, 17f);
                        g.DrawLine(penAcc, 5.5f, 6f, 5.5f, 18f);
                        g.DrawLine(penAcc, 3.5f, 8.5f, 5.5f, 6f); g.DrawLine(penAcc, 7.5f, 8.5f, 5.5f, 6f);
                        g.DrawLine(penAcc, 3.5f, 15.5f, 5.5f, 18f); g.DrawLine(penAcc, 7.5f, 15.5f, 5.5f, 18f);
                        break;
                    case FluentIconKind.IndentZero:
                        g.DrawLine(penAcc, 4f, 5f, 4f, 19f);
                        g.DrawLine(penAcc, 11f, 12f, 6.5f, 12f); g.DrawLine(penAcc, 8.5f, 9.5f, 6.5f, 12f); g.DrawLine(penAcc, 8.5f, 14.5f, 6.5f, 12f);
                        g.DrawLine(penInk, 13f, 7f, 20f, 7f); g.DrawLine(penInk, 13f, 12f, 20f, 12f); g.DrawLine(penInk, 13f, 17f, 20f, 17f);
                        break;

                    // ---- Margins ----
                    case FluentIconKind.MarginAllZero:
                    case FluentIconKind.MarginAllSmall:
                        FillRounded(g, 3.5f, 3.5f, 17f, 17f, 2.5f, brTint, penInk);
                        using (var dp = new Pen(accent, 1.3f) { DashStyle = DashStyle.Dash })
                            g.DrawRectangle(dp, kind == FluentIconKind.MarginAllZero ? 5.5f : 7f, kind == FluentIconKind.MarginAllZero ? 5.5f : 7f, kind == FluentIconKind.MarginAllZero ? 13f : 10f, kind == FluentIconKind.MarginAllZero ? 13f : 10f);
                        break;
                    case FluentIconKind.MarginCustom:
                        FillRounded(g, 3.5f, 3.5f, 17f, 17f, 2.5f, brTint, penInk);
                        g.DrawLine(penAcc, 7f, 12f, 17f, 12f); g.DrawLine(penAcc, 12f, 7f, 12f, 17f);
                        break;
                    case FluentIconKind.MarginTopInc:
                        g.DrawRectangle(penMuted, 4f, 4f, 16f, 16f);
                        g.DrawLine(penAcc, 12f, 7f, 12f, 16f); g.DrawLine(penAcc, 9f, 10f, 12f, 7f); g.DrawLine(penAcc, 15f, 10f, 12f, 7f);
                        break;
                    case FluentIconKind.MarginBottomInc:
                        g.DrawRectangle(penMuted, 4f, 4f, 16f, 16f);
                        g.DrawLine(penAcc, 12f, 8f, 12f, 17f); g.DrawLine(penAcc, 9f, 14f, 12f, 17f); g.DrawLine(penAcc, 15f, 14f, 12f, 17f);
                        break;
                    case FluentIconKind.MarginLRInc:
                        g.DrawRectangle(penMuted, 4f, 4f, 16f, 16f);
                        g.DrawLine(penAcc, 7f, 12f, 17f, 12f); g.DrawLine(penAcc, 9.5f, 9.5f, 7f, 12f); g.DrawLine(penAcc, 9.5f, 14.5f, 7f, 12f);
                        g.DrawLine(penAcc, 14.5f, 9.5f, 17f, 12f); g.DrawLine(penAcc, 14.5f, 14.5f, 17f, 12f);
                        break;

                    // ---- Bullets ----
                    case FluentIconKind.BulletReset:
                    case FluentIconKind.BulletProfile:
                        g.FillEllipse(brAcc, 3.5f, 5.2f, 3.4f, 3.4f); g.DrawLine(penInk, 9.5f, 7f, 20f, 7f);
                        g.FillEllipse(brAcc, 3.5f, 10.3f, 3.4f, 3.4f); g.DrawLine(penInk, 9.5f, 12f, 20f, 12f);
                        g.FillEllipse(brAcc, 3.5f, 15.4f, 3.4f, 3.4f); g.DrawLine(penInk, 9.5f, 17f, 17f, 17f);
                        break;
                    case FluentIconKind.BulletInc:
                    case FluentIconKind.BulletGapInc:
                        g.FillEllipse(brAcc, 4f, 6f, 3.2f, 3.2f); g.DrawLine(penInk, 10f, 7.6f, 20f, 7.6f);
                        g.DrawLine(penAcc, 5f, 15.5f, 18f, 15.5f); g.DrawLine(penAcc, 15f, 13f, 18f, 15.5f); g.DrawLine(penAcc, 15f, 18f, 18f, 15.5f);
                        break;
                    case FluentIconKind.BulletDec:
                    case FluentIconKind.BulletGapDec:
                        g.FillEllipse(brAcc, 4f, 6f, 3.2f, 3.2f); g.DrawLine(penInk, 10f, 7.6f, 20f, 7.6f);
                        g.DrawLine(penAcc, 18f, 15.5f, 5f, 15.5f); g.DrawLine(penAcc, 8f, 13f, 5f, 15.5f); g.DrawLine(penAcc, 8f, 18f, 5f, 15.5f);
                        break;
                    case FluentIconKind.BulletOff:
                        g.FillEllipse(brInk, 4f, 6f, 3f, 3f); g.DrawLine(penMuted, 10f, 7.5f, 19f, 7.5f);
                        g.FillEllipse(brInk, 4f, 15f, 3f, 3f); g.DrawLine(penMuted, 10f, 16.5f, 19f, 16.5f);
                        g.DrawLine(penRed, 4f, 19.5f, 19.5f, 4f);
                        break;

                    // ---- Colours & Cell Paint ----
                    case FluentIconKind.ColorTextMode:
                        DrawCenteredText(g, "A", ink, 11.5f, FontStyle.Bold, 12f, 9.5f);
                        using (var br = new SolidBrush(accent)) g.FillRectangle(br, 4f, 17.5f, 16f, 3.2f);
                        break;
                    case FluentIconKind.ColorFillMode:
                        FillRounded(g, 4f, 4f, 16f, 16f, 3f, brTint, penAcc);
                        using (var br = new SolidBrush(accent)) g.FillRectangle(br, 6.5f, 13.5f, 11f, 4.5f);
                        break;
                    case FluentIconKind.ColorSwatchesMenu:
                    case FluentIconKind.ToolWorkbookPalette:
                        using (var b1 = new SolidBrush(accent)) g.FillRectangle(b1, 3.5f, 3.5f, 7.5f, 7.5f);
                        using (var b2 = new SolidBrush(green)) g.FillRectangle(b2, 13f, 3.5f, 7.5f, 7.5f);
                        using (var b3 = new SolidBrush(amber)) g.FillRectangle(b3, 3.5f, 13f, 7.5f, 7.5f);
                        using (var b4 = new SolidBrush(red)) g.FillRectangle(b4, 13f, 13f, 7.5f, 7.5f);
                        break;
                    case FluentIconKind.PaintCellFill:
                        // Tilted paint bucket + colour bar
                        using (var pth = new GraphicsPath())
                        {
                            pth.AddPolygon(new[] { new PointF(11f, 4f), new PointF(18f, 11f), new PointF(11.5f, 16.5f), new PointF(4.5f, 9.5f) });
                            g.FillPath(brTint, pth);
                            g.DrawPath(penInk, pth);
                        }
                        g.FillEllipse(brAcc, 17.5f, 12.5f, 3.2f, 4.2f);
                        using (var br = new SolidBrush(accent)) g.FillRectangle(br, 3.5f, 18.5f, 17f, 2.8f);
                        break;
                    case FluentIconKind.PaintCellFillText:
                        FillRounded(g, 3f, 3.5f, 18f, 17f, 3f, brTint, penAcc);
                        DrawCenteredText(g, "A", ink, 10.5f, FontStyle.Bold, 12f, 11.8f);
                        break;

                    // ---- Model Styles, Conditional Formats & LAMBDA ----
                    case FluentIconKind.InsertModelStyles:
                    case FluentIconKind.OtherModelRolesMenu:
                        FillRoundedColor(g, 3f, 4f, 8f, 7f, 1.5f, Color.FromArgb(dark ? 110 : 75, accent), penAcc);
                        FillRoundedColor(g, 13f, 4f, 8f, 7f, 1.5f, Color.FromArgb(dark ? 110 : 75, green), penGreen);
                        FillRoundedColor(g, 3f, 13f, 8f, 7f, 1.5f, Color.FromArgb(dark ? 110 : 75, amber), penAmber);
                        FillRoundedColor(g, 13f, 13f, 8f, 7f, 1.5f, Color.FromArgb(dark ? 110 : 75, purple), penPurple);
                        break;
                    case FluentIconKind.StyleOptionsMenu:
                        FillRounded(g, 3f, 4f, 18f, 16f, 2.5f, brTint, penInk);
                        g.DrawLine(penAcc, 7f, 9f, 17f, 9f); g.DrawLine(penAcc, 7f, 15f, 17f, 15f);
                        g.FillEllipse(brAcc, 8.5f, 7.2f, 3.6f, 3.6f); g.FillEllipse(brAcc, 12.5f, 13.2f, 3.6f, 3.6f);
                        break;
                    case FluentIconKind.CondFlags:
                        g.DrawLine(penInk, 6f, 4.5f, 6f, 20f);
                        using (var br = new SolidBrush(green)) g.FillPolygon(br, new[] { new PointF(6.5f, 5f), new PointF(18f, 8f), new PointF(6.5f, 11.5f) });
                        using (var br = new SolidBrush(red)) g.FillPolygon(br, new[] { new PointF(6.5f, 12.5f), new PointF(15f, 15f), new PointF(6.5f, 18f) });
                        break;
                    case FluentIconKind.CondColorScale:
                        using (var b1 = new SolidBrush(green)) g.FillRectangle(b1, 3.5f, 4f, 17f, 4.8f);
                        using (var b2 = new SolidBrush(amber)) g.FillRectangle(b2, 3.5f, 9.6f, 17f, 4.8f);
                        using (var b3 = new SolidBrush(red)) g.FillRectangle(b3, 3.5f, 15.2f, 17f, 4.8f);
                        g.DrawRectangle(penMuted, 3.5f, 4f, 17f, 16f);
                        break;
                    case FluentIconKind.CondClearAll:
                        g.DrawRectangle(penMuted, 3.5f, 4.5f, 14f, 13f);
                        g.DrawLine(penRed, 13f, 13f, 20.5f, 20.5f); g.DrawLine(penRed, 20.5f, 13f, 13f, 20.5f);
                        break;
                    case FluentIconKind.LambdaAdd:
                        DrawCenteredText(g, "λ", accent, 13f, FontStyle.Bold, 9.5f, 12f);
                        g.DrawLine(penGreen, 16f, 12f, 21f, 12f); g.DrawLine(penGreen, 18.5f, 9.5f, 18.5f, 14.5f);
                        break;
                    case FluentIconKind.LambdaShow:
                        DrawCenteredText(g, "λ", accent, 12.5f, FontStyle.Bold, 9.5f, 12f);
                        g.DrawLine(penInk, 14.5f, 8f, 21f, 8f); g.DrawLine(penInk, 14.5f, 12f, 21f, 12f); g.DrawLine(penInk, 14.5f, 16f, 21f, 16f);
                        break;
                    case FluentIconKind.LambdaRemove:
                        DrawCenteredText(g, "λ", muted, 12.5f, FontStyle.Bold, 9.5f, 12f);
                        g.DrawLine(penRed, 15f, 9.5f, 20.5f, 15f); g.DrawLine(penRed, 20.5f, 9.5f, 15f, 15f);
                        break;
                    case FluentIconKind.LambdaRemoveOko:
                        DrawPillBadge(g, "fx", accent, tint, dark, 8.6f);
                        g.DrawLine(penAmber, 15f, 6f, 20f, 6f);
                        break;
                    case FluentIconKind.LambdaEmbed:
                        DrawCenteredText(g, "{ }", accent, 10.5f, FontStyle.Bold, 12f, 11.8f);
                        break;

                    // ---- Tables (Word / PowerPoint / Outlook) ----
                    case FluentIconKind.TableApplyDefault:
                        FillRounded(g, 2.5f, 3.5f, 19f, 17f, 2.5f, brTint, penInk);
                        using (var br = new SolidBrush(accent)) g.FillRectangle(br, 3.2f, 4.2f, 17.6f, 4.8f);
                        g.DrawLine(penMuted, 3.2f, 13.5f, 20.8f, 13.5f);
                        g.DrawLine(penMuted, 10.5f, 9f, 10.5f, 20f);
                        using (var bg = new SolidBrush(green)) g.FillEllipse(bg, 14.2f, 13.2f, 7.6f, 7.6f);
                        using (var wp = new Pen(Color.White, 1.5f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                        {
                            g.DrawLine(wp, 16.2f, 17.1f, 17.6f, 18.6f);
                            g.DrawLine(wp, 17.6f, 18.6f, 20.1f, 15.6f);
                        }
                        break;
                    case FluentIconKind.TableSetDefault:
                        FillRounded(g, 2.5f, 4f, 15.5f, 14f, 2f, brTint, penInk);
                        using (var br = new SolidBrush(accent)) g.FillRectangle(br, 3.2f, 4.7f, 14.1f, 3.8f);
                        using (var bg = new SolidBrush(dark ? Color.FromArgb(0x27, 0x2B, 0x34) : Color.White))
                            g.FillEllipse(bg, 13f, 11.5f, 7.5f, 7.5f);
                        g.DrawEllipse(penAcc, 13f, 11.5f, 7.5f, 7.5f);
                        g.DrawLine(penAcc, 19.3f, 18f, 21.8f, 20.5f);
                        break;
                    case FluentIconKind.TableCopyFormat:
                        FillRounded(g, 3f, 3.5f, 13f, 12f, 2f, brTint, penInk);
                        FillRoundedColor(g, 8.5f, 9f, 12.5f, 11.5f, 2f, dark ? Color.FromArgb(0x27, 0x2B, 0x34) : Color.White, penAcc);
                        break;
                    case FluentIconKind.TablePasteFormat:
                        FillRounded(g, 4.5f, 5f, 15f, 16f, 2.2f, brTint, penInk);
                        FillRounded(g, 8.5f, 2.8f, 7f, 3.6f, 1.2f, brAcc, penAcc);
                        g.DrawLine(penAcc, 7.5f, 11.5f, 16.5f, 11.5f);
                        g.DrawLine(penAcc, 7.5f, 15.5f, 16.5f, 15.5f);
                        g.DrawLine(penAcc, 12f, 11.5f, 12f, 18.5f);
                        break;
                    case FluentIconKind.TablePresetsMenu:
                    case FluentIconKind.TableSavedPresetItem:
                    case FluentIconKind.TableManagePresets:
                        FillRounded(g, 3f, 4.5f, 18f, 15f, 2.2f, brTint, penInk);
                        using (var br = new SolidBrush(accent)) g.FillRectangle(br, 3.6f, 5.1f, 16.8f, 4.2f);
                        g.DrawLine(penMuted, 3.6f, 14f, 20.4f, 14f);
                        g.DrawLine(penMuted, 9.5f, 9.3f, 9.5f, 19f);
                        g.DrawLine(penMuted, 15f, 9.3f, 15f, 19f);
                        break;
                    case FluentIconKind.TableClean:
                        FillRounded(g, 3f, 4.5f, 15f, 14f, 2f, brTint, penInk);
                        g.DrawLine(penMuted, 3.5f, 9.5f, 17.5f, 9.5f);
                        g.DrawLine(penGreen, 14f, 16f, 20.5f, 9.5f);
                        g.DrawLine(penGreen, 14f, 16f, 17f, 19f);
                        break;
                    case FluentIconKind.TableFixedLayout:
                    case FluentIconKind.TableCellIndentsZero:
                    case FluentIconKind.TablePaddingMenu:
                        FillRounded(g, 3f, 4f, 18f, 16f, 2f, brTint, penInk);
                        g.DrawLine(penAcc, 9f, 4.5f, 9f, 19.5f); g.DrawLine(penAcc, 15f, 4.5f, 15f, 19.5f);
                        g.DrawLine(penMuted, 3.5f, 12f, 20.5f, 12f);
                        break;
                    case FluentIconKind.TableSavePreset:
                        DrawSaveFloppy(g, penInk, penAcc, brTint);
                        break;

                    // ---- OKO XL (Audit, Visualise, Trace, Compare) ----
                    case FluentIconKind.XlScanWorkbook:
                        g.FillEllipse(brTint, 3.5f, 3.5f, 13.5f, 13.5f);
                        g.DrawEllipse(penAcc, 3.5f, 3.5f, 13.5f, 13.5f);
                        g.DrawLine(penAcc, 15.2f, 15.2f, 20.5f, 20.5f);
                        g.DrawLine(penGreen, 7.2f, 10.5f, 9.6f, 12.8f); g.DrawLine(penGreen, 9.6f, 12.8f, 13.6f, 8.2f);
                        break;
                    case FluentIconKind.XlScanSheet:
                        FillRounded(g, 4f, 3.5f, 15f, 17f, 2f, brTint, penInk);
                        g.DrawLine(penAcc, 4.5f, 9f, 18.5f, 9f); g.DrawLine(penAcc, 10f, 9f, 10f, 20f);
                        break;
                    case FluentIconKind.XlPreShareHygiene:
                        using (var sp = new GraphicsPath())
                        using (var bs = new SolidBrush(Color.FromArgb(dark ? 62 : 38, amber)))
                        {
                            sp.AddPolygon(new[] { new PointF(12f, 2.8f), new PointF(20f, 6.2f), new PointF(19f, 13.5f), new PointF(12f, 21f), new PointF(5f, 13.5f), new PointF(4f, 6.2f) });
                            g.FillPath(bs, sp);
                            g.DrawPath(penAmber, sp);
                        }
                        g.DrawLine(penInk, 9f, 12f, 11.2f, 14.2f); g.DrawLine(penInk, 11.2f, 14.2f, 15.6f, 9.5f);
                        break;
                    case FluentIconKind.XlCircularRefs:
                        g.DrawArc(penRed, 4.5f, 4.5f, 15f, 15f, 35f, 290f);
                        g.DrawLine(penRed, 18f, 5f, 19.5f, 9.5f); g.DrawLine(penRed, 15f, 9.2f, 19.5f, 9.5f);
                        break;
                    case FluentIconKind.XlFormulaMap:
                        using (var b1 = new SolidBrush(Color.FromArgb(dark ? 140 : 190, 0x3B, 0x82, 0xF6))) g.FillRectangle(b1, 3f, 3.5f, 5.2f, 4.5f);
                        using (var b2 = new SolidBrush(Color.FromArgb(dark ? 140 : 190, 0x22, 0xC5, 0x5E))) { g.FillRectangle(b2, 9.4f, 3.5f, 5.2f, 4.5f); g.FillRectangle(b2, 15.8f, 3.5f, 5.2f, 4.5f); }
                        using (var b3 = new SolidBrush(Color.FromArgb(dark ? 160 : 210, 0xEA, 0xB3, 0x08))) g.FillRectangle(b3, 3f, 9.8f, 5.2f, 4.5f);
                        using (var b4 = new SolidBrush(red)) g.FillRectangle(b4, 9.4f, 9.8f, 5.2f, 4.5f);
                        using (var b5 = new SolidBrush(Color.FromArgb(dark ? 140 : 190, 0x22, 0xC5, 0x5E))) g.FillRectangle(b5, 15.8f, 9.8f, 5.2f, 4.5f);
                        using (var b6 = new SolidBrush(purple)) g.FillRectangle(b6, 3f, 16f, 5.2f, 4.5f);
                        using (var b7 = new SolidBrush(accent)) g.FillRectangle(b7, 9.4f, 16f, 11.6f, 4.5f);
                        break;
                    case FluentIconKind.XlDependencyGraph:
                        FillRoundedColor(g, 2.5f, 4f, 6.5f, 5f, 1.3f, Color.FromArgb(65, green), penGreen);
                        FillRounded(g, 9f, 9.5f, 6.5f, 5f, 1.3f, brTint, penAcc);
                        FillRoundedColor(g, 15.5f, 15f, 6.5f, 5f, 1.3f, Color.FromArgb(65, purple), penPurple);
                        g.DrawLine(penMuted, 9f, 6.5f, 12f, 6.5f); g.DrawLine(penMuted, 12f, 6.5f, 12f, 9.5f);
                        g.DrawLine(penMuted, 15.5f, 12f, 18.5f, 12f); g.DrawLine(penMuted, 18.5f, 12f, 18.5f, 15f);
                        break;
                    case FluentIconKind.XlExportHtmlGraph:
                        g.FillEllipse(brTint, 3.5f, 3.5f, 17f, 17f);
                        g.DrawEllipse(penAcc, 3.5f, 3.5f, 17f, 17f);
                        g.DrawEllipse(penAcc, 8.2f, 3.5f, 7.6f, 17f);
                        g.DrawLine(penAcc, 3.5f, 12f, 20.5f, 12f);
                        break;
                    case FluentIconKind.XlExportMapBook:
                        FillRounded(g, 3.5f, 4f, 17f, 16f, 2.2f, brTint, penAcc);
                        g.DrawLine(penAcc, 3.5f, 9.5f, 20.5f, 9.5f); g.DrawLine(penAcc, 9.5f, 4f, 9.5f, 20f); g.DrawLine(penAcc, 15f, 4f, 15f, 20f);
                        break;
                    case FluentIconKind.XlTracePrecedents:
                        g.FillEllipse(brTint, 3f, 4.5f, 4.8f, 4.8f); g.DrawEllipse(penAcc, 3f, 4.5f, 4.8f, 4.8f);
                        g.FillEllipse(brTint, 3f, 14.7f, 4.8f, 4.8f); g.DrawEllipse(penAcc, 3f, 14.7f, 4.8f, 4.8f);
                        FillRoundedColor(g, 14.5f, 8.8f, 6.8f, 6.4f, 1.5f, Color.FromArgb(65, green), penGreen);
                        g.DrawLine(penAcc, 8.2f, 7.2f, 14.2f, 11.2f); g.DrawLine(penAcc, 8.2f, 16.8f, 14.2f, 12.8f);
                        break;
                    case FluentIconKind.XlTraceDependents:
                        FillRoundedColor(g, 2.7f, 8.8f, 6.8f, 6.4f, 1.5f, Color.FromArgb(65, green), penGreen);
                        using (var bp = new SolidBrush(Color.FromArgb(55, purple)))
                        {
                            g.FillEllipse(bp, 16.2f, 4.5f, 4.8f, 4.8f); g.DrawEllipse(penPurple, 16.2f, 4.5f, 4.8f, 4.8f);
                            g.FillEllipse(bp, 16.2f, 14.7f, 4.8f, 4.8f); g.DrawEllipse(penPurple, 16.2f, 14.7f, 4.8f, 4.8f);
                        }
                        g.DrawLine(penPurple, 9.8f, 11.2f, 15.8f, 7.2f); g.DrawLine(penPurple, 9.8f, 12.8f, 15.8f, 16.8f);
                        break;
                    case FluentIconKind.XlCompareWorkbooks:
                        FillRounded(g, 2.5f, 4f, 8.2f, 16f, 1.8f, brTint, penInk);
                        FillRoundedColor(g, 13.3f, 4f, 8.2f, 16f, 1.8f, Color.FromArgb(55, green), penGreen);
                        g.DrawLine(penMuted, 4.8f, 9f, 8.5f, 9f); g.DrawLine(penMuted, 4.8f, 13f, 8.5f, 13f);
                        g.DrawLine(penGreen, 15.5f, 9f, 19.2f, 9f); g.DrawLine(penGreen, 15.5f, 13f, 19.2f, 13f);
                        break;
                    case FluentIconKind.XlExportAuditBook:
                        DrawDocPage(g, penInk, penAcc, brTint);
                        g.DrawLine(penGreen, 8f, 14.5f, 10.5f, 17f); g.DrawLine(penGreen, 10.5f, 17f, 15.5f, 11.5f);
                        break;
                    case FluentIconKind.XlSettings:
                    case FluentIconKind.ToolAdvanced:
                        g.FillEllipse(brTint, 5f, 5f, 14f, 14f);
                        g.DrawEllipse(penInk, 5f, 5f, 14f, 14f);
                        g.DrawEllipse(penAcc, 9.2f, 9.2f, 5.6f, 5.6f);
                        break;
                    case FluentIconKind.XlSidePane:
                        FillRounded(g, 3f, 4f, 18f, 16f, 2.2f, brTint, penInk);
                        using (var br = new SolidBrush(accent)) g.FillRectangle(br, 14.5f, 4.8f, 5.8f, 14.4f);
                        break;

                    // ---- Shared Tools & References ----
                    case FluentIconKind.ToolPasteRefComment:
                        using (var cp = RoundedRect(3.2f, 4f, 17.6f, 12.6f, 3f))
                        using (var bp = new SolidBrush(Color.FromArgb(dark ? 65 : 38, purple)))
                        {
                            g.FillPath(bp, cp);
                            g.DrawPath(penPurple, cp);
                        }
                        g.DrawLine(penPurple, 7f, 16.6f, 5f, 20.5f); g.DrawLine(penPurple, 5f, 20.5f, 11f, 16.6f);
                        g.DrawLine(penInk, 7f, 9f, 17f, 9f); g.DrawLine(penInk, 7f, 12.5f, 13.5f, 12.5f);
                        break;
                    case FluentIconKind.ToolCopySheetRef:
                        FillRounded(g, 8f, 8f, 12.5f, 12.5f, 2f, brTint, penAcc);
                        FillRoundedColor(g, 3.5f, 3.5f, 12.5f, 12.5f, 2f, dark ? Color.FromArgb(0x27, 0x2B, 0x34) : Color.White, penInk);
                        break;
                    case FluentIconKind.ToolCopyRefAndLink:
                        g.DrawArc(penAcc, 4f, 8f, 9f, 8f, 90f, 180f);
                        g.DrawArc(penAcc, 11f, 8f, 9f, 8f, 270f, 180f);
                        g.DrawLine(penInk, 8.5f, 12f, 15.5f, 12f);
                        break;
                    case FluentIconKind.ToolCopyFormulaRef:
                        DrawPillBadge(g, "=fx", accent, tint, dark, 7.6f);
                        break;
                    case FluentIconKind.ToolInspect:
                    case FluentIconKind.ToolBuildInfo:
                        g.FillEllipse(brTint, 3.5f, 3.5f, 17f, 17f);
                        g.DrawEllipse(penAcc, 3.5f, 3.5f, 17f, 17f);
                        DrawCenteredText(g, "i", accent, 11f, FontStyle.Bold, 12f, 12.2f);
                        break;
                    case FluentIconKind.ToolPrepareSave:
                        DrawSaveFloppy(g, penInk, penAcc, brTint);
                        break;
                    case FluentIconKind.ToolGridlines:
                        g.DrawRectangle(penInk, 3.5f, 4f, 17f, 16f);
                        g.DrawLine(penAcc, 9.2f, 4f, 9.2f, 20f); g.DrawLine(penAcc, 14.8f, 4f, 14.8f, 20f);
                        g.DrawLine(penAcc, 3.5f, 9.3f, 20.5f, 9.3f); g.DrawLine(penAcc, 3.5f, 14.7f, 20.5f, 14.7f);
                        break;
                    case FluentIconKind.ToolBreaks:
                        g.DrawRectangle(penMuted, 4f, 3.5f, 16f, 17f);
                        using (var dp = new Pen(accent, 1.8f) { DashStyle = DashStyle.Dash })
                            g.DrawLine(dp, 3f, 12f, 21f, 12f);
                        break;
                    case FluentIconKind.ToolDate:
                        FillRounded(g, 3.5f, 5f, 17f, 15.5f, 2.2f, brTint, penInk);
                        using (var br = new SolidBrush(accent)) g.FillRectangle(br, 4.2f, 5.7f, 15.6f, 4f);
                        g.DrawLine(penInk, 8f, 3f, 8f, 6.5f); g.DrawLine(penInk, 16f, 3f, 16f, 6.5f);
                        break;
                    case FluentIconKind.ToolTime:
                    case FluentIconKind.ToolZulu:
                        g.FillEllipse(brTint, 3.5f, 3.5f, 17f, 17f);
                        g.DrawEllipse(penAcc, 3.5f, 3.5f, 17f, 17f);
                        g.DrawLine(penInk, 12f, 7.2f, 12f, 12.2f);
                        g.DrawLine(penInk, 12f, 12.2f, 15.8f, 14f);
                        break;
                    case FluentIconKind.ToolFormatPane:
                        FillRounded(g, 3f, 4f, 18f, 16f, 2.2f, brTint, penInk);
                        g.DrawLine(penAcc, 14f, 4.5f, 14f, 19.5f);
                        g.DrawLine(penAcc, 16f, 8.5f, 19f, 8.5f); g.DrawLine(penAcc, 16f, 12f, 19f, 12f);
                        break;
                    case FluentIconKind.ToolConvertCurrency:
                        DrawPillBadge(g, "$m", accent, tint, dark, 8.2f);
                        break;
                    case FluentIconKind.ToolMoreFormats:
                        FillRounded(g, 3.5f, 4.5f, 17f, 15f, 2.8f, brTint, penAcc);
                        g.FillEllipse(brAcc, 6.6f, 10.6f, 2.8f, 2.8f);
                        g.FillEllipse(brAcc, 10.6f, 10.6f, 2.8f, 2.8f);
                        g.FillEllipse(brAcc, 14.6f, 10.6f, 2.8f, 2.8f);
                        break;

                    // ---- Classic Outlook ----
                    case FluentIconKind.OlPasteFormat:
                        FillRounded(g, 4.5f, 5f, 15f, 16f, 2.4f, brTint, penInk);
                        FillRounded(g, 8.5f, 2.6f, 7f, 3.8f, 1.3f, brAcc, penAcc);
                        g.DrawLine(penGreen, 8.5f, 13.5f, 11f, 16f); g.DrawLine(penGreen, 11f, 16f, 16f, 10.5f);
                        break;
                    case FluentIconKind.OlPasteOverwrite:
                        FillRounded(g, 4.5f, 5f, 15f, 16f, 2.4f, brTint, penAcc);
                        FillRounded(g, 8.5f, 2.6f, 7f, 3.8f, 1.3f, brAcc, penAcc);
                        g.DrawLine(penInk, 8.5f, 13f, 15.5f, 13f); g.DrawLine(penInk, 12f, 9.5f, 12f, 16.5f);
                        break;
                    case FluentIconKind.OlFormatSelection:
                        g.DrawLine(penAcc, 5f, 19f, 19f, 5f);
                        g.DrawLine(penInk, 4f, 20f, 9f, 19f);
                        g.DrawLine(penMuted, 4f, 6f, 11f, 6f); g.DrawLine(penMuted, 4f, 10f, 8f, 10f);
                        break;
                    case FluentIconKind.OlApproval:
                        using (var sp = new GraphicsPath())
                        using (var br = new SolidBrush(Color.FromArgb(dark ? 62 : 36, red)))
                        {
                            sp.AddPolygon(new[] { new PointF(12f, 2.8f), new PointF(20f, 6.2f), new PointF(19f, 13.5f), new PointF(12f, 21f), new PointF(5f, 13.5f), new PointF(4f, 6.2f) });
                            g.FillPath(br, sp);
                            g.DrawPath(penRed, sp);
                        }
                        g.DrawLine(penInk, 8.8f, 12f, 11.2f, 14.4f); g.DrawLine(penInk, 11.2f, 14.4f, 15.8f, 9.4f);
                        break;
                    case FluentIconKind.OlSafeReplyAll:
                        g.DrawLine(penRed, 4.5f, 11.5f, 9f, 7f); g.DrawLine(penRed, 4.5f, 11.5f, 9f, 16f);
                        g.DrawLine(penAcc, 8.5f, 11.5f, 13f, 7f); g.DrawLine(penAcc, 8.5f, 11.5f, 13f, 16f);
                        g.DrawArc(penAcc, 9f, 11.5f, 11f, 8.5f, 270f, 90f);
                        break;
                    case FluentIconKind.OlRespond:
                        g.DrawLine(penAcc, 5f, 11f, 10f, 6.5f); g.DrawLine(penAcc, 5f, 11f, 10f, 15.5f);
                        g.DrawLine(penAcc, 5.5f, 11f, 16f, 11f);
                        g.DrawArc(penAcc, 11.5f, 11f, 8.5f, 8.5f, 270f, 90f);
                        break;
                    case FluentIconKind.OlReviewDraft:
                        DrawDocPage(g, penInk, penGreen, brTint);
                        g.DrawLine(penGreen, 8.5f, 14f, 10.8f, 16.5f); g.DrawLine(penGreen, 10.8f, 16.5f, 15.5f, 11f);
                        break;
                    case FluentIconKind.OlChangeDraft:
                        DrawDocPage(g, penInk, penAmber, brTint);
                        g.DrawLine(penAmber, 8.5f, 16f, 15.5f, 9.5f);
                        break;
                    case FluentIconKind.OlLoadPrompts:
                    case FluentIconKind.OlSaveFolder:
                        DrawFolder(g, penInk, penAcc, brTint);
                        break;
                    case FluentIconKind.OlSaveEmail:
                        DrawSaveFloppy(g, penInk, penAcc, brTint);
                        break;
                    case FluentIconKind.OlSaveSubject:
                        DrawDocPage(g, penInk, penAcc, brTint);
                        g.DrawLine(penAcc, 7.5f, 9f, 15.5f, 9f);
                        break;
                    case FluentIconKind.OlCopyItemTime:
                        g.FillEllipse(brTint, 3.5f, 3.5f, 17f, 17f);
                        g.DrawEllipse(penAcc, 3.5f, 3.5f, 17f, 17f);
                        g.DrawLine(penInk, 12f, 7f, 12f, 12f); g.DrawLine(penInk, 12f, 12f, 16f, 14f);
                        break;
                    case FluentIconKind.OlCopyPersonDay:
                    case FluentIconKind.OlCopyPersonTime:
                        g.FillEllipse(brTint, 8f, 4f, 8f, 8f);
                        g.DrawEllipse(penAcc, 8f, 4f, 8f, 8f);
                        g.DrawArc(penInk, 4.5f, 13.5f, 15f, 10f, 180f, 180f);
                        break;
                    case FluentIconKind.OlClearTaskbarBadge:
                        FillRounded(g, 3f, 5.5f, 18f, 13f, 2.2f, brTint, penInk);
                        g.DrawLine(penInk, 3.6f, 6.5f, 12f, 12.5f); g.DrawLine(penInk, 20.4f, 6.5f, 12f, 12.5f);
                        using (var bg = new SolidBrush(green)) g.FillEllipse(bg, 14.5f, 12.5f, 7.5f, 7.5f);
                        using (var wp = new Pen(Color.White, 1.5f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                        {
                            g.DrawLine(wp, 16.5f, 16.3f, 17.8f, 17.6f); g.DrawLine(wp, 17.8f, 17.6f, 20.2f, 14.8f);
                        }
                        break;

                    default:
                        FillRounded(g, 4f, 4f, 16f, 16f, 3.5f, brTint, penAcc);
                        break;
                }
            }
        }

        private static void DrawPillBadge(Graphics g, string text, Color fg, Color bg, bool dark, float fontSize)
        {
            Color border = Color.FromArgb(dark ? 150 : 120, fg);
            using (GraphicsPath rr = RoundedRect(2.2f, 3.5f, 19.6f, 17f, 4.2f))
            using (var br = new SolidBrush(bg))
            using (var pen = new Pen(border, 1.35f))
            {
                g.FillPath(br, rr);
                g.DrawPath(pen, rr);
            }
            DrawCenteredText(g, text, fg, fontSize, FontStyle.Bold, 12f, 12.1f);
        }

        private static void DrawSaveFloppy(Graphics g, Pen penInk, Pen penAcc, Brush brTint)
        {
            FillRounded(g, 3.5f, 3.5f, 17f, 17f, 2.2f, brTint, penInk);
            g.DrawRectangle(penAcc, 7f, 3.5f, 9f, 6f);
            g.DrawRectangle(penInk, 6.5f, 13f, 11f, 7.5f);
        }

        private static void DrawDocPage(Graphics g, Pen penInk, Pen penAcc, Brush brTint)
        {
            FillRounded(g, 4.5f, 3f, 15f, 18f, 2f, brTint, penInk);
            g.DrawLine(penAcc, 8f, 8.2f, 16f, 8.2f);
            g.DrawLine(penInk, 8f, 12f, 16f, 12f);
        }

        private static void DrawFolder(Graphics g, Pen penInk, Pen penAcc, Brush brTint)
        {
            using (var p = new GraphicsPath())
            {
                p.AddLine(3f, 7f, 9.5f, 7f);
                p.AddLine(11.5f, 9f, 20.5f, 9f);
                p.AddLine(20.5f, 19.5f, 3f, 19.5f);
                p.CloseFigure();
                g.FillPath(brTint, p);
                g.DrawPath(penAcc, p);
            }
            g.DrawLine(penInk, 3.5f, 12f, 20f, 12f);
        }

        private static void FillRoundedColor(Graphics g, float x, float y, float w, float h, float r, Color fill, Pen stroke)
        {
            using (var br = new SolidBrush(fill))
            {
                FillRounded(g, x, y, w, h, r, br, stroke);
            }
        }

        private static void FillRounded(Graphics g, float x, float y, float w, float h, float r, Brush fill, Pen stroke)
        {
            using (GraphicsPath p = RoundedRect(x, y, w, h, r))
            {
                if (fill != null) g.FillPath(fill, p);
                if (stroke != null) g.DrawPath(stroke, p);
            }
        }

        private static GraphicsPath RoundedRect(float x, float y, float w, float h, float r)
        {
            float d = Math.Min(r * 2f, Math.Min(w, h));
            var p = new GraphicsPath();
            p.AddArc(x, y, d, d, 180, 90);
            p.AddArc(x + w - d, y, d, d, 270, 90);
            p.AddArc(x + w - d, y + h - d, d, d, 0, 90);
            p.AddArc(x, y + h - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        private static void DrawCenteredText(Graphics g, string text, Color color, float pt, FontStyle style, float cx, float cy)
        {
            using (var f = new Font("Segoe UI", pt, style, GraphicsUnit.Pixel))
            using (var br = new SolidBrush(color))
            using (var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center, FormatFlags = StringFormatFlags.NoWrap })
            {
                g.DrawString(text, f, br, new PointF(cx, cy), sf);
            }
        }
    }
}
