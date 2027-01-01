using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Excel;
using OKO.Shared;

namespace OKO.Excel
{
    /// <summary>
    /// Implements Load Model Styles (25 _ styles driven by workbook Normal font/size + profile colour roles),
    /// Load Finance Styles (26 __ number-only styles), arbitrary OKOModelStylePrefix resolution,
    /// Profile Quick Styles (19 built-in Quick Styles backed up &amp; signed in workbook Custom XML),
    /// Normal/Excel Default appearance, and all 25 Headings / Model role shortcut buttons.
    /// </summary>
    internal sealed class ExcelStyleCommands
    {
        private const string QuickStyleBackupXmlNamespace = "urn:oko:excel:profile-quick-styles:v1";
        private const string LegacyQuickStyleBackupXmlNamespace = "urn:okely-" + "office:excel:profile-quick-styles:v1";
        private const string FinanceFormatModePropertyName = "OKOFinanceFormatMode";
        private const string LegacyFinanceFormatModePropertyName = "OkelyFinanceFormatMode";
        private const string ModelStylePrefixPropertyName = "OKOModelStylePrefix";
        private const string LegacyModelStylePrefixPropertyName = "OkelyModelStylePrefix";
        private static readonly int[] StyleBorderSides = { -4131, -4160, -4107, -4152 }; // left, top, bottom, right

        private readonly ExcelController _ctrl;
        private readonly Dictionary<string, string> _workbookPrefixCache = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, FinanceFormatSetupMode> _workbookFinanceModeCache = new Dictionary<string, FinanceFormatSetupMode>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _workbookSilentRegistered = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private StyleAppearance _cachedFreshExcelNormal;

        public ExcelStyleCommands(ExcelController ctrl)
        {
            _ctrl = ctrl;
        }

        private void EnsureWorkbookActive(dynamic workbook)
        {
            string expected = Convert.ToString(workbook.Name);
            workbook.Activate();
            var timer = System.Diagnostics.Stopwatch.StartNew();
            do
            {
                System.Windows.Forms.Application.DoEvents();
                if (string.Equals(Convert.ToString(_ctrl.App.ActiveWorkbook.Name), expected, StringComparison.Ordinal)) return;
                System.Threading.Thread.Sleep(10);
            } while (timer.ElapsedMilliseconds < 2000);
            throw new InvalidOperationException("The target workbook could not be activated. Recovery metadata was retained.");
        }

        public void ClearCaches()
        {
            _workbookPrefixCache.Clear();
            _workbookFinanceModeCache.Clear();
            _workbookSilentRegistered.Clear();
        }

        public void EvictWorkbookCache(object wbObj)
        {
            if (wbObj == null) return;
            try
            {
                dynamic wb = wbObj;
                string fullName = Convert.ToString(wb.FullName) ?? string.Empty;
                if (!string.IsNullOrEmpty(fullName))
                {
                    _workbookPrefixCache.Remove(fullName);
                    _workbookFinanceModeCache.Remove(fullName);
                    _workbookSilentRegistered.Remove(fullName);
                }
                string shortName = Convert.ToString(wb.Name) ?? string.Empty;
                if (!string.IsNullOrEmpty(shortName))
                {
                    _workbookPrefixCache.Remove(shortName);
                    _workbookFinanceModeCache.Remove(shortName);
                    _workbookSilentRegistered.Remove(shortName);
                }
            }
            catch { }
        }

        public void Execute(string tag)
        {
            switch (tag)
            {
                case "LoadModelStyles":
                    LoadModelStyles(useUnprefixed: false);
                    break;
                case "LoadFinanceStyles":
                    LoadFinanceStyles(confirmIfExists: true);
                    break;
                case "LoadFinanceSilent":
                    LoadFinanceFormatsSilent(notify: true);
                    break;
                case "ResetFinanceFormatPrompt":
                    ResetFinanceFormatPromptPreference();
                    break;
                case "ApplyProfileQuickStyles":
                    ToggleProfileQuickStyles(true);
                    break;
                case "ResetProfileQuickStyles":
                    ToggleProfileQuickStyles(false);
                    break;
                case "NormalAppearance":
                    ApplyAppearancePreset(useFreshExcelDefault: false);
                    break;
                case "ExcelDefaultAppearance":
                    ApplyAppearancePreset(useFreshExcelDefault: true);
                    break;
            }
        }

        public void LoadModelStyles(bool useUnprefixed)
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            var defs = ModelStyleCatalog.All;
            var existingNames = GetWorkbookStyleNames(wb);

            // Check collisions only against OKO's own target custom styles (never prompt for Excel's untouched built-in defaults).
            var collisions = defs
                .Select(d => ModelStyleCatalog.GetStyleName(d, useUnprefixed))
                .Where(n => existingNames.Contains(n))
                .ToList();

            if (collisions.Count > 0)
            {
                string preview = string.Join(", ", collisions.Take(10)) + (collisions.Count > 10 ? $" (+{collisions.Count - 10} more)" : "");
                if (!UiPrompts.ShowConfirm("OKO - Update Existing Model Styles",
                    $"The active workbook already contains {collisions.Count} matching OKO model style(s): {preview}.\n\n" +
                    "Updating existing style definitions may change the appearance of cells currently using them. Unrelated styles will be preserved.\n\nProceed?"))
                {
                    return;
                }
            }

            // Read live Page Layout -> Colors so the colour-source dialog can show real workbook swatches alongside OKO profile swatches.
            TryReadWorkbookThemeColors(wb, out WorkbookThemeColors workbookTheme);

            ModelStylesColorChoice colorChoice = UiPrompts.PromptModelStylesColorSource(_ctrl.Profile, workbookTheme);
            if (colorChoice == ModelStylesColorChoice.Cancel)
            {
                return;
            }
            if (colorChoice == ModelStylesColorChoice.AdoptWorkbookColors && workbookTheme == null)
            {
                UiPrompts.ShowWarning("OKO - Model Styles",
                    "Could not read this workbook's Page Layout -> Colors theme. Choose OKO profile colours instead.");
                return;
            }

            ProfileConfig effectiveProfile = colorChoice == ModelStylesColorChoice.AdoptWorkbookColors
                ? workbookTheme.BuildAdoptedProfile(_ctrl.Profile)
                : _ctrl.Profile;

            ReadWorkbookNormalFont(wb, out string baseFontName, out double baseFontSize);

            // Snapshot Excel's pre-OKO built-in styles (and pre-OKO Page Layout -> Colors when overwriting the theme)
            // into CustomXMLParts before mutating anything so Restore Built-in Excel Styles can revert cleanly.
            string marker = string.IsNullOrWhiteSpace(_ctrl.Profile.ModelBackupMarker)
                ? ProfileConfig.DefaultModelBackupMarker
                : _ctrl.Profile.ModelBackupMarker;
            string preBackupStylesXml = CaptureOrPreserveQuickStylesBackupBeforeBuiltInOverwrite(
                wb, marker, out dynamic priorBackupPart, out string priorThemeColorsAttr);

            string themeBackupAttr = !string.IsNullOrWhiteSpace(priorThemeColorsAttr)
                ? priorThemeColorsAttr
                : (colorChoice == ModelStylesColorChoice.OverwriteWorkbookTheme && workbookTheme != null
                    ? workbookTheme.SerializeToBackupAttribute()
                    : null);

            bool origUpdating = true;
            bool hasUpdating = false;
            try
            {
                origUpdating = Convert.ToBoolean(_ctrl.App.ScreenUpdating);
                hasUpdating = true;
                _ctrl.App.ScreenUpdating = false;
            }
            catch { }

            try
            {
                // 0. Optionally overwrite workbook Page Layout -> Colors with OKO profile colours
                if (colorChoice == ModelStylesColorChoice.OverwriteWorkbookTheme)
                {
                    WorkbookThemeColors targetTheme = WorkbookThemeColors.FromProfile(_ctrl.Profile);
                    string schemeName = _ctrl.Profile.HasBrandProfile && !string.IsNullOrWhiteSpace(_ctrl.Profile.Label)
                        ? "OKO - " + _ctrl.Profile.Label
                        : "OKO Neutral Default";
                    TryApplyWorkbookThemeColors(wb, targetTheme, schemeName);
                }

                // 1. Create / update all 27 compact _* OKO model styles
                foreach (ModelStyleDefinition def in defs)
                {
                    string styleName = ModelStyleCatalog.GetStyleName(def, useUnprefixed);
                    dynamic style = GetOrAddStyle(wb, styleName);
                    ApplyModelStyleDefinition(style, def, effectiveProfile, baseFontName, baseFontSize);
                }

                // 2. Overwrite Excel's 15 overlapping built-in model styles in place (Title, Heading 1-4, Input, Output,
                //    Calculation, Total, Check Cell, Note, Explanatory Text, Good, Neutral, Bad) so native Excel styles match OKO!
                if (!useUnprefixed)
                {
                    foreach (ModelStyleDefinition def in ModelStyleCatalog.BuiltInOverlappingStyles)
                    {
                        if (!WorkbookHasStyle(wb, def.UnprefixedName)) continue;
                        try
                        {
                            dynamic builtInStyle = wb.Styles[def.UnprefixedName];
                            ApplyModelStyleDefinition(builtInStyle, def, effectiveProfile, baseFontName, baseFontSize);
                        }
                        catch { }
                    }
                }

                // Refresh the Custom XML backup signature (including original themeColors if overwritten) so Restore Built-in Excel Styles restores cleanly.
                PersistQuickStylesBackupAfterBuiltInOverwrite(wb, marker, preBackupStylesXml, priorBackupPart, themeBackupAttr);

                // 3. Migrate cells using legacy A_* model styles to their new _* equivalents, then delete the legacy A_* styles
                //    (preserving legacy styles on any workbook with protected sheets that could not be safely migrated).
                if (!useUnprefixed)
                {
                    MigrateAndDeleteLegacyModelStyles(wb, existingNames);
                }
            }
            finally
            {
                if (hasUpdating) { try { _ctrl.App.ScreenUpdating = origUpdating; } catch { } }
                ComHelper.SafeRelease((object)priorBackupPart);
            }

            string prefix = useUnprefixed ? string.Empty : ModelStyleCatalog.DefaultPrefix;
            string prefixKey = GetActiveWorkbookKey();
            if (!string.IsNullOrEmpty(prefixKey))
            {
                if (_workbookPrefixCache.Count >= 64 && !_workbookPrefixCache.ContainsKey(prefixKey))
                {
                    _workbookPrefixCache.Clear();
                }
                _workbookPrefixCache[prefixKey] = prefix;
            }
            SaveWorkbookPrefixProperty(wb, prefix);
            try { wb.CustomDocumentProperties[LegacyModelStylePrefixPropertyName].Delete(); } catch { }
        }

        private void ApplyModelStyleDefinition(dynamic style, ModelStyleDefinition def, ProfileConfig profile, string baseFontName, double baseFontSize)
        {
            // Strictly preserve number format, alignment, wrapping, and protection!
            style.IncludeNumber = false;
            style.IncludeAlignment = false;
            style.IncludeProtection = false;
            style.IncludeFont = true;
            style.IncludePatterns = true;
            style.IncludeBorder = true;

            style.Font.Name = baseFontName;
            style.Font.Size = Math.Max(6.0, baseFontSize + def.SizeOffsetPt);
            style.Font.Bold = def.Bold;
            style.Font.Italic = def.Italic;
            try { style.Font.TintAndShade = 0.0; } catch { }
            style.Font.Color = ColorPalette.ToOleColor(def.ResolveFontColor(profile));

            Color? fill = def.ResolveFillColor(profile);
            if (fill.HasValue)
            {
                style.Interior.Pattern = 1; // xlPatternSolid
                try { style.Interior.TintAndShade = 0.0; } catch { }
                style.Interior.Color = ColorPalette.ToOleColor(fill.Value);
            }
            else
            {
                style.Interior.Pattern = -4142; // xlPatternNone
            }

            ApplyFourBorders(style, def.LeftBorder, def.TopBorder, def.BottomBorder, def.RightBorder, ColorPalette.ToOleColor(def.ResolveBorderColor(profile)));
        }

        private static bool TryReadWorkbookThemeColors(dynamic wb, out WorkbookThemeColors themeColors)
        {
            themeColors = null;
            dynamic themeObj = null;
            dynamic schemeObj = null;
            try
            {
                themeObj = wb.Theme;
                if (themeObj == null) return false;
                schemeObj = themeObj.ThemeColorScheme;
                if (schemeObj == null) return false;

                int[] oleSlots = new int[12];
                for (int i = 1; i <= 12; i++)
                {
                    dynamic tc = null;
                    try
                    {
                        tc = schemeObj.Colors(i);
                        if (tc == null) return false;
                        oleSlots[i - 1] = Convert.ToInt32(tc.RGB);
                    }
                    finally
                    {
                        ComHelper.SafeRelease((object)tc);
                    }
                }
                themeColors = WorkbookThemeColors.FromOleSlots(oleSlots);
                return true;
            }
            catch
            {
                themeColors = null;
                return false;
            }
            finally
            {
                ComHelper.SafeRelease((object)schemeObj);
                ComHelper.SafeRelease((object)themeObj);
            }
        }

        private static bool TryApplyWorkbookThemeColors(dynamic wb, WorkbookThemeColors themeColors, string schemeName)
        {
            if (wb == null || themeColors == null) return false;
            dynamic themeObj = null;
            dynamic schemeObj = null;
            string tempXmlPath = null;
            try
            {
                themeObj = wb.Theme;
                if (themeObj == null) return false;
                schemeObj = themeObj.ThemeColorScheme;
                if (schemeObj == null) return false;

                // Prefer atomic DrawingML .Load(xmlPath) so Page Layout -> Colors gets both all 12 slots and the scheme name.
                try
                {
                    string tempDir = System.IO.Path.Combine(SettingsStore.GetDefaultDataDirectory(), "Temp");
                    if (!LocalPathGuard.TryValidateLocalPath(tempDir, out string safeTempDir, out _))
                    {
                        throw new System.IO.IOException("Temp directory failed local path guard.");
                    }
                    System.IO.Directory.CreateDirectory(safeTempDir);
                    if ((new System.IO.DirectoryInfo(safeTempDir).Attributes & System.IO.FileAttributes.ReparsePoint) != 0)
                    {
                        throw new System.IO.IOException("Temp directory is a reparse point.");
                    }
                    tempXmlPath = System.IO.Path.Combine(safeTempDir, "OKOTheme_" + Guid.NewGuid().ToString("N") + ".xml");
                    using (var fs = new System.IO.FileStream(tempXmlPath, System.IO.FileMode.CreateNew, System.IO.FileAccess.Write, System.IO.FileShare.Read))
                    using (var sw = new System.IO.StreamWriter(fs, new UTF8Encoding(false)))
                    {
                        sw.Write(themeColors.BuildDrawingMlColorSchemeXml(schemeName));
                    }
                    schemeObj.Load(tempXmlPath);
                    return true;
                }
                catch
                {
                    // Fallback: assign each MsoThemeColorSchemeIndex slot (1..12) RGB directly.
                    Color[] slots = themeColors.ToSlotArray();
                    for (int i = 1; i <= 12; i++)
                    {
                        dynamic tc = null;
                        try
                        {
                            tc = schemeObj.Colors(i);
                            if (tc != null)
                            {
                                tc.RGB = ColorPalette.ToOleColor(slots[i - 1]);
                            }
                        }
                        finally
                        {
                            ComHelper.SafeRelease((object)tc);
                        }
                    }
                    return true;
                }
            }
            catch
            {
                return false;
            }
            finally
            {
                ComHelper.SafeRelease((object)schemeObj);
                ComHelper.SafeRelease((object)themeObj);
                if (!string.IsNullOrEmpty(tempXmlPath))
                {
                    try { if (System.IO.File.Exists(tempXmlPath)) System.IO.File.Delete(tempXmlPath); } catch { }
                }
            }
        }

        private string CaptureOrPreserveQuickStylesBackupBeforeBuiltInOverwrite(
            dynamic wb,
            string marker,
            out dynamic priorBackupPart,
            out string priorThemeColorsAttr)
        {
            priorBackupPart = null;
            priorThemeColorsAttr = null;
            try
            {
                priorBackupPart = FindQuickStyleBackupXmlPart(wb, marker);
                if (priorBackupPart != null)
                {
                    string existingXml = Convert.ToString(priorBackupPart.XML);
                    priorThemeColorsAttr = ExtractXmlAttribute(existingXml, "themeColors");
                    string inner = ExtractInnerStylesXml(existingXml);
                    if (!string.IsNullOrWhiteSpace(inner)) return inner;
                }
                return CaptureBuiltInQuickStylesBackupXml(wb);
            }
            catch
            {
                return null;
            }
        }

        private void PersistQuickStylesBackupAfterBuiltInOverwrite(
            dynamic wb,
            string marker,
            string preBackupStylesXml,
            dynamic priorBackupPart,
            string themeBackupAttr)
        {
            if (string.IsNullOrWhiteSpace(preBackupStylesXml)) return;
            dynamic addParts = null;
            dynamic completedPart = null;
            try
            {
                string signature = ComputeQuickStylesSignature(wb);
                string themeAttrSegment = !string.IsNullOrWhiteSpace(themeBackupAttr)
                    ? $" themeColors=\"{SecurityEscape(themeBackupAttr)}\""
                    : string.Empty;
                string fullXml =
                    $"<OKOProfileQuickStyles xmlns=\"{QuickStyleBackupXmlNamespace}\" marker=\"{SecurityEscape(marker)}\" " +
                    $"profile=\"{SecurityEscape(_ctrl.Profile.Label)}\" signature=\"{signature}\"{themeAttrSegment}>" +
                    preBackupStylesXml +
                    "</OKOProfileQuickStyles>";
                addParts = wb.CustomXMLParts;
                if (addParts == null) return;
                completedPart = addParts.Add(fullXml);
                if (completedPart != null &&
                    string.Equals(ExtractXmlAttribute(Convert.ToString(completedPart.XML), "signature"), signature, StringComparison.Ordinal) &&
                    priorBackupPart != null)
                {
                    try { priorBackupPart.Delete(); } catch { }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)completedPart);
                ComHelper.SafeRelease((object)addParts);
            }
        }

        private void MigrateAndDeleteLegacyModelStyles(dynamic wb, HashSet<string> existingStyleNames)
        {
            var legacyMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (string existing in existingStyleNames)
            {
                if (ModelStyleCatalog.TryMapLegacyStyleToCompact(existing, out string newCompact))
                {
                    legacyMap[existing] = newCompact;
                }
            }
            if (legacyMap.Count == 0) return;

            bool anyProtectedSheet = false;
            var failedLegacyStyles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            bool origUpdating = true;
            bool hasUpdating = false;
            try
            {
                origUpdating = Convert.ToBoolean(_ctrl.App.ScreenUpdating);
                hasUpdating = true;
                _ctrl.App.ScreenUpdating = false;
            }
            catch { }

            try
            {
                dynamic worksheets = null;
                try { worksheets = wb.Worksheets; } catch { }
                if (worksheets != null)
                {
                    foreach (dynamic ws in worksheets)
                    {
                        bool isProtected = false;
                        try { isProtected = Convert.ToBoolean(ws.ProtectContents); } catch { }
                        if (isProtected)
                        {
                            anyProtectedSheet = true;
                            continue;
                        }

                        dynamic used = null;
                        try { used = ws.UsedRange; } catch { }
                        if (used == null) continue;

                        try
                        {
                            long cellCount = 0;
                            try { cellCount = Convert.ToInt64(used.CountLarge); } catch { }
                            bool usedRowFastPath = false;
                            if (cellCount > 2000L)
                            {
                                try
                                {
                                    foreach (dynamic row in used.Rows)
                                    {
                                        object rowStyleObj = null;
                                        try { rowStyleObj = row.Style; } catch { }
                                        if (rowStyleObj != null && !(rowStyleObj is DBNull))
                                        {
                                            string rowStyleName = null;
                                            try { rowStyleName = Convert.ToString(((dynamic)rowStyleObj).Name); } catch { }
                                            if (!string.IsNullOrEmpty(rowStyleName) && legacyMap.TryGetValue(rowStyleName, out string rowTarget))
                                            {
                                                try { row.Style = rowTarget; }
                                                catch { failedLegacyStyles.Add(rowStyleName); }
                                            }
                                            continue;
                                        }
                                        MigrateRangeCellsFromLegacyStyles(row.Cells, legacyMap, failedLegacyStyles);
                                    }
                                    usedRowFastPath = true;
                                }
                                catch { }
                            }
                            if (!usedRowFastPath)
                            {
                                MigrateRangeCellsFromLegacyStyles(used.Cells, legacyMap, failedLegacyStyles);
                            }
                        }
                        catch
                        {
                            anyProtectedSheet = true;
                        }
                    }
                }

                // Delete migrated legacy A_* styles only when every worksheet was safely scanned (preventing silent Normal reset on protected sheets).
                if (!anyProtectedSheet)
                {
                    foreach (string legacyName in legacyMap.Keys)
                    {
                        if (failedLegacyStyles.Contains(legacyName)) continue;
                        try
                        {
                            if (WorkbookHasStyle(wb, legacyName))
                            {
                                wb.Styles[legacyName].Delete();
                            }
                        }
                        catch { }
                    }
                }
            }
            finally
            {
                if (hasUpdating)
                {
                    try { _ctrl.App.ScreenUpdating = origUpdating; } catch { }
                }
            }

            if (anyProtectedSheet || failedLegacyStyles.Count > 0)
            {
                UiPrompts.ShowInfo("OKO - Legacy Model Styles",
                    "Installed OKO model styles and migrated unprotected sheets. One or more legacy A_* styles were kept because this workbook contains protected sheets or locked cells.");
            }
        }

        private static void MigrateRangeCellsFromLegacyStyles(
            dynamic cells,
            Dictionary<string, string> legacyMap,
            HashSet<string> failedLegacyStyles)
        {
            foreach (dynamic cell in cells)
            {
                string curStyleName = null;
                try { curStyleName = Convert.ToString(cell.Style.Name); } catch { }
                if (!string.IsNullOrEmpty(curStyleName) && legacyMap.TryGetValue(curStyleName, out string targetCompact))
                {
                    try
                    {
                        cell.Style = targetCompact;
                    }
                    catch
                    {
                        failedLegacyStyles.Add(curStyleName);
                    }
                }
            }
        }

        public void InstallWorkbookPaletteColors(bool notify = true)
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;
            ApplyPaletteSlots(wb);
            if (notify)
            {
                UiPrompts.ShowInfo("OKO - Workbook Palette",
                    "Updated workbook palette slots 10 (Positive) and 11 (Negative) in the active workbook.");
            }
        }

        private void ApplyPaletteSlots(dynamic wb)
        {
            try
            {
                wb.Colors[10] = ColorPalette.ToOleColor(_ctrl.Profile.Palette.GetColor(SwatchKind.Positive));
                wb.Colors[11] = ColorPalette.ToOleColor(_ctrl.Profile.Palette.GetColor(SwatchKind.Negative));
            }
            catch { }
        }

        public bool LoadFinanceStyles(bool confirmIfExists = true)
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return false;

            var defs = FinanceStyleCatalog.Build(_ctrl.Profile.DefaultCurrencySymbol);
            var existingNames = GetWorkbookStyleNames(wb);
            var collisions = defs.Select(d => d.Name).Where(n => existingNames.Contains(n)).ToList();

            if (confirmIfExists && collisions.Count > 0)
            {
                if (!UiPrompts.ShowConfirm("OKO - Update Finance Styles",
                    $"The active workbook already contains {collisions.Count} matching __ finance style(s).\n\n" +
                    "Updating them refreshes their number formats only while preserving all unrelated styles and cell formatting. Proceed?"))
                {
                    return false;
                }
            }

            // Do not overwrite workbook palette slots 10/11 (none of the 26 __* finance styles use [Color10]/[Color11]).
            bool origUpdating = true;
            bool hasUpdating = false;
            try
            {
                origUpdating = Convert.ToBoolean(_ctrl.App.ScreenUpdating);
                hasUpdating = true;
                _ctrl.App.ScreenUpdating = false;
            }
            catch { }

            try
            {
                foreach (FinanceStyleDefinition def in defs)
                {
                    dynamic style = GetOrAddStyle(wb, def.Name);
                    // __ finance styles strictly include NUMBER FORMAT ONLY!
                    style.IncludeNumber = true;
                    style.IncludeFont = false;
                    style.IncludeAlignment = false;
                    style.IncludeBorder = false;
                    style.IncludePatterns = false;
                    style.IncludeProtection = false;
                    style.NumberFormat = def.NumberFormat;
                }
            }
            finally
            {
                if (hasUpdating) { try { _ctrl.App.ScreenUpdating = origUpdating; } catch { } }
            }

            SaveWorkbookFinanceFormatMode(wb, FinanceFormatSetupMode.FinanceStyles);
            return true;
        }

        /// <summary>
        /// Registers the distinct Finance catalog custom number formats into Excel's live workbook
        /// Format Cells (Ctrl+1 -> Custom) list via a single transient style deleted immediately in finally.
        /// Leaves zero Cell Styles behind, adds zero worksheets, and leaves workbook palette slots untouched.
        /// </summary>
        public bool LoadFinanceFormatsSilent(bool notify = true)
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return false;

            IReadOnlyList<string> formats = FinanceStyleCatalog.BuildDistinctNumberFormats(_ctrl.Profile.DefaultCurrencySymbol);
            string tempStyleName = "__OKOSilentFmt_" + Guid.NewGuid().ToString("N").Substring(0, 8);
            int registered = 0;

            bool origUpdating = true;
            bool hasUpdating = false;
            try
            {
                origUpdating = Convert.ToBoolean(_ctrl.App.ScreenUpdating);
                hasUpdating = true;
                _ctrl.App.ScreenUpdating = false;
            }
            catch { }

            dynamic tmpStyle = null;
            try
            {
                tmpStyle = wb.Styles.Add(tempStyleName);
                try { tmpStyle.IncludeNumber = true; } catch { }
                try { tmpStyle.IncludeFont = false; } catch { }
                try { tmpStyle.IncludeAlignment = false; } catch { }
                try { tmpStyle.IncludeBorder = false; } catch { }
                try { tmpStyle.IncludePatterns = false; } catch { }
                try { tmpStyle.IncludeProtection = false; } catch { }

                foreach (string fmt in formats)
                {
                    tmpStyle.NumberFormat = fmt;
                    registered++;
                }
            }
            catch (Exception ex)
            {
                if (notify)
                {
                    UiPrompts.ShowWarning("OKO - Finance Silent",
                        "Could not register finance number formats in this workbook: " + ex.Message);
                }
                return false;
            }
            finally
            {
                if (tmpStyle != null)
                {
                    try { tmpStyle.Delete(); } catch { }
                    ComHelper.SafeRelease((object)tmpStyle);
                }
                if (hasUpdating)
                {
                    try { _ctrl.App.ScreenUpdating = origUpdating; } catch { }
                }
            }

            MarkWorkbookSilentRegistered(wb);
            SaveWorkbookFinanceFormatMode(wb, FinanceFormatSetupMode.SilentNumberFormats);

            if (notify)
            {
                UiPrompts.ShowInfo("OKO - Finance Silent",
                    $"Registered {registered} finance number formats for Format Cells (Ctrl+1 -> Custom) in this session without adding Cell Styles or changing workbook palette colours.\n\n" +
                    "Excel saves whichever formats are applied to cells; reopening the workbook will refresh them automatically when you use OKO Formats.");
            }
            return true;
        }

        public void ResetFinanceFormatPromptPreference()
        {
            _ctrl.SetFinanceFormatPreference(FinanceFormatSetupMode.Ask);
            UiPrompts.ShowInfo("OKO - Finance Formats",
                "Cleared your remembered OKO Formats preference. New workbooks will ask again on first click between Number Formats Only (Ctrl+1), Finance Styles (__*), and Format Selection Only.");
        }

        public bool EnsureFinanceFormatSetupForOkoFormats()
        {
            dynamic wb;
            try { wb = _ctrl.App.ActiveWorkbook; }
            catch { return true; }
            if (wb == null) return true;

            FinanceFormatSetupMode wbMode = ReadWorkbookFinanceFormatMode(wb);
            if (wbMode == FinanceFormatSetupMode.FinanceStyles || wbMode == FinanceFormatSetupMode.FormatSelectionOnly)
            {
                return true;
            }
            if (wbMode == FinanceFormatSetupMode.SilentNumberFormats)
            {
                if (!IsWorkbookSilentRegistered(wb))
                {
                    if (!LoadFinanceFormatsSilent(notify: false))
                    {
                        MarkWorkbookSilentRegistered(wb);
                    }
                }
                return true;
            }

            // Workbooks that already contain __ finance styles (e.g. from an earlier version) do not re-prompt.
            if (WorkbookHasAnyFinanceStyle(wb))
            {
                CacheWorkbookFinanceFormatMode(wb, FinanceFormatSetupMode.FinanceStyles);
                return true;
            }

            FinanceFormatSetupMode globalPref = _ctrl.FinanceFormatPreference;
            if (globalPref == FinanceFormatSetupMode.SilentNumberFormats)
            {
                if (!LoadFinanceFormatsSilent(notify: false))
                {
                    CacheWorkbookFinanceFormatMode(wb, FinanceFormatSetupMode.FormatSelectionOnly);
                }
                return true;
            }
            if (globalPref == FinanceFormatSetupMode.FinanceStyles)
            {
                return LoadFinanceStyles(confirmIfExists: false);
            }
            if (globalPref == FinanceFormatSetupMode.FormatSelectionOnly)
            {
                SaveWorkbookFinanceFormatMode(wb, FinanceFormatSetupMode.FormatSelectionOnly);
                return true;
            }

            FinanceFormatPromptResult choice = UiPrompts.PromptFinanceFormatMode();
            if (choice == null || choice.Action == FinanceFormatPromptAction.Cancel)
            {
                return false;
            }

            switch (choice.Action)
            {
                case FinanceFormatPromptAction.NumberFormatsOnly:
                    if (choice.RememberForFutureWorkbooks)
                    {
                        _ctrl.SetFinanceFormatPreference(FinanceFormatSetupMode.SilentNumberFormats);
                    }
                    if (!LoadFinanceFormatsSilent(notify: false))
                    {
                        CacheWorkbookFinanceFormatMode(wb, FinanceFormatSetupMode.FormatSelectionOnly);
                        UiPrompts.ShowWarning("OKO - Finance Silent",
                            "Could not pre-register custom number formats into Ctrl+1 for this workbook. Formatting the selection directly.");
                    }
                    return true;

                case FinanceFormatPromptAction.FinanceStyles:
                    if (choice.RememberForFutureWorkbooks)
                    {
                        _ctrl.SetFinanceFormatPreference(FinanceFormatSetupMode.FinanceStyles);
                    }
                    return LoadFinanceStyles(confirmIfExists: true);

                case FinanceFormatPromptAction.FormatSelectionOnly:
                    if (choice.RememberForFutureWorkbooks)
                    {
                        _ctrl.SetFinanceFormatPreference(FinanceFormatSetupMode.FormatSelectionOnly);
                    }
                    // Keep FormatSelectionOnly strictly in memory (zero CustomDocumentProperties write / zero workbook dirtying).
                    CacheWorkbookFinanceFormatMode(wb, FinanceFormatSetupMode.FormatSelectionOnly);
                    return true;

                default:
                    return false;
            }
        }

        public void ApplyModelRole(string roleKey)
        {
            if (string.Equals(roleKey, "Normal", StringComparison.OrdinalIgnoreCase))
            {
                ApplyAppearancePreset(useFreshExcelDefault: false);
                return;
            }
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("OKO - Model Styles", "Select a cell range first.");
                return;
            }
            ModelStyleDefinition def = ModelStyleCatalog.FindByRoleKey(roleKey);
            if (def == null) return;

            dynamic wb = rng.Worksheet.Parent;
            string prefix = ResolveWorkbookPrefix(wb);
            string targetName = ModelStyleCatalog.GetStyleNameForPrefix(def, prefix);

            if (!WorkbookHasStyle(wb, targetName))
            {
                if (UiPrompts.ShowConfirm("OKO - Model Style Not Loaded",
                    $"Style '{targetName}' is not loaded in this workbook yet. Load the OKO Model Styles now?", isWarning: false))
                {
                    bool loadUnprefixed = string.IsNullOrEmpty(prefix);
                    LoadModelStyles(loadUnprefixed);
                    prefix = ResolveWorkbookPrefix(wb);
                    targetName = ModelStyleCatalog.GetStyleNameForPrefix(def, prefix);
                }
                else
                {
                    return;
                }
            }

            if (!WorkbookHasStyle(wb, targetName))
            {
                UiPrompts.ShowWarning("OKO - Model Styles", $"Style '{targetName}' is unavailable in this workbook.");
                return;
            }

            dynamic styleObj = wb.Styles[targetName];
            styleObj.IncludeNumber = false;
            styleObj.IncludeAlignment = false;
            styleObj.IncludeProtection = false;
            styleObj.IncludeFont = true;
            styleObj.IncludePatterns = true;
            styleObj.IncludeBorder = true;

            AssignStyleIncludingHiddenRows(rng, targetName);
        }

        /// <summary>
        /// Profile Quick Styles (19 built-in Excel Quick Styles):
        /// - ON: Updates existing matching Quick Styles using workbook Normal font/base size + profile colours,
        ///   persisting backup metadata and a SHA-256 property signature in workbook Custom XML (ModelBackupMarker).
        /// - OFF: Checks the stored signature against current styles (prompting if later manual changes were made),
        ///   installs fresh Excel default definitions for the 19 Quick Styles, and removes the Custom XML backup.
        /// </summary>
        public void ToggleProfileQuickStyles(bool enable)
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            string marker = string.IsNullOrWhiteSpace(_ctrl.Profile.ModelBackupMarker)
                ? ProfileConfig.DefaultModelBackupMarker
                : _ctrl.Profile.ModelBackupMarker;

            if (!enable)
            {
                bool showedModifiedWarning = false;
                string backupXml = null;
                dynamic existingPart = null;
                try
                {
                    existingPart = FindQuickStyleBackupXmlPart(wb, marker);
                    if (existingPart != null)
                    {
                        backupXml = Convert.ToString(existingPart.XML);
                        string storedSignature = ExtractXmlAttribute(backupXml, "signature");
                        string currentSignature = ComputeQuickStylesSignature(wb);
                        if (!string.IsNullOrEmpty(storedSignature) &&
                            !string.Equals(storedSignature, currentSignature, StringComparison.OrdinalIgnoreCase))
                        {
                            showedModifiedWarning = true;
                            if (!UiPrompts.ShowConfirm("OKO - Restore Built-in Excel Styles",
                                "One or more built-in Excel styles appear to have been modified since the profile was applied.\n\n" +
                                "Restoring built-in Excel styles will overwrite later edits on those 19 styles. Continue?"))
                            {
                                return;
                            }
                        }
                    }
                    else
                    {
                        if (!UiPrompts.ShowConfirm("OKO - Restore Built-in Excel Styles",
                            "No OKO style backup was found in this workbook.\n\n" +
                            "Continuing will reset Excel's 19 built-in styles (including Normal) to fresh blank-workbook defaults. Continue?"))
                        {
                            return;
                        }
                    }
                }
                finally
                {
                    ComHelper.SafeRelease((object)existingPart);
                }

                // Restore original Page Layout -> Colors theme first if our backup captured a pre-OKO theme overwrite.
                bool restoredTheme = false;
                string savedThemeAttr = ExtractXmlAttribute(backupXml, "themeColors");
                if (WorkbookThemeColors.TryParseBackupAttribute(savedThemeAttr, out WorkbookThemeColors origTheme))
                {
                    restoredTheme = TryApplyWorkbookThemeColors(wb, origTheme, "Restored Workbook Theme");
                }

                // Prefer restoring the workbook's exact original styles from the saved <Styles> backup (zero temp workbook spawn!).
                bool restored = TryRestoreBuiltInQuickStylesFromBackupXml(wb, backupXml, out bool hadBackupStyles);
                if (!hadBackupStyles)
                {
                    restored = ResetBuiltInQuickStylesToFreshExcelDefaults(wb);
                }
                if (restored)
                {
                    DeleteQuickStyleBackupXmlParts(wb, marker);
                    if (!showedModifiedWarning)
                    {
                        UiPrompts.ShowInfo("OKO - Restore Built-in Excel Styles",
                            hadBackupStyles
                                ? (restoredTheme
                                    ? "Restored the workbook's original built-in Excel Cell Styles and Page Layout -> Colors theme from backup."
                                    : "Restored the workbook's original built-in Excel Cell Styles from backup.")
                                : "Restored built-in Excel Cell Styles to fresh Excel defaults.");
                    }
                }
                return;
            }

            if (!_ctrl.Profile.HasBrandProfile)
            {
                UiPrompts.ShowInfo("OKO - Apply Brand to Built-in Styles", "No valid external brand profile is loaded.");
                return;
            }

            if (!UiPrompts.ShowConfirm("OKO - Apply Brand to Built-in Styles",
                $"Apply brand colours from '{_ctrl.Profile.Label}' to Excel's 19 built-in Cell Styles (with WCAG-readable contrast) using this workbook's Normal font and size?"))
            {
                return;
            }

            // Persist and verify recovery metadata before the first style mutation.
            // If a backup already exists, preserve its original pre-brand <Styles> snapshot so re-applying refreshes styles safely.
            dynamic recoveryPart = null;
            dynamic completedPart = null;
            try
            {
                recoveryPart = FindQuickStyleBackupXmlPart(wb, marker);
                string preBackupStylesXml = null;
                if (recoveryPart != null)
                {
                    preBackupStylesXml = ExtractInnerStylesXml(Convert.ToString(recoveryPart.XML));
                }
                if (string.IsNullOrWhiteSpace(preBackupStylesXml))
                {
                    preBackupStylesXml = CaptureBuiltInQuickStylesBackupXml(wb);
                }

                string backupPrefix = $"<OKOProfileQuickStyles xmlns=\"{QuickStyleBackupXmlNamespace}\" marker=\"{SecurityEscape(marker)}\" profile=\"{SecurityEscape(_ctrl.Profile.Label)}\"";
                if (recoveryPart == null)
                {
                    dynamic parts = null;
                    try
                    {
                        parts = wb.CustomXMLParts;
                        recoveryPart = parts.Add(backupPrefix + " state=\"pending\">" + preBackupStylesXml + "</OKOProfileQuickStyles>");
                        if (recoveryPart == null || string.IsNullOrWhiteSpace(Convert.ToString(recoveryPart.XML)))
                            throw new InvalidOperationException("Recovery XML could not be verified.");
                    }
                    catch (Exception ex)
                    {
                        UiPrompts.ShowError("OKO - Apply Brand to Built-in Styles", "No styles were changed because recovery metadata could not be saved: " + ex.Message);
                        return;
                    }
                    finally
                    {
                        ComHelper.SafeRelease((object)parts);
                    }
                }

                ReadWorkbookNormalFont(wb, out string baseFontName, out double baseFontSize);
                Color paperColor = ModelStyleCatalog.ResolveRoleColor(_ctrl.Profile, ModelColorRole.Paper) ?? Color.White;
                var failures = new List<string>();
                int updatedCount = 0;

                foreach (BuiltInQuickStyleSpec spec in ModelStyleCatalog.BuiltInQuickStyles)
                {
                    if (!WorkbookHasStyle(wb, spec.Name)) continue; // Missing styles are skipped

                    dynamic style = wb.Styles[spec.Name];
                    try
                    {
                        Color? fill = ModelStyleCatalog.ResolveRoleColor(_ctrl.Profile, spec.FillColorRole);
                        bool hasBorder = spec.LeftBorder != BorderEdgeStyle.None ||
                                         spec.TopBorder != BorderEdgeStyle.None ||
                                         spec.BottomBorder != BorderEdgeStyle.None ||
                                         spec.RightBorder != BorderEdgeStyle.None;

                        // Built-in styles such as 'Title' and 'Heading 1' default to IncludePatterns=false
                        // (and 'Title' defaults to IncludeBorder=false). Enable IncludePatterns whenever a
                        // profile fill is specified so white/light text never renders on an unshaded cell.
                        style.IncludeFont = true;
                        style.IncludePatterns = fill.HasValue || TryReadStyleBool(() => style.IncludePatterns, false);
                        style.IncludeBorder = hasBorder || TryReadStyleBool(() => style.IncludeBorder, false);

                        style.Font.Name = baseFontName;
                        style.Font.Size = Math.Max(6.0, baseFontSize + spec.SizeOffsetPt);
                        style.Font.Bold = spec.Bold;
                        style.Font.Italic = spec.Italic;
                        style.Font.Underline = spec.Underline ? 2 : -4142; // xlUnderlineStyleSingle=2, xlUnderlineStyleNone=-4142

                        Color background = fill ?? paperColor;
                        Color fontColor;
                        if (spec.FillColorRole == ModelColorRole.Primary && fill.HasValue)
                        {
                            Color chosen = _ctrl.Profile.Palette.ChooseContrastingTextColor(fill.Value);
                            fontColor = ColorPalette.EnsureReadableOnBackground(chosen, fill.Value, 4.5);
                        }
                        else
                        {
                            Color rawFont = ModelStyleCatalog.ResolveRoleColor(_ctrl.Profile, spec.FontColorRole) ?? Color.Black;
                            fontColor = ColorPalette.EnsureReadableOnBackground(rawFont, background, 4.5);
                        }
                        try { style.Font.TintAndShade = 0.0; } catch { }
                        style.Font.Color = ColorPalette.ToOleColor(fontColor);

                        if (fill.HasValue)
                        {
                            style.Interior.Pattern = 1;
                            try { style.Interior.TintAndShade = 0.0; } catch { }
                            style.Interior.Color = ColorPalette.ToOleColor(fill.Value);
                        }
                        else
                        {
                            style.Interior.Pattern = -4142;
                        }

                        Color rawBorder = ModelStyleCatalog.ResolveRoleColor(_ctrl.Profile, spec.BorderColorRole) ?? _ctrl.Profile.Palette.GetColor(SwatchKind.Primary);
                        Color borderColor = ColorPalette.EnsureReadableOnBackground(
                            ColorPalette.EnsureReadableOnBackground(rawBorder, background, 3.0),
                            paperColor,
                            3.0);
                        ApplyFourBorders(style, spec.LeftBorder, spec.TopBorder, spec.BottomBorder, spec.RightBorder, ColorPalette.ToOleColor(borderColor));
                        updatedCount++;
                    }
                    catch (Exception ex) { failures.Add(spec.Name + ": " + ex.Message); }
                }

                if (failures.Count > 0)
                {
                    UiPrompts.ShowError("OKO - Apply Brand to Built-in Styles", "Some styles could not be applied. Recovery XML was retained. " + string.Join("; ", failures));
                    return;
                }

                // Hash the profiled font, fill, and border properties and persist backup XML in workbook CustomXMLParts
                string signature = ComputeQuickStylesSignature(wb);
                string fullXml =
                    $"<OKOProfileQuickStyles xmlns=\"{QuickStyleBackupXmlNamespace}\" marker=\"{SecurityEscape(marker)}\" " +
                    $"profile=\"{SecurityEscape(_ctrl.Profile.Label)}\" signature=\"{signature}\">" +
                    preBackupStylesXml +
                    "</OKOProfileQuickStyles>";

                dynamic addParts = null;
                try
                {
                    addParts = wb.CustomXMLParts;
                    completedPart = addParts.Add(fullXml);
                    if (!string.Equals(ExtractXmlAttribute(Convert.ToString(completedPart.XML), "signature"), signature, StringComparison.Ordinal))
                        throw new InvalidOperationException("Completed profile signature could not be verified.");
                    recoveryPart.Delete();
                    UiPrompts.ShowInfo("OKO - Apply Brand to Built-in Styles",
                        $"Applied '{_ctrl.Profile.Label}' colours to {updatedCount} built-in Excel style(s) with WCAG-readable contrast. Use 'Restore Built-in Excel Styles' anytime to revert.");
                }
                catch (Exception ex) { UiPrompts.ShowError("OKO - Apply Brand to Built-in Styles", "Styles were applied, but recovery metadata needs review. The original backup was retained. " + ex.Message); }
                finally
                {
                    ComHelper.SafeRelease((object)addParts);
                }
            }
            finally
            {
                ComHelper.SafeRelease((object)completedPart);
                ComHelper.SafeRelease((object)recoveryPart);
            }
        }

        private bool TryRestoreBuiltInQuickStylesFromBackupXml(dynamic wb, string backupXml, out bool hadBackupStyles)
        {
            hadBackupStyles = false;
            if (string.IsNullOrWhiteSpace(backupXml)) return false;

            var parsedStyles = new Dictionary<string, StyleAppearance>(StringComparer.OrdinalIgnoreCase);
            try
            {
                var doc = new XmlDocument { XmlResolver = null };
                using (var sr = new System.IO.StringReader(backupXml))
                using (var xr = XmlReader.Create(sr, new XmlReaderSettings
                {
                    DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null,
                    MaxCharactersInDocument = 4 * 1024 * 1024
                }))
                {
                    doc.Load(xr);
                }
                XmlNodeList nodes = doc.SelectNodes("//*[local-name()='Styles']/*[local-name()='Style']");
                if (nodes == null || nodes.Count == 0) return false;

                foreach (XmlNode node in nodes)
                {
                    if (!(node is XmlElement el)) continue;
                    string name = el.GetAttribute("name");
                    if (string.IsNullOrWhiteSpace(name)) continue;

                    var app = new StyleAppearance
                    {
                        FontName = el.GetAttribute("fontName"),
                        FontSize = double.TryParse(el.GetAttribute("fontSize"), NumberStyles.Float, CultureInfo.InvariantCulture, out double fs) ? fs : 11.0,
                        Bold = bool.TryParse(el.GetAttribute("bold"), out bool b) && b,
                        Italic = bool.TryParse(el.GetAttribute("italic"), out bool it) && it,
                        Underline = int.TryParse(el.GetAttribute("underline"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int ul) ? ul : -4142,
                        FontColor = int.TryParse(el.GetAttribute("fontColor"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int fc) ? fc : 0,
                        IncludeFont = !bool.TryParse(el.GetAttribute("includeFont"), out bool incF) || incF,
                        IncludePatterns = !bool.TryParse(el.GetAttribute("includePatterns"), out bool incP) || incP,
                        IncludeBorder = !bool.TryParse(el.GetAttribute("includeBorder"), out bool incB) || incB,
                        Pattern = int.TryParse(el.GetAttribute("fillPattern"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int pat) ? pat : -4142,
                        FillColor = int.TryParse(el.GetAttribute("fillColor"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int fillCol) ? fillCol : -1
                    };

                    string bordersAttr = el.GetAttribute("borders") ?? string.Empty;
                    foreach (string seg in bordersAttr.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        string[] parts = seg.Split(':');
                        if (parts.Length >= 2 && int.TryParse(parts[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out int edgeId))
                        {
                            if (string.Equals(parts[1], "none", StringComparison.OrdinalIgnoreCase))
                            {
                                app.Borders.Add(new[] { edgeId, -4142 });
                            }
                            else if (parts.Length >= 4 &&
                                int.TryParse(parts[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out int ls) &&
                                int.TryParse(parts[2], NumberStyles.Integer, CultureInfo.InvariantCulture, out int wt) &&
                                int.TryParse(parts[3], NumberStyles.Integer, CultureInfo.InvariantCulture, out int col))
                            {
                                app.Borders.Add(new[] { edgeId, ls, wt, col });
                            }
                        }
                    }
                    parsedStyles[name] = app;
                }
            }
            catch
            {
                return false;
            }

            if (parsedStyles.Count == 0) return false;
            hadBackupStyles = true;

            bool prevUpdating = true;
            try
            {
                try { prevUpdating = Convert.ToBoolean(_ctrl.App.ScreenUpdating); _ctrl.App.ScreenUpdating = false; } catch { }
                foreach (var kvp in parsedStyles)
                {
                    if (!WorkbookHasStyle(wb, kvp.Key)) continue;
                    WriteStyleAppearance(kvp.Value, wb.Styles[kvp.Key]);
                }
                return true;
            }
            catch (Exception ex)
            {
                try { _ctrl.App.ScreenUpdating = prevUpdating; } catch { }
                UiPrompts.ShowError("OKO - Restore Built-in Excel Styles",
                    "Could not restore built-in Excel Cell Styles from backup. Recovery XML was retained: " + ex.Message);
                return false;
            }
            finally
            {
                try { _ctrl.App.ScreenUpdating = prevUpdating; } catch { }
            }
        }

        private bool ResetBuiltInQuickStylesToFreshExcelDefaults(dynamic wb)
        {
            dynamic tempWb = null;
            bool prevAlerts = true;
            bool prevUpdating = true;
            bool prevEvents = true;
            string phase = "opening fresh defaults";
            string failureMessage = null;
            try
            {
                prevAlerts = Convert.ToBoolean(_ctrl.App.DisplayAlerts);
                prevUpdating = Convert.ToBoolean(_ctrl.App.ScreenUpdating);
                try { prevEvents = Convert.ToBoolean(_ctrl.App.EnableEvents); _ctrl.App.EnableEvents = false; } catch { }
                _ctrl.App.DisplayAlerts = false;
                _ctrl.App.ScreenUpdating = false;

                tempWb = _ctrl.App.Workbooks.Add(-4167); // xlWBATWorksheet
                // Excel creates its native Hyperlink style lazily, on first hyperlink use.
                if (WorkbookHasStyle(wb, "Hyperlink") && !WorkbookHasStyle(tempWb, "Hyperlink"))
                    tempWb.Worksheets[1].Hyperlinks.Add(tempWb.Worksheets[1].Range["A1"], "https://example.invalid");

                // Materialise defaults before closing the temporary workbook. Do not
                // interleave formatting dispatch objects belonging to two workbooks.
                var defaults = new Dictionary<string, StyleAppearance>();
                foreach (BuiltInQuickStyleSpec spec in ModelStyleCatalog.BuiltInQuickStyles)
                {
                    if (!WorkbookHasStyle(wb, spec.Name) || !WorkbookHasStyle(tempWb, spec.Name)) continue;
                    phase = "reading fresh style " + spec.Name;
                    defaults.Add(spec.Name, ReadStyleAppearance(tempWb.Styles[spec.Name]));
                }
                phase = "closing fresh defaults";
                tempWb.Close(false);
                ComHelper.SafeRelease((object)tempWb);
                tempWb = null;
                phase = "activating the target workbook";
                EnsureWorkbookActive(wb);
                foreach (var entry in defaults)
                {
                    phase = "resetting style " + entry.Key;
                    WriteStyleAppearance(entry.Value, wb.Styles[entry.Key]);
                    string expected = entry.Value.Describe();
                    string actual = DescribeQuickStyleAppearance(wb.Styles[entry.Key]);
                    if (expected != actual)
                        throw new InvalidOperationException("Fresh-default verification failed for '" + entry.Key + "'. Recovery metadata was retained.");
                }
                return true;
            }
            catch (Exception ex)
            {
                failureMessage = "Could not restore built-in Excel Cell Styles to fresh defaults while " + phase + ". Recovery XML was retained: " + ex.Message;
                return false;
            }
            finally
            {
                if (tempWb != null)
                {
                    try { tempWb.Close(false); } catch { }
                    ComHelper.SafeRelease((object)tempWb);
                }
                try { wb.Activate(); } catch { }
                try { _ctrl.App.EnableEvents = prevEvents; } catch { }
                try { _ctrl.App.DisplayAlerts = prevAlerts; } catch { }
                try { _ctrl.App.ScreenUpdating = prevUpdating; } catch { }
                if (failureMessage != null)
                {
                    UiPrompts.ShowError("OKO - Restore Built-in Excel Styles", failureMessage);
                }
            }
        }

        private static bool TryReadStyleBool(Func<object> getter, bool fallback)
        {
            try
            {
                object val = getter();
                return val != null ? Convert.ToBoolean(val) : fallback;
            }
            catch
            {
                return fallback;
            }
        }

        private sealed class StyleAppearance
        {
            public string FontName;
            public double FontSize, FontTint, FillTint;
            public bool Bold, Italic, IncludeFont = true, IncludePatterns = true, IncludeBorder = true;
            public int Underline, FontColor, Pattern, FillColor;
            public readonly List<int[]> Borders = new List<int[]>();
            public string Describe()
            {
                return string.Join("|", new[] { FontName, FontSize.ToString("F2", CultureInfo.InvariantCulture), Bold.ToString(), Italic.ToString(),
                    Underline.ToString(CultureInfo.InvariantCulture), FontColor.ToString(CultureInfo.InvariantCulture),
                    IncludeFont.ToString(), IncludePatterns.ToString(), IncludeBorder.ToString(),
                    Pattern.ToString(CultureInfo.InvariantCulture), FillColor.ToString(CultureInfo.InvariantCulture),
                    string.Join(",", Borders.Select(b => string.Join(":", b))) });
            }
        }

        private static StyleAppearance ReadStyleAppearance(dynamic style)
        {
            var result = new StyleAppearance {
                FontName = Convert.ToString(style.Font.Name), FontSize = Convert.ToDouble(style.Font.Size),
                Bold = Convert.ToBoolean(style.Font.Bold), Italic = Convert.ToBoolean(style.Font.Italic),
                Underline = Convert.ToInt32(style.Font.Underline), FontColor = Convert.ToInt32(style.Font.Color),
                FontTint = Convert.ToDouble(style.Font.TintAndShade),
                IncludeFont = TryReadStyleBool(() => style.IncludeFont, true),
                IncludePatterns = TryReadStyleBool(() => style.IncludePatterns, true),
                IncludeBorder = TryReadStyleBool(() => style.IncludeBorder, true),
                Pattern = Convert.ToInt32(style.Interior.Pattern), FillColor = -1
            };
            if (result.Pattern != -4142) { result.FillColor = Convert.ToInt32(style.Interior.Color); result.FillTint = Convert.ToDouble(style.Interior.TintAndShade); }
            foreach (int edgeId in StyleBorderSides)
            {
                int line = Convert.ToInt32(style.Borders[edgeId].LineStyle);
                result.Borders.Add(line == -4142 ? new int[] { edgeId, line } : new int[] { edgeId, line, Convert.ToInt32(style.Borders[edgeId].Weight), Convert.ToInt32(style.Borders[edgeId].Color) });
            }
            return result;
        }

        private static void WriteStyleAppearance(StyleAppearance source, dynamic target)
        {
            // Write Font/Interior/Borders BEFORE Include* flags because setting Interior.Pattern or Borders.LineStyle
            // in Excel COM implicitly flips IncludePatterns / IncludeBorder back to true.
            // Do not re-apply Font.TintAndShade / Interior.TintAndShade after writing resolved RGB Font.Color / Interior.Color.
            if (!string.IsNullOrEmpty(source.FontName)) target.Font.Name = source.FontName;
            if (source.FontSize > 0) target.Font.Size = source.FontSize;
            target.Font.Bold = source.Bold;
            target.Font.Italic = source.Italic;
            target.Font.Underline = source.Underline;
            target.Font.Color = source.FontColor;
            target.Interior.Pattern = source.Pattern;
            if (source.Pattern != -4142 && source.FillColor >= 0) { target.Interior.Color = source.FillColor; }
            foreach (int[] border in source.Borders)
            {
                target.Borders[border[0]].LineStyle = border[1];
                if (border.Length == 4) { target.Borders[border[0]].Weight = border[2]; target.Borders[border[0]].Color = border[3]; }
            }
            target.IncludeFont = source.IncludeFont;
            target.IncludePatterns = source.IncludePatterns;
            target.IncludeBorder = source.IncludeBorder;
        }

        private static string CaptureBuiltInQuickStylesBackupXml(dynamic wb)
        {
            var sb = new StringBuilder();
            sb.Append("<Styles>");
            foreach (BuiltInQuickStyleSpec spec in ModelStyleCatalog.BuiltInQuickStyles)
            {
                if (!WorkbookHasStyle(wb, spec.Name)) continue;
                try
                {
                    dynamic s = wb.Styles[spec.Name];
                    sb.Append("<Style name=\"").Append(SecurityEscape(spec.Name)).Append("\"");
                    sb.Append(" includeNumber=\"").Append(Convert.ToBoolean(s.IncludeNumber)).Append("\"");
                    sb.Append(" includeFont=\"").Append(Convert.ToBoolean(s.IncludeFont)).Append("\"");
                    sb.Append(" includeAlignment=\"").Append(Convert.ToBoolean(s.IncludeAlignment)).Append("\"");
                    sb.Append(" includeBorder=\"").Append(Convert.ToBoolean(s.IncludeBorder)).Append("\"");
                    sb.Append(" includePatterns=\"").Append(Convert.ToBoolean(s.IncludePatterns)).Append("\"");
                    sb.Append(" includeProtection=\"").Append(Convert.ToBoolean(s.IncludeProtection)).Append("\"");
                    sb.Append(" numberFormat=\"").Append(SecurityEscape(Convert.ToString(s.NumberFormat) ?? "General")).Append("\"");
                    sb.Append(" fontName=\"").Append(SecurityEscape(Convert.ToString(s.Font.Name) ?? string.Empty)).Append("\"");
                    sb.Append(" fontSize=\"").Append(Convert.ToDouble(s.Font.Size).ToString(CultureInfo.InvariantCulture)).Append("\"");
                    sb.Append(" bold=\"").Append(Convert.ToBoolean(s.Font.Bold)).Append("\"");
                    sb.Append(" italic=\"").Append(Convert.ToBoolean(s.Font.Italic)).Append("\"");
                    sb.Append(" underline=\"").Append(Convert.ToInt32(s.Font.Underline)).Append("\"");
                    sb.Append(" fontColor=\"").Append(Convert.ToInt32(s.Font.Color)).Append("\"");
                    int pat = Convert.ToInt32(s.Interior.Pattern);
                    sb.Append(" fillPattern=\"").Append(pat).Append("\"");
                    if (pat != -4142)
                    {
                        sb.Append(" fillColor=\"").Append(Convert.ToInt32(s.Interior.Color)).Append("\"");
                    }
                    sb.Append(" borders=\"").Append(SecurityEscape(DescribeFourBorders(s))).Append("\"");
                    sb.Append(" />");
                }
                catch (Exception ex) { throw new InvalidOperationException("Could not capture recovery data for '" + spec.Name + "'. No styles were changed.", ex); }
            }
            sb.Append("</Styles>");
            return sb.ToString();
        }

        private static string ComputeQuickStylesSignature(dynamic wb)
        {
            var sb = new StringBuilder();
            foreach (BuiltInQuickStyleSpec spec in ModelStyleCatalog.BuiltInQuickStyles)
            {
                if (!WorkbookHasStyle(wb, spec.Name)) continue;
                try
                {
                    sb.Append(spec.Name).Append('|').Append(DescribeQuickStyleAppearance(wb.Styles[spec.Name])).Append('\n');
                }
                catch (Exception ex) { throw new InvalidOperationException("Could not verify the appearance of '" + spec.Name + "'. Recovery metadata was retained.", ex); }
            }
            using (var sha = SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(Encoding.UTF8.GetBytes(sb.ToString()));
                return BitConverter.ToString(hash).Replace("-", string.Empty).ToLowerInvariant();
            }
        }

        private static string DescribeQuickStyleAppearance(dynamic style)
        {
            return ReadStyleAppearance(style).Describe();
        }

        private static string DescribeFourBorders(dynamic style)
        {
            var parts = new List<string>(4);
            foreach (int edgeId in StyleBorderSides)
            {
                try
                {
                    int ls = Convert.ToInt32(style.Borders[edgeId].LineStyle);
                    if (ls == -4142)
                    {
                        parts.Add($"{edgeId}:none");
                    }
                    else
                    {
                        int wt = Convert.ToInt32(style.Borders[edgeId].Weight);
                        int col = Convert.ToInt32(style.Borders[edgeId].Color);
                        parts.Add($"{edgeId}:{ls}:{wt}:{col}");
                    }
                }
                catch (Exception ex) { throw new InvalidOperationException("Could not read a style border.", ex); }
            }
            return string.Join(",", parts);
        }

        private static dynamic FindQuickStyleBackupXmlPart(dynamic wb, string marker)
        {
            dynamic parts = null;
            try
            {
                parts = wb.CustomXMLParts;
                int count = Convert.ToInt32(parts.Count);
                for (int i = 1; i <= count; i++)
                {
                    dynamic part = null;
                    bool matched = false;
                    try
                    {
                        part = parts[i];
                        string ns = string.Empty;
                        try { ns = Convert.ToString(part.NamespaceURI) ?? string.Empty; } catch { }
                        string xml = string.Empty;
                        try { xml = Convert.ToString(part.XML) ?? string.Empty; } catch { }
                        if (string.Equals(ns, QuickStyleBackupXmlNamespace, StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(ns, LegacyQuickStyleBackupXmlNamespace, StringComparison.OrdinalIgnoreCase) ||
                            (!string.IsNullOrEmpty(marker) && xml.IndexOf($"marker=\"{marker}\"", StringComparison.OrdinalIgnoreCase) >= 0) ||
                            xml.IndexOf($"marker=\"{ProfileConfig.LegacyModelBackupMarker}\"", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            matched = true;
                            return part;
                        }
                    }
                    finally
                    {
                        if (!matched) ComHelper.SafeRelease((object)part);
                    }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)parts);
            }
            return null;
        }

        private static void DeleteQuickStyleBackupXmlParts(dynamic wb, string marker)
        {
            dynamic parts = null;
            try
            {
                parts = wb.CustomXMLParts;
                int count = Convert.ToInt32(parts.Count);
                for (int i = count; i >= 1; i--)
                {
                    dynamic part = null;
                    try
                    {
                        part = parts[i];
                        string ns = string.Empty;
                        try { ns = Convert.ToString(part.NamespaceURI) ?? string.Empty; } catch { }
                        string xml = string.Empty;
                        try { xml = Convert.ToString(part.XML) ?? string.Empty; } catch { }
                        if (string.Equals(ns, QuickStyleBackupXmlNamespace, StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(ns, LegacyQuickStyleBackupXmlNamespace, StringComparison.OrdinalIgnoreCase) ||
                            (!string.IsNullOrEmpty(marker) && xml.IndexOf($"marker=\"{marker}\"", StringComparison.OrdinalIgnoreCase) >= 0) ||
                            xml.IndexOf($"marker=\"{ProfileConfig.LegacyModelBackupMarker}\"", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            try { part.Delete(); } catch { }
                        }
                    }
                    finally
                    {
                        ComHelper.SafeRelease((object)part);
                    }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)parts);
            }
        }

        private static string ExtractXmlAttribute(string xml, string attrName)
        {
            if (string.IsNullOrWhiteSpace(xml)) return null;
            try
            {
                var doc = new XmlDocument { XmlResolver = null };
                using (var sr = new System.IO.StringReader(xml))
                using (var xr = XmlReader.Create(sr, new XmlReaderSettings
                {
                    DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null,
                    MaxCharactersInDocument = 4 * 1024 * 1024
                }))
                {
                    doc.Load(xr);
                }
                return doc.DocumentElement?.GetAttribute(attrName);
            }
            catch
            {
                return null;
            }
        }

        private static string ExtractInnerStylesXml(string xml)
        {
            if (string.IsNullOrWhiteSpace(xml)) return null;
            int start = xml.IndexOf("<Styles>", StringComparison.Ordinal);
            int end = xml.LastIndexOf("</Styles>", StringComparison.Ordinal);
            if (start >= 0 && end > start)
            {
                return xml.Substring(start, (end + "</Styles>".Length) - start);
            }
            return null;
        }

        private static string SecurityEscape(string value)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            return value.Replace("&", "&amp;").Replace("\"", "&quot;").Replace("<", "&lt;").Replace(">", "&gt;");
        }

        private static void ReadWorkbookNormalFont(dynamic wb, out string fontName, out double fontSize)
        {
            fontName = "Calibri";
            fontSize = 11.0;
            try
            {
                if (WorkbookHasStyle(wb, "Normal"))
                {
                    dynamic normal = wb.Styles["Normal"];
                    string nm = Convert.ToString(normal.Font.Name);
                    double sz = Convert.ToDouble(normal.Font.Size);
                    if (!string.IsNullOrWhiteSpace(nm)) fontName = nm;
                    if (sz >= 6.0 && sz <= 72.0) fontSize = sz;
                }
            }
            catch { }
        }

        private void ApplyAppearancePreset(bool useFreshExcelDefault)
        {
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("OKO - Appearance", "Select a cell range first.");
                return;
            }

            dynamic wb = rng.Worksheet.Parent;
            if (!useFreshExcelDefault)
            {
                if (WorkbookHasStyle(wb, "Normal"))
                {
                    dynamic normal = wb.Styles["Normal"];
                    dynamic local = GetOrAddStyle(wb, "OKO Workbook Normal");
                    CopyAppearanceOnly(normal, local);
                    AssignStyleIncludingHiddenRows(rng, local.Name);
                    ResetDirectAppearanceOverrides(rng, local);
                }
                return;
            }

            dynamic tempWb = null;
            bool prevAlerts = true;
            bool prevUpdating = true;
            try
            {
                prevAlerts = Convert.ToBoolean(_ctrl.App.DisplayAlerts);
                prevUpdating = Convert.ToBoolean(_ctrl.App.ScreenUpdating);
                _ctrl.App.DisplayAlerts = false;
                _ctrl.App.ScreenUpdating = false;

                StyleAppearance freshNormal = _cachedFreshExcelNormal;
                if (freshNormal == null)
                {
                    tempWb = _ctrl.App.Workbooks.Add(-4167); // xlWBATWorksheet
                    freshNormal = ReadStyleAppearance(tempWb.Styles["Normal"]);
                    _cachedFreshExcelNormal = freshNormal;
                    tempWb.Close(false);
                    ComHelper.SafeRelease((object)tempWb);
                    tempWb = null;
                    EnsureWorkbookActive(wb);
                }
                dynamic localDefault = GetOrAddStyle(wb, "OKO Excel Default");
                localDefault.IncludeNumber = false;
                localDefault.IncludeAlignment = false;
                localDefault.IncludeProtection = false;
                localDefault.IncludeFont = true;
                localDefault.IncludePatterns = true;
                localDefault.IncludeBorder = true;
                WriteStyleAppearance(freshNormal, localDefault);
                localDefault.Font.Strikethrough = false;
                localDefault.Font.Subscript = false;
                localDefault.Font.Superscript = false;
                AssignStyleIncludingHiddenRows(rng, localDefault.Name);
                ResetDirectAppearanceOverrides(rng, localDefault);
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Reset Cells to Blank Excel Default",
                    "Could not reset selected cells to blank Excel default appearance: " + ex.Message);
            }
            finally
            {
                if (tempWb != null)
                {
                    try { tempWb.Close(false); } catch { }
                    ComHelper.SafeRelease((object)tempWb);
                }
                try { wb.Activate(); } catch { }
                try { _ctrl.App.DisplayAlerts = prevAlerts; } catch { }
                try { _ctrl.App.ScreenUpdating = prevUpdating; } catch { }
            }
        }

        private static void CopyAppearanceOnly(dynamic sourceStyle, dynamic destStyle)
        {
            destStyle.IncludeNumber = false;
            destStyle.IncludeAlignment = false;
            destStyle.IncludeProtection = false;
            destStyle.IncludeFont = true;
            destStyle.IncludePatterns = true;
            destStyle.IncludeBorder = true;

            destStyle.Font.Name = Convert.ToString(sourceStyle.Font.Name);
            destStyle.Font.Size = Convert.ToDouble(sourceStyle.Font.Size);
            destStyle.Font.Bold = Convert.ToBoolean(sourceStyle.Font.Bold);
            destStyle.Font.Italic = Convert.ToBoolean(sourceStyle.Font.Italic);
            destStyle.Font.Color = Convert.ToInt32(sourceStyle.Font.Color);
            destStyle.Font.Underline = Convert.ToInt32(sourceStyle.Font.Underline);
            destStyle.Font.Strikethrough = false;
            destStyle.Font.Subscript = false;
            destStyle.Font.Superscript = false;
            try { destStyle.Font.TintAndShade = 0; } catch { }
            destStyle.Interior.Pattern = -4142; // xlPatternNone
            destStyle.Borders.LineStyle = -4142; // xlLineStyleNone
        }

        private static void ResetDirectAppearanceOverrides(dynamic targetRange, dynamic appearanceStyle)
        {
            try
            {
                string fontName = Convert.ToString(appearanceStyle.Font.Name);
                double fontSize = Convert.ToDouble(appearanceStyle.Font.Size);
                bool bold = Convert.ToBoolean(appearanceStyle.Font.Bold);
                bool italic = Convert.ToBoolean(appearanceStyle.Font.Italic);
                int underline = Convert.ToInt32(appearanceStyle.Font.Underline);
                int fontColor = Convert.ToInt32(appearanceStyle.Font.Color);

                foreach (dynamic area in targetRange.Areas)
                {
                    area.Font.Name = fontName;
                    area.Font.Size = fontSize;
                    area.Font.Bold = bold;
                    area.Font.Italic = italic;
                    area.Font.Underline = underline;
                    area.Font.Strikethrough = false;
                    area.Font.Subscript = false;
                    area.Font.Superscript = false;
                    area.Font.Color = fontColor;
                    area.Interior.Pattern = -4142; // xlPatternNone
                    area.Borders.LineStyle = -4142; // xlLineStyleNone
                }
            }
            catch { }
        }

        private void AssignStyleIncludingHiddenRows(dynamic targetRange, string styleName)
        {
            targetRange.Style = styleName;
            foreach (dynamic rawArea in targetRange.Areas)
            {
                try
                {
                    dynamic area = rawArea;
                    long rawCount = Convert.ToInt64(rawArea.CountLarge);
                    if (rawCount > 10000L)
                    {
                        dynamic used = rawArea.Worksheet.UsedRange;
                        if (used == null) continue;
                        area = _ctrl.App.Intersect(rawArea, used);
                        if (area == null) continue;
                    }
                    long totalCells = Convert.ToInt64(area.CountLarge);
                    if (totalCells <= 1) continue;
                    dynamic visible = null;
                    try { visible = area.SpecialCells(12); } catch { } // xlCellTypeVisible = 12
                    if (visible != null && Convert.ToInt64(visible.CountLarge) >= totalCells) continue;

                    int rowCount = Convert.ToInt32(area.Rows.Count);
                    int colCount = Convert.ToInt32(area.Columns.Count);
                    dynamic ws = area.Worksheet;
                    int runStart = 0;
                    for (int r = 1; r <= rowCount; r++)
                    {
                        bool hidden = Convert.ToBoolean(area.Rows[r].EntireRow.Hidden);
                        if (hidden)
                        {
                            if (runStart == 0) runStart = r;
                        }
                        else if (runStart > 0)
                        {
                            ws.Range[area.Cells[runStart, 1], area.Cells[r - 1, colCount]].Style = styleName;
                            runStart = 0;
                        }
                    }
                    if (runStart > 0)
                    {
                        ws.Range[area.Cells[runStart, 1], area.Cells[rowCount, colCount]].Style = styleName;
                    }
                }
                catch { }
            }
        }

        private static void SaveWorkbookPrefixProperty(dynamic wb, string prefix)
        {
            try
            {
                try { wb.CustomDocumentProperties[ModelStylePrefixPropertyName].Delete(); } catch { }
                wb.CustomDocumentProperties.Add(ModelStylePrefixPropertyName, false, 4, prefix); // msoPropertyTypeString = 4
            }
            catch { }
        }

        private string ResolveWorkbookPrefix(dynamic wb)
        {
            string wbKey = GetWorkbookKey(wb);
            if (!string.IsNullOrEmpty(wbKey) &&
                _workbookPrefixCache.TryGetValue(wbKey, out string cached) &&
                !string.Equals(cached, ModelStyleCatalog.LegacyPrefix, StringComparison.OrdinalIgnoreCase))
            {
                return cached;
            }

            try
            {
                object val = wb.CustomDocumentProperties[ModelStylePrefixPropertyName].Value;
                if (val != null)
                {
                    string saved = Convert.ToString(val) ?? string.Empty;
                    if (!string.Equals(saved, ModelStyleCatalog.LegacyPrefix, StringComparison.OrdinalIgnoreCase))
                    {
                        if (!string.IsNullOrEmpty(wbKey))
                        {
                            if (_workbookPrefixCache.Count >= 64 && !_workbookPrefixCache.ContainsKey(wbKey))
                            {
                                _workbookPrefixCache.Clear();
                            }
                            _workbookPrefixCache[wbKey] = saved;
                        }
                        return saved;
                    }
                }
            }
            catch { }

            return ModelStyleCatalog.DefaultPrefix;
        }

        private static void ApplyFourBorders(
            dynamic style,
            BorderEdgeStyle left,
            BorderEdgeStyle top,
            BorderEdgeStyle bottom,
            BorderEdgeStyle right,
            int borderColor)
        {
            // Style.Borders uses the four side constants on supported desktop Excel
            // builds. Range.Borders uses xlEdge* (7..10); verify the resulting cells.
            const int xlEdgeLeft = -4131;
            const int xlEdgeTop = -4160;
            const int xlEdgeBottom = -4107;
            const int xlEdgeRight = -4152;

            ApplySingleBorderEdge(style.Borders[xlEdgeLeft], left, borderColor);
            ApplySingleBorderEdge(style.Borders[xlEdgeTop], top, borderColor);
            ApplySingleBorderEdge(style.Borders[xlEdgeBottom], bottom, borderColor);
            ApplySingleBorderEdge(style.Borders[xlEdgeRight], right, borderColor);
        }

        private static void ApplySingleBorderEdge(dynamic edge, BorderEdgeStyle kind, int oleColor)
        {
            const int xlLineStyleNone = -4142;
            const int xlContinuous = 1;
            const int xlDash = -4115;
            const int xlDot = -4118;
            const int xlDouble = -4119;
            const int xlThin = 2;
            const int xlMedium = -4138;
            const int xlThick = 4;

            switch (kind)
            {
                case BorderEdgeStyle.None:
                    edge.LineStyle = xlLineStyleNone;
                    break;
                case BorderEdgeStyle.Thin:
                    edge.LineStyle = xlContinuous;
                    edge.Weight = xlThin;
                    edge.Color = oleColor;
                    break;
                case BorderEdgeStyle.Medium:
                    edge.LineStyle = xlContinuous;
                    edge.Weight = xlMedium;
                    edge.Color = oleColor;
                    break;
                case BorderEdgeStyle.Double:
                    edge.LineStyle = xlDouble;
                    edge.Weight = xlThick;
                    edge.Color = oleColor;
                    break;
                case BorderEdgeStyle.DottedThin:
                    edge.LineStyle = xlDot;
                    edge.Weight = xlThin;
                    edge.Color = oleColor;
                    break;
                case BorderEdgeStyle.DashedThin:
                    edge.LineStyle = xlDash;
                    edge.Weight = xlThin;
                    edge.Color = oleColor;
                    break;
            }
        }

        private dynamic GetActiveWorkbookOrWarn()
        {
            try
            {
                dynamic wb = _ctrl.App.ActiveWorkbook;
                if (wb != null) return wb;
            }
            catch { }
            UiPrompts.ShowWarning("OKO", "No active workbook.");
            return null;
        }

        private string GetActiveWorkbookKey()
        {
            try { return GetWorkbookKey(_ctrl.App.ActiveWorkbook); } catch { return string.Empty; }
        }

        private static string GetWorkbookKey(dynamic wb)
        {
            if (wb == null) return string.Empty;
            try
            {
                string full = Convert.ToString(wb.FullName);
                if (!string.IsNullOrWhiteSpace(full)) return full;
            }
            catch { }
            try
            {
                return Convert.ToString(wb.Name) ?? string.Empty;
            }
            catch
            {
                return string.Empty;
            }
        }

        private void CacheWorkbookFinanceFormatMode(dynamic wb, FinanceFormatSetupMode mode)
        {
            string key = GetWorkbookKey(wb);
            if (string.IsNullOrEmpty(key)) return;
            if (_workbookFinanceModeCache.Count >= 64 && !_workbookFinanceModeCache.ContainsKey(key))
            {
                _workbookFinanceModeCache.Clear();
            }
            _workbookFinanceModeCache[key] = mode;
        }

        private void MarkWorkbookSilentRegistered(dynamic wb)
        {
            string key = GetWorkbookKey(wb);
            if (string.IsNullOrEmpty(key)) return;
            if (_workbookSilentRegistered.Count >= 64 && !_workbookSilentRegistered.Contains(key))
            {
                _workbookSilentRegistered.Clear();
            }
            _workbookSilentRegistered.Add(key);
        }

        private bool IsWorkbookSilentRegistered(dynamic wb)
        {
            string key = GetWorkbookKey(wb);
            return !string.IsNullOrEmpty(key) && _workbookSilentRegistered.Contains(key);
        }

        private void SaveWorkbookFinanceFormatMode(dynamic wb, FinanceFormatSetupMode mode)
        {
            CacheWorkbookFinanceFormatMode(wb, mode);
            string token = FinanceStyleCatalog.ToPersistedModeToken(mode);
            try
            {
                try { wb.CustomDocumentProperties[FinanceFormatModePropertyName].Delete(); } catch { }
                if (!string.IsNullOrEmpty(token))
                {
                    wb.CustomDocumentProperties.Add(FinanceFormatModePropertyName, false, 4, token); // msoPropertyTypeString = 4
                }
            }
            catch { }
        }

        private FinanceFormatSetupMode ReadWorkbookFinanceFormatMode(dynamic wb)
        {
            string key = GetWorkbookKey(wb);
            if (!string.IsNullOrEmpty(key) &&
                _workbookFinanceModeCache.TryGetValue(key, out FinanceFormatSetupMode cached) &&
                cached != FinanceFormatSetupMode.Ask)
            {
                return cached;
            }

            foreach (string propName in new[] { FinanceFormatModePropertyName, LegacyFinanceFormatModePropertyName })
            {
                try
                {
                    object val = wb.CustomDocumentProperties[propName].Value;
                    if (val != null)
                    {
                        FinanceFormatSetupMode parsed = FinanceStyleCatalog.ParseSetupMode(Convert.ToString(val));
                        if (parsed != FinanceFormatSetupMode.Ask)
                        {
                            CacheWorkbookFinanceFormatMode(wb, parsed);
                            return parsed;
                        }
                    }
                }
                catch { }
            }

            return FinanceFormatSetupMode.Ask;
        }

        private bool WorkbookHasAnyFinanceStyle(dynamic wb)
        {
            try
            {
                var names = GetWorkbookStyleNames(wb);
                return FinanceStyleCatalog.Build(_ctrl.Profile.DefaultCurrencySymbol).Any(d => names.Contains(d.Name));
            }
            catch
            {
                return false;
            }
        }

        private static HashSet<string> GetWorkbookStyleNames(dynamic wb)
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (dynamic s in wb.Styles)
            {
                try { set.Add(Convert.ToString(s.Name)); } catch { }
            }
            return set;
        }

        private static bool WorkbookHasStyle(dynamic wb, string name)
        {
            try
            {
                dynamic _ = wb.Styles[name];
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static dynamic GetOrAddStyle(dynamic wb, string name)
        {
            if (WorkbookHasStyle(wb, name))
            {
                return wb.Styles[name];
            }
            return wb.Styles.Add(name);
        }
    }
}
