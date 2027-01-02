using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Excel;
using OKO.Core.Excel.Audit;
using OKO.Excel.Audit;

namespace OKO.Excel
{
    public enum ExcelFormatScope
    {
        Selection,
        TableColumn,
        PivotValueField
    }

    /// <summary>
    /// Coordinates all Excel Ribbon commands, persistent settings, selection-aware dynamic labels,
    /// context menus, and workbook state without polluting user templates or unrelated workbooks.
    /// </summary>
    internal sealed class ExcelController
    {
        private readonly dynamic _app;
        private readonly SettingsStore _settingsStore;
        private OkoSettings _settings;
        private ProfileConfig _profile;
        private readonly AlignmentCycleEngine _alignmentCycle = new AlignmentCycleEngine(OfficeHostKind.Excel);
        private readonly CellColorPainterState _cellPainter = new CellColorPainterState();
        private readonly ExcelFormatCommands _formatCommands;
        private readonly ExcelStyleCommands _styleCommands;
        private readonly ExcelLambdaCommands _lambdaCommands;
        private readonly ExcelAuditCommands _auditCommands;

        private IRibbonUI _ribbon;
        private ComEventSubscription _appEventsSubscription;
        private ExcelAppEventsSink _appEventsSink;
        private System.Windows.Forms.Timer _selectionInvalidateTimer;
        private string _cachedTimeZoneId;
        private TimeZoneInfo _cachedTimeZone;
        private string _cachedTimeZoneLabelKey;
        private string _cachedTimeZoneLabel;
        private bool _isPaintingCellColors;
        private bool _isCopyingRefAndLink;
        private string _capturedRightClickSheetName;
        private string _capturedRightClickRangeAddr;
        private string _capturedRightClickCellAddr;
        private long _capturedRightClickHwnd;
        private string _capturedRightClickSelectionKey;
        private string _lastCopiedSheetRef;
        private string _lastCopiedRangeUrl;
        private string _lastCopiedCloudHost;
        private bool _lastCopyWasRefAndLink;
        private ExcelFormatScope _scope = ExcelFormatScope.Selection;
        private bool _colorText = true;
        private bool _colorFill = false;

        // Track conditional format cycles per range key
        private string _lastCfKey;
        private int _cfFlagStep;
        private int _cfScaleStep;

        public ExcelController(object application)
        {
            _app = application;
            _settingsStore = new SettingsStore();
            _settings = _settingsStore.Load();
            _profile = _settingsStore.LoadActiveProfile(_settings);

            _formatCommands = new ExcelFormatCommands(this);
            _styleCommands = new ExcelStyleCommands(this);
            _lambdaCommands = new ExcelLambdaCommands(this);
            _auditCommands = new ExcelAuditCommands(this);
        }

        public dynamic App => _app;
        public ProfileConfig Profile => _profile;
        public ExcelFormatScope Scope => _scope;
        public bool HasAppEventsHook => _appEventsSubscription != null;
        public bool ZuluUtc => _settings.ExcelZuluUtc;
        public TimeZoneInfo ActiveTimeZone
        {
            get
            {
                string id = _settings.TimeZoneId ?? string.Empty;
                if (_cachedTimeZone == null || !string.Equals(id, _cachedTimeZoneId, StringComparison.Ordinal))
                {
                    _cachedTimeZone = TimeService.ResolveTimeZone(id);
                    _cachedTimeZoneId = id;
                    _cachedTimeZoneLabel = null;
                }
                return _cachedTimeZone;
            }
        }
        public string ActiveTimeZoneLabel
        {
            get
            {
                TimeZoneInfo tz = ActiveTimeZone;
                string key = (tz?.Id ?? string.Empty) + "|" + (_settings.TimeZoneLabel ?? string.Empty);
                if (_cachedTimeZoneLabel == null || !string.Equals(key, _cachedTimeZoneLabelKey, StringComparison.Ordinal))
                {
                    _cachedTimeZoneLabel = TimeService.ResolveDisplayLabel(tz, _settings.TimeZoneLabel);
                    _cachedTimeZoneLabelKey = key;
                }
                return _cachedTimeZoneLabel;
            }
        }
        public bool ColorTextMode => _colorText;
        public bool ColorFillMode => _colorFill;
        public bool ReplaceMatchingFormats => _settings.ExcelReplaceMatchingFormats;
        public bool ReplaceAllSheets => _settings.ExcelReplaceAllSheets;
        public bool QuoteSheetNameInReference => _settings.ExcelQuoteSheetNameInReference;
        public bool ShowOkoLambdaTab => _settings.ExcelShowOkoLambdaTab;
        public bool ShowOkoXlTab => _settings.ExcelShowOkoXlTab;
        public FinanceFormatSetupMode FinanceFormatPreference => FinanceStyleCatalog.ParseSetupMode(_settings.ExcelFinanceFormatMode);
        public bool HasRememberedFinanceFormatPreference => FinanceFormatPreference != FinanceFormatSetupMode.Ask;
        public bool HasValidProfileQuickStyles => _profile.HasValidExcelQuickStyles;
        public bool HasBrandProfile => _profile.HasBrandProfile;

        public string GetProfileGroupLabel()
        {
            return string.IsNullOrWhiteSpace(_profile.Label) ? "Profile Colours" : _profile.Label;
        }

        public string GetSwatchLabel(string tag)
        {
            if (Enum.TryParse(tag, true, out SwatchKind kind))
            {
                return _profile.GetSwatchLabel(kind);
            }
            return tag;
        }

        public string GetScopeMenuLabel()
        {
            switch (_scope)
            {
                case ExcelFormatScope.TableColumn: return "Scope: Table Column";
                case ExcelFormatScope.PivotValueField: return "Scope: Pivot Value Field";
                default: return "Scope: Selection";
            }
        }

        public void OnRibbonLoad(IRibbonUI ribbon)
        {
            _ribbon = ribbon;
        }

        public void SetCtpFactory(ICTPFactory factory)
        {
            _auditCommands?.SetCtpFactory(factory);
            _lambdaCommands?.SetCtpFactory(factory);
        }

        private static readonly string[] SelectionDynamicControlIds =
        {
            "homeThousands", "homeMillions", "homeUnscaled", "homeDecimals", "homeNegatives", "homePercent", "homeZerosMenu", "homeZeroMixed",
            "homeBtnBillions", "homeBtnTrillions", "homeBtnCurrency",
            "btnThousands", "btnMillions", "btnBillions", "btnTrillions", "btnUnscaled", "btnDecimals", "btnNegatives", "btnCurrency", "btnPercent", "mnuZeros", "btnZeroMixed",
            "homeMoreScopeTableColumn", "homeMoreScopePivot", "moreScopeTableColumn", "moreScopePivot"
        };

        private static readonly string[] WorkbookDynamicControlIds =
        {
            "btnXlScanWorkbook", "btnXlScanSheet", "btnXlHygiene", "btnXlCircular",
            "btnXlFormulaMap", "btnXlDepGraph", "btnXlExportHtmlGraph", "btnXlExportMapBook",
            "btnXlTracePrec", "btnXlTraceDep", "btnXlPasteRefComment", "btnXlExportAuditBook"
        };

        private static readonly string[] CellPaintControlIds =
        {
            "tglExcelPaintCellFill", "tglExcelPaintCellFillText", "homeMorePaintCellFill", "homeMorePaintCellFillText"
        };

        public void InvalidateRibbon()
        {
            _formatCommands.InvalidateFormatSampleCache();
            try { _ribbon?.Invalidate(); } catch { }
        }

        private void InvalidateSelectionDynamicControls()
        {
            _formatCommands.InvalidateFormatSampleCache();
            if (_ribbon == null) return;
            foreach (string id in SelectionDynamicControlIds)
            {
                try { _ribbon.InvalidateControl(id); } catch { }
            }
        }

        private void ScheduleSelectionDynamicControlsInvalidation()
        {
            _formatCommands.InvalidateFormatSampleCache();
            if (_ribbon == null) return;
            if (UiPrompts.IsHeadlessAutomation || UiPrompts.IsIsolatedTestSession)
            {
                InvalidateSelectionDynamicControls();
                return;
            }
            try
            {
                if (_selectionInvalidateTimer == null)
                {
                    _selectionInvalidateTimer = new System.Windows.Forms.Timer { Interval = 70 };
                    _selectionInvalidateTimer.Tick += (s, e) =>
                    {
                        _selectionInvalidateTimer?.Stop();
                        InvalidateSelectionDynamicControls();
                    };
                }
                _selectionInvalidateTimer.Stop();
                _selectionInvalidateTimer.Start();
            }
            catch
            {
                InvalidateSelectionDynamicControls();
            }
        }

        private void InvalidateWorkbookDynamicControls()
        {
            if (_ribbon == null) return;
            foreach (string id in WorkbookDynamicControlIds)
            {
                try { _ribbon.InvalidateControl(id); } catch { }
            }
        }

        public void InitializeHostHooks()
        {
            try
            {
                if (_appEventsSubscription == null && _app != null)
                {
                    _appEventsSink = new ExcelAppEventsSink(this);
                    _appEventsSubscription = ComEventSubscription.TryAdvise((object)_app, ExcelAppEventsSink.AppEventsGuid, _appEventsSink);
                }
                InvalidateRibbon();
            }
            catch (Exception ex)
            {
                OkoDiagnostics.LogException("Excel.InitializeHostHooks", ex);
            }
        }

        public void CleanupHostHooks()
        {
            try
            {
                if (_selectionInvalidateTimer != null)
                {
                    try { _selectionInvalidateTimer.Stop(); } catch { }
                    try { _selectionInvalidateTimer.Dispose(); } catch { }
                    _selectionInvalidateTimer = null;
                }
                _auditCommands?.Dispose();
                _lambdaCommands?.Dispose();
                _cellPainter.Disarm();
                ClearCapturedRightClick();
                _styleCommands.ClearCaches();
                _appEventsSubscription?.Dispose();
                _appEventsSubscription = null;
                _appEventsSink = null;
                // Do not call Marshal.ReleaseComObject on shared Office IRibbonUI RCWs in the default AppDomain.
                _ribbon = null;
            }
            catch (Exception ex)
            {
                OkoDiagnostics.LogException("Excel.CleanupHostHooks", ex);
            }
        }

        public void OnSheetSelectionChanged(object sh, object target)
        {
            HandleExcelCellPainterSelectionChange(target);
            ClearCapturedRightClick();
            _formatCommands.ResetSelectionToggleState();
            _alignmentCycle.Reset();
            _lastCfKey = null;
            _cfFlagStep = 0;
            _cfScaleStep = 0;
            ScheduleSelectionDynamicControlsInvalidation();
        }

        public void OnSheetChanged()
        {
            _auditCommands?.MarkWorkbookDirty();
        }

        public void OnWorkbookActivated()
        {
            _auditCommands?.OnWorkbookActivated();
            _lambdaCommands?.OnWorkbookActivated();
            InvalidateWorkbookDynamicControls();
            OnHostSelectionOrContextChanged();
        }

        public void OnHostSelectionOrContextChanged()
        {
            ClearCapturedRightClick();
            _formatCommands.ResetSelectionToggleState();
            _alignmentCycle.Reset();
            _lastCfKey = null;
            _cfFlagStep = 0;
            _cfScaleStep = 0;
            InvalidateSelectionDynamicControls();
        }

        // ---- Cell Colour Painter (one-shot Fill / Fill + Text) ----

        public bool GetCellColorPaintPressed(string tag)
        {
            return _cellPainter.IsPressed(ParseCellPaintMode(tag));
        }

        public string GetCellColorPaintSupertip(string tag)
        {
            return _cellPainter.GetSupertip(ParseCellPaintMode(tag), tableOnlyHost: false);
        }

        public void ToggleCellColorPainter(string tag, bool pressed)
        {
            CellColorPaintMode mode = ParseCellPaintMode(tag);
            if (!pressed)
            {
                // Graceful two-click fallback if SheetSelectionChange hook is unavailable
                if (_cellPainter.IsArmed && !_cellPainter.IsAutoPasteHooked && _cellPainter.ActiveMode == mode)
                {
                    if (TryGetSelectedRange(out dynamic fallbackRng))
                    {
                        string key = BuildRangeCellKey(fallbackRng);
                        CellColorSelectionDecision dec = _cellPainter.EvaluateSelectionChange(true, key, out SniffedCellColors colorsToApply);
                        if (dec == CellColorSelectionDecision.ApplyAndDisarm && colorsToApply != null)
                        {
                            ApplyExcelCellColorsSafely(fallbackRng, colorsToApply);
                            InvalidateCellPaintControls();
                            return;
                        }
                    }
                }
                _cellPainter.Disarm();
                InvalidateCellPaintControls();
                return;
            }

            _cellPainter.Disarm();
            if (!TryGetSelectedRange(out dynamic rng))
            {
                InvalidateCellPaintControls();
                UiPrompts.ShowWarning("OKO - Cell Colour Painter", "Select a worksheet cell first.");
                return;
            }

            if (!TrySniffExcelCellColors(rng, mode, out SniffedCellColors sniffed))
            {
                InvalidateCellPaintControls();
                UiPrompts.ShowWarning("OKO - Cell Colour Painter", "Could not read fill or text colour from the selected cell.");
                return;
            }

            _cellPainter.Arm(sniffed, autoPasteHooked: _appEventsSubscription != null);
            InvalidateCellPaintControls();
        }

        private void HandleExcelCellPainterSelectionChange(object targetObj)
        {
            if (_isPaintingCellColors || !_cellPainter.IsArmed) return;

            dynamic targetRng = null;
            if (targetObj != null)
            {
                try
                {
                    dynamic candidate = targetObj;
                    var _ = candidate.Areas.Count;
                    targetRng = candidate;
                }
                catch { }
            }
            if (targetRng == null)
            {
                TryGetSelectedRange(out targetRng);
            }

            bool hasRange = targetRng != null;
            string targetKey = hasRange ? BuildRangeCellKey(targetRng) : string.Empty;
            CellColorSelectionDecision decision = _cellPainter.EvaluateSelectionChange(hasRange, targetKey, out SniffedCellColors colorsToApply);
            if (decision == CellColorSelectionDecision.Inactive || decision == CellColorSelectionDecision.IgnoreSameCell)
            {
                return;
            }

            if (decision == CellColorSelectionDecision.ApplyAndDisarm && colorsToApply != null && targetRng != null)
            {
                ApplyExcelCellColorsSafely(targetRng, colorsToApply);
            }

            InvalidateCellPaintControls();
        }

        private bool TrySniffExcelCellColors(dynamic range, CellColorPaintMode mode, out SniffedCellColors sniffed)
        {
            sniffed = null;
            if (range == null) return false;

            dynamic sampleCell = range;
            try { sampleCell = range.Cells[1, 1]; }
            catch
            {
                try { sampleCell = range.Areas[1].Cells[1, 1]; }
                catch { }
            }

            // Prefer DisplayFormat (resolves Excel Table Styles, Cell Styles, Themes, and Conditional Formatting),
            // falling back to direct Interior/Font when DisplayFormat is unavailable.
            bool hasFill = false;
            int fillOle = 0;
            dynamic interior = TryGetDisplayFormatSubObject((object)sampleCell, useFont: false);
            if (interior == null)
            {
                try { interior = sampleCell.Interior; } catch { }
            }
            if (interior != null)
            {
                ReadExcelInteriorFill((object)interior, out hasFill, out fillOle);
            }

            bool hasText = false;
            int textOle = 0;
            if (mode == CellColorPaintMode.FillAndText)
            {
                dynamic displayFont = TryGetDisplayFormatSubObject((object)sampleCell, useFont: true);
                if (displayFont != null)
                {
                    ReadExcelFontColor((object)displayFont, fromDisplayFormat: true, out hasText, out textOle);
                }
                else
                {
                    try
                    {
                        dynamic directFont = sampleCell.Font;
                        if (directFont != null)
                        {
                            ReadExcelFontColor((object)directFont, fromDisplayFormat: false, out hasText, out textOle);
                        }
                    }
                    catch { }
                }
            }

            sniffed = new SniffedCellColors
            {
                Mode = mode,
                HasFill = hasFill,
                FillOleColor = fillOle,
                HasTextColor = mode == CellColorPaintMode.FillAndText && hasText,
                TextOleColor = mode == CellColorPaintMode.FillAndText ? textOle : 0,
                SourceCellKey = BuildRangeCellKey((object)range)
            };
            return true;
        }

        private static dynamic TryGetDisplayFormatSubObject(object cellObj, bool useFont)
        {
            dynamic cell = cellObj;
            try
            {
                dynamic df = cell.DisplayFormat;
                if (df == null) return null;
                return useFont ? df.Font : df.Interior;
            }
            catch
            {
                return null;
            }
        }

        private static void ReadExcelInteriorFill(object interiorObj, out bool hasFill, out int fillOle)
        {
            dynamic interior = interiorObj;
            hasFill = false;
            fillOle = 0;
            const int XlNone = -4142;

            // Check Pattern / ColorIndex BEFORE reading .Color because Excel returns 0xFFFFFF (white)
            // for .Color even when Pattern == xlNone (-4142)!
            try
            {
                object patObj = interior.Pattern;
                if (patObj != null && Convert.ToInt32(patObj) == XlNone)
                {
                    return;
                }
            }
            catch { }

            try
            {
                object ciObj = interior.ColorIndex;
                if (ciObj != null && Convert.ToInt32(ciObj) == XlNone)
                {
                    return;
                }
            }
            catch { }

            try
            {
                object colObj = interior.Color;
                if (colObj != null)
                {
                    int col = Convert.ToInt32(colObj);
                    if (col >= 0 && col <= 0xFFFFFF)
                    {
                        hasFill = true;
                        fillOle = col;
                    }
                }
            }
            catch { }
        }

        private static void ReadExcelFontColor(object fontObj, bool fromDisplayFormat, out bool hasText, out int textOle)
        {
            dynamic font = fontObj;
            hasText = false;
            textOle = 0;
            const int XlColorIndexAutomatic = -4105;

            if (!fromDisplayFormat)
            {
                try
                {
                    object ciObj = font.ColorIndex;
                    if (ciObj != null && Convert.ToInt32(ciObj) == XlColorIndexAutomatic)
                    {
                        return;
                    }
                }
                catch { }
            }

            try
            {
                object colObj = font.Color;
                if (colObj != null)
                {
                    int col = Convert.ToInt32(colObj);
                    if (col >= 0 && col <= 0xFFFFFF)
                    {
                        hasText = true;
                        textOle = col;
                    }
                }
            }
            catch { }
        }

        private void ApplyExcelCellColorsSafely(dynamic targetRange, SniffedCellColors colors)
        {
            if (targetRange == null || colors == null) return;
            _isPaintingCellColors = true;
            try
            {
                const int XlSolid = 1;
                const int XlNone = -4142;
                const int XlColorIndexAutomatic = -4105;

                foreach (dynamic area in targetRange.Areas)
                {
                    try
                    {
                        if (colors.HasFill)
                        {
                            area.Interior.Pattern = XlSolid;
                            area.Interior.Color = colors.FillOleColor;
                        }
                        else
                        {
                            area.Interior.Pattern = XlNone;
                            try { area.Interior.ColorIndex = XlNone; } catch { }
                        }

                        if (colors.ApplyText)
                        {
                            if (colors.HasTextColor)
                            {
                                area.Font.Color = colors.TextOleColor;
                            }
                            else
                            {
                                area.Font.ColorIndex = XlColorIndexAutomatic;
                            }
                        }
                    }
                    catch { }
                }
            }
            finally
            {
                _isPaintingCellColors = false;
            }
        }

        private string BuildRangeCellKey(dynamic rng)
        {
            try
            {
                return $"{rng.Worksheet.Parent.Name}!{rng.Worksheet.Name}!{rng.Address}";
            }
            catch
            {
                return GetSelectionKey();
            }
        }

        private void InvalidateCellPaintControls()
        {
            if (_ribbon == null) return;
            foreach (string id in CellPaintControlIds)
            {
                try { _ribbon.InvalidateControl(id); } catch { }
            }
        }

        private static CellColorPaintMode ParseCellPaintMode(string tag)
        {
            return string.Equals(tag, "FillAndText", StringComparison.OrdinalIgnoreCase)
                ? CellColorPaintMode.FillAndText
                : CellColorPaintMode.FillOnly;
        }

        private void ClearCapturedRightClick()
        {
            _capturedRightClickSheetName = null;
            _capturedRightClickRangeAddr = null;
            _capturedRightClickCellAddr = null;
            _capturedRightClickHwnd = 0;
            _capturedRightClickSelectionKey = null;
        }

        public void OnBeforeRightClick(object sh, object target)
        {
            ClearCapturedRightClick();
            dynamic selectedSheets = null;
            dynamic sel = null;
            dynamic inter = null;
            dynamic targetWs = null;
            try
            {
                dynamic win = _app.ActiveWindow;
                if (win == null) return;
                selectedSheets = win.SelectedSheets;
                if (Convert.ToInt32(selectedSheets.Count) != 1) return;
                _capturedRightClickHwnd = Convert.ToInt64(win.Hwnd);
                _capturedRightClickSelectionKey = GetSelectionKey();

                // Store pure value metadata (sheet name + range & clicked cell addresses) — ZERO live COM Range RCW retention!
                dynamic dTarget = target;
                targetWs = dTarget.Worksheet;
                _capturedRightClickSheetName = Convert.ToString(targetWs.Name);
                _capturedRightClickCellAddr = ReadRelativeAreaAddress(dTarget);

                if (TryGetSelectedRange(out sel))
                {
                    try
                    {
                        inter = _app.Intersect(sel, target);
                        _capturedRightClickRangeAddr = inter != null
                            ? ReadRelativeAreaAddress(sel)
                            : _capturedRightClickCellAddr;
                    }
                    catch
                    {
                        _capturedRightClickRangeAddr = _capturedRightClickCellAddr;
                    }
                }
                else
                {
                    _capturedRightClickRangeAddr = _capturedRightClickCellAddr;
                }
            }
            catch
            {
                ClearCapturedRightClick();
            }
            finally
            {
                ComHelper.SafeRelease((object)inter);
                ComHelper.SafeRelease((object)sel);
                ComHelper.SafeRelease((object)targetWs);
                ComHelper.SafeRelease((object)selectedSheets);
            }
        }

        public void OnWorkbookClosing(object wb)
        {
            ClearCapturedRightClick();
            _auditCommands?.OnWorkbookClosing(wb);
            _lambdaCommands?.OnWorkbookClosing(wb);
            _styleCommands.EvictWorkbookCache(wb);
            InvalidateRibbon();
        }

        // ---- Scope helpers ----

        public string GetScopeSelectedId()
        {
            switch (_scope)
            {
                case ExcelFormatScope.TableColumn: return "scopeTableColumn";
                case ExcelFormatScope.PivotValueField: return "scopePivotValueField";
                default: return "scopeSelection";
            }
        }

        public void SetScopeById(string id)
        {
            if (id == "scopeTableColumn") _scope = ExcelFormatScope.TableColumn;
            else if (id == "scopePivotValueField") _scope = ExcelFormatScope.PivotValueField;
            else _scope = ExcelFormatScope.Selection;
            InvalidateRibbon();
        }

        public void SetScopeByTag(string tag)
        {
            if (string.Equals(tag, "TableColumn", StringComparison.OrdinalIgnoreCase)) _scope = ExcelFormatScope.TableColumn;
            else if (string.Equals(tag, "PivotValueField", StringComparison.OrdinalIgnoreCase)) _scope = ExcelFormatScope.PivotValueField;
            else _scope = ExcelFormatScope.Selection;
            InvalidateRibbon();
        }

        public bool IsTableColumnScopeAvailable() => _formatCommands.TryResolveTableColumnDataBody(out _, out _);
        public bool IsPivotScopeAvailable() => _formatCommands.TryResolvePivotDataField(out _, out _);

        public bool IsActiveScopeTargetValid()
        {
            if (_scope == ExcelFormatScope.TableColumn) return IsTableColumnScopeAvailable();
            if (_scope == ExcelFormatScope.PivotValueField) return IsPivotScopeAvailable();
            return TryGetSelectedRange(out _);
        }

        public bool TryGetSelectedRange(out dynamic range)
        {
            range = null;
            try
            {
                if (_app == null || _app.ActiveWorkbook == null || _app.ActiveWindow == null) return false;
                object sel = _app.Selection;
                if (sel == null) return false;
                dynamic d = sel;
                // Verify it's a Range by reading CountLarge
                var _ = d.Areas.Count;
                range = d;
                return true;
            }
            catch
            {
                return false;
            }
        }

        public string GetSelectionKey()
        {
            try
            {
                if (!TryGetSelectedRange(out dynamic rng)) return string.Empty;
                return $"{rng.Worksheet.Parent.Name}!{rng.Worksheet.Name}!{rng.Address}";
            }
            catch
            {
                return string.Empty;
            }
        }

        // ---- Dynamic Ribbon Labels ----

        public string GetScaleButtonLabel(int scaleOrdinal) =>
            _formatCommands.GetScaleButtonLabel((ScaleUnit)scaleOrdinal);

        public string GetDecimalsButtonLabel() => _formatCommands.GetDecimalsButtonLabel();
        public string GetNegativesButtonLabel() => _formatCommands.GetNegativesButtonLabel();
        public string GetCurrencyButtonLabel() => _formatCommands.GetCurrencyButtonLabel();
        public string GetPercentButtonLabel() => _formatCommands.GetPercentButtonLabel();
        public string GetFormatSupertip(string tag) => _formatCommands.GetFormatSupertip(tag);
        public string GetZerosMenuLabel() => _formatCommands.GetZerosMenuLabel();
        public string GetZeroMixedLabel() => _formatCommands.GetZeroMixedLabel();
        public string GetCopyTimeLabel() => ZuluUtc ? "Time (UTC)" : $"Time ({ActiveTimeZoneLabel})";
        public string GetCopyTimeSupertip()
        {
            if (ZuluUtc) return "Copy current UTC timestamp (YYYY-MM-DDTHH:mm:ssZ) to the clipboard.";
            TimeZoneInfo tz = ActiveTimeZone;
            string offset = TimeService.FormatOffsetColon(tz.GetUtcOffset(TimeService.NowUtc));
            return $"Copy current {ActiveTimeZoneLabel} timestamp (YYYY-MM-DDTHH:mm:ss{offset}) to the clipboard.";
        }
        public string GetCopyDateSupertip() => $"Copy today's {ActiveTimeZoneLabel} date (YYYY-MM-DD) to the clipboard.";
        public string GetZuluSupertip()
        {
            TimeZoneInfo tz = ActiveTimeZone;
            string offset = TimeService.FormatOffsetColon(tz.GetUtcOffset(TimeService.NowUtc));
            return $"Copy Time as UTC (Z) instead of {ActiveTimeZoneLabel} ({offset}).";
        }

        // ---- Persistent Toggles ----

        public void SetZuluUtc(bool pressed)
        {
            _settings.ExcelZuluUtc = pressed;
            _settingsStore.Save(_settings);
            InvalidateRibbon();
        }

        public void SetColorTextMode(bool pressed)
        {
            _colorText = pressed;
            InvalidateRibbon();
        }

        public void SetColorFillMode(bool pressed)
        {
            _colorFill = pressed;
            InvalidateRibbon();
        }

        public void SetReplaceMatchingFormats(bool pressed)
        {
            _settings.ExcelReplaceMatchingFormats = pressed;
            if (!pressed) _settings.ExcelReplaceAllSheets = false;
            _settingsStore.Save(_settings);
            InvalidateRibbon();
        }

        public void SetReplaceAllSheets(bool pressed)
        {
            _settings.ExcelReplaceAllSheets = pressed && _settings.ExcelReplaceMatchingFormats;
            _settingsStore.Save(_settings);
            InvalidateRibbon();
        }

        public void SetQuoteSheetNameInReference(bool pressed)
        {
            _settings.ExcelQuoteSheetNameInReference = pressed;
            _settingsStore.Save(_settings);
            InvalidateRibbon();
        }

        public void SetFinanceFormatPreference(FinanceFormatSetupMode mode)
        {
            _settings.ExcelFinanceFormatMode = FinanceStyleCatalog.ToPersistedModeToken(mode);
            _settingsStore.Save(_settings);
            InvalidateRibbon();
        }

        public string GetFinancePromptPrefLabel()
        {
            switch (FinanceFormatPreference)
            {
                case FinanceFormatSetupMode.SilentNumberFormats:
                    return "Reset default (currently: Finance Silent)";
                case FinanceFormatSetupMode.FinanceStyles:
                    return "Reset default (currently: Finance Styles)";
                case FinanceFormatSetupMode.FormatSelectionOnly:
                    return "Reset default (currently: Format Only)";
                default:
                    return "First-click prompt: Ask per workbook";
            }
        }

        public bool EnsureFinanceFormatSetupForCurrentWorkbook()
        {
            return _styleCommands.EnsureFinanceFormatSetupForOkoFormats();
        }

        // ---- Command Dispatch ----

        public void ExecuteFormatAction(string tag)
        {
            _formatCommands.Execute(tag);
            InvalidateRibbon();
        }

        public void ExecuteZeroAction(string tag)
        {
            _formatCommands.ExecuteZero(tag);
            InvalidateRibbon();
        }

        public void ExecuteStyleAction(string tag)
        {
            _styleCommands.Execute(tag);
            InvalidateRibbon();
        }

        public void ApplyModelRole(string roleKey)
        {
            _styleCommands.ApplyModelRole(roleKey);
            InvalidateRibbon();
        }

        public void ExecuteLambdaAction(string tag)
        {
            _lambdaCommands.Execute(tag);
            InvalidateRibbon();
        }

        public void SetShowOkoLambdaTab(bool show)
        {
            _settings.ExcelShowOkoLambdaTab = show;
            _settingsStore.Save(_settings);
            InvalidateRibbon();
        }

        public string GetLambdaInstallMenuContent() => _lambdaCommands.BuildInstallCatalogMenuXml();

        public string GetLambdaPacksMenuContent() => _lambdaCommands.BuildExtensionPacksMenuXml();

        public void ExecuteLambdaQuickInstall(string name)
        {
            _lambdaCommands.QuickInstallSingleName(name, interactive: true);
            InvalidateRibbon();
        }

        public void ExecuteLambdaPackAction(string tag)
        {
            _lambdaCommands.ExecutePackAction(tag, interactive: true);
            InvalidateRibbon();
        }

        // ---- Alignment (always actual selection, never Scope) ----

        public void ExecuteAlignmentAction(string tag)
        {
            if (!TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("OKO", "Select a worksheet cell range first.");
                return;
            }

            try
            {
                string key = GetSelectionKey();

                if (tag == "CentreAcross")
                {
                    const int xlHAlignCenterAcrossSelection = 7;
                    const int xlHAlignGeneral = 1;
                    bool already = false;
                    try { already = Convert.ToInt32(rng.HorizontalAlignment) == xlHAlignCenterAcrossSelection; } catch { }
                    foreach (dynamic area in rng.Areas)
                    {
                        area.HorizontalAlignment = already ? xlHAlignGeneral : xlHAlignCenterAcrossSelection;
                    }
                    return;
                }

                if (tag == "FirstLRestR" || tag == "FirstLRestRLastL")
                {
                    const int xlHAlignLeft = -4131;
                    const int xlHAlignRight = -4152;
                    const int xlVAlignTop = -4160;
                    foreach (dynamic rawArea in rng.Areas)
                    {
                        dynamic area = rawArea;
                        int rawColCount = Convert.ToInt32(rawArea.Columns.Count);
                        if (rawColCount > 256)
                        {
                            try
                            {
                                dynamic used = rawArea.Worksheet.UsedRange;
                                if (used == null) continue;
                                area = _app.Intersect(rawArea, used);
                                if (area == null) continue;
                            }
                            catch { continue; }
                        }
                        int colCount = Convert.ToInt32(area.Columns.Count);
                        // Apply right+top to the entire area in one COM call, then left only to first (and optionally last) column.
                        area.HorizontalAlignment = xlHAlignRight;
                        area.VerticalAlignment = xlVAlignTop;
                        if (colCount >= 1)
                        {
                            area.Columns[1].HorizontalAlignment = xlHAlignLeft;
                            if (tag == "FirstLRestRLastL" && colCount > 1)
                            {
                                area.Columns[colCount].HorizontalAlignment = xlHAlignLeft;
                            }
                        }
                    }
                    return;
                }

                AlignmentButtonKind btn = tag == "TopLeft"
                    ? AlignmentButtonKind.TopLeft
                    : tag == "Centre"
                        ? AlignmentButtonKind.Centre
                        : AlignmentButtonKind.TopRight;

                AlignmentDecision dec = _alignmentCycle.Next(btn, key);
                int xlH = dec.Horizontal == HorizontalAlign.Left ? -4131
                        : dec.Horizontal == HorizontalAlign.Center ? -4108
                        : -4152;
                int xlV = dec.Vertical == VerticalAlign.Top ? -4160
                        : dec.Vertical == VerticalAlign.Middle ? -4108
                        : -4107;

                foreach (dynamic area in rng.Areas)
                {
                    area.HorizontalAlignment = xlH;
                    area.VerticalAlignment = xlV;
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Alignment", "Could not apply alignment: " + ex.Message);
            }
        }

        // ---- Profile Colours (11 controls) ----

        public void ApplySwatch(string swatchTag)
        {
            if (!Enum.TryParse(swatchTag, true, out SwatchKind kind)) return;
            ColorApplicationResult res = _profile.Palette.ResolveApplication(kind, _colorText, _colorFill);
            if (!res.Applied)
            {
                UiPrompts.ShowInfo("OKO - Profile Colours", res.Message);
                return;
            }

            try
            {
                if (TryGetSelectedRange(out dynamic rng))
                {
                    foreach (dynamic area in rng.Areas)
                    {
                        if (res.FillOleColor.HasValue)
                        {
                            area.Interior.Pattern = 1; // xlPatternSolid
                            area.Interior.Color = res.FillOleColor.Value;
                        }
                        if (res.TextOleColor.HasValue)
                        {
                            area.Font.Color = res.TextOleColor.Value;
                        }
                    }
                    return;
                }

                // Fallback: supported selected Shape(s)
                dynamic sel = _app.Selection;
                if (sel != null)
                {
                    try
                    {
                        dynamic shapeRange = sel.ShapeRange;
                        if (shapeRange != null)
                        {
                            if (res.FillOleColor.HasValue)
                            {
                                shapeRange.Fill.Visible = -1; // msoTrue
                                shapeRange.Fill.Solid();
                                shapeRange.Fill.ForeColor.RGB = res.FillOleColor.Value;
                            }
                            if (res.TextOleColor.HasValue)
                            {
                                shapeRange.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = res.TextOleColor.Value;
                            }
                            return;
                        }
                    }
                    catch { }
                }

                UiPrompts.ShowWarning("OKO - Profile Colours", "Select cells or a supported shape first.");
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Profile Colours", "Could not apply colour: " + ex.Message);
            }
        }

        // ---- Conditional Formats ----

        public void ExecuteConditionalFormat(string tag)
        {
            if (!TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("OKO - Conditional Formats", "Select a cell range first.");
                return;
            }

            try
            {
                string key = GetSelectionKey();
                if (!string.Equals(key, _lastCfKey, StringComparison.Ordinal))
                {
                    _lastCfKey = key;
                    _cfFlagStep = 0;
                    _cfScaleStep = 0;
                }

                if (tag == "ClearAll")
                {
                    if (!UiPrompts.ShowConfirm("OKO - Clear Conditional Formats",
                        "Delete all conditional-formatting rules intersecting the selected area(s)?"))
                    {
                        return;
                    }
                    foreach (dynamic area in rng.Areas)
                    {
                        area.FormatConditions.Delete();
                    }
                    _cfFlagStep = 0;
                    _cfScaleStep = 0;
                    return;
                }

                if (tag == "Flags")
                {
                    // 5-step cycle: 0=+Green/-Red, 1=+Green/-Green, 2=+Red/-Red, 3=+Red/-Green, 4=Clear
                    const int xlIconSets = 6;
                    const int xl3Flags = 6;
                    const int xlIconNoCellIcon = -1;
                    const int xlIconGreenFlag = 19;
                    const int xlIconRedFlag = 21;
                    const int xlConditionValueNumber = 0;
                    const int xlGreater = 5;
                    const int xlGreaterEqual = 7;

                    int currentMode = DetectNativeFlagMode(rng.Areas[1]);
                    int nextMode = ConditionalFormatCycle.NextMode(currentMode, _cfFlagStep);
                    _cfFlagStep = (nextMode + 1) % ConditionalFormatCycle.StepCount;
                    ConditionalFormatCycle.GetPolarity(nextMode, out bool posIsGreen, out bool negIsGreen);

                    foreach (dynamic area in rng.Areas)
                    {
                        RemoveOKOTaggedRules(area, "OKO_CF_FLAG");
                        RemoveFormatConditionsByType(area, xlIconSets);

                        if (nextMode == ConditionalFormatCycle.ModeClear) continue;

                        int posIcon = posIsGreen ? xlIconGreenFlag : xlIconRedFlag;
                        int negIcon = negIsGreen ? xlIconGreenFlag : xlIconRedFlag;

                        dynamic icons = null;
                        try
                        {
                            icons = area.FormatConditions.AddIconSetCondition();
                            icons.IconSet = _app.ActiveWorkbook.IconSets[xl3Flags];
                            icons.ShowIconOnly = false;
                            icons.ReverseOrder = false;
                            icons.IconCriteria[1].Icon = negIcon;
                            icons.IconCriteria[2].Icon = xlIconNoCellIcon;
                            icons.IconCriteria[2].Type = xlConditionValueNumber;
                            icons.IconCriteria[2].Operator = xlGreaterEqual;
                            icons.IconCriteria[2].Value = 0;
                            icons.IconCriteria[3].Icon = posIcon;
                            icons.IconCriteria[3].Type = xlConditionValueNumber;
                            icons.IconCriteria[3].Operator = xlGreater;
                            icons.IconCriteria[3].Value = 0;
                        }
                        finally
                        {
                            ComHelper.SafeRelease((object)icons);
                        }
                    }
                    PromoteScaleNilRules(rng);
                    return;
                }

                if (tag == "ColorScale")
                {
                    // 5-step cycle: 0=+Green/-Red, 1=+Green/-Green, 2=+Red/-Red, 3=+Red/-Green, 4=Clear
                    const int xlExpression = 2;
                    const int xlColorScale = 3;
                    const int xlConditionValueNumber = 0;
                    const int xlConditionValueFormula = 4;
                    const int xlSolid = 1;

                    System.Drawing.Color inkCol = _profile.Palette.GetColor(SwatchKind.Ink);
                    System.Drawing.Color rawPosCol = _profile.Palette.GetColor(SwatchKind.Positive);
                    System.Drawing.Color rawNegCol = _profile.Palette.GetColor(SwatchKind.Negative);
                    int rawPosRgb = ColorPalette.ToOleColor(rawPosCol);
                    int rawNegRgb = ColorPalette.ToOleColor(rawNegCol);
                    int greenRgb = ColorPalette.ToOleColor(ColorPalette.EnsureReadableScaleFill(rawPosCol, inkCol, 7.0));
                    int redRgb = ColorPalette.ToOleColor(ColorPalette.EnsureReadableScaleFill(rawNegCol, inkCol, 7.0));
                    int paperRgb = ColorPalette.TryParseHex(_profile.PaperHex, out System.Drawing.Color paperCol)
                        ? ColorPalette.ToOleColor(paperCol)
                        : ColorPalette.ToOleColor(System.Drawing.Color.White);

                    int currentMode = DetectNativeColorScaleMode(rng.Areas[1], greenRgb, redRgb, rawPosRgb, rawNegRgb);
                    int nextMode = ConditionalFormatCycle.NextMode(currentMode, _cfScaleStep);
                    _cfScaleStep = (nextMode + 1) % ConditionalFormatCycle.StepCount;
                    ConditionalFormatCycle.GetPolarity(nextMode, out bool posIsGreen, out bool negIsGreen);

                    foreach (dynamic area in rng.Areas)
                    {
                        RemoveOKOTaggedRules(area, "OKO_CF_SCALE");
                        RemoveOKOTaggedRules(area, "OKO_CF_TEXT_");
                        RemoveFormatConditionsByType(area, xlColorScale);

                        if (nextMode == ConditionalFormatCycle.ModeClear) continue;

                        int posColor = posIsGreen ? greenRgb : redRgb;
                        int negColor = negIsGreen ? greenRgb : redRgb;
                        string firstAddr = Convert.ToString(area.Cells[1, 1].Address[false, false]);
                        string absAddr = Convert.ToString(area.Address[true, true]);

                        dynamic nilRule = null;
                        dynamic scaleRule = null;
                        try
                        {
                            // 1. Blank/Zero white StopIfTrue rule at first priority so blanks and zeros stay white
                            string nilFormula = $"=OR({firstAddr}=\"\",{firstAddr}=0,N(\"OKO_CF_SCALE_NIL\")=1)";
                            nilRule = area.FormatConditions.Add(xlExpression, Type.Missing, nilFormula);
                            nilRule.Interior.Pattern = xlSolid;
                            nilRule.Interior.Color = paperRgb;
                            nilRule.StopIfTrue = true;

                            // 2. Sign-anchored 3-colour scale (< 0 -> 0=Paper -> > 0) so single-sign ranges never invert
                            scaleRule = area.FormatConditions.AddColorScale(3);
                            scaleRule.ColorScaleCriteria[1].Type = xlConditionValueFormula;
                            scaleRule.ColorScaleCriteria[1].Value = ConditionalFormatCycle.BuildColorScaleMinFormula(absAddr);
                            scaleRule.ColorScaleCriteria[1].FormatColor.Color = negColor;
                            scaleRule.ColorScaleCriteria[2].Type = xlConditionValueNumber;
                            scaleRule.ColorScaleCriteria[2].Value = 0;
                            scaleRule.ColorScaleCriteria[2].FormatColor.Color = paperRgb;
                            scaleRule.ColorScaleCriteria[3].Type = xlConditionValueFormula;
                            scaleRule.ColorScaleCriteria[3].Value = ConditionalFormatCycle.BuildColorScaleMaxFormula(absAddr);
                            scaleRule.ColorScaleCriteria[3].FormatColor.Color = posColor;

                            nilRule.SetFirstPriority();
                        }
                        finally
                        {
                            ComHelper.SafeRelease((object)scaleRule);
                            ComHelper.SafeRelease((object)nilRule);
                        }

                        // 3. Companion expression rules for zero-base text labels produced by OKO_Percent_Change
                        AddTextMovementRule(area, firstAddr,
                            "\"positive from zero\"", "\"zero from negative\"",
                            posColor, "OKO_CF_TEXT_POS");
                        AddTextMovementRule(area, firstAddr,
                            "\"negative from zero\"", "\"zero from positive\"",
                            negColor, "OKO_CF_TEXT_NEG");
                    }
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Conditional Formats", "Could not update conditional formats: " + ex.Message);
            }
        }

        private void AddTextMovementRule(dynamic area, string firstAddr, string phraseA, string phraseB, int fillOleColor, string marker)
        {
            const int xlExpression = 2;
            const int xlSolid = 1;
            string formula = $"=AND(ISTEXT({firstAddr}),OR(LOWER(TRIM({firstAddr}))={phraseA},LOWER(TRIM({firstAddr}))={phraseB}),N(\"{marker}\")=0)";
            dynamic rule = null;
            try
            {
                rule = area.FormatConditions.Add(xlExpression, Type.Missing, formula);
                rule.Interior.Pattern = xlSolid;
                rule.Interior.Color = fillOleColor;
                System.Drawing.Color fillCol = ColorPalette.FromOleColor(fillOleColor);
                System.Drawing.Color textCol = ColorPalette.EnsureReadableOnBackground(
                    _profile.Palette.ChooseContrastingTextColor(fillCol), fillCol, 4.5);
                rule.Font.Color = ColorPalette.ToOleColor(textCol);
                rule.StopIfTrue = true;
                rule.SetFirstPriority();
            }
            finally
            {
                ComHelper.SafeRelease((object)rule);
            }
        }

        private static int DetectNativeFlagMode(dynamic area)
        {
            const int xlIconSets = 6;
            const int xlIconGreenFlag = 19;
            const int xlIconRedFlag = 21;
            try
            {
                int count = Convert.ToInt32(area.FormatConditions.Count);
                for (int i = 1; i <= count; i++)
                {
                    dynamic fc = null;
                    try
                    {
                        fc = area.FormatConditions[i];
                        if (Convert.ToInt32(fc.Type) != xlIconSets) continue;
                        int negIcon = Convert.ToInt32(fc.IconCriteria[1].Icon);
                        int posIcon = Convert.ToInt32(fc.IconCriteria[3].Icon);
                        bool validPos = posIcon == xlIconGreenFlag || posIcon == xlIconRedFlag;
                        bool validNeg = negIcon == xlIconGreenFlag || negIcon == xlIconRedFlag;
                        if (!validPos || !validNeg) continue;
                        return ConditionalFormatCycle.DetectMode(posIcon == xlIconGreenFlag, negIcon == xlIconGreenFlag);
                    }
                    finally
                    {
                        ComHelper.SafeRelease((object)fc);
                    }
                }
            }
            catch { }
            return -1;
        }

        private static int DetectNativeColorScaleMode(dynamic area, int greenRgb, int redRgb, int legacyGreenRgb, int legacyRedRgb)
        {
            const int xlColorScale = 3;
            try
            {
                int count = Convert.ToInt32(area.FormatConditions.Count);
                for (int i = 1; i <= count; i++)
                {
                    dynamic fc = null;
                    try
                    {
                        fc = area.FormatConditions[i];
                        if (Convert.ToInt32(fc.Type) != xlColorScale) continue;
                        if (greenRgb == redRgb) return -2;
                        int negColor = Convert.ToInt32(fc.ColorScaleCriteria[1].FormatColor.Color);
                        int posColor = Convert.ToInt32(fc.ColorScaleCriteria[3].FormatColor.Color);
                        bool posIsGreen = posColor == greenRgb || posColor == legacyGreenRgb;
                        bool posIsRed = posColor == redRgb || posColor == legacyRedRgb;
                        bool negIsGreen = negColor == greenRgb || negColor == legacyGreenRgb;
                        bool negIsRed = negColor == redRgb || negColor == legacyRedRgb;
                        if ((!posIsGreen && !posIsRed) || (!negIsGreen && !negIsRed)) continue;
                        return ConditionalFormatCycle.DetectMode(posIsGreen, negIsGreen);
                    }
                    finally
                    {
                        ComHelper.SafeRelease((object)fc);
                    }
                }
            }
            catch { }
            return -1;
        }

        private static void RemoveFormatConditionsByType(dynamic area, int conditionType)
        {
            try
            {
                int count = Convert.ToInt32(area.FormatConditions.Count);
                for (int i = count; i >= 1; i--)
                {
                    try
                    {
                        dynamic fc = area.FormatConditions[i];
                        if (Convert.ToInt32(fc.Type) == conditionType)
                        {
                            fc.Delete();
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        private static void PromoteScaleNilRules(dynamic rng)
        {
            const int xlExpression = 2;
            try
            {
                foreach (dynamic area in rng.Areas)
                {
                    int count = Convert.ToInt32(area.FormatConditions.Count);
                    for (int i = count; i >= 1; i--)
                    {
                        try
                        {
                            dynamic fc = area.FormatConditions[i];
                            if (Convert.ToInt32(fc.Type) == xlExpression)
                            {
                                string f1 = Convert.ToString(fc.Formula1) ?? string.Empty;
                                if (f1.IndexOf("OKO_CF_SCALE_NIL", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                    f1.IndexOf("OKELY_CF_SCALE_NIL", StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    fc.SetFirstPriority();
                                }
                            }
                        }
                        catch { }
                    }
                }
            }
            catch { }
        }

        private void RemoveOKOTaggedRules(dynamic rng, string markerPrefix)
        {
            string legacyPrefix = markerPrefix.StartsWith("OKO_CF_", StringComparison.OrdinalIgnoreCase)
                ? "OKELY_CF_" + markerPrefix.Substring("OKO_CF_".Length)
                : null;
            dynamic sheet = rng.Worksheet;
            int count = Convert.ToInt32(sheet.Cells.FormatConditions.Count);
            for (int i = count; i >= 1; i--)
            {
                dynamic fc = null;
                dynamic appliesTo = null;
                dynamic inter = null;
                try
                {
                    fc = sheet.Cells.FormatConditions[i];
                    string f1 = Convert.ToString(fc.Formula1) ?? string.Empty;
                    if (f1.IndexOf(markerPrefix, StringComparison.OrdinalIgnoreCase) >= 0 ||
                        (!string.IsNullOrEmpty(legacyPrefix) && f1.IndexOf(legacyPrefix, StringComparison.OrdinalIgnoreCase) >= 0))
                    {
                        appliesTo = fc.AppliesTo;
                        inter = _app.Intersect(appliesTo, rng);
                        if (inter != null)
                        {
                            fc.Delete();
                        }
                    }
                }
                catch { }
                finally
                {
                    ComHelper.SafeRelease((object)inter);
                    ComHelper.SafeRelease((object)appliesTo);
                    ComHelper.SafeRelease((object)fc);
                }
            }
        }

        // ---- Tools & Advanced ----

        private bool IsCloudWorkbook(dynamic wb)
        {
            try
            {
                if (wb == null) return false;
                string path = Convert.ToString(wb.Path) ?? string.Empty;
                if (string.IsNullOrEmpty(path)) return false;
                string fullName = Convert.ToString(wb.FullName) ?? string.Empty;
                if (fullName.StartsWith("https://", StringComparison.OrdinalIgnoreCase) ||
                    fullName.StartsWith("http://", StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
                foreach (string envVar in new[] { "OneDriveCommercial", "OneDrive", "OneDriveConsumer" })
                {
                    string root = Environment.GetEnvironmentVariable(envVar);
                    if (!string.IsNullOrEmpty(root))
                    {
                        if (!root.EndsWith("\\", StringComparison.Ordinal)) root += "\\";
                        if (fullName.StartsWith(root, StringComparison.OrdinalIgnoreCase)) return true;
                    }
                }
                try { if (Convert.ToBoolean(wb.AutoSaveOn)) return true; } catch { }
            }
            catch { }
            return false;
        }

        private dynamic FindNativeRangeLinkControl()
        {
            dynamic cellBar = null;
            dynamic ctl = null;
            try
            {
                cellBar = _app.CommandBars["Cell"];
                if (cellBar == null) return null;
                ctl = cellBar.FindControl(Type.Missing, 34646, Type.Missing, Type.Missing, true);
                if (ctl != null && Convert.ToBoolean(ctl.BuiltIn) && Convert.ToInt32(ctl.Id) == 34646)
                {
                    dynamic match = ctl;
                    ctl = null;
                    return match;
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)ctl);
                ComHelper.SafeRelease((object)cellBar);
            }
            return null;
        }

        public bool IsCopyLinkToRangeEnabled()
        {
            dynamic native = null;
            try
            {
                if (!TryGetSelectedRange(out dynamic rng)) return false;
                if (Convert.ToInt32(rng.Areas.Count) != 1) return false;
                dynamic wb = _app.ActiveWorkbook;
                if (!IsCloudWorkbook(wb)) return false;
                if (ComHelper.TryGetEnabledMso(_app.CommandBars, "CopyLinkToRange")) return true;
                native = FindNativeRangeLinkControl();
                return native != null && Convert.ToBoolean(native.Enabled);
            }
            catch
            {
                return false;
            }
            finally
            {
                ComHelper.SafeRelease((object)native);
            }
        }

        public void ExecuteToolAction(string tag)
        {
            switch (tag)
            {
                case "Inspect":
                    RunInspect();
                    break;
                case "PrepareAndSave":
                    RunPrepareAndSave();
                    break;
                case "Gridlines":
                    ToggleGridlines();
                    break;
                case "Breaks":
                    TogglePageBreaks();
                    break;
                case "CopyDate":
                    CopyTextWithFeedback(TimeService.FormatLocalDate(TimeService.NowUtc, ActiveTimeZone), $"{ActiveTimeZoneLabel} date");
                    break;
                case "CopyTime":
                    CopyTextWithFeedback(TimeService.FormatClockTimestamp(TimeService.NowUtc, ZuluUtc, ActiveTimeZone), ZuluUtc ? "UTC timestamp" : $"{ActiveTimeZoneLabel} timestamp");
                    break;
                case "WorkbookPalette":
                    _styleCommands.InstallWorkbookPaletteColors();
                    break;
                case "CopyLinkToRange":
                    ExecuteCopyLinkToRange();
                    break;
                case "CopyRefAndLink":
                    CopyReferenceAndLink();
                    break;
                case "CopySheetRef":
                    CopyReference(asFormula: false);
                    break;
                case "CopyFormulaRef":
                    CopyReference(asFormula: true);
                    break;
                case "PasteRefToComment":
                    PasteRefToComment();
                    break;
                case "OkoSettings":
                    ShowOkoSettings();
                    break;
                case "BuildInfo":
                    UiPrompts.ShowBuildInfo("OKO - Build Info",
                        BuildMetadata.FormatBuildInfoText("Microsoft Excel (Desktop Windows)", "Microsoft 365, Office 2024, Office 2021, Office 2019"),
                        "Microsoft Excel");
                    break;
            }
        }

        private bool TryInvokeNativeRangeLink()
        {
            if (ComHelper.TryExecuteMso(_app.CommandBars, "CopyLinkToRange"))
            {
                return true;
            }

            dynamic native = null;
            try
            {
                native = FindNativeRangeLinkControl();
                if (native != null && Convert.ToBoolean(native.Enabled))
                {
                    bool prevVisible = true;
                    try
                    {
                        prevVisible = Convert.ToBoolean(native.Visible);
                        native.Visible = true;
                        native.Execute();
                        return true;
                    }
                    finally
                    {
                        try { native.Visible = prevVisible; } catch { }
                    }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)native);
            }
            return false;
        }

        private void ExecuteCopyLinkToRange()
        {
            if (!IsCopyLinkToRangeEnabled())
            {
                UiPrompts.ShowWarning("OKO - Copy Link to Range",
                    "Copy link to range requires a single contiguous range in a saved OneDrive or SharePoint workbook.");
                return;
            }

            if (TryInvokeNativeRangeLink())
            {
                return;
            }

            UiPrompts.ShowWarning("OKO - Copy Link to Range",
                "Excel's native range-link command is unavailable for this workbook.");
        }

        private void RunInspect()
        {
            if (!TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("OKO - Inspect", "Select cells to inspect.");
                return;
            }
            try
            {
                var sb = new StringBuilder();
                sb.AppendLine($"Workbook: {rng.Worksheet.Parent.Name}");
                sb.AppendLine($"Worksheet: {rng.Worksheet.Name}");
                sb.AppendLine($"Address: {rng.Address}");
                sb.AppendLine($"Active Scope: {_scope}");
                sb.AppendLine($"NumberFormat: {DescribeMixed(rng.NumberFormat)}");
                sb.AppendLine($"Style: {DescribeStyle(rng)}");
                sb.AppendLine($"HorizontalAlignment: {DescribeMixed(rng.HorizontalAlignment)}");
                sb.AppendLine($"VerticalAlignment: {DescribeMixed(rng.VerticalAlignment)}");
                sb.AppendLine($"WrapText: {DescribeMixed(rng.WrapText)}");
                sb.AppendLine($"Font: {DescribeMixed(rng.Font.Name)} {DescribeMixed(rng.Font.Size)} pt, Bold={DescribeMixed(rng.Font.Bold)}");
                sb.AppendLine($"Active Profile: {_profile.Label} (External={_profile.IsExternalProfileLoaded})");
                UiPrompts.ShowInspectReport("OKO - Selection Inspect", sb.ToString());
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Inspect", ex.Message);
            }
        }

        private static string DescribeMixed(object value)
        {
            if (value == null || value is DBNull) return "(Mixed)";
            return value.ToString();
        }

        private static string DescribeStyle(dynamic rng)
        {
            try { return Convert.ToString(rng.Style.Name); } catch { return "(Mixed)"; }
        }

        private static bool WorkbookHasHiddenWorksheets(dynamic wb)
        {
            foreach (dynamic ws in wb.Worksheets)
            {
                try { if (Convert.ToInt32(ws.Visible) != -1) return true; } catch { }
            }
            return false;
        }

        private static Dictionary<string, int> CaptureWorksheetVisibility(dynamic wb)
        {
            var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (dynamic ws in wb.Worksheets)
            {
                try { map[Convert.ToString(ws.Name)] = Convert.ToInt32(ws.Visible); } catch { }
            }
            return map;
        }

        private static void RestoreWorksheetVisibility(dynamic wb, Dictionary<string, int> visibility)
        {
            if (visibility == null) return;
            foreach (dynamic ws in wb.Worksheets)
            {
                try
                {
                    string name = Convert.ToString(ws.Name);
                    if (visibility.TryGetValue(name, out int vis) && Convert.ToInt32(ws.Visible) != vis)
                    {
                        ws.Visible = vis;
                    }
                }
                catch { }
            }
        }

        private void RunPrepareAndSave()
        {
            try
            {
                dynamic wb = _app.ActiveWorkbook;
                if (wb == null)
                {
                    UiPrompts.ShowWarning("OKO - Prepare and Save", "No active workbook.");
                    return;
                }
                if ((bool)wb.ReadOnly)
                {
                    UiPrompts.ShowWarning("OKO - Prepare and Save", "This workbook is read-only. Use Save As to save a writable copy.");
                    return;
                }
                if (Convert.ToBoolean(wb.ProtectStructure) && WorkbookHasHiddenWorksheets(wb))
                {
                    UiPrompts.ShowWarning("OKO - Prepare and Save",
                        "The workbook structure is protected and contains hidden worksheets. Unprotect structure before running Prepare and Save.");
                    return;
                }

                dynamic originalSheet = _app.ActiveSheet;
                dynamic originalWindow = _app.ActiveWindow;
                var visibility = CaptureWorksheetVisibility(wb);
                bool origUpdating = (bool)_app.ScreenUpdating;
                bool origEvents = true;
                try { origEvents = Convert.ToBoolean(_app.EnableEvents); _app.EnableEvents = false; } catch { }
                _app.ScreenUpdating = false;
                try
                {
                    foreach (dynamic win in wb.Windows)
                    {
                        bool winVisible = true;
                        try { winVisible = Convert.ToBoolean(win.Visible); } catch { }
                        if (!winVisible) continue;
                        win.Activate();
                        foreach (dynamic ws in wb.Worksheets)
                        {
                            int origVis = Convert.ToInt32(ws.Visible);
                            if (origVis != -1) ws.Visible = -1; // xlSheetVisible
                            ws.Activate();
                            try { ws.Range["A1"].Select(); } catch { }
                            try { win.ScrollRow = 1; win.ScrollColumn = 1; } catch { }
                            if (origVis != -1)
                            {
                                try { originalSheet.Activate(); } catch { }
                                ws.Visible = origVis;
                            }
                        }
                    }
                    try { originalWindow.Activate(); } catch { }
                    try { originalSheet.Activate(); } catch { }
                    try { originalSheet.Range["A1"].Select(); } catch { }
                    try { originalWindow.ScrollRow = 1; originalWindow.ScrollColumn = 1; } catch { }
                }
                finally
                {
                    RestoreWorksheetVisibility(wb, visibility);
                    try { _app.EnableEvents = origEvents; } catch { }
                    try { _app.ScreenUpdating = origUpdating; } catch { }
                }

                if (string.IsNullOrEmpty(Convert.ToString(wb.Path)))
                {
                    _app.Dialogs[5].Show(); // xlDialogSaveAs = 5
                }
                else
                {
                    wb.Save();
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Prepare and Save", "Could not prepare and save workbook: " + ex.Message);
            }
        }

        private void ToggleGridlines()
        {
            try
            {
                dynamic wb = _app.ActiveWorkbook;
                dynamic win = _app.ActiveWindow;
                if (wb == null || win == null) return;
                if (Convert.ToBoolean(wb.ProtectStructure) && WorkbookHasHiddenWorksheets(wb))
                {
                    UiPrompts.ShowWarning("OKO - Gridlines",
                        "The workbook structure is protected and contains hidden worksheets. Unprotect structure before toggling gridlines.");
                    return;
                }

                dynamic originalSheet = _app.ActiveSheet;
                TryGetSelectedRange(out dynamic originalSel);
                var visibility = CaptureWorksheetVisibility(wb);
                bool origUpdating = (bool)_app.ScreenUpdating;
                bool origEvents = true;
                try { origEvents = Convert.ToBoolean(_app.EnableEvents); _app.EnableEvents = false; } catch { }
                _app.ScreenUpdating = false;
                try
                {
                    bool allHidden = true;
                    foreach (dynamic ws in wb.Worksheets)
                    {
                        int origVis = Convert.ToInt32(ws.Visible);
                        if (origVis != -1) ws.Visible = -1;
                        ws.Activate();
                        if (Convert.ToBoolean(win.DisplayGridlines)) allHidden = false;
                        if (origVis != -1)
                        {
                            try { originalSheet.Activate(); } catch { }
                            ws.Visible = origVis;
                        }
                        if (!allHidden) break;
                    }

                    bool target = allHidden;
                    foreach (dynamic ws in wb.Worksheets)
                    {
                        int origVis = Convert.ToInt32(ws.Visible);
                        if (origVis != -1) ws.Visible = -1;
                        ws.Activate();
                        win.DisplayGridlines = target;
                        if (origVis != -1)
                        {
                            try { originalSheet.Activate(); } catch { }
                            ws.Visible = origVis;
                        }
                    }
                }
                finally
                {
                    try { originalSheet.Activate(); } catch { }
                    RestoreWorksheetVisibility(wb, visibility);
                    try { originalSel?.Select(); } catch { }
                    try { _app.EnableEvents = origEvents; } catch { }
                    try { _app.ScreenUpdating = origUpdating; } catch { }
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Gridlines", ex.Message);
            }
        }

        private void TogglePageBreaks()
        {
            try
            {
                dynamic wb = _app.ActiveWorkbook;
                if (wb == null) return;
                bool allHidden = true;
                foreach (dynamic ws in wb.Worksheets)
                {
                    try
                    {
                        if ((bool)ws.DisplayPageBreaks)
                        {
                            allHidden = false;
                            break;
                        }
                    }
                    catch { }
                }
                bool target = allHidden;
                foreach (dynamic ws in wb.Worksheets)
                {
                    try { ws.DisplayPageBreaks = target; } catch { }
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Page Breaks", ex.Message);
            }
        }

        private static string ReadRelativeAreaAddress(dynamic area)
        {
            try { return Convert.ToString(area.Address[false, false]); }
            catch
            {
                return Convert.ToString(area.Address);
            }
        }

        private static List<string> ReadSelectedWorksheetNames(dynamic win, out int selectedSheetCount)
        {
            var names = new List<string>();
            selectedSheetCount = 0;
            try
            {
                dynamic selected = win.SelectedSheets;
                if (selected == null) return names;
                selectedSheetCount = Convert.ToInt32(selected.Count);
                foreach (dynamic sh in selected)
                {
                    try
                    {
                        string name = Convert.ToString(sh.Name);
                        if (!string.IsNullOrEmpty(name))
                        {
                            names.Add(name);
                        }
                    }
                    catch { }
                }
            }
            catch { }
            return names;
        }

        private bool TryResolveReferenceTarget(
            bool allowMultiArea,
            bool allowGroupedSheets,
            out dynamic rng,
            out List<string> sheetNames,
            out List<string> areaAddresses)
        {
            rng = null;
            sheetNames = new List<string>();
            areaAddresses = new List<string>();

            try
            {
                dynamic win = _app.ActiveWindow;
                if (win == null)
                {
                    UiPrompts.ShowWarning("OKO - Copy Reference", "No active worksheet window.");
                    return false;
                }

                List<string> selectedSheets = ReadSelectedWorksheetNames(win, out int selectedCount);
                if (!allowGroupedSheets && selectedCount != 1)
                {
                    UiPrompts.ShowWarning("OKO - Copy Reference", "Ungroup worksheets before copying a formula reference or range link.");
                    return false;
                }

                if (selectedCount == 1 &&
                    !string.IsNullOrEmpty(_capturedRightClickSheetName) &&
                    !string.IsNullOrEmpty(_capturedRightClickRangeAddr) &&
                    Convert.ToInt64(win.Hwnd) == _capturedRightClickHwnd &&
                    string.Equals(GetSelectionKey(), _capturedRightClickSelectionKey, StringComparison.Ordinal))
                {
                    dynamic ws = null;
                    try
                    {
                        ws = _app.ActiveWorkbook?.Worksheets[_capturedRightClickSheetName];
                        if (ws != null) rng = ws.Range[_capturedRightClickRangeAddr];
                    }
                    catch { rng = null; }
                    finally { ComHelper.SafeRelease((object)ws); }
                }

                if (allowGroupedSheets && selectedSheets.Count > 0)
                {
                    sheetNames.AddRange(selectedSheets);
                }
            }
            catch { }

            if (rng == null && !TryGetSelectedRange(out rng))
            {
                UiPrompts.ShowWarning("OKO", allowMultiArea ? "Select at least one cell range first." : "Select a single contiguous cell range first.");
                return false;
            }

            int areaCount = Convert.ToInt32(rng.Areas.Count);
            if (!allowMultiArea && areaCount != 1)
            {
                UiPrompts.ShowWarning("OKO - Copy Reference", "Select a single contiguous range (multi-area selections are not supported for formula references or range links).");
                return false;
            }

            for (int i = 1; i <= areaCount; i++)
            {
                string addr = ReadRelativeAreaAddress(rng.Areas[i]);
                if (!string.IsNullOrWhiteSpace(addr))
                {
                    areaAddresses.Add(addr);
                }
            }
            if (areaAddresses.Count == 0)
            {
                UiPrompts.ShowWarning("OKO - Copy Reference", "Could not read the selected cell address.");
                return false;
            }

            if (sheetNames.Count == 0)
            {
                string activeSheetName = Convert.ToString(rng.Worksheet.Name);
                if (!string.IsNullOrEmpty(activeSheetName))
                {
                    sheetNames.Add(activeSheetName);
                }
            }

            return sheetNames.Count > 0;
        }

        internal bool TryBuildReferenceForSelection(bool asFormula, out string formatted)
        {
            formatted = null;
            bool allowMulti = !asFormula;
            if (!TryResolveReferenceTarget(
                allowMultiArea: allowMulti,
                allowGroupedSheets: allowMulti,
                out _,
                out List<string> sheetNames,
                out List<string> areaAddresses))
            {
                return false;
            }

            formatted = asFormula
                ? ReferenceFormatter.FormatSingleAreaReference(sheetNames[0], areaAddresses[0], asFormula: true, quoteSheetName: true)
                : ReferenceFormatter.FormatMultiAreaReference(sheetNames, areaAddresses, quoteSheetName: _settings.ExcelQuoteSheetNameInReference);
            return true;
        }

        public void CopyReference(bool asFormula)
        {
            try
            {
                if (!TryBuildReferenceForSelection(asFormula, out string formatted)) return;
                if (!asFormula)
                {
                    _lastCopiedSheetRef = formatted;
                    _lastCopiedRangeUrl = string.Empty;
                    _lastCopiedCloudHost = string.Empty;
                    _lastCopyWasRefAndLink = false;
                }
                else
                {
                    // Clear stale ref+link state when user copies a formula reference instead
                    _lastCopiedRangeUrl = string.Empty;
                    _lastCopyWasRefAndLink = false;
                }
                CopyTextWithFeedback(formatted, asFormula ? "formula reference" : "sheet and cell reference");
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Copy Reference", ex.Message);
            }
            finally
            {
                ClearCapturedRightClick();
            }
        }

        /// <summary>
        /// Copies the sheet and cell reference onto clipboard history first, then either invokes
        /// Excel's native OneDrive/SharePoint Link to this Range command or copies a clickable file:// range URL.
        /// </summary>
        public void CopyReferenceAndLink()
        {
            if (_isCopyingRefAndLink) return;
            _isCopyingRefAndLink = true;
            dynamic rng = null;
            dynamic rngWs = null;
            try
            {
                if (!TryResolveReferenceTarget(
                    allowMultiArea: false,
                    allowGroupedSheets: false,
                    out rng,
                    out List<string> sheetNames,
                    out List<string> areaAddresses))
                {
                    return;
                }
                string sheetName = sheetNames[0];
                string areaAddr = areaAddresses[0];
                string sheetRef = ReferenceFormatter.FormatSingleAreaReference(
                    sheetName,
                    areaAddr,
                    asFormula: false,
                    quoteSheetName: _settings.ExcelQuoteSheetNameInReference);

                // Extract workbook metadata & cloud host BEFORE any DoEvents pause (prevents re-entrancy RCW invalidation!)
                rngWs = rng.Worksheet;
                dynamic wb = rngWs.Parent;
                string wbPath = string.Empty;
                string wbFullName = string.Empty;
                try { wbPath = Convert.ToString(wb.Path) ?? string.Empty; } catch { }
                try { wbFullName = Convert.ToString(wb.FullName) ?? string.Empty; } catch { }
                bool isCloud = IsCloudWorkbook(wb);
                string cloudHost = ExtractHttpsHost(wbFullName);

                ComHelper.SafeRelease((object)rngWs); rngWs = null;
                ComHelper.SafeRelease((object)rng); rng = null;

                _lastCopiedSheetRef = sheetRef;
                _lastCopiedRangeUrl = string.Empty;
                _lastCopiedCloudHost = cloudHost;
                _lastCopyWasRefAndLink = true;

                if (!ClipboardHelper.TrySetUnicodeText(sheetRef, out string clipErr))
                {
                    UiPrompts.ShowError("OKO - Clipboard", clipErr);
                    return;
                }

                if (string.IsNullOrWhiteSpace(wbPath) || string.IsNullOrWhiteSpace(wbFullName))
                {
                    _lastCopyWasRefAndLink = false;
                    UiPrompts.ShowWarning("OKO - Copy Reference & Link",
                        $"Copied {sheetRef} to the clipboard. Save this workbook first to generate a OneDrive/SharePoint or file-path range link.");
                    return;
                }

                // Give Windows Clipboard History (Win+V) ~250 ms to snapshot the sheet/cell reference
                // before placing the range link on top of the clipboard.
                if (!UiPrompts.IsHeadlessAutomation && UiPrompts.AutomationHook == null)
                {
                    for (int i = 0; i < 5; i++)
                    {
                        System.Windows.Forms.Application.DoEvents();
                        System.Threading.Thread.Sleep(50);
                    }
                }

                if (isCloud && TryInvokeNativeRangeLink())
                {
                    // Native CopyLinkToRange writes an https:// URL asynchronously in M365; briefly poll
                    // so we cache it deterministically if it lands quickly (eliminating the race on immediate paste!).
                    if (!UiPrompts.IsHeadlessAutomation && UiPrompts.AutomationHook == null)
                    {
                        for (int attempt = 0; attempt < 10; attempt++)
                        {
                            System.Windows.Forms.Application.DoEvents();
                            System.Threading.Thread.Sleep(60);
                            if (ClipboardHelper.TryGetUnicodeText(out string maybeUrl) &&
                                !string.Equals(maybeUrl.Trim(), sheetRef, StringComparison.Ordinal) &&
                                ReferenceFormatter.LooksLikeOfficeCloudLink(maybeUrl.Trim(), cloudHost))
                            {
                                _lastCopiedRangeUrl = maybeUrl.Trim();
                                break;
                            }
                        }
                    }
                    return;
                }

                string rangeUrl = ReferenceFormatter.BuildWorkbookRangeUrl(wbFullName, sheetName, areaAddr);
                _lastCopiedRangeUrl = rangeUrl;
                if (!ClipboardHelper.TrySetUnicodeText(rangeUrl, out string urlErr))
                {
                    UiPrompts.ShowError("OKO - Clipboard", urlErr);
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Copy Reference & Link", ex.Message);
            }
            finally
            {
                ComHelper.SafeRelease((object)rngWs);
                ComHelper.SafeRelease((object)rng);
                ClearCapturedRightClick();
                _isCopyingRefAndLink = false;
            }
        }

        private static string ExtractHttpsHost(string maybeUrl)
        {
            if (string.IsNullOrWhiteSpace(maybeUrl)) return string.Empty;
            if (Uri.TryCreate(maybeUrl.Trim(), UriKind.Absolute, out Uri uri) &&
                string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
            {
                return uri.Host ?? string.Empty;
            }
            return string.Empty;
        }

        /// <summary>
        /// Dynamically pastes the last copied OKO sheet/cell reference and live clipboard range URL
        /// into the active/right-clicked cell's modern Excel Threaded Comment (creating a new thread or appending a reply).
        /// Supports Office 2019 / .xls Compatibility Mode fallback to legacy Notes, checks sheet protection before
        /// prompting, and releases all temporary COM RCWs.
        /// </summary>
        public void PasteRefToComment()
        {
            dynamic targetCell = null;
            dynamic targetWs = null;
            dynamic existingThreaded = null;
            dynamic replyObj = null;
            dynamic existingLegacy = null;
            dynamic newThreaded = null;
            dynamic newLegacy = null;
            dynamic legacyShape = null;
            dynamic legacyTextFrame = null;

            try
            {
                // 1. Resolve exact target single cell: right-clicked cell -> ActiveCell -> top-left of selection
                try
                {
                    dynamic win = _app?.ActiveWindow;
                    if (win != null &&
                        !string.IsNullOrEmpty(_capturedRightClickSheetName) &&
                        !string.IsNullOrEmpty(_capturedRightClickCellAddr) &&
                        Convert.ToInt64(win.Hwnd) == _capturedRightClickHwnd &&
                        string.Equals(GetSelectionKey(), _capturedRightClickSelectionKey, StringComparison.Ordinal))
                    {
                        dynamic ws = null;
                        try
                        {
                            ws = _app.ActiveWorkbook?.Worksheets[_capturedRightClickSheetName];
                            if (ws != null) targetCell = ws.Range[_capturedRightClickCellAddr];
                        }
                        catch { targetCell = null; }
                        finally { ComHelper.SafeRelease((object)ws); }
                    }
                }
                catch { }

                if (targetCell == null)
                {
                    try { targetCell = _app?.ActiveCell; } catch { }
                }
                dynamic selRng = null;
                if (targetCell == null && TryGetSelectedRange(out selRng))
                {
                    dynamic selCells = null;
                    try
                    {
                        selCells = selRng.Cells;
                        targetCell = selCells[1, 1];
                    }
                    catch { targetCell = selRng; selRng = null; }
                    finally
                    {
                        ComHelper.SafeRelease((object)selCells);
                        if (!ReferenceEquals(selRng, targetCell)) ComHelper.SafeRelease((object)selRng);
                    }
                }
                if (targetCell == null)
                {
                    UiPrompts.ShowWarning("OKO - Paste Reference to Comment", "Select a target worksheet cell first.");
                    return;
                }

                // 2. Build validated payload (blocks unrelated secrets/passwords and remote SMB NTLM URLs!)
                string activeHost = _lastCopiedCloudHost;
                if (string.IsNullOrEmpty(activeHost))
                {
                    try { activeHost = ExtractHttpsHost(Convert.ToString(_app?.ActiveWorkbook?.FullName)); } catch { }
                }

                ClipboardHelper.TryGetUnicodeText(out string clipText);
                string payload = ReferenceFormatter.BuildCommentReferencePayload(
                    clipText,
                    _lastCopiedSheetRef,
                    _lastCopiedRangeUrl,
                    _lastCopyWasRefAndLink,
                    activeHost);

                if (string.IsNullOrWhiteSpace(payload))
                {
                    UiPrompts.ShowWarning("OKO - Paste Reference to Comment",
                        "No copied cell reference or link was found. Use 'Copy sheet and cell reference' or 'Copy sheet and cell reference & link' first.");
                    return;
                }

                // 3. Check worksheet protection up front (avoid misleading confirm prompt on protected sheet!)
                try
                {
                    targetWs = targetCell.Worksheet;
                    if (targetWs != null && Convert.ToBoolean(targetWs.ProtectContents))
                    {
                        UiPrompts.ShowWarning("OKO - Protected Worksheet",
                            "This worksheet is protected. Unprotect the sheet (or allow Edit Objects) before adding or editing comments.");
                        return;
                    }
                }
                catch { }

                // 4. Existing modern Threaded Comment -> append a clean reply
                try { existingThreaded = targetCell.CommentThreaded; } catch { }
                if (existingThreaded != null)
                {
                    replyObj = existingThreaded.AddReply(payload);
                    return;
                }

                // 5. Existing legacy Note -> Excel forbids mixing a Note and Threaded Comment on the same cell
                try { existingLegacy = targetCell.Comment; } catch { }
                if (existingLegacy != null)
                {
                    if (!UiPrompts.ShowConfirm("OKO - Existing Note",
                        "This cell already has a legacy Note (Excel cannot hold both a Note and a Threaded Comment on the same cell).\n\nAppend the copied reference/link to the existing Note instead?"))
                    {
                        return;
                    }
                    string prevText = string.Empty;
                    try { prevText = Convert.ToString(existingLegacy.Text()) ?? string.Empty; } catch { }
                    string notePayload = payload.Replace("\r\n", "\n");
                    string combined = string.IsNullOrEmpty(prevText)
                        ? notePayload
                        : prevText.TrimEnd('\r', '\n') + "\n" + notePayload;
                    existingLegacy.Text(combined);
                    TryAutoSizeLegacyNote(existingLegacy);
                    return;
                }

                // 6. No existing comment/note -> create a modern Threaded Comment, with Office 2019 / .xls fallback to AddComment
                try
                {
                    newThreaded = targetCell.AddCommentThreaded(payload);
                }
                catch (Exception threadedEx)
                {
                    try
                    {
                        newLegacy = targetCell.AddComment(payload.Replace("\r\n", "\n"));
                        TryAutoSizeLegacyNote(newLegacy);
                    }
                    catch
                    {
                        throw threadedEx;
                    }
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Paste Reference to Comment",
                    "Could not insert comment (ensure the worksheet is unprotected and Excel is not in cell Edit Mode): " + ex.Message);
            }
            finally
            {
                ComHelper.SafeRelease((object)legacyTextFrame);
                ComHelper.SafeRelease((object)legacyShape);
                ComHelper.SafeRelease((object)newLegacy);
                ComHelper.SafeRelease((object)newThreaded);
                ComHelper.SafeRelease((object)existingLegacy);
                ComHelper.SafeRelease((object)replyObj);
                ComHelper.SafeRelease((object)existingThreaded);
                ComHelper.SafeRelease((object)targetWs);
                ComHelper.SafeRelease((object)targetCell);
                ClearCapturedRightClick();
            }
        }

        private static void TryAutoSizeLegacyNote(dynamic commentObj)
        {
            dynamic shape = null;
            dynamic textFrame = null;
            try
            {
                shape = commentObj.Shape;
                if (shape != null)
                {
                    textFrame = shape.TextFrame;
                    textFrame.AutoSize = true;
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)textFrame);
                ComHelper.SafeRelease((object)shape);
            }
        }

        // ---- OKO XL Audit & Visualisation Tab ----

        public bool IsOkoXlWorkbookActionEnabled()
        {
            try
            {
                return _app != null && _app.ActiveWorkbook != null;
            }
            catch
            {
                return false;
            }
        }

        public void SetShowOkoXlTab(bool show)
        {
            _settings.ExcelShowOkoXlTab = show;
            _settingsStore.Save(_settings);
            InvalidateRibbon();
        }

        public WorkbookAuditOptions BuildAuditOptions(AuditScanScope scope, string activeSheetName)
        {
            return WorkbookAuditOptions.FromSettings(_settings, scope, activeSheetName);
        }

        public bool EditAuditSettings(System.Windows.Forms.IWin32Window owner = null)
        {
            if (OkoXlSettingsDialog.Show(_settings, owner))
            {
                _settingsStore.Save(_settings);
                return true;
            }
            return false;
        }

        public void ExecuteOkoXlAction(string tag)
        {
            _auditCommands.Execute(tag);
        }

        public void ShowOkoSettings()
        {
            OkoSettingsDialogResult res = OkoSettingsDialog.Show(_settingsStore, _profile, _settings);
            if (res != null && res.Changed)
            {
                _settings = res.Settings ?? _settingsStore.Load();
                _profile = res.ActiveProfile ?? _settingsStore.LoadActiveProfile(_settings);
                InvalidateRibbon();
            }
        }

        public void ReloadProfileAndSettings()
        {
            _settings = _settingsStore.Load();
            _profile = _settingsStore.LoadActiveProfile(_settings);
            InvalidateRibbon();
        }

        private static void CopyTextWithFeedback(string text, string label)
        {
            if (!ClipboardHelper.TrySetUnicodeText(text, out string err))
            {
                UiPrompts.ShowError("OKO - Clipboard", err);
            }
        }

        // ---- Automation bridge for desktop integration tests ----

        public string InvokeCommandForAutomation(string commandId, string arg)
        {
            if (!UiPrompts.IsIsolatedTestSession && UiPrompts.AutomationHook == null)
            {
                return "ERROR:Automation disabled outside isolated test sessions.";
            }
            try
            {
                switch (commandId)
                {
                    case "LoadModelStyles": _styleCommands.Execute("LoadModelStyles"); return "OK";
                    case "LoadFinanceStyles": _styleCommands.Execute("LoadFinanceStyles"); return "OK";
                    case "LoadFinanceSilent": _styleCommands.Execute("LoadFinanceSilent"); return "OK";
                    case "ResetFinanceFormatPrompt": _styleCommands.Execute("ResetFinanceFormatPrompt"); return "OK";
                    case "ApplyModelRole": _styleCommands.ApplyModelRole(arg); return "OK";
                    case "NormalAppearance": _styleCommands.Execute("NormalAppearance"); return "OK";
                    case "ExcelDefaultAppearance": _styleCommands.Execute("ExcelDefaultAppearance"); return "OK";
                    case "ToggleProfileQuickStyles": _styleCommands.ToggleProfileQuickStyles(bool.Parse(arg)); return "OK";
                    case "Format": _formatCommands.Execute(arg); return "OK";
                    case "Zero": _formatCommands.ExecuteZero(arg); return "OK";
                    case "SetScope": SetScopeByTag(arg); return "OK";
                    case "SetReplaceMatching": SetReplaceMatchingFormats(bool.Parse(arg)); return "OK";
                    case "SetReplaceAllSheets": SetReplaceAllSheets(bool.Parse(arg)); return "OK";
                    case "Align": ExecuteAlignmentAction(arg); return "OK";
                    case "SetColorModes":
                        var parts = arg.Split(',');
                        _colorText = bool.Parse(parts[0]);
                        _colorFill = bool.Parse(parts[1]);
                        return "OK";
                    case "Swatch": ApplySwatch(arg); return "OK";
                    case "Conditional": ExecuteConditionalFormat(arg); return "OK";
                    case "Lambda": _lambdaCommands.Execute(arg); return "OK";
                    case "SetShowOkoLambdaTab": SetShowOkoLambdaTab(bool.Parse(arg)); return "OK";
                    case "LambdaInstallMenuXml": return _lambdaCommands.BuildInstallCatalogMenuXml();
                    case "LambdaPacksMenuXml": return _lambdaCommands.BuildExtensionPacksMenuXml();
                    case "LambdaQuickInstall": return _lambdaCommands.QuickInstallSingleName(arg, interactive: false);
                    case "LambdaPackAction": return _lambdaCommands.ExecutePackAction(arg, interactive: false);
                    case "InstallLambdaPackZip": return _lambdaCommands.InstallPackFromZipDirect(arg);
                    case "LinkLambdaPackFolder": return _lambdaCommands.LinkPackFolderDirect(arg);
                    case "CaptureActiveNamesToLibrary": return _lambdaCommands.CaptureActiveWorkbookNamesToLibraryDirect(null, string.IsNullOrWhiteSpace(arg) ? "Custom" : arg);
                    case "InsertLambdaFromPanel":
                        {
                            string[] fnParts = (arg ?? string.Empty).Split('|');
                            if (fnParts.Length < 1 || string.IsNullOrWhiteSpace(fnParts[0])) return "ERROR:Expected funcName|arg1|arg2...";
                            DefinedNameSpec spec = _lambdaCommands.GetEffectiveCatalog()
                                .FirstOrDefault(s => string.Equals(s.Name, fnParts[0], StringComparison.OrdinalIgnoreCase));
                            return _lambdaCommands.InsertFunctionFromPanel(spec, fnParts.Skip(1).ToList(), interactive: false);
                        }
                    case "InstallAll29NamesDirect": _lambdaCommands.InstallSelectedNamesDirect(DefinedNameCatalog.PickerNames.Select(n => n.Name).ToList()); return "OK";
                    case "ImportNamesDirect":
                        {
                            string[] iParts = (arg ?? string.Empty).Split('|');
                            if (iParts.Length < 1 || string.IsNullOrWhiteSpace(iParts[0])) return "ERROR:Expected sourcePath|copySheets|saveToLibrary";
                            bool copySheets = iParts.Length >= 2 && bool.TryParse(iParts[1], out bool cs) && cs;
                            bool saveToLib = iParts.Length >= 3 && bool.TryParse(iParts[2], out bool sl) && sl;
                            return _lambdaCommands.ImportNamesFromFileDirect(iParts[0], copySheets, saveToLib);
                        }
                    case "Tool": ExecuteToolAction(arg); return "OK";
                    case "PaintCellFill":
                        ToggleCellColorPainter("FillOnly", !_cellPainter.IsPressed(CellColorPaintMode.FillOnly));
                        return _cellPainter.IsArmed ? "ARMED" : "DISARMED";
                    case "PaintCellFillText":
                        ToggleCellColorPainter("FillAndText", !_cellPainter.IsPressed(CellColorPaintMode.FillAndText));
                        return _cellPainter.IsArmed ? "ARMED" : "DISARMED";
                    case "SimulateSelectionChange":
                        if (TryGetSelectedRange(out dynamic sRng)) OnSheetSelectionChanged(null, (object)sRng);
                        else OnSheetSelectionChanged(null, null);
                        return _cellPainter.IsArmed ? "ARMED" : "DISARMED";
                    case "GetCellPainterState":
                        return _cellPainter.IsArmed ? ("ARMED:" + _cellPainter.ActiveMode) : "IDLE";
                    case "OkoXl":
                        ExecuteOkoXlAction(arg);
                        return "OK";
                    case "SetShowOkoXlTab":
                        SetShowOkoXlTab(bool.Parse(arg));
                        return "OK";
                    case "ReloadSettings":
                        ReloadProfileAndSettings();
                        return "OK";
                    case "PasteRefToComment":
                        PasteRefToComment();
                        return "OK";
                    case "CompareOpenXml":
                        {
                            string[] paths = (arg ?? string.Empty).Split('|');
                            if (paths.Length != 2) return "ERROR:Expected basePath|revPath";
                            var diff = _auditCommands.CompareOpenXmlFiles(paths[0], paths[1]);
                            return $"DIFFS:{diff.TotalDifferences}|VBA:{diff.VbaStatus}";
                        }
                    case "GetLastAuditSummary":
                        {
                            var b = _auditCommands.LastBundle;
                            if (b == null) return "NONE";
                            return $"HR:{b.RiskReport.HighRiskCount}|W:{b.RiskReport.WeaknessCount}|O:{b.RiskReport.ObservationCount}|HYG:{b.HygieneReport.ActionNeededCount}|EDGES:{b.DependencyGraph.Edges.Count}";
                        }
                    default: return "UNKNOWN:" + commandId;
                }
            }
            catch (Exception ex)
            {
                return "ERROR:" + ex.Message;
            }
        }

        public string GetDiagnosticsJson()
        {
            return $"{{\"host\":\"Excel\",\"version\":\"{BuildMetadata.Version}\",\"scope\":\"{_scope}\",\"zulu\":{ZuluUtc.ToString().ToLowerInvariant()}}}";
        }
    }
}
