using System;
using System.Collections.Generic;
using System.IO;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;

namespace OKO.PowerPoint
{
    /// <summary>
    /// Normalized PowerPoint formatting target representing either a text shape or an individual table cell's shape,
    /// along with optional restricted TextRange2 for active text selection.
    /// </summary>
    internal sealed class PptTargetUnit
    {
        public dynamic Shape { get; set; }
        public dynamic Cell { get; set; } // non-null if this unit is a table cell
        public dynamic SelectedTextRange2 { get; set; } // non-null when user selected specific text inside shape/cell
        public bool IsTableCell => Cell != null;
    }

    internal sealed class PowerPointController
    {
        private readonly dynamic _app;
        private readonly SettingsStore _settingsStore;
        private OkoSettings _settings;
        private ProfileConfig _profile;
        private readonly TablePresetStore _tablePresets;
        private readonly AlignmentCycleEngine _alignmentCycle = new AlignmentCycleEngine(OfficeHostKind.PowerPoint);
        private readonly PowerPointTableAndBulletCommands _commands;
        private readonly CellColorPainterState _cellPainter = new CellColorPainterState();

        private IRibbonUI _ribbon;
        private ComEventSubscription _pptSelectionEventSub;
        private string _cachedTimeZoneId;
        private TimeZoneInfo _cachedTimeZone;
        private string _cachedTimeZoneLabelKey;
        private string _cachedTimeZoneLabel;
        private bool _isPaintingCellColors;
        private bool _colorText = true;
        private bool _colorFill = false;

        public PowerPointController(object application)
        {
            _app = application;
            _settingsStore = new SettingsStore();
            _settings = _settingsStore.Load();
            _profile = _settingsStore.LoadActiveProfile(_settings);
            _tablePresets = new TablePresetStore(Path.GetDirectoryName(_settingsStore.SettingsFilePath));
            _commands = new PowerPointTableAndBulletCommands(this);
        }

        public dynamic App => _app;
        public ProfileConfig Profile => _profile;
        public TablePresetStore TablePresets => _tablePresets;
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
        public string GetTimeButtonLabel() => $"Time ({ActiveTimeZoneLabel})";
        public bool ColorTextMode => _colorText;
        public bool ColorFillMode => _colorFill;
        public bool HasBrandProfile => _profile.HasBrandProfile;

        public string GetProfileGroupLabel()
        {
            string raw = string.IsNullOrWhiteSpace(_profile.Label) ? "Profile Colours" : _profile.Label;
            return raw.Replace("&", "&&");
        }

        public string GetSwatchLabel(string tag)
        {
            string raw = Enum.TryParse(tag, true, out SwatchKind kind) ? _profile.GetSwatchLabel(kind) : tag;
            return (raw ?? string.Empty).Replace("&", "&&");
        }

        public void OnRibbonLoad(IRibbonUI ribbon) => _ribbon = ribbon;
        public void InvalidateRibbon() { try { _ribbon?.Invalidate(); } catch { } }
        public void CleanupHostHooks()
        {
            DisarmCellColorPainter();
            // Do not call Marshal.ReleaseComObject on shared Office IRibbonUI RCWs in the default AppDomain.
            _ribbon = null;
        }

        // ---- Cell Colour Painter (one-shot Fill / Fill + Text) ----

        public bool GetCellColorPaintPressed(string tag)
        {
            return _cellPainter.IsPressed(ParseCellPaintMode(tag));
        }

        public string GetCellColorPaintSupertip(string tag)
        {
            return _cellPainter.GetSupertip(ParseCellPaintMode(tag), tableOnlyHost: true);
        }

        public void ToggleCellColorPainter(string tag, bool pressed)
        {
            CellColorPaintMode mode = ParseCellPaintMode(tag);
            if (!pressed)
            {
                if (_cellPainter.IsArmed && !_cellPainter.IsAutoPasteHooked && _cellPainter.ActiveMode == mode)
                {
                    if (TryGetActiveSelection(out dynamic fallbackSel))
                    {
                        bool inTable = PowerPointTableFormatBridge.TryResolveActiveTableCells((object)fallbackSel, out _, out string key);
                        CellColorSelectionDecision dec = _cellPainter.EvaluateSelectionChange(inTable, key, out SniffedCellColors colorsToApply);
                        if (dec == CellColorSelectionDecision.ApplyAndDisarm && colorsToApply != null)
                        {
                            DisposePptSelectionEventSub();
                            ApplyPptCellColorsSafely(fallbackSel, colorsToApply);
                            InvalidateCellPaintControls();
                            return;
                        }
                    }
                }
                DisarmCellColorPainter();
                return;
            }

            DisposePptSelectionEventSub();
            _cellPainter.Disarm();

            if (!TryGetActiveSelection(out dynamic sel))
            {
                InvalidateCellPaintControls();
                UiPrompts.ShowWarning("OKO - Cell Colour Painter", "Open a presentation and click inside a table cell first.");
                return;
            }

            if (!PowerPointTableFormatBridge.TrySniffActiveCellColors((object)sel, mode, out SniffedCellColors sniffed, out string error))
            {
                InvalidateCellPaintControls();
                UiPrompts.ShowWarning("OKO - Cell Colour Painter", error ?? "Click inside a specific table cell first.");
                return;
            }

            _pptSelectionEventSub = ComEventSubscription.TryAdvise(
                _app,
                PowerPointAppEventsSink.EApplicationGuid,
                new PowerPointAppEventsSink(OnPowerPointWindowSelectionChange));
            _cellPainter.Arm(sniffed, autoPasteHooked: _pptSelectionEventSub != null);
            InvalidateCellPaintControls();
        }

        internal void OnPowerPointWindowSelectionChange(object selObj)
        {
            if (_isPaintingCellColors || !_cellPainter.IsArmed) return;

            dynamic sel = selObj;
            if (sel == null)
            {
                TryGetActiveSelection(out sel);
            }

            bool inTable = PowerPointTableFormatBridge.TryResolveActiveTableCells((object)sel, out _, out string targetKey);
            CellColorSelectionDecision decision = _cellPainter.EvaluateSelectionChange(inTable, targetKey, out SniffedCellColors colorsToApply);
            if (decision == CellColorSelectionDecision.Inactive || decision == CellColorSelectionDecision.IgnoreSameCell)
            {
                return;
            }

            // Unadvise immediately before mutating so COM re-entrancy or errors cannot leave a stuck hook.
            DisposePptSelectionEventSub();

            if (decision == CellColorSelectionDecision.ApplyAndDisarm && colorsToApply != null)
            {
                ApplyPptCellColorsSafely(sel, colorsToApply);
            }

            InvalidateCellPaintControls();
        }

        private bool TryGetActiveSelection(out dynamic sel)
        {
            sel = null;
            try
            {
                if (_app == null || Convert.ToInt32(_app.Presentations.Count) == 0 || _app.ActiveWindow == null) return false;
                sel = _app.ActiveWindow.Selection;
                return sel != null;
            }
            catch
            {
                return false;
            }
        }

        private void ApplyPptCellColorsSafely(dynamic sel, SniffedCellColors colors)
        {
            _isPaintingCellColors = true;
            try
            {
                StartUndo();
                PowerPointTableFormatBridge.ApplyCellColorsToSelection((object)sel, colors);
            }
            finally
            {
                _isPaintingCellColors = false;
            }
        }

        private void DisarmCellColorPainter()
        {
            DisposePptSelectionEventSub();
            _cellPainter.Disarm();
            InvalidateCellPaintControls();
        }

        private void DisposePptSelectionEventSub()
        {
            ComEventSubscription sub = _pptSelectionEventSub;
            _pptSelectionEventSub = null;
            if (sub != null)
            {
                try { sub.Dispose(); } catch { }
            }
        }

        private void InvalidateCellPaintControls()
        {
            try { _ribbon?.InvalidateControl("tglPptPaintCellFill"); } catch { }
            try { _ribbon?.InvalidateControl("tglPptPaintCellFillText"); } catch { }
        }

        private static CellColorPaintMode ParseCellPaintMode(string tag)
        {
            return string.Equals(tag, "FillAndText", StringComparison.OrdinalIgnoreCase)
                ? CellColorPaintMode.FillAndText
                : CellColorPaintMode.FillOnly;
        }

        public void SetColorTextMode(bool pressed) { _colorText = pressed; InvalidateRibbon(); }
        public void SetColorFillMode(bool pressed) { _colorFill = pressed; InvalidateRibbon(); }

        public void StartUndo()
        {
            try { _app.StartNewUndoEntry(); } catch { }
        }

        /// <summary>
        /// Resolves exact formatting targets from ActiveWindow.Selection:
        /// - Text selection inside a table cell -> ONLY that cell (preserving all other cells!).
        /// - Selected cells in a table -> ONLY selected cells.
        /// - Whole table selected as object -> EVERY cell 1..Rows, 1..Columns including the final cell!
        /// - Selected text shapes -> those shapes (leaving neighbouring shapes/tables untouched).
        /// - Slide-thumbnail selection -> asks explicit user confirmation before targeting shapes/tables across selected slides.
        /// </summary>
        public bool TryResolveTargets(bool allowSlideBulk, out List<PptTargetUnit> units, out string targetKey, out string error)
        {
            units = new List<PptTargetUnit>();
            targetKey = string.Empty;
            error = null;

            dynamic sel;
            try
            {
                if (_app == null || Convert.ToInt32(_app.Presentations.Count) == 0 || _app.ActiveWindow == null)
                {
                    error = "No active PowerPoint presentation.";
                    return false;
                }
                sel = _app.ActiveWindow.Selection;
                if (sel == null)
                {
                    error = "No active selection.";
                    return false;
                }
            }
            catch
            {
                error = "No active PowerPoint selection.";
                return false;
            }

            int selType = Convert.ToInt32(sel.Type);
            // ppSelectionNone = 0, ppSelectionSlides = 1, ppSelectionShapes = 2, ppSelectionText = 3

            if (selType == 0)
            {
                error = "Select text, a shape, a table cell, or a table first.";
                return false;
            }

            if (selType == 1) // ppSelectionSlides (slide thumbnails)
            {
                if (!allowSlideBulk)
                {
                    error = "Select a specific shape, table, or cell on a slide for this command.";
                    return false;
                }
                int slideCount = 0;
                dynamic slideRange = null;
                try { slideRange = sel.SlideRange; slideCount = Convert.ToInt32(slideRange.Count); } catch { }
                if (slideRange == null || slideCount <= 0)
                {
                    error = "Select a slide, shape, or table on a slide first.";
                    return false;
                }
                if (!UiPrompts.ShowConfirm("OKO - Confirm Multi-Slide Action",
                    $"Apply this formatting across all supported text boxes and tables on {slideCount} selected slide(s)?"))
                {
                    error = null; // Cancelled silently
                    return false;
                }
                foreach (dynamic slide in slideRange)
                {
                    foreach (dynamic shp in slide.Shapes)
                    {
                        CollectUnitsFromShape((object)shp, false, null, units);
                    }
                }
                targetKey = $"slides:{slideCount}";
                if (units.Count == 0)
                {
                    error = "No supported text boxes or tables were found on the selected slide(s).";
                    return false;
                }
                return true;
            }

            if (selType == 3) // ppSelectionText
            {
                dynamic textRange2 = null;
                try { textRange2 = sel.TextRange2; } catch { }
                dynamic sr = null;
                try
                {
                    bool hasChild = false;
                    try { hasChild = Convert.ToBoolean(sel.HasChildShapeRange); } catch { }
                    sr = hasChild ? sel.ChildShapeRange : sel.ShapeRange;
                }
                catch { }
                if (sr != null && Convert.ToInt32(sr.Count) > 0)
                {
                    dynamic shp = sr[1];
                    if (IsTableShape(shp))
                    {
                        // Text cursor inside a table cell -> strictly that cell!
                        CollectUnitsFromShape((object)shp, true, (object)textRange2, units);
                        // Fallback if PowerPoint did not mark cell.Selected while editing text: match parent cell via TextRange2
                        if (units.Count == 0)
                        {
                            CollectActiveCellByTextMatch((object)shp, (object)textRange2, units);
                        }
                    }
                    else if (HasTextFrame(shp))
                    {
                        units.Add(new PptTargetUnit { Shape = shp, SelectedTextRange2 = textRange2 });
                    }
                    targetKey = BuildShapeKey(shp, units.Count);
                    if (units.Count == 0)
                    {
                        error = "Selected text is not inside a supported slide text box or table cell.";
                        return false;
                    }
                    return true;
                }
                error = "Selected text is in Notes or Outline view; select a slide shape or table cell instead.";
                return false;
            }

            if (selType == 2) // ppSelectionShapes
            {
                dynamic sr = null;
                try
                {
                    bool hasChild = false;
                    try { hasChild = Convert.ToBoolean(sel.HasChildShapeRange); } catch { }
                    sr = hasChild ? sel.ChildShapeRange : sel.ShapeRange;
                }
                catch { }
                if (sr == null)
                {
                    error = "Selected object does not expose a supported shape range.";
                    return false;
                }
                int count = Convert.ToInt32(sr.Count);
                for (int i = 1; i <= count; i++)
                {
                    dynamic shp = sr[i];
                    if (IsTableShape(shp))
                    {
                        // Single-pass scan: collect selected cells and all cells at once so whole-table selection never scans twice!
                        CollectTableUnitsSinglePass((object)shp, units);
                    }
                    else if (IsGroupShape(shp))
                    {
                        CollectUnitsFromShape((object)shp, false, null, units);
                    }
                    else if (HasTextFrame(shp))
                    {
                        units.Add(new PptTargetUnit { Shape = shp });
                    }
                }
                if (count > 0) targetKey = BuildShapeKey(sr[1], units.Count);
                if (units.Count == 0)
                {
                    error = "Selected object does not contain supported text or table cells.";
                    return false;
                }
                return true;
            }

            error = "Unsupported selection type.";
            return false;
        }

        public bool TryResolveSelectedTables(out List<dynamic> tableShapes, out string error)
        {
            tableShapes = new List<dynamic>();
            error = null;
            dynamic sel;
            try
            {
                if (_app == null || Convert.ToInt32(_app.Presentations.Count) == 0 || _app.ActiveWindow == null)
                {
                    error = "No active PowerPoint presentation.";
                    return false;
                }
                sel = _app.ActiveWindow.Selection;
                if (sel == null)
                {
                    error = "Select a PowerPoint table first.";
                    return false;
                }
            }
            catch
            {
                error = "No active PowerPoint selection.";
                return false;
            }

            int selType = Convert.ToInt32(sel.Type);
            if (selType == 2 || selType == 3)
            {
                try
                {
                    dynamic sr = sel.ShapeRange;
                    int count = Convert.ToInt32(sr.Count);
                    for (int i = 1; i <= count; i++)
                    {
                        dynamic shp = sr[i];
                        if (IsTableShape(shp))
                        {
                            tableShapes.Add(shp);
                        }
                    }
                }
                catch { }
            }

            if (tableShapes.Count == 0)
            {
                error = "Select a PowerPoint table first (Copy/Paste Table Format and Table Presets apply to tables only).";
                return false;
            }
            return true;
        }

        private static bool IsTableShape(dynamic shp)
        {
            try { return Convert.ToInt32(shp.HasTable) == -1; } catch { return false; }
        }

        private static bool IsGroupShape(dynamic shp)
        {
            try { return Convert.ToInt32(shp.Type) == 6; } catch { return false; } // msoGroup = 6
        }

        private static bool HasTextFrame(dynamic shp)
        {
            try { return Convert.ToInt32(shp.HasTextFrame) == -1; } catch { return false; }
        }

        private static void CollectUnitsFromShape(object shpObj, bool selectedCellsOnly, object activeTextRange2, List<PptTargetUnit> units)
        {
            dynamic shp = shpObj;
            if (IsGroupShape(shp))
            {
                try
                {
                    foreach (dynamic child in shp.GroupItems)
                    {
                        CollectUnitsFromShape((object)child, selectedCellsOnly, activeTextRange2, units);
                    }
                }
                catch { }
                return;
            }

            if (IsTableShape(shp))
            {
                dynamic tbl = shp.Table;
                int rows = Convert.ToInt32(tbl.Rows.Count);
                int cols = Convert.ToInt32(tbl.Columns.Count);
                var seenCells = new ComHelper.ComIdentitySet();
                for (int r = 1; r <= rows; r++)
                {
                    for (int c = 1; c <= cols; c++)
                    {
                        try
                        {
                            dynamic cell = tbl.Cell(r, c);
                            if (!seenCells.Add((object)cell)) continue;

                            bool isSel = false;
                            if (selectedCellsOnly)
                            {
                                try { isSel = Convert.ToBoolean(cell.Selected); } catch { }
                                if (!isSel) continue;
                            }
                            units.Add(new PptTargetUnit
                            {
                                Shape = cell.Shape,
                                Cell = cell,
                                SelectedTextRange2 = selectedCellsOnly ? activeTextRange2 : null
                            });
                        }
                        catch
                        {
                            // Merged or inaccessible cells are safely skipped
                        }
                    }
                }
            }
            else if (HasTextFrame(shp))
            {
                units.Add(new PptTargetUnit { Shape = shp, SelectedTextRange2 = activeTextRange2 });
            }
        }

        private static void CollectTableUnitsSinglePass(object shpObj, List<PptTargetUnit> units)
        {
            dynamic shp = shpObj;
            dynamic tbl = shp.Table;
            int rows = Convert.ToInt32(tbl.Rows.Count);
            int cols = Convert.ToInt32(tbl.Columns.Count);
            var seenCells = new ComHelper.ComIdentitySet();
            var selected = new List<PptTargetUnit>();
            var all = new List<PptTargetUnit>(rows * cols);
            for (int r = 1; r <= rows; r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    try
                    {
                        dynamic cell = tbl.Cell(r, c);
                        if (!seenCells.Add((object)cell)) continue;

                        var unit = new PptTargetUnit { Shape = cell.Shape, Cell = cell };
                        all.Add(unit);
                        bool isSel = false;
                        try { isSel = Convert.ToBoolean(cell.Selected); } catch { }
                        if (isSel) selected.Add(unit);
                    }
                    catch { }
                }
            }
            units.AddRange(selected.Count > 0 ? selected : all);
        }

        private static void CollectActiveCellByTextMatch(object tblShapeObj, object textRange2Obj, List<PptTargetUnit> units)
        {
            dynamic tblShape = tblShapeObj;
            dynamic textRange2 = textRange2Obj;
            try
            {
                dynamic parentShape = textRange2.Parent.Parent; // TextRange2 -> TextFrame2 -> Shape
                int parentId = Convert.ToInt32(parentShape.Id);
                dynamic tbl = tblShape.Table;
                int rows = Convert.ToInt32(tbl.Rows.Count);
                int cols = Convert.ToInt32(tbl.Columns.Count);
                for (int r = 1; r <= rows; r++)
                {
                    for (int c = 1; c <= cols; c++)
                    {
                        dynamic cell = tbl.Cell(r, c);
                        if (Convert.ToInt32(cell.Shape.Id) == parentId)
                        {
                            units.Add(new PptTargetUnit { Shape = cell.Shape, Cell = cell, SelectedTextRange2 = textRange2 });
                            return;
                        }
                    }
                }
            }
            catch { }
        }

        private static string BuildShapeKey(dynamic shp, int unitCount)
        {
            try { return $"{shp.Parent.SlideID}:{shp.Id}:{unitCount}"; } catch { return "ppt:" + unitCount; }
        }

        // ---- Dispatchers ----

        public void ExecuteMarginAction(string tag) => _commands.ExecuteMarginAction(tag);
        public void ExecuteBulletAction(string tag) => _commands.ExecuteBulletAction(tag);

        public void ExecuteAlignOrSpacingAction(string tag)
        {
            if (tag == "FirstLRestR" || tag == "FirstLRestRLastL")
            {
                if (!TryResolveSelectedTables(out List<dynamic> tables, out string tblErr))
                {
                    UiPrompts.ShowWarning("OKO - Table Alignment", tblErr ?? "Select a PowerPoint table first.");
                    return;
                }
                StartUndo();
                bool lastLeft = tag == "FirstLRestRLastL";
                foreach (dynamic tblShape in tables)
                {
                    PowerPointTableFormatBridge.ApplyColumnAlignmentPattern(tblShape, lastLeft);
                }
                return;
            }

            if (!TryResolveTargets(allowSlideBulk: true, out var units, out string key, out string err))
            {
                if (!string.IsNullOrEmpty(err)) UiPrompts.ShowWarning("OKO - PowerPoint", err);
                return;
            }

            StartUndo();

            if (tag == "Spacing0")
            {
                foreach (var u in units)
                {
                    dynamic tr = u.SelectedTextRange2 ?? u.Shape.TextFrame2.TextRange;
                    int pCount = Convert.ToInt32(tr.Paragraphs.Count);
                    for (int i = 1; i <= pCount; i++)
                    {
                        dynamic pf = tr.Paragraphs[i].ParagraphFormat;
                        pf.SpaceBefore = 0f;
                        pf.SpaceAfter = 0f;
                        pf.LineRuleWithin = -1; // msoTrue
                        pf.SpaceWithin = 1.0f;
                    }
                }
                return;
            }

            // Capture whole-table shape if a single table object is selected so selection can be restored afterward
            dynamic wholeTableShapeToRestore = null;
            try
            {
                dynamic sel = _app.ActiveWindow.Selection;
                if (Convert.ToInt32(sel.Type) == 2 && Convert.ToInt32(sel.ShapeRange.Count) == 1 && IsTableShape(sel.ShapeRange[1]))
                {
                    bool anyCellSelected = false;
                    dynamic tbl = sel.ShapeRange[1].Table;
                    int rows = Convert.ToInt32(tbl.Rows.Count);
                    int cols = Convert.ToInt32(tbl.Columns.Count);
                    for (int r = 1; r <= rows && !anyCellSelected; r++)
                    {
                        for (int c = 1; c <= cols; c++)
                        {
                            try { if (Convert.ToBoolean(tbl.Cell(r, c).Selected)) { anyCellSelected = true; break; } } catch { }
                        }
                    }
                    if (!anyCellSelected) wholeTableShapeToRestore = sel.ShapeRange[1];
                }
            }
            catch { }

            AlignmentButtonKind btn = tag == "TopLeft"
                ? AlignmentButtonKind.TopLeft
                : tag == "Centre"
                    ? AlignmentButtonKind.Centre
                    : AlignmentButtonKind.TopRight;

            int desiredMsoAlign = btn == AlignmentButtonKind.TopLeft ? 1 : btn == AlignmentButtonKind.Centre ? 2 : 3;
            VerticalAlign? currentUniformV = InspectUniformVerticalAnchor(units);
            bool alreadyH = AllMatchHorizontalAlignment(units, desiredMsoAlign);

            AlignmentDecision dec = _alignmentCycle.Next(
                btn,
                key,
                currentUniformVertical: currentUniformV,
                inspectLiveState: true,
                currentMatchesHorizontal: alreadyH);

            int msoAlign = dec.Horizontal == HorizontalAlign.Left ? 1 // msoAlignLeft
                         : dec.Horizontal == HorizontalAlign.Center ? 2 // msoAlignCenter
                         : 3; // msoAlignRight
            int msoAnchor = dec.Vertical == VerticalAlign.Top ? 1 // msoAnchorTop
                          : dec.Vertical == VerticalAlign.Middle ? 3 // msoAnchorMiddle
                          : 4; // msoAnchorBottom

            foreach (var u in units)
            {
                try
                {
                    dynamic tf2 = u.Shape.TextFrame2;
                    tf2.VerticalAnchor = msoAnchor;
                    dynamic tr = u.SelectedTextRange2 ?? tf2.TextRange;
                    tr.ParagraphFormat.Alignment = msoAlign;
                }
                catch { }
            }

            if (wholeTableShapeToRestore != null)
            {
                try { wholeTableShapeToRestore.Select(); } catch { }
            }
        }

        private static VerticalAlign? InspectUniformVerticalAnchor(List<PptTargetUnit> units)
        {
            VerticalAlign? uniform = null;
            foreach (var u in units)
            {
                try
                {
                    int v = Convert.ToInt32(u.Shape.TextFrame2.VerticalAnchor);
                    if (v != 1 && v != 3 && v != 4) return null; // msoVerticalAnchorMixed (-2) / baseline -> Mixed
                    VerticalAlign mapped = v == 1 ? VerticalAlign.Top : v == 3 ? VerticalAlign.Middle : VerticalAlign.Bottom;
                    if (!uniform.HasValue) uniform = mapped;
                    else if (uniform.Value != mapped) return null; // Mixed
                }
                catch { }
            }
            return uniform;
        }

        private static bool AllMatchHorizontalAlignment(List<PptTargetUnit> units, int expectedMsoAlign)
        {
            if (units.Count == 0) return false;
            foreach (var u in units)
            {
                try
                {
                    dynamic tr = u.SelectedTextRange2 ?? u.Shape.TextFrame2.TextRange;
                    if (Convert.ToInt32(tr.ParagraphFormat.Alignment) != expectedMsoAlign) return false;
                }
                catch { return false; }
            }
            return true;
        }

        public void ApplySwatch(string swatchTag)
        {
            if (!Enum.TryParse(swatchTag, true, out SwatchKind kind)) return;
            ColorApplicationResult res = _profile.Palette.ResolveApplication(kind, _colorText, _colorFill);
            if (!res.Applied)
            {
                UiPrompts.ShowInfo("OKO - Profile Colours", res.Message);
                return;
            }

            if (!TryResolveTargets(allowSlideBulk: true, out var units, out _, out string err))
            {
                if (!string.IsNullOrEmpty(err)) UiPrompts.ShowWarning("OKO - Profile Colours", err);
                return;
            }

            StartUndo();
            foreach (var u in units)
            {
                if (res.FillOleColor.HasValue)
                {
                    u.Shape.Fill.Visible = -1;
                    u.Shape.Fill.Solid();
                    u.Shape.Fill.ForeColor.RGB = res.FillOleColor.Value;
                }
                if (res.TextOleColor.HasValue)
                {
                    dynamic tr = u.SelectedTextRange2 ?? u.Shape.TextFrame2.TextRange;
                    tr.Font.Fill.Visible = -1;
                    tr.Font.Fill.Solid();
                    tr.Font.Fill.ForeColor.RGB = res.TextOleColor.Value;
                }
            }
        }

        public void ExecuteToolAction(string tag)
        {
            switch (tag)
            {
                case "Date":
                    CopyTextWithFeedback(TimeService.FormatLocalDate(TimeService.NowUtc, ActiveTimeZone));
                    break;
                case "Time":
                    CopyTextWithFeedback(TimeService.FormatLocalTimestamp(TimeService.NowUtc, ActiveTimeZone));
                    break;
                case "CleanTable":
                    _commands.CleanTable();
                    break;
                case "CopyTable":
                case "CopyTableFormat":
                    _commands.CopyTableFormat();
                    break;
                case "PasteTable":
                case "PasteTableFormat":
                    _commands.PasteTableFormat();
                    break;
                case "SetDefaultTable":
                    _commands.SetDefaultTable();
                    break;
                case "Pane":
                    if (!ComHelper.TryExecuteMso(_app.CommandBars, "ObjectFormatDialog"))
                    {
                        ComHelper.TryExecuteMso(_app.CommandBars, "FormatShape");
                    }
                    break;
                case "Inspect":
                    _commands.InspectSelection();
                    break;
                case "OkoSettings":
                    ShowOkoSettings();
                    break;
                case "BuildInfo":
                    UiPrompts.ShowBuildInfo("OKO - Build Info",
                        BuildMetadata.FormatBuildInfoText("Microsoft PowerPoint (Desktop Windows)", "Microsoft 365, Office 2024, Office 2021, Office 2019"),
                        "Microsoft PowerPoint");
                    break;
            }
        }

        private static void CopyTextWithFeedback(string text)
        {
            if (!ClipboardHelper.TrySetUnicodeText(text, out string err))
            {
                UiPrompts.ShowError("OKO - Clipboard", err);
            }
        }

        public void ExecuteTablePresetAction(string tag) => _commands.ExecuteTablePresetAction(tag);
        public string GetApplyDefaultTableSupertip() =>
            $"Apply PowerPoint's active default table format ({_tablePresets.GetDefaultPresetName(TableHostKind.PowerPoint)}) in one click. Use Set Default to sniff a selected table or pick another preset.";
        public string GetTablePresetsMenuXml(string idPrefix) =>
            WordTableFormatBridge.BuildTablePresetsMenuXml(_tablePresets, TableHostKind.PowerPoint, "OnTablePresetAction", idPrefix);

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

        public string InvokeCommandForAutomation(string commandId, string arg)
        {
            try
            {
                switch (commandId)
                {
                    case "Margin": ExecuteMarginAction(arg); return "OK";
                    case "Bullet": ExecuteBulletAction(arg); return "OK";
                    case "Align": ExecuteAlignOrSpacingAction(arg); return "OK";
                    case "SetColorModes":
                        var p = arg.Split(',');
                        _colorText = bool.Parse(p[0]);
                        _colorFill = bool.Parse(p[1]);
                        return "OK";
                    case "Swatch": ApplySwatch(arg); return "OK";
                    case "Tool": ExecuteToolAction(arg); return "OK";
                    case "ReloadSettings": ReloadProfileAndSettings(); return "OK";
                    case "TablePreset": ExecuteTablePresetAction(arg); return "OK";
                    case "GetTableMenu": return GetTablePresetsMenuXml(string.IsNullOrEmpty(arg) ? "autoPpt" : arg);
                    case "PaintCellFill":
                        ToggleCellColorPainter("FillOnly", !_cellPainter.IsPressed(CellColorPaintMode.FillOnly));
                        return _cellPainter.IsArmed ? "ARMED" : "DISARMED";
                    case "PaintCellFillText":
                        ToggleCellColorPainter("FillAndText", !_cellPainter.IsPressed(CellColorPaintMode.FillAndText));
                        return _cellPainter.IsArmed ? "ARMED" : "DISARMED";
                    case "SimulateSelectionChange":
                        if (TryGetActiveSelection(out dynamic sSel)) OnPowerPointWindowSelectionChange((object)sSel);
                        else OnPowerPointWindowSelectionChange(null);
                        return _cellPainter.IsArmed ? "ARMED" : "DISARMED";
                    case "GetCellPainterState":
                        return _cellPainter.IsArmed ? ("ARMED:" + _cellPainter.ActiveMode) : "IDLE";
                    default: return "UNKNOWN:" + commandId;
                }
            }
            catch (Exception ex)
            {
                return "ERROR:" + ex.Message;
            }
        }
    }
}
