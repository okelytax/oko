using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;

namespace OKO.Word
{
    /// <summary>
    /// Coordinates all Word Ribbon commands on the active document selection,
    /// wrapping multi-step operations in native Word UndoRecord blocks.
    /// </summary>
    internal sealed class WordController
    {
        private readonly dynamic _app;
        private readonly SettingsStore _settingsStore;
        private OkoSettings _settings;
        private ProfileConfig _profile;
        private readonly TablePresetStore _tablePresets;
        private readonly AlignmentCycleEngine _alignmentCycle = new AlignmentCycleEngine(OfficeHostKind.Word);
        private readonly WordTableAndBulletCommands _tableAndBullet;
        private readonly CellColorPainterState _cellPainter = new CellColorPainterState();

        private IRibbonUI _ribbon;
        private ComEventSubscription _wordSelectionEventSub;
        private string _cachedTimeZoneId;
        private TimeZoneInfo _cachedTimeZone;
        private string _cachedTimeZoneLabelKey;
        private string _cachedTimeZoneLabel;
        private bool _isPaintingCellColors;
        private bool _colorText = true;
        private bool _colorFill = false;

        public WordController(object application)
        {
            _app = application;
            _settingsStore = new SettingsStore();
            _settings = _settingsStore.Load();
            _profile = _settingsStore.LoadActiveProfile(_settings);
            _tablePresets = new TablePresetStore(Path.GetDirectoryName(_settingsStore.SettingsFilePath));
            _tableAndBullet = new WordTableAndBulletCommands(this);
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
        public bool HasValidBulletPreset => _profile.HasValidBulletPreset;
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
        public bool ColorTextMode => _colorText;
        public bool ColorFillMode => _colorFill;

        public void OnRibbonLoad(IRibbonUI ribbon) => _ribbon = ribbon;
        public void InvalidateRibbon() { try { _ribbon?.Invalidate(); } catch { } }
        public void InitializeHostHooks() { }

        public void CleanupHostHooks()
        {
            DisarmCellColorPainter();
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
                // Graceful two-click fallback when COM WindowSelectionChange could not be advised
                if (_cellPainter.IsArmed && !_cellPainter.IsAutoPasteHooked && _cellPainter.ActiveMode == mode)
                {
                    if (TryGetSelection(out dynamic fallbackSel, out _))
                    {
                        bool inTable = WordTableFormatBridge.TryGetActiveTableCellKey(fallbackSel, out string key);
                        CellColorSelectionDecision dec = _cellPainter.EvaluateSelectionChange(inTable, key, out SniffedCellColors colorsToApply);
                        if (dec == CellColorSelectionDecision.ApplyAndDisarm && colorsToApply != null)
                        {
                            DisposeWordSelectionEventSub();
                            ApplyWordCellColorsSafely(fallbackSel, colorsToApply);
                            InvalidateCellPaintControls();
                            return;
                        }
                    }
                }
                DisarmCellColorPainter();
                return;
            }

            DisposeWordSelectionEventSub();
            _cellPainter.Disarm();

            if (!TryGetSelection(out dynamic sel, out _))
            {
                InvalidateCellPaintControls();
                UiPrompts.ShowWarning("OKO - Cell Colour Painter", "Open a document and place the cursor inside a table cell first.");
                return;
            }

            if (!WordTableFormatBridge.TrySniffActiveCellColors(sel, mode, out SniffedCellColors sniffed, out string error))
            {
                InvalidateCellPaintControls();
                UiPrompts.ShowWarning("OKO - Cell Colour Painter", error ?? "Place the cursor inside a table cell first.");
                return;
            }

            _wordSelectionEventSub = ComEventSubscription.TryAdvise(
                _app,
                WordSelectionEventsSink.ApplicationEvents4Guid,
                new WordSelectionEventsSink(OnWordWindowSelectionChange));
            _cellPainter.Arm(sniffed, autoPasteHooked: _wordSelectionEventSub != null);
            InvalidateCellPaintControls();
        }

        internal void OnWordWindowSelectionChange(object selObj)
        {
            if (_isPaintingCellColors || !_cellPainter.IsArmed) return;

            dynamic sel = selObj;
            if (sel == null)
            {
                TryGetSelection(out sel, out _);
            }

            bool inTable = WordTableFormatBridge.TryGetActiveTableCellKey(sel, out string targetKey);
            CellColorSelectionDecision decision = _cellPainter.EvaluateSelectionChange(inTable, targetKey, out SniffedCellColors colorsToApply);
            if (decision == CellColorSelectionDecision.Inactive || decision == CellColorSelectionDecision.IgnoreSameCell)
            {
                return;
            }

            // Unadvise immediately before mutating so COM re-entrancy or errors cannot leave a stuck hook.
            DisposeWordSelectionEventSub();

            if (decision == CellColorSelectionDecision.ApplyAndDisarm && colorsToApply != null)
            {
                ApplyWordCellColorsSafely(sel, colorsToApply);
            }

            InvalidateCellPaintControls();
        }

        private void ApplyWordCellColorsSafely(dynamic sel, SniffedCellColors colors)
        {
            _isPaintingCellColors = true;
            try
            {
                RunWithUndo("OKO Paint Cell Colour", () =>
                {
                    WordTableFormatBridge.ApplyCellColorsToSelection(sel, colors);
                });
            }
            finally
            {
                _isPaintingCellColors = false;
            }
        }

        private void DisarmCellColorPainter()
        {
            DisposeWordSelectionEventSub();
            _cellPainter.Disarm();
            InvalidateCellPaintControls();
        }

        private void DisposeWordSelectionEventSub()
        {
            ComEventSubscription sub = _wordSelectionEventSub;
            _wordSelectionEventSub = null;
            if (sub != null)
            {
                try { sub.Dispose(); } catch { }
            }
        }

        private void InvalidateCellPaintControls()
        {
            try { _ribbon?.InvalidateControl("tglWordPaintCellFill"); } catch { }
            try { _ribbon?.InvalidateControl("tglWordPaintCellFillText"); } catch { }
        }

        private static CellColorPaintMode ParseCellPaintMode(string tag)
        {
            return string.Equals(tag, "FillAndText", StringComparison.OrdinalIgnoreCase)
                ? CellColorPaintMode.FillAndText
                : CellColorPaintMode.FillOnly;
        }

        public void SetColorTextMode(bool pressed) { _colorText = pressed; InvalidateRibbon(); }
        public void SetColorFillMode(bool pressed) { _colorFill = pressed; InvalidateRibbon(); }

        public bool TryGetSelection(out dynamic selection, out dynamic document)
        {
            selection = null;
            document = null;
            try
            {
                if (_app == null || Convert.ToInt32(_app.Documents.Count) == 0) return false;
                dynamic win = _app.ActiveWindow;
                if (win == null) return false;
                selection = win.Selection;
                document = win.Document;
                return selection != null && document != null;
            }
            catch
            {
                return false;
            }
        }

        public void RunWithUndo(string recordName, Action action)
        {
            dynamic undo = null;
            bool started = false;
            bool origUpdating = true;
            bool hasUpdating = false;
            try
            {
                origUpdating = Convert.ToBoolean(_app.ScreenUpdating);
                _app.ScreenUpdating = false;
                hasUpdating = true;
            }
            catch { }

            try
            {
                undo = _app.UndoRecord;
                if (undo != null)
                {
                    undo.StartCustomRecord(recordName);
                    started = true;
                }
            }
            catch { }

            try
            {
                action();
            }
            finally
            {
                if (started && undo != null)
                {
                    try { undo.EndCustomRecord(); } catch { }
                }
                if (hasUpdating)
                {
                    try { _app.ScreenUpdating = origUpdating; } catch { }
                }
            }
        }

        // ---- Paragraph ----

        public void ExecuteParagraphAction(string tag)
        {
            if (!TryGetSelection(out dynamic sel, out _))
            {
                UiPrompts.ShowWarning("OKO - Word", "Open a document and place the selection first.");
                return;
            }

            RunWithUndo("OKO " + tag, () =>
            {
                if (TryGetSelectedTextShapes((object)sel, out List<dynamic> shapes))
                {
                    foreach (dynamic shp in shapes)
                    {
                        ApplyParagraphSpacingOrIndent(shp.TextFrame.TextRange.Paragraphs, clearIndents: tag == "Indent0");
                    }
                    return;
                }

                ApplyParagraphSpacingOrIndent(sel.Paragraphs, clearIndents: tag == "Indent0");
            });
        }

        private static void ApplyParagraphSpacingOrIndent(dynamic paragraphs, bool clearIndents)
        {
            foreach (dynamic para in paragraphs)
            {
                dynamic pf = para.Format;
                pf.SpaceBefore = 0f;
                pf.SpaceAfter = 0f;
                pf.SpaceBeforeAuto = 0;
                pf.SpaceAfterAuto = 0;
                pf.LineSpacingRule = 0; // wdLineSpaceSingle
                if (clearIndents)
                {
                    pf.LeftIndent = 0f;
                    pf.RightIndent = 0f;
                    pf.FirstLineIndent = 0f;
                }
            }
        }

        // ---- Margins / Bullets / Tables ----

        public void ExecuteMarginAction(string tag) => _tableAndBullet.ExecuteMarginAction(tag);
        public void ExecuteBulletAction(string tag) => _tableAndBullet.ExecuteBulletAction(tag);

        // ---- Alignment ----

        public void ExecuteAlignmentAction(string tag)
        {
            if (!TryGetSelection(out dynamic sel, out _))
            {
                UiPrompts.ShowWarning("OKO - Word", "Open a document and place the selection first.");
                return;
            }

            if (tag == "FirstLRestR" || tag == "FirstLRestRLastL")
            {
                if (!_tableAndBullet.TryResolveSingleContainingTable(sel, out dynamic tbl))
                {
                    UiPrompts.ShowWarning("OKO - Table Alignment", "Place the cursor inside a Word table first.");
                    return;
                }
                RunWithUndo("OKO Table Column Alignment", () =>
                {
                    WordTableFormatBridge.ApplyColumnAlignmentPattern(tbl, lastColumnLeft: tag == "FirstLRestRLastL");
                });
                return;
            }

            string targetKey = BuildSelectionTargetKey(sel);
            AlignmentButtonKind btn = tag == "TopLeft"
                ? AlignmentButtonKind.TopLeft
                : tag == "Centre"
                    ? AlignmentButtonKind.Centre
                    : AlignmentButtonKind.TopRight;

            bool hasShapes = TryGetSelectedTextShapes((object)sel, out List<dynamic> shapes);
            List<dynamic> cells = null;
            bool hasCells = !hasShapes && _tableAndBullet.TryResolveTargetCells((object)sel, out cells);

            VerticalAlign? currentUniformV = null;
            bool matchesH = false;
            if (hasShapes)
            {
                currentUniformV = InspectUniformShapeVerticalAnchor(shapes);
                matchesH = shapes.All(shape => MatchesParagraphAlignment(shape.TextFrame.TextRange.ParagraphFormat.Alignment, btn));
            }
            else if (hasCells)
            {
                currentUniformV = InspectUniformCellVerticalAlign(cells);
                matchesH = cells.All(cell => MatchesParagraphAlignment(cell.Range.ParagraphFormat.Alignment, btn));
            }

            AlignmentDecision dec = _alignmentCycle.Next(
                btn,
                targetKey,
                currentUniformVertical: currentUniformV,
                inspectLiveState: hasShapes || hasCells,
                currentMatchesHorizontal: matchesH);

            int wdAlignH = dec.Horizontal == HorizontalAlign.Left ? 0 // wdAlignParagraphLeft
                         : dec.Horizontal == HorizontalAlign.Center ? 1 // wdAlignParagraphCenter
                         : 2; // wdAlignParagraphRight
            int wdCellV = dec.Vertical == VerticalAlign.Top ? 0 // wdCellAlignVerticalTop
                        : dec.Vertical == VerticalAlign.Middle ? 1 // wdCellAlignVerticalCenter
                        : 3; // wdCellAlignVerticalBottom
            int msoAnchor = dec.Vertical == VerticalAlign.Top ? 1 // msoAnchorTop
                          : dec.Vertical == VerticalAlign.Middle ? 3 // msoAnchorMiddle
                          : 4; // msoAnchorBottom

            int savedStart = -1, savedEnd = -1;
            try { savedStart = Convert.ToInt32(sel.Start); savedEnd = Convert.ToInt32(sel.End); } catch { }

            RunWithUndo("OKO Alignment", () =>
            {
                if (hasShapes)
                {
                    foreach (dynamic shp in shapes)
                    {
                        try { shp.TextFrame.TextRange.ParagraphFormat.Alignment = wdAlignH; } catch { }
                        try { shp.TextFrame.VerticalAnchor = msoAnchor; } catch { }
                    }
                    return;
                }

                if (hasCells)
                {
                    foreach (dynamic cell in cells)
                    {
                        try
                        {
                            cell.Range.ParagraphFormat.Alignment = wdAlignH;
                            cell.VerticalAlignment = wdCellV;
                        }
                        catch { }
                    }
                    return;
                }

                // Ordinary paragraphs: horizontal alignment only
                sel.ParagraphFormat.Alignment = wdAlignH;
            });

            if (!hasShapes && savedStart >= 0 && savedEnd >= savedStart)
            {
                try { sel.SetRange(savedStart, savedEnd); } catch { }
            }
        }

        private static bool MatchesParagraphAlignment(object actual, AlignmentButtonKind button)
        {
            int expected = button == AlignmentButtonKind.TopLeft ? 0 : button == AlignmentButtonKind.Centre ? 1 : 2;
            return Convert.ToInt32(actual) == expected;
        }

        private static VerticalAlign? InspectUniformCellVerticalAlign(List<dynamic> cells)
        {
            VerticalAlign? uniform = null;
            foreach (dynamic cell in cells)
            {
                try
                {
                    int v = Convert.ToInt32(cell.VerticalAlignment);
                    if (v != 0 && v != 1 && v != 3) return null; // wdUndefined (9999999) or unknown -> Mixed
                    VerticalAlign mapped = v == 0 ? VerticalAlign.Top : v == 1 ? VerticalAlign.Middle : VerticalAlign.Bottom;
                    if (!uniform.HasValue) uniform = mapped;
                    else if (uniform.Value != mapped) return null; // Mixed
                }
                catch { }
            }
            return uniform;
        }

        private static VerticalAlign? InspectUniformShapeVerticalAnchor(List<dynamic> shapes)
        {
            VerticalAlign? uniform = null;
            foreach (dynamic shp in shapes)
            {
                try
                {
                    int v = Convert.ToInt32(shp.TextFrame.VerticalAnchor);
                    if (v != 1 && v != 3 && v != 4) return null; // msoVerticalAnchorMixed (-2) / baseline -> Mixed
                    VerticalAlign mapped = v == 1 ? VerticalAlign.Top : v == 3 ? VerticalAlign.Middle : VerticalAlign.Bottom;
                    if (!uniform.HasValue) uniform = mapped;
                    else if (uniform.Value != mapped) return null; // Mixed
                }
                catch { }
            }
            return uniform;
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

            if (!TryGetSelection(out dynamic sel, out _))
            {
                UiPrompts.ShowWarning("OKO - Profile Colours", "Open a document and select a target first.");
                return;
            }

            RunWithUndo("OKO Profile Colour", () =>
            {
                if (TryGetSelectedTextShapes((object)sel, out List<dynamic> shapes))
                {
                    foreach (dynamic shp in shapes)
                    {
                        if (res.FillOleColor.HasValue)
                        {
                            shp.Fill.Visible = -1;
                            shp.Fill.Solid();
                            shp.Fill.ForeColor.RGB = res.FillOleColor.Value;
                        }
                        if (res.TextOleColor.HasValue)
                        {
                            shp.TextFrame.TextRange.Font.Color = res.TextOleColor.Value;
                        }
                    }
                    return;
                }

                if (_tableAndBullet.TryResolveTargetCells((object)sel, out List<dynamic> cells))
                {
                    foreach (dynamic cell in cells)
                    {
                        if (res.FillOleColor.HasValue)
                        {
                            cell.Shading.Texture = 0; // wdTextureNone
                            cell.Shading.BackgroundPatternColor = res.FillOleColor.Value;
                        }
                        if (res.TextOleColor.HasValue)
                        {
                            cell.Range.Font.Color = res.TextOleColor.Value;
                        }
                    }
                    return;
                }

                // Ordinary text selection: color ONLY selected text without disturbing surrounding objects
                if (res.FillOleColor.HasValue)
                {
                    sel.Range.Shading.Texture = 0;
                    sel.Range.Shading.BackgroundPatternColor = res.FillOleColor.Value;
                }
                if (res.TextOleColor.HasValue)
                {
                    sel.Range.Font.Color = res.TextOleColor.Value;
                }
            });
        }

        // ---- Tools ----

        public void ExecuteToolAction(string tag)
        {
            switch (tag)
            {
                case "Convert":
                    RunConvertCurrencyAmounts();
                    break;
                case "Date":
                    CopyTextWithFeedback(TimeService.FormatLocalDate(TimeService.NowUtc, ActiveTimeZone));
                    break;
                case "Time":
                    CopyTextWithFeedback(TimeService.FormatLocalTimestamp(TimeService.NowUtc, ActiveTimeZone));
                    break;
                case "CleanTable":
                    _tableAndBullet.CleanTable();
                    break;
                case "CopyTable":
                case "CopyTableFormat":
                    _tableAndBullet.CopyTableFormat();
                    break;
                case "PasteTable":
                case "PasteTableFormat":
                    _tableAndBullet.PasteTableFormat();
                    break;
                case "SetDefaultTable":
                    _tableAndBullet.SetDefaultTable();
                    break;
                case "Pane":
                    OpenNativeFormatPane();
                    break;
                case "Inspect":
                    _tableAndBullet.InspectSelection();
                    break;
                case "OkoSettings":
                    ShowOkoSettings();
                    break;
                case "BuildInfo":
                    UiPrompts.ShowBuildInfo("OKO - Build Info",
                        BuildMetadata.FormatBuildInfoText("Microsoft Word (Desktop Windows)", "Microsoft 365, Office 2024, Office 2021, Office 2019"),
                        "Microsoft Word");
                    break;
            }
        }

        /// <summary>
        /// Splits the selected Word range around any Word Fields (so field codes/results remain 100% untouched),
        /// previews converted and skipped currency-labelled amounts, and applies only upon confirmation inside one UndoRecord.
        /// </summary>
        private void RunConvertCurrencyAmounts()
        {
            if (!TryGetSelection(out dynamic sel, out dynamic doc))
            {
                UiPrompts.ShowWarning("OKO - Convert", "Select text to convert first.");
                return;
            }

            // Capture selection bounds BEFORE showing dialogs!
            dynamic selectionRange = sel.Range.Duplicate;
            int origStart = Convert.ToInt32(selectionRange.Start);
            int origEnd = Convert.ToInt32(selectionRange.End);
            if (origEnd <= origStart)
            {
                UiPrompts.ShowWarning("OKO - Convert", "Select text containing currency amounts before running Convert.");
                return;
            }

            ConvertAmountsOptions opts = UiPrompts.PromptConvertAmounts(showPlainGeneralOptIn: false);
            if (!opts.Confirmed) return;

            // Verify target document/range is still available
            dynamic fullRange;
            try
            {
                fullRange = selectionRange.Duplicate;
            }
            catch
            {
                UiPrompts.ShowWarning("OKO - Convert", "The originally selected range is no longer available.");
                return;
            }

            // Collect all field spans inside or enclosing fullRange so Word fields are NEVER overwritten!
            // Checking story-level Fields catches selections that fall strictly inside a field's Result/Code!
            var fieldSpans = new List<Tuple<int, int>>();
            int fieldSkippedCount = 0;
            bool selectionInsideField = false;
            try
            {
                dynamic storyFields = null;
                try
                {
                    dynamic story = fullRange.Duplicate;
                    story.Expand(6); // wdStory: stay in this header/footer/text-frame instance.
                    storyFields = story.Fields;
                }
                catch { throw new InvalidOperationException("The selection's field boundaries could not be inspected; no amounts were changed."); }
                dynamic fieldsToCheck = storyFields ?? fullRange.Fields;
                foreach (dynamic fld in fieldsToCheck)
                {
                    try
                    {
                        int fStart = Convert.ToInt32(fld.Code.Start) - 1;
                        int fEnd;
                        try
                        {
                            dynamic resRange = fld.Result;
                            fEnd = resRange != null ? Convert.ToInt32(resRange.End) + 1 : Convert.ToInt32(fld.Code.End) + 1;
                        }
                        catch
                        {
                            // Result-less fields (XE, TC, TA, RD, SET) have no Result range; protect Code span instead of aborting the whole story.
                            fEnd = Convert.ToInt32(fld.Code.End) + 1;
                        }
                        if (fEnd <= origStart || fStart >= origEnd) continue;
                        if (fStart <= origStart && fEnd >= origEnd)
                        {
                            selectionInsideField = true;
                        }
                        int clampedStart = Math.Max(origStart, fStart);
                        int clampedEnd = Math.Min(origEnd, fEnd);
                        if (clampedEnd > clampedStart)
                        {
                            fieldSpans.Add(Tuple.Create(clampedStart, clampedEnd));
                            fieldSkippedCount++;
                        }
                    }
                    catch (Exception ex) { throw new InvalidOperationException("A field boundary could not be inspected.", ex); }
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowWarning("OKO - Convert", "No amounts were changed because field protection could not be verified: " + ex.Message);
                return;
            }

            fieldSpans.Sort((a, b) => a.Item1.CompareTo(b.Item1));

            if (selectionInsideField && fieldSpans.Any(fs => fs.Item1 <= origStart && fs.Item2 >= origEnd))
            {
                UiPrompts.ShowWarning("OKO - Convert",
                    "The selection is inside a Word field. Select ordinary document text separately; field values are not converted.");
                return;
            }

            // Build non-field sub-ranges
            var safeSegments = new List<Tuple<int, int>>();
            int cursor = origStart;
            foreach (var fs in fieldSpans)
            {
                if (fs.Item1 > cursor)
                {
                    safeSegments.Add(Tuple.Create(cursor, fs.Item1));
                }
                cursor = Math.Max(cursor, fs.Item2);
            }
            if (cursor < origEnd)
            {
                safeSegments.Add(Tuple.Create(cursor, origEnd));
            }

            // Compute token-level surgical edits across all non-field segments
            int totalConverted = 0;
            int totalSkipped = fieldSkippedCount;
            var detail = new StringBuilder();
            if (fieldSkippedCount > 0)
            {
                detail.AppendLine($"Protected {fieldSkippedCount} Word field(s) by splitting selection around fields.");
            }

            var plannedEdits = new List<Tuple<int, int, string, string>>(); // segStart, segEnd, origSeg, newSeg
            foreach (var seg in safeSegments)
            {
                dynamic segRange = selectionRange.Duplicate;
                segRange.SetRange(seg.Item1, seg.Item2);
                string segText = Convert.ToString(segRange.Text) ?? string.Empty;
                var prev = CurrencyAmountConverter.PreviewTextConversion(segText, opts.ScaleUnit, opts.Decimals, $"Chars {seg.Item1}-{seg.Item2}");
                totalConverted += prev.ConvertedCount;
                totalSkipped += prev.SkippedCount;
                foreach (var ch in prev.Changes)
                {
                    if (ch.Converted)
                    {
                        detail.AppendLine($"  [CONVERT] {ch.Original}  -->  {ch.Replacement}");
                    }
                    else
                    {
                        detail.AppendLine($"  [SKIP]    {ch.Original}  ({ch.Reason})");
                    }
                }
                if (prev.ConvertedCount > 0 && !string.Equals(segText, prev.ResultText, StringComparison.Ordinal))
                {
                    plannedEdits.Add(Tuple.Create(seg.Item1, seg.Item2, segText, prev.ResultText));
                }
            }

            if (totalConverted == 0)
            {
                UiPrompts.ShowInfo("OKO - Convert",
                    $"No eligible currency-labelled amounts found to convert ({totalSkipped} item(s) skipped).");
                return;
            }

            string summary = $"Converted amounts: {totalConverted} | Skipped tokens/fields: {totalSkipped}\n" +
                             "Apply replacements? (Grouped into one Word Undo action.)";
            if (!UiPrompts.ShowPreviewConfirm("OKO - Preview Convert", summary, detail.ToString()))
            {
                return;
            }

            // Apply edits from END to START using exact per-token offsets so earlier skipped tokens and adjacent Word fields are never touched!
            RunWithUndo("OKO Convert Amounts", () =>
            {
                for (int i = plannedEdits.Count - 1; i >= 0; i--)
                {
                    var edit = plannedEdits[i];
                    var preview = CurrencyAmountConverter.PreviewTextConversion(edit.Item3, opts.ScaleUnit, opts.Decimals);
                    var converted = preview.Changes.Where(c => c.Converted && c.Length > 0).OrderByDescending(c => c.StartIndex).ToList();
                    foreach (var change in converted)
                    {
                        int tokStart = edit.Item1 + change.StartIndex;
                        int tokEnd = Math.Min(edit.Item2, tokStart + change.Length);
                        if (tokStart < edit.Item1 || tokEnd <= tokStart) continue;
                        dynamic findRange = selectionRange.Duplicate;
                        findRange.SetRange(tokStart, tokEnd);
                        dynamic find = findRange.Find;
                        find.ClearFormatting();
                        find.Replacement.ClearFormatting();
                        find.Text = change.Original;
                        find.Replacement.Text = change.Replacement;
                        find.Forward = true;
                        find.Wrap = 0; // wdFindStop
                        find.MatchCase = true;
                        find.MatchWildcards = false;
                        try
                        {
                            find.MatchWholeWord = false;
                            find.MatchPrefix = false;
                            find.MatchSuffix = false;
                            find.MatchSoundsLike = false;
                            find.MatchAllWordForms = false;
                            find.IgnoreSpace = false;
                            find.IgnorePunct = false;
                        }
                        catch { }
                        find.Execute(Replace: 1); // wdReplaceOne strictly within exact token range
                    }
                }
            });
        }

        private void OpenNativeFormatPane()
        {
            if (!TryGetSelection(out dynamic sel, out _)) return;
            try
            {
                if (TryGetSelectedTextShapes((object)sel, out _))
                {
                    if (ComHelper.TryExecuteMso(_app.CommandBars, "ObjectFormatDialog")) return;
                }
                if (_tableAndBullet.TryResolveTargetCells((object)sel, out _))
                {
                    if (ComHelper.TryExecuteMso(_app.CommandBars, "TableProperties")) return;
                }
                if (!ComHelper.TryExecuteMso(_app.CommandBars, "ObjectFormatDialog"))
                {
                    _app.Dialogs[175].Show(); // wdDialogFormatParagraph fallback
                }
            }
            catch
            {
                UiPrompts.ShowInfo("OKO - Pane", "Native formatting pane is unavailable for the current selection.");
            }
        }

        public bool TryGetSelectedTextShapes(object selObj, out List<dynamic> shapes)
        {
            dynamic sel = selObj;
            shapes = new List<dynamic>();
            try
            {
                int selType = Convert.ToInt32(sel.Type);
                if (selType == 8 && sel.ShapeRange != null && Convert.ToInt32(sel.ShapeRange.Count) > 0)
                {
                    foreach (dynamic shp in sel.ShapeRange)
                    {
                        CollectWordTextShapesRecursive(shp, shapes);
                    }
                    return shapes.Count > 0;
                }
            }
            catch { }
            return false;
        }

        private static void CollectWordTextShapesRecursive(dynamic shp, List<dynamic> target)
        {
            try
            {
                int shpType = 0;
                try { shpType = Convert.ToInt32(shp.Type); } catch { }
                if (shpType == 6) // msoGroup = 6
                {
                    foreach (dynamic child in shp.GroupItems)
                    {
                        CollectWordTextShapesRecursive(child, target);
                    }
                    return;
                }

                if (Convert.ToInt32(shp.TextFrame.HasText) != 0)
                {
                    target.Add(shp);
                }
            }
            catch { }
        }

        private string BuildSelectionTargetKey(dynamic sel)
        {
            try
            {
                return $"{sel.Document.Name}|{sel.StoryType}|{sel.Start}|{sel.End}";
            }
            catch
            {
                return "unknown";
            }
        }

        private static void CopyTextWithFeedback(string text)
        {
            if (!ClipboardHelper.TrySetUnicodeText(text, out string err))
            {
                UiPrompts.ShowError("OKO - Clipboard", err);
            }
        }

        public void ExecuteTablePresetAction(string tag) => _tableAndBullet.ExecuteTablePresetAction(tag);
        public string GetApplyDefaultTableSupertip() =>
            $"Apply Word's active default table format ({_tablePresets.GetDefaultPresetName(TableHostKind.Word)}) in one click. Use Set Default to sniff a selected table or pick another preset.";
        public string GetTablePresetsMenuXml(string idPrefix) =>
            WordTableFormatBridge.BuildTablePresetsMenuXml(_tablePresets, TableHostKind.Word, "OnTablePresetAction", idPrefix);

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

        // ---- Automation bridge for desktop integration tests ----

        public string InvokeCommandForAutomation(string commandId, string arg)
        {
            try
            {
                switch (commandId)
                {
                    case "Paragraph": ExecuteParagraphAction(arg); return "OK";
                    case "Margin": ExecuteMarginAction(arg); return "OK";
                    case "Bullet": ExecuteBulletAction(arg); return "OK";
                    case "Align": ExecuteAlignmentAction(arg); return "OK";
                    case "SetColorModes":
                        var p = arg.Split(',');
                        _colorText = bool.Parse(p[0]);
                        _colorFill = bool.Parse(p[1]);
                        return "OK";
                    case "Swatch": ApplySwatch(arg); return "OK";
                    case "Tool": ExecuteToolAction(arg); return "OK";
                    case "ReloadSettings": ReloadProfileAndSettings(); return "OK";
                    case "TablePreset": ExecuteTablePresetAction(arg); return "OK";
                    case "GetTableMenu": return GetTablePresetsMenuXml(string.IsNullOrEmpty(arg) ? "autoWd" : arg);
                    case "PaintCellFill":
                        ToggleCellColorPainter("FillOnly", !_cellPainter.IsPressed(CellColorPaintMode.FillOnly));
                        return _cellPainter.IsArmed ? "ARMED" : "DISARMED";
                    case "PaintCellFillText":
                        ToggleCellColorPainter("FillAndText", !_cellPainter.IsPressed(CellColorPaintMode.FillAndText));
                        return _cellPainter.IsArmed ? "ARMED" : "DISARMED";
                    case "SimulateSelectionChange":
                        if (TryGetSelection(out dynamic sSel, out _)) OnWordWindowSelectionChange((object)sSel);
                        else OnWordWindowSelectionChange(null);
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
