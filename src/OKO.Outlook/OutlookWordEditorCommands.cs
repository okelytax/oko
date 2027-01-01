using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;

namespace OKO.Outlook
{
    /// <summary>
    /// Implements Outlook WordEditor editing controls: Spacing 0, Indent 0, Margins &amp; Table Layout
    /// (All 0, All 0.01, Set, Top/Bottom/LR +0.01, Fixed layout, Cell indents 0), Bullets &amp; Fixed Positioning,
    /// Profile Colours, Clean Table, template-free Copy/Paste Table Format &amp; Toolbar Presets, and Inspect.
    /// </summary>
    internal sealed class OutlookWordEditorCommands
    {
        private readonly OutlookController _ctrl;
        private readonly AlignmentCycleEngine _fixedAlignment = new AlignmentCycleEngine(OfficeHostKind.Outlook);
        private readonly CellColorPainterState _cellPainter = new CellColorPainterState();
        private ComEventSubscription _wordEditorSelectionSub;
        private EditableDraftContext _armedCellPaintContext;
        private bool _isPaintingCellColors;

        public OutlookWordEditorCommands(OutlookController ctrl)
        {
            _ctrl = ctrl;
        }

        // ---- Cell Colour Painter (one-shot Fill / Fill + Text with strict draft & window isolation) ----

        public bool IsCellColorPaintArmed => _cellPainter.IsArmed;
        public CellColorPaintMode? ActiveCellColorPaintMode => _cellPainter.ActiveMode;

        public bool GetCellColorPaintPressed(string tag, object context)
        {
            CellColorPaintMode mode = ParseCellPaintMode(tag);
            if (!_cellPainter.IsPressed(mode)) return false;
            if (_armedCellPaintContext == null || context == null) return true;
            return ComHelper.SameComIdentity(_armedCellPaintContext.InvokingContext, context);
        }

        public string GetCellColorPaintSupertip(string tag, object context)
        {
            CellColorPaintMode mode = ParseCellPaintMode(tag);
            if (_cellPainter.IsPressed(mode) &&
                _armedCellPaintContext != null &&
                context != null &&
                !ComHelper.SameComIdentity(_armedCellPaintContext.InvokingContext, context))
            {
                // Different compose/Explorer window than the armed one -> show neutral idle tooltip
                return new CellColorPainterState().GetSupertip(mode, tableOnlyHost: true);
            }
            return _cellPainter.GetSupertip(mode, tableOnlyHost: true);
        }

        public void ToggleCellColorPainter(string tag, bool pressed, object context)
        {
            CellColorPaintMode mode = ParseCellPaintMode(tag);
            if (!pressed)
            {
                // Graceful two-click fallback when COM WindowSelectionChange could not be advised on WordEditor
                if (_cellPainter.IsArmed && !_cellPainter.IsAutoPasteHooked && _cellPainter.ActiveMode == mode && _armedCellPaintContext != null)
                {
                    if (_ctrl.TryResolveEditableDraft(context, out EditableDraftContext fallbackCtx, out _))
                    {
                        dynamic fallbackSel = null;
                        if (ComHelper.SameComIdentity((object)fallbackCtx.WordDocument, (object)_armedCellPaintContext.WordDocument) &&
                            TryGetDocumentSelection(fallbackCtx.WordDocument, out fallbackSel))
                        {
                            bool inTable = WordTableFormatBridge.TryGetActiveTableCellKey(fallbackSel, out string key);
                            CellColorSelectionDecision dec = _cellPainter.EvaluateSelectionChange(inTable, key, out SniffedCellColors colorsToApply);
                            if (dec == CellColorSelectionDecision.ApplyAndDisarm && colorsToApply != null)
                            {
                                DisposeWordEditorSelectionSub();
                                _armedCellPaintContext = null;
                                if (_ctrl.TryRevalidateEditableDraftForMutation(fallbackCtx, out _))
                                {
                                    ApplyOutlookCellColorsSafely(fallbackCtx.WordDocument, fallbackSel, colorsToApply);
                                }
                                _ctrl.InvalidateCellPaintControls();
                                return;
                            }
                        }
                    }
                }
                DisarmCellColorPainter();
                return;
            }

            DisposeWordEditorSelectionSub();
            _armedCellPaintContext = null;
            _cellPainter.Disarm();

            if (!_ctrl.TryResolveEditableDraft(context, out EditableDraftContext ctx, out string reason))
            {
                _ctrl.InvalidateCellPaintControls();
                UiPrompts.ShowWarning("OKO - Cell Colour Painter", reason);
                return;
            }

            dynamic doc = ctx.WordDocument;
            if (!TryGetDocumentSelection(doc, out dynamic sel))
            {
                _ctrl.InvalidateCellPaintControls();
                UiPrompts.ShowWarning("OKO - Cell Colour Painter", "Could not resolve the active selection in this message window.");
                return;
            }

            if (!WordTableFormatBridge.TrySniffActiveCellColors(sel, mode, out SniffedCellColors sniffed, out string err))
            {
                _ctrl.InvalidateCellPaintControls();
                UiPrompts.ShowWarning("OKO - Cell Colour Painter", err ?? "Place the cursor inside a table cell first.");
                return;
            }

            object wordApp = null;
            try { wordApp = (object)doc.Application; } catch { }
            _wordEditorSelectionSub = ComEventSubscription.TryAdvise(
                wordApp,
                WordSelectionEventsSink.ApplicationEvents4Guid,
                new WordSelectionEventsSink(OnWordEditorSelectionChange));
            _armedCellPaintContext = ctx;
            _cellPainter.Arm(sniffed, autoPasteHooked: _wordEditorSelectionSub != null);
            _ctrl.InvalidateCellPaintControls();
        }

        internal void OnWordEditorSelectionChange(object selObj)
        {
            if (_isPaintingCellColors || !_cellPainter.IsArmed) return;

            EditableDraftContext armedCtx = _armedCellPaintContext;
            if (armedCtx == null)
            {
                DisarmCellColorPainter();
                return;
            }

            dynamic sel = selObj;
            if (sel == null)
            {
                TryGetDocumentSelection(armedCtx.WordDocument, out sel);
            }

            // Strict cross-window isolation: fail closed on live COM if selection moved into a DIFFERENT
            // Outlook WordEditor document or document identity cannot be verified!
            if (sel != null)
            {
                bool isRealComDoc = System.Runtime.InteropServices.Marshal.IsComObject((object)armedCtx.WordDocument);
                try
                {
                    object selDoc = (object)sel.Document;
                    if ((selDoc == null && isRealComDoc) ||
                        (selDoc != null && !ComHelper.SameComIdentity(selDoc, (object)armedCtx.WordDocument)))
                    {
                        DisarmCellColorPainter();
                        return;
                    }
                }
                catch
                {
                    if (isRealComDoc)
                    {
                        DisarmCellColorPainter();
                        return;
                    }
                }
            }

            bool inTable = WordTableFormatBridge.TryGetActiveTableCellKey(sel, out string targetKey);
            CellColorSelectionDecision decision = _cellPainter.EvaluateSelectionChange(inTable, targetKey, out SniffedCellColors colorsToApply);
            if (decision == CellColorSelectionDecision.Inactive || decision == CellColorSelectionDecision.IgnoreSameCell)
            {
                return;
            }

            // Unadvise and clear armed state immediately BEFORE revalidating/mutating.
            DisposeWordEditorSelectionSub();
            _armedCellPaintContext = null;

            if (decision == CellColorSelectionDecision.ApplyAndDisarm && colorsToApply != null)
            {
                // Re-verify Outbox / sent / editable state right before mutating!
                if (_ctrl.TryRevalidateEditableDraftForMutation(armedCtx, out _))
                {
                    ApplyOutlookCellColorsSafely(armedCtx.WordDocument, sel, colorsToApply);
                }
            }

            _ctrl.InvalidateCellPaintControls();
        }

        public void DisarmCellColorPainter()
        {
            DisposeWordEditorSelectionSub();
            _armedCellPaintContext = null;
            _cellPainter.Disarm();
            _ctrl.InvalidateCellPaintControls();
        }

        private void ApplyOutlookCellColorsSafely(dynamic doc, dynamic sel, SniffedCellColors colors)
        {
            _isPaintingCellColors = true;
            try
            {
                RunWithUndo((object)doc, "OKO Paint Cell Colour", () =>
                {
                    WordTableFormatBridge.ApplyCellColorsToSelection(sel, colors);
                });
            }
            finally
            {
                _isPaintingCellColors = false;
            }
        }

        private void DisposeWordEditorSelectionSub()
        {
            ComEventSubscription sub = _wordEditorSelectionSub;
            _wordEditorSelectionSub = null;
            if (sub != null)
            {
                try { sub.Dispose(); } catch { }
            }
        }

        private static CellColorPaintMode ParseCellPaintMode(string tag)
        {
            return string.Equals(tag, "FillAndText", StringComparison.OrdinalIgnoreCase)
                ? CellColorPaintMode.FillAndText
                : CellColorPaintMode.FillOnly;
        }

        public void ExecuteEditorAction(string tag, object context)
        {
            if (!_ctrl.TryResolveEditableDraft(context, out EditableDraftContext ctx, out string reason))
            {
                UiPrompts.ShowWarning("OKO - Outlook", reason);
                return;
            }

            dynamic doc = ctx.WordDocument;
            if (!TryGetDocumentSelection(doc, out dynamic sel))
            {
                UiPrompts.ShowWarning("OKO - Outlook", "Could not resolve the active selection in this message window.");
                return;
            }

            switch (tag)
            {
                case "Spacing0":
                    if (!EnsureStillEditable(ctx, "OKO - Outlook")) return;
                    RunWithUndo((object)doc, "OKO Spacing 0", () => ApplySpacingOrIndent(sel, clearIndents: false));
                    break;
                case "Indent0":
                    if (!EnsureStillEditable(ctx, "OKO - Outlook")) return;
                    RunWithUndo((object)doc, "OKO Indent 0", () => ApplySpacingOrIndent(sel, clearIndents: true));
                    break;
                case "CleanTable":
                    RunCleanTable(ctx, doc, sel);
                    break;
                case "CopyTable":
                case "CopyTableFormat":
                    RunCopyTableFormat(sel);
                    break;
                case "PasteTable":
                case "PasteTableFormat":
                    RunPasteTableFormat(ctx, doc, sel);
                    break;
                case "Inspect":
                    RunInspect(doc, sel);
                    break;
            }
        }

        public void ExecuteTablePresetAction(string tag, object context)
        {
            if (string.IsNullOrWhiteSpace(tag)) return;

            // Dialog-only management actions work without an active table selection (Set Default sniffs selected editable table if present, respecting Outbox/submitted guards)
            if (tag == "SetDefaultTable")
            {
                RunSetDefaultTable(context);
                return;
            }
            if (tag == "ManageTablePresets")
            {
                TablePresetDialogs.ShowManageTablePresetsDialog(_ctrl.TablePresets, TableHostKind.Outlook);
                _ctrl.InvalidateAllRibbons();
                return;
            }

            if (!_ctrl.TryResolveEditableDraft(context, out EditableDraftContext ctx, out string reason))
            {
                UiPrompts.ShowWarning("OKO - Table Presets", reason);
                return;
            }

            dynamic doc = ctx.WordDocument;
            if (!TryGetDocumentSelection(doc, out dynamic sel))
            {
                UiPrompts.ShowWarning("OKO - Table Presets", "Could not resolve the active selection in this message window.");
                return;
            }

            if (tag == "CopyTableFormat" || tag == "CopyTable")
            {
                RunCopyTableFormat(sel);
            }
            else if (tag == "PasteTableFormat" || tag == "PasteTable")
            {
                RunPasteTableFormat(ctx, doc, sel);
            }
            else if (tag == "ApplyDefaultTable")
            {
                RunApplyDefaultTable(ctx, doc, sel);
            }
            else if (tag == "SaveTablePreset")
            {
                RunSaveTablePreset(sel);
            }
            else if (tag.StartsWith("ApplyTablePreset:", StringComparison.Ordinal))
            {
                string presetId = tag.Substring("ApplyTablePreset:".Length);
                RunApplySavedPreset(ctx, doc, sel, presetId);
            }
        }

        private bool EnsureStillEditable(EditableDraftContext ctx, string title)
        {
            if (!_ctrl.TryRevalidateEditableDraftForMutation(ctx, out string reason))
            {
                UiPrompts.ShowWarning(title, reason);
                return false;
            }
            return true;
        }

        public void ExecuteMarginAction(string tag, object context)
        {
            if (!_ctrl.TryResolveEditableDraft(context, out EditableDraftContext ctx, out string reason))
            {
                UiPrompts.ShowWarning("OKO - Margins", reason);
                return;
            }

            dynamic doc = ctx.WordDocument;
            if (!TryGetDocumentSelection(doc, out dynamic sel))
            {
                UiPrompts.ShowWarning("OKO - Margins", "Could not resolve the active selection in this message window.");
                return;
            }

            if (tag == "FixedLayout")
            {
                if (!TryResolveContainingTables(sel, out List<dynamic> tables))
                {
                    UiPrompts.ShowWarning("OKO - Fixed Layout", "Place the caret in or select cells of a table first.");
                    return;
                }
                if (!EnsureStillEditable(ctx, "OKO - Fixed Layout")) return;
                RunWithUndo((object)doc, "OKO Fixed Layout", () =>
                {
                    foreach (dynamic tbl in tables)
                    {
                        tbl.AllowAutoFit = false;
                    }
                });
                return;
            }

            if (tag == "CellIndents0")
            {
                if (!TryResolveTargetCells(sel, out List<dynamic> targetCells))
                {
                    UiPrompts.ShowWarning("OKO - Cell Indents 0", "Select table cells or place the caret inside a table cell.");
                    return;
                }
                if (!EnsureStillEditable(ctx, "OKO - Cell Indents 0")) return;
                RunWithUndo((object)doc, "OKO Cell Indents 0", () =>
                {
                    foreach (dynamic cell in targetCells)
                    {
                        foreach (dynamic para in cell.Range.Paragraphs)
                        {
                            int listType = 0;
                            try { listType = Convert.ToInt32(para.Range.ListFormat.ListType); } catch { }
                            if (listType == 0) // Plain text only; preserve list indents!
                            {
                                para.Format.LeftIndent = 0f;
                                para.Format.RightIndent = 0f;
                                para.Format.FirstLineIndent = 0f;
                            }
                        }
                    }
                });
                return;
            }

            List<dynamic> cells = null;
            bool hasShapes = TryGetSelectedShapes(sel, out List<dynamic> shapes);
            bool hasCells = !hasShapes && TryResolveTargetCells(sel, out cells);
            if (!hasShapes && !hasCells)
            {
                UiPrompts.ShowWarning("OKO - Margins", "Select table cells, a whole table, or a text box first.");
                return;
            }

            double? uniformCm = null;
            if (tag == "All0") uniformCm = 0.0;
            else if (tag == "All001") uniformCm = 0.01;
            else if (tag == "Set")
            {
                string raw = UiPrompts.PromptTextInput("OKO - Set Margins", "Enter non-negative padding value in cm (all 4 edges):", "0.05");
                if (raw == null) return;
                if (!GeometryHelpers.TryParseNonNegativeCm(raw, out double parsed, out string err))
                {
                    UiPrompts.ShowWarning("OKO - Invalid Margin", err);
                    return;
                }
                uniformCm = parsed;
            }

            if (!EnsureStillEditable(ctx, "OKO - Margins")) return;

            float deltaPt = (float)GeometryHelpers.CmToPoints(0.01);
            RunWithUndo((object)doc, "OKO Margins", () =>
            {
                if (hasShapes)
                {
                    foreach (dynamic shp in shapes)
                    {
                        dynamic tf = shp.TextFrame;
                        if (uniformCm.HasValue)
                        {
                            float pt = (float)GeometryHelpers.CmToPoints(uniformCm.Value);
                            tf.MarginTop = pt; tf.MarginBottom = pt; tf.MarginLeft = pt; tf.MarginRight = pt;
                        }
                        else if (tag == "TopInc") tf.MarginTop = Convert.ToSingle(tf.MarginTop) + deltaPt;
                        else if (tag == "BottomInc") tf.MarginBottom = Convert.ToSingle(tf.MarginBottom) + deltaPt;
                        else if (tag == "LRInc")
                        {
                            tf.MarginLeft = Convert.ToSingle(tf.MarginLeft) + deltaPt;
                            tf.MarginRight = Convert.ToSingle(tf.MarginRight) + deltaPt;
                        }
                    }
                    return;
                }

                // Preserve AutoFit and paragraph indents strictly; guard wdUndefined (9999999f) on cells inheriting table padding!
                foreach (dynamic cell in cells)
                {
                    try
                    {
                        if (uniformCm.HasValue)
                        {
                            float pt = (float)GeometryHelpers.CmToPoints(uniformCm.Value);
                            cell.TopPadding = pt; cell.BottomPadding = pt; cell.LeftPadding = pt; cell.RightPadding = pt;
                        }
                        else if (tag == "TopInc") cell.TopPadding = SanitizeOutlookPadding(cell.TopPadding, 0f) + deltaPt;
                        else if (tag == "BottomInc") cell.BottomPadding = SanitizeOutlookPadding(cell.BottomPadding, 0f) + deltaPt;
                        else if (tag == "LRInc")
                        {
                            cell.LeftPadding = SanitizeOutlookPadding(cell.LeftPadding, 0f) + deltaPt;
                            cell.RightPadding = SanitizeOutlookPadding(cell.RightPadding, 0f) + deltaPt;
                        }
                    }
                    catch { }
                }
            });
        }

        private static float SanitizeOutlookPadding(object rawValue, float fallback)
        {
            if (rawValue == null) return fallback;
            float val = Convert.ToSingle(rawValue);
            return (float.IsNaN(val) || float.IsInfinity(val) || val < 0f || val > 1584f) ? fallback : val;
        }

        public void ExecuteBulletAction(string tag, object context)
        {
            if (!_ctrl.TryResolveEditableDraft(context, out EditableDraftContext ctx, out string reason))
            {
                UiPrompts.ShowWarning("OKO - Bullets", reason);
                return;
            }

            if (tag == "ProfileDefault" && !_ctrl.HasValidBulletPreset)
            {
                UiPrompts.ShowInfo("OKO - Bullets", "No valid external profile bullet preset is configured.");
                return;
            }

            dynamic doc = ctx.WordDocument;
            if (!TryGetDocumentSelection(doc, out dynamic sel))
            {
                UiPrompts.ShowWarning("OKO - Bullets", "Could not resolve the active selection in this message window.");
                return;
            }

            if (!EnsureStillEditable(ctx, "OKO - Bullets")) return;

            RunWithUndo((object)doc, "OKO Bullets", () =>
            {
                dynamic targetRange = sel.Range;

                if (tag == "Off")
                {
                    var saved = new List<Tuple<object, float, float>>();
                    foreach (dynamic p in targetRange.Paragraphs)
                    {
                        saved.Add(new Tuple<object, float, float>((object)p, Convert.ToSingle(p.Format.LeftIndent), Convert.ToSingle(p.Format.FirstLineIndent)));
                    }
                    foreach (var s in saved)
                    {
                        dynamic para = s.Item1;
                        try
                        {
                            object lf = para.Range.ListFormat;
                            lf.GetType().InvokeMember("RemoveNumbers", System.Reflection.BindingFlags.InvokeMethod, null, lf, null);
                        }
                        catch { }
                        para.Format.LeftIndent = s.Item2;
                        para.Format.FirstLineIndent = s.Item3;
                    }
                    return;
                }

                if (tag == "Reset")
                {
                    ApplyBulletGeometry(doc.Application, targetRange, BulletGeometry.DefaultReset, ensureBulletApplied: true, bulletFont: _ctrl.Profile.BulletFont);
                    return;
                }

                if (tag == "ProfileDefault")
                {
                    BulletProfilePreset bp = _ctrl.Profile.GetEffectiveBulletPreset(clampOutlookRange: true);
                    ApplyBulletGeometry(doc.Application, targetRange, new BulletGeometry(bp.MarginToBulletCm, bp.BulletToTextCm), ensureBulletApplied: true, bulletFont: bp.BulletFont);
                    return;
                }

                foreach (dynamic p in targetRange.Paragraphs)
                {
                    BulletGeometry geom = BulletGeometry.FromWordIndents(
                        Convert.ToSingle(p.Format.LeftIndent),
                        Convert.ToSingle(p.Format.FirstLineIndent));

                    if (tag == "MbInc") geom = geom.AdjustMargin(0.10);
                    else if (tag == "MbDec") geom = geom.AdjustMargin(-0.10);
                    else if (tag == "BtInc") geom = geom.AdjustGap(0.10, minGapCm: 0.10);
                    else if (tag == "BtDec") geom = geom.AdjustGap(-0.10, minGapCm: 0.10);

                    ApplyBulletGeometry(doc.Application, p.Range, geom, ensureBulletApplied: false, bulletFont: _ctrl.Profile.BulletFont);
                }
            });
        }

        public void ExecuteAlignmentAction(string tag, object context)
        {
            if (!_ctrl.TryResolveEditableDraft(context, out EditableDraftContext ctx, out string reason))
            {
                UiPrompts.ShowWarning("OKO - Positioning", reason);
                return;
            }

            // Fixed non-cycling positioning in Classic Outlook!
            AlignmentButtonKind btn = tag == "TopLeft"
                ? AlignmentButtonKind.TopLeft
                : tag == "Centre"
                    ? AlignmentButtonKind.Centre
                    : AlignmentButtonKind.TopRight;
            AlignmentDecision dec = _fixedAlignment.Next(btn, "fixed");

            int wdAlignH = dec.Horizontal == HorizontalAlign.Left ? 0
                         : dec.Horizontal == HorizontalAlign.Center ? 1
                         : 2;
            int wdCellV = dec.Vertical == VerticalAlign.Middle ? 1 : 0; // Middle or Top
            int msoAnchor = dec.Vertical == VerticalAlign.Middle ? 3 : 1;

            dynamic doc = ctx.WordDocument;
            if (!TryGetDocumentSelection(doc, out dynamic sel))
            {
                UiPrompts.ShowWarning("OKO - Positioning", "Could not resolve the active selection in this message window.");
                return;
            }

            if (!EnsureStillEditable(ctx, "OKO - Positioning")) return;

            if (tag == "FirstLRestR" || tag == "FirstLRestRLastL")
            {
                if (!TryResolveSingleTable(sel, out dynamic tbl))
                {
                    UiPrompts.ShowWarning("OKO - Table Alignment", "Place the cursor inside a table first.");
                    return;
                }
                RunWithUndo((object)doc, "OKO Table Column Alignment", () =>
                {
                    WordTableFormatBridge.ApplyColumnAlignmentPattern(tbl, lastColumnLeft: tag == "FirstLRestRLastL");
                });
                return;
            }

            RunWithUndo((object)doc, "OKO Position", () =>
            {
                if (TryGetSelectedShapes(sel, out List<dynamic> shapes))
                {
                    foreach (dynamic shp in shapes)
                    {
                        shp.TextFrame.TextRange.ParagraphFormat.Alignment = wdAlignH;
                        try { shp.TextFrame.VerticalAnchor = msoAnchor; } catch { }
                    }
                    return;
                }
                if (TryResolveTargetCells(sel, out List<dynamic> cells))
                {
                    foreach (dynamic cell in cells)
                    {
                        cell.Range.ParagraphFormat.Alignment = wdAlignH;
                        cell.VerticalAlignment = wdCellV;
                    }
                    return;
                }
                sel.ParagraphFormat.Alignment = wdAlignH;
            });
        }

        public void ApplySwatch(string swatchTag, object context)
        {
            if (!Enum.TryParse(swatchTag, true, out SwatchKind kind)) return;
            ColorApplicationResult res = _ctrl.Profile.Palette.ResolveApplication(
                kind,
                _ctrl.ColorTextMode,
                _ctrl.ColorFillMode,
                lightFallback: System.Drawing.SystemColors.Window,
                darkFallback: System.Drawing.SystemColors.ControlText);
            if (!res.Applied)
            {
                UiPrompts.ShowInfo("OKO - Profile Colours", res.Message);
                return;
            }
            if (!_ctrl.TryResolveEditableDraft(context, out EditableDraftContext ctx, out string reason))
            {
                UiPrompts.ShowWarning("OKO - Profile Colours", reason);
                return;
            }

            dynamic doc = ctx.WordDocument;
            if (!TryGetDocumentSelection(doc, out dynamic sel))
            {
                UiPrompts.ShowWarning("OKO - Profile Colours", "Could not resolve the active selection in this message window.");
                return;
            }

            if (!EnsureStillEditable(ctx, "OKO - Profile Colours")) return;

            RunWithUndo((object)doc, "OKO Profile Colour", () =>
            {
                if (TryGetSelectedShapes(sel, out List<dynamic> shapes))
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
                if (TryResolveTargetCells(sel, out List<dynamic> cells))
                {
                    foreach (dynamic cell in cells)
                    {
                        if (res.FillOleColor.HasValue)
                        {
                            cell.Shading.Texture = 0;
                            cell.Shading.BackgroundPatternColor = res.FillOleColor.Value;
                        }
                        if (res.TextOleColor.HasValue)
                        {
                            cell.Range.Font.Color = res.TextOleColor.Value;
                        }
                    }
                    return;
                }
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

        private const int MaxLeadingWhitespaceDeletes = 500;

        private void RunCleanTable(EditableDraftContext ctx, dynamic doc, dynamic sel)
        {
            if (!TryResolveTargetCells(sel, out List<dynamic> cells))
            {
                UiPrompts.ShowWarning("OKO - Clean Table", "Select table cells or a whole table first.");
                return;
            }

            if (!EnsureStillEditable(ctx, "OKO - Clean Table")) return;

            RunWithUndo((object)doc, "OKO Clean Table", () =>
            {
                foreach (dynamic cell in cells)
                {
                    dynamic cellRange = cell.Range;
                    foreach (dynamic para in cellRange.Paragraphs)
                    {
                        dynamic pRange = para.Range;
                        string raw = Convert.ToString(pRange.Text) ?? string.Empty;
                        int trimCount = Math.Min(MaxLeadingWhitespaceDeletes, TableCleanupLogic.CountLeadingPastedWhitespace(raw));
                        if (trimCount > 0)
                        {
                            int sPos = Convert.ToInt32(pRange.Start);
                            bool startsWithField = false;
                            try
                            {
                                if (Convert.ToInt32(pRange.Fields.Count) > 0)
                                {
                                    int fldStart = Convert.ToInt32(pRange.Fields[1].Code.Start) - 1;
                                    if (fldStart < sPos + trimCount) startsWithField = true;
                                }
                            }
                            catch { }
                            if (!startsWithField)
                            {
                                // Duplicate pRange to stay in the cell's exact Word story (never delete from main-body doc.Range!)
                                dynamic trimRange = pRange.Duplicate;
                                trimRange.SetRange(sPos, sPos + trimCount);
                                trimRange.Delete();
                            }
                        }

                        dynamic pf = para.Format;
                        pf.SpaceBefore = 0f;
                        pf.SpaceAfter = 0f;
                        pf.SpaceBeforeAuto = 0;
                        pf.SpaceAfterAuto = 0;
                        pf.LineSpacingRule = 0;

                        int listType = 0;
                        try { listType = Convert.ToInt32(pRange.ListFormat.ListType); } catch { }
                        if (listType == 0)
                        {
                            pf.LeftIndent = 0f;
                            pf.RightIndent = 0f;
                            pf.FirstLineIndent = 0f;
                        }
                    }
                }
            });
        }

        private void RunCopyTableFormat(dynamic sel)
        {
            if (!TryResolveSingleTable(sel, out dynamic tbl))
            {
                UiPrompts.ShowWarning("OKO - Copy Table Format", "Place the caret in or select a single unambiguous table.");
                return;
            }
            try
            {
                TableFormatPreset preset = WordTableFormatBridge.SniffTable(tbl, TableHostKind.Outlook, TableCaptureMode.EffectiveApplied, "Copied Table Format");
                _ctrl.TablePresets.SaveClipboardPreset(preset);
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Copy Table Format", "Could not copy table format: " + ex.Message);
            }
        }

        private void RunPasteTableFormat(EditableDraftContext ctx, dynamic doc, dynamic sel)
        {
            TableFormatPreset preset = _ctrl.TablePresets.LoadClipboardPreset();
            if (preset == null)
            {
                UiPrompts.ShowWarning("OKO - Paste Table Format", "No table format has been copied yet. Use Copy Table Format in Outlook, Word, or PowerPoint first.");
                return;
            }
            ApplyTablePresetToSelection(ctx, doc, sel, preset, "OKO Paste Table Format", "OKO - Paste Table Format");
        }

        private void RunApplyDefaultTable(EditableDraftContext ctx, dynamic doc, dynamic sel)
        {
            if (!TryResolveSingleTable(sel, out dynamic tbl))
            {
                UiPrompts.ShowWarning("OKO - Apply Default Table", "Place the caret in or select a target table first.");
                return;
            }
            if (!EnsureStillEditable(ctx, "OKO - Apply Default Table")) return;

            TableFormatPreset custom = _ctrl.TablePresets.GetDefaultPreset(TableHostKind.Outlook);
            string overrideFont = _ctrl.Profile.IsExternalProfileLoaded ? _ctrl.Profile.PreferredFontFamily : null;
            float bodySizePt = _ctrl.Profile.GetOutlookMailFontSizePt();

            RunWithUndo((object)doc, "OKO Apply Default Table", () =>
            {
                if (custom != null)
                {
                    WordTableFormatBridge.ApplyPreset(tbl, custom, overrideFont, bodySizePt);
                }
                else
                {
                    _ctrl.ApplyBuiltInExecutiveTable(tbl, overrideFont, bodySizePt);
                }
            });
        }

        private void RunApplySavedPreset(EditableDraftContext ctx, dynamic doc, dynamic sel, string presetId)
        {
            TableFormatPreset preset = _ctrl.TablePresets.LoadLibrary().FindById(presetId);
            if (preset == null)
            {
                UiPrompts.ShowWarning("OKO - Table Presets", "The selected table preset could not be found.");
                _ctrl.InvalidateAllRibbons();
                return;
            }
            ApplyTablePresetToSelection(ctx, doc, sel, preset, "OKO Apply Table Preset", "OKO - Table Presets");
        }

        private void ApplyTablePresetToSelection(EditableDraftContext ctx, dynamic doc, dynamic sel, TableFormatPreset preset, string undoName, string dialogTitle)
        {
            if (!TryResolveSingleTable(sel, out dynamic tbl))
            {
                UiPrompts.ShowWarning(dialogTitle, "Place the caret in or select a target table first.");
                return;
            }
            if (!EnsureStillEditable(ctx, dialogTitle)) return;

            string overrideFont = _ctrl.Profile.IsExternalProfileLoaded ? _ctrl.Profile.PreferredFontFamily : null;
            float bodySizePt = _ctrl.Profile.GetOutlookMailFontSizePt();
            RunWithUndo((object)doc, undoName, () =>
            {
                WordTableFormatBridge.ApplyPreset(tbl, preset, overrideFont, bodySizePt);
            });
        }

        private void RunSaveTablePreset(dynamic sel)
        {
            if (!TryResolveSingleTable(sel, out dynamic tbl))
            {
                UiPrompts.ShowWarning("OKO - Save Table Format", "Place the caret in or select a single table to capture.");
                return;
            }
            try
            {
                TableFormatPreset sniffed = WordTableFormatBridge.SniffTable(tbl, TableHostKind.Outlook, TableCaptureMode.EffectiveApplied);
                var existingNames = _ctrl.TablePresets.LoadLibrary().Presets.Select(p => p.Name).ToList();
                SaveTablePresetResult res = TablePresetDialogs.PromptSaveTablePreset(
                    sniffed,
                    existingNames,
                    TableHostKind.Outlook,
                    reSniffCallback: mode => WordTableFormatBridge.SniffTable(tbl, TableHostKind.Outlook, mode));
                if (res == null || !res.Confirmed || res.Preset == null) return;

                TableFormatPreset saved = _ctrl.TablePresets.UpsertPreset(res.Preset);
                _ctrl.InvalidateAllRibbons();
                if (res.OpenSetDefaultAfterSave)
                {
                    RunSetDefaultTable(context: null, preselectPresetId: saved.Id);
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Save Table Format", "Could not capture table format: " + ex.Message);
            }
        }

        private void RunSetDefaultTable(object context = null, string preselectPresetId = null)
        {
            TableFormatPreset sniffed = null;
            dynamic sourceTbl = null;
            EditableDraftContext ctx = null;
            if (string.IsNullOrEmpty(preselectPresetId) &&
                context != null &&
                _ctrl.TryResolveEditableDraft(context, out ctx, out _) &&
                ctx != null && ctx.WordDocument != null)
            {
                dynamic sel = null;
                dynamic tbl = null;
                if (TryGetDocumentSelection((object)ctx.WordDocument, out sel) &&
                    TryResolveSingleTable((object)sel, out tbl))
                {
                    try
                    {
                        sniffed = WordTableFormatBridge.SniffTable(tbl, TableHostKind.Outlook, TableCaptureMode.EffectiveApplied);
                        sourceTbl = tbl;
                    }
                    catch { sniffed = null; sourceTbl = null; }
                }
            }

            SetDefaultTableResult res = TablePresetDialogs.PromptSetDefaultTable(
                _ctrl.TablePresets.LoadLibrary(),
                TableHostKind.Outlook,
                preselectPresetId,
                sniffedSelection: sniffed,
                reSniffCallback: sourceTbl != null ? (Func<TableCaptureMode, TableFormatPreset>)(mode => WordTableFormatBridge.SniffTable(sourceTbl, TableHostKind.Outlook, mode)) : null);
            if (res == null || !res.Confirmed) return;

            string targetId = res.SelectedPresetId;
            if (res.NewlyCapturedPreset != null)
            {
                TableFormatPreset saved = _ctrl.TablePresets.UpsertPreset(res.NewlyCapturedPreset);
                targetId = saved.Id;
            }
            _ctrl.TablePresets.SetDefaultPreset(targetId, res.ApplyToOutlook, res.ApplyToWord, res.ApplyToPowerPoint);
            _ctrl.InvalidateAllRibbons();
        }

        private void RunInspect(dynamic doc, dynamic sel)
        {
            var sb = new StringBuilder();
            sb.AppendLine($"Selection: Start={sel.Start}, End={sel.End}, InTable={sel.Information[12]}");
            try
            {
                dynamic pf = sel.ParagraphFormat;
                sb.AppendLine($"SpaceBefore={FormatFloat(pf.SpaceBefore)} pt, SpaceAfter={FormatFloat(pf.SpaceAfter)} pt, LineSpacingRule={pf.LineSpacingRule}");
                sb.AppendLine($"LeftIndent={FormatFloat(pf.LeftIndent)} pt, RightIndent={FormatFloat(pf.RightIndent)} pt, FirstLineIndent={FormatFloat(pf.FirstLineIndent)} pt");
            }
            catch { }

            if (TryResolveTargetCells(sel, out List<dynamic> cells))
            {
                dynamic first = cells[0];
                sb.AppendLine($"Target table cells: {cells.Count}");
                sb.AppendLine($"First cell padding (cm): Top={FormatCm(first.TopPadding)}, Bottom={FormatCm(first.BottomPadding)}, Left={FormatCm(first.LeftPadding)}, Right={FormatCm(first.RightPadding)}");
            }
            UiPrompts.ShowInspectReport("OKO - Outlook Inspect", sb.ToString());
        }

        private static bool TryGetDocumentSelection(dynamic doc, out dynamic sel)
        {
            sel = null;
            if (doc == null) return false;
            bool isRealComDoc = System.Runtime.InteropServices.Marshal.IsComObject((object)doc);
            try
            {
                dynamic win = doc.ActiveWindow;
                if (win != null)
                {
                    dynamic winSel = win.Selection;
                    if (winSel != null && VerifySelectionBelongsToDocument(winSel, doc, isRealComDoc))
                    {
                        sel = winSel;
                        return true;
                    }
                }
            }
            catch { }
            try
            {
                dynamic appSel = doc.Application.Selection;
                if (appSel != null && VerifySelectionBelongsToDocument(appSel, doc, isRealComDoc))
                {
                    sel = appSel;
                    return true;
                }
            }
            catch { }
            return false;
        }

        private static bool VerifySelectionBelongsToDocument(dynamic sel, dynamic doc, bool failClosedOnUnreadable)
        {
            try
            {
                object selDoc = (object)sel.Document;
                if (selDoc == null) return !failClosedOnUnreadable;
                return ComHelper.SameComIdentity(selDoc, (object)doc);
            }
            catch
            {
                return !failClosedOnUnreadable;
            }
        }

        private static string FormatCm(object val)
        {
            if (val == null) return "(Unset)";
            float f = Convert.ToSingle(val);
            if (float.IsNaN(f) || float.IsInfinity(f) || Math.Abs(f - 9999999f) < 1f || f < 0f || f > 1584f) return "(Inherited)";
            return GeometryHelpers.PointsToCm(f).ToString("F3", CultureInfo.InvariantCulture);
        }

        private static void ApplySpacingOrIndent(dynamic sel, bool clearIndents)
        {
            foreach (dynamic p in sel.Paragraphs)
            {
                dynamic pf = p.Format;
                pf.SpaceBefore = 0f;
                pf.SpaceAfter = 0f;
                pf.SpaceBeforeAuto = 0;
                pf.SpaceAfterAuto = 0;
                pf.LineSpacingRule = 0;
                if (clearIndents)
                {
                    pf.LeftIndent = 0f;
                    pf.RightIndent = 0f;
                    pf.FirstLineIndent = 0f;
                }
            }
        }

        private static void ApplyBulletGeometry(dynamic wordApp, dynamic range, BulletGeometry geom, bool ensureBulletApplied, string bulletFont = null)
        {
            int trailingChar = geom.UsesTrailingSpace ? 1 : 0; // wdTrailingSpace=1 (<0.15 cm), wdTrailingTab=0 (>=0.15 cm)
            if (ensureBulletApplied)
            {
                // Use a document-local ListTemplate instead of mutating Word/Outlook's global ListGalleries[1].ListTemplates[1].
                try
                {
                    dynamic doc = range.Document;
                    dynamic template = doc.ListTemplates.Add(OutlineNumbered: false);
                    dynamic level = template.ListLevels[1];
                    level.NumberFormat = "\uF0B7";
                    level.NumberStyle = 23; // wdListNumberStyleBullet
                    level.NumberPosition = (float)geom.MarkerPositionPt;
                    level.TextPosition = (float)geom.TextPositionPt;
                    level.TabPosition = (float)geom.TextPositionPt;
                    level.TrailingCharacter = trailingChar;
                    try { level.Font.Name = !string.IsNullOrWhiteSpace(bulletFont) ? bulletFont : "Symbol"; } catch { }
                    range.ListFormat.ApplyListTemplateWithLevel(template, ContinuePreviousList: false, ApplyTo: 0, DefaultListBehavior: 2);
                }
                catch
                {
                    try { range.ListFormat.ApplyBulletDefault(); } catch { }
                }
            }
            // Adjust per-paragraph indents directly so unselected paragraphs sharing a ListTemplate are never shifted,
            // and numbered lists are never corrupted with a bullet symbol font.
            foreach (dynamic p in range.Paragraphs)
            {
                p.Format.LeftIndent = (float)geom.TextPositionPt;
                p.Format.FirstLineIndent = (float)geom.HangingIndentPt;
            }
        }

        private static bool TryResolveTargetCells(object selObj, out List<dynamic> cells)
        {
            dynamic sel = selObj;
            cells = new List<dynamic>();
            try
            {
                if (!Convert.ToBoolean(sel.Information[12])) return false;
                if (Convert.ToInt32(sel.Tables.Count) == 1)
                {
                    dynamic tbl = sel.Tables[1];
                    if (Convert.ToInt32(sel.Range.Start) <= Convert.ToInt32(tbl.Range.Start) &&
                        Convert.ToInt32(sel.Range.End) >= Convert.ToInt32(tbl.Range.End) - 1)
                    {
                        foreach (dynamic cell in tbl.Range.Cells) cells.Add(cell);
                        return cells.Count > 0;
                    }
                }
                if (sel.Cells != null && Convert.ToInt32(sel.Cells.Count) > 0)
                {
                    foreach (dynamic cell in sel.Cells) cells.Add(cell);
                    return cells.Count > 0;
                }
            }
            catch { }
            return false;
        }

        private static bool TryResolveContainingTables(object selObj, out List<dynamic> tables)
        {
            dynamic sel = selObj;
            tables = new List<dynamic>();
            try
            {
                if (!Convert.ToBoolean(sel.Information[12])) return false;
                foreach (dynamic tbl in sel.Tables) tables.Add(tbl);
                return tables.Count > 0;
            }
            catch { return false; }
        }

        private static bool TryResolveSingleTable(object selObj, out dynamic table)
        {
            dynamic sel = selObj;
            table = null;
            try
            {
                if (!Convert.ToBoolean(sel.Information[12])) return false;
                if (Convert.ToInt32(sel.Tables.Count) != 1) return false;
                table = sel.Tables[1];
                return table != null;
            }
            catch { return false; }
        }

        private static bool TryGetSelectedShapes(object selObj, out List<dynamic> shapes)
        {
            dynamic sel = selObj;
            shapes = new List<dynamic>();
            try
            {
                if (Convert.ToInt32(sel.Type) == 8 && sel.ShapeRange != null)
                {
                    foreach (dynamic shp in sel.ShapeRange) shapes.Add(shp);
                    return shapes.Count > 0;
                }
            }
            catch { }
            return false;
        }

        private static string FormatFloat(object val)
        {
            float f = Convert.ToSingle(val);
            if (Math.Abs(f - 9999999f) < 1f) return "(Mixed)";
            return f.ToString("F2", CultureInfo.InvariantCulture);
        }

        private static void RunWithUndo(object docObj, string name, Action action)
        {
            dynamic doc = docObj;
            dynamic wordApp = null;
            dynamic undo = null;
            bool started = false;
            bool origUpdating = true;
            bool hasUpdating = false;
            try
            {
                wordApp = doc.Application;
                if (wordApp != null)
                {
                    try
                    {
                        origUpdating = Convert.ToBoolean(wordApp.ScreenUpdating);
                        wordApp.ScreenUpdating = false;
                        hasUpdating = true;
                    }
                    catch { }
                    undo = wordApp.UndoRecord;
                    if (undo != null) { undo.StartCustomRecord(name); started = true; }
                }
            }
            catch { }
            try { action(); }
            finally
            {
                if (started && undo != null) { try { undo.EndCustomRecord(); } catch { } }
                if (hasUpdating && wordApp != null) { try { wordApp.ScreenUpdating = origUpdating; } catch { } }
            }
        }
    }
}
