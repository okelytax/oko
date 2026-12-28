using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using OKO.ComInterop.Dialogs;
using OKO.Core;

namespace OKO.PowerPoint
{
    internal sealed class PowerPointTableAndBulletCommands
    {
        private readonly PowerPointController _ctrl;

        public PowerPointTableAndBulletCommands(PowerPointController ctrl)
        {
            _ctrl = ctrl;
        }

        // ---- Margins (text insets / cell padding — never moves or resizes shapes) ----

        public void ExecuteMarginAction(string tag)
        {
            if (!_ctrl.TryResolveTargets(allowSlideBulk: true, out var units, out _, out string err))
            {
                if (!string.IsNullOrEmpty(err)) UiPrompts.ShowWarning("OKO - Margins", err);
                return;
            }

            double? uniformCm = null;
            if (tag == "All0") uniformCm = 0.0;
            else if (tag == "All001") uniformCm = 0.01;
            else if (tag == "Set")
            {
                string raw = UiPrompts.PromptTextInput("OKO - Set Margins", "Enter non-negative margin value in cm (applies to all 4 edges):", "0.05");
                if (raw == null) return;
                if (!GeometryHelpers.TryParseNonNegativeCm(raw, out double parsed, out string parseErr))
                {
                    UiPrompts.ShowWarning("OKO - Invalid Margin", parseErr);
                    return;
                }
                uniformCm = parsed;
            }

            float deltaPt = (float)GeometryHelpers.CmToPoints(0.01);
            _ctrl.StartUndo();

            foreach (var u in units)
            {
                dynamic tf2 = u.Shape.TextFrame2;
                if (uniformCm.HasValue)
                {
                    float pt = (float)GeometryHelpers.CmToPoints(uniformCm.Value);
                    tf2.MarginTop = pt;
                    tf2.MarginBottom = pt;
                    tf2.MarginLeft = pt;
                    tf2.MarginRight = pt;
                }
                else if (tag == "TopInc") tf2.MarginTop = Convert.ToSingle(tf2.MarginTop) + deltaPt;
                else if (tag == "BottomInc") tf2.MarginBottom = Convert.ToSingle(tf2.MarginBottom) + deltaPt;
                else if (tag == "LRInc")
                {
                    tf2.MarginLeft = Convert.ToSingle(tf2.MarginLeft) + deltaPt;
                    tf2.MarginRight = Convert.ToSingle(tf2.MarginRight) + deltaPt;
                }
            }
        }

        // ---- Bullets ----

        public void ExecuteBulletAction(string tag)
        {
            if (!_ctrl.TryResolveTargets(allowSlideBulk: true, out var units, out _, out string err))
            {
                if (!string.IsNullOrEmpty(err)) UiPrompts.ShowWarning("OKO - Bullets", err);
                return;
            }

            _ctrl.StartUndo();

            foreach (var u in units)
            {
                dynamic tr = u.SelectedTextRange2 ?? u.Shape.TextFrame2.TextRange;
                int pCount = Convert.ToInt32(tr.Paragraphs.Count);
                for (int i = 1; i <= pCount; i++)
                {
                    dynamic pf = tr.Paragraphs[i].ParagraphFormat;

                    if (tag == "Off")
                    {
                        float savedLeft = Convert.ToSingle(pf.LeftIndent);
                        float savedFirst = Convert.ToSingle(pf.FirstLineIndent);
                        pf.Bullet.Type = 0; // msoBulletNone
                        SetLegacyBullet(u.Shape, tr.Paragraphs[i], 0);
                        pf.LeftIndent = savedLeft;
                        pf.FirstLineIndent = savedFirst;
                        continue;
                    }

                    if (tag == "Reset")
                    {
                        var g = BulletGeometry.DefaultReset;
                        pf.Bullet.Type = 1; // msoBulletUnnumbered
                        pf.Bullet.Character = 8226;
                        SetLegacyBullet(u.Shape, tr.Paragraphs[i], -1);
                        pf.LeftIndent = (float)g.TextPositionPt;
                        pf.FirstLineIndent = (float)g.HangingIndentPt;
                        if (u.SelectedTextRange2 == null) SyncShapeRulerLevel(u.Shape, pf, g);
                        continue;
                    }

                    BulletGeometry current = BulletGeometry.FromWordIndents(
                        Convert.ToSingle(pf.LeftIndent),
                        Convert.ToSingle(pf.FirstLineIndent));

                    if (tag == "BulletInc") current = current.AdjustMargin(0.10);
                    else if (tag == "BulletDec") current = current.AdjustMargin(-0.10);
                    else if (tag == "GapInc") current = current.AdjustGap(0.10, minGapCm: 0.0);
                    else if (tag == "GapDec") current = current.AdjustGap(-0.10, minGapCm: 0.0);

                    pf.LeftIndent = (float)current.TextPositionPt;
                    pf.FirstLineIndent = (float)current.HangingIndentPt;
                    if (u.SelectedTextRange2 == null) SyncShapeRulerLevel(u.Shape, pf, current);
                }
            }
        }

        private static void SyncShapeRulerLevel(dynamic shape, dynamic pf, BulletGeometry geom)
        {
            try
            {
                int rawLvl = Convert.ToInt32(pf.IndentLevel);
                if (rawLvl < 1 || rawLvl > 5) return; // Legacy TextFrame.Ruler only supports levels 1..5
                dynamic rulerLvl = shape.TextFrame.Ruler.Levels[rawLvl];
                rulerLvl.FirstMargin = (float)geom.MarkerPositionPt;
                rulerLvl.LeftMargin = (float)geom.TextPositionPt;
            }
            catch { }
        }

        private static void SetLegacyBullet(dynamic shape, dynamic paragraph2, int visible)
        {
            try
            {
                // TextRange2.Start is relative to the shape, even when the selection begins mid-shape.
                int start = Convert.ToInt32(paragraph2.Start);
                int length = Math.Max(1, Convert.ToInt32(paragraph2.Length));
                dynamic legacy = shape.TextFrame.TextRange.Characters(start, length);
                legacy.ParagraphFormat.Bullet.Visible = visible;
            }
            catch { }
        }

        // ---- Clean Table (reaches EVERY cell including last cell; idempotent; preserves bullets/data/neighbouring tables) ----

        public void CleanTable()
        {
            if (!_ctrl.TryResolveTargets(allowSlideBulk: true, out var units, out _, out string err))
            {
                if (!string.IsNullOrEmpty(err)) UiPrompts.ShowWarning("OKO - Clean Table", err);
                return;
            }

            _ctrl.StartUndo();

            foreach (var u in units)
            {
                dynamic tr = u.Shape.TextFrame2.TextRange;
                int pCount = Convert.ToInt32(tr.Paragraphs.Count);
                for (int i = 1; i <= pCount; i++)
                {
                    dynamic para = tr.Paragraphs[i];
                    string text = Convert.ToString(para.Text) ?? string.Empty;

                    // Surgically remove ONLY leading pasted whitespace characters at start of paragraph
                    int trimCount = TableCleanupLogic.CountLeadingPastedWhitespace(text);
                    if (trimCount > 0)
                    {
                        para.Characters[1, trimCount].Delete();
                    }

                    dynamic pf = para.ParagraphFormat;
                    pf.SpaceBefore = 0f;
                    pf.SpaceAfter = 0f;
                    pf.LineRuleWithin = -1; // msoTrue
                    pf.SpaceWithin = 1.0f;

                    // Clear plain-text indents ONLY; preserve bullets & numbering!
                    int bulletType = 0;
                    try { bulletType = Convert.ToInt32(pf.Bullet.Type); } catch { }
                    if (bulletType == 0) // msoBulletNone
                    {
                        pf.LeftIndent = 0f;
                        pf.FirstLineIndent = 0f;
                    }
                }
            }
        }

        // ---- Template-Free Copy/Paste Table Format & Toolbar Presets (Tables Only) ----

        public void ExecuteTablePresetAction(string tag)
        {
            if (string.IsNullOrWhiteSpace(tag)) return;
            if (tag == "CopyTableFormat" || tag == "CopyTable")
            {
                CopyTableFormat();
            }
            else if (tag == "PasteTableFormat" || tag == "PasteTable")
            {
                PasteTableFormat();
            }
            else if (tag == "ApplyDefaultTable")
            {
                ApplyDefaultTable();
            }
            else if (tag == "SaveTablePreset")
            {
                SaveTablePreset();
            }
            else if (tag == "SetDefaultTable")
            {
                SetDefaultTable();
            }
            else if (tag == "ManageTablePresets")
            {
                TablePresetDialogs.ShowManageTablePresetsDialog(_ctrl.TablePresets, TableHostKind.PowerPoint);
                _ctrl.InvalidateRibbon();
            }
            else if (tag.StartsWith("ApplyTablePreset:", StringComparison.Ordinal))
            {
                ApplySavedPreset(tag.Substring("ApplyTablePreset:".Length));
            }
        }

        public void CopyTableFormat()
        {
            if (!_ctrl.TryResolveSelectedTables(out List<dynamic> tables, out string err))
            {
                UiPrompts.ShowWarning("OKO - Copy Table Format", err);
                return;
            }
            if (tables.Count != 1)
            {
                UiPrompts.ShowWarning("OKO - Copy Table Format", "Select a single PowerPoint table to copy its formatting.");
                return;
            }
            try
            {
                TableFormatPreset preset = PowerPointTableFormatBridge.SniffTable(tables[0], TableCaptureMode.EffectiveApplied, "Copied Table Format");
                _ctrl.TablePresets.SaveClipboardPreset(preset);
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Copy Table Format", "Could not copy table format: " + ex.Message);
            }
        }

        public void PasteTableFormat()
        {
            TableFormatPreset preset = _ctrl.TablePresets.LoadClipboardPreset();
            if (preset == null)
            {
                UiPrompts.ShowWarning("OKO - Paste Table Format", "No table format has been copied yet. Use Copy Table Format in PowerPoint, Word, or Outlook first.");
                return;
            }
            ApplyPresetToSelectedTables(preset, "OKO - Paste Table Format");
        }

        public void ApplyDefaultTable()
        {
            TableFormatPreset preset = _ctrl.TablePresets.GetDefaultPreset(TableHostKind.PowerPoint)
                ?? TableFormatPreset.CreateBuiltInDefault(_ctrl.Profile);
            ApplyPresetToSelectedTables(preset, "OKO - Apply Default Table");
        }

        public void ApplySavedPreset(string presetId)
        {
            TableFormatPreset preset = _ctrl.TablePresets.LoadLibrary().FindById(presetId);
            if (preset == null)
            {
                UiPrompts.ShowWarning("OKO - Table Presets", "The selected table preset could not be found.");
                _ctrl.InvalidateRibbon();
                return;
            }
            ApplyPresetToSelectedTables(preset, "OKO - Table Presets");
        }

        public void SaveTablePreset()
        {
            if (!_ctrl.TryResolveSelectedTables(out List<dynamic> tables, out string err))
            {
                UiPrompts.ShowWarning("OKO - Save Table Format", err);
                return;
            }
            if (tables.Count != 1)
            {
                UiPrompts.ShowWarning("OKO - Save Table Format", "Select a single PowerPoint table to save.");
                return;
            }
            try
            {
                dynamic sourceTbl = tables[0];
                TableFormatPreset sniffed = PowerPointTableFormatBridge.SniffTable(sourceTbl, TableCaptureMode.EffectiveApplied);
                var existingNames = _ctrl.TablePresets.LoadLibrary().Presets.Select(p => p.Name).ToList();
                SaveTablePresetResult res = TablePresetDialogs.PromptSaveTablePreset(
                    sniffed,
                    existingNames,
                    TableHostKind.PowerPoint,
                    reSniffCallback: mode => PowerPointTableFormatBridge.SniffTable(sourceTbl, mode));
                if (res == null || !res.Confirmed || res.Preset == null) return;

                TableFormatPreset saved = _ctrl.TablePresets.UpsertPreset(res.Preset);
                _ctrl.InvalidateRibbon();
                if (res.OpenSetDefaultAfterSave)
                {
                    SetDefaultTable(saved.Id);
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Save Table Format", "Could not capture table format: " + ex.Message);
            }
        }

        public void SetDefaultTable(string preselectPresetId = null)
        {
            TableFormatPreset sniffed = null;
            dynamic sourceTbl = null;
            if (string.IsNullOrEmpty(preselectPresetId) &&
                _ctrl.TryResolveSelectedTables(out List<dynamic> tables, out _) &&
                tables != null && tables.Count == 1)
            {
                try
                {
                    sourceTbl = tables[0];
                    sniffed = PowerPointTableFormatBridge.SniffTable(sourceTbl, TableCaptureMode.EffectiveApplied);
                }
                catch { sniffed = null; sourceTbl = null; }
            }

            SetDefaultTableResult res = TablePresetDialogs.PromptSetDefaultTable(
                _ctrl.TablePresets.LoadLibrary(),
                TableHostKind.PowerPoint,
                preselectPresetId,
                sniffedSelection: sniffed,
                reSniffCallback: sourceTbl != null ? (Func<TableCaptureMode, TableFormatPreset>)(mode => PowerPointTableFormatBridge.SniffTable(sourceTbl, mode)) : null);
            if (res == null || !res.Confirmed) return;

            string targetId = res.SelectedPresetId;
            if (res.NewlyCapturedPreset != null)
            {
                TableFormatPreset saved = _ctrl.TablePresets.UpsertPreset(res.NewlyCapturedPreset);
                targetId = saved.Id;
            }
            _ctrl.TablePresets.SetDefaultPreset(targetId, res.ApplyToOutlook, res.ApplyToWord, res.ApplyToPowerPoint);
            _ctrl.InvalidateRibbon();
        }

        private void ApplyPresetToSelectedTables(TableFormatPreset preset, string dialogTitle)
        {
            if (!_ctrl.TryResolveSelectedTables(out List<dynamic> tables, out string err))
            {
                UiPrompts.ShowWarning(dialogTitle, err);
                return;
            }
            _ctrl.StartUndo();
            foreach (dynamic tblShape in tables)
            {
                PowerPointTableFormatBridge.ApplyPreset(tblShape, preset);
            }
        }

        // ---- Inspect (non-destructive) ----

        public void InspectSelection()
        {
            if (!_ctrl.TryResolveTargets(allowSlideBulk: false, out var units, out _, out string err))
            {
                if (!string.IsNullOrEmpty(err)) UiPrompts.ShowWarning("OKO - Inspect", err);
                return;
            }

            var sb = new StringBuilder();
            sb.AppendLine($"Target units: {units.Count} (Table cells: {units.FindAll(x => x.IsTableCell).Count})");

            string mTop = Summarize(units, u => GeometryHelpers.PointsToCm(Convert.ToDouble(u.Shape.TextFrame2.MarginTop)).ToString("F3", CultureInfo.InvariantCulture));
            string mBot = Summarize(units, u => GeometryHelpers.PointsToCm(Convert.ToDouble(u.Shape.TextFrame2.MarginBottom)).ToString("F3", CultureInfo.InvariantCulture));
            string mLeft = Summarize(units, u => GeometryHelpers.PointsToCm(Convert.ToDouble(u.Shape.TextFrame2.MarginLeft)).ToString("F3", CultureInfo.InvariantCulture));
            string mRight = Summarize(units, u => GeometryHelpers.PointsToCm(Convert.ToDouble(u.Shape.TextFrame2.MarginRight)).ToString("F3", CultureInfo.InvariantCulture));
            sb.AppendLine($"Margins (cm): Top={mTop}, Bottom={mBot}, Left={mLeft}, Right={mRight}");

            sb.AppendLine($"VerticalAnchor: {Summarize(units, u => Convert.ToString(u.Shape.TextFrame2.VerticalAnchor))}");
            sb.AppendLine($"AutoFit (AutoSize): {Summarize(units, u => Convert.ToString(u.Shape.TextFrame2.AutoSize))}");
            sb.AppendLine($"WordWrap: {Summarize(units, u => Convert.ToString(u.Shape.TextFrame2.WordWrap))}");
            sb.AppendLine($"Alignment: {Summarize(units, u => Convert.ToString(u.Shape.TextFrame2.TextRange.ParagraphFormat.Alignment))}");
            sb.AppendLine($"SpaceBefore/After: {Summarize(units, u => Convert.ToString(u.Shape.TextFrame2.TextRange.ParagraphFormat.SpaceBefore))} / {Summarize(units, u => Convert.ToString(u.Shape.TextFrame2.TextRange.ParagraphFormat.SpaceAfter))}");
            sb.AppendLine($"Bullet Type: {Summarize(units, u => Convert.ToString(u.Shape.TextFrame2.TextRange.ParagraphFormat.Bullet.Type))}");

            UiPrompts.ShowInspectReport("OKO - PowerPoint Inspect", sb.ToString());
        }

        private static string Summarize(List<PptTargetUnit> units, Func<PptTargetUnit, string> selector)
        {
            var distinct = new HashSet<string>();
            foreach (var u in units)
            {
                try { distinct.Add(selector(u)); } catch { distinct.Add("(n/a)"); }
            }
            if (distinct.Count == 0) return "(none)";
            if (distinct.Count == 1)
            {
                foreach (var v in distinct) return v;
            }
            return "(Mixed)";
        }
    }
}
