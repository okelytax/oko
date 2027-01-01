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

            // Single-pass summary across all units (avoids 11 redundant COM traversals per unit!)
            var accTop = new DistinctTracker();
            var accBot = new DistinctTracker();
            var accLeft = new DistinctTracker();
            var accRight = new DistinctTracker();
            var accVAnchor = new DistinctTracker();
            var accAutoSize = new DistinctTracker();
            var accWordWrap = new DistinctTracker();
            var accAlign = new DistinctTracker();
            var accSpBefore = new DistinctTracker();
            var accSpAfter = new DistinctTracker();
            var accBullet = new DistinctTracker();

            foreach (var u in units)
            {
                dynamic tf2 = null;
                try { tf2 = u.Shape.TextFrame2; } catch { }
                if (tf2 == null)
                {
                    accTop.Add("(n/a)"); accBot.Add("(n/a)"); accLeft.Add("(n/a)"); accRight.Add("(n/a)");
                    accVAnchor.Add("(n/a)"); accAutoSize.Add("(n/a)"); accWordWrap.Add("(n/a)");
                    accAlign.Add("(n/a)"); accSpBefore.Add("(n/a)"); accSpAfter.Add("(n/a)"); accBullet.Add("(n/a)");
                    continue;
                }
                if (!accTop.IsMixed) accTop.AddSafe(() => GeometryHelpers.PointsToCm(Convert.ToDouble(tf2.MarginTop)).ToString("F3", CultureInfo.InvariantCulture));
                if (!accBot.IsMixed) accBot.AddSafe(() => GeometryHelpers.PointsToCm(Convert.ToDouble(tf2.MarginBottom)).ToString("F3", CultureInfo.InvariantCulture));
                if (!accLeft.IsMixed) accLeft.AddSafe(() => GeometryHelpers.PointsToCm(Convert.ToDouble(tf2.MarginLeft)).ToString("F3", CultureInfo.InvariantCulture));
                if (!accRight.IsMixed) accRight.AddSafe(() => GeometryHelpers.PointsToCm(Convert.ToDouble(tf2.MarginRight)).ToString("F3", CultureInfo.InvariantCulture));
                if (!accVAnchor.IsMixed) accVAnchor.AddSafe(() => Convert.ToString(tf2.VerticalAnchor));
                if (!accAutoSize.IsMixed) accAutoSize.AddSafe(() => Convert.ToString(tf2.AutoSize));
                if (!accWordWrap.IsMixed) accWordWrap.AddSafe(() => Convert.ToString(tf2.WordWrap));

                if (!accAlign.IsMixed || !accSpBefore.IsMixed || !accSpAfter.IsMixed || !accBullet.IsMixed)
                {
                    dynamic pf = null;
                    try { pf = tf2.TextRange.ParagraphFormat; } catch { }
                    if (pf != null)
                    {
                        if (!accAlign.IsMixed) accAlign.AddSafe(() => Convert.ToString(pf.Alignment));
                        if (!accSpBefore.IsMixed) accSpBefore.AddSafe(() => Convert.ToString(pf.SpaceBefore));
                        if (!accSpAfter.IsMixed) accSpAfter.AddSafe(() => Convert.ToString(pf.SpaceAfter));
                        if (!accBullet.IsMixed) accBullet.AddSafe(() => Convert.ToString(pf.Bullet.Type));
                    }
                    else
                    {
                        accAlign.Add("(n/a)"); accSpBefore.Add("(n/a)"); accSpAfter.Add("(n/a)"); accBullet.Add("(n/a)");
                    }
                }
            }

            sb.AppendLine($"Margins (cm): Top={accTop.Result}, Bottom={accBot.Result}, Left={accLeft.Result}, Right={accRight.Result}");
            sb.AppendLine($"VerticalAnchor: {accVAnchor.Result}");
            sb.AppendLine($"AutoFit (AutoSize): {accAutoSize.Result}");
            sb.AppendLine($"WordWrap: {accWordWrap.Result}");
            sb.AppendLine($"Alignment: {accAlign.Result}");
            sb.AppendLine($"SpaceBefore/After: {accSpBefore.Result} / {accSpAfter.Result}");
            sb.AppendLine($"Bullet Type: {accBullet.Result}");

            UiPrompts.ShowInspectReport("OKO - PowerPoint Inspect", sb.ToString());
        }

        private sealed class DistinctTracker
        {
            private string _first;
            private bool _hasValue;
            public bool IsMixed { get; private set; }

            public void Add(string val)
            {
                if (IsMixed) return;
                if (!_hasValue) { _first = val; _hasValue = true; }
                else if (!string.Equals(_first, val, StringComparison.Ordinal)) IsMixed = true;
            }

            public void AddSafe(Func<string> getter)
            {
                if (IsMixed) return;
                try { Add(getter() ?? string.Empty); }
                catch { Add("(n/a)"); }
            }

            public string Result => !_hasValue ? "(none)" : (IsMixed ? "(Mixed)" : _first);
        }
    }
}
