using System;
using System.Collections.Generic;
using System.Drawing;
using OKO.Core;
using OKO.Core.Outlook;

namespace OKO.PowerPoint
{
    /// <summary>
    /// PowerPoint-native COM table sniffer and preset applier backed by the shared <see cref="TableZoneAnalyzer"/>.
    /// Sniffs applied cell fills, borders, margins, typography, alignment, alternating row banding,
    /// distinct Total (last) row, and distinct First column (even when LastRow / FirstCol flags are unchecked).
    /// </summary>
    internal static class PowerPointTableFormatBridge
    {
        // PowerPoint PpBorderType constants
        private const int PpBorderTop = 1;
        private const int PpBorderLeft = 2;
        private const int PpBorderBottom = 3;
        private const int PpBorderRight = 4;

        public static TableFormatPreset SniffTable(
            dynamic tableShape,
            TableCaptureMode captureMode = TableCaptureMode.EffectiveApplied,
            string presetName = null)
        {
            if (tableShape == null) throw new ArgumentNullException(nameof(tableShape));
            dynamic tbl = tableShape.Table;
            int rows = Convert.ToInt32(tbl.Rows.Count);
            int cols = Convert.ToInt32(tbl.Columns.Count);

            var cells = new List<SampledCellStyle>();
            var topEdges = new List<BorderRuleSpec>();
            var bottomEdges = new List<BorderRuleSpec>();
            var leftEdges = new List<BorderRuleSpec>();
            var rightEdges = new List<BorderRuleSpec>();
            var insideHEdges = new List<BorderRuleSpec>();
            var insideVEdges = new List<BorderRuleSpec>();
            TablePaddingSpec samplePadding = null;

            for (int r = 1; r <= rows; r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    dynamic cell;
                    try { cell = tbl.Cell(r, c); }
                    catch { continue; }

                    SampledCellStyle s = SampleCell(cell, r, c, ref samplePadding);
                    cells.Add(s);

                    if (r == 1 && s.TopBorder != null) topEdges.Add(s.TopBorder);
                    if (r == rows && s.BottomBorder != null) bottomEdges.Add(s.BottomBorder);
                    if (c == 1 && s.LeftBorder != null) leftEdges.Add(s.LeftBorder);
                    if (c == cols && s.RightBorder != null) rightEdges.Add(s.RightBorder);
                    if (r > 1 && r < rows && s.BottomBorder != null) insideHEdges.Add(s.BottomBorder);
                    if (c > 1 && c < cols && s.RightBorder != null) insideVEdges.Add(s.RightBorder);
                }
            }

            if (insideHEdges.Count == 0 && rows >= 2)
            {
                foreach (var sc in cells)
                {
                    if (sc.Row == 2 && sc.TopBorder != null) insideHEdges.Add(sc.TopBorder);
                }
            }
            if (insideVEdges.Count == 0 && cols >= 2)
            {
                foreach (var sc in cells)
                {
                    if (sc.Col == 1 && sc.RightBorder != null) insideVEdges.Add(sc.RightBorder);
                }
            }

            bool styleLastRow = false;
            bool styleFirstCol = false;
            try { styleLastRow = Convert.ToBoolean(tbl.LastRow); } catch { }
            try { styleFirstCol = Convert.ToBoolean(tbl.FirstCol); } catch { }

            var grid = new SampledTableGrid
            {
                RowCount = rows,
                ColCount = cols,
                SourceHost = TableHostKind.PowerPoint,
                CaptureMode = captureMode,
                TableBorders = new TableBordersSpec
                {
                    Top = DominantBorder(topEdges),
                    Bottom = DominantBorder(bottomEdges),
                    Left = DominantBorder(leftEdges),
                    Right = DominantBorder(rightEdges),
                    InsideH = DominantBorder(insideHEdges),
                    InsideV = DominantBorder(insideVEdges)
                },
                Padding = samplePadding,
                StyleFlagLastRow = styleLastRow,
                StyleFlagFirstColumn = styleFirstCol,
                Cells = cells
            };

            return TableZoneAnalyzer.BuildPreset(grid, presetName);
        }

        private static SampledCellStyle SampleCell(dynamic cell, int row, int col, ref TablePaddingSpec samplePadding)
        {
            var s = new SampledCellStyle { Row = row, Col = col };
            dynamic shp = cell.Shape;
            dynamic tf2 = shp.TextFrame2;
            dynamic tr = tf2.TextRange;

            try { s.Text = Convert.ToString(tr.Text) ?? string.Empty; } catch { }

            if (samplePadding == null)
            {
                try
                {
                    samplePadding = new TablePaddingSpec
                    {
                        TopCm = Math.Round(GeometryHelpers.PointsToCm(Convert.ToDouble(tf2.MarginTop)), 3),
                        BottomCm = Math.Round(GeometryHelpers.PointsToCm(Convert.ToDouble(tf2.MarginBottom)), 3),
                        LeftCm = Math.Round(GeometryHelpers.PointsToCm(Convert.ToDouble(tf2.MarginLeft)), 3),
                        RightCm = Math.Round(GeometryHelpers.PointsToCm(Convert.ToDouble(tf2.MarginRight)), 3)
                    };
                }
                catch { }
            }

            try
            {
                if (Convert.ToInt32(shp.Fill.Visible) == -1)
                {
                    int rgb = Convert.ToInt32(shp.Fill.ForeColor.RGB);
                    if (rgb >= 0 && rgb <= 0xFFFFFF) s.FillHex = OleColorToHex(rgb);
                }
                else
                {
                    s.HasExplicitNoFill = true;
                }
            }
            catch { }

            try
            {
                dynamic font = tr.Font;
                string fn = Convert.ToString(font.Name);
                if (!string.IsNullOrWhiteSpace(fn)) s.FontName = fn;
                float fs = Convert.ToSingle(font.Size);
                if (fs > 1f && fs < 200f) s.FontSizePt = fs;
                int bold = Convert.ToInt32(font.Bold);
                if (bold == -1 || bold == 1) s.Bold = true;
                else if (bold == 0) s.Bold = false;
                int italic = Convert.ToInt32(font.Italic);
                if (italic == -1 || italic == 1) s.Italic = true;
                else if (italic == 0) s.Italic = false;

                if (Convert.ToInt32(font.Fill.Visible) == -1)
                {
                    int fc = Convert.ToInt32(font.Fill.ForeColor.RGB);
                    if (fc >= 0 && fc <= 0xFFFFFF) s.TextColorHex = OleColorToHex(fc);
                }
            }
            catch { }

            try
            {
                int va = Convert.ToInt32(tf2.VerticalAnchor);
                if (va == 1) s.VerticalAlign = VerticalAlign.Top;
                else if (va == 3) s.VerticalAlign = VerticalAlign.Middle;
                else if (va == 4) s.VerticalAlign = VerticalAlign.Bottom;
            }
            catch { }

            try
            {
                dynamic pf = tr.ParagraphFormat;
                int ha = Convert.ToInt32(pf.Alignment);
                if (ha == 1) s.HorizontalAlign = HorizontalAlign.Left;
                else if (ha == 2) s.HorizontalAlign = HorizontalAlign.Center;
                else if (ha == 3) s.HorizontalAlign = HorizontalAlign.Right;

                float sb = Convert.ToSingle(pf.SpaceBefore);
                float sa = Convert.ToSingle(pf.SpaceAfter);
                if (sb >= 0f && sb < 200f) s.SpaceBeforePt = sb;
                if (sa >= 0f && sa < 200f) s.SpaceAfterPt = sa;
            }
            catch { }

            s.TopBorder = ReadPptBorder(cell, PpBorderTop);
            s.LeftBorder = ReadPptBorder(cell, PpBorderLeft);
            s.BottomBorder = ReadPptBorder(cell, PpBorderBottom);
            s.RightBorder = ReadPptBorder(cell, PpBorderRight);
            return s;
        }

        private static BorderRuleSpec ReadPptBorder(dynamic cell, int borderIdx)
        {
            try
            {
                dynamic edge = cell.Borders[borderIdx];
                if (edge == null) return new BorderRuleSpec();
                if (Convert.ToInt32(edge.Visible) == 0)
                {
                    return new BorderRuleSpec { Kind = BorderLineKind.None, WidthPt = 0f, IsExplicit = true };
                }

                float weight = 0.5f;
                try
                {
                    float w = Convert.ToSingle(edge.Weight);
                    if (w > 0f && w < 30f) weight = w;
                }
                catch { }

                BorderLineKind kind = BorderLineKind.Single;
                try
                {
                    int dash = Convert.ToInt32(edge.DashStyle);
                    if (dash > 1) kind = BorderLineKind.Dashed;
                }
                catch { }

                string colorHex = string.Empty;
                try
                {
                    int rgb = Convert.ToInt32(edge.ForeColor.RGB);
                    if (rgb >= 0 && rgb <= 0xFFFFFF) colorHex = OleColorToHex(rgb);
                }
                catch { }

                return new BorderRuleSpec { Kind = kind, WidthPt = weight, ColorHex = colorHex, IsExplicit = true };
            }
            catch
            {
                return new BorderRuleSpec();
            }
        }

        public static void ApplyPreset(dynamic tableShape, TableFormatPreset preset)
        {
            if (tableShape == null || preset == null) return;
            dynamic tbl = tableShape.Table;
            int rows = Convert.ToInt32(tbl.Rows.Count);
            int cols = Convert.ToInt32(tbl.Columns.Count);
            if (rows == 0 || cols == 0) return;

            TableApplyOptions opts = preset.Options ?? new TableApplyOptions();

            // Determine whether Total Row applies to Row N
            bool applyTotalRow = false;
            if (rows >= 3 && preset.HasDistinctTotalRow && preset.TotalRow != null && opts.TotalRowMode != TotalRowApplyMode.Never)
            {
                applyTotalRow = opts.TotalRowMode == TotalRowApplyMode.Always || DetectTargetTotalRow(tbl, rows, cols);
            }

            // Smart numeric column classification
            var rightAlignCols = new HashSet<int>();
            var bracketSpacingCols = new HashSet<int>();
            if (opts.SmartNumericAlignment && rows >= 2)
            {
                int dataEndRow = applyTotalRow && rows >= 3 ? rows - 1 : rows;
                for (int c = 1; c <= cols; c++)
                {
                    string header = string.Empty;
                    try { header = Convert.ToString(tbl.Cell(1, c).Shape.TextFrame2.TextRange.Text) ?? string.Empty; } catch { }
                    var vals = new List<string>();
                    for (int r = 2; r <= dataEndRow; r++)
                    {
                        try { vals.Add(Convert.ToString(tbl.Cell(r, c).Shape.TextFrame2.TextRange.Text) ?? string.Empty); } catch { }
                    }
                    if (NumericColumnAnalyzer.ClassifyColumn(c, header, vals).ShouldRightAlign)
                    {
                        rightAlignCols.Add(c);
                        var allVals = new List<string>(vals);
                        if (applyTotalRow && rows > dataEndRow)
                        {
                            try { allVals.Add(Convert.ToString(tbl.Cell(rows, c).Shape.TextFrame2.TextRange.Text) ?? string.Empty); } catch { }
                        }
                        if (NumericColumnAnalyzer.ColumnHasBracketedNegatives(allVals))
                        {
                            bracketSpacingCols.Add(c);
                        }
                    }
                }
            }

            float? padTopPt = null, padBotPt = null, padLeftPt = null, padRightPt = null;
            if (opts.ApplyPaddingAndSpacing && preset.Padding != null)
            {
                padTopPt = (float)GeometryHelpers.CmToPoints(Math.Max(0.0, preset.Padding.TopCm));
                padBotPt = (float)GeometryHelpers.CmToPoints(Math.Max(0.0, preset.Padding.BottomCm));
                padLeftPt = (float)GeometryHelpers.CmToPoints(Math.Max(0.0, preset.Padding.LeftCm));
                padRightPt = (float)GeometryHelpers.CmToPoints(Math.Max(0.0, preset.Padding.RightCm));
            }

            string defaultPresetFont = !string.IsNullOrWhiteSpace(preset.BodyOddRow?.FontName)
                ? preset.BodyOddRow.FontName
                : preset.HeaderRow?.FontName;
            float defaultPresetSize = preset.BodyOddRow?.FontSizePt ?? preset.HeaderRow?.FontSizePt ?? 0f;

            // Pass 1: Apply base table borders, padding, and cell styling (O(1) merged-cell dedup + cached base margins per column)
            var seenCells = new OKO.ComInterop.ComHelper.ComIdentitySet();
            var colBaseMargins = new Dictionary<int, float>();
            var deferredZoneBorders = new List<Tuple<object, TableZoneSpec>>();
            for (int r = 1; r <= rows; r++)
            {
                bool isHeader = r == 1;
                bool isTotal = !isHeader && applyTotalRow && r == rows;
                TableZoneSpec rowZone = isHeader
                    ? preset.HeaderRow
                    : isTotal
                        ? preset.TotalRow
                        : (preset.HasAlternatingRows && preset.BodyEvenRow != null && (r % 2 == 1))
                            ? preset.BodyEvenRow
                            : preset.BodyOddRow;

                for (int c = 1; c <= cols; c++)
                {
                    dynamic cell;
                    try { cell = tbl.Cell(r, c); }
                    catch { continue; }

                    if (!seenCells.Add((object)cell)) continue;

                    bool applyFirstCol = !isHeader && !isTotal && cols >= 2 && c == 1 &&
                        opts.ApplyFirstColumn && preset.HasDistinctFirstColumn && preset.FirstColumn != null;

                    // 1. Table-level edges for this cell position (zone-specific border overrides run in Pass 2 after all base borders!)
                    if (opts.ApplyBorders && preset.Borders != null)
                    {
                        ApplyPptBorder(cell, PpBorderTop, r == 1 ? preset.Borders.Top : preset.Borders.InsideH);
                        ApplyPptBorder(cell, PpBorderBottom, r == rows ? preset.Borders.Bottom : preset.Borders.InsideH);
                        ApplyPptBorder(cell, PpBorderLeft, c == 1 ? preset.Borders.Left : preset.Borders.InsideV);
                        ApplyPptBorder(cell, PpBorderRight, c == cols ? preset.Borders.Right : preset.Borders.InsideV);
                    }

                    // 2. Padding
                    if (padTopPt.HasValue)
                    {
                        try
                        {
                            dynamic tf2 = cell.Shape.TextFrame2;
                            tf2.MarginTop = padTopPt.Value;
                            tf2.MarginBottom = padBotPt.Value;
                            tf2.MarginLeft = padLeftPt.Value;
                            tf2.MarginRight = padRightPt.Value;
                        }
                        catch { }
                    }

                    // 3. Row zone + optional First Column overlay (borders deferred to Pass 2 so Row 2 / Col 2 cannot overwrite Header/FirstCol rules)
                    ApplyZoneToCell(cell, rowZone, opts, defaultPresetFont, defaultPresetSize, isOverlay: false, applyZoneBorders: false);
                    if (opts.ApplyBorders && rowZone != null) deferredZoneBorders.Add(Tuple.Create((object)cell, rowZone));
                    if (applyFirstCol)
                    {
                        ApplyZoneToCell(cell, preset.FirstColumn, opts, defaultPresetFont, defaultPresetSize, isOverlay: true, applyZoneBorders: false);
                        if (opts.ApplyBorders) deferredZoneBorders.Add(Tuple.Create((object)cell, preset.FirstColumn));
                    }

                    // 4. Smart numeric right-alignment + closing-bracket right spacing for columns with parenthesised negatives
                    if (opts.SmartNumericAlignment && rightAlignCols.Contains(c) && !(rowZone?.HorizontalAlign.HasValue ?? false))
                    {
                        try
                        {
                            dynamic tf2 = cell.Shape.TextFrame2;
                            dynamic tr = tf2.TextRange;
                            SetRangeAlignmentFast(tr, 3); // msoAlignRight
                            if (bracketSpacingCols.Contains(c))
                            {
                                string cText = string.Empty;
                                try { cText = Convert.ToString(tr.Text) ?? string.Empty; } catch { }
                                float baseRight;
                                if (padRightPt.HasValue)
                                {
                                    baseRight = padRightPt.Value;
                                }
                                else if (!colBaseMargins.TryGetValue(c, out baseRight))
                                {
                                    baseRight = ReadPptBaseRightMargin(tbl, rows, c);
                                    colBaseMargins[c] = baseRight;
                                }
                                if (NumericColumnAnalyzer.IsBracketedNegative(cText))
                                {
                                    tf2.MarginRight = baseRight;
                                }
                                else
                                {
                                    float fs = ReadPptCellFontSizePt(tr, defaultPresetSize);
                                    tf2.MarginRight = baseRight + NumericColumnAnalyzer.ComputeBracketRightIndentPt(fs);
                                }
                            }
                        }
                        catch { }
                    }
                }
            }

            // Pass 2: Apply zone-specific border overrides AFTER all base table borders so shared borders (HeaderRow.Bottom / TotalRow.Top / FirstCol.Right) are preserved!
            foreach (var zb in deferredZoneBorders)
            {
                dynamic cell = zb.Item1;
                TableZoneSpec zone = zb.Item2;
                if (zone.TopBorder != null && zone.TopBorder.IsExplicit) ApplyPptBorder(cell, PpBorderTop, zone.TopBorder);
                if (zone.BottomBorder != null && zone.BottomBorder.IsExplicit) ApplyPptBorder(cell, PpBorderBottom, zone.BottomBorder);
                if (zone.LeftBorder != null && zone.LeftBorder.IsExplicit) ApplyPptBorder(cell, PpBorderLeft, zone.LeftBorder);
                if (zone.RightBorder != null && zone.RightBorder.IsExplicit) ApplyPptBorder(cell, PpBorderRight, zone.RightBorder);
            }
        }

        /// <summary>
        /// Aligns a PowerPoint table using Excel's financial table convention:
        /// Column 1 Left, remaining columns Right (or Last column Left when <paramref name="lastColumnLeft"/> is true),
        /// top vertical anchor, and idempotent closing-bracket MarginRight spacing when columns contain parenthesised negatives.
        /// </summary>
        public static void ApplyColumnAlignmentPattern(dynamic tableShape, bool lastColumnLeft)
        {
            if (tableShape == null) return;
            dynamic tbl = tableShape.Table;
            int rows = Convert.ToInt32(tbl.Rows.Count);
            int cols = Convert.ToInt32(tbl.Columns.Count);
            if (rows == 0 || cols == 0) return;

            // Pre-scan cells once with O(1) merged-cell dedup so multi-column banner merges don't poison right-aligned columns!
            var bracketCols = new HashSet<int>();
            var colBaseMargins = new Dictionary<int, float>();
            var seenForScan = new OKO.ComInterop.ComHelper.ComIdentitySet();
            var colValues = new Dictionary<int, List<string>>();
            for (int r = 1; r <= rows; r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    dynamic cell;
                    try { cell = tbl.Cell(r, c); } catch { continue; }
                    if (!seenForScan.Add((object)cell)) continue;
                    bool isLeft = (c == 1) || (lastColumnLeft && cols > 1 && c == cols);
                    if (isLeft) continue;
                    if (!colValues.TryGetValue(c, out var list))
                    {
                        list = new List<string>();
                        colValues[c] = list;
                    }
                    try { list.Add(Convert.ToString(cell.Shape.TextFrame2.TextRange.Text) ?? string.Empty); } catch { }
                }
            }
            foreach (var kv in colValues)
            {
                if (NumericColumnAnalyzer.ColumnHasBracketedNegatives(kv.Value))
                {
                    bracketCols.Add(kv.Key);
                    colBaseMargins[kv.Key] = ReadPptBaseRightMargin(tbl, rows, kv.Key);
                }
            }

            var seen = new OKO.ComInterop.ComHelper.ComIdentitySet();
            for (int r = 1; r <= rows; r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    dynamic cell;
                    try { cell = tbl.Cell(r, c); } catch { continue; }
                    if (!seen.Add((object)cell)) continue;

                    bool isLeft = (c == 1) || (lastColumnLeft && cols > 1 && c == cols);
                    int msoAlign = isLeft ? 1 : 3; // msoAlignLeft / msoAlignRight
                    try
                    {
                        dynamic tf2 = cell.Shape.TextFrame2;
                        tf2.VerticalAnchor = 1; // msoAnchorTop
                        dynamic tr = tf2.TextRange;
                        SetRangeAlignmentFast(tr, msoAlign);
                        if (!isLeft && bracketCols.Contains(c))
                        {
                            string cText = string.Empty;
                            try { cText = Convert.ToString(tr.Text) ?? string.Empty; } catch { }
                            float baseRight = colBaseMargins[c];
                            if (NumericColumnAnalyzer.IsBracketedNegative(cText))
                            {
                                tf2.MarginRight = baseRight;
                            }
                            else
                            {
                                float fs = ReadPptCellFontSizePt(tr, 10f);
                                tf2.MarginRight = baseRight + NumericColumnAnalyzer.ComputeBracketRightIndentPt(fs);
                            }
                        }
                    }
                    catch { }
                }
            }
        }

        private static void SetRangeAlignmentFast(dynamic tr, int msoAlign)
        {
            try
            {
                tr.ParagraphFormat.Alignment = msoAlign;
                return;
            }
            catch { }
            int pCount = Convert.ToInt32(tr.Paragraphs.Count);
            for (int p = 1; p <= pCount; p++)
            {
                tr.Paragraphs[p].ParagraphFormat.Alignment = msoAlign;
            }
        }

        private static float ReadPptBaseRightMargin(dynamic tbl, int rows, int col)
        {
            float minBracketMargin = float.MaxValue;
            float minAnyMargin = float.MaxValue;
            for (int r = 1; r <= rows; r++)
            {
                try
                {
                    dynamic tf2 = tbl.Cell(r, col).Shape.TextFrame2;
                    float mr = Convert.ToSingle(tf2.MarginRight);
                    if (mr >= 0f && mr < minAnyMargin) minAnyMargin = mr;
                    string txt = Convert.ToString(tf2.TextRange.Text) ?? string.Empty;
                    if (NumericColumnAnalyzer.IsBracketedNegative(txt) && mr >= 0f && mr < minBracketMargin)
                    {
                        minBracketMargin = mr;
                    }
                }
                catch { }
            }
            if (minBracketMargin < float.MaxValue) return minBracketMargin;
            return minAnyMargin < float.MaxValue ? minAnyMargin : 0f;
        }

        private static float ReadPptCellFontSizePt(dynamic tr, float fallbackPt)
        {
            try
            {
                float fs = Convert.ToSingle(tr.Font.Size);
                if (fs > 1f && fs < 200f) return fs;
            }
            catch { }
            return fallbackPt > 1f && fallbackPt < 200f ? fallbackPt : 10f;
        }

        private static void ApplyZoneToCell(
            dynamic cell,
            TableZoneSpec zone,
            TableApplyOptions opts,
            string defaultPresetFont,
            float defaultPresetSize,
            bool isOverlay,
            bool applyZoneBorders = true)
        {
            dynamic shp = cell.Shape;
            dynamic tf2 = shp.TextFrame2;
            dynamic tr = tf2.TextRange;

            if (opts.ApplyShading && zone != null)
            {
                try
                {
                    if (!string.IsNullOrWhiteSpace(zone.FillHex) && ColorPalette.TryParseHex(zone.FillHex, out Color fillColor))
                    {
                        shp.Fill.Visible = -1;
                        shp.Fill.Solid();
                        shp.Fill.ForeColor.RGB = ColorPalette.ToOleColor(fillColor);
                    }
                    else if (zone.ClearFill || (!isOverlay && string.IsNullOrWhiteSpace(zone.FillHex)))
                    {
                        shp.Fill.Visible = 0;
                    }
                }
                catch { }
            }

            if (applyZoneBorders && opts.ApplyBorders && zone != null)
            {
                if (zone.TopBorder != null && zone.TopBorder.IsExplicit) ApplyPptBorder(cell, PpBorderTop, zone.TopBorder);
                if (zone.BottomBorder != null && zone.BottomBorder.IsExplicit) ApplyPptBorder(cell, PpBorderBottom, zone.BottomBorder);
                if (zone.LeftBorder != null && zone.LeftBorder.IsExplicit) ApplyPptBorder(cell, PpBorderLeft, zone.LeftBorder);
                if (zone.RightBorder != null && zone.RightBorder.IsExplicit) ApplyPptBorder(cell, PpBorderRight, zone.RightBorder);
            }

            if (opts.ApplyPaddingAndSpacing && !isOverlay && (zone?.SpaceBeforePt.HasValue == true || zone?.SpaceAfterPt.HasValue == true))
            {
                float spBefore = zone?.SpaceBeforePt ?? 0f;
                float spAfter = zone?.SpaceAfterPt ?? 0f;
                try
                {
                    int pCount = Convert.ToInt32(tr.Paragraphs.Count);
                    for (int i = 1; i <= pCount; i++)
                    {
                        dynamic pf = tr.Paragraphs[i].ParagraphFormat;
                        try { pf.LineRuleBefore = 0; } catch { } // msoFalse = points
                        try { pf.LineRuleAfter = 0; } catch { }  // msoFalse = points
                        try { pf.LineRuleWithin = -1; } catch { } // msoTrue = lines (never crush exact spacing to 1pt!)
                        pf.SpaceBefore = spBefore;
                        pf.SpaceAfter = spAfter;
                    }
                }
                catch { }
            }

            if (opts.ApplyFontFamily)
            {
                string font = !string.IsNullOrWhiteSpace(zone?.FontName) ? zone.FontName : defaultPresetFont;
                if (!string.IsNullOrWhiteSpace(font))
                {
                    try { tr.Font.Name = font; } catch { }
                }
            }

            if (opts.ApplyFontSize)
            {
                float size = zone?.FontSizePt ?? defaultPresetSize;
                if (size > 0f)
                {
                    try { tr.Font.Size = size; } catch { }
                }
            }

            if (opts.ApplyTextStyle && zone != null)
            {
                if (zone.Bold.HasValue)
                {
                    try { tr.Font.Bold = zone.Bold.Value ? -1 : 0; } catch { }
                }
                if (zone.Italic.HasValue)
                {
                    try { tr.Font.Italic = zone.Italic.Value ? -1 : 0; } catch { }
                }
                if (!string.IsNullOrWhiteSpace(zone.TextColorHex) && ColorPalette.TryParseHex(zone.TextColorHex, out Color textColor))
                {
                    try
                    {
                        tr.Font.Fill.Visible = -1;
                        tr.Font.Fill.Solid();
                        tr.Font.Fill.ForeColor.RGB = ColorPalette.ToOleColor(textColor);
                    }
                    catch { }
                }
            }

            if (zone != null)
            {
                if (zone.HorizontalAlign.HasValue)
                {
                    int pptH = zone.HorizontalAlign.Value == HorizontalAlign.Left ? 1
                             : zone.HorizontalAlign.Value == HorizontalAlign.Center ? 2 : 3;
                    try
                    {
                        SetRangeAlignmentFast(tr, pptH);
                    }
                    catch { }
                }
                if (zone.VerticalAlign.HasValue)
                {
                    int pptV = zone.VerticalAlign.Value == VerticalAlign.Top ? 1
                             : zone.VerticalAlign.Value == VerticalAlign.Middle ? 3 : 4;
                    try { tf2.VerticalAnchor = pptV; } catch { }
                }
            }
        }

        private static bool DetectTargetTotalRow(dynamic tbl, int rows, int cols)
        {
            var texts = new List<string>();
            int boldCells = 0;
            int textCells = 0;
            for (int c = 1; c <= cols; c++)
            {
                try
                {
                    dynamic cell = tbl.Cell(rows, c);
                    string txt = Convert.ToString(cell.Shape.TextFrame2.TextRange.Text) ?? string.Empty;
                    texts.Add(txt);
                    if (txt.Trim().Length > 0)
                    {
                        textCells++;
                        if (Convert.ToInt32(cell.Shape.TextFrame2.TextRange.Font.Bold) == -1) boldCells++;
                    }
                }
                catch { }
            }
            bool alreadyBold = textCells > 0 && boldCells * 2 >= textCells;
            return TableZoneAnalyzer.LooksLikeTargetTotalRow(texts, alreadyBold);
        }

        private static void ApplyPptBorder(dynamic cell, int borderIdx, BorderRuleSpec rule)
        {
            if (rule == null || !rule.IsExplicit) return;
            try
            {
                dynamic edge = cell.Borders[borderIdx];
                if (edge == null) return;
                if (rule.Kind == BorderLineKind.None)
                {
                    edge.Visible = 0;
                    return;
                }
                edge.Visible = -1;
                // PowerPoint cell borders lack a double-line COM enum; map Double to crisp 1.5pt+ solid rule
                float weight = rule.Kind == BorderLineKind.Double
                    ? Math.Max(1.5f, rule.WidthPt * 2f)
                    : Math.Max(0.25f, rule.WidthPt);
                edge.Weight = weight;
                try { edge.DashStyle = rule.Kind == BorderLineKind.Dashed ? 4 : 1; } catch { }

                if (!string.IsNullOrWhiteSpace(rule.ColorHex) && ColorPalette.TryParseHex(rule.ColorHex, out Color col))
                {
                    edge.ForeColor.RGB = ColorPalette.ToOleColor(col);
                }
            }
            catch { }
        }

        private static BorderRuleSpec DominantBorder(List<BorderRuleSpec> edges)
        {
            var valid = new List<BorderRuleSpec>();
            foreach (var b in edges)
            {
                if (b != null && b.IsExplicit) valid.Add(b);
            }
            if (valid.Count == 0) return new BorderRuleSpec();
            BorderRuleSpec best = valid[0];
            int bestCount = 0;
            for (int i = 0; i < valid.Count; i++)
            {
                int count = 0;
                for (int j = 0; j < valid.Count; j++)
                {
                    if (BorderRuleSpec.VisuallyEqual(valid[i], valid[j])) count++;
                }
                if (count > bestCount)
                {
                    bestCount = count;
                    best = valid[i];
                }
            }
            return best.Clone();
        }

        private static string OleColorToHex(int oleColor)
        {
            int r = oleColor & 0xFF;
            int g = (oleColor >> 8) & 0xFF;
            int b = (oleColor >> 16) & 0xFF;
            return $"#{r:X2}{g:X2}{b:X2}";
        }

        // ---- Single-cell colour sniffing & pasting ----

        /// <summary>
        /// Resolves strictly the actively selected table cell(s) from a PowerPoint Selection.
        /// Returns false when selection is outside a table or only the outer whole-table border is selected
        /// (so cell-level painting never unexpectedly repaints an entire table).
        /// </summary>
        public static bool TryResolveActiveTableCells(object selObj, out List<dynamic> cells, out string cellKey)
        {
            dynamic sel = selObj;
            cells = new List<dynamic>();
            cellKey = string.Empty;
            if (sel == null) return false;

            int selType;
            try { selType = Convert.ToInt32(sel.Type); }
            catch { return false; }

            // Only ppSelectionShapes (2) or ppSelectionText (3) can target table cells
            if (selType != 2 && selType != 3) return false;

            dynamic sr = null;
            try
            {
                bool hasChild = false;
                try { hasChild = Convert.ToBoolean(sel.HasChildShapeRange); } catch { }
                sr = hasChild ? sel.ChildShapeRange : sel.ShapeRange;
            }
            catch { }
            if (sr == null) return false;

            int srCount = 0;
            try { srCount = Convert.ToInt32(sr.Count); } catch { }
            if (srCount != 1) return false;

            dynamic shp;
            try { shp = sr[1]; } catch { return false; }
            if (shp == null) return false;

            bool isTable = false;
            try { isTable = Convert.ToInt32(shp.HasTable) == -1; } catch { }
            if (!isTable) return false;

            dynamic tbl;
            int rows, cols;
            try
            {
                tbl = shp.Table;
                rows = Convert.ToInt32(tbl.Rows.Count);
                cols = Convert.ToInt32(tbl.Columns.Count);
            }
            catch { return false; }

            var coords = new List<string>();
            var seen = new OKO.ComInterop.ComHelper.ComIdentitySet();

            for (int r = 1; r <= rows; r++)
            {
                for (int c = 1; c <= cols; c++)
                {
                    try
                    {
                        dynamic cell = tbl.Cell(r, c);
                        bool isSel = false;
                        try { isSel = Convert.ToBoolean(cell.Selected); } catch { }
                        if (!isSel) continue;

                        if (!seen.Add((object)cell)) continue;
                        cells.Add(cell);
                        coords.Add($"R{r}C{c}");
                    }
                    catch { }
                }
            }

            // Fallback while editing text inside a cell when PowerPoint has not set cell.Selected
            if (cells.Count == 0 && selType == 3)
            {
                try
                {
                    dynamic parentShape = sel.TextRange2.Parent.Parent;
                    int parentId = Convert.ToInt32(parentShape.Id);
                    for (int r = 1; r <= rows && cells.Count == 0; r++)
                    {
                        for (int c = 1; c <= cols; c++)
                        {
                            try
                            {
                                dynamic cell = tbl.Cell(r, c);
                                if (Convert.ToInt32(cell.Shape.Id) == parentId)
                                {
                                    cells.Add(cell);
                                    coords.Add($"R{r}C{c}");
                                    break;
                                }
                            }
                            catch { }
                        }
                    }
                }
                catch { }
            }

            if (cells.Count == 0) return false;

            int slideId = 0;
            int shapeId = 0;
            try { slideId = Convert.ToInt32(shp.Parent.SlideID); } catch { }
            try { shapeId = Convert.ToInt32(shp.Id); } catch { }

            cellKey = $"ppt:{slideId}:{shapeId}:{string.Join(",", coords)}";
            return true;
        }

        public static bool TrySniffActiveCellColors(
            object selObj,
            CellColorPaintMode mode,
            out SniffedCellColors sniffed,
            out string errorMessage)
        {
            sniffed = null;
            errorMessage = null;

            if (!TryResolveActiveTableCells(selObj, out List<dynamic> cells, out string cellKey))
            {
                errorMessage = "Click inside a specific table cell first.";
                return false;
            }

            dynamic firstCell = cells[0];
            dynamic shp = firstCell.Shape;

            bool hasFill = false;
            int fillOle = 0;
            try
            {
                if (Convert.ToInt32(shp.Fill.Visible) == -1)
                {
                    int rgb = Convert.ToInt32(shp.Fill.ForeColor.RGB);
                    if (rgb >= 0 && rgb <= 0xFFFFFF)
                    {
                        hasFill = true;
                        fillOle = rgb;
                    }
                }
            }
            catch { }

            bool hasText = false;
            int textOle = 0;
            if (mode == CellColorPaintMode.FillAndText)
            {
                hasText = TryReadPowerPointCellTextColor(shp, out textOle);
            }

            sniffed = new SniffedCellColors
            {
                Mode = mode,
                HasFill = hasFill,
                FillOleColor = fillOle,
                HasTextColor = mode == CellColorPaintMode.FillAndText && hasText,
                TextOleColor = mode == CellColorPaintMode.FillAndText ? textOle : 0,
                SourceCellKey = cellKey
            };
            return true;
        }

        public static int ApplyCellColorsToSelection(object selObj, SniffedCellColors colors)
        {
            if (selObj == null || colors == null) return 0;
            if (!TryResolveActiveTableCells(selObj, out List<dynamic> cells, out _)) return 0;

            int painted = 0;
            foreach (dynamic cell in cells)
            {
                try
                {
                    dynamic shp = cell.Shape;
                    if (colors.HasFill)
                    {
                        shp.Fill.Visible = -1;
                        shp.Fill.Solid();
                        shp.Fill.ForeColor.RGB = colors.FillOleColor;
                    }
                    else
                    {
                        shp.Fill.Visible = 0;
                    }

                    if (colors.ApplyText)
                    {
                        dynamic tr = shp.TextFrame2.TextRange;
                        if (colors.HasTextColor)
                        {
                            tr.Font.Fill.Visible = -1;
                            tr.Font.Fill.Solid();
                            tr.Font.Fill.ForeColor.RGB = colors.TextOleColor;
                        }
                        else
                        {
                            try
                            {
                                tr.Font.Fill.Visible = -1;
                                tr.Font.Fill.Solid();
                                tr.Font.Fill.ForeColor.ObjectThemeColor = 13; // msoThemeColorText1
                            }
                            catch { }
                        }
                    }

                    painted++;
                }
                catch { }
            }
            return painted;
        }

        private static bool TryReadPowerPointCellTextColor(dynamic cellShape, out int oleColor)
        {
            oleColor = 0;
            try
            {
                dynamic tr = cellShape.TextFrame2.TextRange;
                int vis = Convert.ToInt32(tr.Font.Fill.Visible);
                if (vis == -1)
                {
                    int rgb = Convert.ToInt32(tr.Font.Fill.ForeColor.RGB);
                    if (rgb >= 0 && rgb <= 0xFFFFFF)
                    {
                        oleColor = rgb;
                        return true;
                    }
                }
                else if (vis == -2) // msoTriStateMixed -> sample first run
                {
                    try
                    {
                        dynamic run1 = tr.Runs[1];
                        if (Convert.ToInt32(run1.Font.Fill.Visible) == -1)
                        {
                            int rgb = Convert.ToInt32(run1.Font.Fill.ForeColor.RGB);
                            if (rgb >= 0 && rgb <= 0xFFFFFF)
                            {
                                oleColor = rgb;
                                return true;
                            }
                        }
                    }
                    catch { }
                }
            }
            catch { }

            try
            {
                int legacyRgb = Convert.ToInt32(cellShape.TextFrame.TextRange.Font.Color.RGB);
                if (legacyRgb >= 0 && legacyRgb <= 0xFFFFFF)
                {
                    oleColor = legacyRgb;
                    return true;
                }
            }
            catch { }

            return false;
        }
    }
}
