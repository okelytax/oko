using System;
using System.Collections.Generic;
using System.Drawing;
using System.Security;
using System.Text;
using OKO.Core;
using OKO.Core.Outlook;

namespace OKO.ComInterop
{
    /// <summary>
    /// Shared late-bound Word / Classic Outlook WordEditor table sniffer, applier, and dynamic Ribbon menu builder.
    /// Zero PIA, zero .dotm template dependencies, safe against merged cells and invalid COM values.
    /// </summary>
    public static class WordTableFormatBridge
    {
        // Word WdBorderType constants
        private const int WdBorderTop = -1;
        private const int WdBorderLeft = -2;
        private const int WdBorderBottom = -3;
        private const int WdBorderRight = -4;
        private const int WdBorderHorizontal = -5;
        private const int WdBorderVertical = -6;

        // Word WdLineStyle constants
        private const int WdLineStyleNone = 0;
        private const int WdLineStyleSingle = 1;
        private const int WdLineStyleDashSmallGap = 4;
        private const int WdLineStyleDouble = 7;

        // Valid Word WdLineWidth enum values (in eighths of a point)
        private static readonly int[] ValidWordWidths = { 2, 4, 6, 8, 12, 18, 24, 36, 48 };

        public static TableFormatPreset SniffTable(
            dynamic tbl,
            TableHostKind sourceHost,
            TableCaptureMode captureMode = TableCaptureMode.EffectiveApplied,
            string presetName = null)
        {
            if (tbl == null) throw new ArgumentNullException(nameof(tbl));

            bool? liveAutoFit = null;
            try { liveAutoFit = Convert.ToBoolean(tbl.AllowAutoFit); } catch { }

            TablePaddingSpec livePadding = null;
            try
            {
                double top = GeometryHelpers.PointsToCm(Convert.ToDouble(tbl.TopPadding));
                double bottom = GeometryHelpers.PointsToCm(Convert.ToDouble(tbl.BottomPadding));
                double left = GeometryHelpers.PointsToCm(Convert.ToDouble(tbl.LeftPadding));
                double right = GeometryHelpers.PointsToCm(Convert.ToDouble(tbl.RightPadding));
                if (top >= 0 && top < 50 && bottom >= 0 && bottom < 50 && left >= 0 && left < 50 && right >= 0 && right < 50)
                {
                    livePadding = new TablePaddingSpec
                    {
                        TopCm = Math.Round(top, 3),
                        BottomCm = Math.Round(bottom, 3),
                        LeftCm = Math.Round(left, 3),
                        RightCm = Math.Round(right, 3)
                    };
                }
            }
            catch { }

            bool? liveRepeatHeader = null;
            try { liveRepeatHeader = Convert.ToInt32(tbl.Rows[1].HeadingFormat) != 0; } catch { }

            string wordOpenXml = null;
            try { wordOpenXml = Convert.ToString(tbl.Range.WordOpenXML); } catch { }

            if (!string.IsNullOrWhiteSpace(wordOpenXml) && wordOpenXml.IndexOf("<w:tbl", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                try
                {
                    return WordOpenXmlTableSniffer.SniffFromWordOpenXml(
                        wordOpenXml,
                        sourceHost,
                        captureMode,
                        presetName,
                        liveAutoFit,
                        livePadding,
                        liveRepeatHeader);
                }
                catch
                {
                    // Fall through cleanly to live COM cell sampling
                }
            }

            return SniffFromLiveCom(tbl, sourceHost, captureMode, presetName, liveAutoFit, livePadding, liveRepeatHeader);
        }

        private static TableFormatPreset SniffFromLiveCom(
            dynamic tbl,
            TableHostKind sourceHost,
            TableCaptureMode captureMode,
            string presetName,
            bool? liveAutoFit,
            TablePaddingSpec livePadding,
            bool? liveRepeatHeader)
        {
            int rowCount = 0;
            int colCount = 0;
            try { rowCount = Convert.ToInt32(tbl.Rows.Count); } catch { }
            try { colCount = Convert.ToInt32(tbl.Columns.Count); } catch { }

            var borders = new TableBordersSpec
            {
                Top = ReadComBorder(tbl, WdBorderTop),
                Bottom = ReadComBorder(tbl, WdBorderBottom),
                Left = ReadComBorder(tbl, WdBorderLeft),
                Right = ReadComBorder(tbl, WdBorderRight),
                InsideH = ReadComBorder(tbl, WdBorderHorizontal),
                InsideV = ReadComBorder(tbl, WdBorderVertical)
            };

            var cells = new List<SampledCellStyle>();
            int tblNesting = ReadTableNestingLevel(tbl);
            bool usedRangeCells = false;
            try
            {
                dynamic allCells = tbl.Range.Cells;
                if (allCells != null)
                {
                    foreach (dynamic cell in allCells)
                    {
                        if (ReadCellNestingLevel(cell, tblNesting) != tblNesting) continue;
                        int rIdx = 1, colIdx = 1;
                        try { rIdx = Convert.ToInt32(cell.RowIndex); } catch { }
                        try { colIdx = Convert.ToInt32(cell.ColumnIndex); } catch { }
                        cells.Add(SampleLiveComCell(cell, rIdx, colIdx));
                    }
                    usedRangeCells = cells.Count > 0;
                }
            }
            catch { }

            if (!usedRangeCells)
            {
                for (int r = 1; r <= rowCount; r++)
                {
                    try
                    {
                        dynamic row = tbl.Rows[r];
                        int cFallback = 0;
                        foreach (dynamic cell in row.Cells)
                        {
                            cFallback++;
                            int colIdx = cFallback;
                            try { colIdx = Convert.ToInt32(cell.ColumnIndex); } catch { }
                            cells.Add(SampleLiveComCell(cell, r, colIdx));
                        }
                    }
                    catch { }
                }
            }

            bool styleLastRow = false;
            bool styleFirstCol = false;
            try { styleLastRow = Convert.ToBoolean(tbl.ApplyStyleLastRow); } catch { }
            try { styleFirstCol = Convert.ToBoolean(tbl.ApplyStyleFirstColumn); } catch { }

            var grid = new SampledTableGrid
            {
                RowCount = rowCount,
                ColCount = colCount,
                SourceHost = sourceHost,
                CaptureMode = captureMode,
                TableBorders = borders,
                Padding = livePadding,
                AllowAutoFit = liveAutoFit,
                RepeatHeaderRow = liveRepeatHeader,
                StyleFlagLastRow = styleLastRow,
                StyleFlagFirstColumn = styleFirstCol,
                Cells = cells
            };
            return TableZoneAnalyzer.BuildPreset(grid, presetName);
        }

        private static SampledCellStyle SampleLiveComCell(dynamic cell, int row, int col)
        {
            var s = new SampledCellStyle { Row = row, Col = col };
            try { s.Text = Convert.ToString(cell.Range.Text) ?? string.Empty; } catch { }

            try
            {
                int bg = Convert.ToInt32(cell.Shading.BackgroundPatternColor);
                if (bg >= 0 && bg <= 0xFFFFFF && bg != 9999999) // guard wdUndefined (9999999 == 0x98967F)
                {
                    s.FillHex = OleColorToHex(bg);
                }
                else if (bg == -16777216) // wdColorAutomatic
                {
                    s.HasExplicitNoFill = true;
                }
            }
            catch { }

            try
            {
                int bold = Convert.ToInt32(cell.Range.Font.Bold);
                if (bold == -1 || bold == 1) s.Bold = true;
                else if (bold == 0) s.Bold = false;
            }
            catch { }

            try
            {
                int italic = Convert.ToInt32(cell.Range.Font.Italic);
                if (italic == -1 || italic == 1) s.Italic = true;
                else if (italic == 0) s.Italic = false;
            }
            catch { }

            try
            {
                int fc = Convert.ToInt32(cell.Range.Font.Color);
                if (fc >= 0 && fc <= 0xFFFFFF && fc != 9999999) s.TextColorHex = OleColorToHex(fc);
            }
            catch { }

            try
            {
                string fn = Convert.ToString(cell.Range.Font.Name);
                if (!string.IsNullOrWhiteSpace(fn)) s.FontName = fn;
            }
            catch { }

            try
            {
                float fs = Convert.ToSingle(cell.Range.Font.Size);
                if (fs > 1f && fs < 200f) s.FontSizePt = fs;
            }
            catch { }

            try
            {
                int v = Convert.ToInt32(cell.VerticalAlignment);
                if (v == 0) s.VerticalAlign = VerticalAlign.Top;
                else if (v == 1) s.VerticalAlign = VerticalAlign.Middle;
                else if (v == 3) s.VerticalAlign = VerticalAlign.Bottom;
            }
            catch { }

            try
            {
                int h = Convert.ToInt32(cell.Range.ParagraphFormat.Alignment);
                if (h == 0) s.HorizontalAlign = HorizontalAlign.Left;
                else if (h == 1) s.HorizontalAlign = HorizontalAlign.Center;
                else if (h == 2) s.HorizontalAlign = HorizontalAlign.Right;
            }
            catch { }

            s.TopBorder = ReadComBorder(cell, WdBorderTop);
            s.BottomBorder = ReadComBorder(cell, WdBorderBottom);
            s.LeftBorder = ReadComBorder(cell, WdBorderLeft);
            s.RightBorder = ReadComBorder(cell, WdBorderRight);
            return s;
        }

        private static BorderRuleSpec ReadComBorder(dynamic owner, int borderIndex)
        {
            try
            {
                dynamic b = owner.Borders[borderIndex];
                if (b == null) return new BorderRuleSpec();
                int ls = Convert.ToInt32(b.LineStyle);
                if (ls == 9999999) return new BorderRuleSpec(); // wdUndefined
                if (ls == WdLineStyleNone)
                {
                    return new BorderRuleSpec { Kind = BorderLineKind.None, WidthPt = 0f, IsExplicit = true };
                }

                BorderLineKind kind = ls == WdLineStyleDouble
                    ? BorderLineKind.Double
                    : (ls == 2 || ls == 3 || ls == 4 || ls == 5 || ls == 6) ? BorderLineKind.Dashed : BorderLineKind.Single;

                float widthPt = 0.5f;
                try
                {
                    int lw = Convert.ToInt32(b.LineWidth);
                    if (lw > 0 && lw < 100) widthPt = lw / 8f;
                }
                catch { }

                string colorHex = string.Empty;
                try
                {
                    int col = Convert.ToInt32(b.Color);
                    if (col >= 0 && col <= 0xFFFFFF && col != 9999999) colorHex = OleColorToHex(col);
                }
                catch { }

                return new BorderRuleSpec { Kind = kind, WidthPt = widthPt, ColorHex = colorHex, IsExplicit = true };
            }
            catch
            {
                return new BorderRuleSpec();
            }
        }

        public static void ApplyPreset(
            dynamic tbl,
            TableFormatPreset preset,
            string fallbackFontFamily = null,
            float fallbackFontSizePt = 0f)
        {
            if (tbl == null || preset == null) return;

            int rowCount = Convert.ToInt32(tbl.Rows.Count);
            int colCount = Convert.ToInt32(tbl.Columns.Count);
            if (rowCount == 0 || colCount == 0) return;

            TableApplyOptions opts = preset.Options ?? new TableApplyOptions();

            // 1. Layout flags
            if (opts.ApplyLayoutFlags)
            {
                if (preset.AllowAutoFit.HasValue)
                {
                    try { tbl.AllowAutoFit = preset.AllowAutoFit.Value; } catch { }
                }
                if (preset.RepeatHeaderRow.HasValue)
                {
                    try { tbl.Rows[1].HeadingFormat = preset.RepeatHeaderRow.Value ? -1 : 0; } catch { }
                }
            }

            // 2. Table-level cell padding
            float? padTopPt = null, padBottomPt = null, padLeftPt = null, padRightPt = null;
            if (opts.ApplyPaddingAndSpacing && preset.Padding != null)
            {
                padTopPt = (float)GeometryHelpers.CmToPoints(Math.Max(0.0, preset.Padding.TopCm));
                padBottomPt = (float)GeometryHelpers.CmToPoints(Math.Max(0.0, preset.Padding.BottomCm));
                padLeftPt = (float)GeometryHelpers.CmToPoints(Math.Max(0.0, preset.Padding.LeftCm));
                padRightPt = (float)GeometryHelpers.CmToPoints(Math.Max(0.0, preset.Padding.RightCm));
                try
                {
                    tbl.TopPadding = padTopPt.Value;
                    tbl.BottomPadding = padBottomPt.Value;
                    tbl.LeftPadding = padLeftPt.Value;
                    tbl.RightPadding = padRightPt.Value;
                }
                catch { }
            }

            // 3. Table-level borders
            if (opts.ApplyBorders && preset.Borders != null)
            {
                ApplyComBorder(tbl, WdBorderTop, preset.Borders.Top);
                ApplyComBorder(tbl, WdBorderBottom, preset.Borders.Bottom);
                ApplyComBorder(tbl, WdBorderLeft, preset.Borders.Left);
                ApplyComBorder(tbl, WdBorderRight, preset.Borders.Right);
                ApplyComBorder(tbl, WdBorderHorizontal, preset.Borders.InsideH);
                ApplyComBorder(tbl, WdBorderVertical, preset.Borders.InsideV);
            }

            // Collect direct-level cells ONCE (filtering out nested child-table cells by NestingLevel)
            // and capture text in one pass to eliminate O(R^2 * C) tbl.Cell(r, c) COM round-trips!
            int tblNesting = ReadTableNestingLevel(tbl);
            var targetCells = new List<Tuple<int, int, object, string>>();
            var rowCellCounts = new Dictionary<int, int>();
            try
            {
                dynamic allCells = tbl.Range.Cells;
                if (allCells != null)
                {
                    foreach (dynamic cell in allCells)
                    {
                        if (ReadCellNestingLevel(cell, tblNesting) != tblNesting) continue;
                        int rIdx = 1, colIdx = 1;
                        try { rIdx = Convert.ToInt32(cell.RowIndex); } catch { }
                        try { colIdx = Convert.ToInt32(cell.ColumnIndex); } catch { }
                        string txt = string.Empty;
                        if (opts.SmartNumericAlignment || (rowCount >= 3 && rIdx == rowCount))
                        {
                            try { txt = Convert.ToString(cell.Range.Text) ?? string.Empty; } catch { }
                        }
                        targetCells.Add(Tuple.Create(rIdx, colIdx, (object)cell, txt));
                        rowCellCounts[rIdx] = rowCellCounts.TryGetValue(rIdx, out int rc) ? rc + 1 : 1;
                    }
                }
            }
            catch { }

            if (targetCells.Count == 0)
            {
                for (int rIdx = 1; rIdx <= rowCount; rIdx++)
                {
                    try
                    {
                        dynamic row = tbl.Rows[rIdx];
                        int cFallback = 0;
                        foreach (dynamic cell in row.Cells)
                        {
                            cFallback++;
                            int colIdx = cFallback;
                            try { colIdx = Convert.ToInt32(cell.ColumnIndex); } catch { }
                            string txt = string.Empty;
                            if (opts.SmartNumericAlignment || (rowCount >= 3 && rIdx == rowCount))
                            {
                                try { txt = Convert.ToString(cell.Range.Text) ?? string.Empty; } catch { }
                            }
                            targetCells.Add(Tuple.Create(rIdx, colIdx, (object)cell, txt));
                            rowCellCounts[rIdx] = rowCellCounts.TryGetValue(rIdx, out int rc) ? rc + 1 : 1;
                        }
                    }
                    catch { }
                }
            }

            bool uniformGrid = rowCellCounts.Count == rowCount;
            if (uniformGrid)
            {
                foreach (var kv in rowCellCounts)
                {
                    if (kv.Value != colCount) { uniformGrid = false; break; }
                }
            }

            // 4. Determine whether Total Row applies to Row N (using already-collected last-row cells!)
            bool applyTotalRow = false;
            if (rowCount >= 3 && preset.HasDistinctTotalRow && preset.TotalRow != null && opts.TotalRowMode != TotalRowApplyMode.Never)
            {
                if (opts.TotalRowMode == TotalRowApplyMode.Always)
                {
                    applyTotalRow = true;
                }
                else
                {
                    applyTotalRow = DetectTargetTotalRowFromCollected(targetCells, rowCount);
                }
            }

            // 5. Smart numeric column classification in pure C# from collected texts (zero extra COM calls!)
            var rightAlignCols = new HashSet<int>();
            var bracketSpacingCols = new HashSet<int>();
            if (opts.SmartNumericAlignment && uniformGrid && rowCount >= 2)
            {
                int dataEndRow = applyTotalRow && rowCount >= 3 ? rowCount - 1 : rowCount;
                var headersByCol = new Dictionary<int, string>();
                var dataByCol = new Dictionary<int, List<string>>();
                var totalByCol = new Dictionary<int, string>();

                for (int i = 0; i < targetCells.Count; i++)
                {
                    var t = targetCells[i];
                    if (t.Item1 == 1)
                    {
                        headersByCol[t.Item2] = t.Item4;
                    }
                    else if (t.Item1 >= 2 && t.Item1 <= dataEndRow)
                    {
                        if (!dataByCol.TryGetValue(t.Item2, out var list))
                        {
                            list = new List<string>();
                            dataByCol[t.Item2] = list;
                        }
                        list.Add(t.Item4);
                    }
                    else if (applyTotalRow && t.Item1 == rowCount)
                    {
                        totalByCol[t.Item2] = t.Item4;
                    }
                }

                for (int c = 1; c <= colCount; c++)
                {
                    headersByCol.TryGetValue(c, out string header);
                    if (!dataByCol.TryGetValue(c, out var dataVals)) dataVals = new List<string>();
                    if (NumericColumnAnalyzer.ClassifyColumn(c, header ?? string.Empty, dataVals).ShouldRightAlign)
                    {
                        rightAlignCols.Add(c);
                        bool hasBracket = NumericColumnAnalyzer.ColumnHasBracketedNegatives(dataVals);
                        if (!hasBracket && totalByCol.TryGetValue(c, out string totText) && NumericColumnAnalyzer.IsBracketedNegative(totText))
                        {
                            hasBracket = true;
                        }
                        if (hasBracket)
                        {
                            bracketSpacingCols.Add(c);
                        }
                    }
                }
            }

            string defaultPresetFont = !string.IsNullOrWhiteSpace(preset.BodyOddRow?.FontName)
                ? preset.BodyOddRow.FontName
                : preset.HeaderRow?.FontName;
            float defaultPresetSize = preset.BodyOddRow?.FontSizePt ?? preset.HeaderRow?.FontSizePt ?? 0f;

            // 6. Apply row-by-row and cell-by-cell
            foreach (var cellTuple in targetCells)
            {
                int rIdx = cellTuple.Item1;
                int colIdx = cellTuple.Item2;
                dynamic cell = cellTuple.Item3;
                string cText = cellTuple.Item4;
                bool isHeader = rIdx == 1;
                bool isTotal = !isHeader && applyTotalRow && rIdx == rowCount;
                TableZoneSpec rowZone = isHeader
                    ? preset.HeaderRow
                    : isTotal
                        ? preset.TotalRow
                        : (preset.HasAlternatingRows && preset.BodyEvenRow != null && (rIdx % 2 == 1))
                            ? preset.BodyEvenRow
                            : preset.BodyOddRow;

                bool applyFirstCol = !isHeader && !isTotal && uniformGrid && colCount >= 2 && colIdx == 1 &&
                    opts.ApplyFirstColumn && preset.HasDistinctFirstColumn && preset.FirstColumn != null;

                if (padTopPt.HasValue)
                {
                    try
                    {
                        cell.TopPadding = padTopPt.Value;
                        cell.BottomPadding = padBottomPt.Value;
                        cell.LeftPadding = padLeftPt.Value;
                        cell.RightPadding = padRightPt.Value;
                    }
                    catch { }
                }

                // Apply base row zone, then overlay first-column zone if applicable
                ApplyZoneToCell(
                    cell,
                    rowZone,
                    opts,
                    defaultPresetFont,
                    defaultPresetSize,
                    fallbackFontFamily,
                    fallbackFontSizePt,
                    isOverlay: false);

                if (applyFirstCol)
                {
                    ApplyZoneToCell(
                        cell,
                        preset.FirstColumn,
                        opts,
                        defaultPresetFont,
                        defaultPresetSize,
                        fallbackFontFamily: null,
                        fallbackFontSizePt: 0f,
                        isOverlay: true);
                }

                if (uniformGrid && opts.SmartNumericAlignment && colIdx > 0 && rightAlignCols.Contains(colIdx) && !(rowZone?.HorizontalAlign.HasValue ?? false))
                {
                    try
                    {
                        dynamic pf = cell.Range.ParagraphFormat;
                        pf.Alignment = 2; // wdAlignParagraphRight
                        if (bracketSpacingCols.Contains(colIdx) && !NumericColumnAnalyzer.IsBracketedNegative(cText))
                        {
                            float fs = ReadWordCellFontSizePt(cell, defaultPresetSize > 0f ? defaultPresetSize : fallbackFontSizePt);
                            pf.RightIndent = NumericColumnAnalyzer.ComputeBracketRightIndentPt(fs);
                        }
                        else
                        {
                            pf.RightIndent = 0f;
                        }
                    }
                    catch { }
                }
            }
        }

        /// <summary>
        /// Aligns a Word or Outlook table using Excel's financial table convention:
        /// Column 1 Left, remaining columns Right (or Last column Left when <paramref name="lastColumnLeft"/> is true),
        /// top vertical alignment, and automatic closing-bracket right-indent spacing in columns with parenthesised negatives.
        /// </summary>
        public static void ApplyColumnAlignmentPattern(dynamic tbl, bool lastColumnLeft)
        {
            if (tbl == null) return;
            int colCount = 0;
            try { colCount = Convert.ToInt32(tbl.Columns.Count); } catch { }

            var targetCells = new List<Tuple<int, object, string>>();
            int tblNesting = ReadTableNestingLevel(tbl);
            int maxCol = colCount;
            try
            {
                dynamic allCells = tbl.Range.Cells;
                if (allCells != null)
                {
                    foreach (dynamic cell in allCells)
                    {
                        if (ReadCellNestingLevel(cell, tblNesting) != tblNesting) continue;
                        int cIdx = 1;
                        try { cIdx = Convert.ToInt32(cell.ColumnIndex); } catch { }
                        if (cIdx > maxCol) maxCol = cIdx;
                        string text = string.Empty;
                        try { text = Convert.ToString(cell.Range.Text) ?? string.Empty; } catch { }
                        targetCells.Add(Tuple.Create(cIdx, (object)cell, text));
                    }
                }
            }
            catch { }

            if (targetCells.Count == 0)
            {
                int rowCount = 0;
                try { rowCount = Convert.ToInt32(tbl.Rows.Count); } catch { }
                for (int r = 1; r <= rowCount; r++)
                {
                    try
                    {
                        int cFallback = 0;
                        foreach (dynamic cell in tbl.Rows[r].Cells)
                        {
                            cFallback++;
                            int cIdx = cFallback;
                            try { cIdx = Convert.ToInt32(cell.ColumnIndex); } catch { }
                            if (cIdx > maxCol) maxCol = cIdx;
                            string text = string.Empty;
                            try { text = Convert.ToString(cell.Range.Text) ?? string.Empty; } catch { }
                            targetCells.Add(Tuple.Create(cIdx, (object)cell, text));
                        }
                    }
                    catch { }
                }
            }

            if (targetCells.Count == 0) return;

            var bracketCols = new HashSet<int>();
            foreach (var item in targetCells)
            {
                int cIdx = item.Item1;
                bool isLeft = (cIdx == 1) || (lastColumnLeft && maxCol > 1 && cIdx == maxCol);
                if (!isLeft && NumericColumnAnalyzer.IsBracketedNegative(item.Item3))
                {
                    bracketCols.Add(cIdx);
                }
            }

            foreach (var item in targetCells)
            {
                int cIdx = item.Item1;
                dynamic cell = item.Item2;
                string text = item.Item3;
                bool isLeft = (cIdx == 1) || (lastColumnLeft && maxCol > 1 && cIdx == maxCol);

                try { cell.VerticalAlignment = 0; } catch { } // wdCellAlignVerticalTop
                try
                {
                    dynamic pf = cell.Range.ParagraphFormat;
                    if (isLeft)
                    {
                        pf.Alignment = 0; // wdAlignParagraphLeft
                        pf.RightIndent = 0f;
                    }
                    else
                    {
                        pf.Alignment = 2; // wdAlignParagraphRight
                        if (bracketCols.Contains(cIdx) && !NumericColumnAnalyzer.IsBracketedNegative(text))
                        {
                            float fs = ReadWordCellFontSizePt(cell, 10f);
                            pf.RightIndent = NumericColumnAnalyzer.ComputeBracketRightIndentPt(fs);
                        }
                        else
                        {
                            pf.RightIndent = 0f;
                        }
                    }
                }
                catch { }
            }
        }

        private static float ReadWordCellFontSizePt(dynamic cell, float fallbackPt)
        {
            try
            {
                float fs = Convert.ToSingle(cell.Range.Font.Size);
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
            string fallbackFontFamily,
            float fallbackFontSizePt,
            bool isOverlay)
        {
            dynamic rng = cell.Range;

            // Shading (cache cell.Shading once)
            if (opts.ApplyShading && zone != null)
            {
                try
                {
                    if (!string.IsNullOrWhiteSpace(zone.FillHex) && ColorPalette.TryParseHex(zone.FillHex, out Color fillColor))
                    {
                        dynamic shading = cell.Shading;
                        shading.Texture = 0;
                        shading.BackgroundPatternColor = ColorPalette.ToOleColor(fillColor);
                    }
                    else if (zone.ClearFill || (!isOverlay && string.IsNullOrWhiteSpace(zone.FillHex)))
                    {
                        dynamic shading = cell.Shading;
                        shading.Texture = 0;
                        shading.BackgroundPatternColor = -16777216; // wdColorAutomatic (clear fill)
                    }
                }
                catch { }
            }

            // Zone-specific borders (header divider, total top/bottom rule, first-col right divider)
            if (opts.ApplyBorders && zone != null)
            {
                if (zone.TopBorder != null && zone.TopBorder.IsExplicit) ApplyComBorder(cell, WdBorderTop, zone.TopBorder);
                if (zone.BottomBorder != null && zone.BottomBorder.IsExplicit) ApplyComBorder(cell, WdBorderBottom, zone.BottomBorder);
                if (zone.LeftBorder != null && zone.LeftBorder.IsExplicit) ApplyComBorder(cell, WdBorderLeft, zone.LeftBorder);
                if (zone.RightBorder != null && zone.RightBorder.IsExplicit) ApplyComBorder(cell, WdBorderRight, zone.RightBorder);
            }

            dynamic pf = null;

            // Paragraph spacing (only apply captured SpaceBefore/SpaceAfter; do not clobber uncaptured document line spacing)
            if (opts.ApplyPaddingAndSpacing && !isOverlay && (zone?.SpaceBeforePt.HasValue == true || zone?.SpaceAfterPt.HasValue == true))
            {
                float spBefore = zone?.SpaceBeforePt ?? 0f;
                float spAfter = zone?.SpaceAfterPt ?? 0f;
                try
                {
                    pf = rng.ParagraphFormat;
                    pf.SpaceBefore = spBefore;
                    pf.SpaceAfter = spAfter;
                    pf.SpaceBeforeAuto = 0;
                    pf.SpaceAfterAuto = 0;
                }
                catch { }
            }

            // Font family, size, emphasis, & colour (cache rng.Font once per cell!)
            string fontToApply = opts.ApplyFontFamily
                ? (!string.IsNullOrWhiteSpace(zone?.FontName) ? zone.FontName : defaultPresetFont)
                : (!isOverlay ? fallbackFontFamily : null);
            float sizeToApply = opts.ApplyFontSize
                ? (zone?.FontSizePt ?? defaultPresetSize)
                : (!isOverlay ? fallbackFontSizePt : 0f);
            bool needFontStyle = opts.ApplyTextStyle && zone != null &&
                (zone.Bold.HasValue || zone.Italic.HasValue || !string.IsNullOrWhiteSpace(zone.TextColorHex));

            if (!string.IsNullOrWhiteSpace(fontToApply) || sizeToApply > 0f || needFontStyle)
            {
                dynamic font = null;
                try { font = rng.Font; } catch { }
                if (font != null)
                {
                    if (!string.IsNullOrWhiteSpace(fontToApply))
                    {
                        try { font.Name = fontToApply; } catch { }
                    }
                    if (sizeToApply > 0f)
                    {
                        try { font.Size = sizeToApply; } catch { }
                    }
                    if (opts.ApplyTextStyle && zone != null)
                    {
                        if (zone.Bold.HasValue)
                        {
                            try { font.Bold = zone.Bold.Value ? -1 : 0; } catch { }
                        }
                        if (zone.Italic.HasValue)
                        {
                            try { font.Italic = zone.Italic.Value ? -1 : 0; } catch { }
                        }
                        if (!string.IsNullOrWhiteSpace(zone.TextColorHex) && ColorPalette.TryParseHex(zone.TextColorHex, out Color textColor))
                        {
                            try { font.Color = ColorPalette.ToOleColor(textColor); } catch { }
                        }
                    }
                }
            }

            // Alignment
            if (zone != null)
            {
                if (zone.HorizontalAlign.HasValue)
                {
                    int wdH = zone.HorizontalAlign.Value == HorizontalAlign.Left ? 0
                            : zone.HorizontalAlign.Value == HorizontalAlign.Center ? 1 : 2;
                    try
                    {
                        if (pf == null) pf = rng.ParagraphFormat;
                        pf.Alignment = wdH;
                    }
                    catch { }
                }
                if (zone.VerticalAlign.HasValue)
                {
                    int wdV = zone.VerticalAlign.Value == VerticalAlign.Top ? 0
                            : zone.VerticalAlign.Value == VerticalAlign.Middle ? 1 : 3;
                    try { cell.VerticalAlignment = wdV; } catch { }
                }
            }
        }

        private static int ReadTableNestingLevel(dynamic tbl)
        {
            try { return Convert.ToInt32(tbl.NestingLevel); }
            catch { return 1; }
        }

        private static int ReadCellNestingLevel(dynamic cell, int fallback)
        {
            try { return Convert.ToInt32(cell.NestingLevel); }
            catch { return fallback; }
        }

        private static bool DetectTargetTotalRowFromCollected(List<Tuple<int, int, object, string>> targetCells, int rowCount)
        {
            var texts = new List<string>();
            int boldCells = 0;
            int textCells = 0;
            bool hasDistinctBorder = false;

            for (int i = 0; i < targetCells.Count; i++)
            {
                var item = targetCells[i];
                if (item.Item1 != rowCount) continue;
                dynamic cell = item.Item3;
                string txt = item.Item4 ?? string.Empty;
                texts.Add(txt);
                string clean = txt.Replace("\r", "").Replace("\a", "").Trim();
                if (clean.Length > 0)
                {
                    textCells++;
                    try
                    {
                        if (Convert.ToInt32(cell.Range.Font.Bold) == -1) boldCells++;
                    }
                    catch { }
                }
                try
                {
                    int btmStyle = Convert.ToInt32(cell.Borders[WdBorderBottom].LineStyle);
                    if (btmStyle == WdLineStyleDouble) hasDistinctBorder = true;
                }
                catch { }
            }

            bool alreadyEmphasised = hasDistinctBorder || (textCells > 0 && boldCells * 2 >= textCells);
            return TableZoneAnalyzer.LooksLikeTargetTotalRow(texts, alreadyEmphasised);
        }

        private static void ApplyComBorder(dynamic target, int borderIndex, BorderRuleSpec rule)
        {
            if (rule == null || !rule.IsExplicit) return;
            try
            {
                dynamic b = target.Borders[borderIndex];
                if (b == null) return;
                if (rule.Kind == BorderLineKind.None)
                {
                    b.LineStyle = WdLineStyleNone;
                    return;
                }

                b.LineStyle = rule.Kind == BorderLineKind.Double
                    ? WdLineStyleDouble
                    : rule.Kind == BorderLineKind.Dashed ? WdLineStyleDashSmallGap : WdLineStyleSingle;

                b.LineWidth = NearestWordLineWidth(rule.WidthPt);

                if (!string.IsNullOrWhiteSpace(rule.ColorHex) && ColorPalette.TryParseHex(rule.ColorHex, out Color col))
                {
                    b.Color = ColorPalette.ToOleColor(col);
                }
            }
            catch { }
        }

        public static int NearestWordLineWidth(float widthPt)
        {
            int targetEighths = Math.Max(2, (int)Math.Round(widthPt * 8f));
            int best = ValidWordWidths[0];
            int bestDiff = Math.Abs(best - targetEighths);
            for (int i = 1; i < ValidWordWidths.Length; i++)
            {
                int diff = Math.Abs(ValidWordWidths[i] - targetEighths);
                if (diff < bestDiff)
                {
                    best = ValidWordWidths[i];
                    bestDiff = diff;
                }
            }
            return best;
        }

        private static bool IsUniformGrid(dynamic tbl, int rowCount, int colCount)
        {
            try
            {
                for (int r = 1; r <= rowCount; r++)
                {
                    if (Convert.ToInt32(tbl.Rows[r].Cells.Count) != colCount) return false;
                }
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static string OleColorToHex(int oleColor)
        {
            int r = oleColor & 0xFF;
            int g = (oleColor >> 8) & 0xFF;
            int b = (oleColor >> 16) & 0xFF;
            return $"#{r:X2}{g:X2}{b:X2}";
        }

        // Word constants for single-cell colour sniffing / pasting
        private const int WdWithInTable = 12;
        private const int WdColorAutomatic = -16777216;
        private const int WdUndefined = 9999999;

        /// <summary>
        /// Checks whether a Word or Outlook WordEditor <c>Selection</c> is currently inside a table cell
        /// and builds an opaque key identifying the table and selected cell range.
        /// </summary>
        public static bool TryGetActiveTableCellKey(dynamic sel, out string cellKey)
        {
            cellKey = string.Empty;
            if (sel == null) return false;

            if (!IsSelectionWithinTable(sel)) return false;

            var coords = CollectSelectedCellCoords(sel, out int cellCount);
            if (coords.Count == 0) return false;

            int tblStart = 0;
            try
            {
                if (Convert.ToInt32(sel.Tables.Count) > 0)
                {
                    tblStart = Convert.ToInt32(sel.Tables[1].Range.Start);
                }
            }
            catch { }

            var first = coords[0];
            var last = coords[coords.Count - 1];
            cellKey = $"tbl:{tblStart}:{Math.Max(cellCount, coords.Count)}:R{first.Item1}C{first.Item2}-R{last.Item1}C{last.Item2}";
            return true;
        }

        /// <summary>
        /// Sniffs the effective fill colour (or explicit No Fill) and optional text colour from the
        /// first active cell in a Word / Outlook WordEditor <c>Selection</c>.
        /// Falls back to <see cref="WordOpenXmlTableSniffer.SniffSingleCellColors"/> when COM returns
        /// <c>wdColorAutomatic</c> or <c>wdUndefined</c> (such as table-style-inherited shading or header text).
        /// </summary>
        public static bool TrySniffActiveCellColors(
            dynamic sel,
            CellColorPaintMode mode,
            out SniffedCellColors sniffed,
            out string errorMessage)
        {
            sniffed = null;
            errorMessage = null;

            if (sel == null || !IsSelectionWithinTable(sel))
            {
                errorMessage = "Place the cursor inside a table cell first.";
                return false;
            }

            if (!TryGetActiveTableCellKey(sel, out string cellKey))
            {
                errorMessage = "Place the cursor inside a table cell first.";
                return false;
            }

            dynamic firstCell = TryGetFirstSelectedCell(sel);
            if (firstCell == null)
            {
                errorMessage = "Place the cursor inside a table cell first.";
                return false;
            }

            int rowIndex = 1;
            int colIndex = 1;
            try { rowIndex = Convert.ToInt32(firstCell.RowIndex); } catch { }
            try { colIndex = Convert.ToInt32(firstCell.ColumnIndex); } catch { }

            bool hasFill = false;
            int fillOle = 0;
            try
            {
                int rawBg = Convert.ToInt32(firstCell.Shading.BackgroundPatternColor);
                if (IsExplicitWordOleColor(rawBg))
                {
                    hasFill = true;
                    fillOle = rawBg;
                }
            }
            catch { }

            bool hasText = false;
            int textOle = 0;
            if (mode == CellColorPaintMode.FillAndText)
            {
                hasText = TryReadDirectWordCellTextColor(firstCell, sel, out textOle);
            }

            // Enrich style-inherited fill or text colour via WordOpenXML when COM returned Automatic/Undefined
            bool needXmlFill = !hasFill;
            bool needXmlText = mode == CellColorPaintMode.FillAndText && !hasText;
            if (needXmlFill || needXmlText)
            {
                try
                {
                    if (Convert.ToInt32(sel.Tables.Count) > 0)
                    {
                        string xml = Convert.ToString(sel.Tables[1].Range.WordOpenXML);
                        if (!string.IsNullOrWhiteSpace(xml) && xml.IndexOf("<w:tbl", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            SniffedXmlCellColors xmlColors = WordOpenXmlTableSniffer.SniffSingleCellColors(xml, rowIndex, colIndex);
                            if (xmlColors.Found)
                            {
                                if (needXmlFill &&
                                    !string.IsNullOrWhiteSpace(xmlColors.FillHex) &&
                                    ColorPalette.TryParseHex(xmlColors.FillHex, out Color parsedFill))
                                {
                                    hasFill = true;
                                    fillOle = ColorPalette.ToOleColor(parsedFill);
                                }
                                if (needXmlText &&
                                    !string.IsNullOrWhiteSpace(xmlColors.TextColorHex) &&
                                    ColorPalette.TryParseHex(xmlColors.TextColorHex, out Color parsedText))
                                {
                                    hasText = true;
                                    textOle = ColorPalette.ToOleColor(parsedText);
                                }
                            }
                        }
                    }
                }
                catch { }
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

        /// <summary>
        /// Applies only the captured fill (or explicit No Fill) and optionally text colour to the currently
        /// selected table cell(s), leaving all other cells and formatting untouched.
        /// </summary>
        public static int ApplyCellColorsToSelection(dynamic sel, SniffedCellColors colors)
        {
            if (sel == null || colors == null || !IsSelectionWithinTable(sel)) return 0;

            var cells = CollectSelectedCells(sel);
            if (cells.Count == 0) return 0;

            int painted = 0;
            foreach (dynamic cell in cells)
            {
                try
                {
                    cell.Shading.Texture = 0; // wdTextureNone
                    cell.Shading.BackgroundPatternColor = colors.HasFill ? colors.FillOleColor : WdColorAutomatic;

                    if (colors.ApplyText)
                    {
                        cell.Range.Font.Color = colors.HasTextColor ? colors.TextOleColor : WdColorAutomatic;
                    }
                    painted++;
                }
                catch { }
            }
            return painted;
        }

        private static bool IsSelectionWithinTable(dynamic sel)
        {
            try
            {
                object info = sel.Information[WdWithInTable];
                if (info != null)
                {
                    return Convert.ToBoolean(info);
                }
            }
            catch
            {
                // Test fakes may omit Selection.Information; fall through to Tables/Cells check
            }

            try
            {
                if (Convert.ToInt32(sel.Tables.Count) > 0 && Convert.ToInt32(sel.Cells.Count) > 0)
                {
                    return true;
                }
            }
            catch { }

            return false;
        }

        private static bool IsExplicitWordOleColor(int oleColor)
        {
            return oleColor >= 0 && oleColor <= 0xFFFFFF && oleColor != WdUndefined;
        }

        private static bool TryReadDirectWordCellTextColor(dynamic cell, dynamic sel, out int oleColor)
        {
            oleColor = 0;
            try
            {
                int fc = Convert.ToInt32(cell.Range.Font.Color);
                if (IsExplicitWordOleColor(fc))
                {
                    oleColor = fc;
                    return true;
                }
            }
            catch { }

            // Mixed text + end-of-cell marker often yields wdUndefined on cell.Range.Font.Color;
            // inspect the first character in the cell or the active selection font colour.
            try
            {
                if (Convert.ToInt32(cell.Range.Characters.Count) > 0)
                {
                    int charColor = Convert.ToInt32(cell.Range.Characters[1].Font.Color);
                    if (IsExplicitWordOleColor(charColor))
                    {
                        oleColor = charColor;
                        return true;
                    }
                }
            }
            catch { }

            try
            {
                int selColor = Convert.ToInt32(sel.Font.Color);
                if (IsExplicitWordOleColor(selColor))
                {
                    oleColor = selColor;
                    return true;
                }
            }
            catch { }

            return false;
        }

        private static dynamic TryGetFirstSelectedCell(dynamic sel)
        {
            try
            {
                if (Convert.ToInt32(sel.Cells.Count) > 0)
                {
                    return sel.Cells[1];
                }
            }
            catch { }

            try
            {
                foreach (dynamic c in sel.Cells)
                {
                    return c;
                }
            }
            catch { }

            return null;
        }

        private static List<object> CollectSelectedCells(dynamic sel)
        {
            var list = new List<object>();
            try
            {
                dynamic cells = sel.Cells;
                if (cells == null) return list;
                foreach (dynamic c in cells)
                {
                    if (c != null) list.Add((object)c);
                }
            }
            catch { }
            return list;
        }

        private static List<Tuple<int, int>> CollectSelectedCellCoords(dynamic sel, out int count)
        {
            var coords = new List<Tuple<int, int>>();
            count = 0;
            try
            {
                dynamic cells = sel.Cells;
                if (cells == null) return coords;
                try { count = Convert.ToInt32(cells.Count); } catch { }
                if (count > 0)
                {
                    try
                    {
                        dynamic first = cells[1];
                        dynamic last = count == 1 ? first : cells[count];
                        coords.Add(Tuple.Create(SafeReadInt(first, true), SafeReadInt(first, false)));
                        if (count > 1)
                        {
                            coords.Add(Tuple.Create(SafeReadInt(last, true), SafeReadInt(last, false)));
                        }
                        return coords;
                    }
                    catch { }
                }

                foreach (dynamic c in cells)
                {
                    coords.Add(Tuple.Create(SafeReadInt(c, true), SafeReadInt(c, false)));
                }
                count = coords.Count;
            }
            catch { }
            return coords;
        }

        private static int SafeReadInt(dynamic cell, bool isRow)
        {
            try { return Convert.ToInt32(isRow ? cell.RowIndex : cell.ColumnIndex); }
            catch { return 1; }
        }

        /// <summary>
        /// Builds valid Fluent Ribbon XML for the dynamic <c>Table Presets</c> menu shared across Outlook, Word, and PowerPoint.
        /// </summary>
        public static string BuildTablePresetsMenuXml(
            TablePresetStore store,
            TableHostKind host,
            string onActionCallback,
            string idPrefix,
            bool includeCopyPaste = false)
        {
            TablePresetLibrary lib = store != null ? store.LoadLibrary() : new TablePresetLibrary();
            string defaultId = lib.GetDefaultId(host);
            TableFormatPreset defaultPreset = lib.FindById(defaultId);
            string defaultName = defaultPreset != null ? defaultPreset.Name : "Built-in OKO Default";

            var sb = new StringBuilder();
            sb.Append("<menu xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">");

            sb.AppendFormat(
                "<button id=\"{0}ApplyDefault\" label=\"{1}\" imageMso=\"TableStyleGallery\" onAction=\"{2}\" tag=\"ApplyDefaultTable\" supertip=\"Apply this app's active default table format ({3}).\" />",
                SanitizeXmlId(idPrefix),
                EscapeRibbonLabel("Apply Default (" + defaultName + ")"),
                EscapeXmlAttr(onActionCallback, 128),
                EscapeXmlAttr(defaultName, 120));

            if (includeCopyPaste)
            {
                sb.AppendFormat(
                    "<button id=\"{0}CopyFmt\" label=\"Copy Table Format\" imageMso=\"FormatPainter\" onAction=\"{1}\" tag=\"CopyTableFormat\" supertip=\"Sniff applied formatting (borders, fills, banding, padding, Total Row, First Column) from the selected table.\" />",
                    SanitizeXmlId(idPrefix),
                    EscapeXmlAttr(onActionCallback, 128));
                sb.AppendFormat(
                    "<button id=\"{0}PasteFmt\" label=\"Paste Table Format\" imageMso=\"PasteSpecial\" onAction=\"{1}\" tag=\"PasteTableFormat\" supertip=\"Apply the last copied table format (works across Outlook, Word, and PowerPoint).\" />",
                    SanitizeXmlId(idPrefix),
                    EscapeXmlAttr(onActionCallback, 128));
            }

            if (lib.Presets != null && lib.Presets.Count > 0)
            {
                sb.AppendFormat("<menuSeparator id=\"{0}SepPresets\" title=\"Saved Presets\" />", SanitizeXmlId(idPrefix));
                int maxPresets = Math.Min(lib.Presets.Count, 100);
                for (int i = 0; i < maxPresets; i++)
                {
                    TableFormatPreset p = lib.Presets[i];
                    if (p == null || string.IsNullOrWhiteSpace(p.Name)) continue;
                    bool isDef = !string.IsNullOrWhiteSpace(defaultId) &&
                        string.Equals(p.Id, defaultId, StringComparison.OrdinalIgnoreCase);
                    string label = isDef ? p.Name + " (Default)" : p.Name;
                    string tip = p.BuildSummaryText().Replace("\r\n", " | ").Replace("\n", " | ");
                    tip = TruncateXmlSafe(tip, 280);
                    sb.AppendFormat(
                        "<button id=\"{0}Preset_{1}\" label=\"{2}\" imageMso=\"TableEffectsCellBevelGallery\" onAction=\"{3}\" tag=\"{4}\" supertip=\"{5}\" />",
                        SanitizeXmlId(idPrefix),
                        i,
                        EscapeRibbonLabel(label),
                        EscapeXmlAttr(onActionCallback, 128),
                        EscapeXmlAttr("ApplyTablePreset:" + p.Id, 128),
                        EscapeXmlAttr(tip, 300));
                }
            }

            sb.AppendFormat("<menuSeparator id=\"{0}SepManage\" />", SanitizeXmlId(idPrefix));
            sb.AppendFormat(
                "<button id=\"{0}SavePreset\" label=\"Save Selected Table to Toolbar...\" imageMso=\"FileSaveAs\" onAction=\"{1}\" tag=\"SaveTablePreset\" supertip=\"Sniff applied formatting from the selected table, configure options, and save it as a named toolbar preset.\" />",
                SanitizeXmlId(idPrefix),
                EscapeXmlAttr(onActionCallback, 128));
            sb.AppendFormat(
                "<button id=\"{0}SetDefault\" label=\"Set Default Table...\" imageMso=\"TableProperties\" onAction=\"{1}\" tag=\"SetDefaultTable\" supertip=\"Sniff the selected table and set it as default for All programs or chosen apps in one step, or pick an existing preset.\" />",
                SanitizeXmlId(idPrefix),
                EscapeXmlAttr(onActionCallback, 128));
            sb.AppendFormat(
                "<button id=\"{0}Manage\" label=\"Manage Presets...\" imageMso=\"StylesPane\" onAction=\"{1}\" tag=\"ManageTablePresets\" supertip=\"Rename, edit options, delete, export, or import saved table presets.\" />",
                SanitizeXmlId(idPrefix),
                EscapeXmlAttr(onActionCallback, 128));

            sb.Append("</menu>");
            return sb.ToString();
        }

        private static string EscapeRibbonLabel(string label)
        {
            string clean = TablePresetStore.SanitizeXmlSafeText(label, 120).Replace("&", "&&");
            return SecurityElement.Escape(clean);
        }

        private static string EscapeXmlAttr(string value, int maxLength)
        {
            string clean = TablePresetStore.SanitizeXmlSafeText(value, maxLength);
            return SecurityElement.Escape(clean);
        }

        private static string TruncateXmlSafe(string value, int maxLength)
        {
            string clean = TablePresetStore.SanitizeXmlSafeText(value, maxLength + 16);
            if (clean.Length <= maxLength) return clean;
            int cut = Math.Max(0, maxLength - 3);
            if (cut > 0 && char.IsHighSurrogate(clean[cut - 1])) cut--;
            return clean.Substring(0, cut) + "...";
        }

        private static string SanitizeXmlId(string prefix)
        {
            var sb = new StringBuilder();
            foreach (char c in prefix ?? "tbl")
            {
                if (char.IsLetterOrDigit(c) || c == '_') sb.Append(c);
            }
            if (sb.Length == 0 || !char.IsLetter(sb[0])) sb.Insert(0, 't');
            return sb.ToString();
        }
    }
}
