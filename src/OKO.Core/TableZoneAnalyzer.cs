using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace OKO.Core
{
    public sealed class SampledCellStyle
    {
        public int Row { get; set; } // 1-based
        public int Col { get; set; } // 1-based
        public string Text { get; set; } = string.Empty;
        public string FillHex { get; set; } = string.Empty;
        public bool HasExplicitNoFill { get; set; }
        public string TextColorHex { get; set; } = string.Empty;
        public string FontName { get; set; } = string.Empty;
        public float? FontSizePt { get; set; }
        public bool? Bold { get; set; }
        public bool? Italic { get; set; }
        public HorizontalAlign? HorizontalAlign { get; set; }
        public VerticalAlign? VerticalAlign { get; set; }
        public float? SpaceBeforePt { get; set; }
        public float? SpaceAfterPt { get; set; }
        public BorderRuleSpec TopBorder { get; set; }
        public BorderRuleSpec BottomBorder { get; set; }
        public BorderRuleSpec LeftBorder { get; set; }
        public BorderRuleSpec RightBorder { get; set; }
    }

    public sealed class SampledTableGrid
    {
        public int RowCount { get; set; }
        public int ColCount { get; set; }
        public TableHostKind SourceHost { get; set; } = TableHostKind.Word;
        public TableCaptureMode CaptureMode { get; set; } = TableCaptureMode.EffectiveApplied;
        public TableBordersSpec TableBorders { get; set; } = new TableBordersSpec();
        public TablePaddingSpec Padding { get; set; }
        public bool? AllowAutoFit { get; set; }
        public bool? RepeatHeaderRow { get; set; }
        public bool StyleFlagLastRow { get; set; }
        public bool StyleFlagFirstColumn { get; set; }
        public string DefaultFontName { get; set; } = string.Empty;
        public float? DefaultFontSizePt { get; set; }
        public string DefaultTextColorHex { get; set; } = "#000000";
        public List<SampledCellStyle> Cells { get; set; } = new List<SampledCellStyle>();
    }

    /// <summary>
    /// Host-independent table zone analyzer that turns sampled 2D cell formatting into a portable
    /// <see cref="TableFormatPreset"/>. Always sniffs alternating row banding, distinct Total (last) rows,
    /// and distinct First columns even when Word/PowerPoint native Table Style checkboxes are unchecked.
    /// </summary>
    public static class TableZoneAnalyzer
    {
        private static readonly Regex TotalRowLeadRegex = new Regex(
            @"^(?:(?:grand|sub|net|overall)\s*[-]?\s*)?(?:total|subtotal|balance|summary|sum)\b|^net\s+(?:total|income|profit|loss|tax|position|assets|cash|change|impact|payable|receivable|amount)\b",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

        public static TableFormatPreset BuildPreset(SampledTableGrid grid, string presetName = null)
        {
            if (grid == null) throw new ArgumentNullException(nameof(grid));

            var cells = grid.Cells ?? new List<SampledCellStyle>();
            int rowCount = Math.Max(grid.RowCount, cells.Count > 0 ? cells.Max(c => c.Row) : 0);
            int colCount = Math.Max(grid.ColCount, cells.Count > 0 ? cells.Max(c => c.Col) : 0);

            var tableBorders = grid.TableBorders?.Clone() ?? new TableBordersSpec();
            var headerCells = cells.Where(c => c.Row == 1).ToList();

            // 1. Sniff Header Row (Row 1)
            TableZoneSpec headerZone = BuildZoneFromCells(headerCells, tableBorders, isHeaderRow: true, isLastRow: rowCount == 1, isFirstCol: false);

            // 2. Tentatively separate middle data rows (2 .. rowCount - 1 when >= 3 rows) from last row
            // so a visually distinct Total row never skews body or first-column statistics.
            var middleDataCells = rowCount >= 3
                ? cells.Where(c => c.Row >= 2 && c.Row < rowCount).ToList()
                : cells.Where(c => c.Row >= 2).ToList();
            var lastRowCells = rowCount >= 3
                ? cells.Where(c => c.Row == rowCount).ToList()
                : new List<SampledCellStyle>();

            // 3. Sniff Distinct First Column (Col 1 vs Cols 2..M) across data rows — ALWAYS, regardless of StyleFlagFirstColumn!
            bool hasDistinctFirstCol = false;
            string firstColReason = string.Empty;
            TableZoneSpec firstColZone = null;
            if (colCount >= 2 && middleDataCells.Count > 0)
            {
                var col1Cells = middleDataCells.Where(c => c.Col == 1).ToList();
                var otherColCells = middleDataCells.Where(c => c.Col >= 2).ToList();
                if (col1Cells.Count > 0 && otherColCells.Count > 0)
                {
                    TableZoneSpec candFirstCol = BuildZoneFromCells(col1Cells, tableBorders, isHeaderRow: false, isLastRow: false, isFirstCol: true);
                    TableZoneSpec refOtherCols = BuildZoneFromCells(otherColCells, tableBorders, isHeaderRow: false, isLastRow: false, isFirstCol: false);

                    var reasons = CollectFirstColDifferences(candFirstCol, refOtherCols, tableBorders);
                    if (reasons.Count > 0)
                    {
                        hasDistinctFirstCol = true;
                        firstColReason = string.Join(", ", reasons);
                        firstColZone = candFirstCol;
                    }
                }
            }

            // Use body columns (Cols 2..M when First Column is distinct, else all columns) for body odd/even & banding
            Func<SampledCellStyle, bool> isBodyCol = c => !hasDistinctFirstCol || c.Col >= 2;

            // 4. Sniff Body Odd & Even rows (from middle rows first)
            var midOddCells = middleDataCells.Where(c => isBodyCol(c) && (c.Row % 2 == 0)).ToList();  // Row 2, 4, 6...
            var midEvenCells = middleDataCells.Where(c => isBodyCol(c) && (c.Row % 2 == 1)).ToList(); // Row 3, 5, 7...

            TableZoneSpec oddBody = BuildZoneFromCells(midOddCells, tableBorders, isHeaderRow: false, isLastRow: false, isFirstCol: false);
            TableZoneSpec evenBody = midEvenCells.Count > 0
                ? BuildZoneFromCells(midEvenCells, tableBorders, isHeaderRow: false, isLastRow: false, isFirstCol: false)
                : null;

            // 5. Sniff Distinct Total / Last Row (Row N when rows >= 3) — ALWAYS, regardless of StyleFlagLastRow!
            bool hasDistinctTotalRow = false;
            string totalRowReason = string.Empty;
            TableZoneSpec totalRowZone = null;
            if (rowCount >= 3 && lastRowCells.Count > 0)
            {
                // Compare both full last row and body-column slice of last row against odd/even body zones
                TableZoneSpec candTotalAll = BuildZoneFromCells(lastRowCells, tableBorders, isHeaderRow: false, isLastRow: true, isFirstCol: false);
                var lastBodyColCells = lastRowCells.Where(isBodyCol).ToList();
                TableZoneSpec candTotalBodyCols = lastBodyColCells.Count > 0
                    ? BuildZoneFromCells(lastBodyColCells, tableBorders, isHeaderRow: false, isLastRow: true, isFirstCol: false)
                    : candTotalAll;

                var totalReasons = CollectTotalRowDifferences(candTotalAll, candTotalBodyCols, oddBody, evenBody, tableBorders);
                if (totalReasons.Count > 0)
                {
                    hasDistinctTotalRow = true;
                    totalRowReason = string.Join(", ", totalReasons);
                    totalRowZone = candTotalAll;
                }
                else
                {
                    // Last row is an ordinary data row — fold it into body odd/even banding & first-column analysis!
                    var allDataCells = cells.Where(c => c.Row >= 2).ToList();
                    var allOdd = allDataCells.Where(c => isBodyCol(c) && (c.Row % 2 == 0)).ToList();
                    var allEven = allDataCells.Where(c => isBodyCol(c) && (c.Row % 2 == 1)).ToList();
                    oddBody = BuildZoneFromCells(allOdd, tableBorders, isHeaderRow: false, isLastRow: false, isFirstCol: false);
                    evenBody = allEven.Count > 0
                        ? BuildZoneFromCells(allEven, tableBorders, isHeaderRow: false, isLastRow: false, isFirstCol: false)
                        : null;

                    if (colCount >= 2 && !hasDistinctFirstCol)
                    {
                        var col1All = allDataCells.Where(c => c.Col == 1).ToList();
                        var otherAll = allDataCells.Where(c => c.Col >= 2).ToList();
                        if (col1All.Count > 0 && otherAll.Count > 0)
                        {
                            var candFirst = BuildZoneFromCells(col1All, tableBorders, false, false, true);
                            var refOther = BuildZoneFromCells(otherAll, tableBorders, false, false, false);
                            var fcReasons = CollectFirstColDifferences(candFirst, refOther, tableBorders);
                            if (fcReasons.Count > 0)
                            {
                                hasDistinctFirstCol = true;
                                firstColReason = string.Join(", ", fcReasons);
                                firstColZone = candFirst;
                                // Recompute odd/even excluding col 1
                                allOdd = allDataCells.Where(c => c.Col >= 2 && (c.Row % 2 == 0)).ToList();
                                allEven = allDataCells.Where(c => c.Col >= 2 && (c.Row % 2 == 1)).ToList();
                                oddBody = BuildZoneFromCells(allOdd, tableBorders, false, false, false);
                                evenBody = allEven.Count > 0 ? BuildZoneFromCells(allEven, tableBorders, false, false, false) : null;
                            }
                        }
                    }
                }
            }

            // 6. Determine whether alternating row banding actually exists
            bool hasBanding = evenBody != null && IsBandDistinct(oddBody, evenBody);
            if (!hasBanding)
            {
                evenBody = null;
            }

            // 7. Determine whether Font Family / Font Size explicitly override document defaults
            string capturedFont = FirstNonEmpty(oddBody.FontName, headerZone.FontName);
            float? capturedSize = oddBody.FontSizePt ?? headerZone.FontSizePt;

            bool explicitFontFamily = !string.IsNullOrWhiteSpace(capturedFont) &&
                (string.IsNullOrWhiteSpace(grid.DefaultFontName) ||
                 !string.Equals(capturedFont, grid.DefaultFontName, StringComparison.OrdinalIgnoreCase));

            bool explicitFontSize = capturedSize.HasValue &&
                (!grid.DefaultFontSizePt.HasValue ||
                 Math.Abs(capturedSize.Value - grid.DefaultFontSizePt.Value) > 0.25f);

            // Filter unchanged default black text colour on body cells so we don't hardcode #000000 unnecessarily
            FilterUnchangedDefaultTextColor(oddBody, grid.DefaultTextColorHex);
            if (evenBody != null) FilterUnchangedDefaultTextColor(evenBody, grid.DefaultTextColorHex);

            bool anyBorders = tableBorders.HasAnyExplicit() ||
                HasExplicitZoneBorder(headerZone) ||
                HasExplicitZoneBorder(totalRowZone) ||
                HasExplicitZoneBorder(firstColZone);
            bool anyShading = HasExplicitZoneFill(headerZone) ||
                HasExplicitZoneFill(oddBody) ||
                HasExplicitZoneFill(evenBody) ||
                HasExplicitZoneFill(totalRowZone) ||
                HasExplicitZoneFill(firstColZone);

            return new TableFormatPreset
            {
                Id = string.Empty,
                Name = string.IsNullOrWhiteSpace(presetName) ? "Captured Table Format" : presetName.Trim(),
                SourceHost = grid.SourceHost.ToString(),
                CapturedUtc = DateTimeOffset.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ"),
                CaptureMode = grid.CaptureMode,
                Borders = tableBorders,
                Padding = grid.Padding?.Clone(),
                AllowAutoFit = grid.AllowAutoFit,
                RepeatHeaderRow = grid.RepeatHeaderRow,
                HeaderRow = headerZone,
                BodyOddRow = oddBody,
                BodyEvenRow = evenBody,
                TotalRow = totalRowZone,
                FirstColumn = firstColZone,
                HasAlternatingRows = hasBanding,
                HasDistinctTotalRow = hasDistinctTotalRow,
                HasDistinctFirstColumn = hasDistinctFirstCol,
                TotalRowDetectionReason = totalRowReason,
                FirstColumnDetectionReason = firstColReason,
                Options = new TableApplyOptions
                {
                    ApplyBorders = anyBorders,
                    ApplyShading = anyShading,
                    ApplyPaddingAndSpacing = true,
                    ApplyTextStyle = true,
                    ApplyFontFamily = explicitFontFamily,
                    ApplyFontSize = explicitFontSize,
                    ApplyLayoutFlags = grid.RepeatHeaderRow.HasValue || grid.AllowAutoFit.HasValue,
                    SmartNumericAlignment = true,
                    TotalRowMode = TotalRowApplyMode.AutoDetect,
                    ApplyFirstColumn = hasDistinctFirstCol
                }
            };
        }

        /// <summary>
        /// Decides whether a target table's last row should receive Total Row styling under <see cref="TotalRowApplyMode.AutoDetect"/>.
        /// Matches common financial/summary row labels in the first non-empty cell or existing bold/bordered last-row emphasis.
        /// </summary>
        public static bool LooksLikeTargetTotalRow(IList<string> lastRowCellTexts, bool lastRowAlreadyBoldOrBordered)
        {
            if (lastRowAlreadyBoldOrBordered) return true;
            if (lastRowCellTexts == null || lastRowCellTexts.Count == 0) return false;
            foreach (string raw in lastRowCellTexts)
            {
                string clean = CleanCellText(raw);
                if (clean.Length == 0) continue;
                return TotalRowLeadRegex.IsMatch(clean);
            }
            return false;
        }

        private static string CleanCellText(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return string.Empty;
            return raw.Replace("\r", " ").Replace("\n", " ").Replace("\a", " ").Replace("\u00A0", " ").Trim();
        }

        private static TableZoneSpec BuildZoneFromCells(
            List<SampledCellStyle> cells,
            TableBordersSpec tableBorders,
            bool isHeaderRow,
            bool isLastRow,
            bool isFirstCol)
        {
            var zone = new TableZoneSpec();
            if (cells == null || cells.Count == 0) return zone;

            // Fill colour majority (prefer explicit fills; treat explicit transparent/clear as ClearFill)
            var fills = cells.Select(c => !string.IsNullOrWhiteSpace(c.FillHex) ? c.FillHex.ToUpperInvariant() : (c.HasExplicitNoFill ? "__CLEAR__" : string.Empty))
                .Where(s => s.Length > 0).ToList();
            string domFill = MajorityString(fills);
            if (domFill == "__CLEAR__")
            {
                zone.ClearFill = true;
            }
            else if (!string.IsNullOrEmpty(domFill))
            {
                zone.FillHex = domFill;
            }

            // Text properties: sample non-empty text cells first (falling back to all cells if table is blank)
            var textCells = cells.Where(c => CleanCellText(c.Text).Length > 0).ToList();
            if (textCells.Count == 0) textCells = cells;

            zone.TextColorHex = MajorityString(textCells.Select(c => (c.TextColorHex ?? string.Empty).ToUpperInvariant()).Where(s => s.Length > 0).ToList());
            zone.FontName = MajorityString(textCells.Select(c => c.FontName ?? string.Empty).Where(s => s.Length > 0).ToList());
            zone.FontSizePt = MajorityNullableFloat(textCells.Where(c => c.FontSizePt.HasValue).Select(c => c.FontSizePt.Value).ToList());
            zone.Bold = MajorityNullableBool(textCells.Where(c => c.Bold.HasValue).Select(c => c.Bold.Value).ToList());
            zone.Italic = MajorityNullableBool(textCells.Where(c => c.Italic.HasValue).Select(c => c.Italic.Value).ToList());
            zone.HorizontalAlign = MajorityNullableEnum(textCells.Where(c => c.HorizontalAlign.HasValue).Select(c => c.HorizontalAlign.Value).ToList());
            zone.VerticalAlign = MajorityNullableEnum(cells.Where(c => c.VerticalAlign.HasValue).Select(c => c.VerticalAlign.Value).ToList());
            zone.SpaceBeforePt = MajorityNullableFloat(cells.Where(c => c.SpaceBeforePt.HasValue).Select(c => c.SpaceBeforePt.Value).ToList());
            zone.SpaceAfterPt = MajorityNullableFloat(cells.Where(c => c.SpaceAfterPt.HasValue).Select(c => c.SpaceAfterPt.Value).ToList());

            // Zone edge borders: only record borders that differ meaningfully from table-level defaults!
            BorderRuleSpec domTop = MajorityBorder(cells.Select(c => c.TopBorder).ToList());
            BorderRuleSpec domBottom = MajorityBorder(cells.Select(c => c.BottomBorder).ToList());
            BorderRuleSpec domRight = MajorityBorder(cells.Select(c => c.RightBorder).ToList());
            BorderRuleSpec domLeft = MajorityBorder(cells.Select(c => c.LeftBorder).ToList());

            if (isHeaderRow)
            {
                if (domBottom != null && domBottom.IsExplicit && !BorderRuleSpec.VisuallyEqual(domBottom, tableBorders.InsideH))
                {
                    zone.BottomBorder = domBottom.Clone();
                }
                if (domTop != null && domTop.IsExplicit && !BorderRuleSpec.VisuallyEqual(domTop, tableBorders.Top))
                {
                    zone.TopBorder = domTop.Clone();
                }
            }
            else if (isLastRow)
            {
                if (domTop != null && domTop.IsExplicit && !BorderRuleSpec.VisuallyEqual(domTop, tableBorders.InsideH))
                {
                    zone.TopBorder = domTop.Clone();
                }
                if (domBottom != null && domBottom.IsExplicit && !BorderRuleSpec.VisuallyEqual(domBottom, tableBorders.Bottom))
                {
                    zone.BottomBorder = domBottom.Clone();
                }
            }
            else if (isFirstCol)
            {
                if (domRight != null && domRight.IsExplicit && !BorderRuleSpec.VisuallyEqual(domRight, tableBorders.InsideV))
                {
                    zone.RightBorder = domRight.Clone();
                }
                if (domLeft != null && domLeft.IsExplicit && !BorderRuleSpec.VisuallyEqual(domLeft, tableBorders.Left))
                {
                    zone.LeftBorder = domLeft.Clone();
                }
            }
            else
            {
                // Ordinary body row: preserve any explicit top/bottom cell borders if table-level InsideH wasn't set
                if (domTop != null && domTop.IsExplicit && !BorderRuleSpec.VisuallyEqual(domTop, tableBorders.InsideH))
                {
                    zone.TopBorder = domTop.Clone();
                }
                if (domBottom != null && domBottom.IsExplicit && !BorderRuleSpec.VisuallyEqual(domBottom, tableBorders.InsideH))
                {
                    zone.BottomBorder = domBottom.Clone();
                }
            }

            return zone;
        }

        private static List<string> CollectTotalRowDifferences(
            TableZoneSpec lastAll,
            TableZoneSpec lastBodyCols,
            TableZoneSpec oddBody,
            TableZoneSpec evenBody,
            TableBordersSpec tableBorders)
        {
            var reasons = new List<string>();

            bool bodyBold = oddBody.Bold == true || (evenBody != null && evenBody.Bold == true);
            if ((lastBodyCols.Bold == true || lastAll.Bold == true) && !bodyBold)
            {
                reasons.Add("Bold text");
            }

            string lastFill = FirstNonEmpty(lastBodyCols.FillHex, lastAll.FillHex);
            if (!string.IsNullOrEmpty(lastFill) &&
                !string.Equals(lastFill, oddBody.FillHex ?? string.Empty, StringComparison.OrdinalIgnoreCase) &&
                (evenBody == null || !string.Equals(lastFill, evenBody.FillHex ?? string.Empty, StringComparison.OrdinalIgnoreCase)))
            {
                reasons.Add("Fill " + lastFill);
            }

            BorderRuleSpec topRule = lastAll.TopBorder ?? lastBodyCols.TopBorder;
            if (topRule != null && topRule.IsExplicit && topRule.Kind != BorderLineKind.None &&
                !BorderRuleSpec.VisuallyEqual(topRule, tableBorders.InsideH) &&
                !BorderRuleSpec.VisuallyEqual(topRule, oddBody.TopBorder))
            {
                reasons.Add("Top border " + topRule.Describe());
            }

            BorderRuleSpec bottomRule = lastAll.BottomBorder ?? lastBodyCols.BottomBorder;
            if (bottomRule != null && bottomRule.IsExplicit && bottomRule.Kind != BorderLineKind.None &&
                (!BorderRuleSpec.VisuallyEqual(bottomRule, tableBorders.Bottom) || bottomRule.Kind == BorderLineKind.Double) &&
                !BorderRuleSpec.VisuallyEqual(bottomRule, oddBody.BottomBorder))
            {
                reasons.Add("Bottom border " + bottomRule.Describe());
            }

            string lastTextColor = FirstNonEmpty(lastBodyCols.TextColorHex, lastAll.TextColorHex);
            if (!string.IsNullOrEmpty(lastTextColor) &&
                !string.Equals(lastTextColor, oddBody.TextColorHex ?? string.Empty, StringComparison.OrdinalIgnoreCase) &&
                (evenBody == null || !string.Equals(lastTextColor, evenBody.TextColorHex ?? string.Empty, StringComparison.OrdinalIgnoreCase)))
            {
                reasons.Add("Text " + lastTextColor);
            }

            return reasons;
        }

        private static List<string> CollectFirstColDifferences(
            TableZoneSpec col1,
            TableZoneSpec otherCols,
            TableBordersSpec tableBorders)
        {
            var reasons = new List<string>();

            if (col1.Bold == true && otherCols.Bold != true)
            {
                reasons.Add("Bold labels");
            }

            if (!string.IsNullOrEmpty(col1.FillHex) &&
                !string.Equals(col1.FillHex, otherCols.FillHex ?? string.Empty, StringComparison.OrdinalIgnoreCase))
            {
                reasons.Add("Fill " + col1.FillHex);
            }

            if (col1.RightBorder != null && col1.RightBorder.IsExplicit && col1.RightBorder.Kind != BorderLineKind.None &&
                !BorderRuleSpec.VisuallyEqual(col1.RightBorder, tableBorders.InsideV))
            {
                reasons.Add("Right divider " + col1.RightBorder.Describe());
            }

            if (!string.IsNullOrEmpty(col1.TextColorHex) &&
                !string.Equals(col1.TextColorHex, otherCols.TextColorHex ?? string.Empty, StringComparison.OrdinalIgnoreCase))
            {
                reasons.Add("Text " + col1.TextColorHex);
            }

            return reasons;
        }

        private static bool IsBandDistinct(TableZoneSpec odd, TableZoneSpec even)
        {
            if (odd == null || even == null) return false;
            if (!string.Equals(odd.FillHex ?? string.Empty, even.FillHex ?? string.Empty, StringComparison.OrdinalIgnoreCase))
            {
                if (!string.IsNullOrEmpty(odd.FillHex) || !string.IsNullOrEmpty(even.FillHex)) return true;
            }
            if (!string.Equals(odd.TextColorHex ?? string.Empty, even.TextColorHex ?? string.Empty, StringComparison.OrdinalIgnoreCase))
            {
                if (!string.IsNullOrEmpty(odd.TextColorHex) || !string.IsNullOrEmpty(even.TextColorHex)) return true;
            }
            return false;
        }

        private static void FilterUnchangedDefaultTextColor(TableZoneSpec zone, string defaultTextHex)
        {
            if (zone == null || string.IsNullOrWhiteSpace(zone.TextColorHex)) return;
            string defHex = string.IsNullOrWhiteSpace(defaultTextHex) ? "#000000" : defaultTextHex;
            if (string.Equals(zone.TextColorHex, defHex, StringComparison.OrdinalIgnoreCase))
            {
                zone.TextColorHex = string.Empty;
            }
        }

        private static bool HasExplicitZoneBorder(TableZoneSpec z)
        {
            if (z == null) return false;
            return (z.TopBorder != null && z.TopBorder.IsExplicit) ||
                   (z.BottomBorder != null && z.BottomBorder.IsExplicit) ||
                   (z.LeftBorder != null && z.LeftBorder.IsExplicit) ||
                   (z.RightBorder != null && z.RightBorder.IsExplicit);
        }

        private static bool HasExplicitZoneFill(TableZoneSpec z)
        {
            return z != null && (!string.IsNullOrWhiteSpace(z.FillHex) || z.ClearFill);
        }

        private static string FirstNonEmpty(string a, string b)
        {
            return !string.IsNullOrWhiteSpace(a) ? a : (!string.IsNullOrWhiteSpace(b) ? b : string.Empty);
        }

        private static string MajorityString(List<string> values)
        {
            if (values == null || values.Count == 0) return string.Empty;
            var best = values.GroupBy(v => v, StringComparer.OrdinalIgnoreCase)
                .OrderByDescending(g => g.Count())
                .First();
            return best.Count() * 2 >= values.Count ? best.Key : string.Empty;
        }

        private static bool? MajorityNullableBool(List<bool> values)
        {
            if (values == null || values.Count == 0) return null;
            int trues = values.Count(v => v);
            int falses = values.Count - trues;
            if (trues > falses && trues * 2 >= values.Count) return true;
            if (falses > trues && falses * 2 >= values.Count) return false;
            if (trues == values.Count) return true;
            if (falses == values.Count) return false;
            return null;
        }

        private static float? MajorityNullableFloat(List<float> values)
        {
            if (values == null || values.Count == 0) return null;
            var best = values.GroupBy(v => Math.Round(v, 1))
                .OrderByDescending(g => g.Count())
                .First();
            return best.Count() * 2 >= values.Count ? (float?)Convert.ToSingle(best.Key) : null;
        }

        private static T? MajorityNullableEnum<T>(List<T> values) where T : struct
        {
            if (values == null || values.Count == 0) return null;
            var best = values.GroupBy(v => v)
                .OrderByDescending(g => g.Count())
                .First();
            return best.Count() * 2 >= values.Count ? (T?)best.Key : null;
        }

        private static BorderRuleSpec MajorityBorder(List<BorderRuleSpec> borders)
        {
            if (borders == null || borders.Count == 0) return null;
            int explicitCount = 0;
            var reps = new List<BorderRuleSpec>(4);
            var counts = new List<int>(4);
            for (int i = 0; i < borders.Count; i++)
            {
                BorderRuleSpec b = borders[i];
                if (b == null || !b.IsExplicit) continue;
                explicitCount++;
                int found = -1;
                for (int k = 0; k < reps.Count; k++)
                {
                    if (BorderRuleSpec.VisuallyEqual(reps[k], b))
                    {
                        found = k;
                        break;
                    }
                }
                if (found >= 0)
                {
                    counts[found]++;
                }
                else
                {
                    reps.Add(b);
                    counts.Add(1);
                }
            }

            if (explicitCount == 0 || explicitCount * 2 < borders.Count) return null;
            BorderRuleSpec best = null;
            int bestCount = 0;
            for (int k = 0; k < reps.Count; k++)
            {
                if (counts[k] > bestCount)
                {
                    bestCount = counts[k];
                    best = reps[k];
                }
            }
            return bestCount * 2 >= explicitCount ? best : null;
        }
    }
}
