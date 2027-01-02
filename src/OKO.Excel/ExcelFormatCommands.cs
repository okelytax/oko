using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Excel;

namespace OKO.Excel
{
    /// <summary>
    /// Implements all scope-aware number formatting, suffix case/spacing, Replace matching formats,
    /// bidirectional Basis points conversion with recovery sheet, and Convert amounts to text commands for Excel.
    /// </summary>
    internal sealed class ExcelFormatCommands
    {
        private readonly ExcelController _ctrl;
        private string _lastNegSelectionKey;
        private int _negCycleIndex;
        private string _lastDrCrSelectionKey;
        private DebitCreditStyle _lastDrCrStyle = DebitCreditStyle.Off;
        private string _lastArrowSelectionKey;
        private MovementArrowStyle _lastArrowStyle = MovementArrowStyle.Off;
        private List<string> _cachedSampleFormats;
        private string _cachedSampleKey;

        public ExcelFormatCommands(ExcelController ctrl)
        {
            _ctrl = ctrl;
        }

        public void InvalidateFormatSampleCache()
        {
            _cachedSampleFormats = null;
            _cachedSampleKey = null;
        }

        /// <summary>
        /// Resets all stateful click-toggle cycles and cached format samples whenever the user moves to another cell/sheet/workbook.
        /// </summary>
        public void ResetSelectionToggleState()
        {
            _cachedSampleFormats = null;
            _cachedSampleKey = null;
            _lastNegSelectionKey = null;
            _negCycleIndex = 0;
            _lastDrCrSelectionKey = null;
            _lastDrCrStyle = DebitCreditStyle.Off;
            _lastArrowSelectionKey = null;
            _lastArrowStyle = MovementArrowStyle.Off;
        }

        // ---- Scope resolution ----

        public bool TryResolveTableColumnDataBody(out dynamic dataBodyRange, out string reason)
        {
            dataBodyRange = null;
            reason = null;
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                reason = "No range is selected.";
                return false;
            }
            try
            {
                dynamic lo = rng.Cells[1, 1].ListObject;
                if (lo == null)
                {
                    reason = "Selection is not inside an Excel Table.";
                    return false;
                }
                if (Convert.ToInt32(rng.Areas.Count) != 1 || Convert.ToInt32(rng.Columns.Count) != 1)
                {
                    reason = "Select cells within a single table column.";
                    return false;
                }
                int tableFirstCol = Convert.ToInt32(lo.Range.Column);
                int selCol = Convert.ToInt32(rng.Column);
                int colIndex = selCol - tableFirstCol + 1;
                if (colIndex < 1 || colIndex > Convert.ToInt32(lo.ListColumns.Count))
                {
                    reason = "Selection is outside table column bounds.";
                    return false;
                }
                dynamic col = lo.ListColumns[colIndex];
                dynamic body = col.DataBodyRange;
                if (body == null)
                {
                    reason = "Selected table column has no data body rows.";
                    return false;
                }
                dataBodyRange = body;
                return true;
            }
            catch
            {
                reason = "Selection does not unambiguously identify a single Excel Table column.";
                return false;
            }
        }

        public bool TryResolvePivotDataField(out dynamic pivotField, out string reason)
        {
            pivotField = null;
            reason = null;
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                reason = "No range is selected.";
                return false;
            }
            try
            {
                // Requires a single selected PivotTable value cell (xlPivotCellValue = 0)
                if (Convert.ToInt32(rng.Areas.Count) != 1 || Convert.ToInt64(rng.CountLarge) != 1)
                {
                    reason = "Select a single PivotTable value cell.";
                    return false;
                }
                dynamic pcell = rng.Cells[1, 1].PivotCell;
                if (pcell == null)
                {
                    reason = "Selection is not inside a PivotTable.";
                    return false;
                }
                int cellType = Convert.ToInt32(pcell.PivotCellType);
                if (cellType != 0) // xlPivotCellValue = 0
                {
                    reason = "Select a single PivotTable data value cell (not a heading, subtotal, or grand total).";
                    return false;
                }
                dynamic df = pcell.DataField;
                if (df == null)
                {
                    reason = "No PivotTable value field found for the selected cell.";
                    return false;
                }
                pivotField = df;
                return true;
            }
            catch
            {
                reason = "Selection is not inside an eligible PivotTable value cell.";
                return false;
            }
        }

        private List<string> SampleActiveFormats()
        {
            if (_cachedSampleFormats != null && _ctrl.HasAppEventsHook)
            {
                return _cachedSampleFormats;
            }
            string cacheKey = _ctrl.GetSelectionKey() + "|" + _ctrl.Scope;
            if (_cachedSampleFormats != null && string.Equals(cacheKey, _cachedSampleKey, StringComparison.Ordinal))
            {
                return _cachedSampleFormats;
            }
            var list = new List<string>();
            try
            {
                if (_ctrl.Scope == ExcelFormatScope.PivotValueField)
                {
                    if (TryResolvePivotDataField(out dynamic pf, out _))
                    {
                        list.Add(Convert.ToString(pf.NumberFormat) ?? "General");
                    }
                    _cachedSampleFormats = list;
                    _cachedSampleKey = cacheKey;
                    return list;
                }

                dynamic target = null;
                if (_ctrl.Scope == ExcelFormatScope.TableColumn)
                {
                    if (!TryResolveTableColumnDataBody(out target, out _)) return list;
                }
                else
                {
                    if (!_ctrl.TryGetSelectedRange(out target)) return list;
                }

                object uniform = target.NumberFormat;
                if (uniform != null && !(uniform is DBNull))
                {
                    list.Add(Convert.ToString(uniform) ?? "General");
                    _cachedSampleFormats = list;
                    _cachedSampleKey = cacheKey;
                    return list;
                }

                int seen = 0;
                foreach (dynamic area in target.Areas)
                {
                    foreach (dynamic cell in area.Cells)
                    {
                        list.Add(Convert.ToString(cell.NumberFormat) ?? "General");
                        if (++seen >= 64)
                        {
                            _cachedSampleFormats = list;
                            _cachedSampleKey = cacheKey;
                            return list;
                        }
                    }
                }
            }
            catch { }
            _cachedSampleFormats = list;
            _cachedSampleKey = cacheKey;
            return list;
        }

        public string GetScaleButtonLabel(ScaleUnit unit)
        {
            var formats = SampleActiveFormats();
            if (formats.Count == 0) return unit.ToString();
            return NumberFormatEngine.GetNextScaleLabel(formats, unit);
        }

        public string GetDecimalsButtonLabel()
        {
            var formats = SampleActiveFormats();
            if (formats.Count == 0) return "Decimals";
            return NumberFormatEngine.GetNextDecimalLabel(formats);
        }

        public string GetNegativesButtonLabel()
        {
            string key = _ctrl.GetSelectionKey() + "|" + _ctrl.Scope;
            int nextIdx = string.Equals(key, _lastNegSelectionKey, StringComparison.Ordinal)
                ? (_negCycleIndex + 1) % 3
                : 0;
            switch (nextIdx)
            {
                case 0: return "Negatives ( )";
                case 1: return "Negatives (-)";
                default: return "Negatives (- *)";
            }
        }

        public string GetCurrencyButtonLabel()
        {
            var formats = SampleActiveFormats();
            if (formats.Count == 0) return "Currency";
            string sym = string.IsNullOrWhiteSpace(_ctrl.Profile.DefaultCurrencySymbol) ? "$" : _ctrl.Profile.DefaultCurrencySymbol;
            CurrencyStyle next = NumberFormatEngine.GetNextCurrencyStyle(formats);
            switch (next)
            {
                case CurrencyStyle.Adjacent: return $"Currency ({sym})";
                case CurrencyStyle.LeftAligned: return $"Currency ({sym} *)";
                default: return "Currency (off)";
            }
        }

        public string GetPercentButtonLabel()
        {
            var formats = SampleActiveFormats();
            if (formats.Count == 0) return "Percent (.00%)";
            return NumberFormatEngine.GetNextPercentLabel(formats);
        }

        public string GetFormatSupertip(string tag)
        {
            string scopeDesc = _ctrl.GetScopeMenuLabel();
            string sym = string.IsNullOrWhiteSpace(_ctrl.Profile.DefaultCurrencySymbol) ? "$" : _ctrl.Profile.DefaultCurrencySymbol;
            switch (tag)
            {
                case "ScaleThousands": return $"Cycle thousands scaling (k suffix, hidden suffix, unscaled). {scopeDesc}.";
                case "ScaleMillions": return $"Cycle millions scaling (m suffix, hidden suffix, unscaled). {scopeDesc}.";
                case "ScaleBillions": return $"Cycle billions scaling (b suffix, bn suffix, hidden suffix, unscaled). {scopeDesc}.";
                case "ScaleTrillions": return $"Cycle trillions scaling (t suffix, hidden suffix, unscaled). {scopeDesc}.";
                case "Decimals": return $"Cycle 0, 1, and 2 decimal places while preserving currency, scaling, and colours. {scopeDesc}.";
                case "Negatives": return $"Cycle parentheses, adjacent minus, and left-aligned minus. {scopeDesc}.";
                case "Currency": return $"Cycle adjacent '{sym}', left-aligned '{sym} *', and no currency symbol. {scopeDesc}.";
                case "Percent": return $"Apply accounting percentage formatting and cycle 2, 0, and 1 decimal places while preserving colours and negative style. {scopeDesc}.";
                default: return scopeDesc;
            }
        }

        public string GetZerosMenuLabel()
        {
            var formats = SampleActiveFormats();
            if (formats.Count == 0) return "Zeros";
            ZeroDisplayMode mode = NumberFormatEngine.DetectZeroMode(formats);
            switch (mode)
            {
                case ZeroDisplayMode.Zero: return "Zeros: 0";
                case ZeroDisplayMode.Dash: return "Zeros: Dash";
                case ZeroDisplayMode.Nil: return "Zeros: Nil";
                case ZeroDisplayMode.Blank: return "Zeros: Blank";
                default: return "Zeros: Mixed";
            }
        }

        public string GetZeroMixedLabel()
        {
            var formats = SampleActiveFormats();
            if (formats.Count == 0) return "Mixed (read-only)";
            ZeroDisplayMode mode = NumberFormatEngine.DetectZeroMode(formats);
            return mode == ZeroDisplayMode.Mixed ? "Mixed (active - read-only)" : "Mixed (read-only)";
        }

        // ---- Command Execution ----

        public void Execute(string tag)
        {
            if (tag == "BasisPoints")
            {
                ExecuteBasisPoints();
                return;
            }
            if (tag == "ConvertAmountsToText")
            {
                ExecuteConvertAmountsToText();
                return;
            }

            if (!_ctrl.EnsureFinanceFormatSetupForCurrentWorkbook())
            {
                return;
            }

            string currSymbol = _ctrl.Profile.DefaultCurrencySymbol;
            var sampleFormats = SampleActiveFormats();

            switch (tag)
            {
                case "ScaleThousands":
                    RunScaleCycle(ScaleUnit.Thousands, sampleFormats);
                    break;
                case "ScaleMillions":
                    RunScaleCycle(ScaleUnit.Millions, sampleFormats);
                    break;
                case "ScaleBillions":
                    RunScaleCycle(ScaleUnit.Billions, sampleFormats);
                    break;
                case "ScaleTrillions":
                    RunScaleCycle(ScaleUnit.Trillions, sampleFormats);
                    break;
                case "Unscaled":
                    ApplyTransformToScope(f => NumberFormatEngine.ApplyScale(f, ScaleUnit.None, false));
                    break;
                case "SuffixCase":
                    ApplyTransformToScope(NumberFormatEngine.ToggleScaleSuffixCase);
                    break;
                case "SuffixSpacing":
                    ApplyTransformToScope(NumberFormatEngine.ToggleScaleSuffixSpacing);
                    break;
                case "Decimals":
                    int nextDp = NumberFormatEngine.GetNextDecimalTarget(sampleFormats);
                    ApplyTransformToScope(f => NumberFormatEngine.SetDecimalPlaces(f, nextDp));
                    break;
                case "DateFormat":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.DateIso);
                    break;
                case "Negatives":
                    RunNegativeCycle();
                    break;
                case "Currency":
                    CurrencyStyle nextCurr = NumberFormatEngine.GetNextCurrencyStyle(sampleFormats);
                    ApplyTransformToScope(f => NumberFormatEngine.ApplyCurrencyStyle(f, nextCurr, currSymbol));
                    break;
                case "Percent":
                    int nextPctDp = NumberFormatEngine.GetNextPercentDecimalTarget(sampleFormats);
                    ApplyTransformToScope(f => NumberFormatEngine.ApplyPercentStyle(f, nextPctDp));
                    break;
                case "DrCr":
                    RunDrCrCycle(sampleFormats);
                    break;
                case "Arrows":
                    RunArrowsCycle(sampleFormats);
                    break;
                case "FinanceDefault":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.FinanceDefault);
                    break;
                case "General":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.General);
                    break;
                case "Number0Dp":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.Number0Dp);
                    break;
                case "Number2Dp":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.Number2Dp);
                    break;
                case "Currency0Dp":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.Currency0Dp);
                    break;
                case "Currency2Dp":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.Currency2Dp);
                    break;
                case "Percent0Dp":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.Percent0Dp);
                    break;
                case "Percent2Dp":
                    ApplyExplicitToScope(ExplicitNumberFormatKind.Percent2Dp);
                    break;
            }
        }

        public void ExecuteZero(string tag)
        {
            if (!Enum.TryParse(tag, true, out ZeroDisplayMode mode) || mode == ZeroDisplayMode.Mixed)
            {
                return;
            }
            if (!_ctrl.EnsureFinanceFormatSetupForCurrentWorkbook())
            {
                return;
            }
            ApplyTransformToScope(f => NumberFormatEngine.SetZeroDisplayMode(f, mode));
        }

        private void RunScaleCycle(ScaleUnit unit, List<string> sampleFormats)
        {
            ScaleTransition next = NumberFormatEngine.DetermineNextScaleTransition(sampleFormats, unit);
            ApplyTransformToScope(f => NumberFormatEngine.ApplyScale(f, next.Unit, next.IncludeSuffix, next.UseLongBillionsSuffix));
        }

        private void RunNegativeCycle()
        {
            string key = _ctrl.GetSelectionKey() + "|" + _ctrl.Scope;
            var styles = new[] { NegativeStyle.Parentheses, NegativeStyle.AdjacentMinus, NegativeStyle.LeftAlignedMinus };
            if (!string.Equals(key, _lastNegSelectionKey, StringComparison.Ordinal))
            {
                _lastNegSelectionKey = key;
                _negCycleIndex = 0;
            }
            else
            {
                _negCycleIndex = (_negCycleIndex + 1) % styles.Length;
            }
            NegativeStyle chosen = styles[_negCycleIndex];
            ApplyTransformToScope(f => NumberFormatEngine.ApplyNegativeStyle(f, chosen));
        }

        private void RunDrCrCycle(List<string> sampleFormats)
        {
            string key = _ctrl.GetSelectionKey() + "|" + _ctrl.Scope;
            DebitCreditStyle current = string.Equals(key, _lastDrCrSelectionKey, StringComparison.Ordinal)
                ? _lastDrCrStyle
                : (sampleFormats.Count > 0 ? NumberFormatEngine.DetectDebitCreditStyle(sampleFormats[0]) : DebitCreditStyle.Off);
            DebitCreditStyle next = NumberFormatEngine.NextDebitCreditStyle(current);
            _lastDrCrSelectionKey = key;
            _lastDrCrStyle = next;
            ApplyTransformToScope(f => NumberFormatEngine.ApplyDebitCreditStyle(f, next));
        }

        private void RunArrowsCycle(List<string> sampleFormats)
        {
            string key = _ctrl.GetSelectionKey() + "|" + _ctrl.Scope;
            MovementArrowStyle current = string.Equals(key, _lastArrowSelectionKey, StringComparison.Ordinal)
                ? _lastArrowStyle
                : (sampleFormats.Count > 0 ? NumberFormatEngine.DetectMovementArrowStyle(sampleFormats[0]) : MovementArrowStyle.Off);
            MovementArrowStyle next = NumberFormatEngine.NextMovementArrowStyle(current);
            _lastArrowSelectionKey = key;
            _lastArrowStyle = next;
            ApplyTransformToScope(f => NumberFormatEngine.ApplyMovementArrowStyle(f, next));
        }

        private void ApplyExplicitToScope(ExplicitNumberFormatKind kind)
        {
            string explicitFmt = NumberFormatEngine.GetExplicitFormat(kind, _ctrl.Profile.DefaultCurrencySymbol);
            ApplyTransformToScope(f => new FormatTransformResult
            {
                Changed = !string.Equals(f, explicitFmt, StringComparison.Ordinal),
                OutputFormat = explicitFmt
            });
        }

        private void ApplyTransformToScope(Func<string, FormatTransformResult> transformer)
        {
            try
            {
                if (_ctrl.Scope == ExcelFormatScope.PivotValueField)
                {
                    if (!TryResolvePivotDataField(out dynamic pf, out string reason))
                    {
                        UiPrompts.ShowWarning("OKO - Pivot Value Field", reason);
                        return;
                    }
                    string current = Convert.ToString(pf.NumberFormat) ?? "General";
                    var res = transformer(current);
                    if (res.Skipped)
                    {
                        UiPrompts.ShowWarning("OKO - Number Format", res.Reason);
                        return;
                    }
                    pf.NumberFormat = res.OutputFormat;
                    try
                    {
                        dynamic dr = pf.DataRange;
                        if (dr != null) dr.NumberFormat = res.OutputFormat;
                    }
                    catch { }
                    return;
                }

                dynamic targetRange;
                if (_ctrl.Scope == ExcelFormatScope.TableColumn)
                {
                    if (!TryResolveTableColumnDataBody(out targetRange, out string reason))
                    {
                        UiPrompts.ShowWarning("OKO - Table Column", reason);
                        return;
                    }
                }
                else
                {
                    if (!_ctrl.TryGetSelectedRange(out targetRange))
                    {
                        UiPrompts.ShowWarning("OKO - Number Format", "Select cells to format.");
                        return;
                    }
                }

                if (_ctrl.ReplaceMatchingFormats)
                {
                    ExecuteReplaceMatchingFormats(targetRange, transformer);
                    return;
                }

                ApplyTransformDirectlyToRange(targetRange, transformer);
            }
            finally
            {
                InvalidateFormatSampleCache();
            }
        }

        /// <summary>
        /// Clamps full-column/full-row/full-sheet selections to the worksheet's UsedRange before per-cell iteration
        /// so selecting B:B or Ctrl+A never executes millions of COM round-trips or freezes Excel.
        /// </summary>
        private dynamic ClampAreaToUsedRangeIfLarge(dynamic area)
        {
            try
            {
                long count = Convert.ToInt64(area.CountLarge);
                if (count <= 10000) return area;
                dynamic ws = area.Worksheet;
                dynamic used = ws.UsedRange;
                if (used == null) return null;
                return _ctrl.App.Intersect(area, used);
            }
            catch
            {
                return area;
            }
        }

        private void ApplyTransformDirectlyToRange(dynamic targetRange, Func<string, FormatTransformResult> transformer)
        {
            int changed = 0;
            int skipped = 0;
            var skipReasons = new HashSet<string>();

            bool origUpdating = (bool)_ctrl.App.ScreenUpdating;
            _ctrl.App.ScreenUpdating = false;
            try
            {
                bool hasFilter = _ctrl.Scope == ExcelFormatScope.TableColumn;
                if (!hasFilter)
                {
                    try { hasFilter = Convert.ToBoolean(targetRange.Worksheet.FilterMode); } catch { }
                }

                object uniformObj = targetRange.NumberFormat;
                if (uniformObj != null && !(uniformObj is DBNull))
                {
                    string uFmt = Convert.ToString(uniformObj) ?? "General";
                    var uRes = transformer(uFmt);
                    if (uRes.Skipped)
                    {
                        UiPrompts.ShowWarning("OKO - Number Format", uRes.Reason);
                        return;
                    }
                    AssignNumberFormatIncludingHiddenRows(targetRange, uRes.OutputFormat, hasFilter);
                    return;
                }

                foreach (dynamic rawArea in targetRange.Areas)
                {
                    dynamic area = ClampAreaToUsedRangeIfLarge(rawArea);
                    if (area == null) continue;
                    int rowCount = Convert.ToInt32(area.Rows.Count);
                    int colCount = Convert.ToInt32(area.Columns.Count);
                    for (int r = 1; r <= rowCount; r++)
                    {
                        for (int c = 1; c <= colCount; c++)
                        {
                            dynamic cell = area.Cells[r, c];
                            string fmt = Convert.ToString(cell.NumberFormat) ?? "General";
                            var res = transformer(fmt);
                            if (res.Skipped)
                            {
                                skipped++;
                                if (!string.IsNullOrEmpty(res.Reason)) skipReasons.Add(res.Reason);
                            }
                            else
                            {
                                try
                                {
                                    cell.NumberFormat = res.OutputFormat;
                                    changed++;
                                }
                                catch
                                {
                                    skipped++;
                                    skipReasons.Add("Protected or unwritable cell.");
                                }
                            }
                        }
                    }
                }
            }
            finally
            {
                _ctrl.App.ScreenUpdating = origUpdating;
            }

            if (skipped > 0)
            {
                UiPrompts.ShowInfo("OKO - Partial Format Update",
                    $"Updated {changed} cell(s); skipped {skipped} cell(s).\nReasons: {string.Join("; ", skipReasons)}");
            }
        }

        private void AssignNumberFormatIncludingHiddenRows(dynamic targetRange, string numberFormat, bool checkHiddenRows)
        {
            targetRange.NumberFormat = numberFormat;
            if (!checkHiddenRows) return;

            foreach (dynamic rawArea in targetRange.Areas)
            {
                try
                {
                    dynamic area = ClampAreaToUsedRangeIfLarge(rawArea);
                    if (area == null) continue;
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
                            ws.Range[area.Cells[runStart, 1], area.Cells[r - 1, colCount]].NumberFormat = numberFormat;
                            runStart = 0;
                        }
                    }
                    if (runStart > 0)
                    {
                        ws.Range[area.Cells[runStart, 1], area.Cells[rowCount, colCount]].NumberFormat = numberFormat;
                    }
                }
                catch { }
            }
        }

        private void ExecuteReplaceMatchingFormats(dynamic seedRange, Func<string, FormatTransformResult> transformer)
        {
            // 1. Capture exact pre-change NumberFormat map (binary Ordinal) to prevent cascading matches
            var mapping = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (dynamic rawArea in seedRange.Areas)
            {
                dynamic area = ClampAreaToUsedRangeIfLarge(rawArea);
                if (area == null) continue;
                foreach (dynamic cell in area.Cells)
                {
                    string src = Convert.ToString(cell.NumberFormat) ?? "General";
                    if (!mapping.ContainsKey(src))
                    {
                        var res = transformer(src);
                        if (!res.Skipped)
                        {
                            mapping[src] = res.OutputFormat;
                        }
                    }
                }
            }

            if (mapping.Count == 0)
            {
                UiPrompts.ShowWarning("OKO - Replace Matching Formats", "No eligible source number formats were found in the selection.");
                return;
            }

            string seedSheetName = Convert.ToString(seedRange.Worksheet.Name);
            var targetSheets = new List<dynamic>();
            if (_ctrl.ReplaceAllSheets)
            {
                foreach (dynamic ws in _ctrl.App.ActiveWorkbook.Worksheets)
                {
                    targetSheets.Add(ws);
                }
            }
            else
            {
                targetSheets.Add(seedRange.Worksheet);
            }

            // 2. Scan matching cells outside the source selection itself (source selection is formatted directly)
            //    Precompute integer bounding boxes for seedRange areas to eliminate O(N) App.Intersect COM calls!
            var seedBounds = new List<Tuple<int, int, int, int>>();
            foreach (dynamic rawArea in seedRange.Areas)
            {
                try
                {
                    int r1 = Convert.ToInt32(rawArea.Row);
                    int c1 = Convert.ToInt32(rawArea.Column);
                    int r2 = r1 + Convert.ToInt32(rawArea.Rows.Count) - 1;
                    int c2 = c1 + Convert.ToInt32(rawArea.Columns.Count) - 1;
                    seedBounds.Add(Tuple.Create(r1, c1, r2, c2));
                }
                catch { }
            }

            var matchedExternalCells = new List<Tuple<object, string>>();
            foreach (dynamic ws in targetSheets)
            {
                dynamic used = ws.UsedRange;
                if (used == null) continue;
                bool isSeedSheet = string.Equals(Convert.ToString(ws.Name), seedSheetName, StringComparison.OrdinalIgnoreCase);

                int uRow = 1;
                int uCol = 1;
                int uRows = 0;
                int uCols = 0;
                try
                {
                    uRow = Convert.ToInt32(used.Row);
                    uCol = Convert.ToInt32(used.Column);
                    uRows = Convert.ToInt32(used.Rows.Count);
                    uCols = Convert.ToInt32(used.Columns.Count);
                }
                catch { }

                // Fast path: if entire UsedRange has a single uniform NumberFormat that isn't in mapping, skip the whole sheet in 1 COM call!
                try
                {
                    object wholeFmt = used.NumberFormat;
                    if (wholeFmt != null && !(wholeFmt is DBNull))
                    {
                        string uFmtStr = Convert.ToString(wholeFmt) ?? "General";
                        if (!mapping.ContainsKey(uFmtStr)) continue;
                    }
                }
                catch { }

                if (uRows > 0 && uCols > 0)
                {
                    for (int rOff = 1; rOff <= uRows; rOff++)
                    {
                        // Fast path: probe whole row NumberFormat before touching individual cells
                        try
                        {
                            dynamic rowRng = used.Rows[rOff];
                            object rowFmt = rowRng.NumberFormat;
                            if (rowFmt != null && !(rowFmt is DBNull))
                            {
                                string rowFmtStr = Convert.ToString(rowFmt) ?? "General";
                                if (!mapping.ContainsKey(rowFmtStr)) continue;
                            }
                        }
                        catch { }

                        int absRow = uRow + rOff - 1;
                        for (int cOff = 1; cOff <= uCols; cOff++)
                        {
                            int absCol = uCol + cOff - 1;
                            if (isSeedSheet && IsInsideAnyRect(seedBounds, absRow, absCol))
                            {
                                continue;
                            }

                            dynamic cell = used.Cells[rOff, cOff];
                            string fmt = Convert.ToString(cell.NumberFormat) ?? "General";
                            if (mapping.TryGetValue(fmt, out string destFmt))
                            {
                                matchedExternalCells.Add(new Tuple<object, string>((object)cell, destFmt));
                            }
                        }
                    }
                }
                else
                {
                    foreach (dynamic cell in used.Cells)
                    {
                        if (isSeedSheet)
                        {
                            int cr = 0;
                            int cc = 0;
                            try { cr = Convert.ToInt32(cell.Row); cc = Convert.ToInt32(cell.Column); } catch { }
                            if (cr > 0 && cc > 0 && IsInsideAnyRect(seedBounds, cr, cc)) continue;
                        }

                        string fmt = Convert.ToString(cell.NumberFormat) ?? "General";
                        if (mapping.TryGetValue(fmt, out string destFmt))
                        {
                            matchedExternalCells.Add(new Tuple<object, string>((object)cell, destFmt));
                        }
                    }
                }
            }

            if (_ctrl.ReplaceAllSheets || matchedExternalCells.Count > 100)
            {
                var summary = new StringBuilder();
                summary.AppendLine($"Scope: {(_ctrl.ReplaceAllSheets ? $"All worksheets ({targetSheets.Count} sheets)" : $"Active sheet ({seedSheetName})")}");
                summary.AppendLine($"Matching cells outside source selection: {matchedExternalCells.Count}");
                var detail = new StringBuilder();
                foreach (var kv in mapping)
                {
                    detail.AppendLine($"  {kv.Key}  -->  {kv.Value}");
                }
                if (!UiPrompts.ShowPreviewConfirm("OKO - Replace Matching Formats", summary.ToString(), detail.ToString()))
                {
                    return;
                }
            }

            int skippedProtected = 0;
            bool origUpdating = (bool)_ctrl.App.ScreenUpdating;
            bool origEvents = true;
            bool hasEvents = false;
            try { origEvents = Convert.ToBoolean(_ctrl.App.EnableEvents); _ctrl.App.EnableEvents = false; hasEvents = true; } catch { }
            _ctrl.App.ScreenUpdating = false;
            try
            {
                // Format source selection directly using pre-captured map
                foreach (dynamic rawArea in seedRange.Areas)
                {
                    dynamic area = ClampAreaToUsedRangeIfLarge(rawArea);
                    if (area == null) continue;
                    foreach (dynamic cell in area.Cells)
                    {
                        string src = Convert.ToString(cell.NumberFormat) ?? "General";
                        if (mapping.TryGetValue(src, out string destFmt))
                        {
                            try { cell.NumberFormat = destFmt; }
                            catch { skippedProtected++; }
                        }
                    }
                }

                // Format matching cells outside source selection, individually skipping protected/unwritable cells
                foreach (var item in matchedExternalCells)
                {
                    dynamic cell = item.Item1;
                    try
                    {
                        cell.NumberFormat = item.Item2;
                    }
                    catch
                    {
                        skippedProtected++;
                    }
                }
            }
            finally
            {
                if (hasEvents) { try { _ctrl.App.EnableEvents = origEvents; } catch { } }
                _ctrl.App.ScreenUpdating = origUpdating;
            }

            if (skippedProtected > 0)
            {
                UiPrompts.ShowInfo("OKO - Replace Matching Formats",
                    $"Completed with {skippedProtected} protected or unwritable cell(s) skipped.");
            }
        }

        private static bool IsInsideAnyRect(List<Tuple<int, int, int, int>> rects, int row, int col)
        {
            for (int i = 0; i < rects.Count; i++)
            {
                var r = rects[i];
                if (row >= r.Item1 && row <= r.Item3 && col >= r.Item2 && col <= r.Item4) return true;
            }
            return false;
        }

        // ---- Basis points… (Bidirectional conversion with recovery sheet & guards) ----

        private void ExecuteBasisPoints()
        {
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("OKO - Basis Points", "Select cells first.");
                return;
            }

            BasisPointsChoice choice = UiPrompts.PromptBasisPoints();
            if (choice == BasisPointsChoice.Cancel) return;

            if (choice == BasisPointsChoice.DisplaySuffixOnly)
            {
                if (!_ctrl.EnsureFinanceFormatSetupForCurrentWorkbook())
                {
                    return;
                }
                ApplyTransformToScope(NumberFormatEngine.ApplyBasisPointsDisplaySuffix);
                return;
            }

            bool toBps = choice == BasisPointsChoice.ConvertRate;
            dynamic ws = rng.Worksheet;
            dynamic wb = ws.Parent;

            // Block protected sheet
            try
            {
                if (Convert.ToBoolean(ws.ProtectContents))
                {
                    UiPrompts.ShowWarning("OKO - Basis Points", "The active worksheet is protected. Unprotect it before converting basis points.");
                    return;
                }
            }
            catch { }

            // Block worksheet with a local-scope _BasisPoint name
            try
            {
                foreach (dynamic nm in ws.Names)
                {
                    string rawName = Convert.ToString(nm.Name) ?? string.Empty;
                    int bang = rawName.LastIndexOf('!');
                    string localName = bang >= 0 ? rawName.Substring(bang + 1) : rawName;
                    if (string.Equals(localName, "_BasisPoint", StringComparison.OrdinalIgnoreCase))
                    {
                        UiPrompts.ShowError("OKO - Local Name Conflict",
                            $"Worksheet '{ws.Name}' defines a worksheet-local '_BasisPoint' name. Conversion was stopped to protect local formulas.");
                        return;
                    }
                }
            }
            catch { }

            // Ensure workbook-level _BasisPoint = =10000 (create if absent; block if incompatible)
            bool hasWorkbookScaleName = false;
            try
            {
                foreach (dynamic nm in wb.Names)
                {
                    string nmStr = Convert.ToString(nm.Name) ?? string.Empty;
                    if (string.Equals(nmStr, "_BasisPoint", StringComparison.OrdinalIgnoreCase))
                    {
                        string refers = (Convert.ToString(nm.RefersTo) ?? string.Empty).Trim();
                        if (refers == "=10000")
                        {
                            hasWorkbookScaleName = true;
                        }
                        else
                        {
                            UiPrompts.ShowError("OKO - Incompatible Constant",
                                $"The workbook already defines '_BasisPoint' as '{refers}' instead of '=10000'. Conversion was blocked to protect existing formulas.");
                            return;
                        }
                    }
                }
            }
            catch { }

            // Collect eligible cells across original selection (including hidden/filtered rows; never using Scope or Replace Matching)
            var eligible = new List<Tuple<object, string, bool, object, string, string>>(); // cell, addr, isFormula, origContent, newContentOrFormula, origFmt
            int skipped = 0;

            foreach (dynamic rawArea in rng.Areas)
            {
                dynamic area = ClampAreaToUsedRangeIfLarge(rawArea);
                if (area == null) continue;
                foreach (dynamic cell in area.Cells)
                {
                    try
                    {
                        // Skip merged cells
                        if (Convert.ToBoolean(cell.MergeCells))
                        {
                            skipped++;
                            continue;
                        }
                        // Skip array or dynamic spill formulas
                        bool isArray = false;
                        bool isSpill = false;
                        try { isArray = Convert.ToBoolean(cell.HasArray); } catch { }
                        try { isSpill = Convert.ToBoolean(cell.HasSpill); } catch { }
                        if (isArray || isSpill)
                        {
                            skipped++;
                            continue;
                        }

                        bool isError = false;
                        try { isError = (bool)_ctrl.App.WorksheetFunction.IsError(cell); } catch { }
                        object val = cell.Value2;
                        string fmt = Convert.ToString(cell.NumberFormat) ?? "General";
                        if (isError || val == null || !(val is double || val is decimal || val is int) || !NumberFormatEngine.IsSafeNumericFormat(fmt, out _))
                        {
                            skipped++;
                            continue;
                        }

                        bool hasFormula = Convert.ToBoolean(cell.HasFormula);
                        string addr = Convert.ToString(cell.Address[false, false]);

                        if (hasFormula)
                        {
                            string origFormula = Convert.ToString(cell.Formula) ?? string.Empty;
                            bool alreadyWrapped;
                            string nextFormula = toBps
                                ? NumberFormatEngine.ConvertFormulaToBasisPoints(origFormula, true, out alreadyWrapped)
                                : NumberFormatEngine.ConvertFormulaFromBasisPoints(origFormula, true, out alreadyWrapped);

                            if (alreadyWrapped)
                            {
                                skipped++;
                                continue;
                            }
                            eligible.Add(Tuple.Create((object)cell, addr, true, (object)origFormula, nextFormula, fmt));
                        }
                        else
                        {
                            // Skip numeric values already formatted as bps when converting rates -> bps
                            if (toBps && NumberFormatEngine.IsBasisPointsFormat(fmt))
                            {
                                skipped++;
                                continue;
                            }
                            double numVal = Convert.ToDouble(val);
                            double converted = toBps ? numVal * 10000.0 : numVal / 10000.0;
                            eligible.Add(Tuple.Create((object)cell, addr, false, val, converted.ToString("R", System.Globalization.CultureInfo.InvariantCulture), fmt));
                        }
                    }
                    catch
                    {
                        skipped++;
                    }
                }
            }

            if (eligible.Count == 0)
            {
                UiPrompts.ShowInfo("OKO - Basis Points", $"No eligible cells found to convert ({skipped} skipped).");
                return;
            }

            string dirLabel = toBps ? "rates to basis points (×10,000)" : "basis points to decimal rates (÷10,000)";
            string msg = $"Convert {eligible.Count} eligible cell(s) from {dirLabel} using workbook name '_BasisPoint'? ({skipped} skipped.)\n\n" +
                         "A recovery worksheet 'OKO_Bps_Recovery' will record original values/formulas and formats before writing. Excel Undo will be cleared.";
            if (!UiPrompts.ShowConfirm("OKO - Confirm Basis Points Conversion", msg))
            {
                return;
            }

            if (!hasWorkbookScaleName)
            {
                try
                {
                    dynamic added = wb.Names.Add("_BasisPoint", "=10000");
                    try { added.Comment = "Basis-point multiplier 10,000 (0.01 = 100 bps)."; } catch { }
                }
                catch (Exception ex)
                {
                    UiPrompts.ShowError("OKO - Basis Points", "Could not create workbook name '_BasisPoint': " + ex.Message);
                    return;
                }
            }

            // Record recovery sheet BEFORE writing and verify every write
            dynamic recoveryWs = GetOrCreateBackupSheet(wb, "OKO_Bps_Recovery");
            int nextRow = Convert.ToInt32(recoveryWs.Cells[recoveryWs.Rows.Count, 1].End(-4162).Row) + 1;
            string stamp = TimeService.FormatLocalTimestamp(TimeService.NowUtc, _ctrl.ActiveTimeZone);
            string sheetName = Convert.ToString(ws.Name);

            int failedWrites = 0;
            bool origUpdating = (bool)_ctrl.App.ScreenUpdating;
            bool origEvents = true;
            bool hasEvents = false;
            object origCalc = null;
            bool hasCalc = false;
            try { origEvents = Convert.ToBoolean(_ctrl.App.EnableEvents); _ctrl.App.EnableEvents = false; hasEvents = true; } catch { }
            try { origCalc = _ctrl.App.Calculation; _ctrl.App.Calculation = -4135; hasCalc = true; } catch { } // xlCalculationManual
            _ctrl.App.ScreenUpdating = false;
            try
            {
                // Bulk-write recovery table BEFORE mutating any target cells (reduces 10*N COM calls to 2 COM calls)
                int count = eligible.Count;
                int startLogRow = nextRow;
                object[,] logBlock = new object[count, 5];
                for (int idx = 0; idx < count; idx++)
                {
                    var item = eligible[idx];
                    logBlock[idx, 0] = stamp;
                    logBlock[idx, 1] = sheetName;
                    logBlock[idx, 2] = item.Item2;
                    logBlock[idx, 3] = Convert.ToString(item.Item4);
                    logBlock[idx, 4] = item.Item6;
                }
                WriteRecoveryBlock(recoveryWs, startLogRow, logBlock);

                for (int idx = 0; idx < count; idx++)
                {
                    var item = eligible[idx];
                    dynamic cell = item.Item1;
                    bool isFormula = item.Item3;
                    object origContent = item.Item4;
                    string nextStr = item.Item5;
                    string origFmt = item.Item6;
                    int logRow = startLogRow + idx;

                    try
                    {
                        if (isFormula)
                        {
                            cell.Formula = nextStr;
                            string verify = Convert.ToString(cell.Formula) ?? string.Empty;
                            if (!string.Equals(verify, nextStr, StringComparison.OrdinalIgnoreCase))
                            {
                                throw new InvalidOperationException("Formula write verification mismatch.");
                            }
                        }
                        else
                        {
                            double targetDouble = double.Parse(nextStr, System.Globalization.CultureInfo.InvariantCulture);
                            cell.Value2 = targetDouble;
                            double verify = Convert.ToDouble(cell.Value2);
                            if (Math.Abs(verify - targetDouble) > Math.Max(1e-9, Math.Abs(targetDouble) * 1e-9))
                            {
                                throw new InvalidOperationException("Numeric write verification mismatch.");
                            }
                        }

                        var fmtRes = toBps
                            ? NumberFormatEngine.ApplyBasisPointsDisplaySuffix(origFmt)
                            : NumberFormatEngine.RemoveBasisPointsDisplaySuffix(origFmt);
                        if (!fmtRes.Skipped)
                        {
                            cell.NumberFormat = fmtRes.OutputFormat;
                        }
                    }
                    catch (Exception writeEx)
                    {
                        failedWrites++;
                        // Attempt immediate restoration from recorded original
                        try
                        {
                            if (isFormula) cell.Formula = Convert.ToString(origContent);
                            else cell.Value2 = origContent;
                            cell.NumberFormat = origFmt;
                            recoveryWs.Cells[logRow, 6].Value2 = "FAILED & RESTORED: " + writeEx.Message;
                        }
                        catch
                        {
                            recoveryWs.Cells[logRow, 6].Value2 = "FAILED (RESTORE UNVERIFIED): " + writeEx.Message;
                        }
                    }
                }
            }
            finally
            {
                if (hasCalc) { try { _ctrl.App.Calculation = origCalc; } catch { } }
                if (hasEvents) { try { _ctrl.App.EnableEvents = origEvents; } catch { } }
                _ctrl.App.ScreenUpdating = origUpdating;
            }

            if (failedWrites > 0)
            {
                UiPrompts.ShowWarning("OKO - Basis Points Conversion",
                    $"Completed with {failedWrites} write failure(s) recorded and restored where possible. Inspect 'OKO_Bps_Recovery'.");
            }
        }

        // ---- Convert amounts to text… ----

        private void ExecuteConvertAmountsToText()
        {
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("OKO - Convert Amounts", "Select cells to convert.");
                return;
            }

            ConvertAmountsOptions opts = UiPrompts.PromptConvertAmounts(showPlainGeneralOptIn: true);
            if (!opts.Confirmed) return;

            var planned = new List<Tuple<object, string, string, string>>();
            int skippedCount = 0;
            var previewLines = new StringBuilder();

            foreach (dynamic rawArea in rng.Areas)
            {
                dynamic area = ClampAreaToUsedRangeIfLarge(rawArea);
                if (area == null) continue;
                foreach (dynamic cell in area.Cells)
                {
                    string addr = Convert.ToString(cell.Address[false, false]);
                    bool hasFormula = false;
                    try { hasFormula = (bool)cell.HasFormula; } catch { }
                    if (hasFormula)
                    {
                        skippedCount++;
                        continue;
                    }

                    bool isErr = false;
                    try { isErr = (bool)_ctrl.App.WorksheetFunction.IsError(cell); } catch { }
                    if (isErr)
                    {
                        skippedCount++;
                        continue;
                    }

                    object val = cell.Value2;
                    if (val == null)
                    {
                        continue;
                    }

                    string fmt = Convert.ToString(cell.NumberFormat) ?? "General";
                    if (val is string strVal)
                    {
                        var textPrev = CurrencyAmountConverter.PreviewTextConversion(strVal, opts.ScaleUnit, opts.Decimals, addr);
                        if (textPrev.ConvertedCount > 0)
                        {
                            planned.Add(new Tuple<object, string, string, string>((object)cell, addr, strVal, textPrev.ResultText));
                            if (planned.Count <= 25)
                            {
                                previewLines.AppendLine($"{addr}: \"{strVal}\"  -->  \"{textPrev.ResultText}\"");
                            }
                        }
                        skippedCount += textPrev.SkippedCount;
                    }
                    else if (val is double dblVal)
                    {
                        if (!NumberFormatEngine.IsSafeNumericFormat(fmt, out _) || fmt.Contains("%"))
                        {
                            skippedCount++;
                            continue;
                        }

                        bool isGeneral = string.Equals(fmt.Trim(), "General", StringComparison.OrdinalIgnoreCase);
                        bool hasCurrency = NumberFormatEngine.DetectCurrencyStyle(fmt) != CurrencyStyle.None;
                        bool hasGrouping = fmt.Contains("#,##");

                        if (isGeneral && !opts.IncludePlainGeneralNumbers)
                        {
                            skippedCount++;
                            continue;
                        }
                        if (!isGeneral && !hasCurrency && !hasGrouping)
                        {
                            skippedCount++;
                            continue;
                        }

                        if (Math.Abs(dblVal) > 7.9e28)
                        {
                            skippedCount++;
                            continue;
                        }
                        string currPrefix = hasCurrency
                            ? NumberFormatEngine.ExtractCurrencySymbol(fmt, _ctrl.Profile.DefaultCurrencySymbol)
                            : string.Empty;
                        bool useParens = NumberFormatEngine.DetectNegativeStyle(fmt) == NegativeStyle.Parentheses;
                        string formatted = CurrencyAmountConverter.FormatScaledNumericValue(
                            Convert.ToDecimal(dblVal), opts.ScaleUnit, opts.Decimals, currPrefix, useParens);

                        planned.Add(new Tuple<object, string, string, string>((object)cell, addr, Convert.ToString(cell.Text), formatted));
                        if (planned.Count <= 25)
                        {
                            previewLines.AppendLine($"{addr}: {cell.Text}  -->  {formatted}");
                        }
                    }
                    else
                    {
                        skippedCount++;
                    }
                }
            }

            if (planned.Count == 0)
            {
                UiPrompts.ShowInfo("OKO - Convert Amounts",
                    $"No eligible currency or grouped amounts found ({skippedCount} item(s) skipped).");
                return;
            }

            string summary = $"Converted items: {planned.Count} | Skipped items: {skippedCount}\n" +
                             "Warning: Replacing values with scaled text clears Excel Undo. A recoverable backup sheet 'OKO_Convert_Backup' will record original values.";
            if (!UiPrompts.ShowPreviewConfirm("OKO - Preview Convert Amounts to Text", summary, previewLines.ToString()))
            {
                return;
            }

            dynamic wb = rng.Worksheet.Parent;
            dynamic backupWs = GetOrCreateBackupSheet(wb, "OKO_Convert_Backup");
            int nextRow = Convert.ToInt32(backupWs.Cells[backupWs.Rows.Count, 1].End(-4162).Row) + 1;
            string stamp = TimeService.FormatLocalTimestamp(TimeService.NowUtc, _ctrl.ActiveTimeZone);
            string srcSheetName = Convert.ToString(rng.Worksheet.Name);

            bool origUpdating = (bool)_ctrl.App.ScreenUpdating;
            bool origEvents = true;
            bool hasEvents = false;
            object origCalc = null;
            bool hasCalc = false;
            try { origEvents = Convert.ToBoolean(_ctrl.App.EnableEvents); _ctrl.App.EnableEvents = false; hasEvents = true; } catch { }
            try { origCalc = _ctrl.App.Calculation; _ctrl.App.Calculation = -4135; hasCalc = true; } catch { }
            _ctrl.App.ScreenUpdating = false;
            try
            {
                object[,] logBlock = new object[planned.Count, 5];
                for (int idx = 0; idx < planned.Count; idx++)
                {
                    var p = planned[idx];
                    dynamic cell = p.Item1;
                    logBlock[idx, 0] = stamp;
                    logBlock[idx, 1] = srcSheetName;
                    logBlock[idx, 2] = p.Item2;
                    logBlock[idx, 3] = Convert.ToString(cell.Value2);
                    logBlock[idx, 4] = Convert.ToString(cell.NumberFormat);
                }
                WriteRecoveryBlock(backupWs, nextRow, logBlock);

                foreach (var p in planned)
                {
                    dynamic cell = p.Item1;
                    try
                    {
                        cell.NumberFormat = "@";
                        cell.Value2 = p.Item4;
                    }
                    catch { }
                }
            }
            finally
            {
                if (hasCalc) { try { _ctrl.App.Calculation = origCalc; } catch { } }
                if (hasEvents) { try { _ctrl.App.EnableEvents = origEvents; } catch { } }
                _ctrl.App.ScreenUpdating = origUpdating;
            }
        }

        private static void WriteRecoveryBlock(dynamic ws, int startRow, object[,] block)
        {
            int rows = block.GetLength(0);
            int cols = block.GetLength(1);
            if (rows <= 0 || cols <= 0) return;
            try
            {
                dynamic dest = ws.Range[ws.Cells[startRow, 1], ws.Cells[startRow + rows - 1, cols]];
                dest.NumberFormat = "@";
                dest.Value2 = block;
                return;
            }
            catch { }

            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    ws.Cells[startRow + r, c + 1].NumberFormat = "@";
                    ws.Cells[startRow + r, c + 1].Value2 = block[r, c];
                }
            }
        }

        private static dynamic GetOrCreateBackupSheet(dynamic wb, string sheetName)
        {
            foreach (dynamic ws in wb.Worksheets)
            {
                if (string.Equals(Convert.ToString(ws.Name), sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    return ws;
                }
            }
            dynamic created = wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count]);
            created.Name = sheetName;
            created.Cells[1, 1].Value2 = "Timestamp";
            created.Cells[1, 2].Value2 = "Sheet";
            created.Cells[1, 3].Value2 = "Address";
            created.Cells[1, 4].Value2 = "OriginalValue";
            created.Cells[1, 5].Value2 = "OriginalNumberFormat";
            created.Cells[1, 6].Value2 = "Status";
            created.Range["A1:F1"].Font.Bold = true;
            return created;
        }
    }
}
