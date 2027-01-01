using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using OKO.ComInterop;
using OKO.Core.Excel.Audit;

namespace OKO.Excel.Audit
{
    /// <summary>
    /// Fast, strictly read-only Excel COM snapshotter that captures the active workbook into a pure
    /// <see cref="WorkbookSnapshot"/> via chunked 2D <c>object[,]</c> array reads (<c>Formula2</c>,
    /// <c>Value2</c>) with Office 2019 fallbacks, full modern <c>XlCVError</c> HRESULT decoding,
    /// block-subdivided hidden-row/col &amp; merged-cell probes, optional <c>compareOnly</c> fast path,
    /// Edit Mode (<c>0x800AC472</c>) rethrow, and deterministic COM RCW cleanup.
    /// Never modifies cells, styles, sheets, visibility, or workbook dirty state.
    /// </summary>
    internal static class ExcelWorkbookSnapshotter
    {
        private const int ExcelEditModeHResult = unchecked((int)0x800AC472);
        private const int RpcCallRejectedHResult = unchecked((int)0x80010001);
        private const int ChunkRows = 2000;
        private const int MaxScanRows = 15000;
        private const int MaxScanCols = 400;

        private static readonly Dictionary<int, string> ExcelComErrorCodes = new Dictionary<int, string>
        {
            { -2146826288, "#NULL!" },
            { -2146826281, "#DIV/0!" },
            { -2146826273, "#VALUE!" },
            { -2146826265, "#REF!" },
            { -2146826259, "#NAME?" },
            { -2146826252, "#NUM!" },
            { -2146826246, "#N/A" },
            { -2146826245, "#GETTING_DATA" },
            { -2146826243, "#SPILL!" },
            { -2146826242, "#CONNECT!" },
            { -2146826241, "#BLOCKED!" },
            { -2146826240, "#UNKNOWN!" },
            { -2146826239, "#FIELD!" },
            { -2146826238, "#CALC!" }
        };

        public static WorkbookSnapshot CaptureActiveWorkbook(dynamic app, WorkbookAuditOptions options = null, bool compareOnly = false)
        {
            var opts = options ?? new WorkbookAuditOptions();
            if (app == null) throw new InvalidOperationException("No active Excel application.");
            dynamic wb = null;
            dynamic activeSheet = null;
            try
            {
                wb = app.ActiveWorkbook;
                if (wb == null) throw new InvalidOperationException("No active workbook is open.");

                // Probe wb.Name directly first so Excel Edit Mode (0x800AC472) fails fast instead of returning an empty snapshot!
                string wbName = Convert.ToString(wb.Name) ?? "Workbook";
                string activeSheetName = string.Empty;
                try
                {
                    activeSheet = app.ActiveSheet;
                    if (activeSheet != null) activeSheetName = Convert.ToString(activeSheet.Name) ?? string.Empty;
                }
                catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }

                var snap = new WorkbookSnapshot
                {
                    WorkbookName = wbName,
                    FullPath = SafeString(() => wb.FullName) ?? string.Empty,
                    ActiveSheetName = activeSheetName,
                    IsLiveSession = true,
                    CapturedUtc = DateTime.UtcNow
                };

                try
                {
                    snap.IsDate1904 = Convert.ToBoolean(wb.Date1904);
                }
                catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }

                try
                {
                    snap.HasVbaProject = Convert.ToBoolean(wb.HasVBProject);
                }
                catch (Exception ex) when (!IsExcelBusyOrEditMode(ex))
                {
                    snap.HasVbaProject = snap.WorkbookName.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase) ||
                                         snap.WorkbookName.EndsWith(".xlsb", StringComparison.OrdinalIgnoreCase);
                }

                // Capture workbook LinkSources (external Excel links)
                try
                {
                    object links = wb.LinkSources(1); // xlExcelLinks = 1
                    if (links is Array arr)
                    {
                        foreach (object item in arr)
                        {
                            string s = Convert.ToString(item);
                            if (!string.IsNullOrWhiteSpace(s)) snap.ExternalLinkSources.Add(s);
                        }
                    }
                }
                catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }

                // Capture Defined Names via indexed loop with deterministic RCW release
                dynamic wbNames = null;
                try
                {
                    wbNames = wb.Names;
                    int nameCount = Convert.ToInt32(wbNames.Count);
                    for (int i = 1; i <= nameCount; i++)
                    {
                        dynamic nm = null;
                        try
                        {
                            nm = wbNames[i];
                            string fullName = Convert.ToString(nm.Name) ?? string.Empty;
                            if (string.IsNullOrWhiteSpace(fullName)) continue;
                            string scopeSheet = string.Empty;
                            string localName = fullName;
                            int bang = fullName.LastIndexOf('!');
                            if (bang > 0)
                            {
                                scopeSheet = fullName.Substring(0, bang).Trim('\'').Replace("''", "'");
                                localName = fullName.Substring(bang + 1);
                            }
                            string refersTo = (SafeString(() => nm.RefersTo) ?? string.Empty).Trim();
                            if (!string.IsNullOrEmpty(refersTo) && !refersTo.StartsWith("=", StringComparison.Ordinal))
                            {
                                refersTo = "=" + refersTo;
                            }
                            refersTo = ExcelFormulaReferenceParser.StripXlfnOutsideStrings(
                                ExcelFormulaReferenceParser.NormalizeM365OperatorsOutsideStrings(refersTo), stripXlpm: true);
                            bool visible = true;
                            try { visible = Convert.ToBoolean(nm.Visible); }
                            catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }
                            snap.DefinedNames.Add(new DefinedNameSnapshot
                            {
                                Name = localName,
                                ScopeSheet = scopeSheet,
                                RefersTo = refersTo,
                                Visible = visible
                            });
                        }
                        catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }
                        finally
                        {
                            ComHelper.SafeRelease((object)nm);
                        }
                    }
                }
                catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }
                finally
                {
                    ComHelper.SafeRelease((object)wbNames);
                }

                // Capture Worksheets via indexed loop with deterministic RCW release.
                // When Scan Active Sheet is requested, capture only the active worksheet's grid (with lightweight stubs
                // for other sheets if needed) unless the active sheet is a Chart sheet, in which case capture all sheets.
                dynamic worksheets = null;
                try
                {
                    worksheets = wb.Worksheets;
                    int wsCount = Convert.ToInt32(worksheets.Count);
                    bool filterToActiveSheet = !compareOnly &&
                        opts.Scope == AuditScanScope.ActiveSheet &&
                        !string.IsNullOrWhiteSpace(opts.ActiveSheetName);
                    bool activeSheetMatched = false;

                    if (filterToActiveSheet)
                    {
                        for (int idx = 1; idx <= wsCount; idx++)
                        {
                            dynamic ws = null;
                            try
                            {
                                ws = worksheets[idx];
                                string wsName = SafeString(() => ws.Name) ?? string.Empty;
                                if (string.Equals(wsName, opts.ActiveSheetName, StringComparison.OrdinalIgnoreCase))
                                {
                                    activeSheetMatched = true;
                                    var sheetSnap = CaptureWorksheet(ws, idx, opts.MaxCellsPerSheet, compareOnly);
                                    snap.Sheets.Add(sheetSnap);
                                    if (sheetSnap.WasTruncated)
                                    {
                                        snap.Warnings.Add($"Sheet '{sheetSnap.Name}' exceeded scan limits ({MaxScanRows:N0} rows, {MaxScanCols:N0} cols, or {opts.MaxCellsPerSheet:N0} cells) and was capped for responsiveness.");
                                    }
                                    break;
                                }
                            }
                            catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }
                            finally
                            {
                                ComHelper.SafeRelease((object)ws);
                            }
                        }
                    }

                    if (!activeSheetMatched)
                    {
                        for (int idx = 1; idx <= wsCount; idx++)
                        {
                            dynamic ws = null;
                            try
                            {
                                ws = worksheets[idx];
                                var sheetSnap = CaptureWorksheet(ws, idx, opts.MaxCellsPerSheet, compareOnly);
                                snap.Sheets.Add(sheetSnap);
                                if (sheetSnap.WasTruncated)
                                {
                                    snap.Warnings.Add($"Sheet '{sheetSnap.Name}' exceeded scan limits ({MaxScanRows:N0} rows, {MaxScanCols:N0} cols, or {opts.MaxCellsPerSheet:N0} cells) and was capped for responsiveness.");
                                }
                            }
                            catch (Exception ex) when (!IsExcelBusyOrEditMode(ex))
                            {
                                snap.Warnings.Add($"Could not inspect sheet #{idx}: {ex.Message}");
                            }
                            finally
                            {
                                ComHelper.SafeRelease((object)ws);
                            }
                        }
                    }
                }
                catch (Exception ex) when (!IsExcelBusyOrEditMode(ex))
                {
                    snap.Warnings.Add($"Could not enumerate worksheets: {ex.Message}");
                }
                finally
                {
                    ComHelper.SafeRelease((object)worksheets);
                }

                return snap;
            }
            finally
            {
                ComHelper.SafeRelease((object)activeSheet);
                ComHelper.SafeRelease((object)wb);
            }
        }

        private static SheetSnapshot CaptureWorksheet(dynamic ws, int index, int maxCells, bool compareOnly)
        {
            var snap = new SheetSnapshot
            {
                Name = SafeString(() => ws.Name) ?? ("Sheet" + index),
                Index = index
            };

            // Fail CLOSED on visibility errors (only xlSheetVisible == -1 counts as Visible!)
            try
            {
                int vis = Convert.ToInt32(ws.Visible);
                snap.Visibility = vis == -1 ? SheetVisibilityKind.Visible
                                : vis == 2 ? SheetVisibilityKind.VeryHidden
                                : SheetVisibilityKind.Hidden;
            }
            catch (Exception ex) when (!IsExcelBusyOrEditMode(ex))
            {
                snap.Visibility = SheetVisibilityKind.Hidden;
            }

            if (!compareOnly)
            {
                try { snap.IsProtected = Convert.ToBoolean(ws.ProtectContents); } catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }
                try { snap.HasAutoFilter = Convert.ToBoolean(ws.AutoFilterMode); } catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }
                snap.TableCount = SafeCollectionCount(() => ws.ListObjects);
                snap.PivotTableCount = SafeCollectionCount(() => ws.PivotTables());
                snap.CommentCount = SafeCollectionCount(() => ws.Comments) + SafeCollectionCount(() => ws.CommentsThreaded);
            }

            dynamic used = null;
            dynamic usedRows = null;
            dynamic usedCols = null;
            dynamic wsCells = null;
            try
            {
                used = ws.UsedRange;
                if (used == null) return snap;

                int baseRow = 1;
                int baseCol = 1;
                int rowCount = 0;
                int colCount = 0;
                try { baseRow = Convert.ToInt32(used.Row); } catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }
                try { baseCol = Convert.ToInt32(used.Column); } catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }
                try { usedRows = used.Rows; rowCount = Convert.ToInt32(usedRows.Count); } catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }
                try { usedCols = used.Columns; colCount = Convert.ToInt32(usedCols.Count); } catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }

                snap.UsedRangeRowCount = baseRow + rowCount - 1;
                snap.UsedRangeColCount = baseCol + colCount - 1;
                if (rowCount <= 0 || colCount <= 0) return snap;

                if (!compareOnly)
                {
                    snap.ConditionalFormatCount = SafeCollectionCount(() => used.FormatConditions);
                }

                int scanRows = Math.Min(rowCount, MaxScanRows);
                int scanCols = Math.Min(colCount, MaxScanCols);
                snap.ScannedMaxRow = baseRow + scanRows - 1;
                snap.ScannedMaxCol = baseCol + scanCols - 1;
                if (scanRows < rowCount || scanCols < colCount)
                {
                    snap.WasTruncated = true;
                }

                // Read in horizontal chunks (up to 2,000 rows per chunk) to avoid 300-600 MB transient LOH spikes!
                wsCells = SafeGet(() => ws.Cells);
                int captured = 0;

                if (scanRows <= ChunkRows && scanCols == colCount && scanRows == rowCount)
                {
                    captured = ReadRangeChunk(used, baseRow, baseCol, maxCells, captured, snap, compareOnly);
                }
                else if (wsCells != null)
                {
                    for (int rowOffset = 0; rowOffset < scanRows && !snap.WasTruncated; rowOffset += ChunkRows)
                    {
                        int chunkH = Math.Min(ChunkRows, scanRows - rowOffset);
                        int r1 = baseRow + rowOffset;
                        int r2 = r1 + chunkH - 1;
                        int c1 = baseCol;
                        int c2 = baseCol + scanCols - 1;

                        dynamic topLeft = null;
                        dynamic botRight = null;
                        dynamic chunkRng = null;
                        try
                        {
                            topLeft = wsCells[r1, c1];
                            botRight = wsCells[r2, c2];
                            chunkRng = ws.Range[topLeft, botRight];
                            captured = ReadRangeChunk(chunkRng, r1, c1, maxCells, captured, snap, compareOnly);
                        }
                        catch (Exception ex) when (!IsExcelBusyOrEditMode(ex))
                        {
                            // Fallback to reading used directly if fake/host doesn't implement Range[c1, c2]
                            if (rowOffset == 0)
                            {
                                captured = ReadRangeChunk(used, baseRow, baseCol, maxCells, captured, snap, compareOnly);
                            }
                            break;
                        }
                        finally
                        {
                            ComHelper.SafeRelease((object)chunkRng);
                            ComHelper.SafeRelease((object)botRight);
                            ComHelper.SafeRelease((object)topLeft);
                        }
                    }
                }
                else
                {
                    captured = ReadRangeChunk(used, baseRow, baseCol, maxCells, captured, snap, compareOnly);
                }

                // Skip hidden-row/col & merged-cell hygiene probes when capturing strictly for Workbook Compare!
                if (!compareOnly)
                {
                    int probeRowStart = Math.Max(1, snap.MinRow > 0 ? snap.MinRow : baseRow);
                    int probeRowEnd = Math.Min(probeRowStart + 999, Math.Max(snap.MaxRow, baseRow + Math.Min(scanRows, 200) - 1));
                    int probeColStart = Math.Max(1, snap.MinCol > 0 ? snap.MinCol : baseCol);
                    int probeColEnd = Math.Min(probeColStart + 149, Math.Max(snap.MaxCol, baseCol + Math.Min(scanCols, 50) - 1));

                    snap.HiddenRowCount = CountHiddenRowsFast(ws, probeRowStart, probeRowEnd);
                    snap.HiddenColCount = CountHiddenColsFast(ws, probeColStart, probeColEnd);
                    ProbeMergedCellsFast(ws, wsCells, used, snap, probeRowStart, Math.Min(probeRowStart + 299, probeRowEnd), probeColStart, Math.Min(probeColStart + 39, probeColEnd));
                }
            }
            finally
            {
                ComHelper.SafeRelease((object)wsCells);
                ComHelper.SafeRelease((object)usedCols);
                ComHelper.SafeRelease((object)usedRows);
                ComHelper.SafeRelease((object)used);
            }

            return snap;
        }

        private static int ReadRangeChunk(dynamic range, int baseRow, int baseCol, int maxCells, int captured, SheetSnapshot snap, bool compareOnly)
        {
            object rawValues = SafeGet(() => range.Value2);
            object rawFormulas = SafeGet(() => range.Formula2) ?? SafeGet(() => range.Formula);

            bool is2D = rawValues is object[,] || rawFormulas is object[,];
            if (is2D)
            {
                var vals2d = rawValues as object[,];
                var fml2d = rawFormulas as object[,];

                int rLo = vals2d != null ? vals2d.GetLowerBound(0) : fml2d.GetLowerBound(0);
                int rHi = vals2d != null ? vals2d.GetUpperBound(0) : fml2d.GetUpperBound(0);
                int cLo = vals2d != null ? vals2d.GetLowerBound(1) : fml2d.GetLowerBound(1);
                int cHi = vals2d != null ? vals2d.GetUpperBound(1) : fml2d.GetUpperBound(1);

                // Skip 3rd bulk COM read (Formula2R1C1) in compareOnly mode (WorkbookDiffEngine rarely needs R1C1)!
                object[,] r1c12d = null;
                if (!compareOnly && ChunkHasAnyFormula(fml2d, rLo, rHi, cLo, cHi))
                {
                    object rawR1C1 = SafeGet(() => range.Formula2R1C1) ?? SafeGet(() => range.FormulaR1C1);
                    r1c12d = rawR1C1 as object[,];
                }

                for (int r = rLo; r <= rHi; r++)
                {
                    int excelRow = baseRow + (r - rLo);
                    for (int c = cLo; c <= cHi; c++)
                    {
                        int excelCol = baseCol + (c - cLo);
                        object vObj = vals2d != null ? vals2d[r, c] : null;
                        object fObj = fml2d != null ? fml2d[r, c] : null;
                        object rcObj = r1c12d != null ? r1c12d[r, c] : null;

                        CellSnapshot cell = BuildCellSnapshot(excelRow, excelCol, vObj, fObj, rcObj);
                        if (cell == null) continue;

                        if (captured >= maxCells)
                        {
                            snap.WasTruncated = true;
                            return captured;
                        }
                        snap.SetCell(cell);
                        captured++;
                    }
                }
            }
            else
            {
                object rawR1C1 = null;
                if (!compareOnly && rawFormulas is string fs && fs.StartsWith("=", StringComparison.Ordinal))
                {
                    rawR1C1 = SafeGet(() => range.Formula2R1C1) ?? SafeGet(() => range.FormulaR1C1);
                }
                CellSnapshot single = BuildCellSnapshot(baseRow, baseCol, rawValues, rawFormulas, rawR1C1);
                if (single != null)
                {
                    if (captured >= maxCells)
                    {
                        snap.WasTruncated = true;
                        return captured;
                    }
                    snap.SetCell(single);
                    captured++;
                }
            }

            return captured;
        }

        private static bool ChunkHasAnyFormula(object[,] fml2d, int rLo, int rHi, int cLo, int cHi)
        {
            if (fml2d == null) return false;
            for (int r = rLo; r <= rHi; r++)
            {
                for (int c = cLo; c <= cHi; c++)
                {
                    if (fml2d[r, c] is string s && s.Length > 0 && s[0] == '=') return true;
                }
            }
            return false;
        }

        /// <summary>
        /// Uses block-level Range.Hidden probes (1 COM call returns false when zero rows are hidden;
        /// subdivides 50-row blocks only when Excel returns DBNull/mixed). Releases every intermediate RCW.
        /// </summary>
        private static int CountHiddenRowsFast(dynamic ws, int startRow, int endRow)
        {
            if (startRow > endRow) return 0;
            dynamic allRowsBand = null;
            try
            {
                allRowsBand = ws.Range[$"{startRow}:{endRow}"];
                object wholeState = allRowsBand.Hidden;
                if (wholeState is bool bWhole) return bWhole ? (endRow - startRow + 1) : 0;
            }
            catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { return 0; }
            finally
            {
                ComHelper.SafeRelease((object)allRowsBand);
            }

            int hiddenCount = 0;
            const int blockSize = 50;
            dynamic wsRows = null;
            try
            {
                wsRows = ws.Rows;
                for (int r1 = startRow; r1 <= endRow; r1 += blockSize)
                {
                    int r2 = Math.Min(endRow, r1 + blockSize - 1);
                    dynamic band = null;
                    try
                    {
                        band = ws.Range[$"{r1}:{r2}"];
                        object st = band.Hidden;
                        if (st is bool b)
                        {
                            if (b) hiddenCount += (r2 - r1 + 1);
                            continue;
                        }
                    }
                    catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { continue; }
                    finally
                    {
                        ComHelper.SafeRelease((object)band);
                    }

                    // Mixed block -> inspect individual rows with RCW cleanup
                    for (int r = r1; r <= r2; r++)
                    {
                        dynamic rowObj = null;
                        try
                        {
                            rowObj = wsRows[r];
                            if (Convert.ToBoolean(rowObj.Hidden)) hiddenCount++;
                        }
                        catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { break; }
                        finally
                        {
                            ComHelper.SafeRelease((object)rowObj);
                        }
                    }
                }
            }
            catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }
            finally
            {
                ComHelper.SafeRelease((object)wsRows);
            }
            return hiddenCount;
        }

        private static int CountHiddenColsFast(dynamic ws, int startCol, int endCol)
        {
            if (startCol > endCol) return 0;
            string colSpan = $"{ExcelFormulaReferenceParser.ColumnIndexToLetters(startCol)}:{ExcelFormulaReferenceParser.ColumnIndexToLetters(endCol)}";
            dynamic allColsBand = null;
            try
            {
                allColsBand = ws.Range[colSpan];
                object wholeState = allColsBand.Hidden;
                if (wholeState is bool bWhole) return bWhole ? (endCol - startCol + 1) : 0;
            }
            catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { return 0; }
            finally
            {
                ComHelper.SafeRelease((object)allColsBand);
            }

            int hiddenCount = 0;
            const int blockSize = 25;
            dynamic wsCols = null;
            try
            {
                wsCols = ws.Columns;
                for (int c1 = startCol; c1 <= endCol; c1 += blockSize)
                {
                    int c2 = Math.Min(endCol, c1 + blockSize - 1);
                    string bSpan = $"{ExcelFormulaReferenceParser.ColumnIndexToLetters(c1)}:{ExcelFormulaReferenceParser.ColumnIndexToLetters(c2)}";
                    dynamic band = null;
                    try
                    {
                        band = ws.Range[bSpan];
                        object st = band.Hidden;
                        if (st is bool b)
                        {
                            if (b) hiddenCount += (c2 - c1 + 1);
                            continue;
                        }
                    }
                    catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { continue; }
                    finally
                    {
                        ComHelper.SafeRelease((object)band);
                    }

                    for (int c = c1; c <= c2; c++)
                    {
                        dynamic colObj = null;
                        try
                        {
                            colObj = wsCols[c];
                            if (Convert.ToBoolean(colObj.Hidden)) hiddenCount++;
                        }
                        catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { break; }
                        finally
                        {
                            ComHelper.SafeRelease((object)colObj);
                        }
                    }
                }
            }
            catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }
            finally
            {
                ComHelper.SafeRelease((object)wsCols);
            }
            return hiddenCount;
        }

        /// <summary>
        /// Block-subdivided merged-cell detector: checks 25-row bands then single rows before touching individual cells,
        /// skipping horizontally across merged columns and releasing every intermediate COM RCW.
        /// Eliminates 12,000-COM-call UI freezes when a sheet has a single title banner merge!
        /// </summary>
        private static void ProbeMergedCellsFast(
            dynamic ws,
            dynamic wsCells,
            dynamic used,
            SheetSnapshot snap,
            int rStart,
            int rEnd,
            int cStart,
            int cEnd)
        {
            if (wsCells == null || rStart > rEnd || cStart > cEnd) return;
            try
            {
                object wholeMc = used.MergeCells;
                if (wholeMc is bool bw && !bw) return; // Zero merges on entire sheet in 1 COM call!
            }
            catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { return; }

            var seenMerges = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            const int bandHeight = 25;

            for (int b1 = rStart; b1 <= rEnd && seenMerges.Count < 40; b1 += bandHeight)
            {
                int b2 = Math.Min(rEnd, b1 + bandHeight - 1);
                if (!RangeHasAnyMerge(ws, b1, cStart, b2, cEnd)) continue;

                for (int r = b1; r <= b2 && seenMerges.Count < 40; r++)
                {
                    if (!RangeHasAnyMerge(ws, r, cStart, r, cEnd)) continue;

                    for (int c = cStart; c <= cEnd && seenMerges.Count < 40; )
                    {
                        dynamic cell = null;
                        dynamic mergeArea = null;
                        dynamic mergeCols = null;
                        int step = 1;
                        try
                        {
                            cell = wsCells[r, c];
                            if (Convert.ToBoolean(cell.MergeCells))
                            {
                                mergeArea = cell.MergeArea;
                                string addr = (Convert.ToString(mergeArea.Address) ?? string.Empty).Replace("$", string.Empty);
                                if (!string.IsNullOrEmpty(addr) && seenMerges.Add(addr))
                                {
                                    snap.MergedAreaCount++;
                                    snap.MergedAreas.Add(addr);
                                }
                                try
                                {
                                    mergeCols = mergeArea.Columns;
                                    int spanCols = Convert.ToInt32(mergeCols.Count);
                                    if (spanCols > 1) step = spanCols;
                                }
                                catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { }
                            }
                        }
                        catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { break; }
                        finally
                        {
                            ComHelper.SafeRelease((object)mergeCols);
                            ComHelper.SafeRelease((object)mergeArea);
                            ComHelper.SafeRelease((object)cell);
                        }
                        c += step;
                    }
                }
            }
        }

        private static bool RangeHasAnyMerge(dynamic ws, int r1, int c1, int r2, int c2)
        {
            dynamic rng = null;
            try
            {
                rng = ws.Range[ExcelFormulaReferenceParser.FormatRangeAddress(r1, c1, r2, c2)];
                object mc = rng.MergeCells;
                return mc == null || mc is DBNull || (mc is bool b && b);
            }
            catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { return false; }
            finally
            {
                ComHelper.SafeRelease((object)rng);
            }
        }

        private static int SafeCollectionCount(Func<dynamic> getCollection)
        {
            dynamic col = null;
            try
            {
                col = getCollection();
                return col != null ? Convert.ToInt32(col.Count) : 0;
            }
            catch (Exception ex) when (!IsExcelBusyOrEditMode(ex))
            {
                return 0;
            }
            finally
            {
                ComHelper.SafeRelease((object)col);
            }
        }

        private static CellSnapshot BuildCellSnapshot(int row, int col, object valueObj, object formulaObj, object r1c1Obj)
        {
            string formulaStr = formulaObj as string;
            bool hasFormula = !string.IsNullOrEmpty(formulaStr) && formulaStr.StartsWith("=", StringComparison.Ordinal);

            bool hasValue = valueObj != null && !(valueObj is DBNull);
            if (!hasFormula && !hasValue) return null;
            if (!hasFormula && valueObj is string emptyCheck && emptyCheck.Length == 0) return null;

            var cell = new CellSnapshot
            {
                Row = row,
                Col = col,
                Formula = hasFormula ? ExcelFormulaReferenceParser.StripXlfnOutsideStrings(formulaStr, stripXlpm: true) : string.Empty,
                FormulaR1C1 = hasFormula && r1c1Obj is string rcStr && rcStr.StartsWith("=", StringComparison.Ordinal)
                    ? ExcelFormulaReferenceParser.StripXlfnOutsideStrings(rcStr, stripXlpm: true)
                    : string.Empty
            };

            if (!hasValue)
            {
                cell.ValueKind = CellValueKind.Empty;
                return cell;
            }

            // Decode Excel COM VT_ERROR HRESULTs (all 14 classic + modern M365 errors + 0x800A0000 catch-all!)
            if (valueObj is int errInt)
            {
                if (ExcelComErrorCodes.TryGetValue(errInt, out string errName))
                {
                    cell.ValueKind = CellValueKind.Error;
                    cell.ErrorText = errName;
                    cell.DisplayValue = errName;
                    return cell;
                }
                if (((uint)errInt & 0xFFFF0000u) == 0x800A0000u)
                {
                    cell.ValueKind = CellValueKind.Error;
                    cell.ErrorText = "#ERROR!";
                    cell.DisplayValue = "#ERROR!";
                    return cell;
                }
                cell.ValueKind = CellValueKind.Number;
                cell.NumericValue = errInt;
                cell.DisplayValue = errInt.ToString(CultureInfo.InvariantCulture);
                return cell;
            }

            if (valueObj is string txt)
            {
                // Genuine Excel COM cell errors always arrive as int VT_ERROR HRESULTs above;
                // literal string values (including text "'#N/A" or =IF(...,"#N/A",...)) stay Text to match Open XML!
                cell.ValueKind = CellValueKind.Text;
                cell.DisplayValue = txt;
                return cell;
            }

            if (valueObj is double dVal)
            {
                cell.ValueKind = CellValueKind.Number;
                cell.NumericValue = dVal;
                cell.DisplayValue = dVal.ToString("G15", CultureInfo.InvariantCulture);
                return cell;
            }
            if (valueObj is decimal decVal)
            {
                double dv = (double)decVal;
                cell.ValueKind = CellValueKind.Number;
                cell.NumericValue = dv;
                cell.DisplayValue = decVal.ToString("G", CultureInfo.InvariantCulture);
                return cell;
            }
            if (valueObj is float fVal)
            {
                cell.ValueKind = CellValueKind.Number;
                cell.NumericValue = fVal;
                cell.DisplayValue = fVal.ToString("G", CultureInfo.InvariantCulture);
                return cell;
            }
            if (valueObj is long lVal)
            {
                cell.ValueKind = CellValueKind.Number;
                cell.NumericValue = lVal;
                cell.DisplayValue = lVal.ToString(CultureInfo.InvariantCulture);
                return cell;
            }
            if (valueObj is bool bVal)
            {
                cell.ValueKind = CellValueKind.Boolean;
                cell.DisplayValue = bVal ? "TRUE" : "FALSE";
                return cell;
            }
            if (valueObj is DateTime dtVal)
            {
                cell.ValueKind = CellValueKind.Number;
                cell.NumericValue = dtVal.ToOADate();
                cell.DisplayValue = dtVal.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                return cell;
            }

            cell.ValueKind = CellValueKind.Text;
            cell.DisplayValue = Convert.ToString(valueObj, CultureInfo.InvariantCulture) ?? string.Empty;
            return cell;
        }

        private static bool IsExcelBusyOrEditMode(Exception ex)
        {
            if (ex is COMException comEx)
            {
                return comEx.ErrorCode == ExcelEditModeHResult || comEx.ErrorCode == RpcCallRejectedHResult;
            }
            return ex?.InnerException is COMException inner &&
                   (inner.ErrorCode == ExcelEditModeHResult || inner.ErrorCode == RpcCallRejectedHResult);
        }

        private static string SafeString(Func<object> getter)
        {
            try { return Convert.ToString(getter()); }
            catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { return null; }
        }

        private static object SafeGet(Func<object> getter)
        {
            try { return getter(); }
            catch (Exception ex) when (!IsExcelBusyOrEditMode(ex)) { return null; }
        }
    }
}
