using System;
using System.Collections.Generic;
using System.Drawing;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Outlook;

namespace OKO.Outlook
{
    /// <summary>
    /// Implements Paste &amp; Format and Format Selection for editable HTML/RTF Classic Outlook drafts
    /// via Inspector.WordEditor / Explorer.ActiveInlineResponseWordEditor with single-Undo grouping,
    /// idempotent blank-paragraph separation, list/sign-off/hyperlink preservation, and smart executive table styling.
    /// </summary>
    internal sealed class OutlookDraftFormatter
    {
        private readonly OutlookController _ctrl;

        public OutlookDraftFormatter(OutlookController ctrl)
        {
            _ctrl = ctrl;
        }

        public void Execute(string tag, object context)
        {
            if (!_ctrl.TryResolveEditableDraft(context, out EditableDraftContext ctx, out string reason))
            {
                UiPrompts.ShowWarning("OKO - Draft Formatting", reason);
                return;
            }

            if (tag == "PasteFormat")
            {
                RunPasteAndFormat(ctx, allowOverwrite: false);
            }
            else if (tag == "PasteFormatOverwrite")
            {
                RunPasteAndFormat(ctx, allowOverwrite: true);
            }
            else if (tag == "FormatSelection")
            {
                RunFormatSelection(ctx);
            }
        }

        private static bool IsMainBodyTextSelection(dynamic sel)
        {
            try
            {
                // wdMainTextStory = 1; WdSelectionType >= 7 represents shapes / inline shapes / frames
                int storyType = Convert.ToInt32(sel.StoryType);
                int selType = Convert.ToInt32(sel.Type);
                return storyType == 1 && selType < 7;
            }
            catch
            {
                return true;
            }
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

        private void RunPasteAndFormat(EditableDraftContext ctx, bool allowOverwrite)
        {
            string dialogTitle = allowOverwrite ? "OKO - Paste & Format (Overwrite)" : "OKO - Paste & Format";
            dynamic doc = ctx.WordDocument;
            if (!TryGetDocumentSelection(doc, out dynamic sel))
            {
                UiPrompts.ShowWarning(dialogTitle, "Click inside the active email body first.");
                return;
            }

            if (!IsMainBodyTextSelection(sel))
            {
                UiPrompts.ShowWarning(dialogTitle,
                    allowOverwrite
                        ? "Select text or place the cursor in the main email body (not inside a header, footer, or shape)."
                        : "Place the cursor on a blank line in the main email body (not inside a header, footer, or shape).");
                return;
            }

            int start = Convert.ToInt32(sel.Start);
            int end = Convert.ToInt32(sel.End);
            if (!allowOverwrite)
            {
                // Require caret on a blank body line (collapsed selection on an empty paragraph)
                if (end != start)
                {
                    UiPrompts.ShowWarning(dialogTitle,
                        "Place the caret on an empty body line before using Paste & Format.");
                    return;
                }

                string currentParaText = string.Empty;
                try { currentParaText = Convert.ToString(sel.Paragraphs[1].Range.Text) ?? string.Empty; } catch { }
                if (!DraftParagraphAnalyzer.IsBlankText(currentParaText))
                {
                    UiPrompts.ShowWarning(dialogTitle,
                        "Paste & Format requires a blank body line so existing draft text is never altered.");
                    return;
                }
            }

            if (!ClipboardHelper.HasAnyPasteableContent(out bool hasRich, out bool hasPlain))
            {
                UiPrompts.ShowWarning(dialogTitle, "Clipboard does not contain pasteable text or rich content.");
                return;
            }

            // Capture destination font family BEFORE pasting (unless profile overrides)
            string destFont = _ctrl.Profile.PreferredFontFamily;
            if (string.IsNullOrWhiteSpace(destFont))
            {
                try { destFont = Convert.ToString(sel.Font.Name); } catch { }
                if (string.IsNullOrWhiteSpace(destFont))
                {
                    try { destFont = Convert.ToString(doc.Range(start, start).Font.Name); } catch { }
                }
                if (string.IsNullOrWhiteSpace(destFont)) destFont = "Calibri";
            }
            float bodySizePt = _ctrl.Profile.GetOutlookMailFontSizePt();

            if (!_ctrl.TryRevalidateEditableDraftForMutation(ctx, out string recheckReason))
            {
                UiPrompts.ShowWarning(dialogTitle, recheckReason);
                return;
            }

            string undoName = allowOverwrite ? "OKO Paste & Format (Overwrite)" : "OKO Paste & Format";
            RunWithUndo((object)doc, undoName, () =>
            {
                int beforeLen = Convert.ToInt32(doc.Content.End);
                int insertStart = Convert.ToInt32(sel.Start);
                int origEnd = Convert.ToInt32(sel.End);

                if (hasRich)
                {
                    try
                    {
                        sel.PasteAndFormat(16); // wdFormatOriginalFormatting = 16 (preserves hyperlinks, lists, emphasis, tables)
                    }
                    catch
                    {
                        sel.Paste();
                    }
                }
                else
                {
                    sel.PasteAndFormat(22); // wdFormatPlainText = 22
                }

                int afterLen = Convert.ToInt32(doc.Content.End);
                int insertEnd = DraftParagraphAnalyzer.ComputeInsertedRangeEnd(insertStart, origEnd, beforeLen, afterLen);
                if (insertEnd > insertStart)
                {
                    dynamic insertedRange = doc.Range(insertStart, insertEnd);
                    FormatRangeCore(doc, insertedRange, applyFontFamily: destFont, bodySizePt: bodySizePt);
                }
            });
        }

        public string FormatWordDocumentDirect(object wordDocObj)
        {
            try
            {
                dynamic doc = wordDocObj;
                dynamic sel = doc.Application.Selection;
                int start = Convert.ToInt32(sel.Start);
                int end = Convert.ToInt32(sel.End);
                string overrideFont = _ctrl.Profile.IsExternalProfileLoaded ? _ctrl.Profile.PreferredFontFamily : null;
                float bodySizePt = _ctrl.Profile.GetOutlookMailFontSizePt();
                RunWithUndo((object)doc, "OKO Format Selection", () =>
                {
                    dynamic targetRange = doc.Range(start, end);
                    FormatRangeCore(doc, targetRange, applyFontFamily: overrideFont, bodySizePt: bodySizePt);
                });
                return "OK";
            }
            catch (Exception ex)
            {
                return "ERROR:" + ex.Message;
            }
        }

        private void RunFormatSelection(EditableDraftContext ctx)
        {
            dynamic doc = ctx.WordDocument;
            if (!TryGetDocumentSelection(doc, out dynamic sel))
            {
                UiPrompts.ShowWarning("OKO - Format Selection", "Click inside the active email body first.");
                return;
            }
            if (!IsMainBodyTextSelection(sel))
            {
                UiPrompts.ShowWarning("OKO - Format Selection",
                    "Select main email body text or place the cursor inside a body table (headers, footers, and shapes are excluded).");
                return;
            }
            int start = Convert.ToInt32(sel.Start);
            int end = Convert.ToInt32(sel.End);

            string overrideFont = _ctrl.Profile.IsExternalProfileLoaded ? _ctrl.Profile.PreferredFontFamily : null;
            float bodySizePt = _ctrl.Profile.GetOutlookMailFontSizePt();

            // Caret with no selection inside a table -> format that current table only!
            if (start == end)
            {
                bool inTable = false;
                try { inTable = Convert.ToBoolean(sel.Information[12]); } catch { } // wdWithInTable = 12
                if (inTable && Convert.ToInt32(sel.Tables.Count) >= 1)
                {
                    if (!_ctrl.TryRevalidateEditableDraftForMutation(ctx, out string tableRecheckReason))
                    {
                        UiPrompts.ShowWarning("OKO - Format Selection", tableRecheckReason);
                        return;
                    }

                    dynamic tbl = sel.Tables[1];
                    RunWithUndo((object)doc, "OKO Format Table", () =>
                    {
                        FormatTable(tbl, overrideFont, bodySizePt);
                    });
                    return;
                }

                UiPrompts.ShowInfo("OKO - Format Selection",
                    "Select draft body text to format, or place the caret inside a table to format that table. Existing draft content was left unchanged.");
                return;
            }

            if (!_ctrl.TryRevalidateEditableDraftForMutation(ctx, out string recheckReason))
            {
                UiPrompts.ShowWarning("OKO - Format Selection", recheckReason);
                return;
            }

            RunWithUndo((object)doc, "OKO Format Selection", () =>
            {
                dynamic targetRange = doc.Range(start, end);
                FormatRangeCore(doc, targetRange, applyFontFamily: overrideFont, bodySizePt: bodySizePt);
            });
        }

        private void FormatRangeCore(dynamic doc, dynamic targetRange, string applyFontFamily, float bodySizePt)
        {
            int rangeStart = Convert.ToInt32(targetRange.Start);
            int rangeEnd = Convert.ToInt32(targetRange.End);

            // 1. Format every table intersecting the target range (hoist default preset lookup outside loop!)
            TableFormatPreset defaultPreset = _ctrl.TablePresets.GetDefaultPreset(TableHostKind.Outlook);
            var seenTables = new List<dynamic>();
            var tableBounds = new List<Tuple<int, int>>();
            var tableHasLeadingBlank = new List<bool>();
            try
            {
                foreach (dynamic tbl in targetRange.Tables)
                {
                    seenTables.Add(tbl);
                    tableBounds.Add(Tuple.Create(Convert.ToInt32(tbl.Range.Start), Convert.ToInt32(tbl.Range.End)));
                    bool hasLeadBlank = false;
                    try
                    {
                        string firstParaText = Convert.ToString(tbl.Range.Paragraphs[1].Range.Text) ?? string.Empty;
                        hasLeadBlank = string.Equals(firstParaText, "\r", StringComparison.Ordinal);
                    }
                    catch { }
                    tableHasLeadingBlank.Add(hasLeadBlank);
                    FormatTable(tbl, applyFontFamily, bodySizePt, defaultPreset);
                }
            }
            catch { }

            // 2. Format top-level body & list paragraphs inside targetRange (preserving hyperlinks, bold/italic, lists!)
            var blocks = new List<DraftBlockInfo>();
            var blockRanges = new List<Tuple<int, int>>(); // doc start/end for each logical block
            var blockTables = new List<dynamic>();

            int lastTableIdx = -1;

            foreach (dynamic para in targetRange.Paragraphs)
            {
                dynamic pRange = para.Range;
                int pStart = Convert.ToInt32(pRange.Start);
                int pEnd = Convert.ToInt32(pRange.End);

                // Check if paragraph belongs to one of the tables
                int tblIdx = FindContainingTableIndex(pStart, tableBounds);
                if (tblIdx >= 0)
                {
                    if (tblIdx != lastTableIdx)
                    {
                        lastTableIdx = tblIdx;
                        // Word can include a leading blank separator inside Table.Range.Paragraphs[1]; surface it so we never double-insert before a table!
                        if (tableHasLeadingBlank[tblIdx] && (blocks.Count == 0 || blocks[blocks.Count - 1].Kind != DraftBlockKind.Blank))
                        {
                            blocks.Add(new DraftBlockInfo
                            {
                                Index = blocks.Count,
                                Kind = DraftBlockKind.Blank,
                                Text = "\r"
                            });
                            blockRanges.Add(Tuple.Create(tableBounds[tblIdx].Item1, tableBounds[tblIdx].Item1));
                            blockTables.Add(null);
                        }
                        blocks.Add(new DraftBlockInfo
                        {
                            Index = blocks.Count,
                            Kind = DraftBlockKind.Table,
                            Text = "[Table]"
                        });
                        blockRanges.Add(tableBounds[tblIdx]);
                        blockTables.Add(seenTables[tblIdx]);
                    }
                    continue;
                }
                lastTableIdx = -1;

                // Top-level paragraph: set single spacing, 0 pt before/after, neutral font size, optional font family
                dynamic pf = para.Format;
                pf.SpaceBefore = 0f;
                pf.SpaceAfter = 0f;
                pf.SpaceBeforeAuto = 0;
                pf.SpaceAfterAuto = 0;
                pf.LineSpacingRule = 0; // wdLineSpaceSingle

                ApplyFontPreservingEmphasisAndLinks(pRange, applyFontFamily, bodySizePt);

                string text = Convert.ToString(pRange.Text) ?? string.Empty;
                int listType = 0;
                string listId = null;
                try
                {
                    listType = Convert.ToInt32(pRange.ListFormat.ListType);
                    if (listType != 0)
                    {
                        // Group multi-level nested items belonging to the same list family together without splitting on ListLevelNumber
                        listId = listType.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    }
                }
                catch { }

                DraftBlockKind kind = DraftParagraphAnalyzer.IsBlankText(text)
                    ? DraftBlockKind.Blank
                    : listType != 0
                        ? DraftBlockKind.ListItem
                        : DraftBlockKind.BodyText;

                blocks.Add(new DraftBlockInfo
                {
                    Index = blocks.Count,
                    Kind = kind,
                    Text = text,
                    ListId = listId
                });
                blockRanges.Add(Tuple.Create(pStart, pEnd));
                blockTables.Add(null);
            }

            // 3. Plan idempotent blank-paragraph separators and apply from END to START so offsets remain valid!
            DraftSeparatorPlan plan = DraftParagraphAnalyzer.PlanSeparators(blocks);
            var actions = new List<Tuple<int, string>>(); // blockIndex, "INSERT" or "REMOVE"
            foreach (int idx in plan.InsertBlankAfterIndices) actions.Add(Tuple.Create(idx, "INSERT"));
            foreach (int idx in plan.RemoveBlankIndices) actions.Add(Tuple.Create(idx, "REMOVE"));

            actions.Sort((a, b) => b.Item1.CompareTo(a.Item1));

            foreach (var act in actions)
            {
                int idx = act.Item1;
                var bounds = blockRanges[idx];

                if (act.Item2 == "REMOVE")
                {
                    if (bounds.Item2 <= bounds.Item1) continue; // synthetic leading-table-blank marker
                    try
                    {
                        dynamic delRange = doc.Range(bounds.Item1, bounds.Item2);
                        delRange.Delete();
                    }
                    catch { }
                }
                else if (act.Item2 == "INSERT")
                {
                    try
                    {
                        int maxEnd = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
                        int newBlankStart;
                        bool nextIsTable = idx + 1 < blocks.Count && blocks[idx + 1].Kind == DraftBlockKind.Table && blockTables[idx + 1] != null;

                        if (blocks[idx].Kind == DraftBlockKind.Table)
                        {
                            int insertPos = Math.Min(bounds.Item2, maxEnd);
                            dynamic pt = doc.Range(insertPos, insertPos);
                            pt.InsertBefore("\r");
                            newBlankStart = insertPos;
                        }
                        else if (nextIsTable)
                        {
                            // Prefer Word's Table.Range.InsertParagraphBefore() when separating body text from a following table
                            int beforeParaMark = Math.Max(0, Math.Min(bounds.Item2 - 1, maxEnd));
                            try
                            {
                                dynamic nextTbl = blockTables[idx + 1];
                                int tblStart = Convert.ToInt32(nextTbl.Range.Start);
                                nextTbl.Range.InsertParagraphBefore();
                                newBlankStart = tblStart;
                            }
                            catch
                            {
                                dynamic pt = doc.Range(beforeParaMark, beforeParaMark);
                                pt.InsertAfter("\r");
                                newBlankStart = beforeParaMark + 1;
                            }
                        }
                        else
                        {
                            int beforeParaMark = Math.Max(0, Math.Min(bounds.Item2 - 1, maxEnd));
                            dynamic pt = doc.Range(beforeParaMark, beforeParaMark);
                            pt.InsertAfter("\r");
                            newBlankStart = beforeParaMark + 1;
                        }

                        int newEnd = Math.Min(newBlankStart + 1, Convert.ToInt32(doc.Content.End));
                        dynamic newBlank = doc.Range(newBlankStart, newEnd);
                        try
                        {
                            object lf = newBlank.ListFormat;
                            lf.GetType().InvokeMember("RemoveNumbers", System.Reflection.BindingFlags.InvokeMethod, null, lf, null);
                        }
                        catch { }
                        newBlank.ParagraphFormat.SpaceBefore = 0f;
                        newBlank.ParagraphFormat.SpaceAfter = 0f;
                        newBlank.ParagraphFormat.LineSpacingRule = 0;
                        newBlank.ParagraphFormat.LeftIndent = 0f;
                        newBlank.ParagraphFormat.FirstLineIndent = 0f;
                    }
                    catch { }
                }
            }
        }

        private void FormatTable(dynamic tbl, string applyFontFamily, float bodySizePt, TableFormatPreset preloadedDefault = null)
        {
            TableFormatPreset customDefault = preloadedDefault ?? _ctrl.TablePresets.GetDefaultPreset(TableHostKind.Outlook);
            if (customDefault != null)
            {
                WordTableFormatBridge.ApplyPreset(tbl, customDefault, applyFontFamily, bodySizePt);
                return;
            }
            ApplyBuiltInExecutiveTable(tbl, applyFontFamily, bodySizePt);
        }

        internal void ApplyBuiltInExecutiveTable(dynamic tbl, string applyFontFamily, float bodySizePt)
        {
            int rowCount = Convert.ToInt32(tbl.Rows.Count);
            int colCount = Convert.ToInt32(tbl.Columns.Count);
            if (rowCount == 0 || colCount == 0) return;

            Color headerFill = ColorPalette.TryParseHex(_ctrl.Profile.TableHeaderHex, out Color th)
                ? th
                : _ctrl.Profile.Palette.GetColor(SwatchKind.Primary);
            Color headerText = ColorPalette.TryParseHex(_ctrl.Profile.TableHeaderTextHex, out Color tht)
                ? tht
                : _ctrl.Profile.Palette.ChooseContrastingTextColor(headerFill);
            Color innerGrid = ColorPalette.TryParseHex(_ctrl.Profile.TableGridHex, out Color tg)
                ? tg
                : Color.FromArgb(203, 213, 225);
            int headerFillOle = ColorPalette.ToOleColor(headerFill);
            int headerTextOle = ColorPalette.ToOleColor(headerText);
            int innerBorderOle = ColorPalette.ToOleColor(innerGrid);
            int headerRuleOle = ColorPalette.ToOleColor(headerFill);

            // Borders: open outer edges (Top, Bottom, Left, Right = None), thin 0.5 pt internal horizontal & vertical rules!
            // wdBorderTop=-1, wdBorderLeft=-2, wdBorderBottom=-3, wdBorderRight=-4, wdBorderHorizontal=-5, wdBorderVertical=-6
            // wdLineStyleNone=0, wdLineStyleSingle=1, wdLineWidth050pt=4, wdLineWidth100pt=8
            try
            {
                tbl.Borders[-1].LineStyle = 0;
                tbl.Borders[-2].LineStyle = 0;
                tbl.Borders[-3].LineStyle = 0;
                tbl.Borders[-4].LineStyle = 0;

                tbl.Borders[-5].LineStyle = 1;
                tbl.Borders[-5].LineWidth = 4; // 0.5 pt
                tbl.Borders[-5].Color = innerBorderOle;

                tbl.Borders[-6].LineStyle = 1;
                tbl.Borders[-6].LineWidth = 4; // 0.5 pt
                tbl.Borders[-6].Color = innerBorderOle;
            }
            catch { }

            // Read column values to classify numeric vs identifier/mixed columns cleanly
            var rightAlignCols = new HashSet<int>();
            var bracketSpacingCols = new HashSet<int>();
            bool uniformGrid = IsUniformGrid(tbl, rowCount, colCount);
            if (uniformGrid && rowCount >= 2)
            {
                for (int c = 1; c <= colCount; c++)
                {
                    string header = string.Empty;
                    try { header = Convert.ToString(tbl.Cell(1, c).Range.Text) ?? string.Empty; } catch { }
                    var dataVals = new List<string>();
                    for (int r = 2; r <= rowCount; r++)
                    {
                        try { dataVals.Add(Convert.ToString(tbl.Cell(r, c).Range.Text) ?? string.Empty); } catch { }
                    }
                    var decision = NumericColumnAnalyzer.ClassifyColumn(c, header, dataVals);
                    if (decision.ShouldRightAlign)
                    {
                        rightAlignCols.Add(c);
                        if (NumericColumnAnalyzer.ColumnHasBracketedNegatives(dataVals))
                        {
                            bracketSpacingCols.Add(c);
                        }
                    }
                }
            }

            // Style header row (row 1)
            try
            {
                dynamic headerRow = tbl.Rows[1];
                headerRow.HeadingFormat = -1;
                foreach (dynamic cell in headerRow.Cells)
                {
                    cell.Shading.Texture = 0;
                    cell.Shading.BackgroundPatternColor = headerFillOle;
                    cell.Borders[-3].LineStyle = 1;
                    cell.Borders[-3].LineWidth = 8; // 1.0 pt header separator
                    cell.Borders[-3].Color = headerRuleOle;

                    dynamic r = cell.Range;
                    ApplyCellParagraphAndFont(r, applyFontFamily, bodySizePt, makeBold: true, fontColorOle: headerTextOle);

                    if (uniformGrid)
                    {
                        int colIdx = Convert.ToInt32(cell.ColumnIndex);
                        if (rightAlignCols.Contains(colIdx))
                        {
                            r.ParagraphFormat.Alignment = 2; // wdAlignParagraphRight
                            if (bracketSpacingCols.Contains(colIdx))
                            {
                                r.ParagraphFormat.RightIndent = NumericColumnAnalyzer.ComputeBracketRightIndentPt(bodySizePt);
                            }
                            else
                            {
                                r.ParagraphFormat.RightIndent = 0f;
                            }
                        }
                    }
                }
            }
            catch { }

            // Style data rows (row 2..N): preserve content, leading zeros, non-numeric alignment, hyperlinks!
            for (int rIdx = 2; rIdx <= rowCount; rIdx++)
            {
                try
                {
                    dynamic row = tbl.Rows[rIdx];
                    foreach (dynamic cell in row.Cells)
                    {
                        dynamic rng = cell.Range;
                        ApplyCellParagraphAndFont(rng, applyFontFamily, bodySizePt, makeBold: false, fontColorOle: null);

                        if (uniformGrid)
                        {
                            int colIdx = Convert.ToInt32(cell.ColumnIndex);
                            if (rightAlignCols.Contains(colIdx))
                            {
                                rng.ParagraphFormat.Alignment = 2; // wdAlignParagraphRight
                                string cText = string.Empty;
                                try { cText = Convert.ToString(rng.Text) ?? string.Empty; } catch { }
                                if (bracketSpacingCols.Contains(colIdx) && !NumericColumnAnalyzer.IsBracketedNegative(cText))
                                {
                                    rng.ParagraphFormat.RightIndent = NumericColumnAnalyzer.ComputeBracketRightIndentPt(bodySizePt);
                                }
                                else
                                {
                                    rng.ParagraphFormat.RightIndent = 0f;
                                }
                                try { cell.VerticalAlignment = 0; } catch { } // wdCellAlignVerticalTop
                            }
                        }
                    }
                }
                catch { }
            }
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

        private static void ApplyCellParagraphAndFont(dynamic range, string applyFontFamily, float bodySizePt, bool makeBold, int? fontColorOle)
        {
            foreach (dynamic para in range.Paragraphs)
            {
                dynamic pf = para.Format;
                pf.SpaceBefore = 0f;
                pf.SpaceAfter = 0f;
                pf.SpaceBeforeAuto = 0;
                pf.SpaceAfterAuto = 0;
                pf.LineSpacingRule = 0; // wdLineSpaceSingle
            }

            if (!string.IsNullOrWhiteSpace(applyFontFamily))
            {
                range.Font.Name = applyFontFamily;
            }
            range.Font.Size = bodySizePt;
            if (makeBold)
            {
                range.Font.Bold = -1;
            }
            if (fontColorOle.HasValue)
            {
                range.Font.Color = fontColorOle.Value;
            }
        }

        private static void ApplyFontPreservingEmphasisAndLinks(dynamic pRange, string applyFontFamily, float bodySizePt)
        {
            // Setting Name & Size on the paragraph range preserves Bold, Italic, Underline, and Hyperlink fields & targets!
            if (!string.IsNullOrWhiteSpace(applyFontFamily))
            {
                pRange.Font.Name = applyFontFamily;
            }
            pRange.Font.Size = bodySizePt;
        }

        private static int FindContainingTableIndex(int pos, List<Tuple<int, int>> tableBounds)
        {
            for (int i = 0; i < tableBounds.Count; i++)
            {
                if (pos >= tableBounds[i].Item1 && pos < tableBounds[i].Item2)
                {
                    return i;
                }
            }
            return -1;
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
                    if (undo != null)
                    {
                        undo.StartCustomRecord(name);
                        started = true;
                    }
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
                if (hasUpdating && wordApp != null)
                {
                    try { wordApp.ScreenUpdating = origUpdating; } catch { }
                }
            }
        }
    }
}
