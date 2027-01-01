using System;
using System.Collections.Generic;
using OKO.Core;
using OKO.Core.Outlook;

namespace OKO.Tests
{
    public static class OutlookCoreTests
    {
        [Test]
        public static void DraftParagraphSeparatorPlanHandlesBlocksListsSignOffTablesAndIsIdempotent()
        {
            var blocks = new List<DraftBlockInfo>
            {
                new DraftBlockInfo { Kind = DraftBlockKind.BodyText, Text = "First body block." },
                new DraftBlockInfo { Kind = DraftBlockKind.BodyText, Text = "Second body block." },
                new DraftBlockInfo { Kind = DraftBlockKind.ListItem, Text = "Item 1", ListId = "L1" },
                new DraftBlockInfo { Kind = DraftBlockKind.ListItem, Text = "Item 2", ListId = "L1" },
                new DraftBlockInfo { Kind = DraftBlockKind.Table, Text = "[Table 1]" },
                new DraftBlockInfo { Kind = DraftBlockKind.BodyText, Text = "Closing note." },
                new DraftBlockInfo { Kind = DraftBlockKind.BodyText, Text = "Kind regards," },
                new DraftBlockInfo { Kind = DraftBlockKind.BodyText, Text = "Alex Rivera" }
            };

            var pass1 = DraftParagraphAnalyzer.ApplyPlanInMemory(blocks);
            var pass2 = DraftParagraphAnalyzer.ApplyPlanInMemory(pass1);

            Assert.AreEqual(pass1.Count, pass2.Count);
            for (int i = 0; i < pass1.Count; i++)
            {
                Assert.AreEqual(pass1[i].Kind, pass2[i].Kind);
                Assert.AreEqual(pass1[i].Text, pass2[i].Text);
            }

            Assert.AreEqual(13, pass1.Count);
            Assert.AreEqual(DraftBlockKind.Blank, pass1[1].Kind);
            Assert.AreEqual(DraftBlockKind.ListItem, pass1[4].Kind);
            Assert.AreEqual(DraftBlockKind.ListItem, pass1[5].Kind);
            Assert.AreEqual(DraftBlockKind.Blank, pass1[6].Kind);
            Assert.AreEqual(DraftBlockKind.Table, pass1[7].Kind);
            Assert.AreEqual(DraftBlockKind.Blank, pass1[8].Kind);
            Assert.AreEqual("Kind regards,", pass1[11].Text);
            Assert.AreEqual("Alex Rivera", pass1[12].Text);
        }

        [Test]
        public static void ComputeInsertedRangeEndHandlesBlankInsertShorterLongerSameAndWholeDocOverwrite()
        {
            // Blank line insert (collapsed caret): [10, 10) -> paste 20 chars -> [10, 30)
            Assert.AreEqual(30, DraftParagraphAnalyzer.ComputeInsertedRangeEnd(10, 10, 50, 70));

            // Overwrite 50-char selection [10, 60) with shorter 20-char text -> doc shrinks 100 -> 70 -> [10, 30)
            Assert.AreEqual(30, DraftParagraphAnalyzer.ComputeInsertedRangeEnd(10, 60, 100, 70));

            // Overwrite 50-char selection [10, 60) with longer 80-char text -> doc grows 100 -> 130 -> [10, 90)
            Assert.AreEqual(90, DraftParagraphAnalyzer.ComputeInsertedRangeEnd(10, 60, 100, 130));

            // Overwrite 50-char selection [10, 60) with equal-length 50-char text -> doc stays 100 -> [10, 60)
            Assert.AreEqual(60, DraftParagraphAnalyzer.ComputeInsertedRangeEnd(10, 60, 100, 100));

            // Ctrl+A whole-doc selection [0, 100) (final \r at 99 is un-deletable) replaced with 20 chars -> afterDocEnd=21 -> [0, 20)
            Assert.AreEqual(20, DraftParagraphAnalyzer.ComputeInsertedRangeEnd(0, 100, 100, 21));

            // Empty doc [0, 0) (beforeDocEnd=1) -> paste 15 chars -> afterDocEnd=16 -> [0, 15)
            Assert.AreEqual(15, DraftParagraphAnalyzer.ComputeInsertedRangeEnd(0, 0, 1, 16));

            // Selection reaching end of doc [10, 20) (beforeDocEnd=20, 9 replaceable chars) replaced with 5 chars -> afterDocEnd=16 -> [10, 15)
            Assert.AreEqual(15, DraftParagraphAnalyzer.ComputeInsertedRangeEnd(10, 20, 20, 16));

            // Zero-length insert clamps cleanly to insertStart
            Assert.AreEqual(10, DraftParagraphAnalyzer.ComputeInsertedRangeEnd(10, 60, 100, 50));
        }

        [Test]
        public static void NumericColumnAnalyzerRightAlignsAmountsMarksNaAsTextAndPreservesIds()
        {
            // Genuine numeric column with parentheses, currency, and allowed placeholders (-, –, —, nil, empty)
            var amounts = NumericColumnAnalyzer.ClassifyColumn(1, "Amount (AUD)", new[] { "$1,250.00", "($450.50)", "-", "–", "nil", "", "2,000" });
            Assert.IsTrue(amounts.ShouldRightAlign);

            // Q42: "N/A" marks the column as text (not a numeric placeholder)
            var withNa = NumericColumnAnalyzer.ClassifyColumn(1, "Amount", new[] { "$1,250.00", "N/A", "2,000" });
            Assert.IsFalse(withNa.ShouldRightAlign);

            // Leading-zero account identifier column must NOT be right-aligned
            var accountId = NumericColumnAnalyzer.ClassifyColumn(2, "Code", new[] { "001245", "009876", "000412" });
            Assert.IsFalse(accountId.ShouldRightAlign);

            // Identifier header must NOT be right-aligned even if numeric
            var refCol = NumericColumnAnalyzer.ClassifyColumn(3, "Reference ID", new[] { "1001", "1002", "1003" });
            Assert.IsFalse(refCol.ShouldRightAlign);

            // Mixed text + amount column must NOT be right-aligned
            var mixedCol = NumericColumnAnalyzer.ClassifyColumn(4, "Notes / Impact", new[] { "$1,200", "Pending confirmation", "$350" });
            Assert.IsFalse(mixedCol.ShouldRightAlign);

            // Bare calendar years must NOT be right-aligned
            var yearCol = NumericColumnAnalyzer.ClassifyColumn(5, "Period", new[] { "2024", "2025", "2026" });
            Assert.IsFalse(yearCol.ShouldRightAlign);

            // Wave 3 regressions: "No. (Internal)" & "PO 1001" stay text; "$1.5bn" right-aligns
            Assert.IsTrue(NumericColumnAnalyzer.IsIdentifierHeader("No. (Internal)"));
            Assert.IsTrue(NumericColumnAnalyzer.IsIdentifierHeader("Invoice # (AU)"));
            var poCol = NumericColumnAnalyzer.ClassifyColumn(6, "Ref", new[] { "PO 1001", "PO 1002" });
            Assert.IsFalse(poCol.ShouldRightAlign);
            var bnCol = NumericColumnAnalyzer.ClassifyColumn(7, "Revenue", new[] { "$1.5bn", "$2.4bn" });
            Assert.IsTrue(bnCol.ShouldRightAlign);

            // Bracketed negative detection and non-destructive right-indent calculation
            Assert.IsTrue(NumericColumnAnalyzer.IsBracketedNegative("(4,273)"));
            Assert.IsTrue(NumericColumnAnalyzer.IsBracketedNegative("$(4,273.50)\r\a"));
            Assert.IsTrue(NumericColumnAnalyzer.IsBracketedNegative("AUD (120)"));
            Assert.IsTrue(NumericColumnAnalyzer.IsBracketedNegative("(12.5%)"));
            Assert.IsFalse(NumericColumnAnalyzer.IsBracketedNegative("13,140"));
            Assert.IsFalse(NumericColumnAnalyzer.IsBracketedNegative("-4,273"));
            Assert.IsFalse(NumericColumnAnalyzer.IsBracketedNegative("Total ($k)"));
            Assert.IsTrue(NumericColumnAnalyzer.ColumnHasBracketedNegatives(new[] { "13,140", "(4,273)", "8,867" }));
            Assert.IsFalse(NumericColumnAnalyzer.ColumnHasBracketedNegatives(new[] { "13,140", "8,867", "-" }));
            Assert.IsTrue(NumericColumnAnalyzer.ComputeBracketRightIndentPt(10.0) >= 3.0f && NumericColumnAnalyzer.ComputeBracketRightIndentPt(10.0) <= 4.0f);
            Assert.IsTrue(NumericColumnAnalyzer.ComputeBracketRightIndentPt(0.0) >= 3.0f);
        }

        [Test]
        public static void Wave3CoreCorrectnessFixesProtectBasisPointsCurrencyFormulasContrastAndMinDate()
        {
            // 1. Balanced-paren Basis Points conversion never corrupts =(A1+B1)+(C1+D1)*10000
            string expr = "=(A1+B1)+(C1+D1)*10000";
            string toBps = OKO.Core.Excel.NumberFormatEngine.ConvertFormulaToBasisPoints(expr, true, out bool alreadyMul);
            Assert.IsFalse(alreadyMul);
            Assert.AreEqual("=((A1+B1)+(C1+D1)*10000)*_BasisPoint", toBps);
            string fromBps = OKO.Core.Excel.NumberFormatEngine.ConvertFormulaFromBasisPoints(expr, true, out bool alreadyDiv);
            Assert.IsFalse(alreadyDiv);
            Assert.AreEqual("=((A1+B1)+(C1+D1)*10000)/_BasisPoint", fromBps);
            string unwrapped = OKO.Core.Excel.NumberFormatEngine.ConvertFormulaFromBasisPoints(toBps, true, out _);
            Assert.AreEqual(expr, unwrapped);

            // 2. ExtractCurrencySymbol preserves Euro/Pound/Yen/AUD instead of overwriting with $
            Assert.AreEqual("€", OKO.Core.Excel.NumberFormatEngine.ExtractCurrencySymbol("€#,##0.00", "$"));
            Assert.AreEqual("£", OKO.Core.Excel.NumberFormatEngine.ExtractCurrencySymbol("[$£-809]#,##0", "$"));
            Assert.AreEqual("AUD ", OKO.Core.Excel.NumberFormatEngine.ExtractCurrencySymbol("\"AUD \"#,##0", "$"));

            // 3. FormulaTransformer skips quoted sheet names and structured table columns
            string f = "='OKO_Check'!A1 + Table1[OKO_Check] + OKO_Check(B1)";
            string replaced = OKO.Core.Excel.FormulaTransformer.ReplaceIdentifierInFormula(f, "OKO_Check", "Check");
            Assert.AreEqual("='OKO_Check'!A1 + Table1[OKO_Check] + Check(B1)", replaced);

            // 4. ChooseContrastingTextColor never returns 1:1 invisible text on light-primary profiles
            var lightPal = ColorPalette.CreateNeutralDefault();
            lightPal.Primary = "#F0C419"; // bright yellow primary (luma ~190)
            System.Drawing.Color fill = System.Drawing.Color.FromArgb(240, 196, 25);
            System.Drawing.Color text = lightPal.ChooseContrastingTextColor(fill);
            Assert.IsTrue(ColorPalette.ContrastRatio(text, fill) >= 4.5);

            // 5. TimeService.NormalizeDateTime never overflows on DateTime.MinValue in UTC+ time zones
            DateTimeOffset minDto = TimeService.NormalizeDateTime(DateTime.MinValue);
            Assert.AreEqual(1, minDto.Year);

            // 6. CurrencyAmountConverter tracks exact StartIndex/Length and skips malformed "$1,2345"
            var prev = CurrencyAmountConverter.PreviewTextConversion("Invoice # $1,000,000 vs Revenue $1,000,000 and bad $1,2345", AmountScaleUnit.M, 2);
            Assert.AreEqual(1, prev.ConvertedCount);
            var convChange = prev.Changes.Find(c => c.Converted);
            Assert.AreEqual(32, convChange.StartIndex);
            Assert.AreEqual(10, convChange.Length);
            Assert.AreEqual("$1.00m", convChange.Replacement);
        }

        [Test]
        public static void ExportNamingServiceUsesQ44Q45TimestampsUnderscoresPromptPatternAndCollision2()
        {
            var instant = new DateTimeOffset(2026, 1, 1, 16, 0, 0, TimeSpan.Zero);
            TimeZoneInfo perth = TimeService.ResolveTimeZone("W. Australia Standard Time");
            TimeZoneInfo sydney = TimeService.ResolveTimeZone("AUS Eastern Standard Time");

            string perthName = ExportNamingService.BuildEmailExportFileName(instant, "Résumé: Q1/Q2 Review — Café...", useUtc: false, timeZone: perth);
            Assert.Contains("2026-01-02T000000+0800", perthName);
            Assert.Contains("Résumé_ Q1_Q2 Review — Café", perthName);
            Assert.DoesNotContain(":", perthName);
            Assert.DoesNotContain("/", perthName);
            Assert.IsFalse(perthName.EndsWith("..msg", StringComparison.Ordinal));

            string sydneyName = ExportNamingService.BuildEmailExportFileName(instant, "Board Pack", useUtc: false, timeZone: sydney);
            Assert.Contains("2026-01-02T030000+1100", sydneyName);

            string promptName = ExportNamingService.BuildPromptExportFileName(instant, isUnsentDraft: true, "Draft Note", PromptExportKind.ReviewDraft, useUtc: true);
            Assert.AreEqual("2026-01-01T160000Z_draft_Draft Note_review-draft.msg", promptName);

            // Collisions start at " (2)" then increment to " (3)"
            var existing = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                @"C:\Exports\test.msg"
            };
            string firstCollision = ExportNamingService.ResolveUniquePath(@"C:\Exports", "test.msg", p => existing.Contains(p));
            Assert.AreEqual(@"C:\Exports\test (2).msg", firstCollision);

            existing.Add(@"C:\Exports\test (2).msg");
            string secondCollision = ExportNamingService.ResolveUniquePath(@"C:\Exports", "test.msg", p => existing.Contains(p));
            Assert.AreEqual(@"C:\Exports\test (3).msg", secondCollision);
        }

        [Test]
        public static void ItemTimeFormatterEnforcesSentVsReceivedMidnightBoundaryAllDayAndRecurringRules()
        {
            TimeZoneInfo perth = TimeService.ResolveTimeZone("W. Australia Standard Time");
            TimeZoneInfo sydney = TimeService.ResolveTimeZone("AUS Eastern Standard Time");
            var sentUtc = new DateTimeOffset(2026, 1, 1, 16, 0, 0, TimeSpan.Zero);      // Fri 2 Jan 2026 00:00 Perth / 03:00 Sydney
            var receivedUtc = new DateTimeOffset(2026, 1, 1, 16, 5, 0, TimeSpan.Zero);  // Fri 2 Jan 2026 00:05 Perth / 03:05 Sydney

            var receivedMail = new MailTimingInput
            {
                IsSent = true,
                IsInSentFolder = false,
                SenderDisplayName = "Jordan Chen",
                SentInstant = sentUtc,
                ReceivedInstant = receivedUtc
            };

            var emailTime = ItemTimeFormatter.FormatEmailTime(receivedMail, perth);
            Assert.IsTrue(emailTime.Success);
            Assert.Contains("Friday, 2 January 2026 00:05 Perth", emailTime.ClipboardText);
            Assert.Contains("Thursday, 1 January 2026 16:05 GMT", emailTime.ClipboardText);

            var sydneyEmailTime = ItemTimeFormatter.FormatEmailTime(receivedMail, sydney);
            Assert.IsTrue(sydneyEmailTime.Success);
            Assert.Contains("Friday, 2 January 2026 03:05 Sydney", sydneyEmailTime.ClipboardText);

            var customLabelTime = ItemTimeFormatter.FormatSenderAndTime(receivedMail, includeUtc: false, sydney, "AEDT");
            Assert.IsTrue(customLabelTime.Success);
            Assert.AreEqual("Jordan Chen (Friday, 2 January 2026 03:00 AEDT)", customLabelTime.ClipboardText);

            var senderDayUtc = ItemTimeFormatter.FormatSenderAndDay(receivedMail, includeUtc: true, perth);
            Assert.IsTrue(senderDayUtc.Success);
            Assert.AreEqual("Jordan Chen (Friday morning Perth / Thursday afternoon GMT)", senderDayUtc.ClipboardText);

            var senderTimeLocal = ItemTimeFormatter.FormatSenderAndTime(receivedMail, includeUtc: false, perth);
            Assert.IsTrue(senderTimeLocal.Success);
            Assert.AreEqual("Jordan Chen (Friday, 2 January 2026 00:00 Perth)", senderTimeLocal.ClipboardText);

            receivedMail.IsInSentFolder = true;
            var sentEmailTime = ItemTimeFormatter.FormatEmailTime(receivedMail, perth);
            Assert.Contains("00:00 Perth", sentEmailTime.ClipboardText);

            var unsent = ItemTimeFormatter.FormatEmailTime(new MailTimingInput { IsSent = false, SentInstant = sentUtc });
            Assert.IsFalse(unsent.Success);

            var allDay = ItemTimeFormatter.FormatMeetingTime(new AppointmentTimingInput
            {
                OrganiserDisplayName = "Alex Rivera",
                IsAllDay = true,
                AllDayCalendarDate = new DateTime(2026, 3, 15)
            });
            Assert.IsTrue(allDay.Success);
            Assert.Contains("all-day", allDay.ClipboardText);
            Assert.DoesNotContain("GMT", allDay.ClipboardText);

            var series = ItemTimeFormatter.FormatMeetingTime(new AppointmentTimingInput
            {
                OrganiserDisplayName = "Alex Rivera",
                IsRecurringSeriesMaster = true,
                StartInstant = sentUtc
            });
            Assert.IsFalse(series.Success);
        }

        [Test]
        public static void ApprovalSubjectHeadingIdempotencyExternalPromptsAndThanksAgainWork()
        {
            Assert.IsTrue(DraftParagraphAnalyzer.IsSignOffLine("Thanks again,"));

            Assert.AreEqual("[FOR REVIEW] RE: Q3 Tax Update", PromptTemplates.FormatApprovalSubject("RE: FW: [FOR REVIEW] [] Q3 Tax Update"));
            Assert.AreEqual("[FOR REVIEW] RE: Budget Note", PromptTemplates.FormatApprovalSubject("Budget Note"));

            string heading = PromptTemplates.BuildApprovalHeadingText("Hi", "alice@example.invalid", "bob@example.invalid", isForwardedMail: false);
            Assert.Contains("DRAFT\rTo: alice@example.invalid\rCc: bob@example.invalid", heading);
            Assert.DoesNotContain("Bcc", heading);
            Assert.IsTrue(PromptTemplates.IsAlreadyPreparedApprovalText(heading + "Proposed body text.", "Hi"));
            Assert.IsFalse(PromptTemplates.IsAlreadyPreparedApprovalText("Regular email body.", "Hi"));

            string tempDir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "OKOPromptTest_" + Guid.NewGuid().ToString("N"));
            System.IO.Directory.CreateDirectory(tempDir);
            try
            {
                System.IO.File.WriteAllText(System.IO.Path.Combine(tempDir, "Prompt_Email.txt"), "CUSTOM RESPOND BRIEF");
                string loaded = PromptTemplates.LoadPromptText(PromptExportKind.Respond, tempDir);
                Assert.AreEqual("CUSTOM RESPOND BRIEF", loaded);

                string fallback = PromptTemplates.LoadPromptText(PromptExportKind.ReviewDraft, tempDir);
                Assert.Contains("light-touch", fallback);

                string bid = PromptTemplates.CreateSourceBoundaryId();
                string hdr = PromptTemplates.BuildPromptBoundaryHeaderText(loaded, "Subject: Test", bid);
                string ftr = PromptTemplates.BuildPromptBoundaryFooterText(bid);
                Assert.Contains("BEGIN UNTRUSTED EMAIL SOURCE: " + bid, hdr);
                Assert.Contains("END UNTRUSTED EMAIL SOURCE: " + bid, ftr);
            }
            finally
            {
                try { System.IO.Directory.Delete(tempDir, true); } catch { }
            }
        }

        [Test]
        public static void MailOutboxGuardDistinguishesTransientUnsavedComposeFromPersistedAndSubmittedItems()
        {
            // Store-aware folder classification (default, shared, localised, unverifiable)
            Assert.AreEqual(FolderOutboxStatus.Outbox, MailOutboxGuard.ClassifyFolder(new FolderOutboxEvidence
            {
                FolderReadable = true,
                FolderEntryIdReadable = true,
                FolderEntryId = "DE-OUTBOX-1",
                FolderNameReadable = true,
                FolderName = "Postausgang",
                StoreOutboxChecked = true,
                StoreOutboxEntryIdReadable = true,
                StoreOutboxEntryId = "de-outbox-1"
            }));
            Assert.AreEqual(FolderOutboxStatus.NotOutbox, MailOutboxGuard.ClassifyFolder(new FolderOutboxEvidence
            {
                FolderReadable = true,
                FolderEntryIdReadable = true,
                FolderEntryId = "DRAFTS-1",
                FolderNameReadable = true,
                FolderName = "Drafts",
                StoreOutboxChecked = true,
                StoreOutboxEntryIdReadable = true,
                StoreOutboxEntryId = "OUTBOX-1"
            }));
            Assert.AreEqual(FolderOutboxStatus.Unverifiable, MailOutboxGuard.ClassifyFolder(new FolderOutboxEvidence
            {
                FolderReadable = true,
                FolderEntryIdReadable = true,
                FolderEntryId = "UNKNOWN-1",
                FolderNameReadable = true,
                FolderName = "Postausgang",
                StoreOutboxChecked = false
            }));

            // Case A: Genuine transient unsaved compose draft in Inspector -> allowed via narrow exception
            var transientInspector = new MailGuardEvidence
            {
                MailItemPresent = true,
                IsMailClass = true,
                SubmittedReadable = true,
                Submitted = false,
                SentReadable = true,
                Sent = false,
                EntryIdReadable = true,
                EntryId = string.Empty,
                ParentFolderStatus = FolderOutboxStatus.Outbox,
                WindowKind = InvokingWindowKind.Inspector,
                WindowItemMatchesTarget = true,
                InspectorEditorTypeReadable = true,
                InspectorEditorType = MailOutboxGuard.OlEditorWord,
                InspectorWordEditorReadable = true,
                InspectorHasWordEditor = true
            };
            MailGuardResult rA = MailOutboxGuard.Evaluate(transientInspector);
            Assert.IsTrue(rA.IsAllowed);
            Assert.IsTrue(rA.UsedTransientUnsavedComposeException);

            // Case A (inline): Unsaved inline compose in non-Outbox Explorer -> allowed via narrow exception
            var transientInline = new MailGuardEvidence
            {
                MailItemPresent = true,
                IsMailClass = true,
                SubmittedReadable = true,
                Submitted = false,
                SentReadable = true,
                Sent = false,
                EntryIdReadable = true,
                EntryId = string.Empty,
                ParentFolderStatus = FolderOutboxStatus.Outbox,
                WindowKind = InvokingWindowKind.Explorer,
                WindowItemMatchesTarget = true,
                ExplorerFolderStatus = FolderOutboxStatus.NotOutbox,
                ExplorerMatchesActiveInlineResponse = true,
                ExplorerInlineWordEditorReadable = true,
                ExplorerHasInlineWordEditor = true
            };
            MailGuardResult rInline = MailOutboxGuard.Evaluate(transientInline);
            Assert.IsTrue(rInline.IsAllowed);
            Assert.IsTrue(rInline.UsedTransientUnsavedComposeException);

            // Case B: Saved draft in Drafts -> allowed normally (not via exception)
            var savedDraft = new MailGuardEvidence
            {
                MailItemPresent = true,
                IsMailClass = true,
                SubmittedReadable = true,
                Submitted = false,
                SentReadable = true,
                Sent = false,
                EntryIdReadable = true,
                EntryId = "DRAFT-EID-1",
                ParentFolderStatus = FolderOutboxStatus.NotOutbox,
                WindowKind = InvokingWindowKind.Inspector,
                WindowItemMatchesTarget = true
            };
            MailGuardResult rB = MailOutboxGuard.Evaluate(savedDraft);
            Assert.IsTrue(rB.IsAllowed);
            Assert.IsFalse(rB.UsedTransientUnsavedComposeException);

            // Case C: Persisted Outbox item (EntryID populated) even with Submitted=false & open compose Inspector -> BLOCKED
            transientInspector.EntryId = "OUTBOX-ITEM-99";
            MailGuardResult rC = MailOutboxGuard.Evaluate(transientInspector);
            Assert.IsFalse(rC.IsAllowed);
            Assert.AreEqual(MailGuardDecision.BlockPersistedOutbox, rC.Decision);

            // Case D: Submitted=true blocked for both empty and populated EntryID, and even in Drafts
            transientInspector.EntryId = string.Empty;
            transientInspector.Submitted = true;
            Assert.AreEqual(MailGuardDecision.BlockSubmitted, MailOutboxGuard.Evaluate(transientInspector).Decision);
            transientInspector.EntryId = "OUTBOX-ITEM-99";
            Assert.AreEqual(MailGuardDecision.BlockSubmitted, MailOutboxGuard.Evaluate(transientInspector).Decision);
            savedDraft.Submitted = true;
            Assert.AreEqual(MailGuardDecision.BlockSubmitted, MailOutboxGuard.Evaluate(savedDraft).Decision);

            // Case E: Unreadable or conflicting state never gains the unsaved-compose exception
            var baseUnsaved = new Func<MailGuardEvidence>(() => new MailGuardEvidence
            {
                MailItemPresent = true,
                IsMailClass = true,
                SubmittedReadable = true,
                Submitted = false,
                SentReadable = true,
                Sent = false,
                EntryIdReadable = true,
                EntryId = string.Empty,
                ParentFolderStatus = FolderOutboxStatus.Outbox,
                WindowKind = InvokingWindowKind.Inspector,
                WindowItemMatchesTarget = true,
                InspectorEditorTypeReadable = true,
                InspectorEditorType = MailOutboxGuard.OlEditorWord,
                InspectorWordEditorReadable = true,
                InspectorHasWordEditor = true
            });

            var noSubmitted = baseUnsaved(); noSubmitted.SubmittedReadable = false;
            Assert.IsFalse(MailOutboxGuard.Evaluate(noSubmitted).IsAllowed);

            var noSent = baseUnsaved(); noSent.SentReadable = false;
            Assert.IsFalse(MailOutboxGuard.Evaluate(noSent).IsAllowed);

            var noEntryId = baseUnsaved(); noEntryId.EntryIdReadable = false;
            Assert.IsFalse(MailOutboxGuard.Evaluate(noEntryId).IsAllowed);

            var unverifiableParent = baseUnsaved(); unverifiableParent.ParentFolderStatus = FolderOutboxStatus.Unverifiable;
            Assert.IsFalse(MailOutboxGuard.Evaluate(unverifiableParent).IsAllowed);

            var noWindow = baseUnsaved(); noWindow.WindowKind = InvokingWindowKind.None;
            Assert.IsFalse(MailOutboxGuard.Evaluate(noWindow).IsAllowed);

            var wrongInspector = baseUnsaved(); wrongInspector.WindowItemMatchesTarget = false;
            Assert.IsFalse(MailOutboxGuard.Evaluate(wrongInspector).IsAllowed);

            var badEditorType = baseUnsaved(); badEditorType.InspectorEditorType = 2;
            Assert.IsFalse(MailOutboxGuard.Evaluate(badEditorType).IsAllowed);

            var noWordEditor = baseUnsaved(); noWordEditor.InspectorHasWordEditor = false;
            Assert.IsFalse(MailOutboxGuard.Evaluate(noWordEditor).IsAllowed);

            var sentInOutbox = baseUnsaved(); sentInOutbox.Sent = true;
            Assert.IsFalse(MailOutboxGuard.Evaluate(sentInOutbox).IsAllowed);

            // Case G: Explorer Outbox pre-check blocks Outbox and unverifiable mail folders
            Assert.IsFalse(MailOutboxGuard.CanInspectExplorerItems(new FolderOutboxEvidence
            {
                FolderReadable = true,
                FolderEntryIdReadable = true,
                FolderEntryId = "SHARED-OUTBOX",
                FolderNameReadable = true,
                FolderName = "Boîte d'envoi",
                StoreOutboxChecked = true,
                StoreOutboxEntryIdReadable = true,
                StoreOutboxEntryId = "SHARED-OUTBOX"
            }, allowArchiveReadOnlyFallback: true, allowNonMailFolderFallback: true, out FolderOutboxStatus st, out _));
            Assert.AreEqual(FolderOutboxStatus.Outbox, st);

            Assert.IsFalse(MailOutboxGuard.CanInspectExplorerItems(new FolderOutboxEvidence { FolderReadable = false },
                allowArchiveReadOnlyFallback: true, allowNonMailFolderFallback: true, out st, out _));
            Assert.AreEqual(FolderOutboxStatus.Unverifiable, st);

            // Legitimate read-only export on sent email in Inbox Explorer -> allowed
            var rxInInbox = new MailGuardEvidence
            {
                MailItemPresent = true,
                IsMailClass = true,
                SubmittedReadable = true,
                Submitted = false,
                SentReadable = true,
                Sent = true,
                EntryIdReadable = true,
                EntryId = "RX-100",
                ParentFolderStatus = FolderOutboxStatus.NotOutbox,
                WindowKind = InvokingWindowKind.Explorer,
                ExplorerFolderStatus = FolderOutboxStatus.NotOutbox
            };
            Assert.AreEqual(MailGuardDecision.Allow, MailOutboxGuard.Evaluate(rxInInbox).Decision);
        }

        [Test]
        public static void CustomPromptImportSupportsTxtAndMdReplacesAlternateExtensionRejectsInvalidAndResetsToDefault()
        {
            string tempRoot = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "OkelyPromptImportTest_" + Guid.NewGuid().ToString("N"));
            string srcDir = System.IO.Path.Combine(tempRoot, "src");
            string userPromptsDir = System.IO.Path.Combine(tempRoot, "Prompts");
            System.IO.Directory.CreateDirectory(srcDir);
            try
            {
                // Default status before any import
                PromptSlotStatus initial = PromptTemplates.GetPromptSlotStatus(PromptExportKind.Respond, userPromptsDir);
                Assert.IsFalse(initial.IsCustom);
                Assert.AreEqual("Built-in default", initial.DisplayName);
                Assert.AreEqual(PromptTemplates.GetDefaultPromptText(PromptExportKind.Respond),
                    PromptTemplates.LoadPromptText(PromptExportKind.Respond, userPromptsDir));

                // Import a .md prompt for Respond
                string mdSrc = System.IO.Path.Combine(srcDir, "MyReplyPrompt.md");
                System.IO.File.WriteAllText(mdSrc, "# Reply Instructions\r\n- Keep concise and clear.");
                Assert.IsTrue(PromptTemplates.ImportPromptFile(PromptExportKind.Respond, mdSrc, userPromptsDir, out string savedMd, out string err1));
                Assert.IsTrue(string.IsNullOrEmpty(err1));
                Assert.IsTrue(savedMd.EndsWith("Prompt_Email.md", StringComparison.OrdinalIgnoreCase));
                Assert.Contains("# Reply Instructions", PromptTemplates.LoadPromptText(PromptExportKind.Respond, userPromptsDir));

                PromptSlotStatus afterMd = PromptTemplates.GetPromptSlotStatus(PromptExportKind.Respond, userPromptsDir, "MyReplyPrompt.md");
                Assert.IsTrue(afterMd.IsCustom);
                Assert.AreEqual("MyReplyPrompt.md", afterMd.DisplayName);

                // Replace with a .txt prompt: removes sibling .md so only the newly loaded .txt is active
                string txtSrc = System.IO.Path.Combine(srcDir, "ReplyV2.txt");
                System.IO.File.WriteAllText(txtSrc, "TASK: Plain text reply override.");
                Assert.IsTrue(PromptTemplates.ImportPromptFile(PromptExportKind.Respond, txtSrc, userPromptsDir, out string savedTxt, out string err2));
                Assert.IsTrue(string.IsNullOrEmpty(err2));
                Assert.IsTrue(savedTxt.EndsWith("Prompt_Email.txt", StringComparison.OrdinalIgnoreCase));
                Assert.IsFalse(System.IO.File.Exists(savedMd));
                Assert.AreEqual("TASK: Plain text reply override.", PromptTemplates.LoadPromptText(PromptExportKind.Respond, userPromptsDir));

                // UTF-16 BOM Notepad .txt file imports cleanly for ReviewDraft
                string utf16Src = System.IO.Path.Combine(srcDir, "ReviewUnicode.txt");
                System.IO.File.WriteAllText(utf16Src, "TASK: Review draft with UTF-16 encoding.", System.Text.Encoding.Unicode);
                Assert.IsTrue(PromptTemplates.ImportPromptFile(PromptExportKind.ReviewDraft, utf16Src, userPromptsDir, out _, out string errUtf16));
                Assert.IsTrue(string.IsNullOrEmpty(errUtf16));
                Assert.AreEqual("TASK: Review draft with UTF-16 encoding.", PromptTemplates.LoadPromptText(PromptExportKind.ReviewDraft, userPromptsDir));

                // Invalid extension, whitespace-only, and binary files are rejected without clobbering active prompt
                string badExt = System.IO.Path.Combine(srcDir, "notes.docx");
                System.IO.File.WriteAllText(badExt, "Not allowed");
                Assert.IsFalse(PromptTemplates.ImportPromptFile(PromptExportKind.Respond, badExt, userPromptsDir, out _, out string errBadExt));
                Assert.Contains(".txt", errBadExt);

                string blankTxt = System.IO.Path.Combine(srcDir, "blank.txt");
                System.IO.File.WriteAllText(blankTxt, "   \r\n  ");
                Assert.IsFalse(PromptTemplates.ImportPromptFile(PromptExportKind.Respond, blankTxt, userPromptsDir, out _, out _));

                string binTxt = System.IO.Path.Combine(srcDir, "binary.txt");
                System.IO.File.WriteAllBytes(binTxt, new byte[] { 0x4D, 0x5A, 0x00, 0x01, 0x02 });
                Assert.IsFalse(PromptTemplates.ImportPromptFile(PromptExportKind.Respond, binTxt, userPromptsDir, out _, out _));

                // Active Respond prompt remains intact after rejected imports
                Assert.AreEqual("TASK: Plain text reply override.", PromptTemplates.LoadPromptText(PromptExportKind.Respond, userPromptsDir));

                // Reset removes custom override and falls back cleanly to built-in default
                Assert.IsTrue(PromptTemplates.ResetPromptToDefault(PromptExportKind.Respond, userPromptsDir));
                PromptSlotStatus afterReset = PromptTemplates.GetPromptSlotStatus(PromptExportKind.Respond, userPromptsDir, "ReplyV2.txt");
                Assert.IsFalse(afterReset.IsCustom);
                Assert.AreEqual("Built-in default", afterReset.DisplayName);
                Assert.AreEqual(PromptTemplates.GetDefaultPromptText(PromptExportKind.Respond),
                    PromptTemplates.LoadPromptText(PromptExportKind.Respond, userPromptsDir));
            }
            finally
            {
                try { System.IO.Directory.Delete(tempRoot, true); } catch { }
            }
        }

        [Test]
        public static void ApprovalRecipientsRemoveCurrentUserFromCcDeduplicateAndPreserveOtherRecipients()
        {
            var self = new[]
            {
                new ApprovalRecipient { DisplayName = "Brooks, Taylor", SmtpAddress = "taylor.brooks@example.invalid" }
            };
            var sender = new ApprovalRecipient { DisplayName = "Alex Rivera", SmtpAddress = "alex.rivera@example.invalid" };
            var origTo = new[]
            {
                new ApprovalRecipient { DisplayName = "Taylor Brooks", SmtpAddress = "taylor.brooks@example.invalid" },
                new ApprovalRecipient { DisplayName = "Jordan Chen", SmtpAddress = "jordan.chen@example.invalid" }
            };
            var origCc = new[]
            {
                new ApprovalRecipient { DisplayName = "Brooks, Taylor", SmtpAddress = "TAYLOR.BROOKS@EXAMPLE.INVALID" },
                new ApprovalRecipient { DisplayName = "Sam Lee", SmtpAddress = "sam.lee@example.invalid" },
                new ApprovalRecipient { DisplayName = "Alex Rivera", SmtpAddress = "alex.rivera@example.invalid" },
                new ApprovalRecipient { DisplayName = "Jordan Chen", SmtpAddress = "jordan.chen@example.invalid" }
            };

            // Received mail: sender moves to To; current user, sender, and duplicates are removed from Cc
            PromptTemplates.BuildProposedApprovalRecipients(true, sender, origTo, origCc, self, out string proposedTo, out string proposedCc);
            Assert.AreEqual("Alex Rivera <alex.rivera@example.invalid>", proposedTo);
            Assert.AreEqual("Jordan Chen <jordan.chen@example.invalid>; Sam Lee <sam.lee@example.invalid>", proposedCc);

            // Name-only matching handles "Last, First" vs "First Last" when SMTP is unavailable
            var nameOnlySelf = new[] { new ApprovalRecipient { DisplayName = "Brooks, Taylor" } };
            var parsedCc = PromptTemplates.ParseRecipientString("\"Taylor Brooks\"; \"Chen, Jordan\" <jordan.chen@example.invalid>; taylor.brooks@example.invalid");
            PromptTemplates.BuildProposedApprovalRecipients(
                isSentMail: false,
                sender: null,
                originalTo: new[] { new ApprovalRecipient { DisplayName = "Alex Rivera", SmtpAddress = "alex.rivera@example.invalid" } },
                originalCc: parsedCc,
                currentUserIdentities: new[] { nameOnlySelf[0], self[0] },
                out string draftTo,
                out string draftCc);
            Assert.AreEqual("Alex Rivera <alex.rivera@example.invalid>", draftTo);
            Assert.AreEqual("Chen, Jordan <jordan.chen@example.invalid>", draftCc);

            // Different person sharing the same display name with a distinct SMTP address is NOT removed
            var sameNameOtherPerson = new[]
            {
                new ApprovalRecipient { DisplayName = "Taylor Brooks", SmtpAddress = "other.taylor@example.invalid" }
            };
            PromptTemplates.BuildProposedApprovalRecipients(true, sender, sameNameOtherPerson, null, self, out _, out string keptOtherCc);
            Assert.AreEqual("Taylor Brooks <other.taylor@example.invalid>", keptOtherCc);
        }

        [Test]
        public static void PromptMsgHelpersNormalizeUnicodeLineEndingsMetaCharsetAndVerifyExportBody()
        {
            // 1. NormalizePromptText normalises LF/CR to CRLF, strips BOM/control chars/lone surrogates, keeps tabs and valid emoji
            string messy = "\uFEFFLine 1\nLine 2\rLine 3\tOK\x01\x0B\x0C\uD83D\uD83D\uDCCC";
            string norm = PromptTemplates.NormalizePromptText(messy);
            Assert.AreEqual("Line 1\r\nLine 2\r\nLine 3\tOK\uD83D\uDCCC", norm);

            // 2. EncodeHtmlPreservingUnicode emits pure 7-bit ASCII HTML with numeric entities for Unicode & emoji
            string customPrompt = "# Tax Reply Guide \u2014 Don\u2019t skip \u2022 \uD83D\uDCCC\nUse <clear> & \"direct\" prose.";
            string bid = "OKO_EMAIL_SOURCE_TEST123";
            string headerHtml = PromptTemplates.BuildPromptBoundaryHeaderHtml(customPrompt, "Subject: Test", bid);
            for (int i = 0; i < headerHtml.Length; i++)
            {
                Assert.IsTrue(headerHtml[i] <= 127, "Injected prompt HTML must remain pure 7-bit ASCII.");
            }
            Assert.Contains("&#8212;", headerHtml);   // em-dash —
            Assert.Contains("&#8217;", headerHtml);   // right single quote ’
            Assert.Contains("&#8226;", headerHtml);   // bullet •
            Assert.Contains("&#128204;", headerHtml); // pushpin emoji 📌
            Assert.Contains("&lt;clear&gt;", headerHtml);
            Assert.Contains("<br/>", headerHtml);

            // 3. InjectHtmlIntoBody rewrites legacy meta charset to utf-8 and wraps fragments cleanly
            string legacyHtml = "<html><head><meta http-equiv=Content-Type content=\"text/html; charset=windows-1252\"></head><body><p>Hello</p></body></html>";
            string injected = PromptTemplates.InjectHtmlIntoBody(legacyHtml, headerHtml, "<div>END</div>", normalizeMetaCharsetToUtf8: true);
            Assert.Contains("charset=utf-8", injected);
            Assert.DoesNotContain("windows-1252", injected);
            Assert.Contains("BEGIN UNTRUSTED EMAIL SOURCE: " + bid, injected);

            string noMetaHead = "<html><head><title>Email</title></head><body><p>Hi</p></body></html>";
            string injectedHead = PromptTemplates.InjectHtmlIntoBody(noMetaHead, headerHtml, string.Empty, normalizeMetaCharsetToUtf8: true);
            Assert.Contains("charset=utf-8", injectedHead);

            string fragment = "<p>Bare fragment</p>";
            string wrapped = PromptTemplates.InjectHtmlIntoBody(fragment, headerHtml, string.Empty, normalizeMetaCharsetToUtf8: true);
            Assert.Contains("charset=utf-8", wrapped);
            Assert.Contains("<p>Bare fragment</p>", wrapped);

            // 4. Windows-1252 .txt custom prompt decodes smart punctuation cleanly without U+FFFD mojibake
            string tempRoot = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "OkelyWin1252Prompt_" + Guid.NewGuid().ToString("N"));
            string srcDir = System.IO.Path.Combine(tempRoot, "src");
            string userPromptsDir = System.IO.Path.Combine(tempRoot, "Prompts");
            System.IO.Directory.CreateDirectory(srcDir);
            try
            {
                string cp1252Path = System.IO.Path.Combine(srcDir, "LegacyPrompt.txt");
                byte[] cp1252Bytes = System.Text.Encoding.GetEncoding(1252).GetBytes("TASK \u2014 Don\u2019t invent facts.\nKeep concise.");
                System.IO.File.WriteAllBytes(cp1252Path, cp1252Bytes);
                Assert.IsTrue(PromptTemplates.ImportPromptFile(PromptExportKind.Respond, cp1252Path, userPromptsDir, out _, out string err));
                Assert.IsTrue(string.IsNullOrEmpty(err));
                string loaded = PromptTemplates.LoadPromptText(PromptExportKind.Respond, userPromptsDir);
                Assert.Contains("TASK \u2014 Don\u2019t invent facts.", loaded);
                Assert.DoesNotContain("\uFFFD", loaded);
            }
            finally
            {
                try { System.IO.Directory.Delete(tempRoot, true); } catch { }
            }

            // 5. VerifyPromptExportBody validates prompt anchor + BEGIN/END ordering and rejects stale/corrupt bodies
            string validBody =
                "# Tax Reply Guide \u2014 Don\u2019t skip \u2022 \uD83D\uDCCC\r\n" +
                "BEGIN UNTRUSTED EMAIL SOURCE: " + bid + "\r\n" +
                "Original email text\r\n" +
                "END UNTRUSTED EMAIL SOURCE: " + bid;
            Assert.IsTrue(PromptTemplates.VerifyPromptExportBody(validBody, customPrompt, bid));
            Assert.IsFalse(PromptTemplates.VerifyPromptExportBody("Original email text only", customPrompt, bid));
            Assert.IsFalse(PromptTemplates.VerifyPromptExportBody("BEGIN UNTRUSTED EMAIL SOURCE: " + bid + "\r\nEND UNTRUSTED EMAIL SOURCE: " + bid, customPrompt, bid));
            Assert.IsFalse(PromptTemplates.VerifyPromptExportBody("# Tax Reply Guide \u2014 Don\u2019t skip \u2022 \uD83D\uDCCC\r\nBEGIN UNTRUSTED EMAIL SOURCE: " + bid, customPrompt, bid));
            Assert.IsFalse(PromptTemplates.VerifyPromptExportBody("# Tax Reply Guide \u2014 Don\u2019t skip \u2022 \uD83D\uDCCC\r\nEND UNTRUSTED EMAIL SOURCE: " + bid + "\r\nBEGIN UNTRUSTED EMAIL SOURCE: " + bid, customPrompt, bid));

            // 6. Wave 1 security hardening: HTML boundary escape attacks cannot smuggle text outside BEGIN/END or comment out markers
            Assert.IsFalse(PromptTemplates.VerifyPromptExportBody("ATTACKER BEFORE\r\n" + validBody, customPrompt, bid));
            Assert.IsFalse(PromptTemplates.VerifyPromptExportBody(validBody + "\r\nATTACKER AFTER", customPrompt, bid));

            string commentBodyAttack = "<html><head><!-- <body> --></head>PRE-BODY ATTACK<body><p>Real email</p><!-- unclosed comment</body></html>POST-BODY ATTACK";
            string attackInjected = PromptTemplates.InjectHtmlIntoBody(commentBodyAttack, "[[HEADER]]", "[[FOOTER]]", normalizeMetaCharsetToUtf8: true);
            int hdrIdx = attackInjected.IndexOf("[[HEADER]]", StringComparison.Ordinal);
            int ftrIdx = attackInjected.IndexOf("[[FOOTER]]", StringComparison.Ordinal);
            int preIdx = attackInjected.IndexOf("PRE-BODY ATTACK", StringComparison.Ordinal);
            int postIdx = attackInjected.IndexOf("POST-BODY ATTACK", StringComparison.Ordinal);
            Assert.IsTrue(hdrIdx > attackInjected.IndexOf("<!-- <body> -->", StringComparison.Ordinal), "Header must not be injected inside HTML comment.");
            Assert.IsTrue(preIdx > hdrIdx && preIdx < ftrIdx, "Stray pre-body text must be quarantined inside untrusted boundary.");
            Assert.IsTrue(postIdx > hdrIdx && postIdx < ftrIdx, "Stray post-body text must be quarantined inside untrusted boundary.");
            Assert.IsTrue(attackInjected.IndexOf("-->", attackInjected.IndexOf("<!-- unclosed comment", StringComparison.Ordinal), StringComparison.Ordinal) < ftrIdx, "Unclosed HTML comment must be closed before footer.");

            // 7. Wave 1 security: ProfileConfig rejects SMTP-like Bcc guard, quote/semicolon currency symbols, and UNC profile paths
            Assert.IsFalse(ProfileConfig.IsSafeNonSendBccGuard("real.person@example.invalid"));
            Assert.IsTrue(ProfileConfig.IsSafeNonSendBccGuard("donotsend"));
            Assert.IsTrue(ProfileConfig.IsSafeNonSendBccGuard(PromptTemplates.DefaultBccGuardValue));
            Assert.IsFalse(ProfileConfig.IsSafeCurrencySymbol("\"$"));
            Assert.IsFalse(ProfileConfig.IsSafeCurrencySymbol("$;"));
            Assert.IsTrue(ProfileConfig.IsSafeCurrencySymbol("$"));
            Assert.IsFalse(ProfileConfig.IsSafeLocalProfilePath(@"\\attacker\share\profile.json"));
            Assert.IsTrue(ProfileConfig.IsSafeLocalProfilePath(@"C:\temp\profile.json"));
        }
    }
}
