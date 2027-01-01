using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Text;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Outlook;
using OKO.Shared;

namespace OKO.Outlook
{
    /// <summary>
    /// Implements Approval (Approval, Safe Reply All), Prompts (Respond, Review draft, Change draft),
    /// and Save Email (Save Email, Subject, Save Folder) using detached .oft/.msg snapshots,
    /// editable external Prompt_*.txt templates, untrusted-source boundaries, attachment parity checks,
    /// idempotent Approval markers, non-send Bcc safety guards, and zero live-item mutations or auto-sending.
    /// </summary>
    internal sealed class OutlookExportAndApprovalCommands
    {
        private const int OlTemplate = 2;
        private const int OlMsgUnicode = 9;
        private const int Utf8Codepage = 65001;
        private const int OlFolderDrafts = 16;
        private const int OlTo = 1;
        private const int OlCC = 2;
        private const int OlBCC = 3;
        private const int OlFormatPlain = 1;
        private const int OlFormatHtml = 2;
        private const int OlFormatRichText = 3;
        private const int OlUserPropertyYesNo = 6;

        private readonly OutlookController _ctrl;

        public OutlookExportAndApprovalCommands(OutlookController ctrl)
        {
            _ctrl = ctrl;
        }

        public void Execute(string tag, object context)
        {
            switch (tag)
            {
                case "Approval":
                    RunApprovalDraft(context);
                    break;
                case "SafeReplyAll":
                    RunSafeReplyAll(context);
                    break;
                case "Respond":
                    RunPromptExport(PromptExportKind.Respond, context);
                    break;
                case "ReviewDraft":
                    RunPromptExport(PromptExportKind.ReviewDraft, context);
                    break;
                case "ChangeDraft":
                    RunPromptExport(PromptExportKind.ChangeDraft, context);
                    break;
                case "ManagePrompts":
                    _ctrl.ShowManagePromptsDialog();
                    break;
                case "SaveEmail":
                    RunSaveEmail(context, promptSubject: false);
                    break;
                case "SaveEmailSubject":
                    RunSaveEmail(context, promptSubject: true);
                    break;
                case "SaveFolder":
                    RunChooseSaveFolder();
                    break;
            }
        }

        // ---- Save Folder (session-only, defaults to OS redirected Downloads) ----

        private void RunChooseSaveFolder()
        {
            string defaultDownloads = KnownFolderHelper.GetDownloadsFolder();
            SaveFolderChoice choice = UiPrompts.PromptSaveFolder(_ctrl.SessionExportFolder, defaultDownloads);
            if (choice == null || choice.Cancelled) return;
            if (choice.ResetToDownloads)
            {
                _ctrl.SessionExportFolder = defaultDownloads;
            }
            else if (!string.IsNullOrWhiteSpace(choice.SelectedFolder))
            {
                _ctrl.SessionExportFolder = choice.SelectedFolder;
            }
            else
            {
                return;
            }
            _ctrl.InvalidateAllRibbons();
        }

        // ---- Approval (supports BOTH unsent draft via .oft snapshot AND sent/received mail via Forward) ----

        private void RunApprovalDraft(object context)
        {
            if (!TryResolveSingleMail(context, preferInlineDraft: true, out dynamic source, out dynamic sourceWordEditor, out bool sourceFromSelection, out string err))
            {
                UiPrompts.ShowWarning("OKO - Approval", err);
                return;
            }

            dynamic target = null;
            dynamic targetInspector = null;
            dynamic targetDoc = null;
            bool completed = false;
            try
            {
                MailGuardResult guard = OutlookController.EvaluateMailGuard((object)source, context);
                if (!guard.IsAllowed)
                {
                    UiPrompts.ShowWarning("OKO - Approval", OutlookController.FormatGuardBlockReason("Approval drafts", guard));
                    return;
                }

                if (!OutlookController.TryReadItemSent((object)source, out bool isSentMail))
                {
                    UiPrompts.ShowWarning("OKO - Approval", "Approval drafts cannot be prepared because message sent state could not be verified.");
                    return;
                }
                string currentText = string.Empty;
                if (!isSentMail)
                {
                    currentText = ReadLiveText(source, sourceWordEditor);
                    if (IsAlreadyPreparedApproval(source, currentText))
                    {
                        UiPrompts.ShowInfo("OKO - Approval", "This draft has already been prepared for approval.");
                        return;
                    }
                }

                GetToAndCcRecipientEntries((object)source, out List<ApprovalRecipient> originalTo, out List<ApprovalRecipient> originalCc);
                var currentUserIdentities = CollectCurrentUserIdentities(source);
                ApprovalRecipient senderRecip = isSentMail
                    ? new ApprovalRecipient
                    {
                        DisplayName = SafeGetString(() => Convert.ToString(source.SenderName)),
                        SmtpAddress = OutlookCopyDetailsCommands.ResolveSenderSmtpAddress(source)
                    }
                    : null;

                PromptTemplates.BuildProposedApprovalRecipients(
                    isSentMail,
                    senderRecip,
                    originalTo,
                    originalCc,
                    currentUserIdentities,
                    out string proposedTo,
                    out string proposedCc);

                int expectedAttachments = GetAttachmentCountReleased(source);

                // Re-verify guard immediately before creating the detached copy or forwarding.
                MailGuardResult preCopyGuard = OutlookController.EvaluateMailGuard((object)source, context);
                if (!preCopyGuard.IsAllowed ||
                    !OutlookController.TryReadItemSent((object)source, out bool currentSent) ||
                    currentSent != isSentMail)
                {
                    UiPrompts.ShowWarning("OKO - Approval", OutlookController.FormatGuardBlockReason("Approval drafts", preCopyGuard));
                    return;
                }

                // Create detached copy (Forward for sent mail; OFT snapshot for unsent draft so original draft is never modified)
                target = isSentMail
                    ? source.Forward()
                    : CreateDetachedDraftCopyViaOft(source);

                // Clear all live recipients before displaying Inspector
                ClearAllRecipients(target);

                // Always populate the non-send Bcc safety placeholder so Approval drafts cannot be accidentally dispatched
                AddBccSafetyGuard(target);

                target.Subject = PromptTemplates.FormatApprovalSubject(SafeGetString(() => Convert.ToString(source.Subject)));

                // Capture snapshot body BEFORE Display(false) so Outlook cannot inject a duplicate default signature.
                // Track read success explicitly so a COM read failure can never overwrite the body with "".
                int bodyFormat = OutlookController.GetMailBodyFormat((object)target);
                string snapHtmlOrText = null;
                byte[] snapRtf = null;
                bool capturedSnap = false;
                if (!isSentMail)
                {
                    if (bodyFormat == OlFormatHtml)
                    {
                        try { snapHtmlOrText = Convert.ToString(target.HTMLBody); capturedSnap = snapHtmlOrText != null; } catch { }
                    }
                    else if (bodyFormat == OlFormatRichText)
                    {
                        try { snapRtf = target.RTFBody as byte[]; capturedSnap = snapRtf != null; } catch { }
                    }
                    else
                    {
                        try { snapHtmlOrText = Convert.ToString(target.Body); capturedSnap = snapHtmlOrText != null; } catch { }
                    }
                }

                target.Display(false);

                if (!isSentMail && capturedSnap)
                {
                    if (bodyFormat == OlFormatHtml && snapHtmlOrText != null) target.HTMLBody = snapHtmlOrText;
                    else if (snapRtf != null) target.RTFBody = snapRtf;
                    else if (snapHtmlOrText != null) target.Body = snapHtmlOrText;
                }

                targetInspector = target.GetInspector;
                try { targetDoc = targetInspector.WordEditor; } catch { }

                if (!isSentMail)
                {
                    int actualAttachments = GetAttachmentCountReleased(target);
                    if (actualAttachments != expectedAttachments)
                    {
                        throw new InvalidOperationException("The detached draft copy did not preserve all attachments. Save the source draft and retry.");
                    }
                    if (targetDoc != null)
                    {
                        string copiedText = SafeGetString(() => Convert.ToString(targetDoc.Content.Text));
                        if (!string.Equals(NormaliseLineEndings(currentText), NormaliseLineEndings(copiedText), StringComparison.Ordinal))
                        {
                            throw new InvalidOperationException("The detached draft copy did not match the latest editor text. Save the source draft and retry.");
                        }
                    }
                }

                string greeting = _ctrl.Profile.ApprovalGreeting;
                string headingText = PromptTemplates.BuildApprovalHeadingText(greeting, proposedTo, proposedCc, isSentMail);

                if (targetDoc != null)
                {
                    dynamic ins = targetDoc.Range(0, 0);
                    ins.InsertBefore(headingText);

                    if (bodyFormat != OlFormatPlain)
                    {
                        int introLen = PromptTemplates.GetApprovalIntroLength(greeting);
                        int headingEnd = Math.Max(introLen, headingText.Length - (isSentMail ? 4 : 2));
                        dynamic headingRange = targetDoc.Range(introLen, headingEnd);
                        Color accent = ColorPalette.TryParseHex(_ctrl.Profile.ApprovalColourHex, out Color ac)
                            ? ac
                            : _ctrl.Profile.Palette.GetColor(SwatchKind.Primary);
                        headingRange.Font.Color = ColorPalette.ToOleColor(accent);
                        headingRange.Font.Bold = -1; // msoTrue / wdToggle bold
                        headingRange.ParagraphFormat.SpaceBefore = 0f;
                        headingRange.ParagraphFormat.SpaceAfter = 0f;
                        ComHelper.SafeRelease((object)headingRange);
                    }

                    dynamic caret = targetDoc.Range(headingText.Length, headingText.Length);
                    caret.Select();
                    ComHelper.SafeRelease((object)caret);
                    ComHelper.SafeRelease((object)ins);
                }
                else if (bodyFormat == OlFormatHtml)
                {
                    string headerHtml = PromptTemplates.BuildApprovalHeaderHtml(proposedTo, proposedCc, string.Empty, SafeGetString(() => Convert.ToString(source.Subject)));
                    target.HTMLBody = PromptTemplates.InjectHtmlIntoBody(SafeGetString(() => Convert.ToString(target.HTMLBody)), headerHtml, string.Empty);
                }
                else
                {
                    target.Body = headingText + SafeGetString(() => Convert.ToString(target.Body));
                }

                // Stamp idempotency UserProperty and save the separate unsent approval draft (NEVER send!)
                dynamic props = null;
                dynamic marker = null;
                try
                {
                    props = target.UserProperties;
                    marker = props.Add(PromptTemplates.ApprovalMarkerProperty, OlUserPropertyYesNo, false, Type.Missing);
                    marker.Value = true;
                }
                catch { }
                finally
                {
                    ComHelper.SafeRelease((object)marker);
                    ComHelper.SafeRelease((object)props);
                }

                target.Save();
                completed = true;
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Approval", "Could not prepare approval draft: " + ex.Message);
            }
            finally
            {
                ComHelper.SafeRelease((object)targetDoc);
                if (target != null && !completed)
                {
                    try { target.Close(1); } catch { } // olDiscard = 1
                }
                ComHelper.SafeRelease((object)targetInspector);
                ComHelper.SafeRelease((object)target);
                if (sourceFromSelection)
                {
                    ComHelper.SafeRelease((object)source);
                }
            }
        }

        // ---- Safe Reply All (standard Outlook ReplyAll + non-send Bcc safety placeholder; never sends) ----

        private void RunSafeReplyAll(object context)
        {
            if (!TryResolveSingleMail(context, preferInlineDraft: false, out dynamic source, out _, out bool sourceFromSelection, out string err))
            {
                UiPrompts.ShowWarning("OKO - Safe Reply All", err);
                return;
            }

            dynamic reply = null;
            bool completed = false;
            try
            {
                MailGuardResult guard = OutlookController.EvaluateMailGuard((object)source, context);
                if (!guard.IsAllowed)
                {
                    UiPrompts.ShowWarning("OKO - Safe Reply All", OutlookController.FormatGuardBlockReason("Safe Reply All", guard));
                    return;
                }

                if (!OutlookController.TryReadItemSent((object)source, out bool isSent))
                {
                    UiPrompts.ShowWarning("OKO - Safe Reply All", "Safe Reply All cannot be prepared because message sent state could not be verified.");
                    return;
                }
                if (!isSent)
                {
                    UiPrompts.ShowWarning("OKO - Safe Reply All", "Safe Reply All requires a sent or received email.");
                    return;
                }

                // Re-verify guard and sent state immediately before invoking ReplyAll().
                MailGuardResult preReplyGuard = OutlookController.EvaluateMailGuard((object)source, context);
                if (!preReplyGuard.IsAllowed)
                {
                    UiPrompts.ShowWarning("OKO - Safe Reply All", OutlookController.FormatGuardBlockReason("Safe Reply All", preReplyGuard));
                    return;
                }
                if (!OutlookController.TryReadItemSent((object)source, out bool currentSent))
                {
                    UiPrompts.ShowWarning("OKO - Safe Reply All", "Safe Reply All cannot be prepared because message sent state could not be verified.");
                    return;
                }
                if (!currentSent)
                {
                    UiPrompts.ShowWarning("OKO - Safe Reply All", "Safe Reply All requires a sent or received email.");
                    return;
                }

                reply = source.ReplyAll();
                if (reply == null || !OutlookController.IsMailItem((object)reply))
                {
                    throw new InvalidOperationException("Outlook did not return a reply email.");
                }

                // Preserve all ReplyAll recipients, subject, and quoted thread; attach non-send Bcc safety guard.
                AddBccSafetyGuard(reply);

                reply.Display(false);
                completed = true;
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Safe Reply All", "Could not prepare safe reply draft: " + ex.Message);
            }
            finally
            {
                if (reply != null && !completed)
                {
                    try { reply.Close(1); } catch { } // olDiscard = 1
                }
                ComHelper.SafeRelease((object)reply);
                if (sourceFromSelection)
                {
                    ComHelper.SafeRelease((object)source);
                }
            }
        }

        private void AddBccSafetyGuard(dynamic target)
        {
            string configured = ProfileConfig.IsSafeNonSendBccGuard(_ctrl.Profile.ApprovalBccPlaceholder)
                ? _ctrl.Profile.ApprovalBccPlaceholder.Trim()
                : PromptTemplates.DefaultBccGuardValue;
            // Upgrade legacy bare "donotsend" to bracketed non-send guard so a mailbox/alias named donotsend can never resolve.
            string guardAddr = string.Equals(configured, "donotsend", StringComparison.OrdinalIgnoreCase)
                ? PromptTemplates.DefaultBccGuardValue
                : configured;

            dynamic targetRecips = null;
            dynamic placeholder = null;
            try
            {
                targetRecips = target.Recipients;
                if (targetRecips == null)
                {
                    throw new InvalidOperationException("Recipient collection is unavailable; could not attach non-send Bcc safety guard.");
                }
                placeholder = targetRecips.Add(guardAddr);
                if (placeholder == null)
                {
                    throw new InvalidOperationException("Could not add non-send Bcc safety guard recipient.");
                }
                placeholder.Type = OlBCC;

                // Explicitly invoke Recipient.Resolve() so Outlook checks GAL/Contacts/AutoComplete right now.
                // Fail closed: if Resolve() returns true, Resolved becomes true, or Resolve() fails on live COM, abort & discard draft!
                bool isRealCom = System.Runtime.InteropServices.Marshal.IsComObject((object)placeholder);
                bool resolved = false;
                try
                {
                    resolved = Convert.ToBoolean(placeholder.Resolve());
                }
                catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) when (!isRealCom)
                {
                    // Managed test fake without Resolve() method -> fall back to Resolved property
                    try { resolved = Convert.ToBoolean(placeholder.Resolved); } catch { }
                }
                catch (Exception ex) when (isRealCom)
                {
                    throw new InvalidOperationException("Could not verify non-send Bcc safety guard via Recipient.Resolve(); aborting draft creation.", ex);
                }

                if (!resolved)
                {
                    try { resolved = Convert.ToBoolean(placeholder.Resolved); } catch { }
                }

                if (resolved)
                {
                    throw new InvalidOperationException(
                        $"Non-send Bcc safety guard '{guardAddr}' unexpectedly resolved to a real mailbox or contact; aborting draft creation to prevent accidental send.");
                }
            }
            finally
            {
                ComHelper.SafeRelease((object)placeholder);
                ComHelper.SafeRelease((object)targetRecips);
            }
        }

        private dynamic CreateDetachedDraftCopyViaOft(dynamic source)
        {
            SweepStaleTempDirectories();
            string tempDir = Path.Combine(SettingsStore.GetDefaultDataDirectory(), "Temp", "Approval_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            string oftPath = Path.Combine(tempDir, "draft.oft");
            dynamic session = null;
            dynamic draftsFolder = null;
            try
            {
                source.SaveAs(oftPath, OlTemplate);
                session = _ctrl.App.Session;
                draftsFolder = session.GetDefaultFolder(OlFolderDrafts);
                return _ctrl.App.CreateItemFromTemplate(oftPath, draftsFolder);
            }
            finally
            {
                ComHelper.SafeRelease((object)draftsFolder);
                ComHelper.SafeRelease((object)session);
                try { if (File.Exists(oftPath)) File.Delete(oftPath); } catch { }
                try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
            }
        }

        private bool IsAlreadyPreparedApproval(dynamic mail, string currentText)
        {
            dynamic props = null;
            dynamic marker = null;
            try
            {
                props = mail.UserProperties;
                foreach (string markerName in new[] { PromptTemplates.ApprovalMarkerProperty, PromptTemplates.LegacyApprovalMarkerProperty })
                {
                    marker = props.Find(markerName, true);
                    if (marker != null)
                    {
                        bool val = Convert.ToBoolean(marker.Value);
                        ComHelper.SafeRelease((object)marker);
                        marker = null;
                        if (val) return true;
                    }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)marker);
                ComHelper.SafeRelease((object)props);
            }

            return PromptTemplates.IsAlreadyPreparedApprovalText(currentText, _ctrl.Profile.ApprovalGreeting);
        }

        // ---- Prompt Exports (Respond, Review draft, Change draft -> detached Unicode .msg with editable Prompt_*.txt + source boundary) ----

        private void RunPromptExport(PromptExportKind kind, object context)
        {
            bool requiresDraft = kind == PromptExportKind.ReviewDraft || kind == PromptExportKind.ChangeDraft;
            if (!TryResolveSingleMail(context, preferInlineDraft: requiresDraft, out dynamic srcMail, out dynamic srcWordDoc, out bool srcFromSelection, out string err))
            {
                UiPrompts.ShowWarning("OKO - Prompt Export", err);
                return;
            }

            try
            {
                MailGuardResult guard = OutlookController.EvaluateMailGuard((object)srcMail, context);
                if (!guard.IsAllowed)
                {
                    UiPrompts.ShowWarning("OKO - Prompt Export", OutlookController.FormatGuardBlockReason("Prompt export", guard));
                    return;
                }

                if (!OutlookController.TryReadItemSent((object)srcMail, out bool isSent))
                {
                    UiPrompts.ShowWarning("OKO - Prompt Export", "Prompt export is blocked because message sent state could not be verified.");
                    return;
                }
                if (requiresDraft && isSent)
                {
                    UiPrompts.ShowWarning("OKO - Prompt Export", $"{PromptTemplates.GetPrefixTag(kind)} requires an unsent draft.");
                    return;
                }

                string folder = EnsureExportFolder();
                if (folder == null) return;

                string promptText = LoadExternalOrDefaultPrompt(kind);
                DateTimeOffset stamp = ResolveMailExportTimestamp(srcMail, out bool isUnsentExport);
                string subject = SafeGetString(() => Convert.ToString(srcMail.Subject));
                string fileName = ExportNamingService.BuildPromptExportFileName(
                    stamp,
                    isUnsentExport,
                    subject,
                    kind,
                    _ctrl.ZuluUtc,
                    timeZone: _ctrl.ActiveTimeZone);
                string destPath = ExportNamingService.ResolveUniquePath(folder, fileName);
                bool wroteOutput = false;

                try
                {
                    int attachCount = ExportPromptViaDetachedMsg(srcMail, srcWordDoc, context, requiresDraft, promptText, stamp, isUnsentExport, destPath, out wroteOutput);
                    if (!File.Exists(destPath) || new FileInfo(destPath).Length == 0)
                    {
                        throw new IOException("Exported MSG file is missing or empty.");
                    }
                    UiPrompts.ShowExportResult("OKO - Prompt Export",
                        $"Exported Unicode .msg with task prompt and source boundary ({attachCount} attachment(s) retained; original email untouched):\n{destPath}", folder, destPath);
                }
                catch (Exception ex)
                {
                    if (wroteOutput)
                    {
                        try { if (File.Exists(destPath)) File.Delete(destPath); } catch { }
                    }
                    UiPrompts.ShowError("OKO - Prompt Export", "Export failed: " + ex.Message);
                }
            }
            finally
            {
                if (srcFromSelection)
                {
                    ComHelper.SafeRelease((object)srcMail);
                }
            }
        }

        private int ExportPromptViaDetachedMsg(
            dynamic srcMail,
            dynamic srcWordDoc,
            object invokingContext,
            bool requiresDraft,
            string promptText,
            DateTimeOffset timestamp,
            bool isUnsent,
            string outputPath,
            out bool wroteOutput)
        {
            wroteOutput = false;
            SweepStaleTempDirectories();
            string tempDir = Path.Combine(SettingsStore.GetDefaultDataDirectory(), "Temp", "Prompt_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            string snapshotPath = Path.Combine(tempDir, "source.msg");

            dynamic session = null;
            dynamic copy = null;
            dynamic copyInspector = null;
            dynamic copyDoc = null;
            dynamic copyContent = null;
            try
            {
                int expectedAttachments = GetAttachmentCountReleased(srcMail);

                // Re-verify guard immediately before serialising the source email.
                MailGuardResult preExportGuard = OutlookController.EvaluateMailGuard((object)srcMail, invokingContext);
                if (!preExportGuard.IsAllowed)
                {
                    throw new InvalidOperationException(OutlookController.FormatGuardBlockReason("Prompt export", preExportGuard));
                }
                if (requiresDraft && OutlookController.IsItemSent((object)srcMail))
                {
                    throw new InvalidOperationException("Source draft is no longer unsent; export stopped.");
                }

                // SaveAs serializes the mailbox item to a local detached MSG without modifying or saving the mailbox item
                srcMail.SaveAs(snapshotPath, OlMsgUnicode);
                session = _ctrl.App.Session;
                copy = session.OpenSharedItem(snapshotPath);
                if (copy == null || !OutlookController.IsMailItem((object)copy))
                {
                    throw new InvalidOperationException("Could not open detached MSG snapshot.");
                }
                int snapshotAttachments = GetAttachmentCountReleased(copy);
                if (snapshotAttachments != expectedAttachments)
                {
                    throw new InvalidOperationException("Attachment inventory did not match the source email.");
                }

                string boundaryId = PromptTemplates.CreateSourceBoundaryId();
                string metadata = BuildPromptMetadata(srcMail, timestamp, isUnsent);
                string headerText = PromptTemplates.BuildPromptBoundaryHeaderText(promptText, metadata, boundaryId);
                string footerText = PromptTemplates.BuildPromptBoundaryFooterText(boundaryId);

                int bodyFmt = OutlookController.GetMailBodyFormat((object)copy);
                bool utf8CodepageSet = false;
                try
                {
                    copy.InternetCodepage = Utf8Codepage;
                    utf8CodepageSet = true;
                }
                catch { }

                if (srcWordDoc != null || bodyFmt == OlFormatRichText)
                {
                    copy.Display(false);
                    copyInspector = copy.GetInspector;
                    copyDoc = copyInspector.WordEditor;
                    if (copyDoc == null)
                    {
                        throw new InvalidOperationException("Word editor unavailable for detached export copy.");
                    }
                    copyContent = copyDoc.Content;
                    if (srcWordDoc != null)
                    {
                        string liveTxt = NormaliseLineEndings(SafeGetString(() => Convert.ToString(srcWordDoc.Content.Text)));
                        string copyTxt = NormaliseLineEndings(SafeGetString(() => Convert.ToString(copyContent.Text)));
                        if (!string.Equals(liveTxt, copyTxt, StringComparison.Ordinal))
                        {
                            throw new InvalidOperationException("Snapshot did not match current unsaved draft text. Save or pop out the draft and retry.");
                        }
                    }

                    dynamic startRange = null;
                    dynamic endRange = null;
                    try
                    {
                        string wordHeader = headerText.Replace("\r\n", "\r");
                        string wordFooter = footerText.Replace("\r\n", "\r");
                        startRange = copyDoc.Range(0, 0);
                        startRange.InsertBefore(wordHeader);
                        ComHelper.SafeRelease((object)copyContent);
                        copyContent = copyDoc.Content;
                        int endPos = Math.Max(0, Convert.ToInt32(copyContent.End) - 1);
                        endRange = copyDoc.Range(endPos, endPos);
                        endRange.InsertAfter(wordFooter);
                    }
                    finally
                    {
                        ComHelper.SafeRelease((object)endRange);
                        ComHelper.SafeRelease((object)startRange);
                    }

                    ComHelper.SafeRelease((object)copyContent);
                    copyContent = null;
                    ComHelper.SafeRelease((object)copyDoc);
                    copyDoc = null;
                }
                else if (bodyFmt == OlFormatHtml)
                {
                    string beforeHtml = PromptTemplates.BuildPromptBoundaryHeaderHtml(promptText, metadata, boundaryId);
                    string afterHtml = PromptTemplates.BuildPromptBoundaryFooterHtml(boundaryId);
                    copy.HTMLBody = PromptTemplates.InjectHtmlIntoBody(
                        SafeGetString(() => Convert.ToString(copy.HTMLBody)),
                        beforeHtml,
                        afterHtml,
                        normalizeMetaCharsetToUtf8: utf8CodepageSet);
                }
                else
                {
                    copy.Body = headerText + SafeGetString(() => Convert.ToString(copy.Body)) + footerText;
                }

                // Flush WordEditor and synchronise MAPI PR_BODY_W / PR_HTML / PR_RTF_COMPRESSED on the
                // detached temp snapshot before SaveAs (never touches the source mailbox item).
                string detachedSaveError = null;
                try
                {
                    copy.Save();
                }
                catch (Exception ex)
                {
                    detachedSaveError = ex.Message;
                }

                int finalAttachments = GetAttachmentCountReleased(copy);
                if (finalAttachments != expectedAttachments)
                {
                    throw new InvalidOperationException("Attachment inventory changed during prompt insertion; export stopped.");
                }

                copy.SaveAs(outputPath, OlMsgUnicode);
                wroteOutput = true;

                // Close and release the detached working copy before verifying the written .msg file on disk.
                try { copy.Close(1); } catch { } // olDiscard = 1
                ComHelper.SafeRelease((object)copyInspector);
                copyInspector = null;
                ComHelper.SafeRelease((object)copy);
                copy = null;

                if (!File.Exists(outputPath) || new FileInfo(outputPath).Length == 0)
                {
                    throw new IOException("Exported MSG file is missing or empty.");
                }
                VerifyExportedPromptMsg(session, outputPath, promptText, boundaryId, expectedAttachments, detachedSaveError);
                return finalAttachments;
            }
            finally
            {
                ComHelper.SafeRelease((object)copyContent);
                ComHelper.SafeRelease((object)copyDoc);
                if (copy != null)
                {
                    try { copy.Close(1); } catch { } // olDiscard = 1
                }
                ComHelper.SafeRelease((object)copyInspector);
                ComHelper.SafeRelease((object)copy);
                ComHelper.SafeRelease((object)session);
                try { if (File.Exists(snapshotPath)) File.Delete(snapshotPath); } catch { }
                try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
            }
        }

        internal static void SweepStaleTempDirectories()
        {
            try
            {
                string tempRoot = Path.Combine(SettingsStore.GetDefaultDataDirectory(), "Temp");
                if (!Directory.Exists(tempRoot)) return;
                DateTime cutoffUtc = DateTime.UtcNow.AddHours(-24);
                foreach (string dir in Directory.GetDirectories(tempRoot))
                {
                    string name = Path.GetFileName(dir) ?? string.Empty;
                    if (!name.StartsWith("Approval_", StringComparison.OrdinalIgnoreCase) &&
                        !name.StartsWith("Prompt_", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }
                    try
                    {
                        if (Directory.GetLastWriteTimeUtc(dir) < cutoffUtc)
                        {
                            Directory.Delete(dir, true);
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        internal string LoadExternalOrDefaultPrompt(PromptExportKind kind)
        {
            string loc = typeof(OutlookExportAndApprovalCommands).Assembly.Location;
            string dllDir = string.IsNullOrEmpty(loc) ? string.Empty : (Path.GetDirectoryName(loc) ?? string.Empty);
            string promptsSubDir = string.IsNullOrEmpty(dllDir) ? string.Empty : Path.Combine(dllDir, "Prompts");
            string userPromptsDir = _ctrl.GetUserPromptsDirectory();
            return PromptTemplates.LoadPromptText(kind, userPromptsDir, dllDir, promptsSubDir);
        }

        private string BuildPromptMetadata(dynamic mail, DateTimeOffset timestamp, bool isUnsent)
        {
            string timeLabel = isUnsent
                ? "Draft export time: "
                : OutlookCopyDetailsCommands.IsSentCopyForTiming((object)mail)
                    ? "Sent event time: "
                    : "Received event time: ";
            string stampText = TimeService.FormatClockTimestamp(timestamp, _ctrl.ZuluUtc, _ctrl.ActiveTimeZone);
            return
                "Status: " + (isUnsent ? "Unsent draft" : "Sent/Received email") + "\r\n" +
                "From: " + SafeGetString(() => Convert.ToString(mail.SenderName)) + "\r\n" +
                timeLabel + stampText + "\r\n" +
                "To: " + SafeGetString(() => Convert.ToString(mail.To)) + "\r\n" +
                "Cc: " + SafeGetString(() => Convert.ToString(mail.CC)) + "\r\n" +
                "Subject: " + SafeGetString(() => Convert.ToString(mail.Subject));
        }

        // ---- Save Email & Save Email (Subject) ----

        private void RunSaveEmail(object context, bool promptSubject)
        {
            dynamic singleLiveItem = null;
            bool useExplorerSelection = false;
            string err = null;

            if (OutlookController.IsInspector(context))
            {
                dynamic insp = context;
                try
                {
                    dynamic item = insp.CurrentItem;
                    if (OutlookController.IsMailItem((object)item)) singleLiveItem = item;
                    else err = "Active window does not contain an email.";
                }
                catch { err = "Unable to read active item."; }
            }
            else if (OutlookController.IsExplorer(context))
            {
                if (!OutlookController.TryValidateExplorerFolderBeforeItemAccess(
                    context,
                    allowArchiveReadOnlyFallback: true,
                    allowNonMailFolderFallback: false,
                    out FolderOutboxStatus folderStatus,
                    out string folderErr))
                {
                    err = folderStatus == FolderOutboxStatus.Outbox
                        ? "Save Email is blocked for submitted or Outbox messages."
                        : folderErr;
                }
                else
                {
                    dynamic exp = context;
                    try
                    {
                        dynamic inline = exp.ActiveInlineResponse;
                        if (inline != null && OutlookController.IsMailItem((object)inline))
                        {
                            singleLiveItem = inline;
                        }
                    }
                    catch { }

                    if (singleLiveItem == null)
                    {
                        dynamic probeSel = null;
                        try
                        {
                            probeSel = exp.Selection;
                            int probeCount = Convert.ToInt32(probeSel.Count);
                            bool hasMail = false;
                            for (int i = 1; i <= probeCount; i++)
                            {
                                dynamic candidate = null;
                                try
                                {
                                    candidate = probeSel[i];
                                    if (OutlookController.IsMailItem((object)candidate))
                                    {
                                        hasMail = true;
                                        break;
                                    }
                                }
                                finally
                                {
                                    ComHelper.SafeRelease((object)candidate);
                                }
                            }
                            if (hasMail) useExplorerSelection = true;
                            else err = "No email items are selected.";
                        }
                        catch { err = "Could not read selected items."; }
                        finally { ComHelper.SafeRelease((object)probeSel); }
                    }
                }
            }
            else
            {
                err = "No valid Outlook window context.";
            }

            if (singleLiveItem == null && !useExplorerSelection)
            {
                UiPrompts.ShowWarning("OKO - Save Email", err ?? "Select one or more emails to save.");
                return;
            }

            string folder = EnsureExportFolder();
            if (folder == null) return;

            var completed = new List<string>();
            var skipped = new List<string>();

            if (singleLiveItem != null)
            {
                ProcessSingleMailSave(singleLiveItem, context, promptSubject, folder, completed, skipped);
            }
            else
            {
                // Stream Explorer.Selection one item at a time so large batch exports never exhaust MAPI's ~250 open-item RPC limit.
                dynamic sel = null;
                try
                {
                    dynamic exp = context;
                    sel = exp.Selection;
                    int count = Convert.ToInt32(sel.Count);
                    for (int i = 1; i <= count; i++)
                    {
                        dynamic mail = null;
                        try
                        {
                            mail = sel[i];
                            if (!OutlookController.IsMailItem((object)mail)) continue;
                            ProcessSingleMailSave(mail, context, promptSubject, folder, completed, skipped);
                        }
                        finally
                        {
                            ComHelper.SafeRelease((object)mail);
                        }
                    }
                }
                catch (Exception ex)
                {
                    skipped.Add("Selection: " + ex.Message);
                }
                finally
                {
                    ComHelper.SafeRelease((object)sel);
                }
            }

            var sb = new StringBuilder();
            if (completed.Count > 0)
            {
                sb.AppendLine($"Saved {completed.Count} email(s):");
                foreach (string p in completed) sb.AppendLine("  " + p);
            }
            if (skipped.Count > 0)
            {
                sb.AppendLine($"Skipped {skipped.Count} item(s):");
                foreach (string s in skipped) sb.AppendLine("  " + s);
            }
            if (sb.Length > 0)
            {
                if (completed.Count > 0)
                    UiPrompts.ShowExportResult("OKO - Save Email", sb.ToString().TrimEnd(), folder, completed.Count == 1 ? completed[0] : null);
                else UiPrompts.ShowInfo("OKO - Save Email", sb.ToString().TrimEnd());
            }
        }

        private void ProcessSingleMailSave(
            dynamic mail,
            object context,
            bool promptSubject,
            string folder,
            List<string> completed,
            List<string> skipped)
        {
            string origSubject = SafeGetString(() => Convert.ToString(mail.Subject));
            string exportSubject = origSubject;

            MailGuardResult initialGuard = OutlookController.EvaluateMailGuard((object)mail, context);
            if (!initialGuard.IsAllowed)
            {
                skipped.Add($"{origSubject}: {OutlookController.FormatGuardBlockReason("Save Email", initialGuard)}");
                return;
            }

            if (promptSubject)
            {
                string custom = UiPrompts.PromptTextInput(
                    "OKO - Export Filename Subject",
                    "Enter a readable subject for the exported filename (original email subject will NOT be changed):",
                    origSubject);
                if (custom == null)
                {
                    skipped.Add($"{origSubject}: Cancelled by user.");
                    return;
                }
                exportSubject = custom;
            }

            dynamic ownedInspector = null;
            try
            {
                MailGuardResult postPromptGuard = OutlookController.EvaluateMailGuard((object)mail, context);
                if (!postPromptGuard.IsAllowed)
                {
                    skipped.Add($"{origSubject}: {OutlookController.FormatGuardBlockReason("Save Email", postPromptGuard)}");
                    return;
                }

                if (!OutlookController.TryReadItemSent((object)mail, out bool isSent))
                {
                    skipped.Add($"{origSubject}: Blocked because message sent state could not be verified.");
                    return;
                }

                object effectiveContext = context;
                dynamic exportItem = mail;
                string expectedDraftText = null;
                int expectedDraftAttachments = -1;
                if (!isSent)
                {
                    dynamic editor = null;
                    if (OutlookController.IsExplorer(context))
                    {
                        if (!OutlookController.TryValidateExplorerFolderBeforeItemAccess(
                            context,
                            allowArchiveReadOnlyFallback: false,
                            allowNonMailFolderFallback: false,
                            out _,
                            out string folderErr))
                        {
                            throw new InvalidOperationException(folderErr);
                        }

                        dynamic inline = ((dynamic)context).ActiveInlineResponse;
                        if (inline != null && OutlookController.SameComIdentity((object)inline, (object)mail))
                        {
                            editor = ((dynamic)context).ActiveInlineResponseWordEditor;
                            if (editor == null) throw new InvalidOperationException("The inline editor is unavailable. Pop out the draft and retry.");
                            expectedDraftText = Convert.ToString(editor.Content.Text);
                            mail.Display(false);
                            ownedInspector = mail.GetInspector;
                            if (ownedInspector == null || !OutlookController.SameComIdentity((object)ownedInspector.CurrentItem, (object)mail))
                                throw new InvalidOperationException("The popped-out draft identity could not be verified.");
                            editor = ownedInspector.WordEditor;
                            if (editor == null || NormaliseLineEndings(Convert.ToString(editor.Content.Text)) != NormaliseLineEndings(expectedDraftText))
                                throw new InvalidOperationException("The popped-out draft does not match the latest inline text. No MSG was exported.");
                            effectiveContext = (object)ownedInspector;
                        }
                    }
                    if (editor == null)
                    {
                        dynamic inspector;
                        if (OutlookController.IsInspector(effectiveContext))
                        {
                            inspector = (dynamic)effectiveContext;
                        }
                        else
                        {
                            try { ownedInspector = mail.GetInspector; } catch { }
                            inspector = ownedInspector;
                        }
                        if (inspector != null)
                        {
                            if (!OutlookController.SameComIdentity((object)inspector.CurrentItem, (object)mail))
                                throw new InvalidOperationException("The draft Inspector identity could not be verified.");
                            try { editor = inspector.WordEditor; } catch { }
                        }
                    }

                    expectedDraftAttachments = GetAttachmentCountReleased(mail);
                    if (editor != null)
                    {
                        string editorText = Convert.ToString(editor.Content.Text) ?? string.Empty;
                        MailGuardResult preSaveGuard = OutlookController.EvaluateMailGuard((object)mail, effectiveContext);
                        if (!preSaveGuard.IsAllowed)
                            throw new InvalidOperationException(OutlookController.FormatGuardBlockReason("Save Email", preSaveGuard));
                        exportItem.Save();
                        string savedBody = Convert.ToString(exportItem.Body) ?? string.Empty;
                        // Word.Content.Text emits \a cell markers and \u0001 object placeholders whereas MailItem.Body emits \t and <url> expansions;
                        // verify normalized text parity without falsely rejecting drafts containing tables, hyperlinks, lists, or signature logos.
                        if (!DraftTextMatchesSavedBody(editorText, savedBody))
                            throw new InvalidOperationException("Saved draft text does not match the editor. No MSG was exported.");
                        expectedDraftText = savedBody;
                    }
                    else
                    {
                        // Closed saved draft selected in Drafts folder (no active WordEditor): export directly and verify against its MAPI Body.
                        string entryId = SafeGetString(() => Convert.ToString(mail.EntryID));
                        if (string.IsNullOrWhiteSpace(entryId))
                            throw new InvalidOperationException("The draft editor is unavailable. Open the draft and retry.");
                        expectedDraftText = Convert.ToString(exportItem.Body) ?? string.Empty;
                    }
                }

                DateTimeOffset stamp = ResolveMailExportTimestamp(exportItem, out bool isUnsentExport);
                string fileName = ExportNamingService.BuildEmailExportFileName(
                    stamp,
                    exportSubject,
                    _ctrl.ZuluUtc,
                    isUnsentDraftExport: isUnsentExport,
                    timeZone: _ctrl.ActiveTimeZone);
                string destPath = ExportNamingService.ResolveUniquePath(folder, fileName);
                if (!LocalPathGuard.TryValidateLocalPath(destPath, out destPath, out string pathErr))
                {
                    throw new InvalidOperationException(pathErr);
                }

                MailGuardResult preSaveAsGuard = OutlookController.EvaluateMailGuard((object)exportItem, effectiveContext);
                if (!preSaveAsGuard.IsAllowed)
                {
                    throw new InvalidOperationException(OutlookController.FormatGuardBlockReason("Save Email", preSaveAsGuard));
                }

                exportItem.SaveAs(destPath, OlMsgUnicode);
                if (!File.Exists(destPath) || new FileInfo(destPath).Length == 0)
                {
                    throw new IOException("Exported MSG file is empty.");
                }
                if (expectedDraftText != null)
                {
                    try { VerifySavedDraftExport(destPath, expectedDraftText, expectedDraftAttachments); }
                    catch { try { File.Delete(destPath); } catch { } throw; }
                }
                completed.Add(destPath);
            }
            catch (Exception ex)
            {
                skipped.Add($"{origSubject}: {ex.Message}");
            }
            finally
            {
                ComHelper.SafeRelease((object)ownedInspector);
            }
        }

        // ---- Helpers ----

        private static int GetAttachmentCountReleased(dynamic mail)
        {
            if (mail == null) return 0;
            dynamic attachments = null;
            try
            {
                attachments = mail.Attachments;
                return attachments != null ? Convert.ToInt32(attachments.Count) : 0;
            }
            catch
            {
                return 0;
            }
            finally
            {
                ComHelper.SafeRelease((object)attachments);
            }
        }

        private void VerifyExportedPromptMsg(
            dynamic session,
            string file,
            string promptText,
            string boundaryId,
            int expectedAttachments,
            string detachedSaveError = null)
        {
            dynamic detached = null;
            try
            {
                detached = session.OpenSharedItem(file);
                if (detached == null || !OutlookController.IsMailItem((object)detached))
                {
                    throw new InvalidOperationException("The exported prompt MSG could not be reopened for verification.");
                }
                string body = SafeGetString(() => Convert.ToString(detached.Body));
                bool bodyOk = PromptTemplates.VerifyPromptExportBody(body, promptText, boundaryId);
                bool htmlOk = true;
                if (OutlookController.GetMailBodyFormat((object)detached) == OlFormatHtml)
                {
                    string html = SafeGetString(() => Convert.ToString(detached.HTMLBody));
                    if (!string.IsNullOrWhiteSpace(html))
                    {
                        htmlOk = PromptTemplates.VerifyPromptExportHtml(html, promptText, boundaryId);
                    }
                }
                int actualAttachments = GetAttachmentCountReleased(detached);
                if (!bodyOk || !htmlOk || actualAttachments != expectedAttachments)
                {
                    string detail = string.IsNullOrWhiteSpace(detachedSaveError)
                        ? string.Empty
                        : " (Detached save warning: " + detachedSaveError + ")";
                    throw new InvalidOperationException(
                        "The exported prompt MSG did not preserve a readable prompt, HTML/text security boundary, and attachment count." + detail);
                }
            }
            finally
            {
                if (detached != null)
                {
                    try { detached.Close(1); } catch { }
                    ComHelper.SafeRelease((object)detached);
                }
            }
        }

        private void VerifySavedDraftExport(string file, string expectedText, int expectedAttachments)
        {
            dynamic session = null;
            dynamic detached = null;
            try
            {
                session = _ctrl.App.Session;
                detached = session.OpenSharedItem(file);
                if (detached == null || !OutlookController.IsMailItem((object)detached) ||
                    NormaliseLineEndings(Convert.ToString(detached.Body)) != NormaliseLineEndings(expectedText) ||
                    GetAttachmentCountReleased(detached) != expectedAttachments)
                    throw new InvalidOperationException("The exported MSG did not preserve the latest draft text and attachment count.");
            }
            finally
            {
                if (detached != null) { try { detached.Close(1); } catch { } ComHelper.SafeRelease((object)detached); }
                ComHelper.SafeRelease((object)session);
            }
        }

        private string EnsureExportFolder()
        {
            string folder = _ctrl.SessionExportFolder;
            try
            {
                if (string.IsNullOrWhiteSpace(folder) || !Path.IsPathRooted(folder) || !Directory.Exists(folder))
                {
                    UiPrompts.ShowError("OKO - Export Folder",
                        $"The selected export folder '{folder ?? "(empty)"}' is unavailable. Choose an existing folder via Save Folder before exporting.");
                    return null;
                }
                return folder;
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Export Folder", $"Cannot access export folder '{folder}': {ex.Message}");
                return null;
            }
        }

        private DateTimeOffset ResolveMailExportTimestamp(dynamic mail, out bool isUnsentDraftExport)
        {
            bool isSent = OutlookController.IsItemSent((object)mail);
            if (!isSent)
            {
                isUnsentDraftExport = true;
                return TimeService.NowUtc;
            }

            isUnsentDraftExport = false;
            bool sentCopy = OutlookCopyDetailsCommands.IsSentCopyForTiming((object)mail);
            DateTimeOffset? mapiUtc = OutlookCopyDetailsCommands.TryReadMailEventUtc((object)mail, sentCopy);
            if (mapiUtc.HasValue)
            {
                return mapiUtc.Value;
            }
            isUnsentDraftExport = true;
            return TimeService.NowUtc;
        }

        private static bool TryResolveSingleMail(object context, bool preferInlineDraft, out dynamic mail, out dynamic wordEditor, out bool fromSelection, out string err)
        {
            mail = null;
            wordEditor = null;
            fromSelection = false;
            err = null;

            if (OutlookController.IsInspector(context))
            {
                dynamic insp = context;
                try
                {
                    dynamic item = insp.CurrentItem;
                    if (OutlookController.IsMailItem((object)item))
                    {
                        mail = item;
                        if (OutlookController.TryReadItemSent((object)item, out bool isSent) && !isSent)
                        {
                            try { wordEditor = insp.WordEditor; } catch { }
                        }
                        return true;
                    }
                }
                catch { }
                err = "Active window does not contain an email item.";
                return false;
            }

            if (OutlookController.IsExplorer(context))
            {
                // Inspect Explorer folder identity BEFORE touching ActiveInlineResponse or Selection.
                if (!OutlookController.TryValidateExplorerFolderBeforeItemAccess(
                    context,
                    allowArchiveReadOnlyFallback: true,
                    allowNonMailFolderFallback: false,
                    out FolderOutboxStatus folderStatus,
                    out string folderErr))
                {
                    err = folderStatus == FolderOutboxStatus.Outbox
                        ? "This operation is blocked for submitted or Outbox messages."
                        : folderErr;
                    return false;
                }

                dynamic exp = context;
                if (preferInlineDraft)
                {
                    try
                    {
                        dynamic inline = exp.ActiveInlineResponse;
                        if (inline != null && OutlookController.IsMailItem((object)inline))
                        {
                            mail = inline;
                            try { wordEditor = exp.ActiveInlineResponseWordEditor; } catch { }
                            return true;
                        }
                    }
                    catch { }
                }

                dynamic sel = null;
                try
                {
                    sel = exp.Selection;
                    int count = Convert.ToInt32(sel.Count);
                    if (count != 1)
                    {
                        err = $"Select exactly one email item ({count} selected).";
                        return false;
                    }
                    dynamic single = sel[1];
                    if (OutlookController.IsMailItem((object)single))
                    {
                        mail = single;
                        fromSelection = true;
                        return true;
                    }
                    ComHelper.SafeRelease((object)single);
                    err = "The selected item is not an email.";
                    return false;
                }
                catch
                {
                    err = "Could not inspect selection in the active Outlook window.";
                    return false;
                }
                finally
                {
                    ComHelper.SafeRelease((object)sel);
                }
            }

            err = "No valid Outlook window context.";
            return false;
        }

        private static bool DraftTextMatchesSavedBody(string editorContentText, string savedMailBody)
        {
            string normEditor = NormaliseLineEndings(editorContentText);
            string normBody = NormaliseLineEndings(savedMailBody);
            if (string.Equals(normEditor, normBody, StringComparison.Ordinal)) return true;

            // Strip Word table cell/end-of-row markers (\a), inline-shape placeholders (\u0001), and collapse whitespace
            string strippedEditor = CollapseComparableDraftText(normEditor);
            string strippedBody = CollapseComparableDraftText(normBody);
            if (string.Equals(strippedEditor, strippedBody, StringComparison.Ordinal)) return true;

            // When tables/hyperlinks/bullets differ only in expansion tokens (<https://...>, bullet glyphs),
            // verify every non-empty alphanumeric word fragment from the live editor exists in the saved body.
            if (strippedEditor.Length == 0) return strippedBody.Length == 0;
            if (strippedBody.Length == 0) return false;
            int searchPos = 0;
            foreach (string token in strippedEditor.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
            {
                if (token.Length == 0) continue;
                int found = strippedBody.IndexOf(token, searchPos, StringComparison.Ordinal);
                if (found < 0) return false;
                searchPos = found + token.Length;
            }
            return true;
        }

        private static string CollapseComparableDraftText(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            var sb = new StringBuilder(text.Length);
            bool lastSpace = true;
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch == '\a' || ch == '\u0001' || ch == '\u000B' || ch == '\f' || ch == '\t' || ch == '\r' || ch == '\n' || char.IsWhiteSpace(ch))
                {
                    if (!lastSpace) { sb.Append(' '); lastSpace = true; }
                }
                else
                {
                    sb.Append(ch);
                    lastSpace = false;
                }
            }
            return sb.ToString().Trim();
        }

        private static void ClearAllRecipients(dynamic mail)
        {
            dynamic recips = null;
            try
            {
                recips = mail.Recipients;
                if (recips == null)
                {
                    throw new InvalidOperationException("Recipient collection is unavailable; could not clear original recipients.");
                }
                int initialCount = Convert.ToInt32(recips.Count);
                for (int i = initialCount; i >= 1; i--)
                {
                    recips.Remove(i);
                }
                if (Convert.ToInt32(recips.Count) > 0)
                {
                    try { mail.To = string.Empty; mail.CC = string.Empty; mail.BCC = string.Empty; } catch { }
                }
                if (Convert.ToInt32(recips.Count) != 0)
                {
                    throw new InvalidOperationException("Could not clear all original recipients before creating the approval draft.");
                }
            }
            catch (InvalidOperationException)
            {
                throw;
            }
            catch (Exception ex)
            {
                try { mail.To = string.Empty; mail.CC = string.Empty; mail.BCC = string.Empty; } catch { }
                int remaining = -1;
                try { remaining = recips != null ? Convert.ToInt32(recips.Count) : -1; } catch { }
                if (remaining != 0)
                {
                    throw new InvalidOperationException("Could not verify that all original recipients were cleared.", ex);
                }
            }
            finally
            {
                ComHelper.SafeRelease((object)recips);
            }
        }

        private const string PrSmtpAddress = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E";

        private List<ApprovalRecipient> CollectCurrentUserIdentities(dynamic source)
        {
            var identities = new List<ApprovalRecipient>();

            // 1. Primary MAPI Session.CurrentUser (Exchange GAL display name + PrimarySmtpAddress)
            dynamic session = null;
            dynamic currentUser = null;
            try
            {
                session = _ctrl.App?.Session;
                if (session != null)
                {
                    currentUser = session.CurrentUser;
                    if (currentUser != null)
                    {
                        string cuName = SafeGetString(() => Convert.ToString(currentUser.Name));
                        string cuSmtp = ResolveAddressEntryIdentity(currentUser, out string exName);
                        if (string.IsNullOrWhiteSpace(cuSmtp))
                        {
                            string rawAddr = SafeGetString(() => Convert.ToString(currentUser.Address));
                            if (rawAddr.IndexOf('@') > 0) cuSmtp = rawAddr;
                        }
                        if (!string.IsNullOrWhiteSpace(cuName) || !string.IsNullOrWhiteSpace(cuSmtp))
                        {
                            identities.Add(new ApprovalRecipient { DisplayName = cuName, SmtpAddress = cuSmtp });
                        }
                        if (!string.IsNullOrWhiteSpace(exName) && !string.Equals(exName, cuName, StringComparison.OrdinalIgnoreCase))
                        {
                            identities.Add(new ApprovalRecipient { DisplayName = exName, SmtpAddress = cuSmtp });
                        }
                    }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)currentUser);
                ComHelper.SafeRelease((object)session);
            }

            // 2. Active SendUsingAccount on the item (handles multi-account or non-Exchange profiles)
            dynamic sendAccount = null;
            try
            {
                sendAccount = source.SendUsingAccount;
                if (sendAccount != null)
                {
                    string accSmtp = SafeGetString(() => Convert.ToString(sendAccount.SmtpAddress));
                    string accUserName = SafeGetString(() => Convert.ToString(sendAccount.UserName));
                    string accDisplay = SafeGetString(() => Convert.ToString(sendAccount.DisplayName));
                    if (!string.IsNullOrWhiteSpace(accSmtp) || !string.IsNullOrWhiteSpace(accUserName))
                    {
                        identities.Add(new ApprovalRecipient
                        {
                            DisplayName = !string.IsNullOrWhiteSpace(accUserName) ? accUserName : accDisplay,
                            SmtpAddress = accSmtp
                        });
                    }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)sendAccount);
            }

            // 3. Also inspect Session.Accounts so secondary accounts / shared mailboxes are always filtered from Proposed Cc
            {
                dynamic accSession = null;
                dynamic accounts = null;
                try
                {
                    accSession = _ctrl.App?.Session;
                    accounts = accSession?.Accounts;
                    if (accounts != null)
                    {
                        int count = Convert.ToInt32(accounts.Count);
                        for (int i = 1; i <= count; i++)
                        {
                            dynamic acc = null;
                            try
                            {
                                acc = accounts[i];
                                string accSmtp = SafeGetString(() => Convert.ToString(acc.SmtpAddress));
                                string accUserName = SafeGetString(() => Convert.ToString(acc.UserName));
                                if (!string.IsNullOrWhiteSpace(accSmtp) || !string.IsNullOrWhiteSpace(accUserName))
                                {
                                    identities.Add(new ApprovalRecipient { DisplayName = accUserName, SmtpAddress = accSmtp });
                                }
                            }
                            finally
                            {
                                ComHelper.SafeRelease((object)acc);
                            }
                        }
                    }
                }
                catch { }
                finally
                {
                    ComHelper.SafeRelease((object)accounts);
                    ComHelper.SafeRelease((object)accSession);
                }
            }

            return identities;
        }

        private static string ResolveAddressEntryIdentity(dynamic recipientOrUser, out string exchangeName)
        {
            exchangeName = string.Empty;
            dynamic entry = null;
            dynamic exUser = null;
            try
            {
                entry = recipientOrUser.AddressEntry;
                if (entry == null) return string.Empty;

                // 1. Direct SMTP or local MAPI PR_SMTP_ADDRESS first (zero Exchange GAL RPC!)
                string raw = SafeGetString(() => Convert.ToString(entry.Address));
                if (raw.IndexOf('@') > 0) return raw;

                dynamic pa = null;
                try
                {
                    pa = entry.PropertyAccessor;
                    if (pa != null)
                    {
                        string smtp = SafeGetString(() => Convert.ToString(pa.GetProperty(PrSmtpAddress)));
                        if (smtp.IndexOf('@') > 0) return smtp;
                    }
                }
                catch { }
                finally
                {
                    ComHelper.SafeRelease((object)pa);
                }

                // 2. Last resort: Exchange GAL lookup
                if (string.Equals(SafeGetString(() => Convert.ToString(entry.Type)), "EX", StringComparison.OrdinalIgnoreCase))
                {
                    try
                    {
                        exUser = entry.GetExchangeUser();
                        if (exUser != null)
                        {
                            exchangeName = SafeGetString(() => Convert.ToString(exUser.Name));
                            string smtp = SafeGetString(() => Convert.ToString(exUser.PrimarySmtpAddress));
                            if (!string.IsNullOrWhiteSpace(smtp)) return smtp;
                        }
                    }
                    catch { }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)exUser);
                ComHelper.SafeRelease((object)entry);
            }
            return string.Empty;
        }

        private static void GetToAndCcRecipientEntries(
            dynamic mail,
            out List<ApprovalRecipient> toEntries,
            out List<ApprovalRecipient> ccEntries)
        {
            toEntries = new List<ApprovalRecipient>();
            ccEntries = new List<ApprovalRecipient>();
            dynamic recips = null;
            try
            {
                recips = mail.Recipients;
                int count = Convert.ToInt32(recips.Count);
                for (int i = 1; i <= count; i++)
                {
                    dynamic r = null;
                    try
                    {
                        r = recips[i];
                        int rType = Convert.ToInt32(r.Type);
                        if (rType != OlTo && rType != OlCC) continue;
                        string name = SafeGetString(() => Convert.ToString(r.Name));
                        string addr = ResolveRecipientSmtp(r);
                        if (!string.IsNullOrWhiteSpace(name) || !string.IsNullOrWhiteSpace(addr))
                        {
                            var item = new ApprovalRecipient { DisplayName = name, SmtpAddress = addr };
                            if (rType == OlTo) toEntries.Add(item);
                            else ccEntries.Add(item);
                        }
                    }
                    finally
                    {
                        ComHelper.SafeRelease((object)r);
                    }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)recips);
            }

            if (toEntries.Count == 0)
            {
                toEntries = PromptTemplates.ParseRecipientString(SafeGetString(() => Convert.ToString(mail.To)));
            }
            if (ccEntries.Count == 0)
            {
                ccEntries = PromptTemplates.ParseRecipientString(SafeGetString(() => Convert.ToString(mail.CC)));
            }
        }

        private static string ResolveRecipientSmtp(dynamic recipient)
        {
            // 1. Direct recipient SMTP address first (zero GAL RPC)
            string direct = SafeGetString(() => Convert.ToString(recipient.Address));
            if (direct.IndexOf('@') > 0) return direct;

            // 2. Local MAPI PR_SMTP_ADDRESS on recipient PropertyAccessor (zero GAL RPC!)
            dynamic recPa = null;
            try
            {
                recPa = recipient.PropertyAccessor;
                if (recPa != null)
                {
                    string smtp = SafeGetString(() => Convert.ToString(recPa.GetProperty(PrSmtpAddress)));
                    if (smtp.IndexOf('@') > 0) return smtp;
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)recPa);
            }

            dynamic entry = null;
            try
            {
                entry = recipient.AddressEntry;
                if (entry != null)
                {
                    string raw = SafeGetString(() => Convert.ToString(entry.Address));
                    if (raw.IndexOf('@') > 0) return raw;

                    dynamic entryPa = null;
                    try
                    {
                        entryPa = entry.PropertyAccessor;
                        if (entryPa != null)
                        {
                            string smtp = SafeGetString(() => Convert.ToString(entryPa.GetProperty(PrSmtpAddress)));
                            if (smtp.IndexOf('@') > 0) return smtp;
                        }
                    }
                    catch { }
                    finally
                    {
                        ComHelper.SafeRelease((object)entryPa);
                    }

                    // 3. Last resort: Exchange GAL RPC
                    if (string.Equals(SafeGetString(() => Convert.ToString(entry.Type)), "EX", StringComparison.OrdinalIgnoreCase))
                    {
                        dynamic exUser = null;
                        try
                        {
                            exUser = entry.GetExchangeUser();
                            if (exUser != null)
                            {
                                string smtp = SafeGetString(() => Convert.ToString(exUser.PrimarySmtpAddress));
                                if (!string.IsNullOrWhiteSpace(smtp)) return smtp;
                            }
                        }
                        catch { }
                        finally
                        {
                            ComHelper.SafeRelease((object)exUser);
                        }

                        dynamic exDl = null;
                        try
                        {
                            exDl = entry.GetExchangeDistributionList();
                            if (exDl != null)
                            {
                                string smtp = SafeGetString(() => Convert.ToString(exDl.PrimarySmtpAddress));
                                if (!string.IsNullOrWhiteSpace(smtp)) return smtp;
                            }
                        }
                        catch { }
                        finally
                        {
                            ComHelper.SafeRelease((object)exDl);
                        }
                    }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)entry);
            }
            return string.Empty;
        }

        private static string ReadLiveText(dynamic mail, dynamic wordEditor)
        {
            if (wordEditor != null)
            {
                try { return Convert.ToString(wordEditor.Content.Text) ?? string.Empty; } catch { }
            }
            return SafeGetString(() => Convert.ToString(mail.Body));
        }

        private static string NormaliseLineEndings(string text)
        {
            return (text ?? string.Empty).Replace("\r\n", "\n").Replace("\r", "\n").TrimEnd('\n');
        }

        private static string SafeGetString(Func<string> getter)
        {
            try { return getter() ?? string.Empty; } catch { return string.Empty; }
        }

        private static int SafeGetInt(Func<int> getter)
        {
            try { return getter(); } catch { return 0; }
        }
    }
}
