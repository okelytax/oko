using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Outlook;

namespace OKO.Outlook
{
    internal sealed class EditableDraftContext
    {
        public dynamic MailItem { get; set; }
        public dynamic WordDocument { get; set; }
        public object InvokingContext { get; set; }
        public bool IsInlineResponse { get; set; }
    }

    /// <summary>
    /// Coordinates all Classic Outlook Ribbon actions with strict per-window context isolation
    /// (Inspector vs Explorer vs Inline Reply vs Reading Window vs Calendar).
    /// </summary>
    internal sealed class OutlookController
    {
        private readonly dynamic _app;
        private readonly SettingsStore _settingsStore;
        private OkoSettings _settings;
        private ProfileConfig _profile;
        private readonly TablePresetStore _tablePresets;
        private readonly List<IRibbonUI> _ribbons = new List<IRibbonUI>();
        private readonly OutlookDraftFormatter _draftFormatter;
        private readonly OutlookWordEditorCommands _editorCommands;
        private readonly OutlookExportAndApprovalCommands _exportCommands;
        private readonly OutlookCopyDetailsCommands _copyDetails;
        private readonly OutlookExplorerEventManager _explorerEvents;

        private bool _colorText = true;
        private bool _colorFill = false;

        // Session-only export folder: defaults to OS Downloads (including redirected) and resets on next Outlook session!
        private string _sessionExportFolder;
        private string _cachedManagePromptsSupertip;
        private string _cachedTimeZoneId;
        private TimeZoneInfo _cachedTimeZone;
        private string _cachedTimeZoneLabelKey;
        private string _cachedTimeZoneLabel;

        // Session cache for real COM store Outbox EntryIDs (eliminates repeated store.GetDefaultFolder(4) MAPI calls)
        private static readonly object OutboxCacheLock = new object();
        private static readonly Dictionary<string, Tuple<string, bool>> StoreOutboxCache =
            new Dictionary<string, Tuple<string, bool>>(StringComparer.OrdinalIgnoreCase);

        public OutlookController(object application)
        {
            _app = application;
            _settingsStore = new SettingsStore();
            _settings = _settingsStore.Load();
            _profile = _settingsStore.LoadActiveProfile(_settings);
            _tablePresets = new TablePresetStore(Path.GetDirectoryName(_settingsStore.SettingsFilePath));
            _sessionExportFolder = KnownFolderHelper.GetDownloadsFolder();

            _draftFormatter = new OutlookDraftFormatter(this);
            _editorCommands = new OutlookWordEditorCommands(this);
            _exportCommands = new OutlookExportAndApprovalCommands(this);
            _copyDetails = new OutlookCopyDetailsCommands(this);
            _explorerEvents = new OutlookExplorerEventManager(this);
        }

        public dynamic App => _app;
        public ProfileConfig Profile => _profile;
        public TablePresetStore TablePresets => _tablePresets;
        public bool ZuluUtc => _settings.OutlookZuluUtc;
        public TimeZoneInfo ActiveTimeZone
        {
            get
            {
                string id = _settings.TimeZoneId ?? string.Empty;
                if (_cachedTimeZone == null || !string.Equals(id, _cachedTimeZoneId, StringComparison.Ordinal))
                {
                    _cachedTimeZone = TimeService.ResolveTimeZone(id);
                    _cachedTimeZoneId = id;
                    _cachedTimeZoneLabel = null;
                }
                return _cachedTimeZone;
            }
        }
        public string ActiveTimeZoneLabel
        {
            get
            {
                TimeZoneInfo tz = ActiveTimeZone;
                string key = (tz?.Id ?? string.Empty) + "|" + (_settings.TimeZoneLabel ?? string.Empty);
                if (_cachedTimeZoneLabel == null || !string.Equals(key, _cachedTimeZoneLabelKey, StringComparison.Ordinal))
                {
                    _cachedTimeZoneLabel = TimeService.ResolveDisplayLabel(tz, _settings.TimeZoneLabel);
                    _cachedTimeZoneLabelKey = key;
                }
                return _cachedTimeZoneLabel;
            }
        }
        public string GetTimeButtonLabel() => ZuluUtc ? "Time (UTC)" : $"Time ({ActiveTimeZoneLabel})";
        public bool ColorTextMode => _colorText;
        public bool ColorFillMode => _colorFill;
        public bool HasValidBulletPreset => _profile.HasValidBulletPreset;
        public bool HasBrandProfile => _profile.HasBrandProfile;

        public string GetProfileGroupLabel()
        {
            string raw = string.IsNullOrWhiteSpace(_profile.Label) ? "Profile Colours" : _profile.Label;
            return raw.Replace("&", "&&");
        }

        public string GetSwatchLabel(string tag)
        {
            string raw = Enum.TryParse(tag, true, out SwatchKind kind) ? _profile.GetSwatchLabel(kind) : tag;
            return (raw ?? string.Empty).Replace("&", "&&");
        }

        public string GetSaveFolderSupertip()
        {
            return $"Current folder: {SessionExportFolder}. Applies to MSG and prompt exports for this session only; resets to Downloads when Outlook restarts.";
        }

        public string GetUserPromptsDirectory()
        {
            string dataDir = Path.GetDirectoryName(_settingsStore.SettingsFilePath);
            if (string.IsNullOrWhiteSpace(dataDir))
            {
                dataDir = SettingsStore.GetDefaultDataDirectory();
            }
            return Path.Combine(dataDir, "Prompts");
        }

        private string GetStoredPromptLabel(PromptExportKind kind)
        {
            switch (kind)
            {
                case PromptExportKind.Respond: return _settings.OutlookRespondPromptLabel;
                case PromptExportKind.ReviewDraft: return _settings.OutlookReviewDraftPromptLabel;
                case PromptExportKind.ChangeDraft: return _settings.OutlookChangeDraftPromptLabel;
                default: return string.Empty;
            }
        }

        private void SetStoredPromptLabel(PromptExportKind kind, string label)
        {
            string clean = label ?? string.Empty;
            switch (kind)
            {
                case PromptExportKind.Respond: _settings.OutlookRespondPromptLabel = clean; break;
                case PromptExportKind.ReviewDraft: _settings.OutlookReviewDraftPromptLabel = clean; break;
                case PromptExportKind.ChangeDraft: _settings.OutlookChangeDraftPromptLabel = clean; break;
            }
            _settingsStore.Save(_settings);
        }

        public PromptSlotStatus GetPromptSlotStatus(PromptExportKind kind)
        {
            return PromptTemplates.GetPromptSlotStatus(kind, GetUserPromptsDirectory(), GetStoredPromptLabel(kind));
        }

        public bool ImportCustomPrompt(PromptExportKind kind, string sourceFilePath, out string error)
        {
            if (!PromptTemplates.ImportPromptFile(kind, sourceFilePath, GetUserPromptsDirectory(), out _, out error))
            {
                return false;
            }
            SetStoredPromptLabel(kind, Path.GetFileName(sourceFilePath));
            _cachedManagePromptsSupertip = null;
            InvalidateAllRibbons();
            return true;
        }

        public bool ResetCustomPrompt(PromptExportKind kind)
        {
            bool removed = PromptTemplates.ResetPromptToDefault(kind, GetUserPromptsDirectory());
            SetStoredPromptLabel(kind, string.Empty);
            _cachedManagePromptsSupertip = null;
            InvalidateAllRibbons();
            return removed;
        }

        public string GetManagePromptsSupertip()
        {
            if (_cachedManagePromptsSupertip != null)
            {
                return _cachedManagePromptsSupertip;
            }
            PromptSlotStatus r = GetPromptSlotStatus(PromptExportKind.Respond);
            PromptSlotStatus rv = GetPromptSlotStatus(PromptExportKind.ReviewDraft);
            PromptSlotStatus ch = GetPromptSlotStatus(PromptExportKind.ChangeDraft);
            _cachedManagePromptsSupertip =
                "Load custom .txt or .md prompt files for Respond, Review draft, or Change draft (or reset to built-in defaults).\n" +
                $"Respond: {(r.IsCustom ? "Custom (" + r.DisplayName + ")" : "Default")} | " +
                $"Review draft: {(rv.IsCustom ? "Custom (" + rv.DisplayName + ")" : "Default")} | " +
                $"Change draft: {(ch.IsCustom ? "Custom (" + ch.DisplayName + ")" : "Default")}";
            return _cachedManagePromptsSupertip;
        }

        public void ShowManagePromptsDialog()
        {
            UiPrompts.ShowManagePromptsDialog(
                GetUserPromptsDirectory(),
                GetPromptSlotStatus,
                (kind, path) =>
                {
                    bool ok = ImportCustomPrompt(kind, path, out string err);
                    return Tuple.Create(ok, err);
                },
                ResetCustomPrompt);
        }

        public void InitializeHostHooks()
        {
            _explorerEvents.Start(_app);
        }

        public int ExecuteClearTaskbarBadge(object context)
        {
            return OutlookTaskbarBadgeCleaner.Clear(_app, context);
        }

        public void CleanupHostHooks()
        {
            _editorCommands.DisarmCellColorPainter();
            _explorerEvents.Dispose();
            // Do not call Marshal.ReleaseComObject on shared Office IRibbonUI RCWs in the default AppDomain.
            _ribbons.Clear();
            OutlookExportAndApprovalCommands.SweepStaleTempDirectories();
        }

        public bool IsEditableDraftAvailable(object context)
        {
            return TryResolveEditableDraft(context, out _, out _);
        }

        public bool IsInlineDraftAvailable(object context)
        {
            return TryResolveEditableDraft(context, out EditableDraftContext ctx, out _) && ctx.IsInlineResponse;
        }

        public string SessionExportFolder
        {
            get => _sessionExportFolder;
            set => _sessionExportFolder = string.IsNullOrWhiteSpace(value) ? KnownFolderHelper.GetDownloadsFolder() : value;
        }

        public void OnRibbonLoad(IRibbonUI ribbon)
        {
            if (ribbon == null) return;
            for (int i = 0; i < _ribbons.Count; i++)
            {
                if (ReferenceEquals(_ribbons[i], ribbon) || ComHelper.SameComIdentity(_ribbons[i], ribbon))
                {
                    return;
                }
            }
            if (_ribbons.Count >= 64)
            {
                // Prune oldest entries if many Inspector windows were opened and closed without an Invalidate sweep.
                _ribbons.RemoveRange(0, _ribbons.Count - 32);
            }
            _ribbons.Add(ribbon);
        }

        public void InvalidateAllRibbons()
        {
            for (int i = _ribbons.Count - 1; i >= 0; i--)
            {
                IRibbonUI r = _ribbons[i];
                try { r.Invalidate(); }
                catch
                {
                    _ribbons.RemoveAt(i);
                }
            }
        }

        public void InvalidateCellPaintControls()
        {
            string[] ids = { "tglOlPaintCellFill", "tglOlPaintCellFillText", "tglExpPaintCellFill", "tglExpPaintCellFillText" };
            for (int i = _ribbons.Count - 1; i >= 0; i--)
            {
                IRibbonUI r = _ribbons[i];
                bool anySucceeded = false;
                for (int j = 0; j < ids.Length; j++)
                {
                    try { r.InvalidateControl(ids[j]); anySucceeded = true; }
                    catch { }
                }
                if (!anySucceeded)
                {
                    try { r.Invalidate(); }
                    catch { _ribbons.RemoveAt(i); }
                }
            }
        }

        public void SetZuluUtc(bool pressed)
        {
            _settings.OutlookZuluUtc = pressed;
            _settingsStore.Save(_settings);
            InvalidateAllRibbons();
        }

        public void SetColorTextMode(bool pressed) { _colorText = pressed; InvalidateAllRibbons(); }
        public void SetColorFillMode(bool pressed) { _colorFill = pressed; InvalidateAllRibbons(); }

        // ---- Strict Window/Context Resolution (NEVER crosses windows!) ----

        public static bool IsInspector(object context)
        {
            try
            {
                if (context == null) return false;
                dynamic d = context;
                return Convert.ToInt32(d.Class) == 35; // olInspector = 35
            }
            catch { return false; }
        }

        public static bool IsExplorer(object context)
        {
            try
            {
                if (context == null) return false;
                dynamic d = context;
                return Convert.ToInt32(d.Class) == 34; // olExplorer = 34
            }
            catch { return false; }
        }

        /// <summary>
        /// Resolves an editable HTML or RTF unsent draft strictly from the invoking window context.
        /// Rejects sent mail, read-only mail, plain-text drafts, Outbox/submitted messages,
        /// unverifiable state, and cross-window fallbacks!
        /// </summary>
        public bool TryResolveEditableDraft(object context, out EditableDraftContext draftCtx, out string reason)
        {
            draftCtx = null;
            reason = null;

            if (context == null)
            {
                reason = "No active Outlook compose window or inline reply context.";
                return false;
            }

            dynamic mail = null;
            dynamic wordDoc = null;
            bool isInline = false;

            if (IsInspector(context))
            {
                dynamic insp = context;
                try { mail = insp.CurrentItem; } catch { }
                if (mail == null || !IsMailItem((object)mail))
                {
                    reason = "This command requires an editable email draft.";
                    return false;
                }
                if (!TryReadItemSent((object)mail, out bool isSent))
                {
                    reason = "Formatting is blocked because message sent state could not be verified.";
                    return false;
                }
                if (isSent)
                {
                    reason = "Formatting cannot be applied to a sent or received email.";
                    return false;
                }
                MailGuardResult guard = EvaluateMailGuard((object)mail, context);
                if (!guard.IsAllowed)
                {
                    reason = FormatGuardBlockReason("Formatting", guard);
                    return false;
                }
                int bodyFmt = GetMailBodyFormat((object)mail);
                if (bodyFmt == 1) // olFormatPlain
                {
                    reason = "Formatting requires an HTML or Rich Text draft. Plain-text drafts are not modified.";
                    return false;
                }
                try
                {
                    if (TryReadInt32FromRaw((object)insp.EditorType, out int editorType) && editorType == MailOutboxGuard.OlEditorWord)
                    {
                        wordDoc = insp.WordEditor;
                    }
                }
                catch { }
            }
            else if (IsExplorer(context))
            {
                // Inspect Explorer folder identity BEFORE touching ActiveInlineResponse or Selection.
                if (!TryValidateExplorerFolderBeforeItemAccess(
                    context,
                    allowArchiveReadOnlyFallback: false,
                    allowNonMailFolderFallback: false,
                    out FolderOutboxStatus folderStatus,
                    out _))
                {
                    reason = folderStatus == FolderOutboxStatus.Outbox
                        ? "Formatting is blocked for submitted or Outbox messages."
                        : "Formatting is blocked because the active Outlook folder could not be verified.";
                    return false;
                }

                dynamic exp = context;
                isInline = true;
                try { mail = exp.ActiveInlineResponse; } catch { }
                if (mail == null || !IsMailItem((object)mail))
                {
                    reason = "Open an inline reply or compose window first. Selected received mail cannot be edited.";
                    return false;
                }
                if (!TryReadItemSent((object)mail, out bool isSent))
                {
                    reason = "Formatting is blocked because message sent state could not be verified.";
                    return false;
                }
                if (isSent)
                {
                    reason = "Formatting cannot be applied to a sent or received email.";
                    return false;
                }
                MailGuardResult guard = EvaluateMailGuard((object)mail, context);
                if (!guard.IsAllowed)
                {
                    reason = FormatGuardBlockReason("Formatting", guard);
                    return false;
                }
                int bodyFmt = GetMailBodyFormat((object)mail);
                if (bodyFmt == 1)
                {
                    reason = "Formatting requires an HTML or Rich Text draft. Plain-text drafts are not modified.";
                    return false;
                }
                try { wordDoc = exp.ActiveInlineResponseWordEditor; } catch { }
            }
            else
            {
                reason = "Unsupported Outlook window context.";
                return false;
            }

            if (wordDoc == null)
            {
                reason = "The Word editor is not currently active for this draft.";
                return false;
            }

            draftCtx = new EditableDraftContext
            {
                MailItem = mail,
                WordDocument = wordDoc,
                InvokingContext = context,
                IsInlineResponse = isInline
            };
            return true;
        }

        /// <summary>
        /// Re-verifies the exact invoking window and target draft immediately before a mutation
        /// (for example after modal dialogs or selection inspection).
        /// </summary>
        public bool TryRevalidateEditableDraftForMutation(EditableDraftContext draftCtx, out string reason)
        {
            if (draftCtx == null || draftCtx.MailItem == null || draftCtx.InvokingContext == null)
            {
                reason = "Formatting is blocked because the active draft context could not be verified.";
                return false;
            }

            if (!TryResolveEditableDraft(draftCtx.InvokingContext, out EditableDraftContext current, out reason))
            {
                return false;
            }

            if (!SameComIdentity((object)current.MailItem, (object)draftCtx.MailItem))
            {
                reason = "The active email draft changed before formatting could be applied. No changes were made.";
                return false;
            }

            return true;
        }

        public static bool SameComIdentity(object left, object right) => ComHelper.SameComIdentity(left, right);

        public static bool IsMailItem(object item)
        {
            try
            {
                if (item == null) return false;
                dynamic d = item;
                return TryReadInt32FromRaw((object)d.Class, out int cls) && cls == 43; // olMail = 43
            }
            catch { return false; }
        }

        public static bool IsAppointmentItem(object item)
        {
            try
            {
                if (item == null) return false;
                dynamic d = item;
                return TryReadInt32FromRaw((object)d.Class, out int cls) && cls == 26; // olAppointment = 26
            }
            catch { return false; }
        }

        public static bool TryReadItemSent(object mailItem, out bool isSent)
        {
            isSent = true;
            if (mailItem == null) return false;
            try
            {
                dynamic m = mailItem;
                object raw = m.Sent;
                if (TryReadBoolFromRaw(raw, out bool parsed))
                {
                    isSent = parsed;
                    return true;
                }
            }
            catch { }
            return false;
        }

        public static bool IsItemSent(object mailItem)
        {
            return !TryReadItemSent(mailItem, out bool isSent) || isSent;
        }

        public static FolderOutboxEvidence InspectFolderOutbox(object folderObj)
        {
            var ev = new FolderOutboxEvidence();
            if (folderObj == null)
            {
                return ev;
            }

            ev.FolderReadable = true;
            dynamic folder = folderObj;

            try
            {
                object rawId = folder.EntryID;
                if (rawId == null || rawId is string)
                {
                    ev.FolderEntryIdReadable = true;
                    ev.FolderEntryId = rawId as string ?? string.Empty;
                }
            }
            catch { }

            try
            {
                object rawName = folder.Name;
                if (rawName == null || rawName is string)
                {
                    ev.FolderNameReadable = true;
                    ev.FolderName = rawName as string ?? string.Empty;
                }
            }
            catch { }

            try
            {
                if (TryReadInt32FromRaw((object)folder.DefaultItemType, out int defaultType))
                {
                    ev.DefaultItemType = defaultType;
                }
            }
            catch { }

            dynamic store = null;
            dynamic outbox = null;
            try
            {
                store = folder.Store;
                if (store != null)
                {
                    string storeId = null;
                    bool isRealComStore = Marshal.IsComObject((object)store);
                    if (isRealComStore)
                    {
                        try { storeId = Convert.ToString(store.StoreID); } catch { }
                    }

                    Tuple<string, bool> cachedEntry = null;
                    if (!string.IsNullOrEmpty(storeId))
                    {
                        lock (OutboxCacheLock)
                        {
                            StoreOutboxCache.TryGetValue(storeId, out cachedEntry);
                        }
                    }

                    if (cachedEntry != null)
                    {
                        if (cachedEntry.Item2)
                        {
                            ev.StoreReportsNoOutboxFolder = true;
                        }
                        else if (!string.IsNullOrEmpty(cachedEntry.Item1))
                        {
                            ev.StoreOutboxChecked = true;
                            ev.StoreOutboxEntryIdReadable = true;
                            ev.StoreOutboxEntryId = cachedEntry.Item1;
                        }
                    }
                    else
                    {
                        try
                        {
                            outbox = store.GetDefaultFolder(4); // olFolderOutbox = 4
                            if (outbox != null)
                            {
                                object rawOutboxId = outbox.EntryID;
                                if (rawOutboxId is string outboxId && !string.IsNullOrWhiteSpace(outboxId))
                                {
                                    ev.StoreOutboxChecked = true;
                                    ev.StoreOutboxEntryIdReadable = true;
                                    ev.StoreOutboxEntryId = outboxId;
                                    if (!string.IsNullOrEmpty(storeId))
                                    {
                                        lock (OutboxCacheLock)
                                        {
                                            if (StoreOutboxCache.Count > 32) StoreOutboxCache.Clear();
                                            StoreOutboxCache[storeId] = Tuple.Create(outboxId, false);
                                        }
                                    }
                                }
                            }
                        }
                        catch (COMException comEx) when (isRealComStore && comEx.ErrorCode == unchecked((int)0x8004010F))
                        {
                            // Real MAPI store genuinely lacks a default Outbox (MAPI_E_NOT_FOUND), e.g., auxiliary archive PST.
                            ev.StoreReportsNoOutboxFolder = true;
                            if (!string.IsNullOrEmpty(storeId))
                            {
                                lock (OutboxCacheLock)
                                {
                                    if (StoreOutboxCache.Count > 32) StoreOutboxCache.Clear();
                                    StoreOutboxCache[storeId] = Tuple.Create(string.Empty, true);
                                }
                            }
                        }
                        catch { }
                    }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)outbox);
                ComHelper.SafeRelease((object)store);
            }

            return ev;
        }

        public static bool TryValidateExplorerFolderBeforeItemAccess(
            object explorerContext,
            bool allowArchiveReadOnlyFallback,
            bool allowNonMailFolderFallback,
            out FolderOutboxStatus folderStatus,
            out string blockReason)
        {
            folderStatus = FolderOutboxStatus.Unverifiable;
            if (!IsExplorer(explorerContext))
            {
                blockReason = "No valid Outlook Explorer window context.";
                return false;
            }

            object currentFolder = null;
            FolderOutboxEvidence folderEvidence;
            try
            {
                try
                {
                    dynamic exp = explorerContext;
                    currentFolder = exp.CurrentFolder;
                }
                catch
                {
                    currentFolder = null;
                }
                folderEvidence = InspectFolderOutbox(currentFolder);
            }
            finally
            {
                ComHelper.SafeRelease(currentFolder);
            }

            return MailOutboxGuard.CanInspectExplorerItems(
                folderEvidence,
                allowArchiveReadOnlyFallback,
                allowNonMailFolderFallback,
                out folderStatus,
                out blockReason);
        }

        /// <summary>
        /// Evaluates fail-closed submission, Outbox, store, and compose-context rules for a mail item.
        /// Never reads Explorer Selection or ActiveInlineResponse before verifying CurrentFolder is not Outbox.
        /// </summary>
        public static MailGuardResult EvaluateMailGuard(object mailItem, object invokingContext)
        {
            var ev = new MailGuardEvidence
            {
                MailItemPresent = mailItem != null,
                IsMailClass = IsMailItem(mailItem)
            };

            if (!ev.MailItemPresent || !ev.IsMailClass)
            {
                return MailOutboxGuard.Evaluate(ev);
            }

            dynamic m = mailItem;

            try
            {
                if (TryReadBoolFromRaw((object)m.Submitted, out bool submitted))
                {
                    ev.SubmittedReadable = true;
                    ev.Submitted = submitted;
                }
            }
            catch { }

            if (TryReadItemSent(mailItem, out bool isSent))
            {
                ev.SentReadable = true;
                ev.Sent = isSent;
            }

            try
            {
                object rawEntryId = m.EntryID;
                if (rawEntryId == null || rawEntryId is string)
                {
                    ev.EntryIdReadable = true;
                    ev.EntryId = rawEntryId as string ?? string.Empty;
                }
            }
            catch { }

            if (invokingContext == null)
            {
                ev.WindowKind = InvokingWindowKind.None;
            }
            else if (IsInspector(invokingContext))
            {
                ev.WindowKind = InvokingWindowKind.Inspector;
                try
                {
                    dynamic insp = invokingContext;
                    object currentItem = insp.CurrentItem;
                    ev.WindowItemMatchesTarget = SameComIdentity(currentItem, mailItem);
                }
                catch
                {
                    ev.WindowItemMatchesTarget = false;
                }
            }
            else if (IsExplorer(invokingContext))
            {
                ev.WindowKind = InvokingWindowKind.Explorer;
                object currentFolder = null;
                FolderOutboxEvidence expFolderEv;
                try
                {
                    try
                    {
                        dynamic exp = invokingContext;
                        currentFolder = exp.CurrentFolder;
                    }
                    catch
                    {
                        currentFolder = null;
                    }

                    expFolderEv = InspectFolderOutbox(currentFolder);
                }
                finally
                {
                    ComHelper.SafeRelease(currentFolder);
                }
                ev.ExplorerFolderStatus = MailOutboxGuard.ClassifyFolder(expFolderEv);
                ev.ExplorerStoreReportsNoOutboxFolder = expFolderEv.StoreReportsNoOutboxFolder;

                // Stop immediately for Outbox Explorers without touching ActiveInlineResponse or Selection.
                if (ev.ExplorerFolderStatus == FolderOutboxStatus.Outbox)
                {
                    return MailOutboxGuard.Evaluate(ev);
                }
            }
            else
            {
                ev.WindowKind = InvokingWindowKind.Unsupported;
            }

            // Fail fast on unreadable or true Submitted / unreadable Sent / mismatched Inspector before inspecting Parent.
            if (!ev.SubmittedReadable || ev.Submitted || !ev.SentReadable ||
                ev.WindowKind == InvokingWindowKind.Unsupported ||
                (ev.WindowKind == InvokingWindowKind.Inspector && !ev.WindowItemMatchesTarget))
            {
                return MailOutboxGuard.Evaluate(ev);
            }

            object parentFolder = null;
            FolderOutboxEvidence parentEv;
            try
            {
                try
                {
                    parentFolder = m.Parent;
                }
                catch
                {
                    parentFolder = null;
                }

                parentEv = InspectFolderOutbox(parentFolder);
            }
            finally
            {
                ComHelper.SafeRelease(parentFolder);
            }
            ev.ParentFolderStatus = MailOutboxGuard.ClassifyFolder(parentEv);
            ev.ParentStoreReportsNoOutboxFolder = parentEv.StoreReportsNoOutboxFolder;

            // Only inspect compose editor state when evaluating the narrow transient unsaved-compose exception.
            if (ev.ParentFolderStatus == FolderOutboxStatus.Outbox &&
                !ev.Sent &&
                ev.EntryIdReadable &&
                string.IsNullOrWhiteSpace(ev.EntryId))
            {
                if (ev.WindowKind == InvokingWindowKind.Inspector && ev.WindowItemMatchesTarget)
                {
                    dynamic insp = invokingContext;
                    try
                    {
                        if (TryReadInt32FromRaw((object)insp.EditorType, out int editorType))
                        {
                            ev.InspectorEditorTypeReadable = true;
                            ev.InspectorEditorType = editorType;
                        }
                    }
                    catch { }

                    try
                    {
                        object wordEditor = insp.WordEditor;
                        ev.InspectorWordEditorReadable = true;
                        ev.InspectorHasWordEditor = wordEditor != null;
                    }
                    catch { }
                }
                else if (ev.WindowKind == InvokingWindowKind.Explorer &&
                         ev.ExplorerFolderStatus == FolderOutboxStatus.NotOutbox)
                {
                    dynamic exp = invokingContext;
                    try
                    {
                        object inlineItem = exp.ActiveInlineResponse;
                        bool matched = SameComIdentity(inlineItem, mailItem);
                        ev.WindowItemMatchesTarget = matched;
                        ev.ExplorerMatchesActiveInlineResponse = matched;
                    }
                    catch { }

                    if (ev.ExplorerMatchesActiveInlineResponse)
                    {
                        try
                        {
                            object inlineEditor = exp.ActiveInlineResponseWordEditor;
                            ev.ExplorerInlineWordEditorReadable = true;
                            ev.ExplorerHasInlineWordEditor = inlineEditor != null;
                        }
                        catch { }
                    }
                }
            }

            return MailOutboxGuard.Evaluate(ev);
        }

        public static string FormatGuardBlockReason(string operationName, MailGuardResult guard)
        {
            if (guard != null && (
                guard.Decision == MailGuardDecision.BlockSubmitted ||
                guard.Decision == MailGuardDecision.BlockPersistedOutbox ||
                guard.Decision == MailGuardDecision.BlockExplorerOutboxFolder))
            {
                return $"{operationName} is blocked for submitted or Outbox messages.";
            }

            return $"{operationName} is blocked because message submission, folder, or compose editor state could not be verified.";
        }

        /// <summary>
        /// Returns true if the mail item is blocked as submitted, in Outbox, or unverifiable.
        /// Without a verified invoking compose window context, an Outbox-parented item is always blocked even if EntryID is empty.
        /// </summary>
        public static bool IsSubmittedOrInOutbox(object mailItem)
        {
            return !EvaluateMailGuard(mailItem, invokingContext: null).IsAllowed;
        }

        public static bool IsSubmittedOrInOutbox(object mailItem, object invokingContext)
        {
            return !EvaluateMailGuard(mailItem, invokingContext).IsAllowed;
        }

        private static bool TryReadBoolFromRaw(object raw, out bool value)
        {
            value = false;
            if (raw == null || raw is DBNull) return false;
            if (raw is bool b)
            {
                value = b;
                return true;
            }
            if (raw is short s)
            {
                value = s != 0;
                return true;
            }
            if (raw is int i)
            {
                value = i != 0;
                return true;
            }
            return false;
        }

        private static bool TryReadInt32FromRaw(object raw, out int value)
        {
            value = 0;
            if (raw == null || raw is DBNull) return false;
            if (raw is int i)
            {
                value = i;
                return true;
            }
            if (raw is short s)
            {
                value = s;
                return true;
            }
            if (raw is long l && l >= int.MinValue && l <= int.MaxValue)
            {
                value = (int)l;
                return true;
            }
            return false;
        }

        public static int GetMailBodyFormat(object mailItem)
        {
            try
            {
                dynamic m = mailItem;
                return Convert.ToInt32(m.BodyFormat); // 1=Plain, 2=HTML, 3=RTF
            }
            catch { return 0; }
        }

        public string GetExplorerCopyLabel(object context, string mailLabel, string calendarLabel)
        {
            object currentFolder = null;
            try
            {
                if (IsExplorer(context))
                {
                    dynamic exp = context;
                    currentFolder = exp.CurrentFolder;
                    if (currentFolder != null)
                    {
                        dynamic folder = currentFolder;
                        int defaultType = Convert.ToInt32(folder.DefaultItemType);
                        if (defaultType == 1) // olAppointmentItem = 1
                        {
                            return calendarLabel;
                        }
                    }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease(currentFolder);
            }
            return mailLabel;
        }

        // ---- Command Routing ----

        public void ExecuteDraftAction(string tag, object context) => _draftFormatter.Execute(tag, context);
        public void ExecuteEditorAction(string tag, object context) => _editorCommands.ExecuteEditorAction(tag, context);
        public void ExecuteTablePresetAction(string tag, object context) => _editorCommands.ExecuteTablePresetAction(tag, context);
        public string GetApplyDefaultTableSupertip() =>
            $"Apply Classic Outlook's active default table format ({_tablePresets.GetDefaultPresetName(TableHostKind.Outlook)}) in one click. Use Set Default to sniff a selected table or pick another preset.";
        public void ToggleCellColorPainter(string tag, bool pressed, object context) => _editorCommands.ToggleCellColorPainter(tag, pressed, context);
        public bool GetCellColorPaintPressed(string tag, object context) => _editorCommands.GetCellColorPaintPressed(tag, context);
        public string GetCellColorPaintSupertip(string tag, object context) => _editorCommands.GetCellColorPaintSupertip(tag, context);
        public string GetTablePresetsMenuXml(string idPrefix) =>
            WordTableFormatBridge.BuildTablePresetsMenuXml(_tablePresets, TableHostKind.Outlook, "OnTablePresetAction", idPrefix);
        public void ApplyBuiltInExecutiveTable(dynamic tbl, string fontFamily, float bodySizePt) =>
            _draftFormatter.ApplyBuiltInExecutiveTable(tbl, fontFamily, bodySizePt);
        public void ExecuteMarginAction(string tag, object context) => _editorCommands.ExecuteMarginAction(tag, context);
        public void ExecuteBulletAction(string tag, object context) => _editorCommands.ExecuteBulletAction(tag, context);
        public void ExecuteAlignmentAction(string tag, object context) => _editorCommands.ExecuteAlignmentAction(tag, context);
        public void ApplySwatch(string tag, object context) => _editorCommands.ApplySwatch(tag, context);
        public void ExecuteExportOrApprovalAction(string tag, object context) => _exportCommands.Execute(tag, context);
        public void ExecuteCopyDetailAction(string tag, object context) => _copyDetails.Execute(tag, context);

        public void ExecuteTimeOrAboutAction(string tag)
        {
            switch (tag)
            {
                case "Date":
                    CopyText(TimeService.FormatLocalDate(TimeService.NowUtc, ActiveTimeZone));
                    break;
                case "Time":
                    CopyText(TimeService.FormatClockTimestamp(TimeService.NowUtc, ZuluUtc, ActiveTimeZone));
                    break;
                case "UtcFixed":
                    CopyText(TimeService.FormatUtcTimestamp(TimeService.NowUtc));
                    break;
                case "OkoSettings":
                    ShowOkoSettings();
                    break;
                case "BuildInfo":
                    UiPrompts.ShowBuildInfo("OKO - Build Info",
                        BuildMetadata.FormatBuildInfoText("Classic Microsoft Outlook (Desktop Windows)", "Microsoft 365, Office 2024, Office 2021, Office 2019 (Classic Outlook)"),
                        "Classic Microsoft Outlook");
                    break;
            }
        }

        public void ShowOkoSettings()
        {
            OkoSettingsDialogResult res = OkoSettingsDialog.Show(_settingsStore, _profile, _settings);
            if (res != null && res.Changed)
            {
                _settings = res.Settings ?? _settingsStore.Load();
                _profile = res.ActiveProfile ?? _settingsStore.LoadActiveProfile(_settings);
                InvalidateAllRibbons();
            }
        }

        public void ReloadProfileAndSettings()
        {
            _settings = _settingsStore.Load();
            _profile = _settingsStore.LoadActiveProfile(_settings);
            InvalidateAllRibbons();
        }

        private static void CopyText(string text)
        {
            if (!ClipboardHelper.TrySetUnicodeText(text, out string err))
            {
                UiPrompts.ShowError("OKO - Clipboard", err);
            }
        }

        public string FormatWordEditorDocumentForTest(object wordDoc)
        {
            return _draftFormatter.FormatWordDocumentDirect(wordDoc);
        }

        public string InvokeCommandForAutomation(string commandId, string arg, object contextObj)
        {
            try
            {
                object ctx = contextObj;
                if (ctx == null && _app != null)
                {
                    try { ctx = (object)_app.ActiveInspector() ?? (object)_app.ActiveExplorer(); } catch { }
                }
                switch (commandId)
                {
                    case "Draft": ExecuteDraftAction(arg, ctx); return "OK";
                    case "Editor": ExecuteEditorAction(arg, ctx); return "OK";
                    case "TablePreset": ExecuteTablePresetAction(arg, ctx); return "OK";
                    case "GetTableMenu": return GetTablePresetsMenuXml(string.IsNullOrEmpty(arg) ? "autoOl" : arg);
                    case "PaintCellFill":
                        ToggleCellColorPainter("FillOnly", !GetCellColorPaintPressed("FillOnly", ctx), ctx);
                        return _editorCommands.IsCellColorPaintArmed ? "ARMED" : "DISARMED";
                    case "PaintCellFillText":
                        ToggleCellColorPainter("FillAndText", !GetCellColorPaintPressed("FillAndText", ctx), ctx);
                        return _editorCommands.IsCellColorPaintArmed ? "ARMED" : "DISARMED";
                    case "SimulateSelectionChange":
                        _editorCommands.OnWordEditorSelectionChange(contextObj);
                        return _editorCommands.IsCellColorPaintArmed ? "ARMED" : "DISARMED";
                    case "GetCellPainterState":
                        return _editorCommands.IsCellColorPaintArmed ? ("ARMED:" + _editorCommands.ActiveCellColorPaintMode) : "IDLE";
                    case "ClearTaskbarBadge": ExecuteClearTaskbarBadge(ctx); return "OK";
                    case "Margin": ExecuteMarginAction(arg, ctx); return "OK";
                    case "Bullet": ExecuteBulletAction(arg, ctx); return "OK";
                    case "Align": ExecuteAlignmentAction(arg, ctx); return "OK";
                    case "SetColorModes":
                        var p = arg.Split(',');
                        _colorText = bool.Parse(p[0]);
                        _colorFill = bool.Parse(p[1]);
                        return "OK";
                    case "Swatch": ApplySwatch(arg, ctx); return "OK";
                    case "Export": ExecuteExportOrApprovalAction(arg, ctx); return "OK";
                    case "CopyDetail": ExecuteCopyDetailAction(arg, ctx); return "OK";
                    case "SetZulu": SetZuluUtc(bool.Parse(arg)); return "OK";
                    case "SetSessionFolder": SessionExportFolder = arg; return "OK";
                    case "ImportPrompt":
                        {
                            int sep = (arg ?? string.Empty).IndexOf('|');
                            if (sep <= 0) return "ERROR:Expected Kind|FilePath";
                            var kind = (PromptExportKind)Enum.Parse(typeof(PromptExportKind), arg.Substring(0, sep), true);
                            string filePath = arg.Substring(sep + 1);
                            return ImportCustomPrompt(kind, filePath, out string err) ? "OK" : "ERROR:" + err;
                        }
                    case "ResetPrompt":
                        {
                            var kind = (PromptExportKind)Enum.Parse(typeof(PromptExportKind), arg, true);
                            ResetCustomPrompt(kind);
                            return "OK";
                        }
                    case "GetPromptText":
                        {
                            var kind = (PromptExportKind)Enum.Parse(typeof(PromptExportKind), arg, true);
                            return _exportCommands.LoadExternalOrDefaultPrompt(kind);
                        }
                    case "Time": ExecuteTimeOrAboutAction(arg); return "OK";
                    case "ReloadSettings": ReloadProfileAndSettings(); return "OK";
                    default: return "UNKNOWN:" + commandId;
                }
            }
            catch (Exception ex)
            {
                return "ERROR:" + ex.Message;
            }
        }
    }
}
