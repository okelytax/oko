using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Outlook;

namespace OKO.Outlook
{
    /// <summary>
    /// Implements Classic Outlook Copy Details commands across Mail Reading Window, Mail Explorer,
    /// Calendar Explorer, and Appointment/Recurring Occurrence Inspector windows.
    /// Reads pure UTC via MAPI PropertyAccessor (PR_CLIENT_SUBMIT_TIME / PR_MESSAGE_DELIVERY_TIME)
    /// before falling back to Outlook properties, detects store-aware Sent Items + moved sent mail,
    /// and never overwrites clipboard on validation errors.
    /// </summary>
    internal sealed class OutlookCopyDetailsCommands
    {
        private const string PrClientSubmitTime = "http://schemas.microsoft.com/mapi/proptag/0x00390040";
        private const string PrMessageDeliveryTime = "http://schemas.microsoft.com/mapi/proptag/0x0E060040";
        private const string PrSmtpAddress = OfficeComConstants.OutlookMapiPropTags.PrSmtpAddress;
        private const string PrSenderSmtpAddress = OfficeComConstants.OutlookMapiPropTags.PrSenderSmtpAddress;
        private const string PrSentRepresentingSmtpAddress = OfficeComConstants.OutlookMapiPropTags.PrSentRepresentingSmtpAddress;

        private static readonly object CacheLock = new object();
        private static readonly Dictionary<string, string> StoreSentEntryIdCache = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private static DateTime _userSmtpCacheExpiryUtc = DateTime.MinValue;
        private static HashSet<string> _cachedCurrentUserSmtps;

        private readonly OutlookController _ctrl;

        public OutlookCopyDetailsCommands(OutlookController ctrl)
        {
            _ctrl = ctrl;
        }

        public void Execute(string tag, object context)
        {
            if (!TryResolveSingleItemFromWindow(context, out dynamic item, out bool fromSelection, out string err))
            {
                UiPrompts.ShowWarning("OKO - Copy Details", err);
                return;
            }

            try
            {
                CopyDetailResult result;
                if (OutlookController.IsMailItem((object)item))
                {
                    MailGuardResult guard = OutlookController.EvaluateMailGuard((object)item, context);
                    if (!guard.IsAllowed)
                    {
                        UiPrompts.ShowWarning("OKO - Copy Details", OutlookController.FormatGuardBlockReason("Copy Details", guard));
                        return;
                    }
                    MailTimingInput input = BuildMailInput(item);
                    TimeZoneInfo tz = _ctrl.ActiveTimeZone;
                    string tzLabel = _ctrl.ActiveTimeZoneLabel;
                    if (tag == "ItemTime") result = ItemTimeFormatter.FormatEmailTime(input, tz, tzLabel);
                    else if (tag == "PersonDay") result = ItemTimeFormatter.FormatSenderAndDay(input, _ctrl.ZuluUtc, tz, tzLabel);
                    else result = ItemTimeFormatter.FormatSenderAndTime(input, _ctrl.ZuluUtc, tz, tzLabel);
                }
                else if (OutlookController.IsAppointmentItem((object)item))
                {
                    AppointmentTimingInput input = BuildAppointmentInput(item);
                    TimeZoneInfo tz = _ctrl.ActiveTimeZone;
                    string tzLabel = _ctrl.ActiveTimeZoneLabel;
                    if (tag == "ItemTime") result = ItemTimeFormatter.FormatMeetingTime(input, tz, tzLabel);
                    else if (tag == "PersonDay") result = ItemTimeFormatter.FormatOrganiserAndDay(input, _ctrl.ZuluUtc, tz, tzLabel);
                    else result = ItemTimeFormatter.FormatOrganiserAndTime(input, _ctrl.ZuluUtc, tz, tzLabel);
                }
                else
                {
                    UiPrompts.ShowWarning("OKO - Copy Details", "Selected item is neither an email nor an appointment.");
                    return;
                }

                if (!result.Success)
                {
                    UiPrompts.ShowWarning("OKO - Copy Details", result.ErrorMessage);
                    return;
                }

                if (!ClipboardHelper.TrySetUnicodeText(result.ClipboardText, out string clipErr))
                {
                    UiPrompts.ShowError("OKO - Clipboard", clipErr);
                }
            }
            finally
            {
                if (fromSelection)
                {
                    ComHelper.SafeRelease((object)item);
                }
            }
        }

        private static bool TryResolveSingleItemFromWindow(object context, out dynamic item, out bool fromSelection, out string err)
        {
            item = null;
            fromSelection = false;
            err = null;

            if (OutlookController.IsInspector(context))
            {
                dynamic insp = context;
                try
                {
                    item = insp.CurrentItem;
                    if (item != null) return true;
                }
                catch { }
                err = "Active window does not contain a readable item.";
                return false;
            }

            if (OutlookController.IsExplorer(context))
            {
                // Inspect Explorer folder identity BEFORE touching ActiveInlineResponse or Selection.
                if (!OutlookController.TryValidateExplorerFolderBeforeItemAccess(
                    context,
                    allowArchiveReadOnlyFallback: true,
                    allowNonMailFolderFallback: true,
                    out FolderOutboxStatus folderStatus,
                    out string folderErr))
                {
                    err = folderStatus == FolderOutboxStatus.Outbox
                        ? "Copy Details is blocked for submitted or Outbox messages."
                        : folderErr;
                    return false;
                }

                dynamic exp = context;
                // Prefer Explorer.Selection over ActiveInlineResponse because Copy Details operates on sent/received items
                // (users frequently copy the received email's timestamp/sender while drafting an inline reply to it).
                dynamic sel = null;
                try
                {
                    sel = exp.Selection;
                    int count = Convert.ToInt32(sel.Count);
                    if (count == 1)
                    {
                        item = sel[1];
                        fromSelection = item != null;
                        if (fromSelection) return true;
                    }
                    else if (count > 1)
                    {
                        err = $"Select exactly one item before copying details ({count} items selected). Clipboard was left unchanged.";
                        return false;
                    }
                }
                catch { }
                finally
                {
                    ComHelper.SafeRelease((object)sel);
                }

                try
                {
                    dynamic inline = exp.ActiveInlineResponse;
                    if (inline != null)
                    {
                        item = inline;
                        return true;
                    }
                }
                catch { }

                err = "No item is selected in this window.";
                return false;
            }

            err = "No valid Outlook window context.";
            return false;
        }

        private static MailTimingInput BuildMailInput(dynamic mail)
        {
            bool isSent = OutlookController.IsItemSent((object)mail);
            bool sentCopy = IsSentCopyForTiming((object)mail);

            string sender = null;
            try { sender = Convert.ToString(mail.SenderName); } catch { }
            if (string.IsNullOrWhiteSpace(sender))
            {
                sender = ResolveSenderSmtpAddress(mail);
            }

            DateTimeOffset? sentInstant = TryReadMailEventUtc((object)mail, sentTimestamp: true);
            DateTimeOffset? receivedInstant = TryReadMailEventUtc((object)mail, sentTimestamp: false);

            return new MailTimingInput
            {
                IsSent = isSent,
                IsInSentFolder = sentCopy,
                SenderDisplayName = sender,
                SentInstant = sentInstant,
                ReceivedInstant = receivedInstant
            };
        }

        private static AppointmentTimingInput BuildAppointmentInput(dynamic appt)
        {
            string organiser = ResolveAppointmentOrganiser(appt);
            bool allDay = false;
            try { allDay = Convert.ToBoolean(appt.AllDayEvent); } catch { }

            // RecurrenceState: 0=olApptNotRecurring, 1=olApptMaster, 2=olApptOccurrence, 3=olApptException
            bool isSeriesMaster = false;
            try { isSeriesMaster = Convert.ToInt32(appt.RecurrenceState) == 1; } catch { }

            DateTimeOffset? startInstant = null;
            DateTime? allDayDate = null;
            try
            {
                if (allDay)
                {
                    DateTime st = Convert.ToDateTime(appt.Start);
                    if (st.Year >= 1901 && st.Year < 4501)
                    {
                        allDayDate = st.Date;
                    }
                }
                else
                {
                    DateTime utcStart = DateTime.MinValue;
                    try
                    {
                        DateTime rawUtc = Convert.ToDateTime(appt.StartUTC);
                        if (rawUtc.Year >= 1901 && rawUtc.Year < 4501)
                        {
                            utcStart = DateTime.SpecifyKind(rawUtc, DateTimeKind.Utc);
                        }
                    }
                    catch { }

                    if (utcStart == DateTime.MinValue)
                    {
                        DateTime localStart = Convert.ToDateTime(appt.Start);
                        if (localStart.Year >= 1901 && localStart.Year < 4501)
                        {
                            utcStart = TimeService.NormalizeDateTime(localStart).UtcDateTime;
                        }
                    }
                    if (utcStart != DateTime.MinValue)
                    {
                        // Future appointments are valid; only reject Outlook sentinel years (<1901 or >=4501)
                        startInstant = new DateTimeOffset(utcStart, TimeSpan.Zero);
                    }
                }
            }
            catch { }

            return new AppointmentTimingInput
            {
                OrganiserDisplayName = organiser,
                IsAllDay = allDay,
                AllDayCalendarDate = allDayDate,
                StartInstant = startInstant,
                IsRecurringSeriesMaster = isSeriesMaster
            };
        }

        /// <summary>
        /// Reads pure UTC from MAPI PT_SYSTIME (PR_CLIENT_SUBMIT_TIME or PR_MESSAGE_DELIVERY_TIME)
        /// before falling back strictly to the matching Outlook property (never swapping sent/received).
        /// </summary>
        public static DateTimeOffset? TryReadMailEventUtc(object mailObj, bool sentTimestamp)
        {
            if (mailObj == null) return null;
            dynamic mail = mailObj;

            // 1. Authoritative MAPI UTC PT_SYSTIME
            object accessorObj = null;
            try
            {
                dynamic accessor = mail.PropertyAccessor;
                accessorObj = accessor;
                object raw = accessor.GetProperty(sentTimestamp ? PrClientSubmitTime : PrMessageDeliveryTime);
                if (raw is DateTime dt)
                {
                    DateTime utc = DateTime.SpecifyKind(dt, DateTimeKind.Utc);
                    if (IsValidHistoricalEmailUtc(utc))
                    {
                        return new DateTimeOffset(utc, TimeSpan.Zero);
                    }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease(accessorObj);
            }

            // 2. Same-event fallback property only (never substitute ReceivedTime for SentOn or vice versa!)
            try
            {
                DateTime rawProp = sentTimestamp ? Convert.ToDateTime(mail.SentOn) : Convert.ToDateTime(mail.ReceivedTime);
                DateTime utc = rawProp.Kind == DateTimeKind.Utc ? rawProp : rawProp.ToUniversalTime();
                if (IsValidHistoricalEmailUtc(utc))
                {
                    return new DateTimeOffset(utc, TimeSpan.Zero);
                }
            }
            catch { }

            return null;
        }

        private static bool IsValidHistoricalEmailUtc(DateTime utc)
        {
            return utc.Year >= 1901 && utc.Year < 4501 && utc <= DateTime.UtcNow.AddMinutes(5);
        }

        /// <summary>
        /// Returns true if the mail resides in the owning store's Sent Items folder OR was sent by the current Outlook account
        /// (handles sent copies filed into project folders as well as shared-mailbox Sent Items).
        /// </summary>
        public static bool IsSentCopyForTiming(object mailObj)
        {
            if (IsInStoreSentFolder(mailObj)) return true;
            return IsMailFromCurrentUser(mailObj);
        }

        public static bool IsInStoreSentFolder(object mailObj)
        {
            dynamic parentFolder = null;
            dynamic store = null;
            dynamic sentFolder = null;
            try
            {
                dynamic mail = mailObj;
                parentFolder = mail.Parent;
                if (parentFolder == null) return false;
                string parentEntryId = Convert.ToString(parentFolder.EntryID);
                store = parentFolder.Store;
                if (store != null)
                {
                    string storeId = null;
                    if (Marshal.IsComObject((object)store))
                    {
                        try { storeId = Convert.ToString(store.StoreID); } catch { }
                    }
                    string sentEntryId = null;
                    bool foundCached = false;
                    if (!string.IsNullOrEmpty(storeId))
                    {
                        lock (CacheLock)
                        {
                            foundCached = StoreSentEntryIdCache.TryGetValue(storeId, out sentEntryId);
                        }
                    }
                    if (!foundCached)
                    {
                        sentFolder = store.GetDefaultFolder(5); // olFolderSentMail = 5
                        if (sentFolder != null)
                        {
                            sentEntryId = Convert.ToString(sentFolder.EntryID);
                            if (!string.IsNullOrEmpty(storeId) && !string.IsNullOrEmpty(sentEntryId))
                            {
                                lock (CacheLock)
                                {
                                    if (StoreSentEntryIdCache.Count > 32) StoreSentEntryIdCache.Clear();
                                    StoreSentEntryIdCache[storeId] = sentEntryId;
                                }
                            }
                        }
                    }
                    if (!string.IsNullOrEmpty(sentEntryId) &&
                        string.Equals(parentEntryId, sentEntryId, StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
                string folderName = Convert.ToString(parentFolder.Name) ?? string.Empty;
                return string.Equals(folderName, "Sent Items", StringComparison.OrdinalIgnoreCase) ||
                       string.Equals(folderName, "Sent Mail", StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
            finally
            {
                ComHelper.SafeRelease((object)sentFolder);
                ComHelper.SafeRelease((object)store);
                ComHelper.SafeRelease((object)parentFolder);
            }
        }

        public static bool IsMailFromCurrentUser(object mailObj)
        {
            dynamic session = null;
            try
            {
                dynamic mail = mailObj;
                string senderSmtp = ResolveSenderSmtpAddress(mail);
                if (string.IsNullOrWhiteSpace(senderSmtp)) return false;

                session = mail.Session;
                if (session == null) return false;

                // Cache current-user SMTP addresses for real COM sessions (avoids repeated Exchange GAL RPCs)
                if (Marshal.IsComObject((object)session))
                {
                    HashSet<string> cached = null;
                    lock (CacheLock)
                    {
                        if (_cachedCurrentUserSmtps != null && DateTime.UtcNow < _userSmtpCacheExpiryUtc)
                        {
                            cached = _cachedCurrentUserSmtps;
                        }
                    }
                    if (cached != null)
                    {
                        return cached.Contains(senderSmtp);
                    }
                }

                var resolvedSmtps = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                dynamic currUser = null;
                dynamic currEntry = null;
                try
                {
                    currUser = session.CurrentUser;
                    if (currUser != null)
                    {
                        currEntry = currUser.AddressEntry;
                        string currAddr = ResolveAddressEntrySmtp(currEntry);
                        if (!string.IsNullOrWhiteSpace(currAddr)) resolvedSmtps.Add(currAddr);
                    }
                }
                catch { }
                finally
                {
                    ComHelper.SafeRelease((object)currEntry);
                    ComHelper.SafeRelease((object)currUser);
                }

                dynamic accounts = null;
                try
                {
                    accounts = session.Accounts;
                    int count = Convert.ToInt32(accounts.Count);
                    for (int i = 1; i <= count; i++)
                    {
                        dynamic acc = null;
                        try
                        {
                            acc = accounts[i];
                            string accSmtp = Convert.ToString(acc.SmtpAddress) ?? string.Empty;
                            if (!string.IsNullOrWhiteSpace(accSmtp)) resolvedSmtps.Add(accSmtp.Trim());
                        }
                        finally
                        {
                            ComHelper.SafeRelease((object)acc);
                        }
                    }
                }
                catch { }
                finally
                {
                    ComHelper.SafeRelease((object)accounts);
                }

                if (Marshal.IsComObject((object)session) && resolvedSmtps.Count > 0)
                {
                    lock (CacheLock)
                    {
                        _cachedCurrentUserSmtps = resolvedSmtps;
                        _userSmtpCacheExpiryUtc = DateTime.UtcNow.AddMinutes(5);
                    }
                }
                return resolvedSmtps.Contains(senderSmtp);
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)session);
            }
            return false;
        }

        public static string ResolveSenderSmtpAddress(dynamic mail)
        {
            // 1. Local MAPI SMTP properties first (zero Exchange GAL RPC!)
            object paObj = null;
            try
            {
                dynamic pa = mail.PropertyAccessor;
                paObj = pa;
                if (pa != null)
                {
                    foreach (string tag in new[] { PrSenderSmtpAddress, PrSentRepresentingSmtpAddress })
                    {
                        try
                        {
                            string s = Convert.ToString(pa.GetProperty(tag)) ?? string.Empty;
                            if (s.IndexOf('@') > 0) return s.Trim();
                        }
                        catch { }
                    }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease(paObj);
            }

            // 2. Direct SMTP SenderEmailAddress (no GAL call when already SMTP)
            try
            {
                string raw = Convert.ToString(mail.SenderEmailAddress) ?? string.Empty;
                if (raw.IndexOf('@') > 0) return raw.Trim();
            }
            catch { }

            // 3. Fallback to AddressEntry (prefers local PR_SMTP_ADDRESS before Exchange GAL RPC)
            dynamic sender = null;
            try
            {
                sender = mail.Sender;
                string viaEntry = ResolveAddressEntrySmtp(sender);
                if (!string.IsNullOrWhiteSpace(viaEntry)) return viaEntry;
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)sender);
            }
            return string.Empty;
        }

        private static string ResolveAppointmentOrganiser(dynamic appt)
        {
            try
            {
                string name = Convert.ToString(appt.Organizer) ?? string.Empty;
                if (!string.IsNullOrWhiteSpace(name)) return name.Trim();
            }
            catch { }
            dynamic entry = null;
            try
            {
                entry = appt.GetOrganizer();
                if (entry != null)
                {
                    string name = Convert.ToString(entry.Name) ?? string.Empty;
                    if (!string.IsNullOrWhiteSpace(name)) return name.Trim();
                    return ResolveAddressEntrySmtp(entry);
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)entry);
            }
            return string.Empty;
        }

        private static string ResolveAddressEntrySmtp(dynamic entry)
        {
            if (entry == null) return string.Empty;
            try
            {
                // 1. Check direct SMTP Address first (no GAL RPC)
                string addr = Convert.ToString(entry.Address) ?? string.Empty;
                if (addr.IndexOf('@') > 0) return addr.Trim();

                // 2. Read local MAPI PR_SMTP_ADDRESS before calling GetExchangeUser() (avoids synchronous GAL RPC!)
                object paObj = null;
                try
                {
                    dynamic pa = entry.PropertyAccessor;
                    paObj = pa;
                    if (pa != null)
                    {
                        string smtp = Convert.ToString(pa.GetProperty(PrSmtpAddress)) ?? string.Empty;
                        if (smtp.IndexOf('@') > 0) return smtp.Trim();
                    }
                }
                catch { }
                finally
                {
                    ComHelper.SafeRelease(paObj);
                }

                // 3. Last resort for Exchange EX entries without local PR_SMTP_ADDRESS
                string type = Convert.ToString(entry.Type) ?? string.Empty;
                if (string.Equals(type, "EX", StringComparison.OrdinalIgnoreCase))
                {
                    dynamic exUser = null;
                    try
                    {
                        exUser = entry.GetExchangeUser();
                        if (exUser != null)
                        {
                            string smtp = Convert.ToString(exUser.PrimarySmtpAddress) ?? string.Empty;
                            if (!string.IsNullOrWhiteSpace(smtp)) return smtp.Trim();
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
                            string smtp = Convert.ToString(exDl.PrimarySmtpAddress) ?? string.Empty;
                            if (!string.IsNullOrWhiteSpace(smtp)) return smtp.Trim();
                        }
                    }
                    catch { }
                    finally
                    {
                        ComHelper.SafeRelease((object)exDl);
                    }
                }
            }
            catch { }
            return string.Empty;
        }
    }
}
