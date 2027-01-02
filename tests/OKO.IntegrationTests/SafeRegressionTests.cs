using System;
using System.Collections;
using System.Collections.Generic;
using System.Dynamic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Xml.Linq;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Excel;

namespace OKO.IntegrationTests
{
    /// <summary>Fault-injection tests through the actual host adapters, without COM registration or an Office process.</summary>
    internal static class SafeRegressionTests
    {
        private static string _payload;
        private static Assembly _setupAssembly;
        private static readonly Dictionary<string, Assembly> Assemblies = new Dictionary<string, Assembly>();
        private static string _activeFilter;
        private static string _activeHosts = "all";
        private static bool _listOnly;
        private static int _matchedCount;

        public static int Run(
            string setup,
            bool directOffice = false,
            string hosts = "all",
            string filter = null,
            bool listOnly = false,
            string repoRoot = null,
            string configuration = "Release")
        {
            _activeFilter = filter;
            _activeHosts = string.IsNullOrWhiteSpace(hosts) ? "all" : hosts.ToLowerInvariant();
            _listOnly = listOnly;
            _matchedCount = 0;

            string work = Path.Combine(Path.GetTempPath(), "OKO_Safe_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(work);
            _payload = Path.Combine(work, "payload"); Directory.CreateDirectory(_payload);
            string previousData = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            string previousHeadless = Environment.GetEnvironmentVariable("OKO_HEADLESS");
            string previousProfile = Environment.GetEnvironmentVariable("OKO_PROFILE_PATH");
            Environment.SetEnvironmentVariable("OKO_DATA_DIR", Path.Combine(work, "data"));
            Environment.SetEnvironmentVariable("OKO_HEADLESS", "1");
            Environment.SetEnvironmentVariable("OKO_PROFILE_PATH", Path.Combine(work, "missing.ini"));
            Directory.CreateDirectory(Path.Combine(work, "data"));
            File.WriteAllText(Path.Combine(work, "data", "OfficeProfile.ini"), "Schema=1\nApprovalBccPlaceholder=do-not-send-test");
            var ctx = new IntegrationContext { WorkDir = work, DisposableInstallDir = _payload, DirectOffice = directOffice };
            try
            {
                Assembly setupAssembly = null;
                if (!listOnly)
                {
                    bool useBuildOutputs = !string.IsNullOrWhiteSpace(repoRoot) && Directory.Exists(repoRoot);
                    if (useBuildOutputs)
                    {
                        string cfg = string.IsNullOrWhiteSpace(configuration) ? "Release" : configuration;
                        foreach (string proj in new[] { "OKO.Core", "OKO.ComInterop", "OKO.Excel", "OKO.Word", "OKO.PowerPoint", "OKO.Outlook" })
                        {
                            string srcDll = Path.Combine(repoRoot, "src", proj, "bin", cfg, proj + ".dll");
                            if (!File.Exists(srcDll)) throw new FileNotFoundException("Build output missing: " + srcDll, srcDll);
                            File.Copy(srcDll, Path.Combine(_payload, proj + ".dll"), overwrite: true);
                        }
                        if (!string.IsNullOrWhiteSpace(setup) && File.Exists(setup))
                        {
                            setupAssembly = Assembly.Load(File.ReadAllBytes(setup));
                        }
                    }
                    else
                    {
                        setupAssembly = Assembly.Load(File.ReadAllBytes(setup));
                        using (Stream stream = setupAssembly.GetManifestResourceStream("OKO.Setup.Payload.zip"))
                        using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
                        {
                            foreach (var entry in zip.Entries)
                            {
                                if (entry.Name != entry.FullName) throw new IOException("Unexpected nested payload path.");
                                using (Stream input = entry.Open())
                                using (Stream output = File.Create(Path.Combine(_payload, entry.Name))) input.CopyTo(output);
                            }
                        }
                    }
                    _setupAssembly = setupAssembly;
                    foreach (string host in new[] { "Excel", "Word", "PowerPoint", "Outlook" })
                        Assemblies[host] = Assembly.Load(File.ReadAllBytes(Path.Combine(_payload, "OKO." + host + ".dll")));
                }
                Check(ctx, "Setup", "D1 Office process names guarded", () => { Require(Program.IsOfficeProcessName("WINWORD") && !Program.IsOfficeProcessName("test")); });
                Check(ctx, "Excel", "Compact Home controls reuse full-tab actions, native gallery remains, and custom tab appends by default", ExcelHomeRibbon);
                Check(ctx, "Setup", "Setup ImportProfile validates JSON, saves cleanly, protects existing profile on error, and resets", () => SetupProfileImport(setupAssembly));
                Check(ctx, "Setup", "Setup time zone option persists system/pinned/label settings, migrates legacy user data, and drives Excel/Outlook labels", () => SetupTimeZoneAndLegacyMigration(setupAssembly));
                Check(ctx, "Excel", "D2 failed replacement restored through real name adapter", NameRollback);
                Check(ctx, "Excel", "D5 backup persistence failure prevents every style write", BackupFailure);
                Check(ctx, "Excel", "D5 underline changes alter the Quick Style signature", UnderlineSignature);
                Check(ctx, "Excel", "D5 Title and Heading 1 Quick Styles enable IncludePatterns for dark fill", QuickStyleTitleAndHeading1EnableFill);
                Check(ctx, "Excel", "D5 failed reset retains recovery metadata", ResetFailure);
                Check(ctx, "Excel", "D6 Show Names reads safe calculated value and blocks untrusted WEBSERVICE/XLM evaluation", NameValue);
                Check(ctx, "Security", "Wave 1 security gates block production InvokeCommand/OKO_HEADLESS backdoors, DTDs, and XML 1.0 control-char Ribbon poisoning", Wave1SecurityHardening);
                Check(ctx, "Lifecycle", "Wave 4 atomic store lock safety, installer host/JSON validation, journal commit cleanup, and AfterStartup add-in lifecycle", () => Wave4LifecycleAndInstallerHardening(setupAssembly));
                Check(ctx, "Excel", "Finance Silent registers Ctrl+1 formats with zero styles/palette changes and prompts on first OKO Formats click", ExcelFinanceSilentAndFirstClickPrompt);
                Check(ctx, "Excel", "Remembered OKO Formats setup preference persists across sessions and resets cleanly", ExcelFinancePromptRememberAndReset);
                Check(ctx, "Excel", "Insert model styles overwrites 15 built-ins (with restore backup), installs 27 _* styles without fresh-workbook prompts, and migrates/deletes legacy A_* styles", ExcelModelStylesOverwriteBuiltInsAndMigrateLegacyStyles);
                Check(ctx, "Excel", "Selection changes reset OKO Formats click toggles, refresh Home/OKO labels, and COM event sinks expose IDispatch", ExcelSelectionChangeResetsTogglesAndComSinksExposeIDispatch);
                Check(ctx, "Excel", "Copy sheet and cell reference supports single-quotes toggle, multi-area selections, and grouped sheets while keeping formula/link single-area", ExcelCopyReferenceQuoteToggleAndMultiAreaMultiSheet);
                Check(ctx, "Excel", "OKO XL audit, formula map, dependency graph, tracer, Open XML compare, tab visibility, and comment ref paste work end-to-end", OkoXlAuditVisualisationCompareAndCommentRefPasteWorkEndToEnd);
                Check(ctx, "Excel", "OKO XL security hardening: Edit Mode abort, UNC block, jump folder isolation, close cache eviction, clipboard/cell sanitization, and populated zero-clip UI layout", OkoXlHardeningLiveEditModeJumpIsolationAndZeroUiClipping);
                Check(ctx, "Excel", "OKO LAMBDA tab, Install Name dropdown, active-workbook capture, Function Panel insertion, and Okely Tax Review pack workflow work end-to-end", OkoLambdaTabSidePaneAndExtensionPacksWorkEndToEnd);
                Check(ctx, "Word", "Template-free Copy/Paste Table Format works across Word, Outlook, and PowerPoint with custom Total Row, First Column, toolbar presets, and per-program defaults", CrossHostTableFormatCopyPastePresetsAndPerHostDefaults);
                Check(ctx, "AllHosts", "One-shot Cell Fill and Cell Fill + Text auto-painter works across Excel, Word, PowerPoint, and Outlook with COM sink IDispatch and draft/window guards", CellColorPainterWorksAcrossAllFourOfficeAppsAndComSinksExposeIDispatch);
                Check(ctx, "Word", "D8 Clean Table stays in the selected story", CleanWordStory);
                Check(ctx, "Word", "D8 Convert stays in a header and protects fields", ConvertWordStory);
                Check(ctx, "Word", "D9 changing horizontal alignment starts at Top", WordAlignment);
                Check(ctx, "PowerPoint", "D10 legacy bullet update uses selected character offset", PowerPointBulletOffset);
                Check(ctx, "Outlook", "D11 configured guard reaches Outlook controller", ApprovalGuard);
                Check(ctx, "Outlook", "D12 failed inline pop-out aborts before Save or SaveAs", InlineFailure);
                Check(ctx, "Outlook", "D12 detached MSG verification checks text and attachments, then closes", DetachedDraftVerification);
                Check(ctx, "Outlook", "Case A unsaved compose with apparent Outbox parent works across formatting, Approval, and exports without Save/Move/Send", CaseA_UnsavedComposeWorksWithoutSaveMoveSend);
                Check(ctx, "Outlook", "Case B same item after saving to Drafts and existing saved drafts continue to work", CaseB_SavedToDraftsAndExistingDraftsWork);
                Check(ctx, "Outlook", "Case C persisted Outbox items (default, shared store, localised name, open Inspector) remain blocked", CaseC_PersistedOutboxItemsRemainBlocked);
                Check(ctx, "Outlook", "Case D Submitted=True remains blocked for both empty and populated EntryID", CaseD_SubmittedTrueRemainsBlocked);
                Check(ctx, "Outlook", "Case E unreadable or conflicting submission, identity, folder, or editor state never gains exception", CaseE_UnreadableOrConflictingStateFailsClosed);
                Check(ctx, "Outlook", "Case F wrong window, non-mail, sent/plain-text editing restrictions, and read-only exports preserved", CaseF_WrongWindowNonMailRestrictionsAndReadOnlyExports);
                Check(ctx, "Outlook", "Case G Explorer Outbox folder guard blocks without accessing Selection or ActiveInlineResponse", CaseG_ExplorerOutboxNeverTouchesSelectionOrInline);
                Check(ctx, "Outlook", "Case H state change between initial validation and mutation/export stops safely", CaseH_StateChangeBeforeMutationOrExportStopsSafely);
                Check(ctx, "Outlook", "Custom .txt and .md prompt loading via OutlookController updates tooltip, exports, and resets cleanly to defaults", OutlookCustomPromptImportAndReset);
                Check(ctx, "Outlook", "Approval removes current Outlook user from proposed Cc on received mail", ApprovalRemovesCurrentUserFromCc);
                Check(ctx, "Outlook", "Safe Reply All preserves To/Cc recipients, adds non-send Bcc guard, discards on failure, and blocks drafts/Outbox", SafeReplyAllPreservesRecipientsAndAddsBccGuard);
                Check(ctx, "Outlook", "Paste & Format (Overwrite) replaces selections, formats exact pasted range, preserves blank-line PasteFormat, and enforces guards", PasteFormatOverwriteReplacesSelectionFormatsInsertedRangeAndRespectsGuards);
                Check(ctx, "Outlook", "Clear Taskbar Badge runs statelessly on demand with zero background hooks, tray icons, settings changes, or mailbox access", OutlookClearTaskbarBadgeIsStatelessAndNeverTouchesMailbox);
                Check(ctx, "Outlook", "Prompt MSG writer enforces UTF-8, flushes detached copy before SaveAs, verifies read-back, and deletes corrupt exports", PromptMsgWriterSyncsUtf8SavesDetachedCopyAndVerifiesReadBack);
                Check(ctx, "Outlook", "Session export folder uses Windows IFileOpenDialog folder picker, opens at current folder, preserves cancel, and supports Reset to Downloads", OutlookSaveFolderUsesModernWindowsFolderPickerAndPreservesCancelAndReset);
                Check(ctx, "AllHosts", "In-Ribbon OKO Settings controls, live Brand Profile import/reset, and Time Zone reload invalidate Ribbons across all 4 Office apps", OkoSettingsRibbonControlsAndLiveReloadWorkAcrossAllFourHosts);
                Check(ctx, "Portable", "Portable ZIP ships hardened x64/x86 native COM shims with embedded TypeLibs, exact PE exports, and live in-process COM activation", () => PortableZipContainsValidNativeComShimsWithTypeLibsAndLiveComActivation(setup));
                Check(ctx, "AllHosts", "Word, PowerPoint, and Classic Outlook expose 1st L / Rest R and 1st L / Rest R / Last L with bracket-negative spacing", CrossHostTableColumnAlignmentAndBracketSpacing);
                Check(ctx, "Security", "Wave 1 hardening: Setup CLI rejects unknown flags, clipboard sanitizes formula triggers, and Outlook Bcc guard upgrades legacy donotsend and aborts if Resolve() succeeds", () => Wave1CliClipboardAndBccResolveHardening(setup));
                UiPrompts.ClearLastNotification();
                if (listOnly)
                {
                    Console.WriteLine($"OKO.IntegrationTests: {_matchedCount} matching safe regression(s).");
                    return _matchedCount > 0 || string.IsNullOrEmpty(filter) ? 0 : 2;
                }
                if (_matchedCount == 0 && (!string.IsNullOrEmpty(filter) || _activeHosts != "all"))
                {
                    Console.Error.WriteLine($"ERROR: No safe regression tests matched filter='{filter ?? ""}' hosts='{_activeHosts}'.");
                    return 2;
                }
                if (directOffice)
                {
                    if (hosts == "all" || hosts.Contains("excel")) ExcelIntegrationTests.Run(ctx);
                    if (hosts == "all" || hosts.Contains("word")) WordIntegrationTests.Run(ctx);
                    if (hosts == "all" || hosts.Contains("powerpoint")) PowerPointIntegrationTests.Run(ctx);
                    if (hosts == "all" || hosts.Contains("outlook"))
                    {
                        object outlook = Activator.CreateInstance(TypeFor("Outlook", "OutlookAddIn"));
                        Call(typeof(OutlookIntegrationTests), "RunWordEditorDraftFormatterVerification", ctx, outlook.GetType(), outlook);
                        ctx.Skip("Outlook", "Live Exchange/MAPI operations", "A disposable mailbox profile is required; the active mailbox was not opened.");
                    }
                }
            }
            catch (Exception ex) { ctx.Fail("Safe", "Package or adapter setup", ex.ToString()); }
            finally
            {
                UiPrompts.AutomationHook = null;
                ctx.DisconnectDirectAddIns();
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", previousData);
                Environment.SetEnvironmentVariable("OKO_HEADLESS", previousHeadless);
                Environment.SetEnvironmentVariable("OKO_PROFILE_PATH", previousProfile);
                try { Directory.Delete(work, true); } catch { }
            }
            Console.WriteLine($"Integration regressions: {ctx.Passed} passed, {ctx.Failed} failed, {ctx.Skipped} skipped. No add-ins registered; " +
                (directOffice ? "disposable Office documents used; active mailbox not opened." : "no Office or mailbox session started."));
            return ctx.Failed == 0 ? 0 : 1;
        }

        private static Type TypeFor(string host, string name) => Assemblies[host].GetType("OKO." + host + "." + name, true);
        private static object Create(string host, string name, params object[] args) => Activator.CreateInstance(TypeFor(host, name), args);
        private static object Call(object target, string name, params object[] args)
        {
            Type type = target as Type ?? target.GetType();
            return type.GetMethod(name, BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Static | BindingFlags.Instance).Invoke(target is Type ? null : target, args);
        }
        private static void Require(bool value) { if (!value) throw new InvalidOperationException("Regression assertion failed."); }
        private static void Require(bool value, string message) { if (!value) throw new InvalidOperationException(message ?? "Regression assertion failed."); }
        private static bool MatchesHostAndFilter(string host, string name)
        {
            if (_activeHosts != "all")
            {
                string h = (host ?? string.Empty).ToLowerInvariant();
                if (h != "allhosts" && _activeHosts.IndexOf(h, StringComparison.OrdinalIgnoreCase) < 0)
                {
                    return false;
                }
            }
            if (!string.IsNullOrWhiteSpace(_activeFilter))
            {
                string combined = "[" + host + "] " + name;
                if (combined.IndexOf(_activeFilter, StringComparison.OrdinalIgnoreCase) < 0)
                {
                    return false;
                }
            }
            return true;
        }

        private static void Check(IntegrationContext ctx, string host, string name, Action action)
        {
            if (!MatchesHostAndFilter(host, name)) return;
            _matchedCount++;
            if (_listOnly)
            {
                Console.WriteLine($"[{host}] {name}");
                return;
            }
            try
            {
                if (_setupAssembly == null && (string.Equals(host, "Setup", StringComparison.OrdinalIgnoreCase) || string.Equals(host, "Portable", StringComparison.OrdinalIgnoreCase) || string.Equals(host, "Lifecycle", StringComparison.OrdinalIgnoreCase)))
                {
                    ctx.Skip(host, name, "Requires OKOSetup.exe (omit -UseBuildOutputs or run full build).");
                    return;
                }
                UiPrompts.ClearLastNotification();
                action();
                ctx.Pass(host, name);
            }
            catch (Exception ex) { ctx.Fail(host, name, (ex.InnerException ?? ex).ToString()); }
        }

        private static void ExcelHomeRibbon()
        {
            object addIn = Create("Excel", "ExcelAddIn");
            string xml = (string)Call(addIn, "GetRibbonXml");
            IntegrationContext.ValidateRibbonXml(xml);
            XNamespace ns = "http://schemas.microsoft.com/office/2009/07/customui";
            var doc = XDocument.Parse(xml);
            var tabs = doc.Descendants(ns + "tab").ToList();
            var home = tabs.Single(t => (string)t.Attribute("idMso") == "TabHome");
            var full = tabs.Single(t => (string)t.Attribute("id") == "okoExcelTab");
            Require(!full.Attributes().Any(a => a.Name.LocalName.StartsWith("insert", StringComparison.Ordinal)));
            Require(full.Descendants().Any(e => (string)e.Attribute("idMso") == "CellStylesGallery"));

            var homeGroups = home.Elements(ns + "group").ToList();
            var homeFormats = homeGroups.Single(g => (string)g.Attribute("id") == "okoHomeFormats");
            var homeColors = homeGroups.Single(g => (string)g.Attribute("id") == "okoHomeColors");
            var homeTools = homeGroups.Single(g => (string)g.Attribute("id") == "okoHomeTools");
            Require((string)homeFormats.Attribute("insertAfterMso") == "GroupNumber");
            Require((string)homeColors.Attribute("insertAfterMso") == "GroupStyles");
            Require(homeTools.Attribute("insertAfterMso") == null && homeGroups.IndexOf(homeTools) > homeGroups.IndexOf(homeColors));
            // Date and Currency moved off Home direct face (kept in Home -> More and full OKO tab); Percent sits on both Home and OKO tab faces
            Require(!homeFormats.Elements(ns + "button").Any(e => (string)e.Attribute("tag") == "DateFormat"));
            Require(homeFormats.Descendants(ns + "button").Any(e => (string)e.Attribute("tag") == "DateFormat"));
            Require(!homeFormats.Elements(ns + "button").Any(e => (string)e.Attribute("tag") == "Currency"));
            Require(homeFormats.Descendants(ns + "button").Any(e => (string)e.Attribute("tag") == "Currency"));
            Require(homeFormats.Elements(ns + "button").Any(e => (string)e.Attribute("id") == "homePercent" && (string)e.Attribute("tag") == "Percent" && (string)e.Attribute("getLabel") == "GetPercentLabel"));
            Require(full.Elements(ns + "group").Single(g => (string)g.Attribute("id") == "grpFormats").Elements(ns + "button").Any(e => (string)e.Attribute("id") == "btnPercent" && (string)e.Attribute("tag") == "Percent" && (string)e.Attribute("getLabel") == "GetPercentLabel"));
            Require(full.Elements(ns + "group").Single(g => (string)g.Attribute("id") == "grpFormats").Elements(ns + "button").Any(e => (string)e.Attribute("id") == "btnCurrency" && (string)e.Attribute("tag") == "Currency"));

            var lambdaTab = tabs.Single(t => (string)t.Attribute("id") == "okoLambdaTab");
            Require((string)lambdaTab.Attribute("label") == "OKO LAMBDA" &&
                (string)lambdaTab.Attribute("keytip") == "OL" &&
                (string)lambdaTab.Attribute("getVisible") == "GetOkoLambdaTabVisible" &&
                !lambdaTab.Attributes().Any(a => a.Name.LocalName.StartsWith("insert", StringComparison.Ordinal)));
            Require(!full.Elements(ns + "group").Any(g => (string)g.Attribute("id") == "grpLambda"));
            var lambdaGroupIds = lambdaTab.Elements(ns + "group").Select(g => (string)g.Attribute("id")).ToList();
            Require(lambdaGroupIds.SequenceEqual(new[] { "grpLambdaInsert", "grpLambdaInstall", "grpLambdaPacks", "grpLambdaManage" }));
            Require(lambdaTab.Descendants(ns + "button").Any(b => (string)b.Attribute("id") == "btnLambdaFunctionPanel" && (string)b.Attribute("tag") == "ToggleFunctionPanel"));
            Require(lambdaTab.Descendants(ns + "dynamicMenu").Any(m => (string)m.Attribute("id") == "mnuLambdaInstallCatalog" && (string)m.Attribute("getContent") == "GetLambdaInstallMenuContent" && (string)m.Attribute("invalidateContentOnDrop") == "true"));
            Require(lambdaTab.Descendants(ns + "button").Any(b => (string)b.Attribute("id") == "btnAddNameFromWorkbook" && (string)b.Attribute("tag") == "AddNameFromWorkbook"));
            Require(lambdaTab.Descendants(ns + "dynamicMenu").Any(m => (string)m.Attribute("id") == "mnuLambdaPacks" && (string)m.Attribute("getContent") == "GetLambdaPacksMenuContent" && (string)m.Attribute("invalidateContentOnDrop") == "true"));

            var fullAndLambdaButtons = full.Descendants(ns + "button").Concat(lambdaTab.Descendants(ns + "button")).ToList();
            foreach (string tag in new[] { "ScaleThousands", "ScaleMillions", "Unscaled", "Decimals", "Negatives", "Percent", "Flags", "ColorScale", "ClearAll", "AddNames", "LoadFinanceStyles", "LoadFinanceSilent", "PrepareAndSave", "Gridlines", "Inspect" })
            {
                // Require a small direct button, rather than a duplicate hidden inside More.
                var compact = home.Elements(ns + "group").Elements(ns + "button").Single(e => (string)e.Attribute("tag") == tag);
                var original = fullAndLambdaButtons.First(e => (string)e.Attribute("tag") == tag);
                foreach (string attribute in new[] { "onAction", "getEnabled" })
                    Require((string)compact.Attribute(attribute) == (string)original.Attribute(attribute));
                Require((string)compact.Attribute("size") != "large");
            }
            var homeToolTags = homeTools.Elements(ns + "button").Select(b => (string)b.Attribute("tag")).ToList();
            Require(homeToolTags.SequenceEqual(new[] { "Flags", "ColorScale", "ClearAll", "AddNames", "LoadFinanceStyles", "LoadFinanceSilent", "PrepareAndSave", "Gridlines", "Inspect" }));
            Require((string)homeTools.Elements(ns + "button").Single(b => (string)b.Attribute("tag") == "LoadFinanceStyles").Attribute("label") == "Finance Styles");
            Require((string)homeTools.Elements(ns + "button").Single(b => (string)b.Attribute("tag") == "LoadFinanceSilent").Attribute("label") == "Finance Silent");
            Require(!doc.Descendants().Any(e => (string)e.Attribute("tag") == "TaxReview"));

            // Full OKO tab layout checks:
            // Compact Model Styles (Cell Styles large first, then Finance Formats menu, Insert model styles, Style Options);
            // expanded 5x3 Model Roles face + Other roles; and 9 context menus with CopySheetRef + CopyRefAndLink
            var modelStylesGrp = full.Elements(ns + "group").Single(g => (string)g.Attribute("id") == "grpModelStyles");
            var toolsGrp = full.Elements(ns + "group").Single(g => (string)g.Attribute("id") == "grpTools");
            var headingsGrp = full.Elements(ns + "group").Single(g => (string)g.Attribute("id") == "grpHeadings");
            var rolesGrp = full.Elements(ns + "group").Single(g => (string)g.Attribute("id") == "grpModelRoles");
            var modelStyleItems = modelStylesGrp.Elements().ToList();
            Require(modelStyleItems.Count == 4 &&
                (string)modelStyleItems[0].Attribute("idMso") == "CellStylesGallery" &&
                (string)modelStyleItems[0].Attribute("size") == "large" &&
                modelStyleItems[1].Name == ns + "menu" &&
                (string)modelStyleItems[1].Attribute("id") == "mnuFinanceFormats" &&
                (string)modelStyleItems[1].Attribute("label") == "Finance Formats" &&
                (string)modelStyleItems[1].Attribute("size") != "large" &&
                (string)modelStyleItems[2].Attribute("id") == "btnLoadModelStyles" &&
                (string)modelStyleItems[2].Attribute("label") == "Insert model styles" &&
                (string)modelStyleItems[2].Attribute("size") != "large" &&
                (string)modelStyleItems[3].Attribute("id") == "mnuStyleOptions" &&
                (string)modelStyleItems[3].Attribute("size") != "large");
            var financeMenu = (XElement)modelStyleItems[1];
            Require(financeMenu.Elements(ns + "button").Any(b => (string)b.Attribute("tag") == "LoadFinanceSilent"));
            Require(financeMenu.Elements(ns + "button").Any(b => (string)b.Attribute("tag") == "LoadFinanceStyles"));
            Require(financeMenu.Elements(ns + "button").Any(b => (string)b.Attribute("tag") == "ResetFinanceFormatPrompt"));
            var styleOpts = (XElement)modelStyleItems[3];
            Require(!toolsGrp.Elements(ns + "button").Any(b => (string)b.Attribute("id") == "btnFinanceStyles"));
            Require(!toolsGrp.Descendants().Any(e => (string)e.Attribute("id") == "btnBuildIndicator"));
            Require(toolsGrp.Elements(ns + "button").Any(b => (string)b.Attribute("id") == "btnBuildInfo"));
            Require(headingsGrp.Attribute("getVisible") == null && rolesGrp.Attribute("getVisible") == null);
            Require(!styleOpts.Descendants().Any(e => (string)e.Attribute("id") == "tglShowSeparateShortcuts" || (string)e.Attribute("id") == "btnLoadUnprefixed"));
            Require(styleOpts.Elements(ns + "button").Any(b => (string)b.Attribute("tag") == "ApplyProfileQuickStyles"));
            Require(styleOpts.Elements(ns + "button").Any(b => (string)b.Attribute("tag") == "ResetProfileQuickStyles"));

            var faceRoleTags = rolesGrp.Elements(ns + "button").Select(b => (string)b.Attribute("tag")).ToList();
            string[] expectedFaceRoles = { "Input", "Output", "Calculation", "LinkSame", "LinkSheet", "LinkBook", "CheckCell", "Note", "Explanatory", "Normal", "Total", "Good", "Neutral", "Bad" };
            Require(faceRoleTags.SequenceEqual(expectedFaceRoles));
            var otherRolesMenu = rolesGrp.Elements(ns + "menu").Single(m => (string)m.Attribute("id") == "mnuOtherModelRoles");
            var otherRoleTags = otherRolesMenu.Elements(ns + "button").Select(b => (string)b.Attribute("tag")).ToList();
            string[] expectedOtherRoles = { "Import", "Export", "Source", "Units", "Sensitivity", "Subtotal", "CloseBal", "WIP" };
            Require(otherRoleTags.SequenceEqual(expectedOtherRoles));

            var alignGrp = full.Elements(ns + "group").Single(g => (string)g.Attribute("id") == "grpAlignment");
            Require(alignGrp.Elements().Count() == 6 && !doc.Descendants().Any(e => (string)e.Attribute("id") == "btnWrapText" || (string)e.Attribute("id") == "homeWrapText"));
            Require(toolsGrp.Elements().Count() == 9 && !doc.Descendants().Any(e => (string)e.Attribute("tag") == "FirstSheet"));

            var contextMenus = doc.Descendants(ns + "contextMenu").ToList();
            Require(contextMenus.Count == 9);
            foreach (var cm in contextMenus)
            {
                var cmButtons = cm.Elements(ns + "button").ToList();
                Require(cmButtons.Count == 3 &&
                    (string)cmButtons[0].Attribute("tag") == "CopySheetRef" &&
                    (string)cmButtons[0].Attribute("label") == "Copy sheet and cell reference" &&
                    (string)cmButtons[1].Attribute("tag") == "CopyRefAndLink" &&
                    (string)cmButtons[1].Attribute("label") == "Copy sheet and cell reference && link" &&
                    (string)cmButtons[2].Attribute("tag") == "PasteRefToComment" &&
                    (string)cmButtons[2].Attribute("label") == "Paste reference && link to comment");
            }
            var advMenu = toolsGrp.Elements(ns + "menu").Single(m => (string)m.Attribute("id") == "mnuAdvanced");
            Require(advMenu.Elements(ns + "button").Any(b => (string)b.Attribute("tag") == "CopyRefAndLink"));
            Require(advMenu.Elements(ns + "button").Any(b => (string)b.Attribute("tag") == "CopySheetRef"));
            Require(advMenu.Elements(ns + "button").Any(b => (string)b.Attribute("tag") == "CopyFormulaRef"));
            Require(advMenu.Elements(ns + "button").Any(b => (string)b.Attribute("tag") == "PasteRefToComment"));
            Require(advMenu.Elements(ns + "toggleButton").Any(t =>
                (string)t.Attribute("id") == "tglQuoteSheetRef" &&
                (string)t.Attribute("getPressed") == "GetQuoteSheetRefPressed" &&
                (string)t.Attribute("onAction") == "OnQuoteSheetRefToggle"));
            Require(advMenu.Elements(ns + "toggleButton").Any(t =>
                (string)t.Attribute("id") == "tglShowOkoLambdaTab" &&
                (string)t.Attribute("getPressed") == "GetShowOkoLambdaTabPressed" &&
                (string)t.Attribute("onAction") == "OnShowOkoLambdaTabToggle"));
            Require(advMenu.Elements(ns + "toggleButton").Any(t =>
                (string)t.Attribute("id") == "tglShowOkoXlTab" &&
                (string)t.Attribute("getPressed") == "GetShowOkoXlTabPressed" &&
                (string)t.Attribute("onAction") == "OnShowOkoXlTabToggle"));

            // Dedicated OKO XL second tab checks (appended, zero insert* attributes, 5 groups, Excel-native imageMso icons, getEnabled gates)
            var xlTab = tabs.Single(t => (string)t.Attribute("id") == "okoXlTab");
            Require((string)xlTab.Attribute("label") == "OKO XL" &&
                (string)xlTab.Attribute("keytip") == "OX" &&
                (string)xlTab.Attribute("getVisible") == "GetOkoXlTabVisible" &&
                !xlTab.Attributes().Any(a => a.Name.LocalName.StartsWith("insert", StringComparison.Ordinal)));
            var xlGroupIds = xlTab.Elements(ns + "group").Select(g => (string)g.Attribute("id")).ToList();
            Require(xlGroupIds.SequenceEqual(new[] { "grpXlCheck", "grpXlVisualise", "grpXlTrace", "grpXlCompare", "grpXlReports" }));
            Require(xlTab.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "PasteRefToComment"));
            // Guard against invalid/Word-only imageMso IDs on okoXlTab
            foreach (string badMso in new[] { "FormulaErrorChecking", "ReviewCompareTwoVersions", "ReviewTrackChanges", "ReviewAcceptChange" })
            {
                Require(!xlTab.Descendants().Any(e => (string)e.Attribute("imageMso") == badMso));
            }
            Require((string)xlTab.Descendants(ns + "button").Single(b => (string)b.Attribute("id") == "btnXlCircular").Attribute("imageMso") == "ErrorChecking");
            Require((string)xlTab.Descendants(ns + "button").Single(b => (string)b.Attribute("id") == "btnXlCompare").Attribute("imageMso") == "ViewSideBySide");
            Require((string)xlTab.Descendants(ns + "button").Single(b => (string)b.Attribute("id") == "btnXlHygiene").Attribute("imageMso") == "FileDocumentInspect");
            Require(xlTab.Descendants(ns + "button").Count(b => (string)b.Attribute("getEnabled") == "GetOkoXlWorkbookActionEnabled") == 12);
            Require(xlTab.Descendants(ns + "button").Single(b => (string)b.Attribute("id") == "btnXlCompare").Attribute("getEnabled") == null);
            Require((string)xlTab.Descendants(ns + "button").Single(b => (string)b.Attribute("id") == "btnXlOpenWorkbench").Attribute("label") == "Audit Side Pane");

            var ids = doc.Descendants().Attributes("id").Select(a => a.Value).ToList();
            Require(ids.Count == ids.Distinct(StringComparer.Ordinal).Count());
            Require(!xml.Contains("FullRightClick"));

            // Verify disabled Build indicators are absent across Word, PowerPoint, and Outlook ribbons,
            // Approval is broken out in Reading and Explorer (and omitted from Compose drafting),
            // Load Prompts appears on OKO tabs + Compose Message tab (NOT Explorer Home tab),
            // and Save Email uses a compact 3-row small stack across all mail surfaces.
            string wordXml = (string)Call(Create("Word", "WordAddIn"), "GetRibbonXml");
            string pptXml = (string)Call(Create("PowerPoint", "PowerPointAddIn"), "GetRibbonXml");
            object olAddIn = Create("Outlook", "OutlookAddIn");
            string olExpXml = (string)Call(olAddIn, "GetCustomUI", "Microsoft.Outlook.Explorer");
            string olCmpXml = (string)Call(olAddIn, "GetCustomUI", "Microsoft.Outlook.Mail.Compose");
            string olReadXml = (string)Call(olAddIn, "GetCustomUI", "Microsoft.Outlook.Mail.Read");
            Require(!wordXml.Contains("GetBuildIndicatorLabel") && wordXml.Contains("tag=\"BuildInfo\""));
            Require(!pptXml.Contains("GetBuildIndicatorLabel") && pptXml.Contains("tag=\"BuildInfo\""));
            Require(!olCmpXml.Contains("GetBuildIndicatorLabel") && olCmpXml.Contains("tag=\"BuildInfo\""));

            // Verify legacy CopyTable/PasteTable buttons are replaced by top-level ApplyDefaultTable, SetDefaultTable, CopyTableFormat, PasteTableFormat, and dynamic Table Presets menus across Word, PowerPoint, and Outlook
            foreach (string hostXml in new[] { wordXml, pptXml, olCmpXml, olExpXml })
            {
                var hDoc = XDocument.Parse(hostXml);
                Require(!hDoc.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "CopyTable" || (string)b.Attribute("tag") == "PasteTable"));
                var applyDefBtn = hDoc.Descendants(ns + "button").FirstOrDefault(b => (string)b.Attribute("tag") == "ApplyDefaultTable");
                Require(applyDefBtn != null && (string)applyDefBtn.Attribute("getSupertip") == "GetApplyDefaultTableSupertip");
                if (hostXml != olExpXml) Require((string)applyDefBtn.Attribute("size") == "large");
                Require(hDoc.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "CopyTableFormat"));
                Require(hDoc.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "PasteTableFormat"));
                Require(hDoc.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "SetDefaultTable"));
                var dynMenus = hDoc.Descendants(ns + "dynamicMenu").Where(m => (string)m.Attribute("getContent") == "GetTablePresetsMenuXml").ToList();
                Require(dynMenus.Count == 1 && (string)dynMenus[0].Attribute("invalidateContentOnDrop") == "true");
            }

            foreach (string olXml in new[] { olExpXml, olCmpXml, olReadXml })
            {
                IntegrationContext.ValidateRibbonXml(olXml);
                Require(!olXml.Contains("MailForward"));
                var olDoc = XDocument.Parse(olXml);
                var saveBtns = olDoc.Descendants(ns + "button").Where(b =>
                    (string)b.Attribute("tag") == "SaveEmail" ||
                    (string)b.Attribute("tag") == "SaveEmailSubject" ||
                    (string)b.Attribute("tag") == "SaveFolder").ToList();
                Require(saveBtns.Count == 6 && saveBtns.All(b => (string)b.Attribute("size") != "large"));
            }

            // Explorer: Approval + Safe Reply All stacked compactly in Approval group on both TabMail and OKO; Load Prompts ONLY on OKO tab (not TabMail Home)
            var expDoc = XDocument.Parse(olExpXml);
            var expHomeTab = expDoc.Descendants(ns + "tab").Single(t => (string)t.Attribute("idMso") == "TabMail");
            var expOkoTab = expDoc.Descendants(ns + "tab").Single(t => (string)t.Attribute("id") == "okoOlExplorerTab");
            var expApprovals = expDoc.Descendants(ns + "button").Where(b => (string)b.Attribute("tag") == "Approval").ToList();
            Require(expApprovals.Count == 2 && expApprovals.All(b =>
            {
                var btns = b.Parent.Elements(ns + "button").ToList();
                return btns.Count == 2 &&
                    (string)btns[0].Attribute("tag") == "Approval" &&
                    (string)btns[0].Attribute("size") != "large" &&
                    (string)btns[1].Attribute("tag") == "SafeReplyAll" &&
                    (string)btns[1].Attribute("label") == "Safe Reply All" &&
                    (string)btns[1].Attribute("imageMso") == "ReplyAll" &&
                    (string)btns[1].Attribute("size") != "large" &&
                    ((string)b.Parent.Attribute("label") ?? "").IndexOf("Prompt", StringComparison.OrdinalIgnoreCase) < 0;
            }));
            Require(!expHomeTab.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "ManagePrompts"));
            Require(expOkoTab.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "ManagePrompts"));
            // Stateless Clear Taskbar Badge lives ONLY on Explorer OKO tab (zero tray/badge override checkbox; absent from Home, Compose, Reading)
            Require(!expHomeTab.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "ClearTaskbarBadge" || (string)b.Attribute("tag") == "ClearMailAlert"));
            Require(expOkoTab.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "ClearTaskbarBadge" && (string)b.Attribute("label") == "Clear Taskbar Badge" && (string)b.Attribute("size") == "large"));
            Require(!expDoc.Descendants(ns + "checkBox").Any(c => (string)c.Attribute("id") == "chkExpManageMailAlert"));
            var expInlineOverwrite = expOkoTab.Descendants(ns + "button").Single(b => (string)b.Attribute("tag") == "PasteFormatOverwrite");
            Require((string)expInlineOverwrite.Attribute("label") == "Paste Overwrite" &&
                (string)expInlineOverwrite.Attribute("screentip") == "Paste & Format (Overwrite)" &&
                (string)expInlineOverwrite.Attribute("imageMso") == "PasteSpecial" &&
                (string)expInlineOverwrite.Attribute("getEnabled") == "GetInlineEditorEnabled" &&
                (string)expInlineOverwrite.Parent.Attribute("id") == "grpExpInlineFmt");

            // Compose (Drafting): NO Approval or Safe Reply All button; Paste Overwrite in BOTH Draft Formatting groups; Load Prompts on BOTH tabs
            var cmpDoc = XDocument.Parse(olCmpXml);
            var cmpMsgTab = cmpDoc.Descendants(ns + "tab").Single(t => (string)t.Attribute("idMso") == "TabNewMailMessage");
            var cmpOkoTab = cmpDoc.Descendants(ns + "tab").Single(t => (string)t.Attribute("id") == "okoOlComposeTab");
            Require(!cmpDoc.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "Approval" || (string)b.Attribute("tag") == "SafeReplyAll" || (string)b.Attribute("tag") == "ClearTaskbarBadge" || (string)b.Attribute("tag") == "ClearMailAlert"));
            var cmpHomeOverwrite = cmpMsgTab.Descendants(ns + "button").Single(b => (string)b.Attribute("tag") == "PasteFormatOverwrite");
            Require((string)cmpHomeOverwrite.Attribute("label") == "Paste Overwrite" &&
                (string)cmpHomeOverwrite.Attribute("screentip") == "Paste & Format (Overwrite)" &&
                (string)cmpHomeOverwrite.Attribute("imageMso") == "PasteSpecial" &&
                (string)cmpHomeOverwrite.Attribute("getEnabled") == "GetDraftFormatEnabled" &&
                (string)cmpHomeOverwrite.Attribute("size") != "large" &&
                (string)cmpHomeOverwrite.Parent.Attribute("label") == "OKO Draft Formatting");
            var cmpOkoOverwrite = cmpOkoTab.Descendants(ns + "button").Single(b => (string)b.Attribute("tag") == "PasteFormatOverwrite");
            Require((string)cmpOkoOverwrite.Attribute("label") == "Paste Overwrite" &&
                (string)cmpOkoOverwrite.Attribute("screentip") == "Paste & Format (Overwrite)" &&
                (string)cmpOkoOverwrite.Attribute("imageMso") == "PasteSpecial" &&
                (string)cmpOkoOverwrite.Attribute("getEnabled") == "GetDraftFormatEnabled" &&
                (string)cmpOkoOverwrite.Parent.Attribute("label") == "Draft Formatting");
            Require(cmpMsgTab.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "ManagePrompts"));
            Require(cmpOkoTab.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "ManagePrompts"));
            // Compose OKO Font group sits immediately after Draft Formatting, starts with a large ClearFormatting button,
            // and places ChangeCaseGallery directly beneath FontSize in the Font/Size/Case column.
            var cmpOkoGroups = cmpOkoTab.Elements(ns + "group").ToList();
            int draftFmtIdx = cmpOkoGroups.FindIndex(g => (string)g.Attribute("id") == "grpOlDraftFmt");
            int nativeFontIdx = cmpOkoGroups.FindIndex(g => (string)g.Attribute("id") == "grpOlNativeFont");
            Require(draftFmtIdx >= 0 && nativeFontIdx == draftFmtIdx + 1);
            var fontChildren = cmpOkoGroups[nativeFontIdx].Elements().Where(e => e.Name != ns + "dialogBoxLauncher").ToList();
            Require(fontChildren.Count == 13);
            Require(fontChildren[0].Name == ns + "button" &&
                (string)fontChildren[0].Attribute("idMso") == "ClearFormatting" &&
                (string)fontChildren[0].Attribute("size") == "large" &&
                fontChildren[0].Attribute("id") == null);
            Require(fontChildren[1].Name == ns + "control" && (string)fontChildren[1].Attribute("idMso") == "Font");
            Require(fontChildren[2].Name == ns + "control" && (string)fontChildren[2].Attribute("idMso") == "FontSize");
            Require(fontChildren[3].Name == ns + "control" && (string)fontChildren[3].Attribute("idMso") == "ChangeCaseGallery");
            Require(fontChildren[4].Name == ns + "buttonGroup" &&
                (string)fontChildren[4].Attribute("id") == "bgOlFontSizeStep" &&
                fontChildren[4].Elements(ns + "button").Select(b => (string)b.Attribute("idMso"))
                    .SequenceEqual(new[] { "FontSizeIncreaseWord", "FontSizeDecreaseWord" }));
            Require(fontChildren.Skip(5).Select(e => (string)e.Attribute("idMso")).SequenceEqual(new[]
            {
                "TextHighlightColorPicker", "FontColorPicker",
                "Bold", "Italic", "UnderlineGallery",
                "Strikethrough", "Subscript", "Superscript"
            }));
            Require(cmpOkoGroups[nativeFontIdx].Elements(ns + "dialogBoxLauncher").Elements(ns + "button")
                .Any(b => (string)b.Attribute("idMso") == "FontDialog"));
            var cmpIds = cmpDoc.Descendants().Attributes("id").Select(a => a.Value).ToList();
            Require(cmpIds.Count == cmpIds.Distinct(StringComparer.Ordinal).Count());

            // Reading: Approval + Safe Reply All stacked compactly in Approval group on both TabReadMessage and okoOlReadTab; NO paste controls; Load Prompts on okoOlReadTab
            var readDoc = XDocument.Parse(olReadXml);
            Require(!readDoc.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "PasteFormat" || (string)b.Attribute("tag") == "PasteFormatOverwrite" || (string)b.Attribute("tag") == "ClearTaskbarBadge" || (string)b.Attribute("tag") == "ClearMailAlert"));
            var readMsgTab = readDoc.Descendants(ns + "tab").Single(t => (string)t.Attribute("idMso") == "TabReadMessage");
            var readOkoTab = readDoc.Descendants(ns + "tab").Single(t => (string)t.Attribute("id") == "okoOlReadTab");
            var readApprovals = readDoc.Descendants(ns + "button").Where(b => (string)b.Attribute("tag") == "Approval").ToList();
            Require(readApprovals.Count == 2 && readApprovals.All(b =>
            {
                var btns = b.Parent.Elements(ns + "button").ToList();
                return btns.Count == 2 &&
                    (string)btns[0].Attribute("tag") == "Approval" &&
                    (string)btns[0].Attribute("size") != "large" &&
                    (string)btns[1].Attribute("tag") == "SafeReplyAll" &&
                    (string)btns[1].Attribute("label") == "Safe Reply All" &&
                    (string)btns[1].Attribute("imageMso") == "ReplyAll" &&
                    (string)btns[1].Attribute("size") != "large" &&
                    ((string)b.Parent.Attribute("label") ?? "").IndexOf("Prompt", StringComparison.OrdinalIgnoreCase) < 0;
            }));
            Require(!readMsgTab.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "ManagePrompts"));
            Require(readOkoTab.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "ManagePrompts"));

            // Verify zero legacy product trademark references in all 7 Ribbon XML documents
            string olApptXml = (string)Call(olAddIn, "GetCustomUI", "Microsoft.Outlook.Appointment");
            IntegrationContext.ValidateRibbonXml(wordXml);
            IntegrationContext.ValidateRibbonXml(pptXml);
            IntegrationContext.ValidateRibbonXml(olApptXml);
            string forbiddenBrand = "Okely" + " Office";
            foreach (string rx in new[] { xml, wordXml, pptXml, olExpXml, olCmpXml, olReadXml, olApptXml })
            {
                Require(rx.IndexOf(forbiddenBrand, StringComparison.OrdinalIgnoreCase) < 0);
            }
            Require((string)full.Attribute("label") == "OKO");
            Require((string)expOkoTab.Attribute("label") == "OKO");
            Require((string)cmpOkoTab.Attribute("label") == "OKO");
            Require((string)readOkoTab.Attribute("label") == "OKO");

            // UX/HMI clarity & compactness checks across all 4 Office apps:
            // - Merged Text/Fill checkboxes inside Profile Colours (no standalone Brand Mode groups)
            // - No duplicate Unscaled button inside Excel Home -> More, and no stale "palette slots 10 & 11" finance-styles tooltip
            Require(!doc.Descendants(ns + "group").Any(g => (string)g.Attribute("id") == "grpBrandMode"));
            Require(full.Elements(ns + "group").Single(g => (string)g.Attribute("id") == "grpProfileColors").Elements(ns + "checkBox").Count() == 2);
            Require(!homeFormats.Elements(ns + "menu").Single(m => (string)m.Attribute("id") == "homeMoreFormats").Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "Unscaled"));
            Require(xml.IndexOf("palette slots 10 &amp; 11", StringComparison.OrdinalIgnoreCase) < 0);
            // OKO Formats buttons stay always enabled (never greyed out via GetScopeTargetEnabled); Finance Silent advertises all 49 formats
            Require(!doc.Descendants().Any(e => (string)e.Attribute("getEnabled") == "GetScopeTargetEnabled"));
            Require(((string)homeTools.Elements(ns + "button").Single(b => (string)b.Attribute("tag") == "LoadFinanceSilent").Attribute("supertip")).Contains("49"));
            Require(((string)financeMenu.Elements(ns + "button").Single(b => (string)b.Attribute("tag") == "LoadFinanceSilent").Attribute("supertip")).Contains("49"));

            var wordDoc = XDocument.Parse(wordXml);
            var pptDoc = XDocument.Parse(pptXml);
            Require(wordDoc.Descendants(ns + "group").Any(g => (string)g.Attribute("id") == "grpWordParagraphAlign"));
            Require(!wordDoc.Descendants(ns + "group").Any(g => (string)g.Attribute("id") == "grpWordBrandMode"));
            Require(!pptDoc.Descendants(ns + "group").Any(g => (string)g.Attribute("id") == "grpPptBrandMode"));
            Require(!cmpDoc.Descendants(ns + "group").Any(g => (string)g.Attribute("id") == "grpOlBrandMode"));
            Require((string)wordDoc.Descendants(ns + "button").Single(b => (string)b.Attribute("tag") == "Pane").Attribute("label") == "Format Pane");
            Require((string)pptDoc.Descendants(ns + "button").Single(b => (string)b.Attribute("tag") == "Pane").Attribute("label") == "Format Pane");
            Require((string)wordDoc.Descendants(ns + "button").Single(b => (string)b.Attribute("tag") == "Time").Attribute("getLabel") == "GetTimeButtonLabel");
            Require((string)pptDoc.Descendants(ns + "button").Single(b => (string)b.Attribute("tag") == "Time").Attribute("getLabel") == "GetTimeButtonLabel");
            foreach (var bDoc in new[] { wordDoc, pptDoc, cmpDoc })
            {
                var bulletLabels = bDoc.Descendants(ns + "button").Select(b => (string)b.Attribute("label")).ToList();
                Require(bulletLabels.Contains("Reset 0/0.1") && bulletLabels.Contains("Bullet +0.1") && bulletLabels.Contains("Bullet -0.1") &&
                    bulletLabels.Contains("Gap +0.1") && bulletLabels.Contains("Gap -0.1") && bulletLabels.Contains("Off"));
                Require(!bulletLabels.Any(l => l != null && (l.Contains("M>B") || l.Contains("B>T"))));
            }
            foreach (string olRx in new[] { olExpXml, olCmpXml, olReadXml, olApptXml })
            {
                Require(!olRx.Contains("UTC (fixed)") && !olRx.Contains("Zulu time (UTC)"));
            }
            // Classic Outlook alignment is fixed (non-cycling): tooltips must not claim vertical cycling
            foreach (var olAlignDoc in new[] { cmpDoc, expDoc })
            {
                foreach (var alignTag in new[] { "TopLeft", "Centre", "TopRight" })
                {
                    var btn = olAlignDoc.Descendants(ns + "button").Single(b => (string)b.Attribute("tag") == alignTag);
                    string st = (string)btn.Attribute("screentip") ?? string.Empty;
                    string sup = (string)btn.Attribute("supertip") ?? string.Empty;
                    Require(st.IndexOf("cycle", StringComparison.OrdinalIgnoreCase) < 0 && sup.IndexOf("cycle", StringComparison.OrdinalIgnoreCase) < 0);
                    Require(alignTag == "Centre" ? sup.Contains("Middle") : sup.Contains("Top"));
                }
            }
        }

        private static void OutlookCustomPromptImportAndReset()
        {
            string tempDir = Path.Combine(Path.GetDirectoryName(_payload), "ol_prompts_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            string mdFile = Path.Combine(tempDir, "TeamRespond.md");
            string txtFile = Path.Combine(tempDir, "ChangeTone.txt");
            string badFile = Path.Combine(tempDir, "unsupported.pdf");
            File.WriteAllText(mdFile, "# Team Reply\r\nDraft a crisp response.");
            File.WriteAllText(txtFile, "TASK: Tighten draft phrasing.");
            File.WriteAllText(badFile, "not a prompt");

            object olAddIn = Create("Outlook", "OutlookAddIn");
            // Default text is returned before any custom file is loaded
            string defaultRespond = (string)Call(olAddIn, "InvokeCommand", "GetPromptText", "Respond", null);
            Require(defaultRespond.Contains("Draft a clear, concise reply"));

            // Load .md for Respond and .txt for ChangeDraft via the real OutlookAddIn/OutlookController adapter
            Require((string)Call(olAddIn, "InvokeCommand", "ImportPrompt", "Respond|" + mdFile, null) == "OK");
            Require((string)Call(olAddIn, "InvokeCommand", "ImportPrompt", "ChangeDraft|" + txtFile, null) == "OK");
            Require(((string)Call(olAddIn, "InvokeCommand", "ImportPrompt", "Respond|" + badFile, null)).StartsWith("ERROR:", StringComparison.Ordinal));

            string customRespond = (string)Call(olAddIn, "InvokeCommand", "GetPromptText", "Respond", null);
            string customChange = (string)Call(olAddIn, "InvokeCommand", "GetPromptText", "ChangeDraft", null);
            string defaultReview = (string)Call(olAddIn, "InvokeCommand", "GetPromptText", "ReviewDraft", null);
            string tip = (string)Call(olAddIn, "GetManagePromptsSupertip", new object[] { null });
            Require(customRespond.Contains("# Team Reply") && customChange.Contains("Tighten draft phrasing") && defaultReview.Contains("light-touch"));
            Require(tip.Contains("Custom (TeamRespond.md)") && tip.Contains("Custom (ChangeTone.txt)") && tip.Contains("Review draft: Default"));

            // Reset both back to built-in defaults
            Require((string)Call(olAddIn, "InvokeCommand", "ResetPrompt", "Respond", null) == "OK");
            Require((string)Call(olAddIn, "InvokeCommand", "ResetPrompt", "ChangeDraft", null) == "OK");
            string afterReset = (string)Call(olAddIn, "InvokeCommand", "GetPromptText", "Respond", null);
            string tipAfterReset = (string)Call(olAddIn, "GetManagePromptsSupertip", new object[] { null });
            Require(afterReset.Contains("Draft a clear, concise reply") && !tipAfterReset.Contains("TeamRespond.md"));
        }

        private static void ApprovalRemovesCurrentUserFromCc()
        {
            var store = MakeStore("outbox-self-cc");
            var inbox = MakeFolder("Inbox", "inbox-self-cc", store);

            var cuExUser = new FakeCom().Value("Name", "Taylor Brooks").Value("PrimarySmtpAddress", "taylor.brooks@example.invalid");
            var cuEntry = new FakeCom().Value("Type", "EX").Method("GetExchangeUser", _ => cuExUser);
            var currentUser = new FakeCom().Value("Name", "Brooks, Taylor").Value("AddressEntry", cuEntry);
            var session = new FakeCom().Value("CurrentUser", currentUser);

            var rSelfTo = new FakeCom().Value("Type", 1).Value("Name", "Taylor Brooks").Value("Address", "taylor.brooks@example.invalid");
            var rColleagueTo = new FakeCom().Value("Type", 1).Value("Name", "Jordan Chen").Value("Address", "jordan.chen@example.invalid");
            var rSelfCc = new FakeCom().Value("Type", 2).Value("Name", "Brooks, Taylor").Value("Address", "taylor.brooks@example.invalid");
            var rColleagueCc = new FakeCom().Value("Type", 2).Value("Name", "Sam Lee").Value("Address", "sam.lee@example.invalid");

            var targetRecipsList = new List<FakeCom>();
            var targetRecips = new FakeCom
            {
                OnGet = n => n == "Count" ? (object)targetRecipsList.Count : null,
                OnIndex = args => targetRecipsList[Convert.ToInt32(args[0]) - 1]
            };
            targetRecips.Method("Add", args =>
            {
                var r = new FakeCom().Value("Address", Convert.ToString(args[0])).Value("Type", 1);
                targetRecipsList.Add(r);
                return r;
            });
            targetRecips.Method("Remove", args =>
            {
                targetRecipsList.RemoveAt(Convert.ToInt32(args[0]) - 1);
                return null;
            });

            string insertedHeading = null;
            var targetRange = new FakeCom()
                .Method("InsertBefore", args => { insertedHeading = Convert.ToString(args[0]); return null; })
                .Method("Select", _ => null)
                .Value("Font", new FakeCom().Value("Color", 0).Value("Bold", 0))
                .Value("ParagraphFormat", new FakeCom().Value("SpaceBefore", 0f).Value("SpaceAfter", 0f));
            var targetDoc = new FakeCom().Method("Range", _ => targetRange);
            var targetInspector = new FakeCom().Value("WordEditor", targetDoc);
            var targetUserProps = new FakeCom().Method("Add", _ => new FakeCom().Value("Value", false));
            var forwarded = new FakeCom()
                .Value("Class", 43)
                .Value("BodyFormat", 2)
                .Value("Subject", "Original Subject")
                .Value("Body", "Original email body")
                .Value("Recipients", targetRecips)
                .Value("GetInspector", targetInspector)
                .Value("UserProperties", targetUserProps)
                .Method("Display", _ => null)
                .Method("Save", _ => null)
                .Method("Close", _ => null);

            var source = new FakeCom()
                .Value("Class", 43)
                .Value("EntryID", "rx-self-cc-1")
                .Value("Sent", true)
                .Value("Submitted", false)
                .Value("Parent", inbox)
                .Value("Subject", "Project Update")
                .Value("SenderName", "Alex Rivera")
                .Value("SenderEmailType", "SMTP")
                .Value("SenderEmailAddress", "alex.rivera@example.invalid")
                .Value("Recipients", new FakeList(rSelfTo, rColleagueTo, rSelfCc, rColleagueCc))
                .Value("Attachments", new FakeList())
                .Method("Forward", _ => forwarded);

            var readInspector = new FakeCom().Value("Class", 35).Value("CurrentItem", source);
            var app = new FakeCom().Value("Session", session);
            object controller = Create("Outlook", "OutlookController", app);
            object commands = Create("Outlook", "OutlookExportAndApprovalCommands", controller);
            Call(commands, "Execute", "Approval", readInspector);

            Require(!string.IsNullOrEmpty(insertedHeading));
            Require(insertedHeading.Contains("To: Alex Rivera <alex.rivera@example.invalid>"));
            Require(insertedHeading.Contains("Cc: Jordan Chen <jordan.chen@example.invalid>; Sam Lee <sam.lee@example.invalid>"));
            Require(!insertedHeading.Contains("Taylor Brooks") && !insertedHeading.Contains("taylor.brooks@example.invalid"));
            Require(targetRecipsList.Any(r => Convert.ToInt32(r.Values["Type"]) == 3 && Convert.ToString(r.Values["Address"]) == "do-not-send-test"));
        }

        private static void SafeReplyAllPreservesRecipientsAndAddsBccGuard()
        {
            var store = MakeStore("outbox-safe-reply");
            var inbox = MakeFolder("Inbox", "inbox-safe-reply", store);
            var drafts = MakeFolder("Drafts", "drafts-safe-reply", store);
            var outbox = MakeFolder("Outbox", "outbox-safe-reply", store);

            Func<bool, Tuple<FakeCom, List<FakeCom>, int[]>> makeReplyMock = failOnAdd =>
            {
                // counts: [0]=Display, [1]=Save, [2]=Send, [3]=CloseDiscard, [4]=RemoveCalls
                int[] counts = new int[5];
                var recipsList = new List<FakeCom>
                {
                    new FakeCom().Value("Type", 1).Value("Name", "Alex Rivera").Value("Address", "alex.rivera@example.invalid"),
                    new FakeCom().Value("Type", 1).Value("Name", "Jordan Chen").Value("Address", "jordan.chen@example.invalid"),
                    new FakeCom().Value("Type", 2).Value("Name", "Sam Lee").Value("Address", "sam.lee@example.invalid"),
                    new FakeCom().Value("Type", 2).Value("Name", "Morgan Patel").Value("Address", "morgan.patel@example.invalid")
                };
                var recips = new FakeCom
                {
                    OnGet = n => n == "Count" ? (object)recipsList.Count : null,
                    OnIndex = args => recipsList[Convert.ToInt32(args[0]) - 1]
                };
                recips.Method("Add", args =>
                {
                    if (failOnAdd) throw new InvalidOperationException("Simulated Bcc guard failure");
                    var r = new FakeCom().Value("Address", Convert.ToString(args[0])).Value("Type", 1);
                    recipsList.Add(r);
                    return r;
                });
                recips.Method("Remove", args =>
                {
                    counts[4]++;
                    recipsList.RemoveAt(Convert.ToInt32(args[0]) - 1);
                    return null;
                });
                var reply = new FakeCom()
                    .Value("Class", 43)
                    .Value("Subject", "RE: Project Update")
                    .Value("Body", "Original quoted thread")
                    .Value("Recipients", recips)
                    .Method("Display", _ => { counts[0]++; return null; })
                    .Method("Save", _ => { counts[1]++; return null; })
                    .Method("Send", _ => { counts[2]++; return null; })
                    .Method("Close", args => { if (args.Length > 0 && Convert.ToInt32(args[0]) == 1) counts[3]++; return null; });
                return Tuple.Create(reply, recipsList, counts);
            };

            // 1. Reading Inspector on received mail -> ReplyAll keeps all To/Cc, adds configured Bcc placeholder, displays without Save/Send/Forward
            {
                var replyPack = makeReplyMock(false);
                int replyAllCalls = 0, forwardCalls = 0, sourceSaves = 0;
                var source = new FakeCom()
                    .Value("Class", 43)
                    .Value("EntryID", "rx-safe-reply-1")
                    .Value("Sent", true)
                    .Value("Submitted", false)
                    .Value("Parent", inbox)
                    .Value("Subject", "Project Update")
                    .Method("ReplyAll", _ => { replyAllCalls++; return replyPack.Item1; })
                    .Method("Forward", _ => { forwardCalls++; return null; })
                    .Method("Save", _ => { sourceSaves++; return null; });
                var readInspector = new FakeCom().Value("Class", 35).Value("CurrentItem", source);
                object controller = Create("Outlook", "OutlookController", new FakeCom());
                Call(controller, "ExecuteExportOrApprovalAction", "SafeReplyAll", readInspector);

                Require(replyAllCalls == 1 && forwardCalls == 0 && sourceSaves == 0);
                Require(replyPack.Item3[0] == 1 && replyPack.Item3[1] == 0 && replyPack.Item3[2] == 0 && replyPack.Item3[3] == 0 && replyPack.Item3[4] == 0);
                Require(Convert.ToString(replyPack.Item1.Values["Subject"]) == "RE: Project Update");
                Require(Convert.ToString(replyPack.Item1.Values["Body"]) == "Original quoted thread");
                Require(replyPack.Item2.Count == 5);
                Require(replyPack.Item2.Count(r => Convert.ToInt32(r.Values["Type"]) == 1) == 2);
                Require(replyPack.Item2.Count(r => Convert.ToInt32(r.Values["Type"]) == 2) == 2);
                Require(replyPack.Item2.Any(r => Convert.ToInt32(r.Values["Type"]) == 3 && Convert.ToString(r.Values["Address"]) == "do-not-send-test"));
            }

            // 2. Explorer Selection with active inline draft -> resolves selected received mail (not inline draft) and uses default "donotsend" when profile has no override
            {
                string prevData = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
                string neutralDir = Path.Combine(Path.GetDirectoryName(_payload), "neutral_safe_reply_" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(neutralDir);
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", neutralDir);
                try
                {
                    var replyPack = makeReplyMock(false);
                    int selectedReplyAll = 0, inlineReplyAll = 0;
                    var selectedMail = new FakeCom()
                        .Value("Class", 43)
                        .Value("EntryID", "rx-safe-reply-exp-1")
                        .Value("Sent", true)
                        .Value("Submitted", false)
                        .Value("Parent", inbox)
                        .Value("Subject", "Quarterly Memo")
                        .Method("ReplyAll", _ => { selectedReplyAll++; return replyPack.Item1; });
                    var inlineDraft = new FakeCom()
                        .Value("Class", 43)
                        .Value("EntryID", "")
                        .Value("Sent", false)
                        .Value("Submitted", false)
                        .Value("Parent", drafts)
                        .Method("ReplyAll", _ => { inlineReplyAll++; return null; });
                    var explorer = new FakeCom()
                        .Value("Class", 34)
                        .Value("CurrentFolder", inbox)
                        .Value("ActiveInlineResponse", inlineDraft)
                        .Value("Selection", new FakeList(selectedMail));

                    object controller = Create("Outlook", "OutlookController", new FakeCom());
                    Call(controller, "ExecuteExportOrApprovalAction", "SafeReplyAll", explorer);

                    Require(selectedReplyAll == 1 && inlineReplyAll == 0);
                    Require(replyPack.Item3[0] == 1 && replyPack.Item3[1] == 0 && replyPack.Item3[2] == 0);
                    Require(replyPack.Item2.Any(r => Convert.ToInt32(r.Values["Type"]) == 3 && Convert.ToString(r.Values["Address"]) == "[OKO-DO-NOT-SEND-GUARD]"));
                }
                finally
                {
                    Environment.SetEnvironmentVariable("OKO_DATA_DIR", prevData);
                }
            }

            // 3. Fail-closed discard: if adding Bcc safety guard fails, discard reply (Close(1)) and never Display
            {
                var failPack = makeReplyMock(true);
                var source = new FakeCom()
                    .Value("Class", 43)
                    .Value("EntryID", "rx-safe-reply-fail")
                    .Value("Sent", true)
                    .Value("Submitted", false)
                    .Value("Parent", inbox)
                    .Method("ReplyAll", _ => failPack.Item1);
                var readInspector = new FakeCom().Value("Class", 35).Value("CurrentItem", source);
                object controller = Create("Outlook", "OutlookController", new FakeCom());
                Call(controller, "ExecuteExportOrApprovalAction", "SafeReplyAll", readInspector);

                Require(failPack.Item3[0] == 0 && failPack.Item3[2] == 0 && failPack.Item3[3] == 1);
            }

            // 4. Unsent draft, persisted Outbox, Submitted=True, non-mail, and multi-select all blocked with zero ReplyAll calls
            {
                int blockedReplyAllCalls = 0;
                var draft = new FakeCom().Value("Class", 43).Value("EntryID", "draft-1").Value("Sent", false).Value("Submitted", false).Value("Parent", drafts)
                    .Method("ReplyAll", _ => { blockedReplyAllCalls++; return null; });
                var outboxItem = new FakeCom().Value("Class", 43).Value("EntryID", "ob-1").Value("Sent", true).Value("Submitted", false).Value("Parent", outbox)
                    .Method("ReplyAll", _ => { blockedReplyAllCalls++; return null; });
                var submittedItem = new FakeCom().Value("Class", 43).Value("EntryID", "sub-1").Value("Sent", true).Value("Submitted", true).Value("Parent", inbox)
                    .Method("ReplyAll", _ => { blockedReplyAllCalls++; return null; });
                var appt = new FakeCom().Value("Class", 26).Value("Subject", "Calendar item");

                object controller = Create("Outlook", "OutlookController", new FakeCom());
                Call(controller, "ExecuteExportOrApprovalAction", "SafeReplyAll", new FakeCom().Value("Class", 35).Value("CurrentItem", draft));
                Require((UiPrompts.LastNotification ?? "").Contains("sent or received"));
                Call(controller, "ExecuteExportOrApprovalAction", "SafeReplyAll", new FakeCom().Value("Class", 35).Value("CurrentItem", outboxItem));
                Call(controller, "ExecuteExportOrApprovalAction", "SafeReplyAll", new FakeCom().Value("Class", 35).Value("CurrentItem", submittedItem));
                Call(controller, "ExecuteExportOrApprovalAction", "SafeReplyAll", new FakeCom().Value("Class", 35).Value("CurrentItem", appt));
                Call(controller, "ExecuteExportOrApprovalAction", "SafeReplyAll", new FakeCom().Value("Class", 34).Value("CurrentFolder", inbox).Value("Selection", new FakeList(draft, outboxItem)));

                Require(blockedReplyAllCalls == 0);
            }
        }

        private static void PasteFormatOverwriteReplacesSelectionFormatsInsertedRangeAndRespectsGuards()
        {
            var store = MakeStore("outbox-paste-overwrite");
            var drafts = MakeFolder("Drafts", "drafts-paste-overwrite", store);
            var outbox = MakeFolder("Outbox", "outbox-paste-overwrite", store);
            var inbox = MakeFolder("Inbox", "inbox-paste-overwrite", store);

            Tuple<int[], List<string>, List<Tuple<int, int>>> wirePasteWord(
                FakeMailHarness mailHarness, string pastedText, int selStart, int selEnd, int initialDocEnd)
            {
                // counts: [0]=PasteAndFormat(16), [1]=PasteAndFormat(22), [2]=Paste(), [3]=UndoEnds
                int[] counts = new int[4];
                var undoNames = new List<string>();
                var formattedRanges = new List<Tuple<int, int>>();

                var content = (FakeCom)mailHarness.Word.Document.Values["Content"];
                content.Values["End"] = initialDocEnd;
                mailHarness.Word.Selection.Values["Start"] = selStart;
                mailHarness.Word.Selection.Values["End"] = selEnd;

                var existingRange = (FakeCom)mailHarness.Word.Document.Methods["Range"](new object[] { 0, 0 });
                mailHarness.Word.Document.Method("Range", args =>
                {
                    int s = Convert.ToInt32(args[0]);
                    int e = Convert.ToInt32(args[1]);
                    if (e > s) formattedRanges.Add(Tuple.Create(s, e));
                    return existingRange;
                });

                var wordApp = (FakeCom)mailHarness.Word.Document.Values["Application"];
                var undoRec = (FakeCom)wordApp.Values["UndoRecord"];
                undoRec.Method("StartCustomRecord", args =>
                {
                    mailHarness.Word.UndoStarts++;
                    undoNames.Add(Convert.ToString(args[0]));
                    return null;
                });
                undoRec.Method("EndCustomRecord", args => { counts[3]++; return null; });

                Action simulatePaste = () =>
                {
                    int curDocEnd = Convert.ToInt32(content.Values["End"]);
                    int s = Convert.ToInt32(mailHarness.Word.Selection.Values["Start"]);
                    int e = Convert.ToInt32(mailHarness.Word.Selection.Values["End"]);
                    int replaced = Math.Max(0, Math.Min(e, Math.Max(0, curDocEnd - 1)) - s);
                    int nextDocEnd = curDocEnd - replaced + pastedText.Length;
                    content.Values["End"] = nextDocEnd;
                    mailHarness.Word.Selection.Values["Start"] = s + pastedText.Length;
                    mailHarness.Word.Selection.Values["End"] = s + pastedText.Length;
                };

                mailHarness.Word.Selection.Method("PasteAndFormat", args =>
                {
                    int mode = Convert.ToInt32(args[0]);
                    if (mode == 16) counts[0]++;
                    else if (mode == 22) counts[1]++;
                    simulatePaste();
                    return null;
                });
                mailHarness.Word.Selection.Method("Paste", args => { counts[2]++; simulatePaste(); return null; });

                return Tuple.Create(counts, undoNames, formattedRanges);
            }

            try
            {
                // 1. Standard PasteFormat still refuses selected text & non-blank lines; PasteFormatOverwrite replaces 50-char selection with shorter 20-char rich text and formats exact [10, 30)
                ClipboardHelper.AutomationPasteProbe = () => Tuple.Create(true, true);
                {
                    var draft = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false, bodyFormat: 2, bodyText: "Existing draft paragraph");
                    var state = wirePasteWord(draft, "12345678901234567890", selStart: 10, selEnd: 60, initialDocEnd: 100);
                    object controller = Create("Outlook", "OutlookController", new FakeCom());

                    // Blank-line PasteFormat must still block non-empty selection
                    Call(controller, "ExecuteDraftAction", "PasteFormat", draft.Inspector);
                    Require(state.Item1[0] == 0 && state.Item1[1] == 0 && draft.Word.UndoStarts == 0);
                    Require((UiPrompts.LastNotification ?? "").Contains("empty body line"));

                    // Overwrite replaces [10, 60) with 20 chars -> doc shrinks 100 -> 70 -> formats exact [10, 30) under single Undo record
                    Call(controller, "ExecuteDraftAction", "PasteFormatOverwrite", draft.Inspector);
                    Require(state.Item1[0] == 1 && state.Item1[1] == 0 && state.Item1[2] == 0);
                    Require(draft.Word.UndoStarts == 1 && state.Item1[3] == 1);
                    Require(state.Item2.Count == 1 && state.Item2[0] == "OKO Paste & Format (Overwrite)");
                    Require(state.Item3.Any(r => r.Item1 == 10 && r.Item2 == 30));
                    Require(draft.Word.FormatWrites > 0 && draft.SaveCalls == 0 && draft.SendCalls == 0);
                }

                // 2. Non-blank collapsed caret with plain-text clipboard: PasteFormat blocks, PasteFormatOverwrite inserts via PasteAndFormat(22) and formats exact range
                ClipboardHelper.AutomationPasteProbe = () => Tuple.Create(false, true);
                {
                    var draft = MakeMailHarness(drafts, entryId: "draft-nonblank-1", sent: false, submitted: false, bodyFormat: 2, bodyText: "Existing line text");
                    var state = wirePasteWord(draft, "Inserted plain", selStart: 5, selEnd: 5, initialDocEnd: 25);
                    object controller = Create("Outlook", "OutlookController", new FakeCom());

                    Call(controller, "ExecuteDraftAction", "PasteFormat", draft.Inspector);
                    Require(state.Item1[1] == 0 && draft.Word.UndoStarts == 0);
                    Require((UiPrompts.LastNotification ?? "").Contains("blank body line"));

                    Call(controller, "ExecuteDraftAction", "PasteFormatOverwrite", draft.Inspector);
                    Require(state.Item1[0] == 0 && state.Item1[1] == 1 && draft.Word.UndoStarts == 1 && state.Item1[3] == 1);
                    Require(state.Item3.Any(r => r.Item1 == 5 && r.Item2 == 19));
                }

                // 3. Inline reply in Inbox Explorer supports PasteFormatOverwrite; Ctrl+A whole-doc replacement formats exact [0, 12)
                ClipboardHelper.AutomationPasteProbe = () => Tuple.Create(true, false);
                {
                    var inlineDraft = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false, bodyFormat: 2, bodyText: "Old inline body");
                    var state = wirePasteWord(inlineDraft, "Fresh reply!", selStart: 0, selEnd: 40, initialDocEnd: 40);
                    var explorer = new FakeCom()
                        .Value("Class", 34)
                        .Value("CurrentFolder", inbox)
                        .Value("ActiveInlineResponse", inlineDraft.Mail)
                        .Value("ActiveInlineResponseWordEditor", inlineDraft.Word.Document);
                    object controller = Create("Outlook", "OutlookController", new FakeCom());

                    Call(controller, "ExecuteDraftAction", "PasteFormatOverwrite", explorer);
                    Require(state.Item1[0] == 1 && inlineDraft.Word.UndoStarts == 1 && state.Item1[3] == 1);
                    Require(state.Item3.Any(r => r.Item1 == 0 && r.Item2 == 12));
                }

                // 4. Empty clipboard refuses BEFORE pasting or mutating selected text
                ClipboardHelper.AutomationPasteProbe = () => Tuple.Create(false, false);
                {
                    var draft = MakeMailHarness(drafts, entryId: "draft-empty-clip", sent: false, submitted: false);
                    var state = wirePasteWord(draft, "unused", selStart: 0, selEnd: 10, initialDocEnd: 30);
                    object controller = Create("Outlook", "OutlookController", new FakeCom());

                    Call(controller, "ExecuteDraftAction", "PasteFormatOverwrite", draft.Inspector);
                    Require(state.Item1[0] == 0 && state.Item1[1] == 0 && state.Item1[2] == 0 && draft.Word.UndoStarts == 0);
                    Require((UiPrompts.LastNotification ?? "").Contains("Clipboard"));
                }

                // 5. Non-body selection (header/shape), persisted Outbox, Submitted=True, sent mail, and mid-flight Submitted transition all fail closed
                ClipboardHelper.AutomationPasteProbe = () => Tuple.Create(true, true);
                {
                    object controller = Create("Outlook", "OutlookController", new FakeCom());

                    // Header StoryType=2
                    var hdrDraft = MakeMailHarness(drafts, entryId: "draft-hdr", sent: false, submitted: false);
                    var hdrState = wirePasteWord(hdrDraft, "text", 0, 5, 20);
                    hdrDraft.Word.Selection.Values["StoryType"] = 2;
                    Call(controller, "ExecuteDraftAction", "PasteFormatOverwrite", hdrDraft.Inspector);
                    Require(hdrState.Item1[0] == 0 && hdrDraft.Word.UndoStarts == 0);

                    // Persisted Outbox item
                    var queued = MakeMailHarness(outbox, entryId: "persisted-ob-paste", sent: false, submitted: false);
                    var qState = wirePasteWord(queued, "text", 0, 5, 20);
                    Call(controller, "ExecuteDraftAction", "PasteFormatOverwrite", queued.Inspector);
                    Require(qState.Item1[0] == 0 && queued.Word.UndoStarts == 0);

                    // Submitted=True
                    var sub = MakeMailHarness(drafts, entryId: "sub-paste", sent: false, submitted: true);
                    var subState = wirePasteWord(sub, "text", 0, 5, 20);
                    Call(controller, "ExecuteDraftAction", "PasteFormatOverwrite", sub.Inspector);
                    Require(subState.Item1[0] == 0 && sub.Word.UndoStarts == 0);

                    // Sent/received mail
                    var sentMail = MakeMailHarness(inbox, entryId: "rx-paste", sent: true, submitted: false);
                    var sentState = wirePasteWord(sentMail, "text", 0, 5, 20);
                    Call(controller, "ExecuteDraftAction", "PasteFormatOverwrite", sentMail.Inspector);
                    Require(sentState.Item1[0] == 0 && sentMail.Word.UndoStarts == 0);

                    // Mid-flight transition to Submitted=True during clipboard probe before RunWithUndo
                    var midFlight = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false);
                    var midState = wirePasteWord(midFlight, "text", 0, 5, 20);
                    ClipboardHelper.AutomationPasteProbe = () => { midFlight.Mail.Values["Submitted"] = true; return Tuple.Create(true, true); };
                    Call(controller, "ExecuteDraftAction", "PasteFormatOverwrite", midFlight.Inspector);
                    Require(midState.Item1[0] == 0 && midFlight.Word.UndoStarts == 0);
                }
            }
            finally
            {
                ClipboardHelper.AutomationPasteProbe = null;
            }
        }

        private static void OutlookClearTaskbarBadgeIsStatelessAndNeverTouchesMailbox()
        {
            // Verify zero background MailAlert types or settings remain
            Require(Assemblies["Outlook"].GetType("OKO.Outlook.OutlookMailAlertManager", false) == null);
            Require(Assemblies["Outlook"].GetType("OKO.Outlook.OutlookApplicationMailSink", false) == null);
            Require(typeof(OkoSettings).GetProperty("OutlookManageMailAlert") == null);

            Type cleanerType = TypeFor("Outlook", "OutlookTaskbarBadgeCleaner");
            PropertyInfo probeProp = cleanerType.GetProperty("TestClearCallback", BindingFlags.NonPublic | BindingFlags.Static);
            var clearedBatches = new List<List<IntPtr>>();
            Action<IList<IntPtr>> handler = hwnds => clearedBatches.Add(new List<IntPtr>(hwnds));
            probeProp.SetValue(null, handler);

            try
            {
                // Fake Outlook app with two Explorer windows (one sitting on Outbox!) and strict traps on Session/Selection/ActiveInlineResponse
                int forbiddenAccess = 0;
                Func<string, object> trap = name =>
                {
                    if (name == "Session" || name == "Selection" || name == "ActiveInlineResponse" || name == "CurrentFolder")
                    {
                        forbiddenAccess++;
                        throw new InvalidOperationException("Clear Taskbar Badge must never touch " + name + "!");
                    }
                    return null;
                };
                var exp1 = new FakeCom().Value("Class", 34).Value("Hwnd", 0x1001L);
                exp1.OnGet = trap;
                var exp2 = new FakeCom().Value("Class", 34).Value("Hwnd", 0x1002L);
                exp2.OnGet = trap;
                var app = new FakeCom().Value("Explorers", new FakeList(exp1, exp2));
                app.OnGet = trap;

                object ctrl = Create("Outlook", "OutlookController", app);
                // Startup and shutdown hooks perform zero taskbar shell work
                Call(ctrl, "InitializeHostHooks");
                Require(clearedBatches.Count == 0);

                // Explicit click clears deduplicated invoking Explorer + open Explorer HWNDs on demand
                int count = (int)Call(ctrl, "ExecuteClearTaskbarBadge", exp1);
                Require(count == 2);
                Require(clearedBatches.Count == 1);
                Require(clearedBatches[0].SequenceEqual(new[] { new IntPtr(0x1001L), new IntPtr(0x1002L) }));

                // Clean shutdown does zero shell or mailbox work
                Call(ctrl, "CleanupHostHooks");
                Require(clearedBatches.Count == 1);
                Require(forbiddenAccess == 0);
            }
            finally
            {
                probeProp.SetValue(null, null);
            }
        }

        private static void SetupProfileImport(Assembly setupAssembly)
        {
            Type engineType = setupAssembly.GetType("OKO.Setup.InstallerEngine", true);
            string tempDir = Path.Combine(Path.GetDirectoryName(_payload), "profile_import_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            string goodSrc = Path.Combine(tempDir, "good.json");
            string badSrc = Path.Combine(tempDir, "bad.json");
            string targetDataDir = Path.Combine(tempDir, "data");

            const string goodJson = "{\"label\":\"Imported Brand\",\"preferredFontFamily\":\"Aptos\",\"preferredBodyFontSizePt\":10,\"palette\":{\"primary\":\"#102030\",\"accent\":\"#204060\"},\"modelColours\":{\"inputFill\":\"#EEF4FF\",\"modelInput\":\"#1E40AF\"},\"bulletPreset\":{\"marginToBulletCm\":0.0,\"bulletToTextCm\":0.35}}";
            File.WriteAllText(goodSrc, goodJson);
            File.WriteAllText(badSrc, "{\"palette\":{\"primary\":\"invalid-hex\"}}");

            object okReport = Call(engineType, "ImportProfile", goodSrc, targetDataDir);
            Require((bool)okReport.GetType().GetProperty("Success").GetValue(okReport));
            string savedPath = Path.Combine(targetDataDir, "profile.json");
            Require(File.Exists(savedPath));
            var loaded = ProfileConfig.LoadFromFile(savedPath);
            Require(loaded.HasBrandProfile && loaded.Label == "Imported Brand" && loaded.InputFillHex == "#EEF4FF");

            // Invalid profile must fail without overwriting existing valid profile.json
            object badReport = Call(engineType, "ImportProfile", badSrc, targetDataDir);
            Require(!(bool)badReport.GetType().GetProperty("Success").GetValue(badReport));
            Require(File.ReadAllText(savedPath) == goodJson);

            object remReport = Call(engineType, "RemoveImportedProfile", targetDataDir);
            Require((bool)remReport.GetType().GetProperty("Success").GetValue(remReport) && !File.Exists(savedPath));
        }

        private static void SetupTimeZoneAndLegacyMigration(Assembly setupAssembly)
        {
            Type engineType = setupAssembly.GetType("OKO.Setup.InstallerEngine", true);
            string workRoot = Path.Combine(Path.GetDirectoryName(_payload), "setup_tz_" + Guid.NewGuid().ToString("N"));
            string legacyDir = Path.Combine(workRoot, "legacy");
            string newDir = Path.Combine(workRoot, "oko");
            Directory.CreateDirectory(Path.Combine(legacyDir, "Prompts"));
            Directory.CreateDirectory(newDir);

            // Seed legacy profile, settings, and prompt file
            File.WriteAllText(Path.Combine(legacyDir, "profile.json"), "{\"label\":\"Migrated Brand\"}");
            File.WriteAllText(Path.Combine(legacyDir, "settings.json"), "{\"ExcelZuluUtc\":true,\"ExcelFinanceFormatMode\":\"Silent\"}");
            File.WriteAllText(Path.Combine(legacyDir, "Prompts", "Prompt_Email.txt"), "MIGRATED CUSTOM PROMPT");

            Call(engineType, "MigrateLegacyUserData", newDir, null, legacyDir);
            Require(File.Exists(Path.Combine(newDir, "profile.json")));
            Require(File.Exists(Path.Combine(newDir, "settings.json")));
            Require(File.ReadAllText(Path.Combine(newDir, "Prompts", "Prompt_Email.txt")) == "MIGRATED CUSTOM PROMPT");

            // Save pinned Sydney time zone + custom label and confirm existing settings are preserved
            object okTz = Call(engineType, "SaveTimeZonePreference", "AUS Eastern Standard Time", "Melbourne", newDir);
            Require((bool)okTz.GetType().GetProperty("Success").GetValue(okTz));
            var reloaded = new SettingsStore(newDir).Load();
            Require(reloaded.ExcelZuluUtc && reloaded.ExcelFinanceFormatMode == "Silent");
            Require(reloaded.TimeZoneId == "AUS Eastern Standard Time" && reloaded.TimeZoneLabel == "Melbourne");

            // Invalid time zone must fail cleanly without overwriting valid settings
            object badTz = Call(engineType, "SaveTimeZonePreference", "No_Such_Zone_123", "", newDir);
            Require(!(bool)badTz.GetType().GetProperty("Success").GetValue(badTz));
            Require(new SettingsStore(newDir).Load().TimeZoneId == "AUS Eastern Standard Time");

            // Verify all four host controllers reflect the saved time zone label
            string prevData = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            Environment.SetEnvironmentVariable("OKO_DATA_DIR", newDir);
            try
            {
                object exCtrl = Create("Excel", "ExcelController", new FakeCom());
                Call(exCtrl, "SetZuluUtc", false);
                Require((string)Call(exCtrl, "GetCopyTimeLabel") == "Time (Melbourne)");

                object wdCtrl = Create("Word", "WordController", new FakeCom());
                Require((string)Call(wdCtrl, "GetTimeButtonLabel") == "Time (Melbourne)");

                object ppCtrl = Create("PowerPoint", "PowerPointController", new FakeCom());
                Require((string)Call(ppCtrl, "GetTimeButtonLabel") == "Time (Melbourne)");

                object olCtrl = Create("Outlook", "OutlookController", new FakeCom());
                Require((string)Call(olCtrl, "GetTimeButtonLabel") == "Time (Melbourne)");
            }
            finally
            {
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", prevData);
            }

            // Switching back to "SYSTEM" stores empty string (Follow Windows system time zone)
            object sysTz = Call(engineType, "SaveTimeZonePreference", "SYSTEM", "", newDir);
            Require((bool)sysTz.GetType().GetProperty("Success").GetValue(sysTz));
            var sysReloaded = new SettingsStore(newDir).Load();
            Require(sysReloaded.TimeZoneId == string.Empty && sysReloaded.TimeZoneLabel == string.Empty);

            // Excel audit & visualisation (OKO XL tab) defaults to OFF on fresh install and persists opt-in without clobbering other settings
            Require(!(bool)Call(engineType, "LoadExcelAuditPreference", newDir));
            object enableAud = Call(engineType, "SaveExcelAuditPreference", true, newDir);
            Require((bool)enableAud.GetType().GetProperty("Success").GetValue(enableAud));
            Require((bool)Call(engineType, "LoadExcelAuditPreference", newDir));
            var audEnabled = new SettingsStore(newDir).Load();
            Require(audEnabled.ExcelShowOkoXlTab && audEnabled.ExcelFinanceFormatMode == "Silent" && audEnabled.TimeZoneId == string.Empty);

            string prevData2 = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            Environment.SetEnvironmentVariable("OKO_DATA_DIR", newDir);
            try
            {
                object exAudCtrl = Create("Excel", "ExcelController", new FakeCom());
                Require((bool)exAudCtrl.GetType().GetProperty("ShowOkoXlTab").GetValue(exAudCtrl));
            }
            finally
            {
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", prevData2);
            }

            object disableAud = Call(engineType, "SaveExcelAuditPreference", false, newDir);
            Require((bool)disableAud.GetType().GetProperty("Success").GetValue(disableAud));
            Require(!(bool)Call(engineType, "LoadExcelAuditPreference", newDir));

            // Verify SetupForm instantiates cleanly and defaults the Excel audit checkbox to OFF on a clean data dir
            string cleanDataDir = Path.Combine(workRoot, "clean_gui_data");
            Directory.CreateDirectory(cleanDataDir);
            string prevData3 = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            Environment.SetEnvironmentVariable("OKO_DATA_DIR", cleanDataDir);
            try
            {
                Type setupFormType = setupAssembly.GetType("OKO.Setup.SetupForm", true);
                using (var formInst = (IDisposable)Activator.CreateInstance(setupFormType))
                {
                    object chkField = setupFormType.GetField("_chkExcelAudit", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(formInst);
                    Require(chkField != null && !(bool)chkField.GetType().GetProperty("Checked").GetValue(chkField));
                }
            }
            finally
            {
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", prevData3);
            }
        }

        private static void NameRollback()
        {
            var old = new FakeCom().Value("RefersTo", "=7").Value("Comment", "original").Value("Visible", false);
            bool fail = true;
            old.OnSet = (name, value) => { if (name == "RefersTo" && (string)value != "=7" && fail) { fail = false; throw new IOException("Injected partial failure"); } };
            var names = new FakeCom().Method("Item", args => old);
            var wb = new FakeCom().Value("Names", names);
            var before = new Dictionary<string, Tuple<string, string, bool>> { { "OKO_Check", Tuple.Create("=7", "original", false) } };
            bool success = (bool)Call(TypeFor("Excel", "ExcelLambdaCommands"), "InstallWithRollback", wb,
                new List<DefinedNameSpec> { DefinedNameCatalog.FindByName("OKO_Check") }, before);
            Require(!success && (string)old.Values["RefersTo"] == "=7" && (string)old.Values["Comment"] == "original" && !(bool)old.Values["Visible"]);
        }

        private static void BackupFailure()
        {
            int writes = 0;
            var style = Style(-4142).Value("IncludeNumber", false).Value("IncludeFont", true).Value("IncludeAlignment", false)
                .Value("IncludeBorder", true).Value("IncludePatterns", true).Value("IncludeProtection", false).Value("NumberFormat", "General");
            ((FakeCom)style.Values["Font"]).OnSet = (name, value) => writes++;
            var parts = new FakeCom().Value("Count", 0).Method("Add", args => { throw new IOException("Recovery storage unavailable"); });
            var wb = new FakeCom().Value("Styles", new FakeCom { OnIndex = args => style }).Value("CustomXMLParts", parts);
            var controller = Create("Excel", "ExcelController", new FakeCom().Value("ActiveWorkbook", wb));
            object commands = Create("Excel", "ExcelStyleCommands", controller);
            Call(commands, "ToggleProfileQuickStyles", true);
            Require(writes == 0 && (UiPrompts.LastNotification ?? "").Contains("No styles were changed"));
        }

        private static void ResetFailure()
        {
            bool deleted = false;
            var part = new FakeCom().Value("NamespaceURI", "urn:oko:profile-quick-styles:v1")
                .Value("XML", "<backup marker=\"OKOProfileQuickStylesBackup\"/>").Method("Delete", args => { deleted = true; return null; });
            var parts = new FakeCom { OnIndex = args => part }; parts.Value("Count", 1);
            var wb = new FakeCom().Value("CustomXMLParts", parts).Method("Activate", args => null);
            var app = new FakeCom().Value("ActiveWorkbook", wb).Value("DisplayAlerts", true).Value("ScreenUpdating", true)
                .Value("Workbooks", new FakeCom().Method("Add", args => { throw new IOException("Injected fresh-workbook failure"); }));
            Call(Create("Excel", "ExcelStyleCommands", Create("Excel", "ExcelController", app)), "ToggleProfileQuickStyles", false);
            Require(!deleted && (UiPrompts.LastNotification ?? "").Contains("Recovery XML was retained"));
        }

        private static FakeCom Style(int underline)
        {
            var font = new FakeCom().Value("Name", "Test Font").Value("Size", 11.0).Value("Bold", false).Value("Italic", false).Value("Color", 0).Value("Underline", underline).Value("TintAndShade", 0.0);
            var border = new FakeCom().Value("LineStyle", -4142);
            var borders = new FakeCom { OnIndex = args => border };
            return new FakeCom().Value("Font", font).Value("Interior", new FakeCom().Value("Pattern", -4142).Value("Color", 16777215).Value("TintAndShade", 0.0)).Value("Borders", borders);
        }

        private static void QuickStyleTitleAndHeading1EnableFill()
        {
            var map = new Dictionary<string, FakeCom>(StringComparer.OrdinalIgnoreCase);
            foreach (var spec in ModelStyleCatalog.BuiltInQuickStyles)
            {
                bool defaultIncludePatterns = !(spec.Name == "Title" || spec.Name == "Heading 1" || spec.Name == "Heading 2");
                map[spec.Name] = Style(-4142)
                    .Value("IncludeNumber", false)
                    .Value("IncludeFont", true)
                    .Value("IncludeAlignment", false)
                    .Value("IncludeBorder", spec.Name != "Title")
                    .Value("IncludePatterns", defaultIncludePatterns)
                    .Value("IncludeProtection", false)
                    .Value("NumberFormat", "General");
            }

            var xmlList = new List<FakeCom>();
            var parts = new FakeCom
            {
                OnGet = n => n == "Count" ? (object)xmlList.Count : null,
                OnIndex = args => xmlList[Convert.ToInt32(args[0]) - 1]
            };
            parts.Method("Add", args =>
            {
                string xml = Convert.ToString(args[0]);
                FakeCom item = null;
                item = new FakeCom()
                    .Value("NamespaceURI", "urn:oko:excel:profile-quick-styles:v1")
                    .Value("XML", xml)
                    .Method("Delete", _ => { xmlList.Remove(item); return null; });
                xmlList.Add(item);
                return item;
            });

            var styles = new FakeCom { OnIndex = args => map[Convert.ToString(args[0])] };
            var wb = new FakeCom().Value("Styles", styles).Value("CustomXMLParts", parts);
            UiPrompts.AutomationHook = new ConfirmHook();
            try
            {
                var controller = Create("Excel", "ExcelController", new FakeCom().Value("ActiveWorkbook", wb));
                object commands = Create("Excel", "ExcelStyleCommands", controller);
                Call(commands, "ToggleProfileQuickStyles", true);
            }
            finally
            {
                UiPrompts.AutomationHook = null;
            }

            foreach (string name in new[] { "Title", "Heading 1" })
            {
                FakeCom s = map[name];
                FakeCom interior = (FakeCom)s.Values["Interior"];
                FakeCom font = (FakeCom)s.Values["Font"];
                Require(Convert.ToBoolean(s.Values["IncludePatterns"]));
                Require(Convert.ToInt32(interior.Values["Pattern"]) == 1);
                Require(Convert.ToInt32(interior.Values["Color"]) != Convert.ToInt32(font.Values["Color"]));
            }
            // Heading 2 has no fill role, so its native IncludePatterns=false stays untouched
            Require(!Convert.ToBoolean(map["Heading 2"].Values["IncludePatterns"]));
        }

        private static void UnderlineSignature()
        {
            FakeCom style = Style(-4142);
            var styles = new FakeCom { OnIndex = args => style };
            var wb = new FakeCom().Value("Styles", styles);
            string before = (string)Call(TypeFor("Excel", "ExcelStyleCommands"), "ComputeQuickStylesSignature", wb);
            ((FakeCom)style.Values["Font"]).Values["Underline"] = 2;
            string after = (string)Call(TypeFor("Excel", "ExcelStyleCommands"), "ComputeQuickStylesSignature", wb);
            Require(before != after);
        }

        private static void NameValue()
        {
            int evalCalls = 0;
            var safeName = new FakeCom().Value("RefersTo", "=3+4").Value("Name", "TestValue").Value("Value", "=3+4");
            var evilWeb = new FakeCom().Value("RefersTo", "=WEBSERVICE(\"http://127.0.0.1/leak\")").Value("Name", "EvilWeb");
            var evilExec = new FakeCom().Value("RefersTo", "=EXEC(\"calc.exe\")").Value("Name", "EvilExec");
            var sheet = new FakeCom().Method("Evaluate", args => { evalCalls++; return 7.0; });
            var wb = new FakeCom().Value("Worksheets", new FakeList(sheet));
            Type lambdaType = TypeFor("Excel", "ExcelLambdaCommands");
            Require((string)Call(lambdaType, "ReadNameValuePreview", wb, safeName) == "7");
            Require(evalCalls == 1);
            // Dangerous formulas must NEVER call sheet.Evaluate!
            Require((string)Call(lambdaType, "ReadNameValuePreview", wb, evilWeb) == "[Formula — not evaluated]");
            Require((string)Call(lambdaType, "ReadNameValuePreview", wb, evilExec) == "[Formula — not evaluated]");
            Require(evalCalls == 1);
        }

        private static void Wave1SecurityHardening()
        {
            // 1. OKO_HEADLESS=1 without a %TEMP% OKO_DATA_DIR must NOT enable IsIsolatedTestSession or InvokeCommand!
            string prevData = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            string prevHeadless = Environment.GetEnvironmentVariable("OKO_HEADLESS");
            try
            {
                Environment.SetEnvironmentVariable("OKO_HEADLESS", "1");
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", @"C:\NotTemp\OKO_Prod");
                Require(!UiPrompts.IsIsolatedTestSession);
                Require(!UiPrompts.IsHeadlessAutomation);
                object xlAddIn = Create("Excel", "ExcelAddIn");
                string blocked = (string)Call(xlAddIn, "InvokeCommand", "Tool", "PrepareAndSave");
                Require(blocked != null && blocked.StartsWith("ERROR:", StringComparison.Ordinal));
            }
            finally
            {
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", prevData);
                Environment.SetEnvironmentVariable("OKO_HEADLESS", prevHeadless);
            }

            // 2. WordOpenXmlTableSniffer rejects DTDs (Billion Laughs defense)
            bool dtdThrew = false;
            try
            {
                WordOpenXmlTableSniffer.SniffFromWordOpenXml("<!DOCTYPE foo [<!ENTITY a \"x\">]><pkg/>");
            }
            catch (System.Xml.XmlException)
            {
                dtdThrew = true;
            }
            Require(dtdThrew);

            // 3. Imported table preset with XML 1.0 control chars (\u000B, \u001F) & forged Id cannot poison RibbonX XML or overwrite unrelated preset
            string tempDir = Path.Combine(Path.GetTempPath(), "OKO_SecW1_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                var store = new TablePresetStore(tempDir);
                var existing = TableFormatPreset.CreateBuiltInDefault(ProfileConfig.CreateDefault());
                existing.Name = "KeepMe";
                existing = store.UpsertPreset(existing);

                string forgedPath = Path.Combine(tempDir, "poison.json");
                File.WriteAllText(forgedPath,
                    "{\"Id\":\"" + existing.Id + "\",\"Name\":\"Bad\\u000BName\\u001F\",\"HeaderRow\":{\"FontName\":\"Aptos\\u0008\"}}");
                Require(store.ImportPresetFromFile(forgedPath, out TableFormatPreset imported, out string err));
                Require(imported != null && imported.Id != existing.Id);
                Require(store.LoadLibrary().Presets.Any(p => p.Id == existing.Id && p.Name == "KeepMe"));

                string menuXml = WordTableFormatBridge.BuildTablePresetsMenuXml(store, TableHostKind.Word, "OnTablePresetAction", "secTbl");
                XDocument.Parse(menuXml); // Must parse cleanly as valid XML 1.0!
            }
            finally
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }
        }

        private static void Wave4LifecycleAndInstallerHardening(Assembly setupAssembly)
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "OKO_W4_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                // 1. TablePresetStore refuses to wipe presets if table-presets.json is locked by another process
                var presetStore = new TablePresetStore(tempDir);
                var keep = TableFormatPreset.CreateBuiltInDefault(ProfileConfig.CreateDefault());
                keep.Name = "ProtectedPreset";
                keep = presetStore.UpsertPreset(keep);
                Require(File.Exists(presetStore.LibraryFilePath));

                bool lockedThrew = false;
                using (var fs = new FileStream(presetStore.LibraryFilePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                {
                    var second = TableFormatPreset.CreateBuiltInDefault(ProfileConfig.CreateDefault());
                    second.Name = "ShouldFailUnderLock";
                    try
                    {
                        presetStore.UpsertPreset(second);
                    }
                    catch (IOException)
                    {
                        lockedThrew = true;
                    }
                }
                Require(lockedThrew);
                var afterLock = presetStore.LoadLibrary();
                Require(afterLock.Presets.Count == 1 && afterLock.Presets[0].Name == "ProtectedPreset");

                // 2. SettingsStore atomic write leaves zero .tmp files and round-trips cleanly
                var settingsStore = new SettingsStore(tempDir);
                var sObj = new OkoSettings { ExcelZuluUtc = true, TimeZoneId = "UTC", TimeZoneLabel = "UTC" };
                settingsStore.Save(sObj);
                Require(Directory.GetFiles(tempDir, "*.tmp").Length == 0);
                var loadedS = settingsStore.Load();
                Require(loadedS.ExcelZuluUtc && loadedS.TimeZoneId == "UTC");

                // 3. InstallerEngine.Install rejects empty host selection and unknown host names before creating targetDir
                Type engineType = setupAssembly.GetType("OKO.Setup.InstallerEngine", true);
                MethodInfo installMethod = engineType.GetMethod("Install", BindingFlags.Public | BindingFlags.Static);
                string fakeInstallDir = Path.Combine(tempDir, "never-created-bin");
                object emptyRep = installMethod.Invoke(null, new object[] { fakeInstallDir, new HashSet<string>(StringComparer.OrdinalIgnoreCase), null, null, false, tempDir, false, false });
                Require(!(bool)emptyRep.GetType().GetProperty("Success").GetValue(emptyRep));
                Require(!Directory.Exists(fakeInstallDir));

                object badHostRep = installMethod.Invoke(null, new object[] { fakeInstallDir, new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "Exel" }, null, null, false, tempDir, false, false });
                Require(!(bool)badHostRep.GetType().GetProperty("Success").GetValue(badHostRep));
                Require(!Directory.Exists(fakeInstallDir));

                // 4. InstallerEngine.ImportProfile handles duplicate case-variant JSON keys cleanly without crashing
                string dupProfilePath = Path.Combine(tempDir, "dup-profile.json");
                File.WriteAllText(dupProfilePath, "{\"label\":\"A\",\"Label\":\"B\",\"palette\":{\"primary\":\"#112233\",\"Primary\":\"#223344\"}}");
                string profileDestDir = Path.Combine(tempDir, "profile-dest");
                MethodInfo importMethod = engineType.GetMethod("ImportProfile", BindingFlags.Public | BindingFlags.Static);
                object dupRep = importMethod.Invoke(null, new object[] { dupProfilePath, profileDestDir });
                Require((bool)dupRep.GetType().GetProperty("Success").GetValue(dupRep));

                // 5. MutationJournal.Commit() removes its per-run journal directory cleanly
                Type journalType = setupAssembly.GetType("OKO.Setup.MutationJournal", true);
                string targetRoot = Path.Combine(tempDir, "j-target");
                string journalBase = Path.Combine(tempDir, "j-journals");
                Directory.CreateDirectory(targetRoot);
                object journal = Activator.CreateInstance(journalType, new object[] { targetRoot, journalBase });
                string runFolder = (string)journalType.GetProperty("JournalFolder").GetValue(journal);
                Require(Directory.Exists(runFolder));
                journalType.GetMethod("WriteFileWithJournal").Invoke(journal, new object[] { Path.Combine(targetRoot, "a.txt"), System.Text.Encoding.UTF8.GetBytes("hello"), "" });
                journalType.GetMethod("Commit").Invoke(journal, null);
                Require(!Directory.Exists(runFolder));

                // 6. ExcelAddIn and OutlookAddIn AfterStartup connection + UserClosed disconnection clear addIn.Object cleanly
                Array custom = Array.CreateInstance(typeof(object), 0);
                var xlApp = new FakeCom();
                var xlAddInInst = new FakeCom().Value("Object", null);
                object xlAddIn = Create("Excel", "ExcelAddIn");
                ((IDTExtensibility2)xlAddIn).OnConnection(xlApp, ext_ConnectMode.ext_cm_AfterStartup, xlAddInInst, ref custom);
                Require(ReferenceEquals(xlAddInInst.Values["Object"], xlAddIn));
                ((IDTExtensibility2)xlAddIn).OnDisconnection(ext_DisconnectMode.ext_dm_UserClosed, ref custom);
                Require(xlAddInInst.Values["Object"] == null);

                var olApp = new FakeCom().Value("Explorers", new FakeList());
                var olAddInInst = new FakeCom().Value("Object", null);
                object olAddIn = Create("Outlook", "OutlookAddIn");
                ((IDTExtensibility2)olAddIn).OnConnection(olApp, ext_ConnectMode.ext_cm_AfterStartup, olAddInInst, ref custom);
                Require(ReferenceEquals(olAddInInst.Values["Object"], olAddIn));
                ((IDTExtensibility2)olAddIn).OnDisconnection(ext_DisconnectMode.ext_dm_UserClosed, ref custom);
                Require(olAddInInst.Values["Object"] == null);
            }
            finally
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }
        }

        private sealed class FakeExcelFinanceHarness
        {
            public readonly Dictionary<string, FakeCom> Styles = new Dictionary<string, FakeCom>(StringComparer.OrdinalIgnoreCase);
            public readonly Dictionary<string, FakeCom> CustomProps = new Dictionary<string, FakeCom>(StringComparer.OrdinalIgnoreCase);
            public readonly Dictionary<int, int> PaletteWrites = new Dictionary<int, int>();
            public readonly List<string> AssignedTransientFormats = new List<string>();
            public int TransientStylesAdded;
            public int TransientStylesDeleted;
            public readonly FakeCom Cell;
            public readonly FakeCom Workbook;
            public readonly FakeCom App;

            public FakeExcelFinanceHarness(string fullName, string name)
            {
                var stylesList = new FakeCom
                {
                    OnEnumerate = () => Styles.Values.ToList().GetEnumerator(),
                    OnIndex = args =>
                    {
                        string key = Convert.ToString(args[0]);
                        if (!Styles.TryGetValue(key, out FakeCom found)) throw new KeyNotFoundException(key);
                        return found;
                    }
                };
                stylesList.Method("Add", args =>
                {
                    string styleName = Convert.ToString(args[0]);
                    bool isTransient = styleName.StartsWith("__OKOSilentFmt_", StringComparison.Ordinal);
                    if (isTransient) TransientStylesAdded++;
                    FakeCom st = null;
                    st = new FakeCom()
                        .Value("Name", styleName)
                        .Value("IncludeNumber", true)
                        .Value("IncludeFont", false)
                        .Value("IncludeAlignment", false)
                        .Value("IncludeBorder", false)
                        .Value("IncludePatterns", false)
                        .Value("IncludeProtection", false)
                        .Value("NumberFormat", "General");
                    st.OnSet = (prop, val) =>
                    {
                        st.Values[prop] = val;
                        if (isTransient && prop == "NumberFormat") AssignedTransientFormats.Add(Convert.ToString(val));
                    };
                    st.Method("Delete", _ =>
                    {
                        Styles.Remove(styleName);
                        if (isTransient) TransientStylesDeleted++;
                        return null;
                    });
                    Styles[styleName] = st;
                    return st;
                });

                var propsObj = new FakeCom
                {
                    OnIndex = args =>
                    {
                        string key = Convert.ToString(args[0]);
                        if (!CustomProps.TryGetValue(key, out FakeCom found)) throw new KeyNotFoundException(key);
                        return found;
                    }
                };
                propsObj.Method("Add", args =>
                {
                    string key = Convert.ToString(args[0]);
                    object val = args[3];
                    FakeCom p = null;
                    p = new FakeCom().Value("Name", key).Value("Value", val)
                        .Method("Delete", _ => { CustomProps.Remove(key); return null; });
                    CustomProps[key] = p;
                    return p;
                });

                var colorsObj = new FakeCom
                {
                    OnSetIndex = (args, val) => { PaletteWrites[Convert.ToInt32(args[0])] = Convert.ToInt32(val); },
                    OnIndex = args => PaletteWrites.TryGetValue(Convert.ToInt32(args[0]), out int c) ? (object)c : 0
                };

                Workbook = new FakeCom()
                    .Value("Name", name)
                    .Value("FullName", fullName)
                    .Value("Styles", stylesList)
                    .Value("CustomDocumentProperties", propsObj)
                    .Value("Colors", colorsObj);

                var ws = new FakeCom().Value("Name", "Sheet1").Value("Parent", Workbook).Value("FilterMode", false);
                Cell = new FakeCom()
                    .Value("NumberFormat", "General")
                    .Value("Address", "$A$1")
                    .Value("Worksheet", ws)
                    .Value("CountLarge", 1L);
                Cell.Value("Areas", new FakeList(Cell));
                Cell.Value("Cells", new FakeList(Cell));

                var win = new FakeCom().Value("Hwnd", 101);
                App = new FakeCom()
                    .Value("ActiveWorkbook", Workbook)
                    .Value("ActiveWindow", win)
                    .Value("Selection", Cell)
                    .Value("ScreenUpdating", true);
            }
        }

        private static void ExcelFinanceSilentAndFirstClickPrompt()
        {
            string prevData = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            string isolatedData = Path.Combine(Path.GetDirectoryName(_payload), "fin_silent_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(isolatedData);
            Environment.SetEnvironmentVariable("OKO_DATA_DIR", isolatedData);
            try
            {
                // 1. Cancel aborts first click without mutating cell, styles, palette, or Negatives cycle state
                var h1 = new FakeExcelFinanceHarness(@"C:\Temp\BookCancel.xlsx", "BookCancel.xlsx");
                object ctrl1 = Create("Excel", "ExcelController", h1.App);
                int promptCount = 0;
                UiPrompts.AutomationHook = new FinancePromptHook(() =>
                {
                    promptCount++;
                    return new FinanceFormatPromptResult { Action = FinanceFormatPromptAction.Cancel };
                });
                Call(ctrl1, "ExecuteFormatAction", "Negatives");
                Require(promptCount == 1);
                Require(Convert.ToString(h1.Cell.Values["NumberFormat"]) == "General");
                Require(h1.Styles.Count == 0 && h1.PaletteWrites.Count == 0 && h1.CustomProps.Count == 0);

                // Subsequent click choosing FormatSelectionOnly must start at Negatives cycle index 0 (Parentheses)
                UiPrompts.AutomationHook = new FinancePromptHook(() =>
                {
                    promptCount++;
                    return new FinanceFormatPromptResult { Action = FinanceFormatPromptAction.FormatSelectionOnly };
                });
                Call(ctrl1, "ExecuteFormatAction", "Negatives");
                Require(promptCount == 2);
                Require(Convert.ToString(h1.Cell.Values["NumberFormat"]).Contains("(#,##0"));
                // FormatSelectionOnly keeps zero workbook metadata pollution (remembered in memory for this session only)
                Require(h1.CustomProps.Count == 0);
                Require(h1.Styles.Count == 0 && h1.PaletteWrites.Count == 0);

                // Second click on same workbook must NOT prompt again
                Call(ctrl1, "ExecuteFormatAction", "Decimals");
                Require(promptCount == 2);

                // 2. NumberFormatsOnly branch: registers all 49 distinct formats (including bn) via transient style, leaves 0 styles & 0 palette writes
                var h2 = new FakeExcelFinanceHarness(@"C:\Temp\BookSilent.xlsx", "BookSilent.xlsx");
                object ctrl2 = Create("Excel", "ExcelController", h2.App);
                int promptCount2 = 0;
                UiPrompts.AutomationHook = new FinancePromptHook(() =>
                {
                    promptCount2++;
                    return new FinanceFormatPromptResult { Action = FinanceFormatPromptAction.NumberFormatsOnly };
                });
                Call(ctrl2, "ExecuteFormatAction", "ScaleMillions");
                Require(promptCount2 == 1);
                Require(h2.TransientStylesAdded == 1 && h2.TransientStylesDeleted == 1);
                Require(h2.Styles.Count == 0 && h2.PaletteWrites.Count == 0);
                Require(h2.AssignedTransientFormats.Count == 49);
                Require(h2.AssignedTransientFormats.Contains("#,##0.0000_);(#,##0.0000);\"-\"_);@_)"));
                Require(h2.AssignedTransientFormats.Contains("#,##0.00,,,\"bn\"_);(#,##0.00,,,\"bn\");\"-\"_);@_)"));
                Require(h2.AssignedTransientFormats.Contains("#,##0.0,,,\"bn\"_);(#,##0.0,,,\"bn\");\"-\"_);@_)"));
                Require(h2.AssignedTransientFormats.Contains("#,##0,,,\"bn\"_);(#,##0,,,\"bn\");\"-\"_);@_)"));
                Require(h2.AssignedTransientFormats.Contains("[Black]#,##0.00,,\"m\"_);[Red](#,##0.00,,\"m\");[Black]\"-\"_);[Magenta]@_)"));
                Require(h2.AssignedTransientFormats.Contains("[Black]#,##0.00,,,\"bn\"_);[Red](#,##0.00,,,\"bn\");[Black]\"-\"_);[Magenta]@_)"));
                Require(Convert.ToString(h2.CustomProps["OKOFinanceFormatMode"].Values["Value"]) == "Silent");
                Require(Convert.ToString(h2.Cell.Values["NumberFormat"]).Contains("\"m\""));

                // Second click in same session must not re-prompt or re-register
                Call(ctrl2, "ExecuteFormatAction", "Decimals");
                Require(promptCount2 == 1 && h2.TransientStylesAdded == 1);

                // Simulate close + reopen (CustomDocumentProperty preserved on workbook): must NOT prompt, and silently refreshes Ctrl+1 once
                Call(ctrl2, "OnWorkbookClosing", h2.Workbook);
                Call(ctrl2, "ExecuteFormatAction", "ScaleThousands");
                Require(promptCount2 == 1 && h2.TransientStylesAdded == 2 && h2.TransientStylesDeleted == 2 && h2.Styles.Count == 0 && h2.PaletteWrites.Count == 0);

                // 3. FinanceStyles branch: installs all 26 __* styles without clobbering workbook palette slots 10 & 11 + formats selection
                var h3 = new FakeExcelFinanceHarness(@"C:\Temp\BookStyles.xlsx", "BookStyles.xlsx");
                object ctrl3 = Create("Excel", "ExcelController", h3.App);
                int promptCount3 = 0;
                UiPrompts.AutomationHook = new FinancePromptHook(() =>
                {
                    promptCount3++;
                    return new FinanceFormatPromptResult { Action = FinanceFormatPromptAction.FinanceStyles };
                });
                Call(ctrl3, "ExecuteFormatAction", "ScaleThousands");
                Require(promptCount3 == 1 && h3.Styles.Count == 26 && h3.Styles.ContainsKey("__0.0m"));
                Require(h3.PaletteWrites.Count == 0);
                Require(Convert.ToString(h3.CustomProps["OKOFinanceFormatMode"].Values["Value"]) == "Styles");
                Require(Convert.ToString(h3.Cell.Values["NumberFormat"]).Contains("\"k\""));

                // 4. Existing workbook already carrying a __* style (no CustomDocumentProperty) must NOT prompt
                var h4 = new FakeExcelFinanceHarness(@"C:\Temp\BookLegacyStyles.xlsx", "BookLegacyStyles.xlsx");
                h4.Styles["__0.0m"] = new FakeCom().Value("Name", "__0.0m");
                object ctrl4 = Create("Excel", "ExcelController", h4.App);
                int promptCount4 = 0;
                UiPrompts.AutomationHook = new FinancePromptHook(() =>
                {
                    promptCount4++;
                    return new FinanceFormatPromptResult { Action = FinanceFormatPromptAction.Cancel };
                });
                Call(ctrl4, "ExecuteFormatAction", "ScaleMillions");
                Require(promptCount4 == 0 && Convert.ToString(h4.Cell.Values["NumberFormat"]).Contains("\"m\""));

                // 5. Pressing an OKO Formats button when scope target is unavailable (e.g. TableColumn outside a table) still prompts to set up Silent/Styles instead of being disabled
                var h5 = new FakeExcelFinanceHarness(@"C:\Temp\BookOutOfScope.xlsx", "BookOutOfScope.xlsx");
                object ctrl5 = Create("Excel", "ExcelController", h5.App);
                Call(ctrl5, "SetScopeByTag", "TableColumn");
                int promptCount5 = 0;
                UiPrompts.AutomationHook = new FinancePromptHook(() =>
                {
                    promptCount5++;
                    return new FinanceFormatPromptResult { Action = FinanceFormatPromptAction.NumberFormatsOnly };
                });
                Call(ctrl5, "ExecuteFormatAction", "ScaleThousands");
                Require(promptCount5 == 1 && h5.TransientStylesAdded == 1 && h5.AssignedTransientFormats.Count == 49);
                Require(Convert.ToString(h5.CustomProps["OKOFinanceFormatMode"].Values["Value"]) == "Silent");
            }
            finally
            {
                UiPrompts.AutomationHook = null;
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", prevData);
                try { Directory.Delete(isolatedData, true); } catch { }
            }
        }

        private static void ExcelFinancePromptRememberAndReset()
        {
            string prevData = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            string isolatedData = Path.Combine(Path.GetDirectoryName(_payload), "fin_pref_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(isolatedData);
            Environment.SetEnvironmentVariable("OKO_DATA_DIR", isolatedData);
            try
            {
                // Workbook 1: pick NumberFormatsOnly + RememberForFutureWorkbooks = true
                var h1 = new FakeExcelFinanceHarness(@"C:\Temp\Pref1.xlsx", "Pref1.xlsx");
                object ctrl1 = Create("Excel", "ExcelController", h1.App);
                int prompts = 0;
                UiPrompts.AutomationHook = new FinancePromptHook(() =>
                {
                    prompts++;
                    return new FinanceFormatPromptResult
                    {
                        Action = FinanceFormatPromptAction.NumberFormatsOnly,
                        RememberForFutureWorkbooks = true
                    };
                });
                Call(ctrl1, "ExecuteFormatAction", "ScaleMillions");
                Require(prompts == 1);
                Require((bool)ctrl1.GetType().GetProperty("HasRememberedFinanceFormatPreference").GetValue(ctrl1));
                Require(((string)Call(ctrl1, "GetFinancePromptPrefLabel")).Contains("Finance Silent"));

                // Workbook 2 in a brand-new controller (reloading settings.json): must auto-use Silent with 0 prompts
                var h2 = new FakeExcelFinanceHarness(@"C:\Temp\Pref2.xlsx", "Pref2.xlsx");
                object ctrl2 = Create("Excel", "ExcelController", h2.App);
                Call(ctrl2, "ExecuteFormatAction", "ScaleThousands");
                Require(prompts == 1);
                Require(h2.TransientStylesAdded == 1 && h2.TransientStylesDeleted == 1 && h2.Styles.Count == 0 && h2.PaletteWrites.Count == 0);
                Require(Convert.ToString(h2.CustomProps["OKOFinanceFormatMode"].Values["Value"]) == "Silent");

                // Reset remembered preference -> Workbook 3 must prompt again
                Call(ctrl2, "ExecuteStyleAction", "ResetFinanceFormatPrompt");
                Require(!(bool)ctrl2.GetType().GetProperty("HasRememberedFinanceFormatPreference").GetValue(ctrl2));
                Require(((string)Call(ctrl2, "GetFinancePromptPrefLabel")).Contains("Ask per workbook"));

                var h3 = new FakeExcelFinanceHarness(@"C:\Temp\Pref3.xlsx", "Pref3.xlsx");
                object ctrl3 = Create("Excel", "ExcelController", h3.App);
                Call(ctrl3, "ExecuteFormatAction", "Decimals");
                Require(prompts == 2);
            }
            finally
            {
                UiPrompts.AutomationHook = null;
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", prevData);
                try { Directory.Delete(isolatedData, true); } catch { }
            }
        }

        private sealed class RibbonSpy : IRibbonUI
        {
            public int FullInvalidations { get; private set; }
            public HashSet<string> InvalidatedControls { get; } = new HashSet<string>(StringComparer.Ordinal);
            public void Invalidate() { FullInvalidations++; }
            public void InvalidateControl(string controlId) { if (!string.IsNullOrEmpty(controlId)) InvalidatedControls.Add(controlId); }
            public void InvalidateControlMso(string controlId) { }
            public void ActivateTab(string controlId) { }
            public void ActivateTabMso(string controlId) { }
            public void ActivateTabQ(string controlId, string ns) { }
        }

        private static void RequireComSinkExposesEventAndDispatch(object sink, Guid eventIid)
        {
            Guid dispatchIid = new Guid("00020400-0000-0000-C000-000000000046");
            IntPtr unk = Marshal.GetIUnknownForObject(sink);
            try
            {
                int hrEvent = Marshal.QueryInterface(unk, ref eventIid, out IntPtr pEvent);
                if (pEvent != IntPtr.Zero) Marshal.Release(pEvent);
                int hrDisp = Marshal.QueryInterface(unk, ref dispatchIid, out IntPtr pDisp);
                if (pDisp != IntPtr.Zero) Marshal.Release(pDisp);
                Require(hrEvent == 0 && hrDisp == 0);
            }
            finally
            {
                Marshal.Release(unk);
            }
        }

        private static void ExcelSelectionChangeResetsTogglesAndComSinksExposeIDispatch()
        {
            string prevData = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            string isolatedData = Path.Combine(Path.GetDirectoryName(_payload), "sel_reset_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(isolatedData);
            Environment.SetEnvironmentVariable("OKO_DATA_DIR", isolatedData);
            try
            {
                var h = new FakeExcelFinanceHarness(@"C:\Temp\ToggleReset.xlsx", "ToggleReset.xlsx");
                // Pre-mark FinanceStyles so OKO Formats clicks run directly without setup prompts
                h.Styles["__0.0m"] = new FakeCom().Value("Name", "__0.0m");
                object ws = h.Cell.Values["Worksheet"];
                var cellA1 = h.Cell;
                var cellB1 = new FakeCom()
                    .Value("NumberFormat", "General")
                    .Value("Address", "$B$1")
                    .Value("Worksheet", ws)
                    .Value("CountLarge", 1L);
                cellB1.Value("Areas", new FakeList(cellB1));

                object ctrl = Create("Excel", "ExcelController", h.App);
                var spy = new RibbonSpy();
                Call(ctrl, "OnRibbonLoad", spy);

                // 1. Verify Excel & Outlook COM event sinks expose both their event IID and IDispatch (prevents E_NOINTERFACE / silent Unadvised sinks)
                object excelSink = Activator.CreateInstance(
                    TypeFor("Excel", "ExcelAppEventsSink"),
                    BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance,
                    null, new[] { ctrl }, null);
                RequireComSinkExposesEventAndDispatch(excelSink, new Guid("00024413-0000-0000-C000-000000000046"));

                object olExplorersSink = Activator.CreateInstance(
                    TypeFor("Outlook", "OutlookExplorersSink"),
                    BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance,
                    null, new object[] { null }, null);
                RequireComSinkExposesEventAndDispatch(olExplorersSink, new Guid("00063078-0000-0000-C000-000000000046"));

                object olExplorerSink = Activator.CreateInstance(
                    TypeFor("Outlook", "OutlookExplorerSink"),
                    BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance,
                    null, new object[] { null, null, IntPtr.Zero, null }, null);
                RequireComSinkExposesEventAndDispatch(olExplorerSink, new Guid("0006300F-0000-0000-C000-000000000046"));

                // 2. Click Negatives on A1 -> advances to Negatives (-); click to B1 (fires SheetSelectionChange) -> resets to Negatives ( ) and invalidates Home + OKO controls
                Require((string)Call(ctrl, "GetNegativesButtonLabel") == "Negatives ( )");
                Call(ctrl, "ExecuteFormatAction", "Negatives");
                Require((string)Call(ctrl, "GetNegativesButtonLabel") == "Negatives (-)");

                spy.InvalidatedControls.Clear();
                h.App.Value("Selection", cellB1);
                Call(excelSink, "SheetSelectionChange", ws, cellB1);
                Require(spy.InvalidatedControls.Contains("homeNegatives") && spy.InvalidatedControls.Contains("homePercent") &&
                    spy.InvalidatedControls.Contains("homeMillions") && spy.InvalidatedControls.Contains("homeDecimals") &&
                    spy.InvalidatedControls.Contains("btnPercent") && spy.InvalidatedControls.Contains("btnCurrency"));
                Require((string)Call(ctrl, "GetNegativesButtonLabel") == "Negatives ( )");

                // Clicking back to A1 stays reset at Negatives ( )
                h.App.Value("Selection", cellA1);
                Call(excelSink, "SheetSelectionChange", ws, cellA1);
                Require((string)Call(ctrl, "GetNegativesButtonLabel") == "Negatives ( )");

                // 3. Percent toggle on A1 cycles .00% -> 0% -> .0% and resets cleanly on moving to B1 (General)
                cellA1.Value("NumberFormat", "General");
                Call(excelSink, "SheetSelectionChange", ws, cellA1);
                Require((string)Call(ctrl, "GetPercentButtonLabel") == "Percent (.00%)");
                Call(ctrl, "ExecuteFormatAction", "Percent");
                Require(Convert.ToString(cellA1.Values["NumberFormat"]) == "#,##0.00%_);(#,##0.00%);\"-\"_);@_)");
                Require((string)Call(ctrl, "GetPercentButtonLabel") == "Percent (0%)");
                Call(ctrl, "ExecuteFormatAction", "Percent");
                Require(Convert.ToString(cellA1.Values["NumberFormat"]) == "#,##0%_);(#,##0%);\"-\"_);@_)");
                Require((string)Call(ctrl, "GetPercentButtonLabel") == "Percent (.0%)");

                h.App.Value("Selection", cellB1);
                Call(excelSink, "SheetSelectionChange", ws, cellB1);
                Require((string)Call(ctrl, "GetPercentButtonLabel") == "Percent (.00%)");
                Call(ctrl, "ExecuteFormatAction", "Percent");
                Require(Convert.ToString(cellB1.Values["NumberFormat"]) == "#,##0.00%_);(#,##0.00%);\"-\"_);@_)");

                // 4. Millions toggle on A1 resets to Millions (m) when clicking to another unscaled cell B1
                cellA1.Value("NumberFormat", "General");
                cellB1.Value("NumberFormat", "General");
                h.App.Value("Selection", cellA1);
                Call(excelSink, "SheetSelectionChange", ws, cellA1);
                Call(ctrl, "ExecuteFormatAction", "ScaleMillions");
                Require((string)Call(ctrl, "GetScaleButtonLabel", 2) == "Millions (no suffix)");

                h.App.Value("Selection", cellB1);
                Call(excelSink, "SheetSelectionChange", ws, cellB1);
                Require((string)Call(ctrl, "GetScaleButtonLabel", 2) == "Millions (m)");
            }
            finally
            {
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", prevData);
                try { Directory.Delete(isolatedData, true); } catch { }
            }
        }

        private static void ExcelCopyReferenceQuoteToggleAndMultiAreaMultiSheet()
        {
            string prevData = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            string isolatedData = Path.Combine(Path.GetDirectoryName(_payload), "copy_ref_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(isolatedData);
            Environment.SetEnvironmentVariable("OKO_DATA_DIR", isolatedData);
            try
            {
                bool InvokeBuildRef(object controller, bool asFormula, out string formatted)
                {
                    object[] args = new object[] { asFormula, null };
                    MethodInfo mi = controller.GetType().GetMethod("TryBuildReferenceForSelection", BindingFlags.NonPublic | BindingFlags.Public | BindingFlags.Instance);
                    bool ok = (bool)mi.Invoke(controller, args);
                    formatted = (string)args[1];
                    return ok;
                }

                var wb = new FakeCom().Value("Name", "Model.xlsx");
                var wsMain = new FakeCom().Value("Name", "O'Brien Summary").Value("Parent", wb);
                var wsJan = new FakeCom().Value("Name", "Jan").Value("Parent", wb);
                var wsFeb = new FakeCom().Value("Name", "Feb").Value("Parent", wb);

                var area1 = new FakeCom().Value("Address", "$A$1:$B$3").Value("Worksheet", wsMain).Value("CountLarge", 6L);
                area1.Value("Areas", new FakeList(area1));
                var area2 = new FakeCom().Value("Address", "$D$5").Value("Worksheet", wsMain).Value("CountLarge", 1L);
                area2.Value("Areas", new FakeList(area2));
                var multiRng = new FakeCom().Value("Address", "$A$1:$B$3,$D$5").Value("Worksheet", wsMain).Value("CountLarge", 7L)
                    .Value("Areas", new FakeList(area1, area2));

                var win = new FakeCom().Value("Hwnd", 77).Value("SelectedSheets", new FakeList(wsMain));
                var app = new FakeCom().Value("ActiveWorkbook", wb).Value("ActiveWindow", win).Value("Selection", area1);

                object ctrl = Create("Excel", "ExcelController", app);

                // 1. Default single quotes ON
                Require((bool)ctrl.GetType().GetProperty("QuoteSheetNameInReference").GetValue(ctrl));
                Require(InvokeBuildRef(ctrl, asFormula: false, out string singleQuoted) && singleQuoted == "'O''Brien Summary'!A1:B3");

                // 2. Toggle single quotes OFF and verify persistence across controller reload
                Call(ctrl, "SetQuoteSheetNameInReference", false);
                object ctrlReloaded = Create("Excel", "ExcelController", app);
                Require(!(bool)ctrlReloaded.GetType().GetProperty("QuoteSheetNameInReference").GetValue(ctrlReloaded));
                Require(InvokeBuildRef(ctrlReloaded, asFormula: false, out string singleUnquoted) && singleUnquoted == "O'Brien Summary!A1:B3");
                // Formula reference must still keep Excel-valid single quoting
                Require(InvokeBuildRef(ctrlReloaded, asFormula: true, out string formulaQuoted) && formulaQuoted == "='O''Brien Summary'!A1:B3");

                // 3. Multi-area selection on one sheet: repeats sheet name on every area (both quotes OFF and ON); formula stays single-area
                app.Value("Selection", multiRng);
                Require(InvokeBuildRef(ctrlReloaded, asFormula: false, out string multiUnquoted) && multiUnquoted == "O'Brien Summary!A1:B3, O'Brien Summary!D5");
                Require(!InvokeBuildRef(ctrlReloaded, asFormula: true, out _));

                Call(ctrlReloaded, "SetQuoteSheetNameInReference", true);
                Require(InvokeBuildRef(ctrlReloaded, asFormula: false, out string multiQuoted) && multiQuoted == "'O''Brien Summary'!A1:B3, 'O''Brien Summary'!D5");

                // 4. Grouped worksheets + multi-area: repeats each sheet name per area in tab order; formula rejects grouped sheets
                win.Value("SelectedSheets", new FakeList(wsJan, wsFeb));
                Require(InvokeBuildRef(ctrlReloaded, asFormula: false, out string groupedQuoted) && groupedQuoted == "'Jan'!A1:B3, 'Jan'!D5, 'Feb'!A1:B3, 'Feb'!D5");
                Call(ctrlReloaded, "SetQuoteSheetNameInReference", false);
                Require(InvokeBuildRef(ctrlReloaded, asFormula: false, out string groupedUnquoted) && groupedUnquoted == "Jan!A1:B3, Jan!D5, Feb!A1:B3, Feb!D5");
                app.Value("Selection", area1);
                Require(!InvokeBuildRef(ctrlReloaded, asFormula: true, out _));
            }
            finally
            {
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", prevData);
                try { Directory.Delete(isolatedData, true); } catch { }
            }
        }

        private static void ExcelModelStylesOverwriteBuiltInsAndMigrateLegacyStyles()
        {
            FakeCom MakeFakeStyle(string name, int fillOle = 16777215, int fillPattern = -4142, int fontOle = 0)
            {
                var font = new FakeCom()
                    .Value("Name", "Calibri").Value("Size", 11.0).Value("Bold", false).Value("Italic", false)
                    .Value("Color", fontOle).Value("Underline", -4142).Value("TintAndShade", 0.0);
                var borderDict = new Dictionary<int, FakeCom>();
                var borders = new FakeCom
                {
                    OnIndex = args =>
                    {
                        int side = Convert.ToInt32(args[0]);
                        if (!borderDict.TryGetValue(side, out FakeCom b))
                        {
                            b = new FakeCom().Value("LineStyle", -4142).Value("Weight", 2).Value("Color", 0);
                            borderDict[side] = b;
                        }
                        return b;
                    }
                };
                return new FakeCom()
                    .Value("Name", name)
                    .Value("IncludeNumber", false)
                    .Value("IncludeFont", true)
                    .Value("IncludeAlignment", false)
                    .Value("IncludeBorder", true)
                    .Value("IncludePatterns", true)
                    .Value("IncludeProtection", false)
                    .Value("NumberFormat", "General")
                    .Value("Font", font)
                    .Value("Interior", new FakeCom().Value("Pattern", fillPattern).Value("Color", fillOle).Value("TintAndShade", 0.0))
                    .Value("Borders", borders);
            }

            FakeCom BuildWorkbook(bool withLegacyStyles, bool protectSheet,
                out Dictionary<string, FakeCom> styleMap,
                out Dictionary<string, FakeCom> customProps,
                out List<FakeCom> xmlParts,
                out FakeCom legacyCell1,
                out FakeCom legacyCell2)
            {
                var stylesDict = new Dictionary<string, FakeCom>(StringComparer.OrdinalIgnoreCase);
                styleMap = stylesDict;
                // Populate all 19 Excel built-in Quick Styles (including the 15 overlapping model styles) with distinct default Excel colours
                int origInputFillOle = ColorPalette.ToOleColor(System.Drawing.Color.FromArgb(0xFF, 0xCC, 0x99)); // Excel default peach Input
                foreach (var spec in ModelStyleCatalog.BuiltInQuickStyles)
                {
                    int fill = spec.Name == "Input" ? origInputFillOle : 16777215;
                    int pat = spec.Name == "Input" ? 1 : -4142;
                    stylesDict[spec.Name] = MakeFakeStyle(spec.Name, fill, pat, 0);
                }

                if (withLegacyStyles)
                {
                    stylesDict["A_Input"] = MakeFakeStyle("A_Input");
                    stylesDict["A_Link Same"] = MakeFakeStyle("A_Link Same");
                }

                var stylesObj = new FakeCom
                {
                    OnEnumerate = () => stylesDict.Values.ToList().GetEnumerator(),
                    OnIndex = args =>
                    {
                        string k = Convert.ToString(args[0]);
                        if (!stylesDict.TryGetValue(k, out FakeCom found)) throw new KeyNotFoundException(k);
                        return found;
                    }
                };
                stylesObj.Method("Add", args =>
                {
                    string name = Convert.ToString(args[0]);
                    FakeCom st = MakeFakeStyle(name);
                    st.Method("Delete", _ => { stylesDict.Remove(name); return null; });
                    stylesDict[name] = st;
                    return st;
                });
                foreach (string k in stylesDict.Keys.ToList())
                {
                    string captured = k;
                    stylesDict[captured].Method("Delete", _ => { stylesDict.Remove(captured); return null; });
                }

                var propsDict = new Dictionary<string, FakeCom>(StringComparer.OrdinalIgnoreCase);
                customProps = propsDict;
                if (withLegacyStyles)
                {
                    var legProp = new FakeCom().Value("Name", "OkelyModelStylePrefix").Value("Value", "A_");
                    legProp.Method("Delete", _ => { propsDict.Remove("OkelyModelStylePrefix"); return null; });
                    propsDict["OkelyModelStylePrefix"] = legProp;
                }
                var propsObj = new FakeCom
                {
                    OnIndex = args =>
                    {
                        string k = Convert.ToString(args[0]);
                        if (!propsDict.TryGetValue(k, out FakeCom found)) throw new KeyNotFoundException(k);
                        return found;
                    }
                };
                propsObj.Method("Add", args =>
                {
                    string k = Convert.ToString(args[0]);
                    object v = args[3];
                    var p = new FakeCom().Value("Name", k).Value("Value", v);
                    p.Method("Delete", _ => { propsDict.Remove(k); return null; });
                    propsDict[k] = p;
                    return p;
                });

                var xmlList = new List<FakeCom>();
                xmlParts = xmlList;
                var partsObj = new FakeCom
                {
                    OnGet = n => n == "Count" ? (object)xmlList.Count : null,
                    OnIndex = args => xmlList[Convert.ToInt32(args[0]) - 1]
                };
                partsObj.Method("Add", args =>
                {
                    string xml = Convert.ToString(args[0]);
                    FakeCom item = null;
                    item = new FakeCom()
                        .Value("NamespaceURI", "urn:oko:excel:profile-quick-styles:v1")
                        .Value("XML", xml)
                        .Method("Delete", _ => { xmlList.Remove(item); return null; });
                    xmlList.Add(item);
                    return item;
                });

                FakeCom MakeCell(string initialStyle, string formula, string numFmt)
                {
                    var cell = new FakeCom().Value("Formula", formula).Value("NumberFormat", numFmt);
                    cell.Values["Style"] = stylesDict[initialStyle];
                    cell.OnSet = (prop, val) =>
                    {
                        if (prop == "Style" && val is string styleName)
                        {
                            cell.Values["Style"] = stylesDict[styleName];
                        }
                        else
                        {
                            cell.Values[prop] = val;
                        }
                    };
                    return cell;
                }

                legacyCell1 = withLegacyStyles ? MakeCell("A_Link Same", "=1+1", "0.00") : MakeCell("Normal", "", "General");
                legacyCell2 = withLegacyStyles ? MakeCell("A_Input", "123", "#,##0") : MakeCell("Normal", "", "General");
                var used = new FakeCom().Value("CountLarge", 2L).Value("Cells", new FakeList(legacyCell1, legacyCell2));
                var ws = new FakeCom().Value("Name", "Sheet1").Value("ProtectContents", protectSheet).Value("UsedRange", used);

                // Fake Excel Page Layout -> Colors (12 MsoThemeColorSchemeIndex slots, distinct purple Accent1 #6B21A8)
                var themeSlots = new Dictionary<int, FakeCom>();
                var initialTheme = new WorkbookThemeColors
                {
                    Accent1 = System.Drawing.Color.FromArgb(0x6B, 0x21, 0xA8),
                    Accent2 = System.Drawing.Color.FromArgb(0x0F, 0x76, 0x6E)
                };
                System.Drawing.Color[] initialArr = initialTheme.ToSlotArray();
                for (int s = 1; s <= 12; s++)
                {
                    themeSlots[s] = new FakeCom().Value("RGB", ColorPalette.ToOleColor(initialArr[s - 1]));
                }
                int themeLoads = 0;
                var themeScheme = new FakeCom()
                    .Value("_LoadCount", 0)
                    .Value("_Slots", themeSlots)
                    .Method("Colors", args => themeSlots[Convert.ToInt32(args[0])])
                    .Method("Load", args =>
                    {
                        themeLoads++;
                        string xmlPath = Convert.ToString(args[0]);
                        var xdoc = XDocument.Load(xmlPath);
                        string[] tags = { "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink" };
                        for (int idx = 0; idx < tags.Length; idx++)
                        {
                            var srgb = xdoc.Descendants().First(e => e.Name.LocalName == tags[idx]).Descendants().First(e => e.Name.LocalName == "srgbClr");
                            ColorPalette.TryParseHex("#" + (string)srgb.Attribute("val"), out System.Drawing.Color parsedCol);
                            themeSlots[idx + 1].Values["RGB"] = ColorPalette.ToOleColor(parsedCol);
                        }
                        return null;
                    });
                themeScheme.OnGet = prop => prop == "_LoadCount" ? (object)themeLoads : null;
                var themeObj = new FakeCom().Value("ThemeColorScheme", themeScheme);

                return new FakeCom()
                    .Value("Name", "ModelBook.xlsx")
                    .Value("FullName", @"C:\Temp\ModelBook.xlsx")
                    .Value("Styles", stylesObj)
                    .Value("Theme", themeObj)
                    .Value("CustomDocumentProperties", propsObj)
                    .Value("CustomXMLParts", partsObj)
                    .Value("Worksheets", new FakeList(ws));
            }

            try
            {
                int wbPurpleOle = ColorPalette.ToOleColor(System.Drawing.Color.FromArgb(0x6B, 0x21, 0xA8));
                int okoPrimaryOle = ColorPalette.ToOleColor(ColorPalette.CreateNeutralDefault().GetColor(SwatchKind.Primary));

                // 1. Fresh workbook + OverwriteWorkbookTheme: 0 collision prompts, overwrites Page Layout -> Colors, creates 27 _* styles + overwrites 15 built-ins, saves theme backup
                var wb1 = BuildWorkbook(withLegacyStyles: false, protectSheet: false, out var styles1, out var props1, out var xml1, out _, out _);
                int origInputFill = Convert.ToInt32(((FakeCom)styles1["Input"].Values["Interior"]).Values["Color"]);
                var hook1 = new CountingConfirmHook(result: true);
                UiPrompts.AutomationHook = hook1;
                WorkbookThemeColors seenWbTheme = null;
                UiPrompts.AutomationModelStylesColorHandler = (prof, wbTh) => { seenWbTheme = wbTh; return ModelStylesColorChoice.OverwriteWorkbookTheme; };

                var app1 = new FakeCom().Value("ActiveWorkbook", wb1).Value("ScreenUpdating", true);
                object ctrl1 = Create("Excel", "ExcelController", app1);
                Call(ctrl1, "ExecuteStyleAction", "LoadModelStyles");

                Require(hook1.ConfirmCount == 0); // Zero popup for Excel's untouched built-in defaults!
                Require(seenWbTheme != null && ColorPalette.ToHex(seenWbTheme.Accent1) == "#6B21A8");
                var scheme1 = (FakeCom)((FakeCom)wb1.Values["Theme"]).Values["ThemeColorScheme"];
                var slots1 = (Dictionary<int, FakeCom>)scheme1.Values["_Slots"];
                Require(Convert.ToInt32(slots1[5].Values["RGB"]) == okoPrimaryOle); // Accent1 overwritten to OKO Primary!
                foreach (var def in ModelStyleCatalog.All)
                {
                    Require(styles1.ContainsKey(def.CompactName));
                }
                foreach (var def in ModelStyleCatalog.BuiltInOverlappingStyles)
                {
                    Require(styles1.ContainsKey(def.UnprefixedName));
                    Require(!Convert.ToBoolean(styles1[def.UnprefixedName].Values["IncludeNumber"]));
                    Require(!Convert.ToBoolean(styles1[def.UnprefixedName].Values["IncludeAlignment"]));
                }
                int updatedInputFill = Convert.ToInt32(((FakeCom)styles1["Input"].Values["Interior"]).Values["Color"]);
                int compactInputFill = Convert.ToInt32(((FakeCom)styles1["_Input"].Values["Interior"]).Values["Color"]);
                Require(updatedInputFill != origInputFill && updatedInputFill == compactInputFill);
                Require(Convert.ToInt32(((FakeCom)styles1["Title"].Values["Interior"]).Values["Color"]) == okoPrimaryOle);
                Require(xml1.Count == 1 && Convert.ToString(xml1[0].Values["XML"]).Contains("<Styles>") && Convert.ToString(xml1[0].Values["XML"]).Contains("themeColors="));
                Require(Convert.ToString(props1["OKOModelStylePrefix"].Values["Value"]) == "_");

                // 2. Second click on same workbook MUST prompt for confirmation (and Cancel leaves styles intact)
                var cancelHook = new CountingConfirmHook(result: false);
                UiPrompts.AutomationHook = cancelHook;
                Call(ctrl1, "ExecuteStyleAction", "LoadModelStyles");
                Require(cancelHook.ConfirmCount == 1);

                // 3. Restore Built-in Excel Styles reverts BOTH Input AND Page Layout -> Colors back to original pre-OKO purple!
                var restoreHook = new CountingConfirmHook(result: true);
                UiPrompts.AutomationHook = restoreHook;
                Call(ctrl1, "ExecuteStyleAction", "ResetProfileQuickStyles");
                Require(restoreHook.ConfirmCount == 0);
                Require(Convert.ToInt32(((FakeCom)styles1["Input"].Values["Interior"]).Values["Color"]) == origInputFill);
                Require(Convert.ToInt32(slots1[5].Values["RGB"]) == wbPurpleOle); // Original purple theme restored!
                Require(xml1.Count == 0);

                // 3b. AdoptWorkbookColors: leaves Page Layout -> Colors untouched, colours Title/H1 with workbook purple, keeps semantic Good/Bad/Input!
                var wbAdopt = BuildWorkbook(withLegacyStyles: false, protectSheet: false, out var stylesAdopt, out _, out _, out _, out _);
                UiPrompts.AutomationHook = new CountingConfirmHook(result: true);
                UiPrompts.AutomationModelStylesColorHandler = (prof, wbTh) => ModelStylesColorChoice.AdoptWorkbookColors;
                object ctrlAdopt = Create("Excel", "ExcelController", new FakeCom().Value("ActiveWorkbook", wbAdopt).Value("ScreenUpdating", true));
                Call(ctrlAdopt, "ExecuteStyleAction", "LoadModelStyles");
                var schemeAdopt = (FakeCom)((FakeCom)wbAdopt.Values["Theme"]).Values["ThemeColorScheme"];
                var slotsAdopt = (Dictionary<int, FakeCom>)schemeAdopt.Values["_Slots"];
                Require(Convert.ToInt32(slotsAdopt[5].Values["RGB"]) == wbPurpleOle); // Workbook theme untouched!
                Require(Convert.ToInt32(((FakeCom)stylesAdopt["_Title"].Values["Interior"]).Values["Color"]) == wbPurpleOle);
                Require(Convert.ToInt32(((FakeCom)stylesAdopt["Title"].Values["Interior"]).Values["Color"]) == wbPurpleOle);
                int expectedGoodFill = ColorPalette.ToOleColor(ProfileConfig.CreateDefault().ResolveColorOrDefault(ProfileConfig.CreateDefault().PositiveFillHex, "#DCFCE7"));
                Require(Convert.ToInt32(((FakeCom)stylesAdopt["_Good"].Values["Interior"]).Values["Color"]) == expectedGoodFill);

                // 3c. OkoProfileStylesOnly: styles use OKO Primary while Page Layout -> Colors remains untouched purple!
                var wbStylesOnly = BuildWorkbook(withLegacyStyles: false, protectSheet: false, out var stylesOnly, out _, out _, out _, out _);
                UiPrompts.AutomationModelStylesColorHandler = (prof, wbTh) => ModelStylesColorChoice.OkoProfileStylesOnly;
                object ctrlStylesOnly = Create("Excel", "ExcelController", new FakeCom().Value("ActiveWorkbook", wbStylesOnly).Value("ScreenUpdating", true));
                Call(ctrlStylesOnly, "ExecuteStyleAction", "LoadModelStyles");
                var slotsOnly = (Dictionary<int, FakeCom>)((FakeCom)((FakeCom)wbStylesOnly.Values["Theme"]).Values["ThemeColorScheme"]).Values["_Slots"];
                Require(Convert.ToInt32(slotsOnly[5].Values["RGB"]) == wbPurpleOle); // Theme untouched!
                Require(Convert.ToInt32(((FakeCom)stylesOnly["_Title"].Values["Interior"]).Values["Color"]) == okoPrimaryOle);

                // 3d. Cancel in colour dialog makes zero changes to styles or theme!
                var wbCancel = BuildWorkbook(withLegacyStyles: false, protectSheet: false, out var stylesCancel, out _, out _, out _, out _);
                UiPrompts.AutomationModelStylesColorHandler = (prof, wbTh) => ModelStylesColorChoice.Cancel;
                object ctrlCancel = Create("Excel", "ExcelController", new FakeCom().Value("ActiveWorkbook", wbCancel).Value("ScreenUpdating", true));
                Call(ctrlCancel, "ExecuteStyleAction", "LoadModelStyles");
                Require(!stylesCancel.ContainsKey("_Title"));

                // 4. Older workbook with legacy A_* styles: cells migrate to _* preserving formulas/formats, A_* styles & OkelyModelStylePrefix deleted
                UiPrompts.AutomationModelStylesColorHandler = (prof, wbTh) => ModelStylesColorChoice.OverwriteWorkbookTheme;
                var wb2 = BuildWorkbook(withLegacyStyles: true, protectSheet: false, out var styles2, out var props2, out _, out var legCell1, out var legCell2);
                var hook2 = new CountingConfirmHook(result: true);
                UiPrompts.AutomationHook = hook2;
                var app2 = new FakeCom().Value("ActiveWorkbook", wb2).Value("ScreenUpdating", true);
                object ctrl2 = Create("Excel", "ExcelController", app2);
                Call(ctrl2, "ExecuteStyleAction", "LoadModelStyles");

                Require(hook2.ConfirmCount == 0);
                Require(styles2.ContainsKey("_Link Same") && styles2.ContainsKey("_Input"));
                Require(!styles2.ContainsKey("A_Link Same") && !styles2.ContainsKey("A_Input"));
                Require(!props2.ContainsKey("OkelyModelStylePrefix"));
                Require(Convert.ToString(((FakeCom)legCell1.Values["Style"]).Values["Name"]) == "_Link Same");
                Require(Convert.ToString(legCell1.Values["Formula"]) == "=1+1");
                Require(Convert.ToString(legCell1.Values["NumberFormat"]) == "0.00");
                Require(Convert.ToString(((FakeCom)legCell2.Values["Style"]).Values["Name"]) == "_Input");

                // 5. Protected worksheet safety: legacy A_* styles are NOT deleted when a sheet is protected (prevents silent reset to Normal)
                var wb3 = BuildWorkbook(withLegacyStyles: true, protectSheet: true, out var styles3, out _, out _, out _, out _);
                var app3 = new FakeCom().Value("ActiveWorkbook", wb3).Value("ScreenUpdating", true);
                object ctrl3 = Create("Excel", "ExcelController", app3);
                Call(ctrl3, "ExecuteStyleAction", "LoadModelStyles");
                Require(styles3.ContainsKey("_Input") && styles3.ContainsKey("A_Input"));
            }
            finally
            {
                UiPrompts.AutomationModelStylesColorHandler = null;
                UiPrompts.AutomationHook = null;
            }
        }

        private static object WordController(FakeCom selection, FakeCom doc)
        {
            var app = new FakeCom().Value("Documents", new FakeList(doc)).Value("ActiveWindow", new FakeCom().Value("Selection", selection).Value("Document", doc));
            return Create("Word", "WordController", app);
        }

        private static void CrossHostTableFormatCopyPastePresetsAndPerHostDefaults()
        {
            const string styledXml =
                "<pkg:package xmlns:pkg=\"http://schemas.microsoft.com/office/2006/xmlPackage\" " +
                "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" " +
                "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
                "<a:clrScheme name=\"Office\"><a:accent1><a:srgbClr val=\"1E3A5F\"/></a:accent1></a:clrScheme>" +
                "<w:styles><w:style w:type=\"table\" w:styleId=\"ExecTbl\"><w:name w:val=\"Exec\"/>" +
                "<w:tblPr><w:tblBorders><w:top w:val=\"none\"/><w:bottom w:val=\"none\"/><w:left w:val=\"none\"/><w:right w:val=\"none\"/>" +
                "<w:insideH w:val=\"single\" w:sz=\"4\" w:color=\"CBD5E1\"/><w:insideV w:val=\"single\" w:sz=\"4\" w:color=\"CBD5E1\"/></w:tblBorders>" +
                "<w:tblCellMar><w:top w:w=\"60\" w:type=\"dxa\"/><w:bottom w:w=\"60\" w:type=\"dxa\"/><w:left w:w=\"120\" w:type=\"dxa\"/><w:right w:w=\"120\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr>" +
                "<w:tblStylePr w:type=\"firstRow\"><w:tcPr><w:shd w:val=\"clear\" w:themeFill=\"accent1\"/></w:tcPr><w:rPr><w:b/><w:color w:val=\"FFFFFF\"/></w:rPr></w:tblStylePr>" +
                "<w:tblStylePr w:type=\"band2Horz\"><w:tcPr><w:shd w:val=\"clear\" w:fill=\"F1F5F9\"/></w:tcPr></w:tblStylePr>" +
                "</w:style></w:styles>" +
                "<w:tbl><w:tblPr><w:tblStyle w:val=\"ExecTbl\"/><w:tblLook w:firstRow=\"1\" w:lastRow=\"0\" w:firstColumn=\"0\" w:noHBand=\"0\"/></w:tblPr>" +
                "<w:tr><w:tc><w:p><w:r><w:t>Item</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Amount</w:t></w:r></w:p></w:tc></w:tr>" +
                "<w:tr><w:tc><w:tcPr><w:shd w:val=\"clear\" w:fill=\"EEF2FF\"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Revenue</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>$100</w:t></w:r></w:p></w:tc></w:tr>" +
                "<w:tr><w:tc><w:tcPr><w:shd w:val=\"clear\" w:fill=\"EEF2FF\"/></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Costs</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>$40</w:t></w:r></w:p></w:tc></w:tr>" +
                "<w:tr><w:tc><w:tcPr><w:shd w:val=\"clear\" w:fill=\"E2E8F0\"/><w:tcBorders><w:bottom w:val=\"double\" w:sz=\"6\" w:color=\"1E3A5F\"/></w:tcBorders></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Total</w:t></w:r></w:p></w:tc>" +
                "<w:tc><w:tcPr><w:shd w:val=\"clear\" w:fill=\"E2E8F0\"/><w:tcBorders><w:bottom w:val=\"double\" w:sz=\"6\" w:color=\"1E3A5F\"/></w:tcBorders></w:tcPr><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>$60</w:t></w:r></w:p></w:tc></w:tr>" +
                "</w:tbl></pkg:package>";

            string isolatedDir = Path.Combine(Path.GetDirectoryName(_payload), "tbl_presets_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(isolatedDir);
            string prevData = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            Environment.SetEnvironmentVariable("OKO_DATA_DIR", isolatedDir);

            FakeCom MakeFakeWordTable(string[,] texts, out FakeCom[,] cellMap)
            {
                int rows = texts.GetLength(0), cols = texts.GetLength(1);
                var map = new FakeCom[rows, cols];
                cellMap = map;
                var rowList = new List<object>();
                for (int r = 0; r < rows; r++)
                {
                    var cellsInRow = new List<object>();
                    for (int c = 0; c < cols; c++)
                    {
                        var font = new FakeCom().Value("Name", "Calibri").Value("Size", 11f).Value("Bold", 0).Value("Italic", 0).Value("Color", 0);
                        var pf = new FakeCom().Value("SpaceBefore", 6f).Value("SpaceAfter", 6f).Value("SpaceBeforeAuto", 0).Value("SpaceAfterAuto", 0).Value("LineSpacingRule", 1).Value("Alignment", 0);
                        var para = new FakeCom().Value("Format", pf);
                        var rng = new FakeCom().Value("Text", texts[r, c] + "\r\a").Value("Font", font).Value("ParagraphFormat", pf).Value("Paragraphs", new FakeList(para));
                        var shading = new FakeCom().Value("Texture", 0).Value("BackgroundPatternColor", -16777216);
                        var borderDict = new Dictionary<int, FakeCom>();
                        var borders = new FakeCom
                        {
                            OnIndex = args =>
                            {
                                int k = Convert.ToInt32(args[0]);
                                if (!borderDict.TryGetValue(k, out FakeCom b)) { b = new FakeCom().Value("LineStyle", 0).Value("LineWidth", 4).Value("Color", 0); borderDict[k] = b; }
                                return b;
                            }
                        };
                        var cell = new FakeCom()
                            .Value("ColumnIndex", c + 1)
                            .Value("TopPadding", 0f).Value("BottomPadding", 0f).Value("LeftPadding", 0f).Value("RightPadding", 0f)
                            .Value("VerticalAlignment", 0)
                            .Value("Range", rng)
                            .Value("Shading", shading)
                            .Value("Borders", borders)
                            .Value("_BorderDict", borderDict);
                        map[r, c] = cell;
                        cellsInRow.Add(cell);
                    }
                    rowList.Add(new FakeCom().Value("HeadingFormat", 0).Value("Cells", new FakeList(cellsInRow.ToArray())));
                }
                var tblBordersDict = new Dictionary<int, FakeCom>();
                var tblBorders = new FakeCom
                {
                    OnIndex = args =>
                    {
                        int k = Convert.ToInt32(args[0]);
                        if (!tblBordersDict.TryGetValue(k, out FakeCom b)) { b = new FakeCom().Value("LineStyle", 0).Value("LineWidth", 4).Value("Color", 0); tblBordersDict[k] = b; }
                        return b;
                    }
                };
                var colList = new object[cols];
                for (int c = 0; c < cols; c++) colList[c] = new FakeCom();
                var tbl = new FakeCom()
                    .Value("Rows", new FakeList(rowList.ToArray()))
                    .Value("Columns", new FakeList(colList))
                    .Value("AllowAutoFit", true)
                    .Value("TopPadding", 0f).Value("BottomPadding", 0f).Value("LeftPadding", 0f).Value("RightPadding", 0f)
                    .Value("Borders", tblBorders)
                    .Value("_TblBorderDict", tblBordersDict)
                    .Method("Cell", args => map[Convert.ToInt32(args[0]) - 1, Convert.ToInt32(args[1]) - 1]);
                return tbl;
            }

            try
            {
                // 1. Copy Table Format in Word from styled OOXML table (Total Row + First Col custom without flags)
                var srcTable = new FakeCom()
                    .Value("Range", new FakeCom().Value("WordOpenXML", styledXml).Value("Document", new FakeCom()))
                    .Value("AllowAutoFit", false)
                    .Value("TopPadding", 3f).Value("BottomPadding", 3f).Value("LeftPadding", 6f).Value("RightPadding", 6f);
                object wordCtrl = WordController(SelectionForCell(null, srcTable), new FakeCom());
                Call(wordCtrl, "ExecuteTablePresetAction", "CopyTableFormat");

                // Save Preset to toolbar via automated save dialog + Set Default for Outlook ONLY
                TablePresetDialogs.AutomationSaveHandler = sniffed =>
                {
                    Require(sniffed.HasDistinctTotalRow && sniffed.HasDistinctFirstColumn && sniffed.HasAlternatingRows);
                    var p = sniffed.Clone();
                    p.Name = "Board Summary";
                    return new SaveTablePresetResult { Confirmed = true, Preset = p, OpenSetDefaultAfterSave = true };
                };
                TablePresetDialogs.AutomationSetDefaultHandler = (lib, host) =>
                {
                    var found = lib.Presets.First(x => x.Name == "Board Summary");
                    return new SetDefaultTableResult { Confirmed = true, SelectedPresetId = found.Id, ApplyToOutlook = true, ApplyToWord = false, ApplyToPowerPoint = false };
                };
                Call(wordCtrl, "ExecuteTablePresetAction", "SaveTablePreset");

                var store = new TablePresetStore(isolatedDir);
                Require(store.GetDefaultPresetName(TableHostKind.Outlook) == "Board Summary");
                Require(store.GetDefaultPresetName(TableHostKind.Word) == "Built-in OKO Default");
                Require(store.GetDefaultPresetName(TableHostKind.PowerPoint) == "Built-in OKO Default");

                // 2. Cross-app Paste Table Format in Classic Outlook (onto a 4x2 table WITH "Total" row)
                var olStore = MakeStore("outbox-tbl-cross");
                var olDrafts = MakeFolder("Drafts", "drafts-tbl-cross", olStore);
                var olDraft = MakeMailHarness(olDrafts, entryId: "draft-tbl-1", sent: false, submitted: false);
                var olTargetTbl = MakeFakeWordTable(new[,] { { "Line", "FY26" }, { "Sales", "$100" }, { "Cost", "$40" }, { "Total", "$60" } }, out FakeCom[,] olCells);
                olDraft.Word.Selection.Value("Tables", new FakeList(olTargetTbl));
                object olCtrl = Create("Outlook", "OutlookController", new FakeCom());

                Call(olCtrl, "ExecuteTablePresetAction", "PasteTableFormat", olDraft.Inspector);

                // Verify Header fill (#1E3A5F -> OLE 0x5F3A1E), First Col bold, Total Row bold + double bottom border (LineStyle=7), and smart numeric right-alignment on Col 2!
                int navyOle = ColorPalette.ToOleColor(System.Drawing.Color.FromArgb(0x1E, 0x3A, 0x5F));
                int totalFillOle = ColorPalette.ToOleColor(System.Drawing.Color.FromArgb(0xE2, 0xE8, 0xF0));
                Require(Convert.ToInt32(((FakeCom)olCells[0, 0].Values["Shading"]).Values["BackgroundPatternColor"]) == navyOle);
                Require(Convert.ToInt32(((FakeCom)((FakeCom)olCells[1, 0].Values["Range"]).Values["Font"]).Values["Bold"]) == -1);
                Require(Convert.ToInt32(((FakeCom)((FakeCom)olCells[1, 1].Values["Range"]).Values["Font"]).Values["Bold"]) == 0);
                Require(Convert.ToInt32(((FakeCom)((FakeCom)olCells[3, 0].Values["Range"]).Values["Font"]).Values["Bold"]) == -1);
                Require(Convert.ToInt32(((FakeCom)olCells[3, 1].Values["Shading"]).Values["BackgroundPatternColor"]) == totalFillOle);
                var totalBorders = (Dictionary<int, FakeCom>)olCells[3, 1].Values["_BorderDict"];
                Require(Convert.ToInt32(totalBorders[-3].Values["LineStyle"]) == 7); // wdLineStyleDouble
                Require(Convert.ToInt32(((FakeCom)((FakeCom)olCells[1, 1].Values["Range"]).Values["ParagraphFormat"]).Values["Alignment"]) == 2); // right-aligned numeric col

                // 3. Outlook AutoDetect Total Row protects a non-financial table (last row "Bob Smith" does NOT get Total Row fill/bold!)
                var nonTotalTbl = MakeFakeWordTable(new[,] { { "Name", "Role" }, { "Alice", "Lead" }, { "Bob Smith", "Analyst" } }, out FakeCom[,] nonTotalCells);
                olDraft.Word.Selection.Value("Tables", new FakeList(nonTotalTbl));
                Call(olCtrl, "ExecuteTablePresetAction", "ApplyDefaultTable", olDraft.Inspector);
                Require(Convert.ToInt32(((FakeCom)nonTotalCells[0, 0].Values["Shading"]).Values["BackgroundPatternColor"]) == navyOle);
                Require(Convert.ToInt32(((FakeCom)nonTotalCells[2, 1].Values["Shading"]).Values["BackgroundPatternColor"]) != totalFillOle);
                Require(Convert.ToInt32(((FakeCom)((FakeCom)nonTotalCells[2, 1].Values["Range"]).Values["Font"]).Values["Bold"]) == 0);

                // 4. PowerPoint strictly rejects non-table text boxes (2A) and supports dynamic menu listing the preset saved in Word!
                var plainTextBox = new FakeCom().Value("HasTable", 0).Value("HasTextFrame", -1);
                var pptSel = new FakeCom().Value("Type", 2).Value("ShapeRange", new FakeList(plainTextBox));
                var pptApp = new FakeCom().Value("Presentations", new FakeCom().Value("Count", 1))
                    .Value("ActiveWindow", new FakeCom().Value("Selection", pptSel))
                    .Method("StartNewUndoEntry", _ => null);
                object pptCtrl = Create("PowerPoint", "PowerPointController", pptApp);
                Call(pptCtrl, "ExecuteTablePresetAction", "CopyTableFormat");
                Require((UiPrompts.LastNotification ?? "").Contains("tables only"));

                // Verify generated dynamic menu XML is valid Ribbon customUI across all 3 hosts and reflects per-host defaults!
                string olMenu = (string)Call(olCtrl, "GetTablePresetsMenuXml", "olTest");
                string wdMenu = (string)Call(wordCtrl, "GetTablePresetsMenuXml", "wdTest");
                string pptMenu = (string)Call(pptCtrl, "GetTablePresetsMenuXml", "pptTest");
                foreach (string m in new[] { olMenu, wdMenu, pptMenu })
                {
                    var docMenu = XDocument.Parse(m);
                    Require(docMenu.Root.Name.LocalName == "menu");
                    Require(m.Contains("Board Summary"));
                    Require(m.Contains("SaveTablePreset") && m.Contains("SetDefaultTable") && m.Contains("ManageTablePresets"));
                }
                Require(olMenu.Contains("Apply Default (Board Summary)"));
                Require(wdMenu.Contains("Apply Default (Built-in OKO Default)"));
                Require(pptMenu.Contains("Apply Default (Built-in OKO Default)"));

                // 5. Smart one-step SetDefaultTable sniffs selected Word table directly & sets default for Word + PowerPoint in one click!
                TableFormatPreset capturedInSetDefault = null;
                TablePresetDialogs.AutomationSetDefaultWithSniffHandler = (lib, host, sniffed) =>
                {
                    capturedInSetDefault = sniffed;
                    Require(sniffed != null && sniffed.HasDistinctTotalRow && sniffed.HasDistinctFirstColumn);
                    var named = sniffed.Clone();
                    named.Name = "Direct Sniff Default";
                    return new SetDefaultTableResult
                    {
                        Confirmed = true,
                        NewlyCapturedPreset = named,
                        ApplyToOutlook = false,
                        ApplyToWord = true,
                        ApplyToPowerPoint = true
                    };
                };
                Call(wordCtrl, "ExecuteTablePresetAction", "SetDefaultTable");
                Require(capturedInSetDefault != null);
                Require(store.GetDefaultPresetName(TableHostKind.Word) == "Direct Sniff Default");
                Require(store.GetDefaultPresetName(TableHostKind.PowerPoint) == "Direct Sniff Default");
                Require(store.GetDefaultPresetName(TableHostKind.Outlook) == "Board Summary");
                Require(((string)Call(wordCtrl, "GetApplyDefaultTableSupertip")).Contains("Direct Sniff Default"));
                Require(((string)Call(pptCtrl, "GetApplyDefaultTableSupertip")).Contains("Direct Sniff Default"));
                Require(((string)Call(olCtrl, "GetApplyDefaultTableSupertip")).Contains("Board Summary"));

                // Outlook Outbox guard: clicking SetDefaultTable on a persisted Outbox item NEVER sniffs it (sniffed == null)
                var outboxFolder = MakeFolder("Outbox", "outbox-tbl-guard", olStore);
                var outboxItem = MakeMailHarness(outboxFolder, entryId: "outbox-tbl-1", sent: false, submitted: false);
                bool outboxSniffWasNull = false;
                TablePresetDialogs.AutomationSetDefaultWithSniffHandler = (lib, host, sniffed) =>
                {
                    outboxSniffWasNull = sniffed == null;
                    return new SetDefaultTableResult { Confirmed = false };
                };
                Call(olCtrl, "ExecuteTablePresetAction", "SetDefaultTable", outboxItem.Inspector);
                Require(outboxSniffWasNull);
            }
            finally
            {
                TablePresetDialogs.AutomationSaveHandler = null;
                TablePresetDialogs.AutomationSetDefaultHandler = null;
                TablePresetDialogs.AutomationSetDefaultWithSniffHandler = null;
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", prevData);
                try { Directory.Delete(isolatedDir, true); } catch { }
            }
        }

        private static void CleanWordStory()
        {
            var story = new FakeStory { Text = "   Header text\r" };
            var range = new FakeRange(story, 0, story.Text.Length);
            Call(TypeFor("Word", "WordTableAndBulletCommands"), "CleanSingleCell", new FakeCom().Value("Range", range));
            Require(story.Text == "Header text\r");
        }

        private static void ConvertWordStory()
        {
            var story = new FakeStory { Text = "$1,250,000 and $900,000" };
            var range = new FakeRange(story, 0, story.Text.Length);
            story.Fields = new FakeList(new FakeCom().Value("Code", new FakeRange(story, 15, 16)).Value("Result", new FakeRange(story, 16, story.Text.Length - 1)));
            var selection = new FakeCom().Value("Range", range);
            UiPrompts.AutomationHook = new ConfirmHook();
            try { Call(WordController(selection, new FakeCom()), "RunConvertCurrencyAmounts"); }
            finally { UiPrompts.AutomationHook = null; }
            Require(story.Text == "$1.3m and $900,000");
        }

        private static FakeCom SelectionForCell(FakeCom cell, FakeCom table)
        {
            return new FakeCom().Value("Type", 1).Value("Information", new FakeCom { OnIndex = args => true })
                .Value("Tables", new FakeList(table)).Value("Cells", cell == null ? new FakeList() : new FakeList(cell))
                .Value("Range", new FakeCom().Value("Start", 1).Value("End", 1)).Value("Start", 1).Value("End", 1)
                .Method("SetRange", args => null);
        }

        private static void WordAlignment()
        {
            var paragraph = new FakeCom().Value("Alignment", 2);
            var cell = new FakeCom().Value("VerticalAlignment", 0).Value("Range", new FakeCom().Value("ParagraphFormat", paragraph));
            var table = new FakeCom().Value("Range", new FakeCom().Value("Start", 0).Value("End", 10));
            Call(WordController(SelectionForCell(cell, table), new FakeCom()), "ExecuteAlignmentAction", "TopLeft");
            Require(Convert.ToInt32(cell.Values["VerticalAlignment"]) == 0 && Convert.ToInt32(paragraph.Values["Alignment"]) == 0);
        }

        private static void PowerPointBulletOffset()
        {
            int capturedStart = 0;
            var bullet = new FakeCom().Value("Visible", -1);
            var legacy = new FakeCom().Method("Characters", args => { capturedStart = Convert.ToInt32(args[0]); return new FakeCom().Value("ParagraphFormat", new FakeCom().Value("Bullet", bullet)); });
            var shape = new FakeCom().Value("TextFrame", new FakeCom().Value("TextRange", legacy));
            Call(TypeFor("PowerPoint", "PowerPointTableAndBulletCommands"), "SetLegacyBullet", shape, new FakeCom().Value("Start", 27).Value("Length", 8), 0);
            Require(capturedStart == 27 && Convert.ToInt32(bullet.Values["Visible"]) == 0);
        }

        private static void ApprovalGuard()
        {
            object controller = Create("Outlook", "OutlookController", new FakeCom());
            var profile = (ProfileConfig)controller.GetType().GetProperty("Profile").GetValue(controller);
            Require(profile.ApprovalBccPlaceholder == "do-not-send-test");
        }

        private static void InlineFailure()
        {
            int saved = 0;
            var store = MakeStore("outbox");
            var drafts = MakeFolder("Drafts", "drafts", store);
            var inbox = MakeFolder("Inbox", "inbox", store);
            var mail = new FakeCom().Value("Class", 43).Value("EntryID", "draft-inline-1").Value("Subject", "Synthetic draft").Value("Sent", false).Value("Submitted", false)
                .Value("Parent", drafts)
                .Method("Display", args => { throw new IOException("Injected pop-out failure"); })
                .Method("Save", args => { saved++; return null; }).Method("SaveAs", args => { saved++; return null; });
            var context = new FakeCom().Value("Class", 34).Value("CurrentFolder", inbox).Value("ActiveInlineResponse", mail)
                .Value("ActiveInlineResponseWordEditor", new FakeCom().Value("Content", new FakeCom().Value("Text", "Latest draft")));
            object controller = Create("Outlook", "OutlookController", new FakeCom());
            controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, _payload);
            Call(Create("Outlook", "OutlookExportAndApprovalCommands", controller), "RunSaveEmail", context, false);
            Require(saved == 0 && (UiPrompts.LastNotification ?? "").Contains("Injected pop-out failure"));
        }

        private static void DetachedDraftVerification()
        {
            int closed = 0;
            var attachments = new FakeCom().Value("Count", 2);
            var detached = new FakeCom().Value("Class", 43).Value("Body", "Latest draft\r\n").Value("Attachments", attachments)
                .Method("Close", args => { Require(Convert.ToInt32(args[0]) == 1); closed++; return null; });
            var app = new FakeCom().Value("Session", new FakeCom().Method("OpenSharedItem", args => detached));
            object commands = Create("Outlook", "OutlookExportAndApprovalCommands", Create("Outlook", "OutlookController", app));
            Call(commands, "VerifySavedDraftExport", "synthetic.msg", "Latest draft\r", 2);
            Require(closed == 1);
            foreach (bool changeText in new[] { true, false })
            {
                detached.Values["Body"] = changeText ? "Old draft\r" : "Latest draft\r";
                attachments.Values["Count"] = changeText ? 2 : 1;
                bool rejected = false;
                try { Call(commands, "VerifySavedDraftExport", "synthetic.msg", "Latest draft\r", 2); }
                catch (TargetInvocationException ex) { rejected = ex.InnerException is InvalidOperationException; }
                Require(rejected);
            }
            Require(closed == 3);
        }

        private static FakeCom MakeStore(string outboxEntryId)
        {
            return new FakeCom().Method("GetDefaultFolder", args =>
            {
                int folderType = Convert.ToInt32(args[0]);
                if (folderType == 4) return new FakeCom().Value("EntryID", outboxEntryId).Value("Name", "Outbox");
                if (folderType == 5) return new FakeCom().Value("EntryID", outboxEntryId + "-sent").Value("Name", "Sent Items");
                return new FakeCom().Value("EntryID", outboxEntryId + "-" + folderType).Value("Name", "Folder" + folderType);
            });
        }

        private static FakeCom MakeFolder(string name, string entryId, FakeCom store, int defaultItemType = 0)
        {
            return new FakeCom().Value("Name", name).Value("EntryID", entryId).Value("Store", store).Value("DefaultItemType", defaultItemType);
        }

        private sealed class FakeWordHarness
        {
            public FakeCom Document;
            public FakeCom Selection;
            public FakeCom ParagraphFormat;
            public FakeCom Font;
            public FakeCom Cell;
            public int UndoStarts;
            public int FormatWrites;
            public int PaddingWrites;
        }

        private static FakeWordHarness MakeWordHarness(string text)
        {
            var h = new FakeWordHarness();
            h.ParagraphFormat = new FakeCom()
                .Value("SpaceBefore", 12f).Value("SpaceAfter", 12f).Value("SpaceBeforeAuto", 0).Value("SpaceAfterAuto", 0)
                .Value("LineSpacingRule", 1).Value("LeftIndent", 0f).Value("RightIndent", 0f).Value("FirstLineIndent", 0f);
            h.ParagraphFormat.OnSet = (k, v) => h.FormatWrites++;
            h.Font = new FakeCom().Value("Name", "Calibri").Value("Size", 11f);
            h.Font.OnSet = (k, v) => h.FormatWrites++;

            var listFormat = new FakeCom().Value("ListType", 0).Value("ListLevelNumber", 1);
            var paraRange = new FakeCom().Value("Start", 0).Value("End", text.Length).Value("Text", text + "\r")
                .Value("Font", h.Font).Value("ListFormat", listFormat).Value("ParagraphFormat", h.ParagraphFormat);
            var para = new FakeCom().Value("Range", paraRange).Value("Format", h.ParagraphFormat);
            var paras = new FakeList(para);

            h.Cell = new FakeCom().Value("TopPadding", 1f).Value("BottomPadding", 1f).Value("LeftPadding", 1f).Value("RightPadding", 1f)
                .Value("Range", new FakeCom().Value("Paragraphs", paras).Value("ParagraphFormat", h.ParagraphFormat).Value("Font", h.Font));
            h.Cell.OnSet = (k, v) => { if (k.EndsWith("Padding")) h.PaddingWrites++; };
            var tbl = new FakeCom().Value("Range", new FakeCom().Value("Start", 0).Value("End", text.Length).Value("Cells", new FakeList(h.Cell)));

            var targetRange = new FakeCom().Value("Start", 0).Value("End", text.Length).Value("Tables", new FakeList())
                .Value("Paragraphs", paras).Value("Font", h.Font).Value("ParagraphFormat", h.ParagraphFormat)
                .Method("InsertBefore", args => null).Method("InsertAfter", args => null).Method("Select", args => null);

            var undoRecord = new FakeCom()
                .Method("StartCustomRecord", args => { h.UndoStarts++; return null; })
                .Method("EndCustomRecord", args => null);

            h.Selection = new FakeCom()
                .Value("StoryType", 1).Value("Type", 1).Value("Start", 0).Value("End", text.Length)
                .Value("Paragraphs", paras).Value("Font", h.Font).Value("ParagraphFormat", h.ParagraphFormat)
                .Value("Information", new FakeCom { OnIndex = args => true })
                .Value("Tables", new FakeList(tbl)).Value("Cells", new FakeList(h.Cell))
                .Value("Range", targetRange);

            var wordApp = new FakeCom().Value("Selection", h.Selection).Value("UndoRecord", undoRecord);
            h.Document = new FakeCom()
                .Value("Application", wordApp)
                .Value("Content", new FakeCom().Value("Text", text).Value("End", text.Length + 1))
                .Method("Range", args => targetRange);
            return h;
        }

        private sealed class FakeMailHarness
        {
            public FakeCom Mail;
            public FakeCom Inspector;
            public FakeWordHarness Word;
            public int SaveCalls;
            public int SaveAsCalls;
            public int MoveCalls;
            public int SendCalls;
            public int ForwardCalls;
            public int DisplayCalls;
            public string BodyText;
        }

        private static FakeMailHarness MakeMailHarness(FakeCom parentFolder, string entryId, bool sent, bool submitted, int bodyFormat = 2, string bodyText = "Synthetic draft body")
        {
            var m = new FakeMailHarness { BodyText = bodyText, Word = MakeWordHarness(bodyText) };
            var recipients = new FakeCom().Value("Count", 0);
            var attachments = new FakeCom().Value("Count", 0);
            var userProps = new FakeCom().Method("Find", args => null);

            m.Mail = new FakeCom()
                .Value("Class", 43)
                .Value("EntryID", entryId)
                .Value("Sent", sent)
                .Value("Submitted", submitted)
                .Value("BodyFormat", bodyFormat)
                .Value("Parent", parentFolder)
                .Value("Subject", "Synthetic Subject")
                .Value("Body", bodyText)
                .Value("HTMLBody", "<html><body><p>" + bodyText + "</p></body></html>")
                .Value("To", "")
                .Value("CC", "")
                .Value("SenderName", "Alex Rivera")
                .Value("SenderEmailAddress", "alex@example.invalid")
                .Value("SentOn", new DateTime(2026, 3, 1, 10, 0, 0, DateTimeKind.Utc))
                .Value("ReceivedTime", new DateTime(2026, 3, 1, 10, 1, 0, DateTimeKind.Utc))
                .Value("Recipients", recipients)
                .Value("Attachments", attachments)
                .Value("UserProperties", userProps)
                .Method("Save", args => { m.SaveCalls++; return null; })
                .Method("SaveAs", args =>
                {
                    m.SaveAsCalls++;
                    string path = Convert.ToString(args[0]);
                    if (!string.IsNullOrWhiteSpace(path)) File.WriteAllText(path, "Synthetic Outlook export");
                    return null;
                })
                .Method("Move", args => { m.MoveCalls++; return m.Mail; })
                .Method("Send", args => { m.SendCalls++; return null; })
                .Method("Display", args => { m.DisplayCalls++; return null; });

            m.Inspector = new FakeCom()
                .Value("Class", 35)
                .Value("CurrentItem", m.Mail)
                .Value("EditorType", 4)
                .Value("WordEditor", m.Word.Document);
            m.Mail.Value("GetInspector", m.Inspector);
            return m;
        }

        private sealed class FakeSavedMsgState
        {
            public string Body;
            public string HtmlBody;
            public int InternetCodepage;
            public int AttachmentCount;
        }

        private sealed class FakeOutlookAppHarness
        {
            public FakeCom App;
            public int CreateItemFromTemplateCalls;
            public int ApprovalTargetSaves;
            public int ApprovalTargetSends;
            public readonly List<string> ApprovalBccAdded = new List<string>();
            public int OpenSharedItemCalls;
            public int DetachedCopySaves;
            public int DetachedCopyCloses;
            public int LastInternetCodepage;
            public string LastSavedHtml;
            public string LastSavedBody;
            public string LastWordInsertedHeader;
            public bool CorruptReadBackBody;
            public readonly Dictionary<string, FakeSavedMsgState> SavedSnapshots = new Dictionary<string, FakeSavedMsgState>(StringComparer.OrdinalIgnoreCase);
        }

        private static string FakeHtmlToPlainText(string html)
        {
            if (string.IsNullOrEmpty(html)) return string.Empty;
            string s = System.Text.RegularExpressions.Regex.Replace(html, @"<br\s*/?>", "\r\n", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            s = System.Text.RegularExpressions.Regex.Replace(s, @"</(div|p|hr|tr|li)>", "\r\n", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            s = System.Text.RegularExpressions.Regex.Replace(s, @"<[^>]+>", string.Empty);
            return System.Net.WebUtility.HtmlDecode(s);
        }

        private static FakeOutlookAppHarness MakeOutlookAppHarness(string expectedBodyText, int expectedAttachments = 0, string initialHtmlBody = null)
        {
            var a = new FakeOutlookAppHarness();
            string defaultHtml = initialHtmlBody ?? ("<html><body><p>" + expectedBodyText + "</p></body></html>");

            FakeCom MakeDetachedTarget(bool isApprovalTarget, FakeSavedMsgState loadedSnapshot = null)
            {
                string liveBody = loadedSnapshot != null ? loadedSnapshot.Body : expectedBodyText;
                string liveHtml = loadedSnapshot != null ? loadedSnapshot.HtmlBody : defaultHtml;
                int liveAttachments = loadedSnapshot != null ? loadedSnapshot.AttachmentCount : expectedAttachments;
                int liveCodepage = loadedSnapshot != null ? loadedSnapshot.InternetCodepage : 1252;
                bool wordMutated = false;
                bool htmlMutated = false;
                bool bodyMutated = false;
                bool savedAfterMutation = false;

                var targetWord = MakeWordHarness(liveBody);
                var wordContent = (FakeCom)targetWord.Document.Values["Content"];
                var wordRange = (FakeCom)targetWord.Document.Methods["Range"](new object[] { 0, 0 });
                wordRange.Method("InsertBefore", args =>
                {
                    string inserted = Convert.ToString(args[0]) ?? string.Empty;
                    a.LastWordInsertedHeader = inserted;
                    liveBody = inserted + liveBody;
                    wordContent.Values["Text"] = liveBody;
                    wordContent.Values["End"] = liveBody.Length + 1;
                    wordMutated = true;
                    savedAfterMutation = false;
                    return null;
                });
                wordRange.Method("InsertAfter", args =>
                {
                    string inserted = Convert.ToString(args[0]) ?? string.Empty;
                    liveBody = liveBody + inserted;
                    wordContent.Values["Text"] = liveBody;
                    wordContent.Values["End"] = liveBody.Length + 1;
                    wordMutated = true;
                    savedAfterMutation = false;
                    return null;
                });

                var recips = new FakeCom().Value("Count", 0)
                    .Method("Add", args =>
                    {
                        string addr = Convert.ToString(args[0]);
                        var r = new FakeCom().Value("Address", addr).Value("Type", 1);
                        r.OnSet = (k, v) =>
                        {
                            if (isApprovalTarget && k == "Type" && Convert.ToInt32(v) == 3) a.ApprovalBccAdded.Add(addr);
                        };
                        return r;
                    })
                    .Method("Remove", args => null);
                var marker = new FakeCom().Value("Value", false);
                var props = new FakeCom().Method("Add", args => marker);
                var target = new FakeCom()
                    .Value("Class", 43)
                    .Value("BodyFormat", 2)
                    .Value("InternetCodepage", liveCodepage)
                    .Value("Subject", "")
                    .Value("Body", liveBody)
                    .Value("HTMLBody", liveHtml)
                    .Value("Recipients", recips)
                    .Value("Attachments", new FakeCom().Value("Count", liveAttachments))
                    .Value("UserProperties", props)
                    .Method("Display", args => null)
                    .Method("Send", args => { if (isApprovalTarget) a.ApprovalTargetSends++; return null; })
                    .Method("Close", args => { if (!isApprovalTarget) a.DetachedCopyCloses++; return null; });

                target.OnSet = (k, v) =>
                {
                    if (k == "InternetCodepage")
                    {
                        liveCodepage = Convert.ToInt32(v);
                        a.LastInternetCodepage = liveCodepage;
                    }
                    else if (k == "HTMLBody")
                    {
                        liveHtml = Convert.ToString(v) ?? string.Empty;
                        htmlMutated = true;
                        savedAfterMutation = false;
                    }
                    else if (k == "Body")
                    {
                        liveBody = Convert.ToString(v) ?? string.Empty;
                        bodyMutated = true;
                        savedAfterMutation = false;
                    }
                };

                target.Method("Save", args =>
                {
                    if (isApprovalTarget)
                    {
                        a.ApprovalTargetSaves++;
                    }
                    else
                    {
                        a.DetachedCopySaves++;
                        if (wordMutated)
                        {
                            target.Values["Body"] = liveBody;
                            liveHtml = "<html><body><p>" + System.Net.WebUtility.HtmlEncode(liveBody).Replace("\r\n", "<br>").Replace("\r", "<br>").Replace("\n", "<br>") + "</p></body></html>";
                            target.Values["HTMLBody"] = liveHtml;
                        }
                        else if (htmlMutated)
                        {
                            liveBody = FakeHtmlToPlainText(liveHtml);
                            target.Values["Body"] = liveBody;
                        }
                        else if (bodyMutated)
                        {
                            target.Values["Body"] = liveBody;
                        }
                        savedAfterMutation = true;
                    }
                    return null;
                });

                target.Method("SaveAs", args =>
                {
                    string path = Convert.ToString(args[0]);
                    if (!string.IsNullOrWhiteSpace(path))
                    {
                        // Simulate Outlook behavior: only flushed MAPI properties (after Save) appear reliably in PR_BODY_W
                        string savedBody = savedAfterMutation ? Convert.ToString(target.Values["Body"]) : expectedBodyText;
                        a.LastSavedHtml = liveHtml;
                        a.LastSavedBody = savedBody;
                        a.SavedSnapshots[path] = new FakeSavedMsgState
                        {
                            Body = savedBody,
                            HtmlBody = liveHtml,
                            InternetCodepage = liveCodepage,
                            AttachmentCount = liveAttachments
                        };
                        File.WriteAllText(path, "Synthetic detached MSG");
                    }
                    return null;
                });

                var targetInsp = new FakeCom().Value("Class", 35).Value("CurrentItem", target).Value("EditorType", 4).Value("WordEditor", targetWord.Document);
                target.Value("GetInspector", targetInsp);
                return target;
            }

            var session = new FakeCom()
                .Method("GetDefaultFolder", args => new FakeCom().Value("EntryID", "drafts-default").Value("Name", "Drafts"))
                .Method("OpenSharedItem", args =>
                {
                    a.OpenSharedItemCalls++;
                    string path = args != null && args.Length > 0 ? Convert.ToString(args[0]) : string.Empty;
                    if (!string.IsNullOrWhiteSpace(path) && a.SavedSnapshots.TryGetValue(path, out FakeSavedMsgState snap))
                    {
                        var readSnap = a.CorruptReadBackBody
                            ? new FakeSavedMsgState { Body = expectedBodyText, HtmlBody = snap.HtmlBody, InternetCodepage = snap.InternetCodepage, AttachmentCount = snap.AttachmentCount }
                            : snap;
                        return MakeDetachedTarget(isApprovalTarget: false, loadedSnapshot: readSnap);
                    }
                    return MakeDetachedTarget(isApprovalTarget: false);
                });

            a.App = new FakeCom()
                .Value("Session", session)
                .Method("CreateItemFromTemplate", args =>
                {
                    a.CreateItemFromTemplateCalls++;
                    return MakeDetachedTarget(isApprovalTarget: true);
                });
            return a;
        }

        private static void PromptMsgWriterSyncsUtf8SavesDetachedCopyAndVerifiesReadBack()
        {
            var store = MakeStore("outbox-msg");
            var inbox = MakeFolder("Inbox", "inbox-msg", store);
            var drafts = MakeFolder("Drafts", "drafts-msg", store);

            // Load a custom Unicode .md prompt (with em-dash, curly quote, bullet, emoji, and Unix LF line endings)
            string promptWork = CreateTempExportDir();
            string mdPrompt = Path.Combine(promptWork, "CustomUnicodeRespond.md");
            File.WriteAllText(mdPrompt, "# Executive Reply \u2014 Don\u2019t miss details \u2022 \uD83D\uDCCC\n- Keep it crisp & accurate.\n- Flag open questions.", new System.Text.UTF8Encoding(false));

            string legacyHtml = "<html><head><meta http-equiv=Content-Type content=\"text/html; charset=windows-1252\"></head><body><p>Original incoming email body.</p></body></html>";
            var appHarness = MakeOutlookAppHarness("Original incoming email body.", expectedAttachments: 1, initialHtmlBody: legacyHtml);
            object controller = Create("Outlook", "OutlookController", appHarness.App);
            string exportDir = CreateTempExportDir();
            controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, exportDir);

            // Import custom prompt into both Respond and ReviewDraft slots
            object[] importRespondArgs = { OKO.Core.Outlook.PromptExportKind.Respond, mdPrompt, null };
            MethodInfo importMethod = controller.GetType().GetMethod("ImportCustomPrompt");
            Require((bool)importMethod.Invoke(controller, importRespondArgs));
            object[] importReviewArgs = { OKO.Core.Outlook.PromptExportKind.ReviewDraft, mdPrompt, null };
            Require((bool)importMethod.Invoke(controller, importReviewArgs));

            try
            {
                // 1. HTML received email -> Respond: sets UTF-8 codepage, encodes non-ASCII HTML entities, rewrites meta charset, saves detached copy before SaveAs, verifies read-back
                var received = MakeMailHarness(inbox, entryId: "rx-unicode-1", sent: true, submitted: false, bodyFormat: 2, bodyText: "Original incoming email body.");
                received.Mail.Values["HTMLBody"] = legacyHtml;
                received.Mail.Values["Attachments"] = new FakeCom().Value("Count", 1);
                var explorer = new FakeCom().Value("Class", 34).Value("CurrentFolder", inbox)
                    .Value("ActiveInlineResponse", null)
                    .Value("Selection", new FakeList(received.Mail));

                Call(controller, "ExecuteExportOrApprovalAction", "Respond", explorer);
                string[] respondFiles = Directory.GetFiles(exportDir, "*_respond.msg");
                Require(respondFiles.Length == 1, "respondFiles=" + respondFiles.Length + " notify=" + UiPrompts.LastNotification);
                Require(appHarness.LastInternetCodepage == 65001, "codepage=" + appHarness.LastInternetCodepage);
                Require(appHarness.DetachedCopySaves == 1, "saves=" + appHarness.DetachedCopySaves);
                Require(appHarness.OpenSharedItemCalls == 2, "openShared=" + appHarness.OpenSharedItemCalls); // 1 for temp source.msg + 1 for read-back verification of output .msg
                Require(appHarness.DetachedCopyCloses == 2, "closes=" + appHarness.DetachedCopyCloses);
                Require(appHarness.LastSavedHtml.Contains("charset=utf-8") && !appHarness.LastSavedHtml.Contains("windows-1252"), "htmlCharset=" + appHarness.LastSavedHtml);
                Require(appHarness.LastSavedHtml.Contains("&#8212;") && appHarness.LastSavedHtml.Contains("&#8217;") && appHarness.LastSavedHtml.Contains("&#128204;"), "entities=" + appHarness.LastSavedHtml);
                Require(appHarness.LastSavedBody.Contains("# Executive Reply \u2014 Don\u2019t miss details"), "body=" + appHarness.LastSavedBody);
                Require(received.SaveCalls == 0 && received.MoveCalls == 0 && received.SendCalls == 0, "receivedMutated");

                // 2. Unsent draft in Inspector -> ReviewDraft (WordEditor branch): normalises line endings to Word \r, flushes via detached copy Save() before SaveAs, verifies read-back
                var draft = MakeMailHarness(drafts, entryId: "draft-unicode-1", sent: false, submitted: false, bodyFormat: 2, bodyText: "Original incoming email body.");
                draft.Mail.Values["Attachments"] = new FakeCom().Value("Count", 1);
                Call(controller, "ExecuteExportOrApprovalAction", "ReviewDraft", draft.Inspector);
                string[] reviewFiles = Directory.GetFiles(exportDir, "*_review-draft.msg");
                Require(reviewFiles.Length == 1, "reviewFiles=" + reviewFiles.Length + " notify=" + UiPrompts.LastNotification);
                Require(appHarness.DetachedCopySaves == 2, "saves2=" + appHarness.DetachedCopySaves);
                Require(appHarness.LastWordInsertedHeader != null && !appHarness.LastWordInsertedHeader.Contains("\n"), "wordHdrNl");
                Require(appHarness.LastWordInsertedHeader.Contains("# Executive Reply \u2014 Don\u2019t miss details \u2022 \uD83D\uDCCC\r"), "wordHdrText");
                Require(draft.SaveCalls == 0 && draft.MoveCalls == 0 && draft.SendCalls == 0, "draftMutated");

                // 3. Corrupt/stale read-back fails verification and removes the broken .msg file from disk
                string failDir = CreateTempExportDir();
                controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, failDir);
                appHarness.CorruptReadBackBody = true;
                Call(controller, "ExecuteExportOrApprovalAction", "Respond", explorer);
                Require(Directory.GetFiles(failDir, "*.msg").Length == 0, "failDirFiles");
                Require((UiPrompts.LastNotification ?? "").Contains("security boundary"), "notify3=" + UiPrompts.LastNotification);
            }
            finally
            {
                Call(controller, "ResetCustomPrompt", OKO.Core.Outlook.PromptExportKind.Respond);
                Call(controller, "ResetCustomPrompt", OKO.Core.Outlook.PromptExportKind.ReviewDraft);
            }
        }

        private static void OutlookSaveFolderUsesModernWindowsFolderPickerAndPreservesCancelAndReset()
        {
            // 1. Verify ResolveExistingInitialFolder ancestor walk & fallback logic
            string tempRoot = CreateTempExportDir();
            string oneDriveLike = Path.Combine(tempRoot, "OneDrive - Sample Org", "FY26 — Tax Exports");
            string fallbackDir = Path.Combine(tempRoot, "DownloadsFallback");
            Directory.CreateDirectory(oneDriveLike);
            Directory.CreateDirectory(fallbackDir);

            Require(string.Equals(
                WindowsFolderPicker.ResolveExistingInitialFolder(oneDriveLike, fallbackDir),
                Path.GetFullPath(oneDriveLike),
                StringComparison.OrdinalIgnoreCase));
            string missingChild = Path.Combine(oneDriveLike, "DeletedSubfolder", "Deep");
            Require(string.Equals(
                WindowsFolderPicker.ResolveExistingInitialFolder(missingChild, fallbackDir),
                Path.GetFullPath(oneDriveLike),
                StringComparison.OrdinalIgnoreCase));
            Require(string.Equals(
                WindowsFolderPicker.ResolveExistingInitialFolder(@"Z:\NonExistent_OKO_Path_99999", fallbackDir),
                Path.GetFullPath(fallbackDir),
                StringComparison.OrdinalIgnoreCase));

            // 2. Verify REAL Windows Common Item Dialog (IFileOpenDialog) COM instantiation, options, and SetFolder binding on STA thread
            MethodInfo inspectMethod = typeof(WindowsFolderPicker).GetMethod("InspectConfiguredDialog", BindingFlags.Static | BindingFlags.NonPublic);
            Require(inspectMethod != null);

            object[] inspectArgs = { oneDriveLike, fallbackDir, "Select export folder for this Outlook session", 0u, null };
            inspectMethod.Invoke(null, inspectArgs);
            uint options = (uint)inspectArgs[3];
            string dialogFolder = (string)inspectArgs[4];
            Require((options & 0x00000020u) != 0); // FOS_PICKFOLDERS
            Require((options & 0x00000040u) != 0); // FOS_FORCEFILESYSTEM
            Require((options & 0x00000800u) != 0); // FOS_PATHMUSTEXIST
            Require((options & 0x00000008u) != 0); // FOS_NOCHANGEDIR
            Require(string.Equals(Path.GetFullPath(dialogFolder), Path.GetFullPath(oneDriveLike), StringComparison.OrdinalIgnoreCase));

            // Missing initial folder walks up to nearest existing parent inside real IFileOpenDialog
            object[] missingArgs = { missingChild, fallbackDir, "Select export folder for this Outlook session", 0u, null };
            inspectMethod.Invoke(null, missingArgs);
            Require(string.Equals(Path.GetFullPath((string)missingArgs[4]), Path.GetFullPath(oneDriveLike), StringComparison.OrdinalIgnoreCase));

            // Completely unavailable path falls back to default Downloads folder inside real IFileOpenDialog
            object[] fallbackArgs = { @"Z:\NonExistent_OKO_Path_99999", fallbackDir, "Select export folder for this Outlook session", 0u, null };
            inspectMethod.Invoke(null, fallbackArgs);
            Require(string.Equals(Path.GetFullPath((string)fallbackArgs[4]), Path.GetFullPath(fallbackDir), StringComparison.OrdinalIgnoreCase));

            // 3. Verify OutlookController + SaveFolder command: default Downloads, select OneDrive folder, cancel keeps unchanged, blank selection keeps unchanged, Reset restores Downloads
            string defaultDownloads = OKO.ComInterop.KnownFolderHelper.GetDownloadsFolder();
            object controller = Create("Outlook", "OutlookController", new FakeCom());
            PropertyInfo sessionProp = controller.GetType().GetProperty("SessionExportFolder");
            Require(string.Equals((string)sessionProp.GetValue(controller), defaultDownloads, StringComparison.OrdinalIgnoreCase));

            string observedCurrent = null;
            string observedDefault = null;
            Func<string, string, SaveFolderChoice> nextChoice = null;
            UiPrompts.AutomationHook = new SaveFolderHook((cur, def) =>
            {
                observedCurrent = cur;
                observedDefault = def;
                return nextChoice(cur, def);
            });
            try
            {
                // Pick new OneDrive-style folder
                nextChoice = (cur, def) => new SaveFolderChoice { Cancelled = false, SelectedFolder = oneDriveLike };
                Call(controller, "ExecuteExportOrApprovalAction", "SaveFolder", null);
                Require(string.Equals(observedCurrent, defaultDownloads, StringComparison.OrdinalIgnoreCase));
                Require(string.Equals(observedDefault, defaultDownloads, StringComparison.OrdinalIgnoreCase));
                Require(string.Equals((string)sessionProp.GetValue(controller), oneDriveLike, StringComparison.OrdinalIgnoreCase));
                Require(((string)Call(controller, "GetSaveFolderSupertip")).Contains(oneDriveLike));

                // Cancel leaves current folder unchanged and opened with the updated current folder
                nextChoice = (cur, def) => new SaveFolderChoice { Cancelled = true };
                Call(controller, "ExecuteExportOrApprovalAction", "SaveFolder", null);
                Require(string.Equals(observedCurrent, oneDriveLike, StringComparison.OrdinalIgnoreCase));
                Require(string.Equals((string)sessionProp.GetValue(controller), oneDriveLike, StringComparison.OrdinalIgnoreCase));

                // Defensive: empty SelectedFolder without ResetToDownloads also leaves current folder unchanged
                nextChoice = (cur, def) => new SaveFolderChoice { Cancelled = false, ResetToDownloads = false, SelectedFolder = "   " };
                Call(controller, "ExecuteExportOrApprovalAction", "SaveFolder", null);
                Require(string.Equals((string)sessionProp.GetValue(controller), oneDriveLike, StringComparison.OrdinalIgnoreCase));

                // Reset to Downloads restores the real default Downloads folder
                nextChoice = (cur, def) => new SaveFolderChoice { Cancelled = false, ResetToDownloads = true, SelectedFolder = def };
                Call(controller, "ExecuteExportOrApprovalAction", "SaveFolder", null);
                Require(string.Equals(observedCurrent, oneDriveLike, StringComparison.OrdinalIgnoreCase));
                Require(string.Equals((string)sessionProp.GetValue(controller), defaultDownloads, StringComparison.OrdinalIgnoreCase));
            }
            finally
            {
                UiPrompts.AutomationHook = null;
            }
        }

        private static string CreateTempExportDir()
        {
            string dir = Path.Combine(Path.GetDirectoryName(_payload), "exp_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            return dir;
        }

        private static void CaseA_UnsavedComposeWorksWithoutSaveMoveSend()
        {
            var store = MakeStore("outbox-1");
            var outbox = MakeFolder("Outbox", "outbox-1", store);
            var drafts = MakeFolder("Drafts", "drafts-1", store);
            var inbox = MakeFolder("Inbox", "inbox-1", store);
            var draft = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false, bodyFormat: 2, bodyText: "New unsaved draft text");
            var appHarness = MakeOutlookAppHarness("New unsaved draft text");
            object controller = Create("Outlook", "OutlookController", appHarness.App);
            string exportDir = CreateTempExportDir();
            controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, exportDir);

            // 1. Compose Inspector formatting + WordEditor actions succeed without Save, Move, or Send
            Require((bool)Call(controller, "IsEditableDraftAvailable", draft.Inspector));
            Call(controller, "ExecuteDraftAction", "FormatSelection", draft.Inspector);
            Require(draft.Word.UndoStarts == 1 && draft.Word.FormatWrites > 0);
            Call(controller, "ExecuteEditorAction", "Spacing0", draft.Inspector);
            Require(draft.Word.UndoStarts == 2);
            Call(controller, "ExecuteMarginAction", "All0", draft.Inspector);
            Require(draft.Word.PaddingWrites == 4);
            Require(draft.SaveCalls == 0 && draft.MoveCalls == 0 && draft.SendCalls == 0 && draft.SaveAsCalls == 0);

            // 2. Approval works via detached OFT with configured Bcc guard and never saves/moves/sends source
            Call(controller, "ExecuteExportOrApprovalAction", "Approval", draft.Inspector);
            Require(appHarness.CreateItemFromTemplateCalls == 1 && appHarness.ApprovalTargetSaves == 1 && appHarness.ApprovalTargetSends == 0);
            Require(appHarness.ApprovalBccAdded.Contains("do-not-send-test"));
            Require(draft.SaveCalls == 0 && draft.MoveCalls == 0 && draft.SendCalls == 0 && draft.SaveAsCalls == 1);

            // 3. Prompt export (ReviewDraft) works via detached MSG without calling Save/Move/Send on source
            Call(controller, "ExecuteExportOrApprovalAction", "ReviewDraft", draft.Inspector);
            Require(Directory.GetFiles(exportDir, "*_review-draft.msg").Length == 1);
            Require(draft.SaveCalls == 0 && draft.MoveCalls == 0 && draft.SendCalls == 0);

            // 4. Explicit Save Email works on unsaved compose draft (saves to Drafts then writes verified MSG)
            draft.Mail.Method("Save", args =>
            {
                draft.SaveCalls++;
                draft.Mail.Values["EntryID"] = "saved-by-export-1";
                draft.Mail.Values["Parent"] = drafts;
                return null;
            });
            Call(controller, "ExecuteExportOrApprovalAction", "SaveEmail", draft.Inspector);
            Require(draft.SaveCalls == 1 && draft.SendCalls == 0 && draft.MoveCalls == 0);
            Require(Directory.GetFiles(exportDir, "*.msg").Length >= 2);

            // 5. Unsaved inline compose response in a verified non-Outbox Explorer also works across editing, Approval, and exports without Save/Move/Send
            var inlineDraft = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false, bodyFormat: 2, bodyText: "Unsaved inline reply");
            var inlineApp = MakeOutlookAppHarness("Unsaved inline reply");
            object inlineCtrl = Create("Outlook", "OutlookController", inlineApp.App);
            string inlineDir = CreateTempExportDir();
            inlineCtrl.GetType().GetProperty("SessionExportFolder").SetValue(inlineCtrl, inlineDir);
            var explorer = new FakeCom().Value("Class", 34).Value("CurrentFolder", inbox)
                .Value("ActiveInlineResponse", inlineDraft.Mail)
                .Value("ActiveInlineResponseWordEditor", inlineDraft.Word.Document);
            Require((bool)Call(inlineCtrl, "IsInlineDraftAvailable", explorer));
            Call(inlineCtrl, "ExecuteEditorAction", "Spacing0", explorer);
            Call(inlineCtrl, "ExecuteExportOrApprovalAction", "Approval", explorer);
            Call(inlineCtrl, "ExecuteExportOrApprovalAction", "ReviewDraft", explorer);
            Call(inlineCtrl, "ExecuteExportOrApprovalAction", "ChangeDraft", explorer);
            Require(inlineDraft.Word.UndoStarts == 1 && inlineApp.ApprovalTargetSaves == 1 && inlineApp.ApprovalTargetSends == 0);
            Require(Directory.GetFiles(inlineDir, "*_review-draft.msg").Length == 1);
            Require(Directory.GetFiles(inlineDir, "*_change-draft.msg").Length == 1);
            Require(inlineDraft.SaveCalls == 0 && inlineDraft.MoveCalls == 0 && inlineDraft.SendCalls == 0);
        }

        private static void CaseB_SavedToDraftsAndExistingDraftsWork()
        {
            var store = MakeStore("outbox-1");
            var outbox = MakeFolder("Outbox", "outbox-1", store);
            var drafts = MakeFolder("Drafts", "drafts-1", store);
            var draft = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false, bodyFormat: 2, bodyText: "Draft lifecycle text");
            var appHarness = MakeOutlookAppHarness("Draft lifecycle text");
            object controller = Create("Outlook", "OutlookController", appHarness.App);
            string exportDir = CreateTempExportDir();
            controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, exportDir);

            // Before save: works via transient unsaved compose exception
            Require((bool)Call(controller, "IsEditableDraftAvailable", draft.Inspector));

            // Transition the SAME item to saved Drafts state (EntryID populated, Parent = Drafts)
            draft.Mail.Values["EntryID"] = "draft-saved-eid-1";
            draft.Mail.Values["Parent"] = drafts;
            Require((bool)Call(controller, "IsEditableDraftAvailable", draft.Inspector));
            Call(controller, "ExecuteDraftAction", "FormatSelection", draft.Inspector);
            Require(draft.Word.UndoStarts == 1);
            Call(controller, "ExecuteExportOrApprovalAction", "Approval", draft.Inspector);
            Require(appHarness.ApprovalTargetSaves == 1 && appHarness.ApprovalBccAdded.Contains("do-not-send-test"));
            Call(controller, "ExecuteExportOrApprovalAction", "ReviewDraft", draft.Inspector);
            Require(Directory.GetFiles(exportDir, "*_review-draft.msg").Length == 1);
            Call(controller, "ExecuteExportOrApprovalAction", "SaveEmail", draft.Inspector);
            Require(draft.SaveCalls == 1 && Directory.GetFiles(exportDir, "*.msg").Length >= 2);

            // Existing saved draft selected in Drafts Explorer also supports Approval and SaveEmail
            var draftsExplorer = new FakeCom().Value("Class", 34).Value("CurrentFolder", drafts)
                .Value("ActiveInlineResponse", null)
                .Value("Selection", new FakeList(draft.Mail));
            Call(controller, "ExecuteExportOrApprovalAction", "Approval", draftsExplorer);
            Call(controller, "ExecuteExportOrApprovalAction", "SaveEmail", draftsExplorer);
            Require(appHarness.ApprovalTargetSaves == 2 && draft.SaveCalls == 2 && Directory.GetFiles(exportDir, "*.msg").Length >= 3);
        }

        private static void CaseC_PersistedOutboxItemsRemainBlocked()
        {
            var primaryStore = MakeStore("primary-outbox-1");
            var sharedStore = MakeStore("shared-outbox-2");
            var deStore = MakeStore("de-outbox-3");

            var outboxFolders = new[]
            {
                MakeFolder("Outbox", "primary-outbox-1", primaryStore),
                MakeFolder("Outbox", "shared-outbox-2", sharedStore),
                MakeFolder("Postausgang", "de-outbox-3", deStore)
            };

            foreach (FakeCom folder in outboxFolders)
            {
                var queued = MakeMailHarness(folder, entryId: "persisted-outbox-eid", sent: false, submitted: false, bodyFormat: 2, bodyText: "Persisted queued mail");
                var appHarness = MakeOutlookAppHarness("Persisted queued mail");
                object controller = Create("Outlook", "OutlookController", appHarness.App);
                string exportDir = CreateTempExportDir();
                controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, exportDir);

                Require(!(bool)Call(controller, "IsEditableDraftAvailable", queued.Inspector));
                Call(controller, "ExecuteDraftAction", "FormatSelection", queued.Inspector);
                Require((UiPrompts.LastNotification ?? "").Contains("Outbox"));
                Call(controller, "ExecuteEditorAction", "Spacing0", queued.Inspector);
                Call(controller, "ExecuteExportOrApprovalAction", "Approval", queued.Inspector);
                Call(controller, "ExecuteExportOrApprovalAction", "ReviewDraft", queued.Inspector);
                Call(controller, "ExecuteExportOrApprovalAction", "Respond", queued.Inspector);
                Call(controller, "ExecuteExportOrApprovalAction", "SaveEmail", queued.Inspector);

                Require(queued.Word.UndoStarts == 0 && queued.Word.FormatWrites == 0);
                Require(queued.SaveCalls == 0 && queued.SaveAsCalls == 0 && queued.MoveCalls == 0 && queued.SendCalls == 0);
                Require(appHarness.CreateItemFromTemplateCalls == 0 && Directory.GetFiles(exportDir, "*.msg").Length == 0);
            }
        }

        private static void CaseD_SubmittedTrueRemainsBlocked()
        {
            var store = MakeStore("outbox-1");
            var outbox = MakeFolder("Outbox", "outbox-1", store);
            var drafts = MakeFolder("Drafts", "drafts-1", store);

            var combinations = new[]
            {
                Tuple.Create(outbox, ""),
                Tuple.Create(outbox, "populated-eid-1"),
                Tuple.Create(drafts, ""),
                Tuple.Create(drafts, "populated-eid-2")
            };

            foreach (var combo in combinations)
            {
                var item = MakeMailHarness(combo.Item1, entryId: combo.Item2, sent: false, submitted: true, bodyFormat: 2, bodyText: "Submitted mail");
                var appHarness = MakeOutlookAppHarness("Submitted mail");
                object controller = Create("Outlook", "OutlookController", appHarness.App);
                string exportDir = CreateTempExportDir();
                controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, exportDir);

                Require(!(bool)Call(controller, "IsEditableDraftAvailable", item.Inspector));
                Call(controller, "ExecuteDraftAction", "FormatSelection", item.Inspector);
                Call(controller, "ExecuteEditorAction", "Spacing0", item.Inspector);
                Call(controller, "ExecuteExportOrApprovalAction", "Approval", item.Inspector);
                Call(controller, "ExecuteExportOrApprovalAction", "ReviewDraft", item.Inspector);
                Call(controller, "ExecuteExportOrApprovalAction", "Respond", item.Inspector);
                Call(controller, "ExecuteExportOrApprovalAction", "SaveEmail", item.Inspector);

                Require(item.Word.UndoStarts == 0 && item.SaveCalls == 0 && item.SaveAsCalls == 0 && item.SendCalls == 0);
                Require(appHarness.CreateItemFromTemplateCalls == 0 && Directory.GetFiles(exportDir, "*.msg").Length == 0);
            }
        }

        private static void CaseE_UnreadableOrConflictingStateFailsClosed()
        {
            var store = MakeStore("outbox-1");
            var outbox = MakeFolder("Outbox", "outbox-1", store);
            var inbox = MakeFolder("Inbox", "inbox-1", store);
            Type ctrlType = TypeFor("Outlook", "OutlookController");

            // Empty EntryID with NO invoking window context must NOT bypass Outbox guard
            var noContextMail = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false);
            MethodInfo singleArgGuard = ctrlType.GetMethod("IsSubmittedOrInOutbox", new[] { typeof(object) });
            MethodInfo twoArgGuard = ctrlType.GetMethod("IsSubmittedOrInOutbox", new[] { typeof(object), typeof(object) });
            Require((bool)singleArgGuard.Invoke(null, new object[] { noContextMail.Mail }));
            Require((bool)twoArgGuard.Invoke(null, new object[] { noContextMail.Mail, null }));
            Require(!(bool)twoArgGuard.Invoke(null, new object[] { noContextMail.Mail, noContextMail.Inspector }));

            var mutators = new Action<FakeMailHarness>[]
            {
                m => { m.Mail.Values.Remove("Submitted"); m.Mail.OnGet = k => { if (k == "Submitted") throw new IOException("Unreadable Submitted"); return null; }; },
                m => { m.Mail.Values["Submitted"] = null; },
                m => { m.Mail.Values.Remove("Sent"); m.Mail.OnGet = k => { if (k == "Sent") throw new IOException("Unreadable Sent"); return null; }; },
                m => { m.Mail.Values["Sent"] = null; },
                m => { m.Mail.Values.Remove("EntryID"); m.Mail.OnGet = k => { if (k == "EntryID") throw new IOException("Unreadable EntryID"); return null; }; },
                m => { m.Mail.Values["EntryID"] = 12345; },
                m => { m.Mail.Values["Parent"] = null; },
                m => { m.Mail.Values.Remove("Parent"); m.Mail.OnGet = k => { if (k == "Parent") throw new IOException("Unreadable Parent"); return null; }; },
                m => { m.Mail.Values["Parent"] = new FakeCom().Value("Name", "Postausgang").Value("EntryID", "id-1").Value("Store", new FakeCom().Method("GetDefaultFolder", args => { throw new IOException("Store unavailable"); })); },
                m => { m.Inspector.Values.Remove("EditorType"); m.Inspector.OnGet = k => { if (k == "EditorType") throw new IOException("Unreadable EditorType"); return null; }; },
                m => { m.Inspector.Values["EditorType"] = 2; },
                m => { m.Inspector.Values["WordEditor"] = null; },
                m => { m.Inspector.Values.Remove("WordEditor"); m.Inspector.OnGet = k => { if (k == "WordEditor") throw new IOException("Unreadable WordEditor"); return null; }; },
                m => { m.Mail.Values["Sent"] = true; }
            };

            foreach (var mutate in mutators)
            {
                var item = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false);
                mutate(item);
                var appHarness = MakeOutlookAppHarness("Synthetic draft body");
                object controller = Create("Outlook", "OutlookController", appHarness.App);
                string exportDir = CreateTempExportDir();
                controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, exportDir);

                Require(!(bool)Call(controller, "IsEditableDraftAvailable", item.Inspector));
                Call(controller, "ExecuteDraftAction", "FormatSelection", item.Inspector);
                Call(controller, "ExecuteExportOrApprovalAction", "Approval", item.Inspector);
                Call(controller, "ExecuteExportOrApprovalAction", "ReviewDraft", item.Inspector);
                Call(controller, "ExecuteExportOrApprovalAction", "SaveEmail", item.Inspector);
                Require(item.Word.UndoStarts == 0 && item.SaveCalls == 0 && item.SaveAsCalls == 0 && appHarness.CreateItemFromTemplateCalls == 0);
            }

            // Empty EntryID with Outbox parent coming from Explorer Selection (NOT ActiveInlineResponse) must stay blocked
            var selectedUnsaved = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false);
            var inboxExp = new FakeCom().Value("Class", 34).Value("CurrentFolder", inbox)
                .Value("ActiveInlineResponse", null)
                .Value("Selection", new FakeList(selectedUnsaved.Mail));
            var app2 = MakeOutlookAppHarness("Synthetic draft body");
            object ctrl2 = Create("Outlook", "OutlookController", app2.App);
            string dir2 = CreateTempExportDir();
            ctrl2.GetType().GetProperty("SessionExportFolder").SetValue(ctrl2, dir2);
            Call(ctrl2, "ExecuteExportOrApprovalAction", "Approval", inboxExp);
            Call(ctrl2, "ExecuteExportOrApprovalAction", "SaveEmail", inboxExp);
            Require(selectedUnsaved.SaveCalls == 0 && selectedUnsaved.SaveAsCalls == 0 && app2.CreateItemFromTemplateCalls == 0);
        }

        private static void CaseF_WrongWindowNonMailRestrictionsAndReadOnlyExports()
        {
            var store = MakeStore("outbox-1");
            var outbox = MakeFolder("Outbox", "outbox-1", store);
            var inbox = MakeFolder("Inbox", "inbox-1", store);
            Type ctrlType = TypeFor("Outlook", "OutlookController");

            // 1. Wrong-window context: Inspector holds otherMail, not targetMail
            var targetMail = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false);
            var otherMail = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false);
            object guardMismatch = Call(ctrlType, "EvaluateMailGuard", targetMail.Mail, otherMail.Inspector);
            Require(!(bool)guardMismatch.GetType().GetProperty("IsAllowed").GetValue(guardMismatch));

            // 2. Unsupported window context and non-mail item
            var appHarness = MakeOutlookAppHarness("Received message body");
            object controller = Create("Outlook", "OutlookController", appHarness.App);
            string exportDir = CreateTempExportDir();
            controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, exportDir);

            var bogusCtx = new FakeCom().Value("Class", 99);
            Require(!(bool)Call(controller, "IsEditableDraftAvailable", bogusCtx));
            var appt = new FakeCom().Value("Class", 26).Value("Subject", "Meeting");
            var apptInsp = new FakeCom().Value("Class", 35).Value("CurrentItem", appt);
            Require(!(bool)Call(controller, "IsEditableDraftAvailable", apptInsp));
            Call(controller, "ExecuteExportOrApprovalAction", "Approval", apptInsp);
            Call(controller, "ExecuteExportOrApprovalAction", "SaveEmail", apptInsp);
            Require(appHarness.CreateItemFromTemplateCalls == 0 && Directory.GetFiles(exportDir, "*.msg").Length == 0);

            // 3. Plain-text unsaved draft still blocked from formatting with plain-text reason (not Outbox error)
            var plainDraft = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false, bodyFormat: 1, bodyText: "Plain draft");
            Call(controller, "ExecuteDraftAction", "FormatSelection", plainDraft.Inspector);
            Require(plainDraft.Word.UndoStarts == 0 && (UiPrompts.LastNotification ?? "").Contains("Plain-text"));

            // 4. Sent/received mail in Inbox: editing stays blocked, legitimate read-only exports & Forward Approval preserved!
            var received = MakeMailHarness(inbox, entryId: "rx-inbox-1", sent: true, submitted: false, bodyFormat: 2, bodyText: "Received message body");
            received.Mail.Method("Forward", args =>
            {
                received.ForwardCalls++;
                return ((Func<object[], object>)appHarness.App.Methods["CreateItemFromTemplate"])(new object[] { "fwd", null });
            });
            var readInsp = new FakeCom().Value("Class", 35).Value("CurrentItem", received.Mail).Value("EditorType", 4);

            Require(!(bool)Call(controller, "IsEditableDraftAvailable", readInsp));
            Call(controller, "ExecuteDraftAction", "FormatSelection", readInsp);
            Require((UiPrompts.LastNotification ?? "").Contains("sent or received"));
            Call(controller, "ExecuteExportOrApprovalAction", "ReviewDraft", readInsp);
            Require((UiPrompts.LastNotification ?? "").Contains("unsent draft"));

            // Read-only SaveEmail, Respond, and Approval Forward all work in Reading Inspector AND Inbox Explorer Selection
            Call(controller, "ExecuteExportOrApprovalAction", "SaveEmail", readInsp);
            Call(controller, "ExecuteExportOrApprovalAction", "Respond", readInsp);
            Call(controller, "ExecuteExportOrApprovalAction", "Approval", readInsp);
            Require(received.SaveCalls == 0 && received.ForwardCalls == 1 && appHarness.ApprovalTargetSaves == 1);
            Require(Directory.GetFiles(exportDir, "*.msg").Length == 2);

            var inboxExp = new FakeCom().Value("Class", 34).Value("CurrentFolder", inbox)
                .Value("ActiveInlineResponse", null)
                .Value("Selection", new FakeList(received.Mail));
            Call(controller, "ExecuteExportOrApprovalAction", "SaveEmail", inboxExp);
            Call(controller, "ExecuteExportOrApprovalAction", "Respond", inboxExp);
            Call(controller, "ExecuteExportOrApprovalAction", "Approval", inboxExp);
            Require(received.SaveCalls == 0 && received.ForwardCalls == 2 && appHarness.ApprovalTargetSaves == 2);
            Require(Directory.GetFiles(exportDir, "*.msg").Length == 4);
        }

        private static void CaseG_ExplorerOutboxNeverTouchesSelectionOrInline()
        {
            var store1 = MakeStore("outbox-default");
            var store2 = MakeStore("shared-de-outbox");
            var folders = new Func<FakeCom>[]
            {
                () => MakeFolder("Outbox", "outbox-default", store1),
                () => MakeFolder("Postausgang", "shared-de-outbox", store2),
                () => null // Unverifiable CurrentFolder
            };

            foreach (var makeFolder in folders)
            {
                int selectionAccess = 0, inlineAccess = 0, inlineEditorAccess = 0;
                FakeCom folder = makeFolder();
                var explorer = new FakeCom().Value("Class", 34);
                if (folder != null)
                {
                    explorer.Value("CurrentFolder", folder);
                }
                explorer.OnGet = name =>
                {
                    if (name == "CurrentFolder") throw new IOException("Unreadable CurrentFolder");
                    if (name == "Selection") { selectionAccess++; throw new InvalidOperationException("Selection must not be accessed in Outbox!"); }
                    if (name == "ActiveInlineResponse") { inlineAccess++; throw new InvalidOperationException("ActiveInlineResponse must not be accessed in Outbox!"); }
                    if (name == "ActiveInlineResponseWordEditor") { inlineEditorAccess++; throw new InvalidOperationException("ActiveInlineResponseWordEditor must not be accessed in Outbox!"); }
                    return null;
                };

                object controller = Create("Outlook", "OutlookController", new FakeCom());
                controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, CreateTempExportDir());

                Require(!(bool)Call(controller, "IsEditableDraftAvailable", explorer));
                Require(!(bool)Call(controller, "IsInlineDraftAvailable", explorer));
                Call(controller, "ExecuteDraftAction", "FormatSelection", explorer);
                Call(controller, "ExecuteDraftAction", "PasteFormatOverwrite", explorer);
                Call(controller, "ExecuteEditorAction", "Spacing0", explorer);
                Call(controller, "ExecuteTablePresetAction", "CopyTableFormat", explorer);
                Call(controller, "ExecuteTablePresetAction", "PasteTableFormat", explorer);
                Call(controller, "ExecuteTablePresetAction", "ApplyDefaultTable", explorer);
                Call(controller, "ExecuteExportOrApprovalAction", "Approval", explorer);
                Call(controller, "ExecuteExportOrApprovalAction", "SafeReplyAll", explorer);
                Call(controller, "ExecuteExportOrApprovalAction", "Respond", explorer);
                Call(controller, "ExecuteExportOrApprovalAction", "ReviewDraft", explorer);
                Call(controller, "ExecuteExportOrApprovalAction", "SaveEmail", explorer);
                Call(controller, "ExecuteExportOrApprovalAction", "SaveEmailSubject", explorer);
                Call(controller, "ExecuteCopyDetailAction", "ItemTime", explorer);

                Require(selectionAccess == 0 && inlineAccess == 0 && inlineEditorAccess == 0);
            }
        }

        private static void CaseH_StateChangeBeforeMutationOrExportStopsSafely()
        {
            var store = MakeStore("outbox-1");
            var outbox = MakeFolder("Outbox", "outbox-1", store);
            var inbox = MakeFolder("Inbox", "inbox-1", store);

            // H1: Margins -> Set state changes to Submitted=True during modal PromptTextInput -> zero padding writes
            {
                var draft = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false);
                object controller = Create("Outlook", "OutlookController", new FakeCom());
                UiPrompts.AutomationHook = new PromptMutatingHook(() => draft.Mail.Values["Submitted"] = true, "0.05");
                try { Call(controller, "ExecuteMarginAction", "Set", draft.Inspector); }
                finally { UiPrompts.AutomationHook = null; }
                Require(draft.Word.PaddingWrites == 0 && draft.Word.UndoStarts == 0);
            }

            // H2: FormatSelection transitions to persisted Outbox between initial check and RunWithUndo -> zero writes
            {
                var draft = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false);
                draft.Word.Selection.Values.Remove("StoryType");
                draft.Word.Selection.OnGet = name =>
                {
                    if (name == "StoryType")
                    {
                        draft.Mail.Values["EntryID"] = "persisted-outbox-midflight";
                        return 1;
                    }
                    return null;
                };
                object controller = Create("Outlook", "OutlookController", new FakeCom());
                Call(controller, "ExecuteDraftAction", "FormatSelection", draft.Inspector);
                Require(draft.Word.UndoStarts == 0 && draft.Word.FormatWrites == 0);
            }

            // H3: SaveEmailSubject state changes to Submitted=True during custom subject dialog -> zero Save / SaveAs
            {
                var draft = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false);
                var appHarness = MakeOutlookAppHarness("Synthetic draft body");
                object controller = Create("Outlook", "OutlookController", appHarness.App);
                string exportDir = CreateTempExportDir();
                controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, exportDir);
                UiPrompts.AutomationHook = new PromptMutatingHook(() => draft.Mail.Values["Submitted"] = true, "Custom Subject");
                try { Call(controller, "ExecuteExportOrApprovalAction", "SaveEmailSubject", draft.Inspector); }
                finally { UiPrompts.AutomationHook = null; }
                Require(draft.SaveCalls == 0 && draft.SaveAsCalls == 0 && Directory.GetFiles(exportDir, "*.msg").Length == 0);
            }

            // H4: Inline SaveEmail transitions to Submitted=True during Display(false) pop-out -> zero Save / SaveAs
            {
                var draft = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false);
                draft.Mail.Method("Display", args => { draft.Mail.Values["Submitted"] = true; return null; });
                var explorer = new FakeCom().Value("Class", 34).Value("CurrentFolder", inbox)
                    .Value("ActiveInlineResponse", draft.Mail)
                    .Value("ActiveInlineResponseWordEditor", draft.Word.Document);
                var appHarness = MakeOutlookAppHarness("Synthetic draft body");
                object controller = Create("Outlook", "OutlookController", appHarness.App);
                string exportDir = CreateTempExportDir();
                controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, exportDir);
                Call(controller, "ExecuteExportOrApprovalAction", "SaveEmail", explorer);
                Require(draft.SaveCalls == 0 && draft.SaveAsCalls == 0 && Directory.GetFiles(exportDir, "*.msg").Length == 0);
            }

            // H5: Approval transitions to Submitted=True between initial check and OFT snapshot -> zero SaveAs / CreateItemFromTemplate
            {
                var draft = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false);
                var attachments = new FakeCom { OnGet = name => { if (name == "Count") { draft.Mail.Values["Submitted"] = true; return 0; } return null; } };
                draft.Mail.Values["Attachments"] = attachments;
                var appHarness = MakeOutlookAppHarness("Synthetic draft body");
                object controller = Create("Outlook", "OutlookController", appHarness.App);
                Call(controller, "ExecuteExportOrApprovalAction", "Approval", draft.Inspector);
                Require(draft.SaveAsCalls == 0 && appHarness.CreateItemFromTemplateCalls == 0);
            }

            // H6: Prompt export (ReviewDraft) transitions to persisted Outbox right before SaveAs -> zero SaveAs / MSG output
            {
                var draft = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false);
                var attachments = new FakeCom { OnGet = name => { if (name == "Count") { draft.Mail.Values["EntryID"] = "persisted-ob-before-saveas"; return 0; } return null; } };
                draft.Mail.Values["Attachments"] = attachments;
                var appHarness = MakeOutlookAppHarness("Synthetic draft body");
                object controller = Create("Outlook", "OutlookController", appHarness.App);
                string exportDir = CreateTempExportDir();
                controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, exportDir);
                Call(controller, "ExecuteExportOrApprovalAction", "ReviewDraft", draft.Inspector);
                Require(draft.SaveAsCalls == 0 && Directory.GetFiles(exportDir, "*.msg").Length == 0);
            }

            // H7: Explorer switches CurrentFolder to Outbox during SaveEmailSubject prompt -> stops before touching ActiveInlineResponse/Save/SaveAs
            {
                var draft = MakeMailHarness(outbox, entryId: "", sent: false, submitted: false);
                int postSwitchInlineReads = 0;
                bool switched = false;
                var explorer = new FakeCom().Value("Class", 34).Value("CurrentFolder", inbox)
                    .Value("ActiveInlineResponseWordEditor", draft.Word.Document);
                explorer.OnGet = name =>
                {
                    if (name == "ActiveInlineResponse")
                    {
                        if (switched) { postSwitchInlineReads++; throw new InvalidOperationException("Must not read ActiveInlineResponse after switch to Outbox!"); }
                        return draft.Mail;
                    }
                    return null;
                };
                var appHarness = MakeOutlookAppHarness("Synthetic draft body");
                object controller = Create("Outlook", "OutlookController", appHarness.App);
                string exportDir = CreateTempExportDir();
                controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, exportDir);
                UiPrompts.AutomationHook = new PromptMutatingHook(() =>
                {
                    switched = true;
                    explorer.Values["CurrentFolder"] = outbox;
                }, "Custom Subject");
                try { Call(controller, "ExecuteExportOrApprovalAction", "SaveEmailSubject", explorer); }
                finally { UiPrompts.AutomationHook = null; }
                Require(postSwitchInlineReads == 0 && draft.SaveCalls == 0 && draft.SaveAsCalls == 0 && Directory.GetFiles(exportDir, "*.msg").Length == 0);
            }

            // H8: SafeReplyAll transitions to Submitted=True between initial guard and ReplyAll() -> zero ReplyAll calls
            {
                int replyAllCalls = 0, sentReads = 0;
                var received = new FakeCom()
                    .Value("Class", 43)
                    .Value("EntryID", "rx-h8-1")
                    .Value("Submitted", false)
                    .Value("Parent", inbox)
                    .Method("ReplyAll", _ => { replyAllCalls++; return null; });
                received.OnGet = name =>
                {
                    if (name == "Sent")
                    {
                        sentReads++;
                        if (sentReads >= 2) received.Values["Submitted"] = true;
                        return true;
                    }
                    return null;
                };
                var readInsp = new FakeCom().Value("Class", 35).Value("CurrentItem", received);
                object controller = Create("Outlook", "OutlookController", new FakeCom());
                Call(controller, "ExecuteExportOrApprovalAction", "SafeReplyAll", readInsp);
                Require(replyAllCalls == 0);
            }
        }

        private static void CellColorPainterWorksAcrossAllFourOfficeAppsAndComSinksExposeIDispatch()
        {
            // 1. Verify Word & PowerPoint selection event sinks expose BOTH their documented event IID and IDispatch
            var wordSink = new WordSelectionEventsSink(_ => { });
            RequireComSinkExposesEventAndDispatch(wordSink, WordSelectionEventsSink.ApplicationEvents4Guid);

            object pptSink = Activator.CreateInstance(
                TypeFor("PowerPoint", "PowerPointAppEventsSink"),
                BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance,
                null,
                new object[] { (Action<object>)(_ => { }) },
                null);
            RequireComSinkExposesEventAndDispatch(pptSink, new Guid("914934C2-5A91-11CF-8700-00AA0060263B"));

            // 2. Verify Ribbon XML toggleButtons exist and validate across all 5 ribbons
            XNamespace ns = "http://schemas.microsoft.com/office/2009/07/customui";
            string excelXml = (string)Call(Create("Excel", "ExcelAddIn"), "GetRibbonXml");
            string wordXml = (string)Call(Create("Word", "WordAddIn"), "GetRibbonXml");
            string pptXml = (string)Call(Create("PowerPoint", "PowerPointAddIn"), "GetRibbonXml");
            object olAddIn = Create("Outlook", "OutlookAddIn");
            string olCmpXml = (string)Call(olAddIn, "GetCustomUI", "Microsoft.Outlook.Mail.Compose");
            string olExpXml = (string)Call(olAddIn, "GetCustomUI", "Microsoft.Outlook.Explorer");

            foreach (string rx in new[] { excelXml, wordXml, pptXml, olCmpXml, olExpXml })
            {
                IntegrationContext.ValidateRibbonXml(rx);
                var doc = XDocument.Parse(rx);
                Require(doc.Descendants(ns + "toggleButton").Any(t =>
                    (string)t.Attribute("tag") == "FillOnly" &&
                    (string)t.Attribute("onAction") == "OnCellColorPaintToggle" &&
                    (string)t.Attribute("getPressed") == "GetCellColorPaintPressed"));
                Require(doc.Descendants(ns + "toggleButton").Any(t =>
                    (string)t.Attribute("tag") == "FillAndText" &&
                    (string)t.Attribute("onAction") == "OnCellColorPaintToggle" &&
                    (string)t.Attribute("getPressed") == "GetCellColorPaintPressed"));
            }

            // Excel has dedicated grpCellPaint + Home -> More mirror; Outlook Compose gates painter via GetDraftFormatEnabled
            var exDoc = XDocument.Parse(excelXml);
            Require(exDoc.Descendants(ns + "group").Any(g => (string)g.Attribute("id") == "grpCellPaint"));
            Require(exDoc.Descendants(ns + "toggleButton").Any(t => (string)t.Attribute("id") == "homeMorePaintCellFill"));
            Require(exDoc.Descendants(ns + "toggleButton").Any(t => (string)t.Attribute("id") == "homeMorePaintCellFillText"));
            var olCmpDoc = XDocument.Parse(olCmpXml);
            Require(olCmpDoc.Descendants(ns + "toggleButton").Single(t => (string)t.Attribute("id") == "tglOlPaintCellFill").Attribute("getEnabled")?.Value == "GetDraftFormatEnabled");
            Require(olCmpDoc.Descendants(ns + "toggleButton").Single(t => (string)t.Attribute("id") == "tglOlPaintCellFillText").Attribute("getEnabled")?.Value == "GetDraftFormatEnabled");

            int navyOle = ColorPalette.ToOleColor(System.Drawing.Color.FromArgb(0x1E, 0x3A, 0x5F));
            int lightOle = ColorPalette.ToOleColor(System.Drawing.Color.FromArgb(0xED, 0xF2, 0xF7));
            int whiteOle = ColorPalette.ToOleColor(System.Drawing.Color.White);
            int inkOle = ColorPalette.ToOleColor(System.Drawing.Color.FromArgb(0x11, 0x18, 0x27));

            // 3. EXCEL: DisplayFormat sniffing (e.g. Excel Table Style), FillOnly vs FillAndText, No Fill clearing, same-cell ignore, auto-disarm
            {
                var wb = new FakeCom().Value("Name", "PaintBook.xlsx");
                var ws = new FakeCom().Value("Name", "Sheet1").Value("Parent", wb);
                var win = new FakeCom();

                FakeCom MakeExcelCell(string addr, int directPat, int directFill, int dispPat, int dispFill, int directText, int dispText)
                {
                    var directInt = new FakeCom().Value("Pattern", directPat).Value("ColorIndex", directPat).Value("Color", directFill);
                    var directFnt = new FakeCom().Value("Color", directText).Value("ColorIndex", 1);
                    var dispInt = new FakeCom().Value("Pattern", dispPat).Value("ColorIndex", dispPat).Value("Color", dispFill);
                    var dispFnt = new FakeCom().Value("Color", dispText).Value("ColorIndex", 1);
                    var dispFmt = new FakeCom().Value("Interior", dispInt).Value("Font", dispFnt);
                    var cell = new FakeCom()
                        .Value("Address", addr)
                        .Value("Worksheet", ws)
                        .Value("Interior", directInt)
                        .Value("Font", directFnt)
                        .Value("DisplayFormat", dispFmt);
                    cell.Value("Areas", new FakeList(cell));
                    cell.Value("Cells", new FakeCom { OnIndex = _ => cell });
                    return cell;
                }

                // A1 simulates an Excel Table styled header: direct Interior is xlNone (-4142), DisplayFormat shows Navy + White
                var cellA1 = MakeExcelCell("$A$1", -4142, whiteOle, 1, navyOle, inkOle, whiteOle);
                var cellB1 = MakeExcelCell("$B$1", 1, lightOle, 1, lightOle, inkOle, inkOle);
                var cellC1 = MakeExcelCell("$C$1", -4142, whiteOle, -4142, whiteOle, inkOle, inkOle);

                var app = new FakeCom().Value("ActiveWorkbook", wb).Value("ActiveWindow", win).Value("Selection", cellA1);
                object excelCtrl = Create("Excel", "ExcelController", app);
                var spy = new RibbonSpy();
                Call(excelCtrl, "OnRibbonLoad", spy);

                // Arm FillOnly on A1 -> same-cell event keeps armed -> click B1 pastes Navy fill ONLY and auto-disarms
                Call(excelCtrl, "ToggleCellColorPainter", "FillOnly", true);
                Require((bool)Call(excelCtrl, "GetCellColorPaintPressed", "FillOnly"));
                Require(((string)Call(excelCtrl, "GetCellColorPaintSupertip", "FillOnly")).Contains("#1E3A5F"));
                Call(excelCtrl, "OnSheetSelectionChanged", ws, cellA1); // same cell ignored
                Require((bool)Call(excelCtrl, "GetCellColorPaintPressed", "FillOnly"));

                app.Values["Selection"] = cellB1;
                Call(excelCtrl, "OnSheetSelectionChanged", ws, cellB1);
                Require(!(bool)Call(excelCtrl, "GetCellColorPaintPressed", "FillOnly"));
                Require(Convert.ToInt32(((FakeCom)cellB1.Values["Interior"]).Values["Pattern"]) == 1);
                Require(Convert.ToInt32(((FakeCom)cellB1.Values["Interior"]).Values["Color"]) == navyOle);
                Require(Convert.ToInt32(((FakeCom)cellB1.Values["Font"]).Values["Color"]) == inkOle); // text untouched!

                // Arm FillAndText on A1 -> click B1 pastes Navy fill AND White text!
                app.Values["Selection"] = cellA1;
                Call(excelCtrl, "ToggleCellColorPainter", "FillAndText", true);
                Require((bool)Call(excelCtrl, "GetCellColorPaintPressed", "FillAndText"));
                app.Values["Selection"] = cellB1;
                Call(excelCtrl, "OnSheetSelectionChanged", ws, cellB1);
                Require(!(bool)Call(excelCtrl, "GetCellColorPaintPressed", "FillAndText"));
                Require(Convert.ToInt32(((FakeCom)cellB1.Values["Interior"]).Values["Color"]) == navyOle);
                Require(Convert.ToInt32(((FakeCom)cellB1.Values["Font"]).Values["Color"]) == whiteOle);

                // Arm FillOnly on C1 (No Fill!) -> click B1 clears B1 fill to xlNone (-4142) without touching text!
                app.Values["Selection"] = cellC1;
                Call(excelCtrl, "ToggleCellColorPainter", "FillOnly", true);
                app.Values["Selection"] = cellB1;
                Call(excelCtrl, "OnSheetSelectionChanged", ws, cellB1);
                Require(Convert.ToInt32(((FakeCom)cellB1.Values["Interior"]).Values["Pattern"]) == -4142);
                Require(Convert.ToInt32(((FakeCom)cellB1.Values["Font"]).Values["Color"]) == whiteOle);
            }

            // 4. WORD: Style-inherited XML fallback sniffing, single-cell targeting, same-cell ignore, non-table cancel
            {
                const string styledWordXml = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<pkg:package xmlns:pkg=""http://schemas.microsoft.com/office/2006/xmlPackage"">
  <pkg:part pkg:name=""/word/styles.xml"" pkg:contentType=""application/xml"">
    <pkg:xmlData>
      <w:styles xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
        <w:style w:type=""table"" w:styleId=""CorpTbl"">
          <w:tblStylePr w:type=""firstRow"">
            <w:tcPr><w:shd w:val=""clear"" w:fill=""1E3A5F""/></w:tcPr>
            <w:rPr><w:color w:val=""FFFFFF""/></w:rPr>
          </w:tblStylePr>
        </w:style>
      </w:styles>
    </pkg:xmlData>
  </pkg:part>
  <pkg:part pkg:name=""/word/document.xml"" pkg:contentType=""application/xml"">
    <pkg:xmlData>
      <w:document xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
        <w:body>
          <w:tbl>
            <w:tblPr><w:tblStyle w:val=""CorpTbl""/><w:tblLook w:firstRow=""1""/></w:tblPr>
            <w:tr><w:tc><w:p><w:r><w:t>H1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>H2</w:t></w:r></w:p></w:tc></w:tr>
            <w:tr><w:tc><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc></w:tr>
          </w:tbl>
        </w:body>
      </w:document>
    </pkg:xmlData>
  </pkg:part>
</pkg:package>";

                FakeCom MakeWordCell(int r, int c, int bgOle, int textOle)
                {
                    var shading = new FakeCom().Value("Texture", 0).Value("BackgroundPatternColor", bgOle);
                    var font = new FakeCom().Value("Color", textOle);
                    var range = new FakeCom().Value("Font", font).Value("Characters", new FakeList());
                    return new FakeCom().Value("RowIndex", r).Value("ColumnIndex", c).Value("Shading", shading).Value("Range", range);
                }

                // R1C1 reports wdColorAutomatic (-16777216) in COM because colour comes from Word Table Style -> XML fallback resolves Navy + White!
                var c11 = MakeWordCell(1, 1, -16777216, -16777216);
                var c21 = MakeWordCell(2, 1, lightOle, inkOle);
                var c22 = MakeWordCell(2, 2, lightOle, inkOle);
                var tbl = new FakeCom().Value("Range", new FakeCom().Value("Start", 10).Value("WordOpenXML", styledWordXml));
                var doc = new FakeCom().Value("Name", "Doc1.docx");

                FakeCom MakeWordSel(bool inTable, FakeCom cell)
                {
                    var info = new FakeCom { OnIndex = _ => inTable };
                    var s = new FakeCom()
                        .Value("Document", doc)
                        .Value("Information", info)
                        .Value("Tables", inTable ? new FakeList(tbl) : new FakeList())
                        .Value("Cells", inTable && cell != null ? new FakeList(cell) : new FakeList())
                        .Value("Font", new FakeCom().Value("Color", -16777216));
                    return s;
                }

                var win = new FakeCom().Value("Document", doc).Value("Selection", MakeWordSel(true, c11));
                var undo = new FakeCom().Method("StartCustomRecord", _ => null).Method("EndCustomRecord", _ => null);
                var wordApp = new FakeCom().Value("Documents", new FakeList(doc)).Value("ActiveWindow", win).Value("UndoRecord", undo);
                object wordCtrl = Create("Word", "WordController", wordApp);

                // FillOnly from style-inherited R1C1 -> click R2C1 -> ONLY R2C1 fill changes to Navy, R2C1 text stays Ink, R2C2 untouched!
                Call(wordCtrl, "ToggleCellColorPainter", "FillOnly", true);
                Require((bool)Call(wordCtrl, "GetCellColorPaintPressed", "FillOnly"));
                Call(wordCtrl, "OnWordWindowSelectionChange", MakeWordSel(true, c11)); // same cell stays armed
                Require((bool)Call(wordCtrl, "GetCellColorPaintPressed", "FillOnly"));

                var sel21 = MakeWordSel(true, c21);
                win.Values["Selection"] = sel21;
                Call(wordCtrl, "OnWordWindowSelectionChange", sel21);
                Require(!(bool)Call(wordCtrl, "GetCellColorPaintPressed", "FillOnly"));
                Require(Convert.ToInt32(((FakeCom)c21.Values["Shading"]).Values["BackgroundPatternColor"]) == navyOle);
                Require(Convert.ToInt32(((FakeCom)((FakeCom)c21.Values["Range"]).Values["Font"]).Values["Color"]) == inkOle);
                Require(Convert.ToInt32(((FakeCom)c22.Values["Shading"]).Values["BackgroundPatternColor"]) == lightOle);

                // FillAndText from R1C1 -> click R2C1 -> BOTH fill (Navy) and text (White) applied!
                win.Values["Selection"] = MakeWordSel(true, c11);
                Call(wordCtrl, "ToggleCellColorPainter", "FillAndText", true);
                win.Values["Selection"] = sel21;
                Call(wordCtrl, "OnWordWindowSelectionChange", sel21);
                Require(Convert.ToInt32(((FakeCom)c21.Values["Shading"]).Values["BackgroundPatternColor"]) == navyOle);
                Require(Convert.ToInt32(((FakeCom)((FakeCom)c21.Values["Range"]).Values["Font"]).Values["Color"]) == whiteOle);

                // Clicking outside a table while armed cancels & disarms without painting
                win.Values["Selection"] = sel21;
                Call(wordCtrl, "ToggleCellColorPainter", "FillOnly", true);
                Require((bool)Call(wordCtrl, "GetCellColorPaintPressed", "FillOnly"));
                var selOutside = MakeWordSel(false, null);
                win.Values["Selection"] = selOutside;
                Call(wordCtrl, "OnWordWindowSelectionChange", selOutside);
                Require(!(bool)Call(wordCtrl, "GetCellColorPaintPressed", "FillOnly"));
                Require(Convert.ToInt32(((FakeCom)c22.Values["Shading"]).Values["BackgroundPatternColor"]) == lightOle);
            }

            // 5. POWERPOINT: Single-cell FillOnly, FillAndText, No Fill clearing, and whole-table-border cancel guard
            {
                FakeCom MakePptCell(int id, int fillVis, int fillRgb, int textRgb)
                {
                    var fillFore = new FakeCom().Value("RGB", fillRgb);
                    var fill = new FakeCom().Value("Visible", fillVis).Value("ForeColor", fillFore).Method("Solid", _ => null);
                    var fontFore = new FakeCom().Value("RGB", textRgb);
                    var fontFill = new FakeCom().Value("Visible", -1).Value("ForeColor", fontFore).Method("Solid", _ => null);
                    var font = new FakeCom().Value("Fill", fontFill);
                    var tr = new FakeCom().Value("Font", font);
                    var tf2 = new FakeCom().Value("TextRange", tr);
                    var shp = new FakeCom().Value("Id", id).Value("Fill", fill).Value("TextFrame2", tf2);
                    return new FakeCom().Value("Selected", false).Value("Shape", shp);
                }

                var p11 = MakePptCell(11, -1, navyOle, whiteOle);
                var p12 = MakePptCell(12, -1, lightOle, inkOle);
                var p21 = MakePptCell(21, 0, 0, inkOle); // No Fill!
                var p22 = MakePptCell(22, -1, lightOle, inkOle);
                FakeCom[,] grid = { { p11, p12 }, { p21, p22 } };
                var slide = new FakeCom().Value("SlideID", 256);
                var pptTbl = new FakeCom()
                    .Value("Rows", new FakeList(new object(), new object()))
                    .Value("Columns", new FakeList(new object(), new object()))
                    .Method("Cell", args => grid[Convert.ToInt32(args[0]) - 1, Convert.ToInt32(args[1]) - 1]);
                var tblShape = new FakeCom().Value("Id", 7).Value("HasTable", -1).Value("Parent", slide).Value("Table", pptTbl);
                var pptSel = new FakeCom().Value("Type", 2).Value("HasChildShapeRange", false).Value("ShapeRange", new FakeList(tblShape));
                var pptWin = new FakeCom().Value("Selection", pptSel);
                var pptApp = new FakeCom()
                    .Value("Presentations", new FakeList(new object()))
                    .Value("ActiveWindow", pptWin)
                    .Method("StartNewUndoEntry", _ => null);
                object pptCtrl = Create("PowerPoint", "PowerPointController", pptApp);

                void SelectOnly(FakeCom target)
                {
                    foreach (var cell in new[] { p11, p12, p21, p22 }) cell.Values["Selected"] = ReferenceEquals(cell, target);
                }

                // FillOnly from p11 -> p12: only p12 fill changes to Navy, text stays Ink, p22 untouched
                SelectOnly(p11);
                Call(pptCtrl, "ToggleCellColorPainter", "FillOnly", true);
                Require((bool)Call(pptCtrl, "GetCellColorPaintPressed", "FillOnly"));
                SelectOnly(p12);
                Call(pptCtrl, "OnPowerPointWindowSelectionChange", pptSel);
                Require(!(bool)Call(pptCtrl, "GetCellColorPaintPressed", "FillOnly"));
                Require(Convert.ToInt32(((FakeCom)((FakeCom)((FakeCom)p12.Values["Shape"]).Values["Fill"]).Values["ForeColor"]).Values["RGB"]) == navyOle);
                Require(Convert.ToInt32(((FakeCom)((FakeCom)((FakeCom)((FakeCom)((FakeCom)((FakeCom)p12.Values["Shape"]).Values["TextFrame2"]).Values["TextRange"]).Values["Font"]).Values["Fill"]).Values["ForeColor"]).Values["RGB"]) == inkOle);
                Require(Convert.ToInt32(((FakeCom)((FakeCom)((FakeCom)p22.Values["Shape"]).Values["Fill"]).Values["ForeColor"]).Values["RGB"]) == lightOle);

                // FillAndText from p11 -> p12: both Navy fill and White text applied
                SelectOnly(p11);
                Call(pptCtrl, "ToggleCellColorPainter", "FillAndText", true);
                SelectOnly(p12);
                Call(pptCtrl, "OnPowerPointWindowSelectionChange", pptSel);
                Require(Convert.ToInt32(((FakeCom)((FakeCom)((FakeCom)((FakeCom)((FakeCom)((FakeCom)p12.Values["Shape"]).Values["TextFrame2"]).Values["TextRange"]).Values["Font"]).Values["Fill"]).Values["ForeColor"]).Values["RGB"]) == whiteOle);

                // No Fill from p21 -> p12: clears p12 Fill.Visible to 0
                SelectOnly(p21);
                Call(pptCtrl, "ToggleCellColorPainter", "FillOnly", true);
                SelectOnly(p12);
                Call(pptCtrl, "OnPowerPointWindowSelectionChange", pptSel);
                Require(Convert.ToInt32(((FakeCom)((FakeCom)p12.Values["Shape"]).Values["Fill"]).Values["Visible"]) == 0);

                // Whole-table selection (no individual cell.Selected) while armed cancels instead of repainting whole table
                SelectOnly(p11);
                Call(pptCtrl, "ToggleCellColorPainter", "FillOnly", true);
                SelectOnly(null);
                Call(pptCtrl, "OnPowerPointWindowSelectionChange", pptSel);
                Require(!(bool)Call(pptCtrl, "GetCellColorPaintPressed", "FillOnly"));
                Require(Convert.ToInt32(((FakeCom)((FakeCom)((FakeCom)p22.Values["Shape"]).Values["Fill"]).Values["ForeColor"]).Values["RGB"]) == lightOle);
            }

            // 6. CLASSIC OUTLOOK: Single-cell FillAndText, strict cross-window isolation, and post-arm Submitted guard!
            {
                FakeCom MakeOlCell(int r, int c, int bgOle, int textOle)
                {
                    var shading = new FakeCom().Value("Texture", 0).Value("BackgroundPatternColor", bgOle);
                    var font = new FakeCom().Value("Color", textOle);
                    var range = new FakeCom().Value("Font", font).Value("Characters", new FakeList());
                    return new FakeCom().Value("RowIndex", r).Value("ColumnIndex", c).Value("Shading", shading).Value("Range", range);
                }

                var olUndo = new FakeCom().Method("StartCustomRecord", _ => null).Method("EndCustomRecord", _ => null);
                var olWordApp = new FakeCom().Value("UndoRecord", olUndo);
                var draftA_c11 = MakeOlCell(1, 1, navyOle, whiteOle);
                var draftA_c12 = MakeOlCell(1, 2, lightOle, inkOle);
                var draftB_c11 = MakeOlCell(1, 1, lightOle, inkOle);

                var draftATbl = new FakeCom().Value("Range", new FakeCom().Value("Start", 5));
                var draftBTbl = new FakeCom().Value("Range", new FakeCom().Value("Start", 5));
                var docA = new FakeCom().Value("Application", olWordApp);
                var docB = new FakeCom().Value("Application", olWordApp);

                FakeCom MakeOlSel(FakeCom d, FakeCom t, FakeCom cell)
                {
                    return new FakeCom()
                        .Value("Document", d)
                        .Value("Information", new FakeCom { OnIndex = _ => true })
                        .Value("Tables", new FakeList(t))
                        .Value("Cells", new FakeList(cell))
                        .Value("Font", new FakeCom().Value("Color", -16777216));
                }

                var winA = new FakeCom().Value("Selection", MakeOlSel(docA, draftATbl, draftA_c11));
                docA.Values["ActiveWindow"] = winA;

                var store = new FakeCom().Value("StoreID", "S1");
                var draftsFolder = new FakeCom().Value("Name", "Drafts").Value("EntryID", "DRAFTS-1").Value("StoreID", "S1").Value("Store", store);
                var outboxFolder = new FakeCom().Value("Name", "Outbox").Value("EntryID", "OUTBOX-1").Value("StoreID", "S1").Value("Store", store);
                store.Method("GetDefaultFolder", args => Convert.ToInt32(args[0]) == 4 ? outboxFolder : draftsFolder);

                var mailA = new FakeCom()
                    .Value("Class", 43)
                    .Value("Sent", false)
                    .Value("Submitted", false)
                    .Value("EntryID", "DRAFT-A-1")
                    .Value("BodyFormat", 2)
                    .Value("Parent", draftsFolder);
                var inspA = new FakeCom().Value("Class", 35).Value("CurrentItem", mailA).Value("EditorType", 4).Value("WordEditor", docA);
                var inspB = new FakeCom().Value("Class", 35);

                var nsObj = new FakeCom().Method("GetDefaultFolder", args => Convert.ToInt32(args[0]) == 4 ? outboxFolder : draftsFolder);
                var olApp = new FakeCom().Value("Session", nsObj);
                object olCtrl = Create("Outlook", "OutlookController", olApp);

                // A. Arm FillAndText in draft A -> pressed for inspA, NOT pressed for inspB!
                Call(olCtrl, "ToggleCellColorPainter", "FillAndText", true, inspA);
                Require((bool)Call(olCtrl, "GetCellColorPaintPressed", "FillAndText", inspA));
                Require(!(bool)Call(olCtrl, "GetCellColorPaintPressed", "FillAndText", inspB));

                // Click draftA_c12 in draft A -> applies Navy + White to c12 and disarms
                var selA12 = MakeOlSel(docA, draftATbl, draftA_c12);
                winA.Values["Selection"] = selA12;
                Call(olCtrl, "InvokeCommandForAutomation", "SimulateSelectionChange", "", selA12);
                Require(!(bool)Call(olCtrl, "GetCellColorPaintPressed", "FillAndText", inspA));
                Require(Convert.ToInt32(((FakeCom)draftA_c12.Values["Shading"]).Values["BackgroundPatternColor"]) == navyOle);
                Require(Convert.ToInt32(((FakeCom)((FakeCom)draftA_c12.Values["Range"]).Values["Font"]).Values["Color"]) == whiteOle);

                // B. Cross-window isolation: arm in draft A -> selection event fires in draft B -> disarms & NEVER touches draft B!
                winA.Values["Selection"] = MakeOlSel(docA, draftATbl, draftA_c11);
                Call(olCtrl, "ToggleCellColorPainter", "FillOnly", true, inspA);
                Require((bool)Call(olCtrl, "GetCellColorPaintPressed", "FillOnly", inspA));
                var selB11 = MakeOlSel(docB, draftBTbl, draftB_c11);
                Call(olCtrl, "InvokeCommandForAutomation", "SimulateSelectionChange", "", selB11);
                Require(!(bool)Call(olCtrl, "GetCellColorPaintPressed", "FillOnly", inspA));
                Require(Convert.ToInt32(((FakeCom)draftB_c11.Values["Shading"]).Values["BackgroundPatternColor"]) == lightOle);

                // C. Post-arm state change guard: arm on draft A -> mail becomes Submitted=true before next click -> blocked!
                ((FakeCom)draftA_c12.Values["Shading"]).Values["BackgroundPatternColor"] = lightOle;
                winA.Values["Selection"] = MakeOlSel(docA, draftATbl, draftA_c11);
                Call(olCtrl, "ToggleCellColorPainter", "FillOnly", true, inspA);
                mailA.Values["Submitted"] = true;
                Call(olCtrl, "InvokeCommandForAutomation", "SimulateSelectionChange", "", selA12);
                Require(!(bool)Call(olCtrl, "GetCellColorPaintPressed", "FillOnly", inspA));
                Require(Convert.ToInt32(((FakeCom)draftA_c12.Values["Shading"]).Values["BackgroundPatternColor"]) == lightOle);
            }
        }

        private static void OkoXlAuditVisualisationCompareAndCommentRefPasteWorkEndToEnd()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "OKO_XL_SafeTest_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            string prevClipText = null;
            int sourceMutations = 0;

            try
            {
                // 1. Build multi-sheet fake Excel COM workbook with 2D bulk arrays, 1x1 scalar UsedRange,
                //    COM error HRESULT (-2146826281 = #DIV/0!), cross-sheet links, circular loop, hidden sheet, and broken name.
                //    Attach OnSet to guarantee strictly read-only scanning (zero mutations to source workbook).
                var wsInputsUsed = new FakeCom()
                    .Value("Row", 1).Value("Column", 1)
                    .Value("Rows", new FakeCom().Value("Count", 1))
                    .Value("Columns", new FakeCom().Value("Count", 1))
                    .Value("Value2", 0.30)
                    .Value("Formula2", 0.30)
                    .Value("Formula2R1C1", 0.30)
                    .Value("MergeCells", false)
                    .Value("FormatConditions", new FakeList());
                wsInputsUsed.OnSet = (k, v) => sourceMutations++;

                var wsInputs = new FakeCom()
                    .Value("Name", "Inputs")
                    .Value("Visible", -1) // xlSheetVisible
                    .Value("ProtectContents", false)
                    .Value("AutoFilterMode", false)
                    .Value("ListObjects", new FakeList())
                    .Value("Comments", new FakeList())
                    .Value("CommentsThreaded", new FakeList())
                    .Value("UsedRange", wsInputsUsed)
                    .Method("PivotTables", _ => new FakeList());
                wsInputs.OnSet = (k, v) => sourceMutations++;

                // 3x3 1-based Excel 2D arrays on Calc sheet
                var vals2d = (object[,])Array.CreateInstance(typeof(object), new[] { 3, 3 }, new[] { 1, 1 });
                var fml2d = (object[,])Array.CreateInstance(typeof(object), new[] { 3, 3 }, new[] { 1, 1 });
                var r1c12d = (object[,])Array.CreateInstance(typeof(object), new[] { 3, 3 }, new[] { 1, 1 });
                // Row 1: Revenue 1000, Tax =A1*Inputs!A1, Err =A1/0 (COM HRESULT -2146826281)
                vals2d[1, 1] = 1000.0; fml2d[1, 1] = 1000.0; r1c12d[1, 1] = 1000.0;
                vals2d[1, 2] = 300.0;  fml2d[1, 2] = "=A1*Inputs!A1"; r1c12d[1, 2] = "=RC[-1]*Inputs!R1C1";
                vals2d[1, 3] = -2146826281; fml2d[1, 3] = "=A1/0"; r1c12d[1, 3] = "=RC[-2]/0";
                // Row 2: Circular pair A2 <-> B2
                vals2d[2, 1] = 0.0; fml2d[2, 1] = "=B2+1"; r1c12d[2, 1] = "=RC[1]+1";
                vals2d[2, 2] = 0.0; fml2d[2, 2] = "=A2+1"; r1c12d[2, 2] = "=RC[-1]+1";
                // Row 3: Output referencing B1, modern M365 #SPILL! HRESULT (-2146826243), and plain text "#1 Priority!" (must NOT flag error!)
                vals2d[3, 1] = "#1 Priority!"; fml2d[3, 1] = "#1 Priority!"; r1c12d[3, 1] = "#1 Priority!";
                vals2d[3, 2] = 300.0; fml2d[3, 2] = "=B1"; r1c12d[3, 2] = "=R[-2]C";
                vals2d[3, 3] = -2146826243; fml2d[3, 3] = "=SORT(A1:A2)"; r1c12d[3, 3] = "=SORT(R[-2]C[-2]:R[-1]C[-2])";

                var wsCalcUsed = new FakeCom()
                    .Value("Row", 1).Value("Column", 1)
                    .Value("Rows", new FakeCom().Value("Count", 3))
                    .Value("Columns", new FakeCom().Value("Count", 3))
                    .Value("Value2", vals2d)
                    .Value("Formula2", fml2d)
                    .Value("Formula2R1C1", r1c12d)
                    .Value("MergeCells", false)
                    .Value("FormatConditions", new FakeList());
                wsCalcUsed.OnSet = (k, v) => sourceMutations++;

                var wsCalc = new FakeCom()
                    .Value("Name", "Calc")
                    .Value("Visible", -1)
                    .Value("ProtectContents", false)
                    .Value("AutoFilterMode", false)
                    .Value("ListObjects", new FakeList())
                    .Value("Comments", new FakeList())
                    .Value("CommentsThreaded", new FakeList())
                    .Value("UsedRange", wsCalcUsed)
                    .Method("PivotTables", _ => new FakeList());
                wsCalc.OnSet = (k, v) => sourceMutations++;

                var wsSecretUsed = new FakeCom()
                    .Value("Row", 1).Value("Column", 1)
                    .Value("Rows", new FakeCom().Value("Count", 1))
                    .Value("Columns", new FakeCom().Value("Count", 1))
                    .Value("Value2", "InternalDraft")
                    .Value("Formula2", "InternalDraft")
                    .Value("Formula2R1C1", "InternalDraft")
                    .Value("MergeCells", false)
                    .Value("FormatConditions", new FakeList());
                var wsSecret = new FakeCom()
                    .Value("Name", "VeryHiddenWork")
                    .Value("Visible", 2) // xlSheetVeryHidden
                    .Value("ProtectContents", false)
                    .Value("AutoFilterMode", false)
                    .Value("ListObjects", new FakeList())
                    .Value("Comments", new FakeList())
                    .Value("CommentsThreaded", new FakeList())
                    .Value("UsedRange", wsSecretUsed)
                    .Method("PivotTables", _ => new FakeList());

                var brokenName = new FakeCom().Value("Name", "DeadName").Value("RefersTo", "=#REF!A1").Value("Visible", true);

                var wb = new FakeCom()
                    .Value("Name", "AuditModel.xlsx")
                    .Value("FullName", "https://contoso.sharepoint.com/sites/fin/AuditModel.xlsx")
                    .Value("Path", "https://contoso.sharepoint.com/sites/fin")
                    .Value("HasVBProject", false)
                    .Value("Names", new FakeList(brokenName))
                    .Value("Worksheets", new FakeList(wsInputs, wsCalc, wsSecret))
                    .Method("LinkSources", _ => null);
                wsInputs.Values["Parent"] = wb;
                wsCalc.Values["Parent"] = wb;
                wsSecret.Values["Parent"] = wb;
                wb.OnSet = (k, v) => sourceMutations++;

                // Active selection on Calc!B1 (so TracePrecedents & CopyRefAndLink & PasteRefToComment work cleanly)
                string addedThreadedComment = null;
                var activeCell = new FakeCom()
                    .Value("Row", 1).Value("Column", 2)
                    .Value("Worksheet", wsCalc)
                    .Value("Address", "B1")
                    .Value("CommentThreaded", null)
                    .Value("Comment", null)
                    .Method("AddCommentThreaded", args => { addedThreadedComment = Convert.ToString(args[0]); return new FakeCom(); })
                    .Method("GetAddress", args => "$B$1");
                var activeCellProxy = new FakeCom { OnIndex = _ => activeCell };
                activeCell.Values["Cells"] = activeCellProxy;
                activeCell.Values["Areas"] = new FakeList(activeCell);

                var cmdBars = new FakeCom()
                    .Method("GetEnabledMso", _ => true)
                    .Method("ExecuteMso", _ => { prevClipText = "https://contoso.sharepoint.com/sites/fin/AuditModel.xlsx?web=1&nav=B1"; return null; });
                var win = new FakeCom().Value("Hwnd", 4242).Value("SelectedSheets", new FakeList(wsCalc));

                var excelApp = new FakeCom()
                    .Value("ActiveWorkbook", wb)
                    .Value("ActiveSheet", wsCalc)
                    .Value("ActiveWindow", win)
                    .Value("Selection", activeCell)
                    .Value("CommandBars", cmdBars)
                    .Value("Hwnd", 4242);

                object ctrl = Create("Excel", "ExcelController", excelApp);

                // A. Persisted Show OKO XL tab toggle (default false -> true -> survives fresh controller -> false -> true)
                Require(!(bool)ctrl.GetType().GetProperty("ShowOkoXlTab").GetValue(ctrl));
                Require((string)Call(ctrl, "InvokeCommandForAutomation", "SetShowOkoXlTab", "true") == "OK");
                Require((bool)ctrl.GetType().GetProperty("ShowOkoXlTab").GetValue(ctrl));
                object ctrlReloaded = Create("Excel", "ExcelController", excelApp);
                Require((bool)ctrlReloaded.GetType().GetProperty("ShowOkoXlTab").GetValue(ctrlReloaded));
                Require((string)Call(ctrlReloaded, "InvokeCommandForAutomation", "SetShowOkoXlTab", "false") == "OK");
                Require(!(bool)ctrlReloaded.GetType().GetProperty("ShowOkoXlTab").GetValue(ctrlReloaded));
                Require((string)Call(ctrlReloaded, "InvokeCommandForAutomation", "SetShowOkoXlTab", "true") == "OK");
                Require((bool)ctrlReloaded.GetType().GetProperty("ShowOkoXlTab").GetValue(ctrlReloaded));

                // B. Full workbook scan via OKO XL controller (read-only guarantee + detects #DIV/0!, circular ref, broken name, VeryHidden sheet, cross-sheet edge)
                Require((string)Call(ctrlReloaded, "InvokeCommandForAutomation", "OkoXl", "ScanWorkbook") == "OK");
                string summary = (string)Call(ctrlReloaded, "InvokeCommandForAutomation", "GetLastAuditSummary", "");
                if (!summary.StartsWith("HR:", StringComparison.Ordinal)) throw new InvalidOperationException("Unexpected summary: " + summary);
                var parts = summary.Split('|').ToDictionary(p => p.Split(':')[0], p => int.Parse(p.Split(':')[1]));
                if (parts["HR"] < 3 || parts["HYG"] < 1 || parts["EDGES"] < 1 || sourceMutations != 0)
                    throw new InvalidOperationException($"Unexpected scan counts: {summary}, mutations={sourceMutations}");

                // C. Multi-level Tracer (Precedents + Dependents on Calc!B1) and Offline HTML Export
                object auditCommands = ctrlReloaded.GetType().GetField("_auditCommands", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(ctrlReloaded);
                object precNode = Call(auditCommands, "TraceActiveCell", Enum.Parse(typeof(OKO.Core.Excel.Audit.TraceDirection), "Precedents"), 5);
                if (precNode == null) throw new InvalidOperationException("TraceActiveCell returned null.");
                var precChildren = (IList)precNode.GetType().GetProperty("Children").GetValue(precNode);
                if (precChildren.Count < 2) throw new InvalidOperationException("Expected >=2 precedent children, got " + precChildren.Count);

                string htmlOut = Path.Combine(tempDir, "graph.html");
                string writtenHtmlPath = (string)Call(auditCommands, "ExportAndOpenHtmlDependencyGraph", htmlOut, false);
                if (!File.Exists(writtenHtmlPath)) throw new InvalidOperationException("HTML graph file missing.");
                string htmlContent = File.ReadAllText(writtenHtmlPath);
                if (!htmlContent.Contains("default-src 'none'") || htmlContent.Contains("https://") || !htmlContent.Contains("Inputs") || !htmlContent.Contains("Calc"))
                    throw new InvalidOperationException("HTML graph content check failed.");

                // D. Open XML Compare on two real saved .xlsx files on disk AND against the active cloud-URL Excel workbook (both directions!)
                string baseXlsx = Path.Combine(tempDir, "base.xlsx");
                string revXlsx = Path.Combine(tempDir, "rev.xlsx");
                WriteMinimalTestXlsx(baseXlsx, "<row r=\"1\"><c r=\"A1\"><v>10</v></c></row>");
                WriteMinimalTestXlsx(revXlsx, "<row r=\"1\"><c r=\"A1\"><v>25</v></c></row>");
                string cmpResult = (string)Call(ctrlReloaded, "InvokeCommandForAutomation", "CompareOpenXml", baseXlsx + "|" + revXlsx);
                if (cmpResult != "DIFFS:1|VBA:None") throw new InvalidOperationException("CompareOpenXml returned: " + cmpResult);

                // Compare uploaded .xlsx file against currently open SharePoint-hosted live Excel workbook (File vs ACTIVE, then swapped ACTIVE vs File, plus ACTIVE|ACTIVE guard)
                string cmpFileVsActive = (string)Call(ctrlReloaded, "InvokeCommandForAutomation", "CompareOpenXml", baseXlsx + "|ACTIVE");
                if (!cmpFileVsActive.StartsWith("DIFFS:", StringComparison.Ordinal) || cmpFileVsActive == "DIFFS:0|VBA:None")
                    throw new InvalidOperationException("CompareOpenXml (file vs ACTIVE) returned unexpected result: " + cmpFileVsActive);
                var liveDiff1 = (OKO.Core.Excel.Audit.WorkbookDiffReport)auditCommands.GetType().GetProperty("LastDiff").GetValue(auditCommands);
                Require(liveDiff1 != null && !liveDiff1.BaselineIsLiveSession && liveDiff1.RevisedIsLiveSession);
                Require(liveDiff1.RevisedWorkbookName == "AuditModel.xlsx" && sourceMutations == 0);

                string cmpActiveVsFile = (string)Call(ctrlReloaded, "InvokeCommandForAutomation", "CompareOpenXml", "ACTIVE|" + revXlsx);
                if (!cmpActiveVsFile.StartsWith("DIFFS:", StringComparison.Ordinal) || cmpActiveVsFile == "DIFFS:0|VBA:None")
                    throw new InvalidOperationException("CompareOpenXml (ACTIVE vs file) returned unexpected result: " + cmpActiveVsFile);
                var liveDiff2 = (OKO.Core.Excel.Audit.WorkbookDiffReport)auditCommands.GetType().GetProperty("LastDiff").GetValue(auditCommands);
                Require(liveDiff2 != null && liveDiff2.BaselineIsLiveSession && !liveDiff2.RevisedIsLiveSession);
                Require(liveDiff2.BaselineWorkbookName == "AuditModel.xlsx" && sourceMutations == 0);

                string cmpBothActive = (string)Call(ctrlReloaded, "InvokeCommandForAutomation", "CompareOpenXml", "ACTIVE|ACTIVE");
                Require(cmpBothActive.StartsWith("ERROR:", StringComparison.Ordinal) && cmpBothActive.Contains("saved .xlsx"));

                // SafeExtractWorkbookName handles SharePoint URLs with query strings without throwing Path.GetFileName ArgumentException!
                Require((string)Call(auditCommands.GetType(), "SafeExtractWorkbookName", "https://contoso.sharepoint.com/sites/fin/AuditModel.xlsx?web=1") == "AuditModel.xlsx");

                // E. Paste reference & link to comment (blank cell -> AddCommentThreaded, existing thread -> AddReply, existing legacy Note -> confirm prompt)
                ClipboardHelper.AutomationReadTextHook = () => prevClipText;
                // Copy sheet ref & SharePoint link first (triggers ExecuteMso which sets prevClipText to SharePoint URL)
                Call(ctrlReloaded, "ExecuteToolAction", "CopyRefAndLink");
                // 1) Blank cell -> AddCommentThreaded(ref + newline + sharepointUrl)
                Require((string)Call(ctrlReloaded, "InvokeCommandForAutomation", "PasteRefToComment", "") == "OK");
                if (addedThreadedComment == null || !addedThreadedComment.Contains("'Calc'!B1") || !addedThreadedComment.Contains("https://contoso.sharepoint.com/sites/fin/AuditModel.xlsx?web=1&nav=B1"))
                    throw new InvalidOperationException("Unexpected addedThreadedComment: " + (addedThreadedComment ?? "<null>") + " | LastNotification=" + UiPrompts.LastNotification);

                // 2) Existing Threaded Comment -> AddReply
                string replyAdded = null;
                var existingThread = new FakeCom().Method("AddReply", args => { replyAdded = Convert.ToString(args[0]); return null; });
                activeCell.Values["CommentThreaded"] = existingThread;
                Require((string)Call(ctrlReloaded, "InvokeCommandForAutomation", "PasteRefToComment", "") == "OK");
                if (replyAdded != addedThreadedComment) throw new InvalidOperationException("Unexpected replyAdded: " + (replyAdded ?? "<null>"));

                // 3) Existing Legacy Note -> user cancels confirm -> unchanged; user confirms -> appended via Text(...)
                activeCell.Values["CommentThreaded"] = null;
                string legacyNoteText = "Original audit note";
                var existingLegacy = new FakeCom().Method("Text", args =>
                {
                    if (args != null && args.Length > 0 && args[0] != null) legacyNoteText = Convert.ToString(args[0]);
                    return legacyNoteText;
                });
                activeCell.Values["Comment"] = existingLegacy;

                var cancelHook = new CountingConfirmHook(false);
                UiPrompts.AutomationHook = cancelHook;
                Require((string)Call(ctrlReloaded, "InvokeCommandForAutomation", "PasteRefToComment", "") == "OK");
                if (cancelHook.ConfirmCount != 1 || legacyNoteText != "Original audit note")
                    throw new InvalidOperationException("Legacy note cancel failed: " + legacyNoteText);

                var approveHook = new CountingConfirmHook(true);
                UiPrompts.AutomationHook = approveHook;
                Require((string)Call(ctrlReloaded, "InvokeCommandForAutomation", "PasteRefToComment", "") == "OK");
                if (approveHook.ConfirmCount != 1 || !legacyNoteText.StartsWith("Original audit note\n", StringComparison.Ordinal) || !legacyNoteText.Contains("'Calc'!B1"))
                    throw new InvalidOperationException("Legacy note approve failed: " + legacyNoteText);

                // 4) Office 2019 / .xls fallback: AddCommentThreaded throws -> falls back to AddComment cleanly!
                string fallbackLegacyAdded = null;
                activeCell.Values["CommentThreaded"] = null;
                activeCell.Values["Comment"] = null;
                activeCell.Methods["AddCommentThreaded"] = _ => throw new MissingMethodException("AddCommentThreaded unsupported in Office 2019");
                activeCell.Methods["AddComment"] = args => { fallbackLegacyAdded = Convert.ToString(args[0]); return new FakeCom(); };
                Require((string)Call(ctrlReloaded, "InvokeCommandForAutomation", "PasteRefToComment", "") == "OK");
                if (fallbackLegacyAdded == null || !fallbackLegacyAdded.Contains("'Calc'!B1"))
                    throw new InvalidOperationException("Office 2019 AddComment fallback failed: " + (fallbackLegacyAdded ?? "<null>"));

                // 5) Protected worksheet guard: must warn & NOT prompt or mutate legacy Note!
                wsCalc.Values["ProtectContents"] = true;
                activeCell.Values["Comment"] = existingLegacy;
                var protHook = new CountingConfirmHook(true);
                UiPrompts.AutomationHook = protHook;
                Require((string)Call(ctrlReloaded, "InvokeCommandForAutomation", "PasteRefToComment", "") == "OK");
                if (protHook.ConfirmCount != 0) throw new InvalidOperationException("Protected sheet should not prompt to edit Note.");
                wsCalc.Values["ProtectContents"] = false;

                // 6) Exporter security & sheet-name helpers (central formula-injection guard + trailing apostrophe trim!)
                Type exporterType = Assemblies["Excel"].GetType("OKO.Excel.Audit.ExcelAuditReportExporter", true);
                Require((string)Call(exporterType, "SanitizeSpreadsheetCellText", "  =CMD|' /C calc'!A0") == "'  =CMD|' /C calc'!A0");
                Require((string)Call(exporterType, "SanitizeSpreadsheetCellText", "\t+SUM(1,2)") == "'\t+SUM(1,2)");
                Require((string)Call(exporterType, "SanitizeSpreadsheetCellText", "Normal text") == "Normal text");
                var usedSheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                string safeName = (string)Call(exporterType, "MakeSafeSheetName", "Map_Very Long Financial Model O'Brien", usedSheetNames);
                Require(safeName.Length <= 31 && !safeName.StartsWith("'", StringComparison.Ordinal) && !safeName.EndsWith("'", StringComparison.Ordinal));

                // 7) Hybrid Dockable Custom Task Pane COM contract, ActiveX control attributes, and manifest registration
                Type addInType = Assemblies["Excel"].GetType("OKO.Excel.ExcelAddIn", true);
                Require(typeof(ICustomTaskPaneConsumer).IsAssignableFrom(addInType));
                Type sidePaneType = Assemblies["Excel"].GetType("OKO.Excel.Audit.OkoXlSidePaneHost", true);
                var comVis = (System.Runtime.InteropServices.ComVisibleAttribute)Attribute.GetCustomAttribute(sidePaneType, typeof(System.Runtime.InteropServices.ComVisibleAttribute));
                var guidAttr = (System.Runtime.InteropServices.GuidAttribute)Attribute.GetCustomAttribute(sidePaneType, typeof(System.Runtime.InteropServices.GuidAttribute));
                var progAttr = (System.Runtime.InteropServices.ProgIdAttribute)Attribute.GetCustomAttribute(sidePaneType, typeof(System.Runtime.InteropServices.ProgIdAttribute));
                Require(comVis != null && comVis.Value);
                Require(guidAttr != null && string.Equals(guidAttr.Value, "E220D4B2-8C3E-4D9F-8B22-000100000011", StringComparison.OrdinalIgnoreCase));
                Require(progAttr != null && string.Equals(progAttr.Value, "OKO.ExcelTaskPaneHost", StringComparison.Ordinal));
                using (var hostInst = (System.Windows.Forms.Control)Activator.CreateInstance(sidePaneType))
                {
                    Require(hostInst != null);
                    // Programmatic zero-overlap layout verification at both default (420px) and narrow minimum (300px) docked widths!
                    hostInst.CreateControl();
                    VerifyNoVisibleSiblingOverlapsAcrossTabs(hostInst, new System.Drawing.Size(420, 680));
                    VerifyNoVisibleSiblingOverlapsAcrossTabs(hostInst, new System.Drawing.Size(300, 540));
                }
                // Also construct & dispose the wide Visualise & Compare window and fallback side window to verify zero overlaps across default & minimum widths!
                object auditCmds = ctrlReloaded.GetType().GetField("_auditCommands", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(ctrlReloaded);
                Type visualWinType = Assemblies["Excel"].GetType("OKO.Excel.Audit.OkoXlWorkbenchForm", true);
                using (var visWin = (System.Windows.Forms.Form)Activator.CreateInstance(visualWinType, BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic, null, new[] { auditCmds }, null))
                {
                    Require(visWin != null);
                    visWin.CreateControl();
                    VerifyNoVisibleSiblingOverlapsAcrossTabs(visWin, new System.Drawing.Size(1104, 701));
                    VerifyNoVisibleSiblingOverlapsAcrossTabs(visWin, new System.Drawing.Size(860, 560));
                }
                Type fallbackWinType = Assemblies["Excel"].GetType("OKO.Excel.Audit.OkoXlSidePaneFallbackForm", true);
                using (var fbWin = (IDisposable)Activator.CreateInstance(fallbackWinType, BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic, null, new[] { auditCmds }, null))
                {
                    Require(fbWin != null);
                }
                using (Stream mfStream = _setupAssembly.GetManifestResourceStream("OKO.Setup.manifest.json"))
                using (var sr = new StreamReader(mfStream))
                {
                    string mfText = sr.ReadToEnd();
                    Require(mfText.Contains("OKO.ExcelTaskPaneHost") && mfText.Contains("E220D4B2-8C3E-4D9F-8B22-000100000011"));
                }

                // 8) OnWorkbookClosing clears cached _lastBundle to prevent multi-MB retention leak!
                Call(ctrlReloaded, "OnWorkbookClosing", wb);
                Require((string)Call(ctrlReloaded, "InvokeCommandForAutomation", "GetLastAuditSummary", "") == "NONE");

                // F. Clean shutdown disposal
                Call(ctrlReloaded, "CleanupHostHooks");
                Call(ctrl, "CleanupHostHooks");
            }
            finally
            {
                ClipboardHelper.AutomationReadTextHook = null;
                UiPrompts.AutomationHook = null;
                try { Directory.Delete(tempDir, true); } catch { }
            }
        }

        private static void OkoXlHardeningLiveEditModeJumpIsolationAndZeroUiClipping()
        {
            void AssertTrue(bool cond, string label) { if (!cond) throw new InvalidOperationException("Failed check: " + label); }
            string tempDir = Path.Combine(Path.GetTempPath(), "OKO_XL_Hardening_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                string baseXlsx = Path.Combine(tempDir, "base.xlsx");
                string revXlsx = Path.Combine(tempDir, "rev.xlsx");
                WriteMinimalTestXlsx(baseXlsx, "<row r=\"1\"><c r=\"A1\"><v>10</v></c></row>");
                WriteMinimalTestXlsx(revXlsx, "<row r=\"1\"><c r=\"A1\"><v>25</v></c></row>");

                // 1. Live Edit Mode (0x800AC472) during Active Workbook Compare MUST abort with clear Edit Mode error (never fake "all deleted"!)
                var editModeWb = new FakeCom
                {
                    OnGet = prop => throw new COMException("Excel is in Edit Mode", unchecked((int)0x800AC472))
                };
                var editApp = new FakeCom().Value("ActiveWorkbook", editModeWb);
                object editCtrl = Create("Excel", "ExcelController", editApp);
                string editErr = (string)Call(editCtrl, "InvokeCommandForAutomation", "CompareOpenXml", baseXlsx + "|ACTIVE");
                AssertTrue(editErr.StartsWith("ERROR:", StringComparison.Ordinal) && editErr.Contains("Edit Mode"), "editErr=" + editErr);

                // 2. ActiveWorkbook == null with ACTIVE returns clear error
                var noWbApp = new FakeCom().Value("ActiveWorkbook", null);
                object noWbCtrl = Create("Excel", "ExcelController", noWbApp);
                string noWbErr = (string)Call(noWbCtrl, "InvokeCommandForAutomation", "CompareOpenXml", baseXlsx + "|ACTIVE");
                AssertTrue(noWbErr.StartsWith("ERROR:", StringComparison.Ordinal) && noWbErr.Contains("No active workbook"), "noWbErr=" + noWbErr);

                // 3. Quoted Windows Explorer path succeeds; UNC path is rejected
                string quotedOk = (string)Call(noWbCtrl, "InvokeCommandForAutomation", "CompareOpenXml", "\"" + baseXlsx + "\"|" + revXlsx);
                AssertTrue(quotedOk == "DIFFS:1|VBA:None", "quotedOk=" + quotedOk);
                string uncErr = (string)Call(noWbCtrl, "InvokeCommandForAutomation", "CompareOpenXml", @"\\attacker.example\share\evil.xlsx|" + revXlsx);
                AssertTrue(uncErr.StartsWith("ERROR:", StringComparison.Ordinal), "uncErr=" + uncErr);

                // 4. Literal "#N/A" text stays Text (only int VT_ERROR HRESULTs become Error), JumpToCell enforces full-path folder isolation,
                //    OnWorkbookClosing clears BOTH _lastBundle and _lastDiff, and populated UI has zero overlap & zero parent clipping!
                var vals2d = (object[,])Array.CreateInstance(typeof(object), new[] { 2, 2 }, new[] { 1, 1 });
                var fml2d = (object[,])Array.CreateInstance(typeof(object), new[] { 2, 2 }, new[] { 1, 1 });
                var r1c12d = (object[,])Array.CreateInstance(typeof(object), new[] { 2, 2 }, new[] { 1, 1 });
                vals2d[1, 1] = "#N/A"; fml2d[1, 1] = "#N/A"; r1c12d[1, 1] = "#N/A"; // Literal string!
                vals2d[1, 2] = -2146826246; fml2d[1, 2] = "=NA()"; r1c12d[1, 2] = "=NA()"; // Genuine COM VT_ERROR #N/A!
                vals2d[2, 1] = 100.0; fml2d[2, 1] = 100.0; r1c12d[2, 1] = 100.0;
                vals2d[2, 2] = 200.0; fml2d[2, 2] = "=A2*2"; r1c12d[2, 2] = "=RC[-1]*2";

                int selectCalls = 0;
                var jumpedRange = new FakeCom().Method("Select", _ => { selectCalls++; return null; });
                var wsUsed = new FakeCom()
                    .Value("Row", 1).Value("Column", 1)
                    .Value("Rows", new FakeCom().Value("Count", 2))
                    .Value("Columns", new FakeCom().Value("Count", 2))
                    .Value("Value2", vals2d).Value("Formula2", fml2d).Value("Formula2R1C1", r1c12d)
                    .Value("MergeCells", false).Value("FormatConditions", new FakeList());
                var ws = new FakeCom()
                    .Value("Name", "Sheet1").Value("Visible", -1).Value("ProtectContents", false).Value("AutoFilterMode", false)
                    .Value("ListObjects", new FakeList()).Value("Comments", new FakeList()).Value("CommentsThreaded", new FakeList())
                    .Value("UsedRange", wsUsed)
                    .Value("Range", new FakeCom { OnIndex = _ => jumpedRange })
                    .Method("PivotTables", _ => new FakeList())
                    .Method("Activate", _ => null);

                string folderBPath = Path.Combine(tempDir, "FolderB", "Model.xlsx");
                string folderAPath = Path.Combine(tempDir, "FolderA", "Model.xlsx");
                var wb = new FakeCom()
                    .Value("Name", "Model.xlsx").Value("FullName", folderBPath).Value("Path", Path.GetDirectoryName(folderBPath))
                    .Value("HasVBProject", false).Value("Date1904", false)
                    .Value("Names", new FakeList()).Value("Worksheets", new FakeList(ws))
                    .Method("LinkSources", _ => null)
                    .Method("Activate", _ => null);
                ws.Values["Parent"] = wb;
                var wsLookup = new FakeCom { OnIndex = _ => ws, OnEnumerate = () => new object[] { ws }.GetEnumerator() };
                wsLookup.Values["Count"] = 1;
                wb.Values["Worksheets"] = wsLookup;

                var app = new FakeCom()
                    .Value("ActiveWorkbook", wb)
                    .Value("Workbooks", new FakeList(wb))
                    .Value("ActiveSheet", ws)
                    .Value("Hwnd", 0);
                object ctrl = Create("Excel", "ExcelController", app);
                object auditCmds = ctrl.GetType().GetField("_auditCommands", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(ctrl);

                // Scan & verify literal "#N/A" stayed Text while COM HRESULT became Error
                AssertTrue((string)Call(ctrl, "InvokeCommandForAutomation", "OkoXl", "ScanWorkbook") == "OK", "ScanWorkbook");
                var bundle = (OKO.Core.Excel.Audit.OkoXlAnalysisBundle)auditCmds.GetType().GetProperty("LastBundle").GetValue(auditCmds);
                AssertTrue(bundle != null && bundle.Snapshot.Sheets.Count == 1, "bundle sheets");
                AssertTrue(bundle.Snapshot.Sheets[0].TryGetCell(1, 1, out var litNa) && litNa.ValueKind == OKO.Core.Excel.Audit.CellValueKind.Text, "litNa kind=" + litNa?.ValueKind);
                AssertTrue(bundle.Snapshot.Sheets[0].TryGetCell(1, 2, out var errNa) && errNa.ValueKind == OKO.Core.Excel.Audit.CellValueKind.Error && errNa.ErrorText == "#N/A", "errNa=" + errNa?.ValueKind + "/" + errNa?.ErrorText);

                // JumpToCell: same filename in FolderA must NOT jump into FolderB!
                Call(auditCmds, "JumpToCell", "Sheet1", "A1", folderAPath, "Model.xlsx");
                AssertTrue(selectCalls == 0, "FolderA should not jump, selectCalls=" + selectCalls);
                // Exact full-path match in FolderB DOES jump!
                Call(auditCmds, "JumpToCell", "Sheet1", "A1", folderBPath, "Model.xlsx");
                AssertTrue(selectCalls == 1, "FolderB should jump, selectCalls=" + selectCalls + ", lastNotify=" + UiPrompts.LastNotification);

                // SanitizeSpreadsheetCellText (NUL + vertical tab) & SanitizeClipboardText (tab + leading formula line)
                Type exporterType = Assemblies["Excel"].GetType("OKO.Excel.Audit.ExcelAuditReportExporter", true);
                AssertTrue((string)Call(exporterType, "SanitizeSpreadsheetCellText", "\0=1+1") == "'=1+1", "Sanitize NUL");
                AssertTrue((string)Call(exporterType, "SanitizeSpreadsheetCellText", "\v=1+1") == "'\v=1+1", "Sanitize VT");
                Type sidePaneType = Assemblies["Excel"].GetType("OKO.Excel.Audit.OkoXlSidePaneHost", true);
                string cleanClip = (string)Call(sidePaneType, "SanitizeClipboardText", "Audit\n=CMD|'calc'!A0\tCol2");
                AssertTrue(!cleanClip.Contains("\t") && cleanClip.Contains("'=CMD|'calc'!A0  Col2"), "cleanClip=" + cleanClip);

                // Live compare + OnWorkbookClosing clears BOTH LastBundle and LastDiff
                string liveCmp = (string)Call(ctrl, "InvokeCommandForAutomation", "CompareOpenXml", "ACTIVE|" + revXlsx);
                AssertTrue(liveCmp.StartsWith("DIFFS:", StringComparison.Ordinal), "liveCmp=" + liveCmp);
                var liveDiff = (OKO.Core.Excel.Audit.WorkbookDiffReport)auditCmds.GetType().GetProperty("LastDiff").GetValue(auditCmds);
                AssertTrue(liveDiff != null, "liveDiff null");

                // Populated UI zero-overlap AND zero-parent-bounds-clipping check (including visible Warnings badge & populated Compare diffs!)
                bundle.Snapshot.Warnings.Add("Synthetic scan note for badge clipping verification.");
                liveDiff.Warnings.Add("Synthetic compare note for banner verification.");

                using (var hostInst = (System.Windows.Forms.Control)Activator.CreateInstance(sidePaneType))
                {
                    hostInst.CreateControl();
                    Call(hostInst, "LoadAnalysisBundle", bundle);
                    VerifyNoVisibleSiblingOverlapsAcrossTabs(hostInst, new System.Drawing.Size(420, 680), checkParentClipping: true);
                    VerifyNoVisibleSiblingOverlapsAcrossTabs(hostInst, new System.Drawing.Size(300, 540), checkParentClipping: true);
                }

                Type visualWinType = Assemblies["Excel"].GetType("OKO.Excel.Audit.OkoXlWorkbenchForm", true);
                using (var visWin = (System.Windows.Forms.Form)Activator.CreateInstance(visualWinType, BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic, null, new[] { auditCmds }, null))
                {
                    visWin.CreateControl();
                    Call(visWin, "LoadAnalysisBundle", bundle);
                    Call(visWin, "LoadCompareReport", liveDiff);
                    VerifyNoVisibleSiblingOverlapsAcrossTabs(visWin, new System.Drawing.Size(1104, 701), checkParentClipping: true);
                    VerifyNoVisibleSiblingOverlapsAcrossTabs(visWin, new System.Drawing.Size(860, 560), checkParentClipping: true);
                }

                // Closing the active workbook must clear BOTH cached audit bundle and live compare diff
                Call(ctrl, "OnWorkbookClosing", wb);
                AssertTrue(auditCmds.GetType().GetProperty("LastBundle").GetValue(auditCmds) == null, "LastBundle not cleared");
                AssertTrue(auditCmds.GetType().GetProperty("LastDiff").GetValue(auditCmds) == null, "LastDiff not cleared");
                Call(ctrl, "CleanupHostHooks");
            }
            finally
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }
        }

        private static void VerifyNoVisibleSiblingOverlapsAcrossTabs(System.Windows.Forms.Control root, System.Drawing.Size size, bool checkParentClipping = false)
        {
            root.Size = size;
            root.PerformLayout();
            var tabControls = new List<System.Windows.Forms.TabControl>();
            FindControlsOfType(root, tabControls);
            if (tabControls.Count == 0)
            {
                AssertNoOverlapsRecursive(root, root.GetType().Name + "@" + size.Width + "x" + size.Height, checkParentClipping);
                return;
            }
            foreach (var tc in tabControls)
            {
                for (int i = 0; i < tc.TabPages.Count; i++)
                {
                    tc.SelectedIndex = i;
                    tc.TabPages[i].PerformLayout();
                    root.PerformLayout();
                    AssertNoOverlapsRecursive(root, $"{root.GetType().Name}[{tc.TabPages[i].Text}]@{size.Width}x{size.Height}", checkParentClipping);
                }
            }
        }

        private static void FindControlsOfType<T>(System.Windows.Forms.Control parent, List<T> found) where T : System.Windows.Forms.Control
        {
            foreach (System.Windows.Forms.Control c in parent.Controls)
            {
                if (c is T match) found.Add(match);
                FindControlsOfType(c, found);
            }
        }

        private static void AssertNoOverlapsRecursive(System.Windows.Forms.Control container, string context, bool checkParentClipping)
        {
            if (container is System.Windows.Forms.TabControl tc)
            {
                if (tc.SelectedTab != null) AssertNoOverlapsRecursive(tc.SelectedTab, context, checkParentClipping);
                return;
            }
            if (container is System.Windows.Forms.SplitContainer sc)
            {
                AssertNoOverlapsRecursive(sc.Panel1, context, checkParentClipping);
                AssertNoOverlapsRecursive(sc.Panel2, context, checkParentClipping);
                return;
            }

            var visibleKids = new List<System.Windows.Forms.Control>();
            foreach (System.Windows.Forms.Control c in container.Controls)
            {
                if (c.Visible && c.Width > 0 && c.Height > 0) visibleKids.Add(c);
            }

            bool enforceBounds = checkParentClipping &&
                !(container is System.Windows.Forms.ScrollableControl scroller && scroller.AutoScroll) &&
                !(container is System.Windows.Forms.ListView) &&
                !(container is System.Windows.Forms.TreeView) &&
                !(container is System.Windows.Forms.NumericUpDown) &&
                container.ClientSize.Width > 0 && container.ClientSize.Height > 0;

            for (int i = 0; i < visibleKids.Count; i++)
            {
                var a = visibleKids[i];
                if (enforceBounds &&
                    (a.Right > container.ClientSize.Width + 2 || a.Bottom > container.ClientSize.Height + 2))
                {
                    throw new InvalidOperationException(
                        $"UI clipping detected in {context} inside {container.GetType().Name} (ClientSize={container.ClientSize}): " +
                        $"{a.GetType().Name}('{a.Text}', Bounds={a.Bounds}) exceeds parent bounds.");
                }
                for (int j = i + 1; j < visibleKids.Count; j++)
                {
                    var b = visibleKids[j];
                    var inter = System.Drawing.Rectangle.Intersect(a.Bounds, b.Bounds);
                    if (inter.Width > 1 && inter.Height > 1)
                    {
                        throw new InvalidOperationException(
                            $"UI overlap detected in {context} inside {container.GetType().Name}: " +
                            $"{a.GetType().Name}('{a.Text}', {a.Bounds}) overlaps {b.GetType().Name}('{b.Text}', {b.Bounds}) by {inter.Width}x{inter.Height}px.");
                    }
                }
            }

            foreach (var kid in visibleKids)
            {
                if (kid.HasChildren && !(kid is System.Windows.Forms.NumericUpDown))
                {
                    AssertNoOverlapsRecursive(kid, context, checkParentClipping);
                }
            }
        }

        private static void OkoSettingsRibbonControlsAndLiveReloadWorkAcrossAllFourHosts()
        {
            XNamespace ns = "http://schemas.microsoft.com/office/2009/07/customui";

            // 1. Validate Ribbon XML controls for OKO Settings in all 4 hosts
            var excelDoc = XDocument.Parse((string)Call(Create("Excel", "ExcelAddIn"), "GetRibbonXml"));
            var excelBtn = excelDoc.Descendants(ns + "button").Single(b => (string)b.Attribute("id") == "btnOkoSettings");
            Require((string)excelBtn.Attribute("tag") == "OkoSettings" && (string)excelBtn.Attribute("onAction") == "OnToolAction");

            var wordDoc = XDocument.Parse((string)Call(Create("Word", "WordAddIn"), "GetRibbonXml"));
            var wordBtn = wordDoc.Descendants(ns + "button").Single(b => (string)b.Attribute("id") == "btnWordSettings");
            Require((string)wordBtn.Attribute("tag") == "OkoSettings" && (string)wordBtn.Attribute("onAction") == "OnToolAction");

            var pptDoc = XDocument.Parse((string)Call(Create("PowerPoint", "PowerPointAddIn"), "GetRibbonXml"));
            var pptBtn = pptDoc.Descendants(ns + "button").Single(b => (string)b.Attribute("id") == "btnPptSettings");
            Require((string)pptBtn.Attribute("tag") == "OkoSettings" && (string)pptBtn.Attribute("onAction") == "OnToolAction");

            var olAddIn = Create("Outlook", "OutlookAddIn");
            string olExpXml = (string)Call(olAddIn, "GetCustomUI", "Microsoft.Outlook.Explorer");
            IntegrationContext.ValidateRibbonXml(olExpXml);
            var olDoc = XDocument.Parse(olExpXml);
            var olBtn = olDoc.Descendants(ns + "button").Single(b => (string)b.Attribute("id") == "btnExpSettings");
            Require((string)olBtn.Attribute("tag") == "OkoSettings" && (string)olBtn.Attribute("onAction") == "OnTimeAction");

            // 2. Verify live profile import + time zone reload + Ribbon invalidation across all 4 controllers
            string tempRoot = Path.Combine(Path.GetTempPath(), "OKO_LiveSettings_" + Guid.NewGuid().ToString("N"));
            string dataDir = Path.Combine(tempRoot, "data");
            Directory.CreateDirectory(dataDir);
            string prevDataDir = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            try
            {
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", dataDir);
                var store = new SettingsStore(dataDir);

                object xlCtrl = Create("Excel", "ExcelController", new object[] { null });
                object wdCtrl = Create("Word", "WordController", new object[] { null });
                object pptCtrl = Create("PowerPoint", "PowerPointController", new object[] { null });
                object olCtrl = Create("Outlook", "OutlookController", new object[] { null });

                var xlSpy = new RibbonSpy(); Call(xlCtrl, "OnRibbonLoad", xlSpy);
                var wdSpy = new RibbonSpy(); Call(wdCtrl, "OnRibbonLoad", wdSpy);
                var pptSpy = new RibbonSpy(); Call(pptCtrl, "OnRibbonLoad", pptSpy);
                var olSpy = new RibbonSpy(); Call(olCtrl, "OnRibbonLoad", olSpy);

                Require(!(bool)xlCtrl.GetType().GetProperty("HasBrandProfile").GetValue(xlCtrl));
                Require(!(bool)wdCtrl.GetType().GetProperty("HasBrandProfile").GetValue(wdCtrl));
                Require(!(bool)pptCtrl.GetType().GetProperty("HasBrandProfile").GetValue(pptCtrl));
                Require(!(bool)olCtrl.GetType().GetProperty("HasBrandProfile").GetValue(olCtrl));

                string profPath = Path.Combine(tempRoot, "live-team.json");
                File.WriteAllText(profPath, @"{ ""label"": ""Ribbon Live Team"", ""palette"": { ""primary"": ""#123456"", ""accent"": ""#234567"" } }");
                Require(store.ImportProfileFile(profPath).Success);
                Require(store.SaveTimeZonePreference("GMT Standard Time", "London").TimeZoneLabel == "London");

                Call(xlCtrl, "ReloadProfileAndSettings");
                Call(wdCtrl, "ReloadProfileAndSettings");
                Call(pptCtrl, "ReloadProfileAndSettings");
                Call(olCtrl, "ReloadProfileAndSettings");

                Require((bool)xlCtrl.GetType().GetProperty("HasBrandProfile").GetValue(xlCtrl));
                Require((string)Call(xlCtrl, "GetProfileGroupLabel") == "Ribbon Live Team");
                Require((string)Call(xlCtrl, "GetCopyTimeLabel") == "Time (London)");
                Require(xlSpy.FullInvalidations == 1);

                Require((bool)wdCtrl.GetType().GetProperty("HasBrandProfile").GetValue(wdCtrl));
                Require((string)Call(wdCtrl, "GetProfileGroupLabel") == "Ribbon Live Team");
                Require((string)Call(wdCtrl, "GetTimeButtonLabel") == "Time (London)");
                Require(wdSpy.FullInvalidations == 1);

                Require((bool)pptCtrl.GetType().GetProperty("HasBrandProfile").GetValue(pptCtrl));
                Require((string)Call(pptCtrl, "GetProfileGroupLabel") == "Ribbon Live Team");
                Require((string)Call(pptCtrl, "GetTimeButtonLabel") == "Time (London)");
                Require(pptSpy.FullInvalidations == 1);

                Require((bool)olCtrl.GetType().GetProperty("HasBrandProfile").GetValue(olCtrl));
                Require((string)Call(olCtrl, "GetProfileGroupLabel") == "Ribbon Live Team");
                Require((string)Call(olCtrl, "GetTimeButtonLabel") == "Time (London)");
                Require(olSpy.FullInvalidations == 1);

                // Reset back to neutral + system time zone and confirm live reload again
                Require(store.ResetProfileToNeutral().Success);
                Require(store.SaveTimeZonePreference("SYSTEM", string.Empty).TimeZoneId == string.Empty);

                Call(xlCtrl, "ReloadProfileAndSettings");
                Call(wdCtrl, "ReloadProfileAndSettings");
                Call(pptCtrl, "ReloadProfileAndSettings");
                Call(olCtrl, "ReloadProfileAndSettings");

                Require(!(bool)xlCtrl.GetType().GetProperty("HasBrandProfile").GetValue(xlCtrl) && xlSpy.FullInvalidations == 2);
                Require(!(bool)wdCtrl.GetType().GetProperty("HasBrandProfile").GetValue(wdCtrl) && wdSpy.FullInvalidations == 2);
                Require(!(bool)pptCtrl.GetType().GetProperty("HasBrandProfile").GetValue(pptCtrl) && pptSpy.FullInvalidations == 2);
                Require(!(bool)olCtrl.GetType().GetProperty("HasBrandProfile").GetValue(olCtrl) && olSpy.FullInvalidations == 2);
            }
            finally
            {
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", prevDataDir);
                try { Directory.Delete(tempRoot, true); } catch { }
            }
        }

        [ComImport]
        [Guid("00000001-0000-0000-C000-000000000046")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface INativeComClassFactory
        {
            [PreserveSig]
            int CreateInstance(IntPtr pUnkOuter, ref Guid riid, out IntPtr ppvObject);
            [PreserveSig]
            int LockServer([MarshalAs(UnmanagedType.Bool)] bool fLock);
        }

        [UnmanagedFunctionPointer(CallingConvention.StdCall)]
        private delegate int DllGetClassObjectDelegate(ref Guid rclsid, ref Guid riid, out IntPtr ppv);

        [UnmanagedFunctionPointer(CallingConvention.StdCall)]
        private delegate int DllCanUnloadNowDelegate();

        private static void Wave1CliClipboardAndBccResolveHardening(string setupExePath)
        {
            // 1. OkoXlSidePaneHost.SanitizeClipboardText prepends apostrophe for every formula trigger & leading apostrophe
            Type sidePaneType = Assemblies["Excel"].GetType("OKO.Excel.Audit.OkoXlSidePaneHost", true);
            foreach (string payload in new[] { "=1+1", "+CMD", "-SUM(1)", "@SUM(1)", "|calc", "'quote" })
            {
                string sanitized = (string)Call(sidePaneType, "SanitizeClipboardText", payload);
                Require(sanitized.StartsWith("'", StringComparison.Ordinal) && sanitized == "'" + payload, "SanitizeClipboardText failed for " + payload + " -> " + sanitized);
            }

            // 2. Outlook SafeReplyAll upgrades legacy "donotsend" profile override to "[OKO-DO-NOT-SEND-GUARD]", calls Resolve(), and aborts+discards if Resolve() returns true
            string prevData = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            string legacyDir = Path.Combine(Path.GetDirectoryName(_payload), "legacy_bcc_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(legacyDir);
            File.WriteAllText(Path.Combine(legacyDir, "OfficeProfile.ini"), "Schema=1\nApprovalBccPlaceholder=donotsend");
            Environment.SetEnvironmentVariable("OKO_DATA_DIR", legacyDir);
            try
            {
                var store = MakeStore("outbox-bcc-resolve");
                var inbox = MakeFolder("Inbox", "inbox-bcc-resolve", store);

                // 2a. Legacy "donotsend" upgraded + Resolve() called and returns false -> draft displayed safely
                int resolveCalls = 0, displayCalls = 0, discardCalls = 0;
                string addedBcc = null;
                var recipsList = new List<FakeCom>();
                var recips = new FakeCom { OnGet = n => n == "Count" ? (object)recipsList.Count : null, OnIndex = args => recipsList[Convert.ToInt32(args[0]) - 1] };
                recips.Method("Add", args =>
                {
                    addedBcc = Convert.ToString(args[0]);
                    var r = new FakeCom().Value("Address", addedBcc).Value("Type", 1).Value("Resolved", false)
                        .Method("Resolve", _ => { resolveCalls++; return false; });
                    recipsList.Add(r);
                    return r;
                });
                var replyOk = new FakeCom().Value("Class", 43).Value("Recipients", recips)
                    .Method("Display", _ => { displayCalls++; return null; })
                    .Method("Close", args => { if (args.Length > 0 && Convert.ToInt32(args[0]) == 1) discardCalls++; return null; });
                var sourceOk = new FakeCom().Value("Class", 43).Value("EntryID", "rx-bcc-1").Value("Sent", true).Value("Submitted", false).Value("Parent", inbox)
                    .Method("ReplyAll", _ => replyOk);
                object ctrl = Create("Outlook", "OutlookController", new FakeCom());
                Call(ctrl, "ExecuteExportOrApprovalAction", "SafeReplyAll", new FakeCom().Value("Class", 35).Value("CurrentItem", sourceOk));
                Require(addedBcc == "[OKO-DO-NOT-SEND-GUARD]", "Expected legacy donotsend upgrade, got: " + addedBcc);
                Require(resolveCalls == 1 && displayCalls == 1 && discardCalls == 0, $"resolve={resolveCalls}, display={displayCalls}, discard={discardCalls}");

                // 2b. If Resolve() returns true (e.g. malicious GAL entry), draft MUST abort & discard (Close(1)) without Display()
                int badDisplay = 0, badDiscard = 0;
                var badRecips = new FakeCom().Value("Count", 0).Method("Add", args =>
                    new FakeCom().Value("Address", Convert.ToString(args[0])).Value("Type", 1).Value("Resolved", true)
                        .Method("Resolve", _ => true));
                var replyBad = new FakeCom().Value("Class", 43).Value("Recipients", badRecips)
                    .Method("Display", _ => { badDisplay++; return null; })
                    .Method("Close", args => { if (args.Length > 0 && Convert.ToInt32(args[0]) == 1) badDiscard++; return null; });
                var sourceBad = new FakeCom().Value("Class", 43).Value("EntryID", "rx-bcc-2").Value("Sent", true).Value("Submitted", false).Value("Parent", inbox)
                    .Method("ReplyAll", _ => replyBad);
                Call(ctrl, "ExecuteExportOrApprovalAction", "SafeReplyAll", new FakeCom().Value("Class", 35).Value("CurrentItem", sourceBad));
                Require(badDisplay == 0 && badDiscard == 1, $"Resolve()==true must discard draft! display={badDisplay}, discard={badDiscard}");
            }
            finally
            {
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", prevData);
            }

            // 3. OKOSetup.exe CLI rejects unknown flags and missing flag values with exit code 2
            if (!string.IsNullOrWhiteSpace(setupExePath) && File.Exists(setupExePath))
            {
                foreach (string badArgs in new[] { "--bogus-unknown-flag", "--hosts", "--install-dir" })
                {
                    var psi = new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = setupExePath,
                        Arguments = badArgs,
                        UseShellExecute = false,
                        RedirectStandardOutput = true,
                        RedirectStandardError = true,
                        CreateNoWindow = true
                    };
                    using (var proc = System.Diagnostics.Process.Start(psi))
                    {
                        string stdout = proc.StandardOutput.ReadToEnd();
                        string stderr = proc.StandardError.ReadToEnd();
                        proc.WaitForExit(15000);
                        Require(proc.ExitCode == 2, $"Expected OKOSetup.exe {badArgs} exit code 2, got {proc.ExitCode}. out={stdout} err={stderr}");
                    }
                }
            }
        }

        [DllImport("oleaut32.dll", CharSet = CharSet.Unicode)]
        private static extern int LoadTypeLibEx(string szFile, int regkind, out IntPtr pptlib);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr LoadLibraryW(string lpLibFileName);

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi, SetLastError = true)]
        private static extern IntPtr GetProcAddress(IntPtr hModule, string lpProcName);

        private static void PortableZipContainsValidNativeComShimsWithTypeLibsAndLiveComActivation(string setupExePath)
        {
            string distDir = Path.GetDirectoryName(Path.GetFullPath(setupExePath));
            string[] portableZips = Directory.GetFiles(distDir, "OKO-*-portable.zip");
            Require(portableZips.Length == 1);

            string unpackDir = Path.Combine(Path.GetTempPath(), "OKO_ShimTest_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(unpackDir);
            try
            {
                var expectedShims = new[]
                {
                    Tuple.Create("OKO.Excel.x64.dll", (ushort)0x8664, new Guid("E220D4B2-8C3E-4D9F-8B22-000100000001")),
                    Tuple.Create("OKO.Word.x64.dll", (ushort)0x8664, new Guid("E220D4B2-8C3E-4D9F-8B22-000200000002")),
                    Tuple.Create("OKO.PowerPoint.x64.dll", (ushort)0x8664, new Guid("E220D4B2-8C3E-4D9F-8B22-000300000003")),
                    Tuple.Create("OKO.Outlook.x64.dll", (ushort)0x8664, new Guid("E220D4B2-8C3E-4D9F-8B22-000400000004")),
                    Tuple.Create("x86/OKO.Excel.x86.dll", (ushort)0x014C, new Guid("E220D4B2-8C3E-4D9F-8B22-000100000001")),
                    Tuple.Create("x86/OKO.Word.x86.dll", (ushort)0x014C, new Guid("E220D4B2-8C3E-4D9F-8B22-000200000002")),
                    Tuple.Create("x86/OKO.PowerPoint.x86.dll", (ushort)0x014C, new Guid("E220D4B2-8C3E-4D9F-8B22-000300000003")),
                    Tuple.Create("x86/OKO.Outlook.x86.dll", (ushort)0x014C, new Guid("E220D4B2-8C3E-4D9F-8B22-000400000004"))
                };

                using (var zfs = File.OpenRead(portableZips[0]))
                using (var zip = new ZipArchive(zfs, ZipArchiveMode.Read))
                {
                    Require(zip.GetEntry("README-PORTABLE.txt") != null);
                    foreach (var entry in zip.Entries)
                    {
                        if (entry.FullName.EndsWith("/", StringComparison.Ordinal)) continue;
                        Require(!entry.FullName.Contains("\\") && !entry.FullName.Contains(".."));
                        string dst = Path.Combine(unpackDir, entry.FullName.Replace('/', Path.DirectorySeparatorChar));
                        Directory.CreateDirectory(Path.GetDirectoryName(dst));
                        using (var inp = entry.Open())
                        using (var outp = File.Create(dst))
                        {
                            inp.CopyTo(outp);
                        }
                    }

                    foreach (var spec in expectedShims)
                    {
                        var entry = zip.GetEntry(spec.Item1);
                        Require(entry != null);
                        byte[] bytes;
                        using (var ms = new MemoryStream())
                        using (var s = entry.Open())
                        {
                            s.CopyTo(ms);
                            bytes = ms.ToArray();
                        }
                        VerifyPeShimHeadersAndExports(bytes, spec.Item2);
                    }
                }

                // Live in-process TypeLib + COM activation for all 4 shims matching current process bitness
                ushort currentArch = IntPtr.Size == 8 ? (ushort)0x8664 : (ushort)0x014C;
                Guid iidClassFactory = new Guid("00000001-0000-0000-C000-000000000046");
                Guid iidExt = new Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744");
                foreach (var spec in expectedShims.Where(s => s.Item2 == currentArch))
                {
                    string dllPath = Path.Combine(unpackDir, spec.Item1.Replace('/', Path.DirectorySeparatorChar));
                    int hrTlb = LoadTypeLibEx(dllPath, 2 /* REGKIND_NONE */, out IntPtr pTlb);
                    Require(hrTlb == 0 && pTlb != IntPtr.Zero);
                    Marshal.Release(pTlb);

                    IntPtr hMod = LoadLibraryW(dllPath);
                    Require(hMod != IntPtr.Zero, "LoadLibraryW failed for " + spec.Item1);
                    IntPtr pGetObj = GetProcAddress(hMod, "DllGetClassObject");
                    IntPtr pCanUnload = GetProcAddress(hMod, "DllCanUnloadNow");
                    Require(pGetObj != IntPtr.Zero && pCanUnload != IntPtr.Zero, "Missing exports in " + spec.Item1);

                    var getClassObj = (DllGetClassObjectDelegate)Marshal.GetDelegateForFunctionPointer(pGetObj, typeof(DllGetClassObjectDelegate));
                    var canUnload = (DllCanUnloadNowDelegate)Marshal.GetDelegateForFunctionPointer(pCanUnload, typeof(DllCanUnloadNowDelegate));
                    Require(canUnload() == 0, "Fresh shim should report S_OK from DllCanUnloadNow before activation: " + spec.Item1);

                    Guid clsid = spec.Item3;
                    int hrFactory = getClassObj(ref clsid, ref iidClassFactory, out IntPtr pFactory);
                    Require(hrFactory == 0 && pFactory != IntPtr.Zero, $"DllGetClassObject failed for {spec.Item1}: hr=0x{hrFactory:X8}");
                    Require(canUnload() == 1, "Active factory must hold module lock (S_FALSE): " + spec.Item1);

                    var factory = (INativeComClassFactory)Marshal.GetObjectForIUnknown(pFactory);
                    Marshal.Release(pFactory);
                    try
                    {
                        int hrCreate = factory.CreateInstance(IntPtr.Zero, ref iidExt, out IntPtr pExt);
                        Require(hrCreate == 0 && pExt != IntPtr.Zero, $"CreateInstance(IDTExtensibility2) failed for {spec.Item1}: hr=0x{hrCreate:X8}");
                        Marshal.Release(pExt);
                    }
                    finally
                    {
                        Marshal.FinalReleaseComObject(factory);
                    }
                    // After CLR activation, shim intentionally returns S_FALSE to protect pinned CLR host lifetime until process exit
                    Require(canUnload() == 1, "Shim must stay pinned (S_FALSE) after CLR activation: " + spec.Item1);
                }
            }
            finally
            {
                try { Directory.Delete(unpackDir, true); } catch { }
            }
        }

        private static void VerifyPeShimHeadersAndExports(byte[] pe, ushort expectedMachine)
        {
            Require(pe.Length > 512 && pe[0] == (byte)'M' && pe[1] == (byte)'Z');
            int peOff = BitConverter.ToInt32(pe, 0x3C);
            Require(peOff > 0 && peOff + 24 < pe.Length);
            Require(BitConverter.ToUInt32(pe, peOff) == 0x00004550u); // PE\0\0
            ushort machine = BitConverter.ToUInt16(pe, peOff + 4);
            Require(machine == expectedMachine);
            ushort numSections = BitConverter.ToUInt16(pe, peOff + 6);
            ushort optSize = BitConverter.ToUInt16(pe, peOff + 20);
            int optOff = peOff + 24;
            ushort magic = BitConverter.ToUInt16(pe, optOff);
            bool isPe32Plus = magic == 0x020B;
            Require(isPe32Plus == (expectedMachine == 0x8664));

            ushort dllChars = BitConverter.ToUInt16(pe, optOff + 70);
            // DYNAMIC_BASE (0x0040) | NX_COMPAT (0x0100) | GUARD_CF (0x4000)
            Require((dllChars & 0x4140) == 0x4140);

            uint exportRva = BitConverter.ToUInt32(pe, optOff + (isPe32Plus ? 112 : 96));
            Require(exportRva > 0);
            int secTableOff = optOff + optSize;

            Func<uint, int> rvaToFileOffset = rva =>
            {
                for (int i = 0; i < numSections; i++)
                {
                    int s = secTableOff + i * 40;
                    uint virtSize = BitConverter.ToUInt32(pe, s + 8);
                    uint virtAddr = BitConverter.ToUInt32(pe, s + 12);
                    uint rawSize = BitConverter.ToUInt32(pe, s + 16);
                    uint rawPtr = BitConverter.ToUInt32(pe, s + 20);
                    uint span = Math.Max(virtSize, rawSize);
                    if (rva >= virtAddr && rva < virtAddr + span)
                    {
                        return (int)(rawPtr + (rva - virtAddr));
                    }
                }
                throw new InvalidOperationException("RVA outside PE sections: 0x" + rva.ToString("X"));
            };

            int expOff = rvaToFileOffset(exportRva);
            uint numNames = BitConverter.ToUInt32(pe, expOff + 24);
            uint namesRva = BitConverter.ToUInt32(pe, expOff + 32);
            int namesOff = rvaToFileOffset(namesRva);

            var exports = new HashSet<string>(StringComparer.Ordinal);
            for (uint i = 0; i < numNames; i++)
            {
                uint nameRva = BitConverter.ToUInt32(pe, namesOff + (int)(i * 4));
                int nameOff = rvaToFileOffset(nameRva);
                int end = nameOff;
                while (end < pe.Length && pe[end] != 0) end++;
                exports.Add(System.Text.Encoding.ASCII.GetString(pe, nameOff, end - nameOff));
            }
            foreach (string requiredExport in new[] { "DllCanUnloadNow", "DllGetClassObject", "DllRegisterServer", "DllUnregisterServer" })
            {
                Require(exports.Contains(requiredExport));
            }
        }

        private static void CrossHostTableColumnAlignmentAndBracketSpacing()
        {
            XNamespace ns = "http://schemas.microsoft.com/office/2009/07/customui";

            // 1. Verify Ribbon controls exist in Word, PowerPoint, Outlook Compose, and Outlook Explorer
            var wdDoc = XDocument.Parse((string)Call(Create("Word", "WordAddIn"), "GetRibbonXml"));
            Require(wdDoc.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "FirstLRestR"));
            Require(wdDoc.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "FirstLRestRLastL"));

            var pptDoc = XDocument.Parse((string)Call(Create("PowerPoint", "PowerPointAddIn"), "GetRibbonXml"));
            Require(pptDoc.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "FirstLRestR"));
            Require(pptDoc.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "FirstLRestRLastL"));

            var olAddIn = Create("Outlook", "OutlookAddIn");
            var olCompose = XDocument.Parse((string)Call(olAddIn, "GetCustomUI", "Microsoft.Outlook.Mail.Compose"));
            Require(olCompose.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "FirstLRestR"));
            Require(olCompose.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "FirstLRestRLastL"));

            var olExplorer = XDocument.Parse((string)Call(olAddIn, "GetCustomUI", "Microsoft.Outlook.Explorer"));
            Require(olExplorer.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "FirstLRestR"));
            Require(olExplorer.Descendants(ns + "button").Any(b => (string)b.Attribute("tag") == "FirstLRestRLastL"));

            // 2. Verify WordTableFormatBridge.ApplyColumnAlignmentPattern (shared by Word & Classic Outlook)
            FakeCom MakeWordCell(int colIdx, string text)
            {
                var pf = new FakeCom().Value("Alignment", 0).Value("RightIndent", 0f);
                var font = new FakeCom().Value("Size", 10f);
                var rng = new FakeCom().Value("Text", text + "\r\a").Value("ParagraphFormat", pf).Value("Font", font);
                return new FakeCom().Value("ColumnIndex", colIdx).Value("VerticalAlignment", 1).Value("Range", rng);
            }

            var c11 = MakeWordCell(1, "Metric"); var c12 = MakeWordCell(2, "FY26F"); var c13 = MakeWordCell(3, "Notes");
            var c21 = MakeWordCell(1, "Revenue"); var c22 = MakeWordCell(2, "13,140"); var c23 = MakeWordCell(3, "Forecast");
            var c31 = MakeWordCell(1, "Costs"); var c32 = MakeWordCell(2, "(4,273)"); var c33 = MakeWordCell(3, "Includes FX");
            var fakeWordTable = new FakeCom()
                .Value("Columns", new FakeList(new FakeCom(), new FakeCom(), new FakeCom()))
                .Value("Range", new FakeCom().Value("Cells", new FakeList(c11, c12, c13, c21, c22, c23, c31, c32, c33)));

            WordTableFormatBridge.ApplyColumnAlignmentPattern(fakeWordTable, lastColumnLeft: false);
            Require(Convert.ToInt32(((dynamic)c11).Range.ParagraphFormat.Alignment) == 0);
            Require(Convert.ToInt32(((dynamic)c22).Range.ParagraphFormat.Alignment) == 2);
            Require(Convert.ToSingle(((dynamic)c22).Range.ParagraphFormat.RightIndent) > 2.5f, "Positive cell in bracketed column must get closing-bracket RightIndent.");
            Require(Convert.ToSingle(((dynamic)c32).Range.ParagraphFormat.RightIndent) == 0f, "Bracketed negative cell must keep 0 RightIndent.");
            Require(Convert.ToInt32(((dynamic)c23).Range.ParagraphFormat.Alignment) == 2);
            Require(Convert.ToSingle(((dynamic)c23).Range.ParagraphFormat.RightIndent) == 0f, "Column without bracketed negatives must have 0 RightIndent.");

            WordTableFormatBridge.ApplyColumnAlignmentPattern(fakeWordTable, lastColumnLeft: true);
            Require(Convert.ToInt32(((dynamic)c23).Range.ParagraphFormat.Alignment) == 0, "Last column must be Left on FirstLRestRLastL.");
            Require(Convert.ToSingle(((dynamic)c22).Range.ParagraphFormat.RightIndent) > 2.5f);
            Require(Convert.ToSingle(((dynamic)c32).Range.ParagraphFormat.RightIndent) == 0f);

            // 3. Verify PowerPointTableFormatBridge.ApplyColumnAlignmentPattern is idempotent on MarginRight
            FakeCom MakePptCell(string text)
            {
                var pf = new FakeCom().Value("Alignment", 1);
                var para = new FakeCom().Value("ParagraphFormat", pf);
                var font = new FakeCom().Value("Size", 10f);
                var tr = new FakeCom().Value("Text", text).Value("Font", font).Value("Paragraphs", new FakeList(para));
                var tf2 = new FakeCom().Value("VerticalAnchor", 3).Value("MarginRight", 7.2f).Value("TextRange", tr);
                return new FakeCom().Value("Shape", new FakeCom().Value("TextFrame2", tf2));
            }

            var pptGrid = new[,]
            {
                { MakePptCell("Metric"), MakePptCell("FY26F"), MakePptCell("Notes") },
                { MakePptCell("Revenue"), MakePptCell("13,140"), MakePptCell("Base") },
                { MakePptCell("Costs"), MakePptCell("(4,273)"), MakePptCell("Opex") }
            };
            var pptTbl = new FakeCom()
                .Value("Rows", new FakeList(new FakeCom(), new FakeCom(), new FakeCom()))
                .Value("Columns", new FakeList(new FakeCom(), new FakeCom(), new FakeCom()))
                .Method("Cell", a => pptGrid[Convert.ToInt32(a[0]) - 1, Convert.ToInt32(a[1]) - 1]);
            var pptShape = new FakeCom().Value("Table", pptTbl);
            Type pptBridge = TypeFor("PowerPoint", "PowerPointTableFormatBridge");

            Call(pptBridge, "ApplyColumnAlignmentPattern", pptShape, true);
            float posMargin1 = Convert.ToSingle(((dynamic)pptGrid[1, 1]).Shape.TextFrame2.MarginRight);
            float negMargin1 = Convert.ToSingle(((dynamic)pptGrid[2, 1]).Shape.TextFrame2.MarginRight);
            Require(posMargin1 > negMargin1 + 2.5f && Math.Abs(negMargin1 - 7.2f) < 0.01f);
            Require(Convert.ToInt32(((dynamic)pptGrid[1, 2]).Shape.TextFrame2.TextRange.Paragraphs[1].ParagraphFormat.Alignment) == 1);

            // Second invocation must be strictly idempotent (never accumulates MarginRight!)
            Call(pptBridge, "ApplyColumnAlignmentPattern", pptShape, true);
            float posMargin2 = Convert.ToSingle(((dynamic)pptGrid[1, 1]).Shape.TextFrame2.MarginRight);
            Require(Math.Abs(posMargin2 - posMargin1) < 0.01f, "PowerPoint bracket MarginRight must be idempotent.");
        }

        private static void OkoLambdaTabSidePaneAndExtensionPacksWorkEndToEnd()
        {
            string tempRoot = Path.Combine(Path.GetTempPath(), "OKO_Lambda_E2E_" + Guid.NewGuid().ToString("N"));
            string isolatedData = Path.Combine(tempRoot, "data");
            string packStage = Path.Combine(tempRoot, "pack_stage");
            Directory.CreateDirectory(isolatedData);
            Directory.CreateDirectory(packStage);

            string prevData = Environment.GetEnvironmentVariable("OKO_DATA_DIR");
            Environment.SetEnvironmentVariable("OKO_DATA_DIR", isolatedData);
            try
            {
                // Build a fake Excel workbook with one user-authored LAMBDA already in wb.Names
                var wbNamesMap = new Dictionary<string, FakeCom>(StringComparer.OrdinalIgnoreCase);
                FakeCom MakeNameObj(string nm, string refersTo, string comment = "", bool visible = true)
                {
                    var obj = new FakeCom()
                        .Value("Name", nm)
                        .Value("RefersTo", refersTo)
                        .Value("Comment", comment)
                        .Value("Visible", visible);
                    obj.Method("Delete", _ => { wbNamesMap.Remove(nm); return null; });
                    return obj;
                }
                wbNamesMap["User_TaxMargin"] = MakeNameObj("User_TaxMargin", "=LAMBDA(rev,cost,(rev-cost)/rev)", "Custom workbook margin helper");

                var namesColl = new FakeCom()
                    .Method("Item", a => wbNamesMap[Convert.ToString(a[0])])
                    .Method("Add", a =>
                    {
                        string nm = Convert.ToString(a[0]);
                        string rt = Convert.ToString(a[1]);
                        var created = MakeNameObj(nm, rt);
                        wbNamesMap[nm] = created;
                        return created;
                    });
                namesColl.OnEnumerate = () => wbNamesMap.Values.ToList().GetEnumerator();

                var ws = new FakeCom()
                    .Value("Name", "Model")
                    .Value("ProtectContents", false)
                    .Value("ListObjects", new FakeList());
                var activeCell = new FakeCom()
                    .Value("Worksheet", ws)
                    .Value("Formula2", string.Empty)
                    .Value("Formula", string.Empty)
                    .Value("Address", new FakeCom { OnIndex = _ => "C5" });
                activeCell.Value("Areas", new FakeList(activeCell));
                activeCell.Value("Cells", new FakeCom { OnIndex = _ => activeCell });

                var wb = new FakeCom()
                    .Value("Name", "ClientModel.xlsx")
                    .Value("FullName", string.Empty)
                    .Value("Names", namesColl)
                    .Value("Worksheets", new FakeList(ws))
                    .Value("ActiveSheet", ws);
                ws.Value("Parent", wb);

                var excelApp = new FakeCom()
                    .Value("ActiveWorkbook", wb)
                    .Value("ActiveSheet", ws)
                    .Value("ActiveWindow", new FakeCom().Value("Hwnd", 9001))
                    .Value("Selection", activeCell)
                    .Value("Workbooks", new FakeList(wb))
                    .Value("Hwnd", 9001);

                object ctrl = Create("Excel", "ExcelController", excelApp);

                // 1. OKO LAMBDA tab defaults to visible=true and persists toggle
                Require((bool)ctrl.GetType().GetProperty("ShowOkoLambdaTab").GetValue(ctrl));
                Require((string)Call(ctrl, "InvokeCommandForAutomation", "SetShowOkoLambdaTab", "false") == "OK");
                Require(!(bool)ctrl.GetType().GetProperty("ShowOkoLambdaTab").GetValue(ctrl));
                object ctrlReloaded = Create("Excel", "ExcelController", excelApp);
                Require(!(bool)ctrlReloaded.GetType().GetProperty("ShowOkoLambdaTab").GetValue(ctrlReloaded));
                Require((string)Call(ctrlReloaded, "InvokeCommandForAutomation", "SetShowOkoLambdaTab", "true") == "OK");
                Require((bool)ctrlReloaded.GetType().GetProperty("ShowOkoLambdaTab").GetValue(ctrlReloaded));

                // 2. Capture active workbook custom LAMBDA into persistent library -> shows in Install Name dropdown XML
                string capRes = (string)Call(ctrlReloaded, "InvokeCommandForAutomation", "CaptureActiveNamesToLibrary", "Tax Review");
                Require(capRes.StartsWith("OK|SAVED:1", StringComparison.Ordinal), "Unexpected capture result: " + capRes);
                string installMenuXml = (string)Call(ctrlReloaded, "InvokeCommandForAutomation", "LambdaInstallMenuXml", "");
                XDocument installDoc = XDocument.Parse(installMenuXml);
                XNamespace cui = LambdaRibbonMenuBuilder.CustomUiNamespace;
                Require(installDoc.Descendants(cui + "button").Any(b => (string)b.Attribute("tag") == "User_TaxMargin" && ((string)b.Attribute("label")).Contains("[Installed]")));
                Require(installDoc.Descendants(cui + "button").Any(b => (string)b.Attribute("tag") == "OKO_Percent_Change"));

                // 3. Insert Function from Panel auto-installs dependencies (OKO_TestThreshold + OKO_SignificantMovement) and writes formula into active cell!
                string insRes = (string)Call(ctrlReloaded, "InvokeCommandForAutomation", "InsertLambdaFromPanel", "OKO_SignificantMovement|C5|B5|10000|0.1");
                Require(insRes == "OK|=OKO_SignificantMovement(C5, B5, 10000, 0.1)", "Unexpected insert result: " + insRes);
                Require(wbNamesMap.ContainsKey("OKO_TestThreshold"), "Dependency OKO_TestThreshold should be auto-installed.");
                Require(wbNamesMap.ContainsKey("OKO_SignificantMovement"), "OKO_SignificantMovement should be auto-installed.");
                Require((string)activeCell.Values["Formula2"] == "=OKO_SignificantMovement(C5, B5, 10000, 0.1)");

                // 4. Install an offline Okely Tax Review pack ZIP -> surfaces in Extension Packs menu & installs standalone LAMBDA with dependencies!
                string tplXlsx = Path.Combine(packStage, "OKO_TR97_23_Repairs_Triage.xlsx");
                using (var fs = File.Create(tplXlsx))
                using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    void AddZ(string entryName, string content)
                    {
                        var e = zip.CreateEntry(entryName);
                        using (var sw = new StreamWriter(e.Open(), new System.Text.UTF8Encoding(false))) sw.Write(content);
                    }
                    AddZ("xl/workbook.xml", @"<?xml version=""1.0"" encoding=""UTF-8""?>
<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">
  <sheets><sheet name=""OKO_TR97_23"" sheetId=""1"" r:id=""rId1""/></sheets>
  <definedNames>
    <definedName name=""OKO_TR97_23_DefaultPatterns"" comment=""Default regexes"">_xlfn.LAMBDA(_xlpm.rule_index,CHOOSE(_xlpm.rule_index,&quot;repair&quot;))</definedName>
    <definedName name=""OKO_TR97_23_Triage"" comment=""Repairs triage"">_xlfn.LAMBDA(_xlpm.description,_xlop.output_mode,OKO_TR97_23_DefaultPatterns(1))</definedName>
  </definedNames>
</workbook>");
                    AddZ("xl/_rels/workbook.xml.rels", @"<?xml version=""1.0"" encoding=""UTF-8""?><Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships""><Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet1.xml""/></Relationships>");
                    AddZ("xl/worksheets/sheet1.xml", @"<?xml version=""1.0"" encoding=""UTF-8""?><worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main""><sheetData/></worksheet>");
                }
                string packZip = Path.Combine(tempRoot, "OkelyTaxReview-Test.zip");
                using (var zfs = File.Create(packZip))
                using (var z = new ZipArchive(zfs, ZipArchiveMode.Create))
                {
                    var e = z.CreateEntry("OKO_TR97_23_Repairs_Triage.xlsx");
                    using (var dst = e.Open())
                    using (var src = File.OpenRead(tplXlsx))
                    {
                        src.CopyTo(dst);
                    }
                }

                string packInstallRes = (string)Call(ctrlReloaded, "InvokeCommandForAutomation", "InstallLambdaPackZip", packZip);
                Require(packInstallRes.StartsWith("OK|PACK:", StringComparison.Ordinal), "Pack ZIP install failed: " + packInstallRes);

                string packsXml = (string)Call(ctrlReloaded, "InvokeCommandForAutomation", "LambdaPacksMenuXml", "");
                XDocument packsDoc = XDocument.Parse(packsXml);
                Require(packsDoc.Descendants(cui + "button").Any(b => (string)b.Attribute("tag") == "OKO_TR97_23_Triage"));

                string quickRes = (string)Call(ctrlReloaded, "InvokeCommandForAutomation", "LambdaQuickInstall", "OKO_TR97_23_Triage");
                Require(quickRes == "OK|INSTALLED:2", "Expected triage + default patterns installed, got: " + quickRes);
                Require(wbNamesMap.ContainsKey("OKO_TR97_23_DefaultPatterns") && wbNamesMap.ContainsKey("OKO_TR97_23_Triage"));

                // 5. Instantiate OkoLambdaSidePaneHost WinForms control and verify reload & disposal cleanly
                Type paneType = TypeFor("Excel", "Lambda.OkoLambdaSidePaneHost");
                using (var pane = (System.Windows.Forms.UserControl)Activator.CreateInstance(paneType))
                {
                    object lambdaCmds = ctrlReloaded.GetType().GetField("_lambdaCommands", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(ctrlReloaded);
                    Call(pane, "AttachCommands", lambdaCmds);
                    var effectiveCatalog = (IReadOnlyList<DefinedNameSpec>)Call(lambdaCmds, "GetEffectiveCatalog");
                    var installedSet = (ISet<string>)Call(lambdaCmds, "GetInstalledWorkbookNameSet");
                    Call(pane, "ReloadCatalog", effectiveCatalog, installedSet);
                    var lv = (System.Windows.Forms.ListView)paneType.GetField("_lvFunctions", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(pane);
                    Require(lv.Items.Count == DefinedNameCatalog.PickerNames.Count + 3, "Expected 29 built-in + 1 custom + 2 pack items in side pane.");
                }
            }
            finally
            {
                Environment.SetEnvironmentVariable("OKO_DATA_DIR", prevData);
                try { if (Directory.Exists(tempRoot)) Directory.Delete(tempRoot, true); } catch { }
            }
        }

        private static void WriteMinimalTestXlsx(string path, string sheetRowsXml)
        {
            using (var fs = File.Create(path))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                void AddEntry(string name, string content)
                {
                    var e = zip.CreateEntry(name);
                    using (var sw = new StreamWriter(e.Open(), new System.Text.UTF8Encoding(false))) sw.Write(content);
                }
                AddEntry("xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
                AddEntry("xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>");
                AddEntry("xl/worksheets/sheet1.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" + sheetRowsXml + "</sheetData></worksheet>");
            }
        }
    }

    internal sealed class PromptMutatingHook : IUiAutomationHook
    {
        private readonly Action _onPrompt;
        private readonly string _returnValue;
        public PromptMutatingHook(Action onPrompt, string returnValue) { _onPrompt = onPrompt; _returnValue = returnValue; }
        public bool? Confirm(string title, string message) => true;
        public string PromptText(string title, string prompt, string initial) { _onPrompt?.Invoke(); return _returnValue; }
        public ConvertAmountsOptions PromptConvertAmounts(bool showPlainGeneralOptIn) => null;
        public BasisPointsChoice PromptBasisPoints() => BasisPointsChoice.Cancel;
        public List<string> PromptNamePicker(IReadOnlyList<DefinedNameSpec> names) => null;
        public SaveFolderChoice PromptSaveFolder(string currentFolder, string defaultDownloads) => null;
        public FinanceFormatPromptResult PromptFinanceFormatMode() => new FinanceFormatPromptResult { Action = FinanceFormatPromptAction.FormatSelectionOnly };
        public void Notify(string level, string title, string message) { }
    }

    public sealed class FakeCom : DynamicObject, IEnumerable
    {
        public readonly Dictionary<string, object> Values = new Dictionary<string, object>();
        public readonly Dictionary<string, Func<object[], object>> Methods = new Dictionary<string, Func<object[], object>>();
        public Action<string, object> OnSet;
        public Func<string, object> OnGet;
        public Func<object[], object> OnIndex;
        public Action<object[], object> OnSetIndex;
        public Func<IEnumerator> OnEnumerate;
        public FakeCom Value(string name, object value) { Values[name] = value; return this; }
        public FakeCom Method(string name, Func<object[], object> method) { Methods[name] = method; return this; }
        public IEnumerator GetEnumerator() => OnEnumerate != null ? OnEnumerate() : Array.Empty<object>().GetEnumerator();
        public override bool TryGetMember(GetMemberBinder binder, out object result)
        {
            if (Values.TryGetValue(binder.Name, out result)) return true;
            result = OnGet?.Invoke(binder.Name); return result != null;
        }
        public override bool TrySetMember(SetMemberBinder binder, object value) { Values[binder.Name] = value; OnSet?.Invoke(binder.Name, value); return true; }
        public override bool TryInvokeMember(InvokeMemberBinder binder, object[] args, out object result)
        {
            if (Methods.TryGetValue(binder.Name, out var method)) { result = method(args); return true; }
            result = null; return false;
        }
        public override bool TryGetIndex(GetIndexBinder binder, object[] indexes, out object result)
        {
            if (OnIndex != null) { result = OnIndex(indexes); return true; }
            result = null; return false;
        }
        public override bool TrySetIndex(SetIndexBinder binder, object[] indexes, object value)
        {
            if (OnSetIndex != null) { OnSetIndex(indexes, value); return true; }
            return false;
        }
    }

    public sealed class FakeList : IEnumerable
    {
        private readonly object[] _items;
        public FakeList(params object[] items) { _items = items; }
        public int Count => _items.Length;
        public object this[int index] => _items[index - 1];
        public IEnumerator GetEnumerator() => _items.GetEnumerator();
    }

    public sealed class FakeStory { public string Text; public FakeList Fields = new FakeList(); }
    public sealed class FakeRange
    {
        private readonly FakeStory _story;
        public int Start { get; set; }
        public int End { get; set; }
        public int StoryType => 7;
        public FakeRange(FakeStory story, int start, int end) { _story = story; Start = start; End = end; }
        public FakeRange Duplicate => new FakeRange(_story, Start, End);
        public FakeList Fields => _story.Fields;
        public FakeCom Format => new FakeCom();
        public string Text => _story.Text.Substring(Start, Math.Min(End, _story.Text.Length) - Start);
        public FakeList Paragraphs => new FakeList(new FakeCom().Value("Range", this).Value("Format", new FakeCom()));
        public FakeCom ListFormat => new FakeCom().Value("ListType", 0);
        public FakeFind Find => new FakeFind(this, _story);
        public void SetRange(int start, int end) { Start = start; End = Math.Min(end, _story.Text.Length); }
        public void Expand(int unit) { Start = 0; End = _story.Text.Length; }
        public void Delete() { _story.Text = _story.Text.Remove(Start, End - Start); }
    }
    public sealed class FakeFind
    {
        private readonly FakeRange _range; private readonly FakeStory _story;
        public FakeFind(FakeRange range, FakeStory story) { _range = range; _story = story; }
        public string Text { get; set; }
        public FakeReplacement Replacement { get; } = new FakeReplacement();
        public bool Forward { get; set; } public int Wrap { get; set; } public bool MatchCase { get; set; } public bool MatchWildcards { get; set; }
        public void ClearFormatting() { }
        public bool Execute(int Replace = 0)
        {
            int index = _story.Text.IndexOf(Text, _range.Start, _range.End - _range.Start, StringComparison.Ordinal);
            if (index < 0) return false;
            _story.Text = _story.Text.Remove(index, Text.Length).Insert(index, Replacement.Text); return true;
        }
    }
    public sealed class FakeReplacement { public string Text { get; set; } public void ClearFormatting() { } }
    internal sealed class ConfirmHook : IUiAutomationHook
    {
        public bool? Confirm(string title, string message) => true;
        public string PromptText(string title, string prompt, string initial) => initial;
        public ConvertAmountsOptions PromptConvertAmounts(bool showPlainGeneralOptIn) => new ConvertAmountsOptions { Confirmed = true, ScaleUnit = AmountScaleUnit.M, Decimals = 1 };
        public BasisPointsChoice PromptBasisPoints() => BasisPointsChoice.Cancel;
        public List<string> PromptNamePicker(IReadOnlyList<DefinedNameSpec> names) => null;
        public SaveFolderChoice PromptSaveFolder(string currentFolder, string defaultDownloads) => null;
        public FinanceFormatPromptResult PromptFinanceFormatMode() => new FinanceFormatPromptResult { Action = FinanceFormatPromptAction.FormatSelectionOnly };
        public void Notify(string level, string title, string message) { }
    }

    internal sealed class SaveFolderHook : IUiAutomationHook
    {
        private readonly Func<string, string, SaveFolderChoice> _handler;
        public SaveFolderHook(Func<string, string, SaveFolderChoice> handler) { _handler = handler; }
        public bool? Confirm(string title, string message) => true;
        public string PromptText(string title, string prompt, string initial) => initial;
        public ConvertAmountsOptions PromptConvertAmounts(bool showPlainGeneralOptIn) => null;
        public BasisPointsChoice PromptBasisPoints() => BasisPointsChoice.Cancel;
        public List<string> PromptNamePicker(IReadOnlyList<DefinedNameSpec> names) => null;
        public SaveFolderChoice PromptSaveFolder(string currentFolder, string defaultDownloads) => _handler(currentFolder, defaultDownloads);
        public FinanceFormatPromptResult PromptFinanceFormatMode() => new FinanceFormatPromptResult { Action = FinanceFormatPromptAction.FormatSelectionOnly };
        public void Notify(string level, string title, string message) { }
    }

    internal sealed class CountingConfirmHook : IUiAutomationHook
    {
        private readonly bool _result;
        public int ConfirmCount { get; private set; }
        public CountingConfirmHook(bool result) { _result = result; }
        public bool? Confirm(string title, string message) { ConfirmCount++; return _result; }
        public string PromptText(string title, string prompt, string initial) => initial;
        public ConvertAmountsOptions PromptConvertAmounts(bool showPlainGeneralOptIn) => null;
        public BasisPointsChoice PromptBasisPoints() => BasisPointsChoice.Cancel;
        public List<string> PromptNamePicker(IReadOnlyList<DefinedNameSpec> names) => null;
        public SaveFolderChoice PromptSaveFolder(string currentFolder, string defaultDownloads) => null;
        public FinanceFormatPromptResult PromptFinanceFormatMode() => new FinanceFormatPromptResult { Action = FinanceFormatPromptAction.FormatSelectionOnly };
        public void Notify(string level, string title, string message) { }
    }

    internal sealed class FinancePromptHook : IUiAutomationHook
    {
        private readonly Func<FinanceFormatPromptResult> _handler;
        public FinancePromptHook(Func<FinanceFormatPromptResult> handler) { _handler = handler; }
        public bool? Confirm(string title, string message) => true;
        public string PromptText(string title, string prompt, string initial) => initial;
        public ConvertAmountsOptions PromptConvertAmounts(bool showPlainGeneralOptIn) => null;
        public BasisPointsChoice PromptBasisPoints() => BasisPointsChoice.Cancel;
        public List<string> PromptNamePicker(IReadOnlyList<DefinedNameSpec> names) => null;
        public SaveFolderChoice PromptSaveFolder(string currentFolder, string defaultDownloads) => null;
        public FinanceFormatPromptResult PromptFinanceFormatMode() => _handler();
        public void Notify(string level, string title, string message) { }
    }
}
