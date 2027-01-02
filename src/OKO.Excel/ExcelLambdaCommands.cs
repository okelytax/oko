using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Excel;
using OKO.Excel.Lambda;

namespace OKO.Excel
{
    /// <summary>
    /// Implements OKO LAMBDA tab commands: dockable Function Insert Panel, dynamic Install Name dropdown,
    /// unified Add New Name from Workbook (active workbook capture + external .xlsx/.xlsm import),
    /// offline Extension Packs (such as Okely Tax Review), Show Names, Remove Names, Remove "OKO", and Embed Names.
    /// </summary>
    internal sealed class ExcelLambdaCommands : IDisposable
    {
        private const int MaxUsageLocationsPerName = 200;
        private const int ExcelEditModeHResult = unchecked((int)0x800AC472);
        private const string LambdaPaneProgId = "OKO.ExcelLambdaPaneHost";
        private const string LambdaPaneTitle = "OKO LAMBDA - Insert Function";
        private const int DefaultLambdaPaneWidth = 420;

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsWindow(IntPtr hWnd);

        private sealed class NativeLambdaPaneEntry
        {
            public long WindowHwnd;
            public dynamic TaskPane;
            public OkoLambdaSidePaneHost Control;
        }

        private sealed class ExcelOwnerWindow : IWin32Window
        {
            public IntPtr Handle { get; }
            public ExcelOwnerWindow(IntPtr handle) { Handle = handle; }
        }

        private readonly ExcelController _ctrl;
        private readonly Dictionary<long, NativeLambdaPaneEntry> _nativeSidePanes = new Dictionary<long, NativeLambdaPaneEntry>();
        private ICTPFactory _ctpFactory;
        private OkoLambdaSidePaneFallbackForm _fallbackSidePaneForm;

        public ExcelLambdaCommands(ExcelController ctrl)
        {
            _ctrl = ctrl;
        }

        public void SetCtpFactory(ICTPFactory factory)
        {
            _ctpFactory = factory;
        }

        private static CustomNameStore CreateCustomStore() => new CustomNameStore();
        private static LambdaPackStore CreatePackStore() => new LambdaPackStore();

        public void Execute(string tag)
        {
            switch (tag)
            {
                case "ToggleFunctionPanel": ToggleFunctionPanel(); break;
                case "AddNames": RunAddNames(); break;
                case "InstallAllBuiltIn": RunInstallAllBuiltIn(); break;
                case "AddNameFromWorkbook":
                case "ImportNames": RunAddNameFromWorkbook(); break;
                case "ManageLibrary": RunManageLibrary(); break;
                case "InstallPackZip": RunInstallPackZip(); break;
                case "LinkPackFolder": RunLinkPackFolder(); break;
                case "ManagePacks": RunManagePacks(); break;
                case "ShowNames": RunShowNames(); break;
                case "RemoveNames": RunRemoveNames(); break;
                case "RemoveOKO": RunRemoveOKO(); break;
                case "EmbedNames": RunEmbedNames(); break;
            }
        }

        public List<DefinedNameSpec> GetEffectiveCatalog()
        {
            return DefinedNameCatalog.GetEffectivePickerNames(CreateCustomStore(), CreatePackStore());
        }

        public HashSet<string> GetInstalledWorkbookNameSet()
        {
            try
            {
                dynamic wb = _ctrl.App?.ActiveWorkbook;
                if (wb == null) return new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                return new HashSet<string>(SnapshotExistingWorkbookNames((object)wb).Keys, StringComparer.OrdinalIgnoreCase);
            }
            catch
            {
                return new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            }
        }

        public string BuildInstallCatalogMenuXml()
        {
            try
            {
                return LambdaRibbonMenuBuilder.BuildInstallCatalogMenuXml(GetEffectiveCatalog(), GetInstalledWorkbookNameSet());
            }
            catch (Exception ex)
            {
                OkoDiagnostics.LogException("ExcelLambda.BuildInstallCatalogMenuXml", ex);
                return LambdaRibbonMenuBuilder.BuildInstallCatalogMenuXml(DefinedNameCatalog.PickerNames, null);
            }
        }

        public string BuildExtensionPacksMenuXml()
        {
            try
            {
                return LambdaRibbonMenuBuilder.BuildExtensionPacksMenuXml(CreatePackStore().LoadAllPacks());
            }
            catch (Exception ex)
            {
                OkoDiagnostics.LogException("ExcelLambda.BuildExtensionPacksMenuXml", ex);
                return LambdaRibbonMenuBuilder.BuildExtensionPacksMenuXml(new List<LoadedLambdaPack>());
            }
        }

        public void OnWorkbookActivated()
        {
            PruneClosedWindowPanes();
            RefreshOpenFunctionPanels();
        }

        public void OnWorkbookClosing(object wb)
        {
            PruneClosedWindowPanes();
            RefreshOpenFunctionPanels();
        }

        public void Dispose()
        {
            foreach (NativeLambdaPaneEntry entry in _nativeSidePanes.Values.ToList())
            {
                ReleaseSidePaneEntry(entry, deletePane: true);
            }
            _nativeSidePanes.Clear();
            if (_fallbackSidePaneForm != null)
            {
                try { if (!_fallbackSidePaneForm.IsDisposed) _fallbackSidePaneForm.Dispose(); } catch { }
                _fallbackSidePaneForm = null;
            }
            _ctpFactory = null;
        }

        public void ToggleFunctionPanel()
        {
            PruneClosedWindowPanes();
            if (_ctpFactory != null)
            {
                dynamic activeWindow = null;
                try
                {
                    activeWindow = _ctrl.App?.ActiveWindow;
                    long hwnd = TryGetWindowHwnd(activeWindow);
                    if (hwnd != 0 && _nativeSidePanes.TryGetValue(hwnd, out NativeLambdaPaneEntry existing))
                    {
                        bool vis = false;
                        try { vis = Convert.ToBoolean(existing.TaskPane.Visible); } catch { }
                        if (vis)
                        {
                            try { existing.TaskPane.Visible = false; } catch { }
                            return;
                        }
                    }
                }
                catch { }
                finally
                {
                    ComHelper.SafeRelease((object)activeWindow);
                }
            }
            else if (_fallbackSidePaneForm != null && !_fallbackSidePaneForm.IsDisposed && _fallbackSidePaneForm.Visible)
            {
                _fallbackSidePaneForm.Hide();
                return;
            }

            OkoLambdaSidePaneHost host = GetOrCreateAndShowSidePane();
            host?.ReloadCatalog(GetEffectiveCatalog(), GetInstalledWorkbookNameSet());
        }

        public void RefreshOpenFunctionPanels()
        {
            List<DefinedNameSpec> catalog = null;
            HashSet<string> installed = null;

            foreach (NativeLambdaPaneEntry entry in _nativeSidePanes.Values)
            {
                if (entry.Control == null || entry.Control.IsDisposed) continue;
                bool visible = false;
                try { visible = Convert.ToBoolean(entry.TaskPane.Visible); } catch { }
                if (!visible) continue;
                if (catalog == null)
                {
                    catalog = GetEffectiveCatalog();
                    installed = GetInstalledWorkbookNameSet();
                }
                try { entry.Control.ReloadCatalog(catalog, installed); } catch { }
            }

            if (_fallbackSidePaneForm != null && !_fallbackSidePaneForm.IsDisposed && _fallbackSidePaneForm.Visible)
            {
                if (catalog == null)
                {
                    catalog = GetEffectiveCatalog();
                    installed = GetInstalledWorkbookNameSet();
                }
                try { _fallbackSidePaneForm.SidePaneControl.ReloadCatalog(catalog, installed); } catch { }
            }
        }

        private OkoLambdaSidePaneHost GetOrCreateAndShowSidePane()
        {
            PruneClosedWindowPanes();
            if (_ctpFactory != null)
            {
                dynamic activeWindow = null;
                try
                {
                    activeWindow = _ctrl.App?.ActiveWindow;
                    long hwnd = TryGetWindowHwnd(activeWindow);

                    if (hwnd != 0 && _nativeSidePanes.TryGetValue(hwnd, out NativeLambdaPaneEntry existing))
                    {
                        try
                        {
                            existing.TaskPane.Visible = true;
                            return existing.Control;
                        }
                        catch
                        {
                            _nativeSidePanes.Remove(hwnd);
                            ReleaseSidePaneEntry(existing, deletePane: false);
                        }
                    }

                    if (activeWindow != null && hwnd != 0)
                    {
                        dynamic pane = _ctpFactory.CreateCTP(LambdaPaneProgId, LambdaPaneTitle, (object)activeWindow);
                        if (pane != null)
                        {
                            bool committed = false;
                            OkoLambdaSidePaneHost host = null;
                            try
                            {
                                host = pane.ContentControl as OkoLambdaSidePaneHost;
                                if (host != null)
                                {
                                    host.AttachCommands(this);
                                    try { pane.DockPositionRestrict = (int)MsoCTPDockPositionRestrict.NoHorizontal; } catch { }
                                    try { pane.DockPosition = (int)MsoCTPDockPosition.Right; } catch { }
                                    try { pane.Width = DefaultLambdaPaneWidth; } catch { }
                                    pane.Visible = true;
                                    try { pane.Width = DefaultLambdaPaneWidth; } catch { }

                                    _nativeSidePanes[hwnd] = new NativeLambdaPaneEntry
                                    {
                                        WindowHwnd = hwnd,
                                        TaskPane = pane,
                                        Control = host
                                    };
                                    committed = true;
                                    return host;
                                }
                            }
                            finally
                            {
                                if (!committed)
                                {
                                    try { pane.Visible = false; } catch { }
                                    try { pane.Delete(); } catch { }
                                    if (host != null) { try { if (!host.IsDisposed) host.Dispose(); } catch { } }
                                    ComHelper.SafeRelease((object)pane);
                                }
                            }
                        }
                    }
                }
                catch { }
                finally
                {
                    ComHelper.SafeRelease((object)activeWindow);
                }
            }

            if (UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null)
            {
                return null;
            }

            if (_fallbackSidePaneForm == null || _fallbackSidePaneForm.IsDisposed)
            {
                _fallbackSidePaneForm = new OkoLambdaSidePaneFallbackForm(this);
            }
            if (!_fallbackSidePaneForm.Visible)
            {
                IWin32Window owner = GetExcelOwnerWindow();
                if (owner != null) _fallbackSidePaneForm.Show(owner);
                else _fallbackSidePaneForm.Show();
            }
            else
            {
                if (_fallbackSidePaneForm.WindowState == FormWindowState.Minimized)
                {
                    _fallbackSidePaneForm.WindowState = FormWindowState.Normal;
                }
                _fallbackSidePaneForm.BringToFront();
            }
            return _fallbackSidePaneForm.SidePaneControl;
        }

        private void PruneClosedWindowPanes()
        {
            if (_nativeSidePanes.Count == 0) return;
            var deadKeys = new List<long>();
            foreach (var kv in _nativeSidePanes)
            {
                if (kv.Key != 0 && !IsWindow(new IntPtr(kv.Key))) deadKeys.Add(kv.Key);
            }
            foreach (long key in deadKeys)
            {
                if (_nativeSidePanes.TryGetValue(key, out NativeLambdaPaneEntry entry))
                {
                    _nativeSidePanes.Remove(key);
                    ReleaseSidePaneEntry(entry, deletePane: false);
                }
            }
        }

        private static void ReleaseSidePaneEntry(NativeLambdaPaneEntry entry, bool deletePane)
        {
            if (entry == null) return;
            try { if (entry.TaskPane != null) entry.TaskPane.Visible = false; } catch { }
            if (deletePane)
            {
                try { if (entry.TaskPane != null) entry.TaskPane.Delete(); } catch { }
            }
            try { if (entry.Control != null && !entry.Control.IsDisposed) entry.Control.Dispose(); } catch { }
            ComHelper.SafeRelease((object)entry.TaskPane);
            entry.TaskPane = null;
            entry.Control = null;
        }

        private static long TryGetWindowHwnd(dynamic window)
        {
            if (window == null) return 0;
            try { return Convert.ToInt64(window.Hwnd); } catch { return 0; }
        }

        private IWin32Window GetExcelOwnerWindow()
        {
            try
            {
                long hwnd = Convert.ToInt64(_ctrl.App.Hwnd);
                if (hwnd != 0) return new ExcelOwnerWindow(new IntPtr(hwnd));
            }
            catch { }
            return null;
        }

        public string GetActiveSelectionFormulaReference()
        {
            try
            {
                if (!_ctrl.TryGetSelectedRange(out dynamic rng)) return string.Empty;
                var areaRefs = new List<string>();
                foreach (dynamic area in rng.Areas)
                {
                    string addr = Convert.ToString(area.Address[false, false]) ?? string.Empty;
                    if (!string.IsNullOrWhiteSpace(addr)) areaRefs.Add(addr);
                }
                return areaRefs.Count > 0 ? string.Join(",", areaRefs) : string.Empty;
            }
            catch
            {
                return string.Empty;
            }
        }

        public string InsertFunctionFromPanel(DefinedNameSpec spec, IList<string> argumentExpressions, bool interactive = true)
        {
            if (spec == null || string.IsNullOrWhiteSpace(spec.Name)) return "ERROR:No function selected";
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return "ERROR:No active workbook";

            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                if (interactive) UiPrompts.ShowWarning("OKO LAMBDA - Insert Function", "Select a worksheet cell first.");
                return "ERROR:No selected cell";
            }

            dynamic ws = null;
            dynamic targetCell = null;
            try
            {
                ws = rng.Worksheet;
                try
                {
                    if (Convert.ToBoolean(ws.ProtectContents))
                    {
                        if (interactive) UiPrompts.ShowWarning("OKO LAMBDA - Insert Function", "The active worksheet is protected. Unprotect it before inserting formulas.");
                        return "ERROR:Worksheet protected";
                    }
                }
                catch { }

                // Ensure the function (and its dependencies / required companion sheet) is installed in the active workbook
                var existing = SnapshotExistingWorkbookNames((object)wb);
                var catalog = GetEffectiveCatalog();
                var needed = DefinedNameCatalog.ResolveInstallOrder(new[] { spec.Name }, catalog);
                bool missingAny = needed.Any(n => !existing.ContainsKey(n.Name));
                bool needsSheetCopy = spec.RequiresCompanionSheet &&
                    !string.IsNullOrWhiteSpace(spec.TemplatePath) &&
                    File.Exists(spec.TemplatePath) &&
                    spec.RequiredCompanionSheets.Any(s => !WorkbookHasSheet(wb, s));

                if (missingAny || needsSheetCopy)
                {
                    string installStatus = QuickInstallSingleName(spec.Name, interactive: false);
                    if (!installStatus.StartsWith("OK", StringComparison.Ordinal))
                    {
                        if (interactive) UiPrompts.ShowError("OKO LAMBDA - Insert Function", "Could not install required name before inserting: " + installStatus);
                        return installStatus;
                    }
                }

                string formula = DefinedNameCatalog.BuildFunctionCallFormula(spec.Name, argumentExpressions, !spec.IsLambda);
                targetCell = rng.Cells[1, 1];
                try { targetCell.Formula2 = formula; }
                catch { targetCell.Formula = formula; }

                RefreshOpenFunctionPanels();
                _ctrl.InvalidateRibbon();
                return "OK|" + formula;
            }
            catch (COMException cex) when (cex.HResult == ExcelEditModeHResult)
            {
                if (interactive) UiPrompts.ShowWarning("OKO LAMBDA - Insert Function", "Excel is currently in cell edit mode. Press Enter or Esc in the formula bar, then click Insert Function again.");
                return "ERROR:Excel in edit mode";
            }
            catch (Exception ex)
            {
                if (interactive) UiPrompts.ShowError("OKO LAMBDA - Insert Function", "Could not insert formula: " + ex.Message);
                return "ERROR:" + ex.Message;
            }
            finally
            {
                ComHelper.SafeRelease((object)targetCell);
                ComHelper.SafeRelease((object)ws);
            }
        }

        public string QuickInstallSingleName(string name, bool interactive = true)
        {
            if (string.IsNullOrWhiteSpace(name)) return "ERROR:Empty name";
            dynamic wb = interactive ? GetActiveWorkbookOrWarn() : _ctrl.App?.ActiveWorkbook;
            if (wb == null) return "ERROR:No active workbook";

            var catalog = GetEffectiveCatalog();
            DefinedNameSpec target = catalog.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));
            if (target == null)
            {
                if (interactive) UiPrompts.ShowWarning("OKO LAMBDA", $"Name '{name}' was not found in the active OKO catalog.");
                return "ERROR:Name not found";
            }

            // If this pack function requires a companion sheet from its template workbook, install via ExecuteImportNames
            if (target.IsFromPack && target.RequiresCompanionSheet && !string.IsNullOrWhiteSpace(target.TemplatePath) && File.Exists(target.TemplatePath))
            {
                try
                {
                    WorkbookNameScanResult scan = WorkbookNameImporter.ScanOpenXmlFile(target.TemplatePath);
                    string res = ExecuteImportNames(wb, scan, new[] { target.Name }, copyCompanionSheets: true, saveStandaloneToLibrary: false, saveCategory: target.Category, interactive: interactive);
                    RefreshOpenFunctionPanels();
                    _ctrl.InvalidateRibbon();
                    return res;
                }
                catch (Exception ex)
                {
                    if (interactive) UiPrompts.ShowError("OKO LAMBDA", "Could not install pack function: " + ex.Message);
                    return "ERROR:" + ex.Message;
                }
            }

            var ordered = DefinedNameCatalog.ResolveInstallOrder(new[] { target.Name }, catalog);
            var existingMap = SnapshotExistingWorkbookNames((object)wb);
            var collisions = ordered.Where(s => existingMap.ContainsKey(s.Name)).Select(s => s.Name).ToList();

            if (interactive && collisions.Count > 0)
            {
                string detail = string.Join(Environment.NewLine, collisions.Select(c => $"  Update: {c}"));
                if (!UiPrompts.ShowPreviewConfirm(
                    "OKO LAMBDA - Confirm Name Update",
                    $"Installing {ordered.Count} name(s); {collisions.Count} already exist in the active workbook and will be updated:",
                    detail))
                {
                    return "CANCELLED";
                }
            }

            bool ok = InstallWithRollback(wb, ordered, existingMap);
            if (!ok) return "ERROR:Install failed";

            RefreshOpenFunctionPanels();
            _ctrl.InvalidateRibbon();
            if (interactive)
            {
                string depNote = ordered.Count > 1
                    ? $" (plus {ordered.Count - 1} required dependenc{(ordered.Count - 1 == 1 ? "y" : "ies")}: {string.Join(", ", ordered.Where(s => !string.Equals(s.Name, target.Name, StringComparison.OrdinalIgnoreCase)).Select(s => s.Name))})"
                    : string.Empty;
                UiPrompts.ShowInfo("OKO LAMBDA", $"Installed '{target.Name}'{depNote} into the active workbook.");
            }
            return $"OK|INSTALLED:{ordered.Count}";
        }

        public void RunInstallAllBuiltIn()
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            var ordered = DefinedNameCatalog.ResolveInstallOrder(DefinedNameCatalog.PickerNames.Select(s => s.Name));
            var existingMap = SnapshotExistingWorkbookNames((object)wb);
            var collisions = ordered.Where(s => existingMap.ContainsKey(s.Name)).Select(s => s.Name).ToList();
            if (collisions.Count > 0)
            {
                string detail = string.Join(Environment.NewLine, collisions.Select(c => $"  Update: {c}"));
                if (!UiPrompts.ShowPreviewConfirm(
                    "OKO LAMBDA - Install All Built-in Names",
                    $"Installing all {ordered.Count} built-in OKO names; {collisions.Count} already exist and will be updated:",
                    detail))
                {
                    return;
                }
            }

            if (InstallWithRollback(wb, ordered, existingMap))
            {
                RefreshOpenFunctionPanels();
                UiPrompts.ShowInfo("OKO LAMBDA", $"Installed all {ordered.Count} built-in OKO names into the active workbook.");
            }
        }

        public string ExecutePackAction(string tag, bool interactive = true)
        {
            if (string.IsNullOrWhiteSpace(tag)) return "ERROR:Empty pack action";
            string[] parts = tag.Split('|');
            if (parts.Length < 3) return "ERROR:Malformed pack action tag";

            string mode = parts[0];
            string packId = parts[1];
            string templateFile = parts[2];

            dynamic wb = interactive ? GetActiveWorkbookOrWarn() : _ctrl.App?.ActiveWorkbook;
            if (wb == null) return "ERROR:No active workbook";

            LoadedLambdaPackTemplate tpl = CreatePackStore().FindTemplate(packId, templateFile);
            if (tpl == null || tpl.Scan == null)
            {
                if (interactive) UiPrompts.ShowWarning("OKO LAMBDA - Extension Pack", $"Template '{templateFile}' could not be loaded from pack '{packId}'.");
                return "ERROR:Template not found";
            }

            bool copySheets = string.Equals(mode, "InstallTemplateWithSheet", StringComparison.OrdinalIgnoreCase);
            List<string> selectedNames = copySheets
                ? tpl.Specs.Select(s => s.Name).ToList()
                : tpl.Specs.Where(s => s.SupportsStandaloneMode).Select(s => s.Name).ToList();

            if (selectedNames.Count == 0)
            {
                if (interactive) UiPrompts.ShowWarning("OKO LAMBDA - Extension Pack", $"'{tpl.FileName}' does not contain standalone-only LAMBDAs; install with its companion sheet instead.");
                return "ERROR:No matching names";
            }

            string res = ExecuteImportNames(wb, tpl.Scan, selectedNames, copyCompanionSheets: copySheets, saveStandaloneToLibrary: false, saveCategory: tpl.Category, interactive: interactive);
            RefreshOpenFunctionPanels();
            _ctrl.InvalidateRibbon();
            return res;
        }

        public void RunInstallPackZip()
        {
            var res = UiPrompts.PromptInstallPackZip(CreatePackStore());
            if (string.IsNullOrEmpty(res.Message)) return;
            if (res.Success)
            {
                RefreshOpenFunctionPanels();
                _ctrl.InvalidateRibbon();
                UiPrompts.ShowInfo("OKO LAMBDA - Extension Pack", res.Message);
            }
            else
            {
                UiPrompts.ShowError("OKO LAMBDA - Extension Pack", res.Message);
            }
        }

        public void RunLinkPackFolder()
        {
            var res = UiPrompts.PromptLinkPackFolder(CreatePackStore());
            if (string.IsNullOrEmpty(res.Message)) return;
            if (res.Success)
            {
                RefreshOpenFunctionPanels();
                _ctrl.InvalidateRibbon();
                UiPrompts.ShowInfo("OKO LAMBDA - Extension Pack", res.Message);
            }
            else
            {
                UiPrompts.ShowError("OKO LAMBDA - Extension Pack", res.Message);
            }
        }

        public void RunManagePacks()
        {
            if (UiPrompts.PromptManageLambdaPacks(CreatePackStore()))
            {
                RefreshOpenFunctionPanels();
                _ctrl.InvalidateRibbon();
            }
        }

        public void RunManageLibrary()
        {
            if (UiPrompts.PromptManageLambdaLibrary(CreateCustomStore()))
            {
                RefreshOpenFunctionPanels();
                _ctrl.InvalidateRibbon();
            }
        }

        public string InstallPackFromZipDirect(string zipPath)
        {
            var res = CreatePackStore().InstallPackFromZip(zipPath);
            if (!res.Success) return "ERROR:" + res.Message;
            RefreshOpenFunctionPanels();
            _ctrl.InvalidateRibbon();
            return $"OK|PACK:{res.Pack.Record.PackId}|TEMPLATES:{res.Pack.Templates.Count}|NAMES:{res.Pack.TotalNameCount}|VERIFIED:{res.Pack.Record.HashVerified}";
        }

        public string LinkPackFolderDirect(string folderPath)
        {
            var res = CreatePackStore().LinkPackFolder(folderPath);
            if (!res.Success) return "ERROR:" + res.Message;
            RefreshOpenFunctionPanels();
            _ctrl.InvalidateRibbon();
            return $"OK|PACK:{res.Pack.Record.PackId}|TEMPLATES:{res.Pack.Templates.Count}|NAMES:{res.Pack.TotalNameCount}|VERIFIED:{res.Pack.Record.HashVerified}";
        }

        public void RunAddNames()
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            var pickerSpecs = GetEffectiveCatalog();
            var existingMap = SnapshotExistingWorkbookNames((object)wb);
            var existingSet = new HashSet<string>(existingMap.Keys, StringComparer.OrdinalIgnoreCase);
            List<string> chosen = UiPrompts.PromptNamePicker(pickerSpecs, existingSet);
            if (chosen == null || chosen.Count == 0) return;

            var ordered = DefinedNameCatalog.ResolveInstallOrder(chosen, pickerSpecs);
            var collisions = ordered.Where(s => existingMap.ContainsKey(s.Name)).Select(s => s.Name).ToList();

            if (collisions.Count > 0)
            {
                string detail = string.Join(Environment.NewLine, collisions.Select(c => $"  Update: {c}"));
                if (!UiPrompts.ShowPreviewConfirm(
                    "OKO LAMBDA - Confirm Name Updates",
                    $"Installing {ordered.Count} name(s); {collisions.Count} already exist in the active workbook and will be updated:",
                    detail))
                {
                    return;
                }
            }

            if (InstallWithRollback(wb, ordered, existingMap))
            {
                RefreshOpenFunctionPanels();
            }
        }

        public void RunImportNames() => RunAddNameFromWorkbook();

        public void RunAddNameFromWorkbook()
        {
            dynamic targetWb = GetActiveWorkbookOrWarn();
            if (targetWb == null) return;

            string activeFullName = string.Empty;
            try { activeFullName = Convert.ToString(targetWb.FullName) ?? string.Empty; } catch { }

            WorkbookNameScanResult activeScan = ScanActiveWorkbookLiveNames((object)targetWb);

            var openSources = new List<Tuple<string, string>>();
            try
            {
                foreach (dynamic wb in _ctrl.App.Workbooks)
                {
                    try
                    {
                        string full = Convert.ToString(wb.FullName) ?? string.Empty;
                        string name = Convert.ToString(wb.Name) ?? string.Empty;
                        if (string.IsNullOrWhiteSpace(full) || !File.Exists(full)) continue;
                        if (string.Equals(full, activeFullName, StringComparison.OrdinalIgnoreCase)) continue;
                        string ext = Path.GetExtension(full);
                        if (!string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase) &&
                            !string.Equals(ext, ".xlsm", StringComparison.OrdinalIgnoreCase)) continue;
                        openSources.Add(Tuple.Create(name, full));
                    }
                    catch { }
                }
            }
            catch { }

            ImportNamesChoice choice = UiPrompts.PromptAddNameFromWorkbook(activeScan, openSources);
            if (choice == null || choice.Cancelled || choice.Scan == null || choice.SelectedNames.Count == 0)
            {
                return;
            }

            if (choice.SourceIsActiveWorkbook || !choice.InstallIntoActiveWorkbook)
            {
                SaveSelectedScanNamesToLibrary(choice.Scan, choice.SelectedNames, choice.SaveCategory, interactive: true);
                RefreshOpenFunctionPanels();
                _ctrl.InvalidateRibbon();
                return;
            }

            ExecuteImportNames(
                targetWb,
                choice.Scan,
                choice.SelectedNames,
                choice.CopyCompanionSheets,
                choice.SaveStandaloneToLibrary,
                choice.SaveCategory,
                interactive: true);
            RefreshOpenFunctionPanels();
        }

        public string CaptureActiveWorkbookNamesToLibraryDirect(IList<string> selectedNames = null, string category = "Custom")
        {
            dynamic wb = _ctrl.App?.ActiveWorkbook;
            if (wb == null) return "ERROR:No active workbook";
            WorkbookNameScanResult scan = ScanActiveWorkbookLiveNames((object)wb);
            IList<string> chosen = (selectedNames != null && selectedNames.Count > 0)
                ? selectedNames
                : scan.Names.Select(n => n.Name).ToList();
            if (chosen.Count == 0) return "ERROR:No custom names found in active workbook";
            return SaveSelectedScanNamesToLibrary(scan, chosen, category, interactive: false);
        }

        private WorkbookNameScanResult ScanActiveWorkbookLiveNames(object wbObj)
        {
            dynamic wb = wbObj;
            string wbName = "Active Workbook";
            string wbFull = string.Empty;
            try { wbName = Convert.ToString(wb.Name) ?? wbName; } catch { }
            try { wbFull = Convert.ToString(wb.FullName) ?? string.Empty; } catch { }

            var scan = new WorkbookNameScanResult
            {
                SourcePath = wbFull,
                SourceDisplayName = wbName
            };

            try
            {
                foreach (dynamic ws in wb.Worksheets)
                {
                    string sName = Convert.ToString(ws.Name);
                    if (string.IsNullOrWhiteSpace(sName)) continue;
                    scan.SheetNames.Add(sName);
                    try
                    {
                        foreach (dynamic lo in ws.ListObjects)
                        {
                            string tName = Convert.ToString(lo.Name);
                            if (!string.IsNullOrWhiteSpace(tName))
                            {
                                scan.TableToSheetMap[tName] = sName;
                            }
                        }
                    }
                    catch { }
                }
            }
            catch { }

            var allNames = SnapshotAllNamesWithScope(wbObj);
            var rawSpecs = new List<ImportedDefinedNameSpec>();
            foreach (var entry in allNames)
            {
                if (!entry.IsWorkbookScope || !entry.Visible) continue;
                if (WorkbookNameImporter.IsSystemOrInternalName(entry.Name)) continue;
                if (DefinedNameCatalog.FindByName(entry.Name) != null) continue; // Exclude built-in OKO names

                string cleanFormula = WorkbookNameImporter.NormalizeImportedFormula(entry.RefersTo, scan.TableToSheetMap.Keys);
                if (string.IsNullOrWhiteSpace(cleanFormula) ||
                    cleanFormula.IndexOf("#REF!", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    cleanFormula.IndexOf("#NAME?", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    scan.SkippedCount++;
                    continue;
                }

                bool isLambda = cleanFormula.TrimStart('=').TrimStart().StartsWith("LAMBDA(", StringComparison.OrdinalIgnoreCase);
                rawSpecs.Add(new ImportedDefinedNameSpec
                {
                    Name = entry.Name,
                    Formula = cleanFormula,
                    Comment = entry.Comment ?? string.Empty,
                    IsLambda = isLambda
                });
            }

            WorkbookNameImporter.AnalyzeReferences(rawSpecs, scan.SheetNames, scan.TableToSheetMap);
            scan.Names = rawSpecs.OrderBy(n => n.Name, StringComparer.OrdinalIgnoreCase).ToList();
            return scan;
        }

        private string SaveSelectedScanNamesToLibrary(
            WorkbookNameScanResult scan,
            IList<string> selectedNames,
            string category,
            bool interactive)
        {
            var ordered = WorkbookNameImporter.ResolveImportOrder(selectedNames, scan.Names);
            if (ordered.Count == 0) return "ERROR:No valid names selected";

            var standalone = ordered.Where(s => !s.RequiresCompanionSheet).ToList();
            var sheetDependent = ordered.Where(s => s.RequiresCompanionSheet).Select(s => s.Name).ToList();

            if (standalone.Count == 0)
            {
                if (interactive)
                {
                    UiPrompts.ShowWarning(
                        "OKO LAMBDA - Add New Name from Workbook",
                        "Selected name(s) reference specific worksheets or Excel tables and cannot be saved as standalone library items. Use Extension Packs to share sheet-backed templates.");
                }
                return "ERROR:Selected names require companion sheets";
            }

            string cleanCat = string.IsNullOrWhiteSpace(category) ? "Custom" : category.Trim();
            var entries = standalone.Select(s => new CustomDefinedNameEntry
            {
                Name = s.Name,
                Category = cleanCat,
                Description = s.Comment,
                Formula = s.Formula,
                Dependencies = s.Dependencies ?? new string[0],
                SourceWorkbook = scan.SourceDisplayName
            }).ToList();

            int saved = CreateCustomStore().UpsertNames(entries);
            if (interactive)
            {
                var sb = new StringBuilder();
                sb.Append($"Saved {saved} name(s) from '{scan.SourceDisplayName}' into your OKO LAMBDA library under '{cleanCat}'.");
                if (sheetDependent.Count > 0)
                {
                    sb.Append($"\nSkipped {sheetDependent.Count} sheet/table-dependent name(s): {string.Join(", ", sheetDependent)}.");
                }
                UiPrompts.ShowInfo("OKO LAMBDA - Saved to Library", sb.ToString());
            }
            return $"OK|SAVED:{saved}|SKIPPED_SHEET:{sheetDependent.Count}";
        }

        public string ImportNamesFromFileDirect(string sourcePath, bool copyCompanionSheets, bool saveToLibrary, IList<string> selectedNames = null)
        {
            dynamic targetWb = _ctrl.App.ActiveWorkbook;
            if (targetWb == null) return "ERROR:No active workbook";
            WorkbookNameScanResult scan = WorkbookNameImporter.ScanOpenXmlFile(sourcePath);
            IList<string> namesToImport = (selectedNames != null && selectedNames.Count > 0)
                ? selectedNames
                : scan.Names.Select(n => n.Name).ToList();
            if (namesToImport.Count == 0) return "ERROR:No importable names found";
            return ExecuteImportNames(targetWb, scan, namesToImport, copyCompanionSheets, saveToLibrary, "Imported", interactive: false);
        }

        private string ExecuteImportNames(
            dynamic targetWb,
            WorkbookNameScanResult scan,
            IList<string> selectedNames,
            bool copyCompanionSheets,
            bool saveStandaloneToLibrary,
            string saveCategory,
            bool interactive)
        {
            var orderedImported = WorkbookNameImporter.ResolveImportOrder(selectedNames, scan.Names);
            if (orderedImported.Count == 0) return "ERROR:No valid names resolved";

            var existingMap = SnapshotExistingWorkbookNames(targetWb);
            var collisions = orderedImported.Where(s => existingMap.ContainsKey(s.Name)).Select(s => s.Name).ToList();

            if (interactive && collisions.Count > 0)
            {
                string detail = string.Join(Environment.NewLine, collisions.Select(c => $"  Update: {c}"));
                if (!UiPrompts.ShowPreviewConfirm(
                    "OKO - Confirm Imported Name Updates",
                    $"Importing {orderedImported.Count} name(s) from '{scan.SourceDisplayName}'; {collisions.Count} already exist and will be updated:",
                    detail))
                {
                    return "CANCELLED";
                }
            }

            // Determine companion sheets to copy if requested
            var sheetsToCopy = new List<string>();
            if (copyCompanionSheets)
            {
                sheetsToCopy.AddRange(WorkbookNameImporter.ResolveRequiredSheets(orderedImported));
                if (sheetsToCopy.Count == 0 && scan.SheetNames.Count == 1)
                {
                    sheetsToCopy.Add(scan.SheetNames[0]);
                }
            }

            dynamic previousActiveSheet = null;
            try { previousActiveSheet = targetWb.ActiveSheet; } catch { }

            var newlyCopiedSheets = new List<string>();
            var preservedSheets = new List<string>();

            if (sheetsToCopy.Count > 0 && !string.IsNullOrWhiteSpace(scan.SourcePath) && File.Exists(scan.SourcePath))
            {
                bool openedByUs = false;
                dynamic srcWb = FindAlreadyOpenWorkbook(scan.SourcePath);
                if (srcWb == null)
                {
                    srcWb = _ctrl.App.Workbooks.Open(scan.SourcePath, 0, true);
                    openedByUs = true;
                }

                try
                {
                    foreach (string sheetName in sheetsToCopy)
                    {
                        if (WorkbookHasSheet(targetWb, sheetName))
                        {
                            preservedSheets.Add(sheetName);
                            continue;
                        }
                        dynamic srcWs = TryGetWorksheet(srcWb, sheetName);
                        if (srcWs == null) continue;
                        srcWs.Copy(Type.Missing, targetWb.Worksheets[targetWb.Worksheets.Count]);
                        newlyCopiedSheets.Add(sheetName);
                    }
                }
                finally
                {
                    if (openedByUs && srcWb != null)
                    {
                        try { srcWb.Saved = true; srcWb.Close(false); } catch { }
                    }
                }
            }

            var definedSpecs = orderedImported.Select(s => new DefinedNameSpec
            {
                Name = s.Name,
                Category = "Imported",
                Description = string.IsNullOrWhiteSpace(s.Comment) ? $"Imported from {scan.SourceDisplayName}." : s.Comment,
                Formula = s.Formula,
                Dependencies = s.Dependencies ?? new string[0],
                IsImportedCustom = true,
                SourceWorkbook = scan.SourceDisplayName
            }).ToList();

            bool installed = InstallWithRollback(targetWb, definedSpecs, existingMap);
            if (!installed)
            {
                // Roll back any newly copied companion sheets if Defined Name installation failed
                foreach (string copiedName in newlyCopiedSheets)
                {
                    try
                    {
                        dynamic copiedWs = TryGetWorksheet(targetWb, copiedName);
                        if (copiedWs != null && Convert.ToInt32(targetWb.Worksheets.Count) > 1)
                        {
                            copiedWs.Delete();
                        }
                    }
                    catch { }
                }
                try { previousActiveSheet?.Activate(); } catch { }
                return "ERROR:Name installation failed and rolled back";
            }

            // Scrub any external workbook link prefix Excel may have injected during worksheet copy
            if (newlyCopiedSheets.Count > 0)
            {
                string srcFileName = Path.GetFileName(scan.SourcePath);
                foreach (string copiedName in newlyCopiedSheets)
                {
                    dynamic copiedWs = TryGetWorksheet(targetWb, copiedName);
                    if (copiedWs != null)
                    {
                        ScrubExternalLinkPrefixFromSheet(copiedWs, srcFileName);
                    }
                }
            }

            int savedToLibCount = 0;
            if (saveStandaloneToLibrary)
            {
                string libCategory = string.IsNullOrWhiteSpace(saveCategory) ? "Imported" : saveCategory.Trim();
                var standaloneEntries = orderedImported
                    .Where(s => !s.RequiresCompanionSheet)
                    .Select(s => new CustomDefinedNameEntry
                    {
                        Name = s.Name,
                        Category = libCategory,
                        Description = s.Comment,
                        Formula = s.Formula,
                        Dependencies = s.Dependencies ?? new string[0],
                        SourceWorkbook = scan.SourceDisplayName
                    })
                    .ToList();
                savedToLibCount = CreateCustomStore().UpsertNames(standaloneEntries);
            }

            try { previousActiveSheet?.Activate(); } catch { }

            if (interactive)
            {
                var msg = new StringBuilder();
                msg.Append($"Imported {orderedImported.Count} name(s) from '{scan.SourceDisplayName}'.");
                if (newlyCopiedSheets.Count > 0) msg.Append($"\nCopied explanatory sheet(s): {string.Join(", ", newlyCopiedSheets)}.");
                if (preservedSheets.Count > 0) msg.Append($"\nPreserved existing sheet(s): {string.Join(", ", preservedSheets)}.");
                if (savedToLibCount > 0) msg.Append($"\nSaved {savedToLibCount} standalone name(s) to your OKO Add Names library.");
                UiPrompts.ShowInfo("OKO - Import Names", msg.ToString());
            }

            return $"OK|NAMES:{orderedImported.Count}|COPIED:{string.Join(",", newlyCopiedSheets)}|SAVED:{savedToLibCount}";
        }

        private dynamic FindAlreadyOpenWorkbook(string fullPath)
        {
            try
            {
                foreach (dynamic wb in _ctrl.App.Workbooks)
                {
                    try
                    {
                        if (string.Equals(Convert.ToString(wb.FullName), fullPath, StringComparison.OrdinalIgnoreCase))
                        {
                            return wb;
                        }
                    }
                    catch { }
                }
            }
            catch { }
            return null;
        }

        private static bool WorkbookHasSheet(dynamic wb, string sheetName) => TryGetWorksheet(wb, sheetName) != null;

        private static dynamic TryGetWorksheet(dynamic wb, string sheetName)
        {
            try
            {
                foreach (dynamic ws in wb.Worksheets)
                {
                    if (string.Equals(Convert.ToString(ws.Name), sheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        return ws;
                    }
                }
            }
            catch { }
            return null;
        }

        private static void ScrubExternalLinkPrefixFromSheet(dynamic ws, string sourceFileName)
        {
            if (ws == null || string.IsNullOrWhiteSpace(sourceFileName)) return;
            string escapedFile = Regex.Escape(sourceFileName);
            var extPrefixRx = new Regex(
                @"'[^']*?" + escapedFile + @"'!|\[" + escapedFile + @"\]",
                RegexOptions.IgnoreCase | RegexOptions.Compiled);

            try
            {
                dynamic formulaCells = ws.UsedRange.SpecialCells(-4123); // xlCellTypeFormulas
                if (formulaCells == null) return;
                foreach (dynamic area in formulaCells.Areas)
                {
                    foreach (dynamic cell in area.Cells)
                    {
                        try
                        {
                            string f;
                            try { f = Convert.ToString(cell.Formula2) ?? Convert.ToString(cell.Formula) ?? string.Empty; }
                            catch { f = Convert.ToString(cell.Formula) ?? string.Empty; }
                            if (string.IsNullOrEmpty(f) || f.IndexOf(sourceFileName, StringComparison.OrdinalIgnoreCase) < 0) continue;
                            string cleaned = extPrefixRx.Replace(f, string.Empty);
                            if (!string.Equals(cleaned, f, StringComparison.Ordinal))
                            {
                                try { cell.Formula2 = cleaned; }
                                catch { cell.Formula = cleaned; }
                            }
                        }
                        catch { }
                    }
                }
            }
            catch { }
        }

        public void InstallSelectedNamesDirect(IList<string> names)
        {
            dynamic wb = _ctrl.App.ActiveWorkbook;
            var ordered = DefinedNameCatalog.ResolveInstallOrder(names);
            var existingMap = SnapshotExistingWorkbookNames(wb);
            InstallWithRollback(wb, ordered, existingMap);
        }

        private static bool InstallWithRollback(
            dynamic wb,
            List<DefinedNameSpec> ordered,
            Dictionary<string, Tuple<string, string, bool>> previousSnapshots)
        {
            try
            {
                var specs = ordered.ToDictionary(s => s.Name, StringComparer.OrdinalIgnoreCase);
                NameInstallationTransaction.Run(ordered.Select(s => s.Name), name =>
                {
                    DefinedNameSpec spec = specs[name];
                    dynamic added;
                    if (previousSnapshots.ContainsKey(name))
                    {
                        added = wb.Names.Item(name);
                        added.RefersTo = spec.Formula;
                    }
                    else added = wb.Names.Add(name, spec.Formula);
                    added.Comment = spec.Description;
                }, name =>
                {
                    if (previousSnapshots.TryGetValue(name, out var prev))
                    {
                        dynamic restored;
                        try { restored = wb.Names.Item(name); }
                        catch { restored = wb.Names.Add(name, prev.Item1); }
                        restored.RefersTo = prev.Item1;
                        restored.Comment = prev.Item2;
                        restored.Visible = prev.Item3;
                        if (!string.Equals(Convert.ToString(restored.RefersTo), prev.Item1, StringComparison.Ordinal) ||
                            !string.Equals(Convert.ToString(restored.Comment) ?? "", prev.Item2 ?? "", StringComparison.Ordinal) ||
                            Convert.ToBoolean(restored.Visible) != prev.Item3)
                            throw new InvalidOperationException("Definition or metadata differs after restoration.");
                    }
                    else
                    {
                        dynamic created = null;
                        try { created = wb.Names.Item(name); } catch { }
                        if (created != null) created.Delete();
                        dynamic remaining = null;
                        try { remaining = wb.Names.Item(name); } catch { }
                        if (remaining != null) throw new InvalidOperationException("New name still exists.");
                    }
                });
                return true;
            }
            catch (Exception ex)
            {
                UiPrompts.ShowError("OKO - Add Names Failed", ex.Message);
                return false;
            }
        }

        public void RunShowNames()
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            const string reportSheetName = "OKO_Defined_Names";
            dynamic reportWs = null;
            foreach (dynamic ws in wb.Worksheets)
            {
                if (string.Equals(Convert.ToString(ws.Name), reportSheetName, StringComparison.OrdinalIgnoreCase))
                {
                    reportWs = ws;
                    reportWs.Cells.Clear();
                    break;
                }
            }
            if (reportWs == null)
            {
                reportWs = wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count]);
                reportWs.Name = reportSheetName;
            }

            // Exact 8 columns: Name, Value, Refers To, Scope, Comment, Installation Status, Usage Status, Used By
            string[] headers =
            {
                "Name", "Value", "Refers To", "Scope", "Comment",
                "Installation Status", "Usage Status", "Used By"
            };

            List<Tuple<string, string>> surfaceFormulas = CollectAllWorkbookSurfaceFormulas((object)wb);
            var allNameRefers = SnapshotAllNamesWithScope((object)wb, includeValuePreview: true);
            var usageIndex = BuildIdentifierUsageIndex(surfaceFormulas, allNameRefers);

            int nameCount = allNameRefers.Count;
            object[,] rows = new object[nameCount + 1, 8];
            for (int c = 0; c < headers.Length; c++)
            {
                rows[0, c] = headers[c];
            }

            var customNames = new HashSet<string>(CreateCustomStore().LoadAll().Select(c => c.Name), StringComparer.OrdinalIgnoreCase);
            var packNames = new HashSet<string>(CreatePackStore().LoadAllPackDefinedNameSpecs().Select(p => p.Name), StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < nameCount; i++)
            {
                var entry = allNameRefers[i];
                string rawName = entry.Name;
                int bang = rawName.LastIndexOf('!');
                string lookupIdent = bang >= 0 ? rawName.Substring(bang + 1) : rawName;
                string displayRefers = FormulaTransformer.StripXlfnPrefixesForDisplay(entry.RefersTo);

                string installStatus = DefinedNameCatalog.IsLibraryNameOrLegacyAlias(lookupIdent)
                    ? (entry.IsWorkbookScope ? "Installed (OKO library)" : "Sheet-local (OKO name)")
                    : packNames.Contains(lookupIdent)
                        ? (entry.IsWorkbookScope ? "Installed (Extension pack)" : "Sheet-local (Extension pack)")
                        : customNames.Contains(lookupIdent)
                            ? (entry.IsWorkbookScope ? "Installed (Saved library)" : "Sheet-local (Saved name)")
                            : "Custom / Workbook";
                if (entry.RefersTo.IndexOf("#REF!", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    entry.RefersTo.IndexOf("#NAME?", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    installStatus = "Invalid / Broken reference";
                }

                var usedBy = LookupIndexedUsageLocations(lookupIdent, rawName, usageIndex, MaxUsageLocationsPerName);
                string usageStatus = usedBy.Count > 0 ? $"In use ({usedBy.Count}{(usedBy.Count >= MaxUsageLocationsPerName ? "+" : "")})" : "Unused (inspected surfaces)";
                string usedByText = usedBy.Count > 0 ? string.Join("; ", usedBy) : string.Empty;

                int rIdx = i + 1;
                rows[rIdx, 0] = rawName;
                rows[rIdx, 1] = entry.ValuePreview;
                rows[rIdx, 2] = displayRefers;
                rows[rIdx, 3] = entry.Scope;
                rows[rIdx, 4] = entry.Comment;
                rows[rIdx, 5] = installStatus;
                rows[rIdx, 6] = usageStatus;
                rows[rIdx, 7] = usedByText;
            }

            bool origUpdating = true;
            bool hasUpdating = false;
            try
            {
                origUpdating = Convert.ToBoolean(_ctrl.App.ScreenUpdating);
                hasUpdating = true;
                _ctrl.App.ScreenUpdating = false;
            }
            catch { }

            try
            {
                bool bulkWritten = false;
                try
                {
                    dynamic destRange = reportWs.Range[reportWs.Cells[1, 1], reportWs.Cells[nameCount + 1, 8]];
                    destRange.NumberFormat = "@";
                    destRange.Value2 = rows;
                    bulkWritten = true;
                }
                catch { }

                if (!bulkWritten)
                {
                    for (int r = 0; r <= nameCount; r++)
                    {
                        for (int c = 0; c < 8; c++)
                        {
                            reportWs.Cells[r + 1, c + 1].NumberFormat = "@";
                            reportWs.Cells[r + 1, c + 1].Value2 = rows[r, c];
                        }
                    }
                }
                reportWs.Range["A1:H1"].Font.Bold = true;
                try { reportWs.Columns["A:H"].AutoFit(); } catch { }
                reportWs.Activate();
            }
            finally
            {
                if (hasUpdating) { try { _ctrl.App.ScreenUpdating = origUpdating; } catch { } }
            }
        }

        public void RunRemoveNames()
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            var customNames = new HashSet<string>(CreateCustomStore().LoadAll().Select(c => c.Name), StringComparer.OrdinalIgnoreCase);
            var packNames = new HashSet<string>(CreatePackStore().LoadAllPackDefinedNameSpecs().Select(p => p.Name), StringComparer.OrdinalIgnoreCase);
            var allNames = SnapshotAllNamesWithScope((object)wb);
            var installedWorkbookNames = allNames
                .Where(e => e.IsWorkbookScope && (DefinedNameCatalog.IsLibraryNameOrLegacyAlias(e.Name) || customNames.Contains(e.Name) || packNames.Contains(e.Name)))
                .ToList();

            if (installedWorkbookNames.Count == 0)
            {
                UiPrompts.ShowInfo("OKO - Remove Names", "No approved OKO library workbook names are installed.");
                return;
            }

            var inUse = ComputeInUseWorkbookNames((object)wb, installedWorkbookNames.Select(e => e.Name));
            var removable = installedWorkbookNames
                .Select(e => e.Name)
                .Where(n => !inUse.Contains(n))
                .OrderBy(n => n)
                .ToList();

            if (removable.Count == 0)
            {
                UiPrompts.ShowInfo("OKO - Remove Names",
                    $"All {installedWorkbookNames.Count} installed OKO library name(s) are referenced on inspected surfaces and were kept.");
                return;
            }

            string desc = $"Select unused OKO library names to remove ({inUse.Count} in-use name(s) protected).\n" +
                          "Note: Power Query text, VBA strings, external workbooks, and typed notes are not scanned.";
            // Select NONE by default!
            var selectedToRemove = UiPrompts.PromptSimpleMultiSelect("OKO - Remove Unused Library Names", desc, removable, preselectAll: false);
            if (selectedToRemove == null || selectedToRemove.Count == 0) return;

            // Refresh usage checks immediately before deletion
            var refreshedInUse = ComputeInUseWorkbookNames((object)wb, selectedToRemove);
            var safeToDelete = selectedToRemove.Where(n => !refreshedInUse.Contains(n)).ToList();
            if (safeToDelete.Count == 0)
            {
                UiPrompts.ShowWarning("OKO - Remove Names", "All selected names are currently referenced; nothing was removed.");
                return;
            }

            // Journal definitions for rollback before deleting
            var snapshots = SnapshotExistingWorkbookNames((object)wb);
            var deleted = new List<string>();
            try
            {
                foreach (string nm in safeToDelete)
                {
                    wb.Names.Item(nm).Delete();
                    deleted.Add(nm);
                }
                UiPrompts.ShowInfo("OKO - Remove Names",
                    $"Removed {deleted.Count} unused library name(s). Kept {inUse.Count + (selectedToRemove.Count - safeToDelete.Count)} in-use name(s).");
            }
            catch (Exception ex)
            {
                // Roll back deleted names in reverse order
                for (int i = deleted.Count - 1; i >= 0; i--)
                {
                    string nm = deleted[i];
                    if (snapshots.TryGetValue(nm, out var prev))
                    {
                        try
                        {
                            dynamic restored = wb.Names.Add(nm, prev.Item1);
                            restored.Comment = prev.Item2;
                            restored.Visible = prev.Item3;
                        }
                        catch { }
                    }
                }
                UiPrompts.ShowError("OKO - Remove Names Rolled Back", "Deletion failed and removed names were restored: " + ex.Message);
            }
        }

        public void RunRemoveOKO()
        {
            dynamic wb = GetActiveWorkbookOrWarn();
            if (wb == null) return;

            var allNames = SnapshotAllNamesWithScope((object)wb);
            var prefixedNames = allNames
                .Where(e => e.IsWorkbookScope && FormulaTransformer.HasRemovableOkoPrefix(e.Name))
                .Select(e => e.Name)
                .OrderBy(n => n)
                .ToList();

            if (prefixedNames.Count == 0)
            {
                UiPrompts.ShowInfo("OKO - Remove \"OKO\"", "No workbook-scoped OKO_ (or legacy Okely_) prefixed names were found.");
                return;
            }

            List<string> chosen = UiPrompts.PromptSimpleMultiSelect(
                "OKO - Remove \"OKO\" Prefix",
                "Select workbook-scoped names whose leading 'OKO_' (or legacy 'Okely_') prefix should be removed:",
                prefixedNames,
                preselectAll: false);
            if (chosen == null || chosen.Count == 0) return;

            List<RenameProposal> proposals = FormulaTransformer.ProposeStripOkoPrefix(chosen, allNames.Select(e => e.Name));
            var blocked = proposals.Where(p => p.HasCollision).ToList();
            if (blocked.Count > 0)
            {
                string reasons = string.Join(Environment.NewLine, blocked.Select(b => $"  {b.OldName} -> {b.ProposedName}: {b.CollisionReason}"));
                UiPrompts.ShowError("OKO - Rename Collision Blocked",
                    "Prefix removal was blocked due to naming collisions:" + Environment.NewLine + reasons);
                return;
            }

            string preview = string.Join(Environment.NewLine, proposals.Select(p => $"  {p.OldName}  -->  {p.ProposedName}"));
            if (!UiPrompts.ShowPreviewConfirm("OKO - Confirm Prefix Removal",
                $"Rename {proposals.Count} workbook name(s) using Excel's native name-renaming operation?\n" +
                "Note: Power Query text, VBA strings, and external workbook references require separate review.", preview))
            {
                return;
            }

            // Rename via Excel's native nm.Name assignment (updates normal workbook references without touching string literals)
            // and roll back partial renames in reverse order on failure.
            var completedRenames = new List<RenameProposal>();
            try
            {
                foreach (var p in proposals)
                {
                    dynamic nmObj = wb.Names.Item(p.OldName);
                    nmObj.Name = p.ProposedName;
                    completedRenames.Add(p);
                }
            }
            catch (Exception ex)
            {
                for (int i = completedRenames.Count - 1; i >= 0; i--)
                {
                    var done = completedRenames[i];
                    try
                    {
                        wb.Names.Item(done.ProposedName).Name = done.OldName;
                    }
                    catch { }
                }
                UiPrompts.ShowError("OKO - Prefix Removal Rolled Back", "Operation failed and partial renames were rolled back: " + ex.Message);
            }
        }

        public void RunEmbedNames()
        {
            if (!_ctrl.TryGetSelectedRange(out dynamic rng))
            {
                UiPrompts.ShowWarning("OKO - Embed Names", "Select formula cells to embed.");
                return;
            }

            dynamic ws = rng.Worksheet;
            try
            {
                if (Convert.ToBoolean(ws.ProtectContents))
                {
                    UiPrompts.ShowWarning("OKO - Embed Names", "The active worksheet is protected. Unprotect it before embedding formulas.");
                    return;
                }
            }
            catch { }

            dynamic wb = ws.Parent;
            string activeSheetName = Convert.ToString(ws.Name);

            // Build effective name map (sheet-local overrides workbook-scoped)
            var customNames = new HashSet<string>(CreateCustomStore().LoadAll().Select(c => c.Name), StringComparer.OrdinalIgnoreCase);
            var packNames = new HashSet<string>(CreatePackStore().LoadAllPackDefinedNameSpecs().Select(p => p.Name), StringComparer.OrdinalIgnoreCase);
            var effectiveNameFormulas = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var allNames = SnapshotAllNamesWithScope((object)wb);
            foreach (var entry in allNames.Where(e => e.IsWorkbookScope))
            {
                if (DefinedNameCatalog.IsLibraryNameOrLegacyAlias(entry.Name) ||
                    DefinedNameCatalog.IsLibraryNameOrLegacyAlias("OKO_" + entry.Name) ||
                    customNames.Contains(entry.Name) ||
                    customNames.Contains("OKO_" + entry.Name) ||
                    packNames.Contains(entry.Name) ||
                    packNames.Contains("OKO_" + entry.Name))
                {
                    effectiveNameFormulas[entry.Name] = entry.RefersTo;
                }
            }
            foreach (var entry in allNames.Where(e => !e.IsWorkbookScope && string.Equals(e.SheetName, activeSheetName, StringComparison.OrdinalIgnoreCase)))
            {
                int bang = entry.Name.LastIndexOf('!');
                string local = bang >= 0 ? entry.Name.Substring(bang + 1) : entry.Name;
                if (DefinedNameCatalog.IsLibraryNameOrLegacyAlias(local) ||
                    DefinedNameCatalog.IsLibraryNameOrLegacyAlias("OKO_" + local) ||
                    customNames.Contains(local) ||
                    customNames.Contains("OKO_" + local) ||
                    packNames.Contains(local) ||
                    packNames.Contains("OKO_" + local))
                {
                    effectiveNameFormulas[local] = entry.RefersTo;
                }
            }

            var conversions = new List<Tuple<object, string, InlineFormulaResult>>();
            var skippedReasons = new List<string>();
            var preview = new StringBuilder();

            foreach (dynamic rawArea in rng.Areas)
            {
                dynamic area = rawArea;
                try
                {
                    if (Convert.ToInt64(rawArea.CountLarge) > 10000)
                    {
                        area = _ctrl.App.Intersect(rawArea, ws.UsedRange);
                        if (area == null) continue;
                    }
                }
                catch { }
                foreach (dynamic cell in area.Cells)
                {
                    string addr = Convert.ToString(cell.Address[false, false]);
                    if (!(bool)cell.HasFormula) continue;

                    bool isArray = false;
                    bool isSpill = false;
                    try { isArray = Convert.ToBoolean(cell.HasArray); } catch { }
                    try { isSpill = Convert.ToBoolean(cell.HasSpill); } catch { }
                    if (isArray || isSpill)
                    {
                        skippedReasons.Add($"{addr}: Array or dynamic spill formula skipped.");
                        continue;
                    }

                    string origFormula;
                    try { origFormula = Convert.ToString(cell.Formula2) ?? Convert.ToString(cell.Formula) ?? string.Empty; }
                    catch { origFormula = Convert.ToString(cell.Formula) ?? string.Empty; }

                    var res = FormulaTransformer.TryInlineLibraryCalls(origFormula, effectiveNameFormulas, FormulaTransformer.DefaultMaxInlinePasses);
                    if (res.Success)
                    {
                        conversions.Add(new Tuple<object, string, InlineFormulaResult>((object)cell, addr, res));
                        preview.AppendLine($"{addr}: {origFormula}");
                        preview.AppendLine($"   --> {res.InlinedFormula}");
                    }
                    else
                    {
                        skippedReasons.Add($"{addr}: {res.Reason}");
                    }
                }
            }

            if (conversions.Count == 0)
            {
                UiPrompts.ShowInfo("OKO - Embed Names",
                    "No eligible library formula calls were found in the selection." +
                    (skippedReasons.Count > 0 ? "\n" + string.Join("\n", skippedReasons.Take(10)) : ""));
                return;
            }

            string summary = $"Embed standalone formulas in {conversions.Count} cell(s) ({skippedReasons.Count} skipped).\n" +
                             "Original and proposed formulas will be recorded in visible sheet 'OKO_Embedded_Backup'.";
            if (!UiPrompts.ShowPreviewConfirm("OKO - Preview Embed Names", summary, preview.ToString()))
            {
                return;
            }

            dynamic backupWs = GetOrCreateEmbedBackupSheet(wb);
            int startLogRow = Convert.ToInt32(backupWs.Cells[backupWs.Rows.Count, 1].End(-4162).Row) + 1;
            string stamp = TimeService.FormatLocalTimestamp(TimeService.NowUtc, _ctrl.ActiveTimeZone);

            int failedWrites = 0;
            bool origUpdating = true;
            bool hasUpdating = false;
            bool origEvents = true;
            bool hasEvents = false;
            object origCalc = null;
            bool hasCalc = false;
            try { origUpdating = Convert.ToBoolean(_ctrl.App.ScreenUpdating); _ctrl.App.ScreenUpdating = false; hasUpdating = true; } catch { }
            try { origEvents = Convert.ToBoolean(_ctrl.App.EnableEvents); _ctrl.App.EnableEvents = false; hasEvents = true; } catch { }
            try { origCalc = _ctrl.App.Calculation; _ctrl.App.Calculation = -4135; hasCalc = true; } catch { }

            try
            {
                // Bulk-write backup sheet BEFORE mutating any formula cells
                object[,] logBlock = new object[conversions.Count, 5];
                for (int idx = 0; idx < conversions.Count; idx++)
                {
                    var conv = conversions[idx];
                    logBlock[idx, 0] = stamp;
                    logBlock[idx, 1] = activeSheetName;
                    logBlock[idx, 2] = conv.Item2;
                    logBlock[idx, 3] = conv.Item3.OriginalFormula;
                    logBlock[idx, 4] = conv.Item3.InlinedFormula;
                }
                bool bulkLogged = false;
                try
                {
                    dynamic dest = backupWs.Range[backupWs.Cells[startLogRow, 1], backupWs.Cells[startLogRow + conversions.Count - 1, 5]];
                    dest.NumberFormat = "@";
                    dest.Value2 = logBlock;
                    bulkLogged = true;
                }
                catch { }
                if (!bulkLogged)
                {
                    for (int idx = 0; idx < conversions.Count; idx++)
                    {
                        for (int c = 0; c < 5; c++)
                        {
                            backupWs.Cells[startLogRow + idx, c + 1].NumberFormat = "@";
                            backupWs.Cells[startLogRow + idx, c + 1].Value2 = logBlock[idx, c];
                        }
                    }
                }

                for (int idx = 0; idx < conversions.Count; idx++)
                {
                    var conv = conversions[idx];
                    int logRow = startLogRow + idx;
                    dynamic targetCell = conv.Item1;
                    try
                    {
                        string actual;
                        try
                        {
                            targetCell.Formula2 = conv.Item3.InlinedFormula;
                            actual = Convert.ToString(targetCell.Formula2) ?? string.Empty;
                        }
                        catch
                        {
                            // Office 2019 fallback (Formula2 was introduced in Excel 365)
                            targetCell.Formula = conv.Item3.InlinedFormula;
                            actual = Convert.ToString(targetCell.Formula) ?? string.Empty;
                        }
                        if (string.IsNullOrEmpty(actual) || !actual.StartsWith("=", StringComparison.Ordinal))
                        {
                            throw new InvalidOperationException("Embedded formula verification failed.");
                        }
                    }
                    catch (Exception ex)
                    {
                        failedWrites++;
                        try
                        {
                            targetCell.Formula2 = conv.Item3.OriginalFormula;
                            backupWs.Cells[logRow, 6].Value2 = "FAILED & RESTORED: " + ex.Message;
                        }
                        catch
                        {
                            try { targetCell.Formula = conv.Item3.OriginalFormula; } catch { }
                            backupWs.Cells[logRow, 6].Value2 = "FAILED: " + ex.Message;
                        }
                    }
                }
            }
            finally
            {
                if (hasCalc) { try { _ctrl.App.Calculation = origCalc; } catch { } }
                if (hasEvents) { try { _ctrl.App.EnableEvents = origEvents; } catch { } }
                if (hasUpdating) { try { _ctrl.App.ScreenUpdating = origUpdating; } catch { } }
            }

            if (failedWrites > 0)
            {
                UiPrompts.ShowWarning("OKO - Embed Names",
                    $"Embedded {conversions.Count - failedWrites} cell(s); {failedWrites} failed and were restored (see 'OKO_Embedded_Backup').");
            }
        }

        private static dynamic GetOrCreateEmbedBackupSheet(dynamic wb)
        {
            const string name = "OKO_Embedded_Backup";
            foreach (dynamic ws in wb.Worksheets)
            {
                if (string.Equals(Convert.ToString(ws.Name), name, StringComparison.OrdinalIgnoreCase))
                {
                    return ws;
                }
            }
            dynamic created = wb.Worksheets.Add(Type.Missing, wb.Worksheets[wb.Worksheets.Count]);
            created.Name = name;
            created.Cells[1, 1].Value2 = "Timestamp";
            created.Cells[1, 2].Value2 = "Sheet";
            created.Cells[1, 3].Value2 = "Address";
            created.Cells[1, 4].Value2 = "OriginalFormula";
            created.Cells[1, 5].Value2 = "ProposedFormula";
            created.Cells[1, 6].Value2 = "Status";
            created.Range["A1:F1"].Font.Bold = true;
            return created;
        }

        private sealed class NameScopeEntry
        {
            public string Name { get; set; }
            public string RefersTo { get; set; }
            public string ValuePreview { get; set; }
            public string Scope { get; set; }
            public string SheetName { get; set; }
            public bool IsWorkbookScope { get; set; }
            public string Comment { get; set; }
            public bool Visible { get; set; }
        }

        private static List<NameScopeEntry> SnapshotAllNamesWithScope(object wbObj, bool includeValuePreview = false)
        {
            dynamic wb = wbObj;
            string wbName = Convert.ToString(wb.Name) ?? string.Empty;
            var list = new List<NameScopeEntry>();
            foreach (dynamic nm in wb.Names)
            {
                try
                {
                    string name = Convert.ToString(nm.Name) ?? "(unnamed)";
                    string refers = string.Empty;
                    try { refers = Convert.ToString(nm.RefersTo) ?? string.Empty; } catch { refers = "(unreadable)"; }
                    string valPreview = string.Empty;
                    if (includeValuePreview)
                    {
                        try { valPreview = ReadNameValuePreview(wb, nm); } catch { valPreview = "[Value unavailable]"; }
                    }
                    string comment = string.Empty;
                    try { comment = Convert.ToString(nm.Comment) ?? string.Empty; } catch { }
                    bool visible = true;
                    try { visible = Convert.ToBoolean(nm.Visible); } catch { }

                    bool isWb = true;
                    string sheetName = string.Empty;
                    string scope = "Workbook";
                    try
                    {
                        int separator = name.LastIndexOf('!');
                        if (separator >= 0)
                        {
                            isWb = false;
                            sheetName = name.Substring(0, separator).Trim('\'').Replace("''", "'");
                            scope = "Sheet: " + sheetName;
                        }
                    }
                    catch { }

                    list.Add(new NameScopeEntry
                    {
                        Name = name,
                        RefersTo = refers,
                        ValuePreview = valPreview,
                        Scope = scope,
                        SheetName = sheetName,
                        IsWorkbookScope = isWb,
                        Comment = comment,
                        Visible = visible
                    });
                }
                catch { }
            }
            return list;
        }

        internal static bool IsSafePureConstantOrArithmeticFormula(string rawFormula)
        {
            if (string.IsNullOrWhiteSpace(rawFormula)) return false;
            string body = rawFormula.Trim();
            if (body.StartsWith("=", StringComparison.Ordinal)) body = body.Substring(1).Trim();
            if (body.Length == 0 || body.Length > 256) return false;

            // Allow pure quoted string literal ("...") with no function calls or operators
            if (body.Length >= 2 && body[0] == '"' && body[body.Length - 1] == '"')
            {
                for (int i = 1; i < body.Length - 1; i++)
                {
                    if (body[i] == '"')
                    {
                        if (i + 1 < body.Length - 1 && body[i + 1] == '"') { i++; continue; }
                        return false;
                    }
                }
                return true;
            }

            // Allow boolean literals TRUE / FALSE
            if (string.Equals(body, "TRUE", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(body, "FALSE", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            // Allow ONLY numeric constants and pure arithmetic (+ - * / ^ ( ) . % E/e scientific notation) —
            // strictly blocking ALL function calls (WEBSERVICE, RTD, EXEC, CALL, REGISTER, HYPERLINK, UDFs) and external refs.
            bool hasDigit = false;
            for (int i = 0; i < body.Length; i++)
            {
                char c = body[i];
                if (c >= '0' && c <= '9') { hasDigit = true; continue; }
                if (c == ' ' || c == '\t' || c == '+' || c == '-' || c == '*' || c == '/' || c == '^' || c == '(' || c == ')' || c == '.' || c == '%')
                    continue;
                if ((c == 'e' || c == 'E') && i > 0 && body[i - 1] >= '0' && body[i - 1] <= '9')
                    continue;
                return false;
            }
            return hasDigit;
        }

        private static string ReadNameValuePreview(dynamic wb, dynamic name)
        {
            string rawRefers = Convert.ToString(name.RefersTo) ?? string.Empty;
            string formula = FormulaTransformer.StripXlfnPrefixesForDisplay(rawRefers);
            if (formula.TrimStart('=').TrimStart().StartsWith("LAMBDA(", StringComparison.OrdinalIgnoreCase)) return "[LAMBDA function]";
            object value;
            try { value = name.RefersToRange.Value2; }
            catch
            {
                // Never pass arbitrary/untrusted formulas (WEBSERVICE, RTD, XLM EXEC/CALL, UDFs) to sheet.Evaluate!
                if (!IsSafePureConstantOrArithmeticFormula(rawRefers))
                {
                    return "[Formula — not evaluated]";
                }
                int wsCount = 0;
                try { wsCount = Convert.ToInt32(wb.Worksheets.Count); } catch { }
                if (wsCount <= 0) return "[Formula — not evaluated]";

                string rawName = Convert.ToString(name.Name) ?? string.Empty;
                int separator = rawName.LastIndexOf('!');
                dynamic sheet = separator < 0 ? wb.Worksheets[1]
                    : wb.Worksheets[rawName.Substring(0, separator).Trim('\'').Replace("''", "'")];
                value = sheet.Evaluate(rawRefers);
            }
            if (value is Array array) return "[Array " + array.GetLength(0) + " x " + (array.Rank > 1 ? array.GetLength(1) : 1) + "]";
            if (value == null) return "[Blank]";
            string result = Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture);
            return result.Length <= 1000 ? result : result.Substring(0, 997) + "...";
        }

        private static Dictionary<string, Tuple<string, string, bool>> SnapshotExistingWorkbookNames(object wbObj)
        {
            var dict = new Dictionary<string, Tuple<string, string, bool>>(StringComparer.OrdinalIgnoreCase);
            foreach (var entry in SnapshotAllNamesWithScope(wbObj))
            {
                if (entry.IsWorkbookScope)
                {
                    dict[entry.Name] = Tuple.Create(entry.RefersTo, entry.Comment, entry.Visible);
                }
            }
            return dict;
        }

        /// <summary>
        /// Scans all inspected workbook surfaces: worksheet UsedRange formulas, conditional formatting formulas,
        /// data-validation formulas, and chart series formulas on both worksheets and chart sheets.
        /// </summary>
        private static List<Tuple<string, string>> CollectAllWorkbookSurfaceFormulas(object wbObj)
        {
            dynamic wb = wbObj;
            var results = new List<Tuple<string, string>>(); // (location, formula)

            foreach (dynamic ws in wb.Worksheets)
            {
                string wsName = Convert.ToString(ws.Name);

                // 1. Worksheet formula cells in UsedRange (bulk 2D array read per SpecialCells area!)
                try
                {
                    dynamic formulaCells = ws.UsedRange.SpecialCells(-4123); // xlCellTypeFormulas
                    if (formulaCells != null)
                    {
                        foreach (dynamic area in formulaCells.Areas)
                        {
                            try
                            {
                                int baseRow = Convert.ToInt32(area.Row);
                                int baseCol = Convert.ToInt32(area.Column);
                                object raw = area.Formula;
                                if (raw is object[,] arr)
                                {
                                    int rLo = arr.GetLowerBound(0);
                                    int rHi = arr.GetUpperBound(0);
                                    int cLo = arr.GetLowerBound(1);
                                    int cHi = arr.GetUpperBound(1);
                                    for (int r = rLo; r <= rHi; r++)
                                    {
                                        int exRow = baseRow + (r - rLo);
                                        for (int c = cLo; c <= cHi; c++)
                                        {
                                            if (arr[r, c] is string f && f.Length > 0 && f[0] == '=')
                                            {
                                                int exCol = baseCol + (c - cLo);
                                                results.Add(Tuple.Create($"{wsName}!{OKO.Core.Excel.Audit.ExcelFormulaReferenceParser.FormatCellAddress(exRow, exCol)}", f));
                                            }
                                        }
                                    }
                                }
                                else if (raw is string singleF && singleF.Length > 0)
                                {
                                    results.Add(Tuple.Create($"{wsName}!{OKO.Core.Excel.Audit.ExcelFormulaReferenceParser.FormatCellAddress(baseRow, baseCol)}", singleF));
                                }
                            }
                            catch
                            {
                                foreach (dynamic cell in area.Cells)
                                {
                                    try
                                    {
                                        string f = Convert.ToString(cell.Formula);
                                        if (!string.IsNullOrEmpty(f))
                                        {
                                            results.Add(Tuple.Create($"{wsName}!{cell.Address[false, false]}", f));
                                        }
                                    }
                                    catch { }
                                }
                            }
                        }
                    }
                }
                catch { }

                // 2. Conditional formatting formulas
                try
                {
                    int fcCount = Convert.ToInt32(ws.Cells.FormatConditions.Count);
                    for (int i = 1; i <= fcCount; i++)
                    {
                        try
                        {
                            dynamic fc = ws.Cells.FormatConditions[i];
                            string f1 = Convert.ToString(fc.Formula1);
                            if (!string.IsNullOrEmpty(f1) && f1.StartsWith("=", StringComparison.Ordinal))
                                results.Add(Tuple.Create($"{wsName} [CF#{i}]", f1));
                            string f2 = Convert.ToString(fc.Formula2);
                            if (!string.IsNullOrEmpty(f2) && f2.StartsWith("=", StringComparison.Ordinal))
                                results.Add(Tuple.Create($"{wsName} [CF#{i}]", f2));
                        }
                        catch { }
                    }
                }
                catch { }

                // 3. Data-validation formulas
                try
                {
                    dynamic dvCells = ws.UsedRange.SpecialCells(-4174); // xlCellTypeAllValidation
                    if (dvCells != null)
                    {
                        foreach (dynamic cell in dvCells.Cells)
                        {
                            try
                            {
                                string f1 = Convert.ToString(cell.Validation.Formula1);
                                if (!string.IsNullOrEmpty(f1) && f1.StartsWith("=", StringComparison.Ordinal))
                                    results.Add(Tuple.Create($"{wsName}!{cell.Address[false, false]} [DV]", f1));
                                string f2 = Convert.ToString(cell.Validation.Formula2);
                                if (!string.IsNullOrEmpty(f2) && f2.StartsWith("=", StringComparison.Ordinal))
                                    results.Add(Tuple.Create($"{wsName}!{cell.Address[false, false]} [DV]", f2));
                            }
                            catch { }
                        }
                    }
                }
                catch { }

                // 4. Embedded worksheet chart series
                try
                {
                    int coCount = Convert.ToInt32(ws.ChartObjects.Count);
                    for (int i = 1; i <= coCount; i++)
                    {
                        CollectChartSeriesFormulas(ws.ChartObjects[i].Chart, $"{wsName} [Chart#{i}]", results);
                    }
                }
                catch { }
            }

            // 5. Dedicated Chart sheets
            try
            {
                foreach (dynamic ch in wb.Charts)
                {
                    string chName = Convert.ToString(ch.Name);
                    CollectChartSeriesFormulas(ch, $"ChartSheet:{chName}", results);
                }
            }
            catch { }

            return results;
        }

        private static void CollectChartSeriesFormulas(dynamic chart, string prefix, List<Tuple<string, string>> target)
        {
            try
            {
                int sCount = Convert.ToInt32(chart.SeriesCollection.Count);
                for (int s = 1; s <= sCount; s++)
                {
                    try
                    {
                        string f = Convert.ToString(chart.SeriesCollection[s].Formula);
                        if (!string.IsNullOrEmpty(f))
                        {
                            target.Add(Tuple.Create($"{prefix}:S{s}", f));
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        private static Dictionary<string, List<string>> BuildIdentifierUsageIndex(
            List<Tuple<string, string>> surfaceFormulas,
            List<NameScopeEntry> allNames)
        {
            var index = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);

            void IndexFormula(string location, string formula)
            {
                if (string.IsNullOrEmpty(formula)) return;
                var tokens = ExtractIdentifiersOutsideStrings(formula);
                foreach (string tok in tokens)
                {
                    if (!index.TryGetValue(tok, out var list))
                    {
                        list = new List<string>();
                        index[tok] = list;
                    }
                    if (list.Count < MaxUsageLocationsPerName + 2)
                    {
                        list.Add(location);
                    }
                }
            }

            foreach (var sf in surfaceFormulas)
            {
                IndexFormula(sf.Item1, sf.Item2);
            }
            foreach (var nm in allNames)
            {
                IndexFormula("Name:" + nm.Name, nm.RefersTo);
            }
            return index;
        }

        private static HashSet<string> ExtractIdentifiersOutsideStrings(string formula)
        {
            var tokens = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (string.IsNullOrEmpty(formula)) return tokens;
            string clean = FormulaTransformer.StripXlfnPrefixesForDisplay(formula);
            bool inQuotes = false;
            int len = clean.Length;
            int i = 0;
            while (i < len)
            {
                char c = clean[i];
                if (c == '"')
                {
                    inQuotes = !inQuotes;
                    i++;
                    continue;
                }
                if (inQuotes) { i++; continue; }
                if (char.IsLetter(c) || c == '_' || c == '\\')
                {
                    int start = i;
                    i++;
                    while (i < len && (char.IsLetterOrDigit(clean[i]) || clean[i] == '_' || clean[i] == '.' || clean[i] == '\\')) i++;
                    tokens.Add(clean.Substring(start, i - start));
                    continue;
                }
                i++;
            }
            return tokens;
        }

        private static List<string> LookupIndexedUsageLocations(
            string identifier,
            string ownFullName,
            Dictionary<string, List<string>> usageIndex,
            int maxLocations)
        {
            var hits = new List<string>();
            if (!usageIndex.TryGetValue(identifier, out var raw)) return hits;
            string selfTag = "Name:" + ownFullName;
            for (int i = 0; i < raw.Count && hits.Count < maxLocations; i++)
            {
                if (string.Equals(raw[i], selfTag, StringComparison.OrdinalIgnoreCase)) continue;
                hits.Add(raw[i]);
            }
            return hits;
        }

        private static HashSet<string> ComputeInUseWorkbookNames(object wbObj, IEnumerable<string> candidateNames)
        {
            var surfaceFormulas = CollectAllWorkbookSurfaceFormulas(wbObj);
            var allNames = SnapshotAllNamesWithScope(wbObj);
            var candidates = new HashSet<string>(candidateNames, StringComparer.OrdinalIgnoreCase);
            var inUse = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // O(F) inverted index over all surface formulas (replaces O(N * F) repeated regex scans)
            var surfaceTokenSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var sf in surfaceFormulas)
            {
                foreach (string tok in ExtractIdentifiersOutsideStrings(sf.Item2))
                {
                    surfaceTokenSet.Add(tok);
                }
            }

            var nameRefTokens = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            foreach (var nm in allNames)
            {
                nameRefTokens[nm.Name] = ExtractIdentifiersOutsideStrings(nm.RefersTo);
            }

            // 1. Direct usage on sheet/chart/CF/DV surfaces or from non-candidate names
            foreach (string cand in candidates)
            {
                if (surfaceTokenSet.Contains(cand))
                {
                    inUse.Add(cand);
                    continue;
                }
                foreach (var other in allNames)
                {
                    if (string.Equals(other.Name, cand, StringComparison.OrdinalIgnoreCase) || candidates.Contains(other.Name))
                    {
                        continue;
                    }
                    if (nameRefTokens.TryGetValue(other.Name, out var toks) && toks.Contains(cand))
                    {
                        inUse.Add(cand);
                        break;
                    }
                }
            }

            // 2. Transitive dependency propagation among in-use names
            var queue = new Queue<string>(inUse);
            while (queue.Count > 0)
            {
                string active = queue.Dequeue();
                if (!nameRefTokens.TryGetValue(active, out var toks)) continue;
                foreach (string cand in candidates)
                {
                    if (!inUse.Contains(cand) && toks.Contains(cand))
                    {
                        inUse.Add(cand);
                        queue.Enqueue(cand);
                    }
                }
            }

            return inUse;
        }

        private dynamic GetActiveWorkbookOrWarn()
        {
            try
            {
                dynamic wb = _ctrl.App.ActiveWorkbook;
                if (wb != null) return wb;
            }
            catch { }
            UiPrompts.ShowWarning("OKO", "No active workbook.");
            return null;
        }
    }
}
