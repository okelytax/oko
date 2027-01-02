using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using OKO.ComInterop;
using OKO.Core;

namespace OKO.Excel
{
    /// <summary>
    /// Explicit COM dispatch surface for Desktop Excel Ribbon callbacks and test-gated automation.
    /// Avoids ClassInterfaceType.AutoDual exposure of System.Object / internal members.
    /// </summary>
    [ComVisible(true)]
    [Guid("E220D4B2-8C3E-4D9F-8B22-000100000101")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IExcelAddInCallbacks
    {
        string InvokeCommand(string commandId, string arg = "");
        string GetDiagnostics();
        string GetLastNotification();

        void OnRibbonLoad(IRibbonUI ribbonUI);

        string GetScopeSelectedId(IRibbonControl control);
        string GetScopeMenuLabel(IRibbonControl control);
        void OnScopeDropDownAction(IRibbonControl control, string selectedId, int selectedIndex);
        bool GetMoreScopeSelectionPressed(IRibbonControl control);
        bool GetMoreScopeTablePressed(IRibbonControl control);
        bool GetMoreScopePivotPressed(IRibbonControl control);
        bool GetTableColumnScopeEnabled(IRibbonControl control);
        bool GetPivotScopeEnabled(IRibbonControl control);
        void OnMoreScopeToggle(IRibbonControl control, bool pressed);

        string GetThousandsLabel(IRibbonControl control);
        string GetMillionsLabel(IRibbonControl control);
        string GetBillionsLabel(IRibbonControl control);
        string GetTrillionsLabel(IRibbonControl control);
        string GetDecimalsLabel(IRibbonControl control);
        string GetNegativesLabel(IRibbonControl control);
        string GetCurrencyLabel(IRibbonControl control);
        string GetPercentLabel(IRibbonControl control);
        string GetFormatSupertip(IRibbonControl control);
        string GetZerosMenuLabel(IRibbonControl control);
        string GetZeroMixedLabel(IRibbonControl control);

        void OnFormatAction(IRibbonControl control);
        void OnZeroAction(IRibbonControl control);

        bool GetReplaceMatchingPressed(IRibbonControl control);
        void OnReplaceMatchingToggle(IRibbonControl control, bool pressed);
        bool GetReplaceAllSheetsPressed(IRibbonControl control);
        void OnReplaceAllSheetsToggle(IRibbonControl control, bool pressed);
        bool GetQuoteSheetRefPressed(IRibbonControl control);
        void OnQuoteSheetRefToggle(IRibbonControl control, bool pressed);
        bool GetOkoLambdaTabVisible(IRibbonControl control);
        bool GetShowOkoLambdaTabPressed(IRibbonControl control);
        void OnShowOkoLambdaTabToggle(IRibbonControl control, bool pressed);
        bool GetOkoXlTabVisible(IRibbonControl control);
        bool GetOkoXlWorkbookActionEnabled(IRibbonControl control);
        bool GetShowOkoXlTabPressed(IRibbonControl control);
        void OnShowOkoXlTabToggle(IRibbonControl control, bool pressed);
        void OnOkoXlAction(IRibbonControl control);

        void OnStyleAction(IRibbonControl control);
        string GetFinancePromptPrefLabel(IRibbonControl control);
        bool GetFinancePromptResetEnabled(IRibbonControl control);
        void OnModelRoleAction(IRibbonControl control);
        bool GetProfileQuickStylesEnabled(IRibbonControl control);
        bool GetBrandProfileVisible(IRibbonControl control);
        string GetProfileGroupLabel(IRibbonControl control);
        string GetSwatchLabel(IRibbonControl control);

        void OnAlignAction(IRibbonControl control);

        bool GetColorTextPressed(IRibbonControl control);
        void OnColorTextToggle(IRibbonControl control, bool pressed);
        bool GetColorFillPressed(IRibbonControl control);
        void OnColorFillToggle(IRibbonControl control, bool pressed);
        void OnSwatchAction(IRibbonControl control);
        void OnCellColorPaintToggle(IRibbonControl control, bool pressed);
        bool GetCellColorPaintPressed(IRibbonControl control);
        string GetCellColorPaintSupertip(IRibbonControl control);

        void OnConditionalAction(IRibbonControl control);
        void OnLambdaAction(IRibbonControl control);
        string GetLambdaInstallMenuContent(IRibbonControl control);
        string GetLambdaPacksMenuContent(IRibbonControl control);
        void OnLambdaQuickInstall(IRibbonControl control);
        void OnLambdaPackAction(IRibbonControl control);

        bool GetZuluPressed(IRibbonControl control);
        void OnZuluToggle(IRibbonControl control, bool pressed);
        string GetZuluSupertip(IRibbonControl control);
        string GetCopyDateSupertip(IRibbonControl control);
        string GetCopyTimeLabel(IRibbonControl control);
        string GetCopyTimeSupertip(IRibbonControl control);
        void OnToolAction(IRibbonControl control);
    }

    /// <summary>
    /// COM Add-in entry point for Desktop Excel (ProgId: OKO.ExcelAddIn).
    /// Hooks AssemblyResolve before touching OKO.Core types so sibling DLLs resolve cleanly from install dir.
    /// </summary>
    [ComVisible(true)]
    [Guid("E220D4B2-8C3E-4D9F-8B22-000100000001")]
    [ProgId("OKO.ExcelAddIn")]
    [ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IExcelAddInCallbacks))]
    public class ExcelAddIn : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer, IExcelAddInCallbacks
    {
        private static bool _resolverHooked;
        private object _application;
        private object _addInInst;
        private ICTPFactory _ctpFactory;
        private object _controllerObj;

        static ExcelAddIn()
        {
            EnsureResolver();
        }

        private static void EnsureResolver()
        {
            if (_resolverHooked) return;
            _resolverHooked = true;
            string loc = typeof(ExcelAddIn).Assembly.Location;
            if (string.IsNullOrEmpty(loc)) return;
            string baseDir = Path.GetDirectoryName(loc);
            AppDomain.CurrentDomain.AssemblyResolve += (sender, args) =>
            {
                if (string.IsNullOrEmpty(baseDir)) return null;
                try
                {
                    string name = new AssemblyName(args.Name).Name;
                    if (string.IsNullOrEmpty(name) || !name.StartsWith("OKO.", StringComparison.OrdinalIgnoreCase)) return null;
                    string path = Path.Combine(baseDir, name + ".dll");
                    if (File.Exists(path)) return Assembly.LoadFrom(path);
                }
                catch { }
                return null;
            };
        }

        private ExcelController Controller
        {
            get
            {
                if (_controllerObj == null)
                {
                    var ctrl = new ExcelController(_application);
                    if (_ctpFactory != null)
                    {
                        ctrl.SetCtpFactory(_ctpFactory);
                    }
                    _controllerObj = ctrl;
                }
                return (ExcelController)_controllerObj;
            }
        }

        public void CTPFactoryAvailable(ICTPFactory CTPFactoryInst)
        {
            EnsureResolver();
            _ctpFactory = CTPFactoryInst;
            if (_controllerObj != null)
            {
                ((ExcelController)_controllerObj).SetCtpFactory(CTPFactoryInst);
            }
        }

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            EnsureResolver();
            _application = Application;
            if (OKO.ComInterop.Dialogs.UiPrompts.IsIsolatedTestSession)
            {
                try
                {
                    dynamic addIn = AddInInst;
                    addIn.Object = this;
                    _addInInst = AddInInst;
                }
                catch { }
            }
            if (ConnectMode == ext_ConnectMode.ext_cm_AfterStartup)
            {
                Controller.InitializeHostHooks();
            }
        }

        public void OnStartupComplete(ref Array custom)
        {
            Controller.InitializeHostHooks();
        }

        public void OnAddInsUpdate(ref Array custom) { }

        public void OnBeginShutdown(ref Array custom)
        {
            if (_controllerObj != null)
            {
                ((ExcelController)_controllerObj).CleanupHostHooks();
            }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            if (_controllerObj != null)
            {
                ((ExcelController)_controllerObj).CleanupHostHooks();
                _controllerObj = null;
            }
            if (_addInInst != null)
            {
                try { ((dynamic)_addInInst).Object = null; } catch { }
                _addInInst = null;
            }
            // Never call Marshal.ReleaseComObject on shared host Application or CTPFactory RCWs inside the default AppDomain.
            _ctpFactory = null;
            _application = null;
            if (RemoveMode == ext_DisconnectMode.ext_dm_HostShutdown)
            {
                ComHelper.CollectGarbageForComShutdown();
            }
        }

        public string GetCustomUI(string RibbonID)
        {
            return ComHelper.ReadEmbeddedResource(typeof(ExcelAddIn).Assembly, "ExcelRibbon.xml");
        }

        // ---- Automation entry points (gated to isolated test sessions only) ----
        public string InvokeCommand(string commandId, string arg = "")
        {
            if (!OKO.ComInterop.Dialogs.UiPrompts.IsIsolatedTestSession && OKO.ComInterop.Dialogs.UiPrompts.AutomationHook == null)
                return "ERROR:Automation disabled outside isolated test sessions.";
            return Controller.InvokeCommandForAutomation(commandId, arg);
        }
        [ComVisible(false)]
        public string GetRibbonXml() => GetCustomUI("Microsoft.Excel.Workbook");
        public string GetDiagnostics()
        {
            if (!OKO.ComInterop.Dialogs.UiPrompts.IsIsolatedTestSession && OKO.ComInterop.Dialogs.UiPrompts.AutomationHook == null)
                return "{}";
            return Controller.GetDiagnosticsJson();
        }
        public string GetLastNotification()
        {
            if (!OKO.ComInterop.Dialogs.UiPrompts.IsIsolatedTestSession && OKO.ComInterop.Dialogs.UiPrompts.AutomationHook == null)
                return string.Empty;
            return OKO.ComInterop.Dialogs.UiPrompts.LastNotification ?? string.Empty;
        }

        // ---- Ribbon Callbacks ----
        public void OnRibbonLoad(IRibbonUI ribbonUI) => Controller.OnRibbonLoad(ribbonUI);

        public string GetScopeSelectedId(IRibbonControl control) => Controller.GetScopeSelectedId();
        public string GetScopeMenuLabel(IRibbonControl control) => Controller.GetScopeMenuLabel();
        public void OnScopeDropDownAction(IRibbonControl control, string selectedId, int selectedIndex) => Controller.SetScopeById(selectedId);
        public bool GetMoreScopeSelectionPressed(IRibbonControl control) => Controller.GetScopeSelectedId() == "scopeSelection";
        public bool GetMoreScopeTablePressed(IRibbonControl control) => Controller.GetScopeSelectedId() == "scopeTableColumn";
        public bool GetMoreScopePivotPressed(IRibbonControl control) => Controller.GetScopeSelectedId() == "scopePivotValueField";
        public bool GetTableColumnScopeEnabled(IRibbonControl control) => Controller.IsTableColumnScopeAvailable();
        public bool GetPivotScopeEnabled(IRibbonControl control) => Controller.IsPivotScopeAvailable();
        public void OnMoreScopeToggle(IRibbonControl control, bool pressed) { if (pressed) Controller.SetScopeByTag(control.Tag); }

        public string GetThousandsLabel(IRibbonControl control) => Controller.GetScaleButtonLabel(1);
        public string GetMillionsLabel(IRibbonControl control) => Controller.GetScaleButtonLabel(2);
        public string GetBillionsLabel(IRibbonControl control) => Controller.GetScaleButtonLabel(3);
        public string GetTrillionsLabel(IRibbonControl control) => Controller.GetScaleButtonLabel(4);
        public string GetDecimalsLabel(IRibbonControl control) => Controller.GetDecimalsButtonLabel();
        public string GetNegativesLabel(IRibbonControl control) => Controller.GetNegativesButtonLabel();
        public string GetCurrencyLabel(IRibbonControl control) => Controller.GetCurrencyButtonLabel();
        public string GetPercentLabel(IRibbonControl control) => Controller.GetPercentButtonLabel();
        public string GetFormatSupertip(IRibbonControl control) => Controller.GetFormatSupertip(control.Tag);
        public string GetZerosMenuLabel(IRibbonControl control) => Controller.GetZerosMenuLabel();
        public string GetZeroMixedLabel(IRibbonControl control) => Controller.GetZeroMixedLabel();

        public void OnFormatAction(IRibbonControl control) => Controller.ExecuteFormatAction(control.Tag);
        public void OnZeroAction(IRibbonControl control) => Controller.ExecuteZeroAction(control.Tag);

        public bool GetReplaceMatchingPressed(IRibbonControl control) => Controller.ReplaceMatchingFormats;
        public void OnReplaceMatchingToggle(IRibbonControl control, bool pressed) => Controller.SetReplaceMatchingFormats(pressed);
        public bool GetReplaceAllSheetsPressed(IRibbonControl control) => Controller.ReplaceAllSheets;
        public void OnReplaceAllSheetsToggle(IRibbonControl control, bool pressed) => Controller.SetReplaceAllSheets(pressed);
        public bool GetQuoteSheetRefPressed(IRibbonControl control) => Controller.QuoteSheetNameInReference;
        public void OnQuoteSheetRefToggle(IRibbonControl control, bool pressed) => Controller.SetQuoteSheetNameInReference(pressed);
        public bool GetOkoLambdaTabVisible(IRibbonControl control) => Controller.ShowOkoLambdaTab;
        public bool GetShowOkoLambdaTabPressed(IRibbonControl control) => Controller.ShowOkoLambdaTab;
        public void OnShowOkoLambdaTabToggle(IRibbonControl control, bool pressed) => Controller.SetShowOkoLambdaTab(pressed);
        public bool GetOkoXlTabVisible(IRibbonControl control) => Controller.ShowOkoXlTab;
        public bool GetOkoXlWorkbookActionEnabled(IRibbonControl control) => Controller.IsOkoXlWorkbookActionEnabled();
        public bool GetShowOkoXlTabPressed(IRibbonControl control) => Controller.ShowOkoXlTab;
        public void OnShowOkoXlTabToggle(IRibbonControl control, bool pressed) => Controller.SetShowOkoXlTab(pressed);
        public void OnOkoXlAction(IRibbonControl control) => Controller.ExecuteOkoXlAction(control?.Tag);

        public void OnStyleAction(IRibbonControl control) => Controller.ExecuteStyleAction(control.Tag);
        public string GetFinancePromptPrefLabel(IRibbonControl control) => Controller.GetFinancePromptPrefLabel();
        public bool GetFinancePromptResetEnabled(IRibbonControl control) => Controller.HasRememberedFinanceFormatPreference;
        public void OnModelRoleAction(IRibbonControl control) => Controller.ApplyModelRole(control.Tag);
        public bool GetProfileQuickStylesEnabled(IRibbonControl control) => Controller.HasValidProfileQuickStyles;
        public bool GetBrandProfileVisible(IRibbonControl control) => Controller.HasBrandProfile;
        public string GetProfileGroupLabel(IRibbonControl control) => Controller.GetProfileGroupLabel();
        public string GetSwatchLabel(IRibbonControl control) => Controller.GetSwatchLabel(control.Tag);

        public void OnAlignAction(IRibbonControl control) => Controller.ExecuteAlignmentAction(control.Tag);

        public bool GetColorTextPressed(IRibbonControl control) => Controller.ColorTextMode;
        public void OnColorTextToggle(IRibbonControl control, bool pressed) => Controller.SetColorTextMode(pressed);
        public bool GetColorFillPressed(IRibbonControl control) => Controller.ColorFillMode;
        public void OnColorFillToggle(IRibbonControl control, bool pressed) => Controller.SetColorFillMode(pressed);
        public void OnSwatchAction(IRibbonControl control) => Controller.ApplySwatch(control.Tag);
        public void OnCellColorPaintToggle(IRibbonControl control, bool pressed) => Controller.ToggleCellColorPainter(control?.Tag, pressed);
        public bool GetCellColorPaintPressed(IRibbonControl control) => Controller.GetCellColorPaintPressed(control?.Tag);
        public string GetCellColorPaintSupertip(IRibbonControl control) => Controller.GetCellColorPaintSupertip(control?.Tag);

        public void OnConditionalAction(IRibbonControl control) => Controller.ExecuteConditionalFormat(control.Tag);
        public void OnLambdaAction(IRibbonControl control) => Controller.ExecuteLambdaAction(control.Tag);
        public string GetLambdaInstallMenuContent(IRibbonControl control) => Controller.GetLambdaInstallMenuContent();
        public string GetLambdaPacksMenuContent(IRibbonControl control) => Controller.GetLambdaPacksMenuContent();
        public void OnLambdaQuickInstall(IRibbonControl control) => Controller.ExecuteLambdaQuickInstall(control?.Tag);
        public void OnLambdaPackAction(IRibbonControl control) => Controller.ExecuteLambdaPackAction(control?.Tag);

        public bool GetZuluPressed(IRibbonControl control) => Controller.ZuluUtc;
        public void OnZuluToggle(IRibbonControl control, bool pressed) => Controller.SetZuluUtc(pressed);
        public string GetZuluSupertip(IRibbonControl control) => Controller.GetZuluSupertip();
        public string GetCopyDateSupertip(IRibbonControl control) => Controller.GetCopyDateSupertip();
        public string GetCopyTimeLabel(IRibbonControl control) => Controller.GetCopyTimeLabel();
        public string GetCopyTimeSupertip(IRibbonControl control) => Controller.GetCopyTimeSupertip();
        public void OnToolAction(IRibbonControl control) => Controller.ExecuteToolAction(control?.Tag);
    }
}
