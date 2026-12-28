using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using OKO.ComInterop;
using OKO.ComInterop.Ribbon;

namespace OKO.PowerPoint
{
    /// <summary>
    /// COM Add-in entry point for Desktop PowerPoint (ProgId: OKO.PowerPointAddIn).
    /// </summary>
    [ComVisible(true)]
    [Guid("E220D4B2-8C3E-4D9F-8B22-000300000003")]
    [ProgId("OKO.PowerPointAddIn")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class PowerPointAddIn : IDTExtensibility2, IRibbonExtensibility
    {
        private static bool _resolverHooked;
        private object _application;
        private object _addInInst;
        private object _controllerObj;

        static PowerPointAddIn()
        {
            EnsureResolver();
        }

        private static void EnsureResolver()
        {
            if (_resolverHooked) return;
            _resolverHooked = true;
            string loc = typeof(PowerPointAddIn).Assembly.Location;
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

        private PowerPointController Controller
        {
            get
            {
                if (_controllerObj == null)
                {
                    _controllerObj = new PowerPointController(_application);
                }
                return (PowerPointController)_controllerObj;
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
        }

        public void OnStartupComplete(ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom)
        {
            if (_controllerObj != null)
            {
                ((PowerPointController)_controllerObj).CleanupHostHooks();
            }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            if (_controllerObj != null)
            {
                ((PowerPointController)_controllerObj).CleanupHostHooks();
                _controllerObj = null;
            }
            if (_addInInst != null)
            {
                try { ((dynamic)_addInInst).Object = null; } catch { }
                _addInInst = null;
            }
            // Never call Marshal.ReleaseComObject on the shared host Application RCW inside the default AppDomain.
            _application = null;
            if (RemoveMode == ext_DisconnectMode.ext_dm_HostShutdown)
            {
                ComHelper.CollectGarbageForComShutdown();
            }
        }

        public string GetCustomUI(string RibbonID)
        {
            string rawXml = ComHelper.ReadEmbeddedResource(typeof(PowerPointAddIn).Assembly, "PowerPointRibbon.xml");
            return RibbonUiModeHelper.ApplyUiMode(rawXml, Controller.UseModernUi);
        }

        // ---- Automation entry points (gated to isolated test sessions only) ----
        public string InvokeCommand(string commandId, string arg = "")
        {
            if (!OKO.ComInterop.Dialogs.UiPrompts.IsIsolatedTestSession && OKO.ComInterop.Dialogs.UiPrompts.AutomationHook == null)
                return "ERROR:Automation disabled outside isolated test sessions.";
            return Controller.InvokeCommandForAutomation(commandId, arg);
        }
        [ComVisible(false)]
        public string GetRibbonXml() => GetCustomUI("Microsoft.PowerPoint.Presentation");

        // ---- Ribbon Callbacks ----
        public void OnRibbonLoad(IRibbonUI ribbon) => Controller.OnRibbonLoad(ribbon);
        public object GetRibbonImage(IRibbonControl control) => Controller.GetRibbonImage(control?.Id, control?.Tag);
        public void OnMarginAction(IRibbonControl control) => Controller.ExecuteMarginAction(control.Tag);
        public void OnBulletAction(IRibbonControl control) => Controller.ExecuteBulletAction(control.Tag);
        public void OnAlignAction(IRibbonControl control) => Controller.ExecuteAlignOrSpacingAction(control.Tag);

        public bool GetColorTextPressed(IRibbonControl control) => Controller.ColorTextMode;
        public void OnColorTextToggle(IRibbonControl control, bool pressed) => Controller.SetColorTextMode(pressed);
        public bool GetColorFillPressed(IRibbonControl control) => Controller.ColorFillMode;
        public void OnColorFillToggle(IRibbonControl control, bool pressed) => Controller.SetColorFillMode(pressed);
        public bool GetBrandProfileVisible(IRibbonControl control) => Controller.HasBrandProfile;
        public string GetProfileGroupLabel(IRibbonControl control) => Controller.GetProfileGroupLabel();
        public string GetSwatchLabel(IRibbonControl control) => Controller.GetSwatchLabel(control.Tag);
        public void OnSwatchAction(IRibbonControl control) => Controller.ApplySwatch(control.Tag);

        public void OnToolAction(IRibbonControl control) => Controller.ExecuteToolAction(control.Tag);
        public string GetTimeButtonLabel(IRibbonControl control) => Controller.GetTimeButtonLabel();
        public void OnTablePresetAction(IRibbonControl control) => Controller.ExecuteTablePresetAction(control.Tag);
        public string GetApplyDefaultTableSupertip(IRibbonControl control) => Controller.GetApplyDefaultTableSupertip();
        public string GetTablePresetsMenuXml(IRibbonControl control) => Controller.GetTablePresetsMenuXml(control?.Id ?? "pptTbl");
        public void OnCellColorPaintToggle(IRibbonControl control, bool pressed) => Controller.ToggleCellColorPainter(control?.Tag, pressed);
        public bool GetCellColorPaintPressed(IRibbonControl control) => Controller.GetCellColorPaintPressed(control?.Tag);
        public string GetCellColorPaintSupertip(IRibbonControl control) => Controller.GetCellColorPaintSupertip(control?.Tag);
    }
}
