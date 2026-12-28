using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using OKO.ComInterop;
using OKO.ComInterop.Ribbon;

namespace OKO.Outlook
{
    /// <summary>
    /// COM Add-in entry point for Classic Outlook on Windows (ProgId: OKO.OutlookAddIn).
    /// Keeps OnConnection ultra-fast (&lt;50 ms) to satisfy Outlook's Resiliency startup budget.
    /// </summary>
    [ComVisible(true)]
    [Guid("E220D4B2-8C3E-4D9F-8B22-000400000004")]
    [ProgId("OKO.OutlookAddIn")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class OutlookAddIn : IDTExtensibility2, IRibbonExtensibility
    {
        private static bool _resolverHooked;
        private object _application;
        private object _addInInst;
        private object _controllerObj;

        static OutlookAddIn()
        {
            EnsureResolver();
        }

        private static void EnsureResolver()
        {
            if (_resolverHooked) return;
            _resolverHooked = true;
            string loc = typeof(OutlookAddIn).Assembly.Location;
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

        private OutlookController Controller
        {
            get
            {
                if (_controllerObj == null)
                {
                    _controllerObj = new OutlookController(_application);
                }
                return (OutlookController)_controllerObj;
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
                ((OutlookController)_controllerObj).CleanupHostHooks();
            }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            if (_controllerObj != null)
            {
                ((OutlookController)_controllerObj).CleanupHostHooks();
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
            string rawXml;
            switch (RibbonID)
            {
                case "Microsoft.Outlook.Mail.Compose":
                    rawXml = ComHelper.ReadEmbeddedResource(typeof(OutlookAddIn).Assembly, "MailComposeRibbon.xml");
                    break;
                case "Microsoft.Outlook.Mail.Read":
                    rawXml = ComHelper.ReadEmbeddedResource(typeof(OutlookAddIn).Assembly, "MailReadRibbon.xml");
                    break;
                case "Microsoft.Outlook.Explorer":
                    rawXml = ComHelper.ReadEmbeddedResource(typeof(OutlookAddIn).Assembly, "ExplorerRibbon.xml");
                    break;
                case "Microsoft.Outlook.Appointment":
                case "Microsoft.Outlook.MeetingRequest.Read":
                case "Microsoft.Outlook.MeetingRequest.Send":
                    rawXml = ComHelper.ReadEmbeddedResource(typeof(OutlookAddIn).Assembly, "AppointmentRibbon.xml");
                    break;
                default:
                    return null;
            }
            return RibbonUiModeHelper.ApplyUiMode(rawXml, Controller.UseModernUi);
        }

        // ---- Automation entry points (gated to isolated test sessions only) ----
        public string InvokeCommand(string commandId, string arg = "", object contextObj = null)
        {
            if (!OKO.ComInterop.Dialogs.UiPrompts.IsIsolatedTestSession && OKO.ComInterop.Dialogs.UiPrompts.AutomationHook == null)
                return "ERROR:Automation disabled outside isolated test sessions.";
            return Controller.InvokeCommandForAutomation(commandId, arg, contextObj);
        }
        [ComVisible(false)]
        public string GetRibbonXmlForId(string ribbonId) => GetCustomUI(ribbonId) ?? string.Empty;
        [ComVisible(false)]
        internal string FormatWordEditorDocumentForTest(object wordDoc)
        {
            if (!OKO.ComInterop.Dialogs.UiPrompts.IsIsolatedTestSession && OKO.ComInterop.Dialogs.UiPrompts.AutomationHook == null)
                return "ERROR:Automation disabled outside isolated test sessions.";
            return Controller.FormatWordEditorDocumentForTest(wordDoc);
        }

        // ---- Ribbon Callbacks (every callback preserves exact invoking control.Context!) ----
        public void OnRibbonLoad(IRibbonUI ribbon) => Controller.OnRibbonLoad(ribbon);
        public object GetRibbonImage(IRibbonControl control) => Controller.GetRibbonImage(control?.Id, control?.Tag);

        public void OnDraftAction(IRibbonControl control) => Controller.ExecuteDraftAction(control.Tag, control.Context);
        public bool GetDraftFormatEnabled(IRibbonControl control) => Controller.IsEditableDraftAvailable(control.Context);
        public bool GetInlineEditorEnabled(IRibbonControl control) => Controller.IsInlineDraftAvailable(control.Context);

        public void OnEditorAction(IRibbonControl control) => Controller.ExecuteEditorAction(control.Tag, control.Context);
        public void OnTablePresetAction(IRibbonControl control) => Controller.ExecuteTablePresetAction(control.Tag, control.Context);
        public string GetApplyDefaultTableSupertip(IRibbonControl control) => Controller.GetApplyDefaultTableSupertip();
        public void OnCellColorPaintToggle(IRibbonControl control, bool pressed) => Controller.ToggleCellColorPainter(control?.Tag, pressed, control?.Context);
        public bool GetCellColorPaintPressed(IRibbonControl control) => Controller.GetCellColorPaintPressed(control?.Tag, control?.Context);
        public string GetCellColorPaintSupertip(IRibbonControl control) => Controller.GetCellColorPaintSupertip(control?.Tag, control?.Context);
        public string GetTablePresetsMenuXml(IRibbonControl control) => Controller.GetTablePresetsMenuXml(control?.Id ?? "olTbl");
        public void OnMarginAction(IRibbonControl control) => Controller.ExecuteMarginAction(control.Tag, control.Context);
        public void OnBulletAction(IRibbonControl control) => Controller.ExecuteBulletAction(control.Tag, control.Context);
        public bool GetBulletProfileEnabled(IRibbonControl control) => Controller.HasValidBulletPreset;
        public void OnAlignAction(IRibbonControl control) => Controller.ExecuteAlignmentAction(control.Tag, control.Context);

        public bool GetBrandProfileVisible(IRibbonControl control) => Controller.HasBrandProfile;
        public string GetProfileGroupLabel(IRibbonControl control) => Controller.GetProfileGroupLabel();
        public string GetSwatchLabel(IRibbonControl control) => Controller.GetSwatchLabel(control.Tag);
        public bool GetColorTextPressed(IRibbonControl control) => Controller.ColorTextMode;
        public void OnColorTextToggle(IRibbonControl control, bool pressed) => Controller.SetColorTextMode(pressed);
        public bool GetColorFillPressed(IRibbonControl control) => Controller.ColorFillMode;
        public void OnColorFillToggle(IRibbonControl control, bool pressed) => Controller.SetColorFillMode(pressed);
        public void OnSwatchAction(IRibbonControl control) => Controller.ApplySwatch(control.Tag, control.Context);

        public void OnExportAction(IRibbonControl control) => Controller.ExecuteExportOrApprovalAction(control.Tag, control.Context);
        public string GetSaveFolderSupertip(IRibbonControl control) => Controller.GetSaveFolderSupertip();
        public string GetManagePromptsSupertip(IRibbonControl control) => Controller.GetManagePromptsSupertip();

        public void OnCopyDetailAction(IRibbonControl control) => Controller.ExecuteCopyDetailAction(control.Tag, control.Context);

        public string GetItemTimeButtonLabel(IRibbonControl control) => Controller.GetExplorerCopyLabel(control.Context, "Email time", "Meeting time");
        public string GetPersonDayButtonLabel(IRibbonControl control) => Controller.GetExplorerCopyLabel(control.Context, "Sender + day", "Organiser + day");
        public string GetPersonTimeButtonLabel(IRibbonControl control) => Controller.GetExplorerCopyLabel(control.Context, "Sender + time", "Organiser + time");

        public bool GetZuluPressed(IRibbonControl control) => Controller.ZuluUtc;
        public void OnZuluToggle(IRibbonControl control, bool pressed) => Controller.SetZuluUtc(pressed);
        public void OnClearTaskbarBadge(IRibbonControl control) => Controller.ExecuteClearTaskbarBadge(control?.Context);
        public string GetTimeButtonLabel(IRibbonControl control) => Controller.GetTimeButtonLabel();
        public void OnTimeAction(IRibbonControl control) => Controller.ExecuteTimeOrAboutAction(control.Tag);
    }
}
