using System;
using System.Runtime.InteropServices;
using OKO.Core;

namespace OKO.Excel
{
    /// <summary>
    /// Zero-PIA COM dispinterface matching Excel's documented AppEvents IID {00024413-0000-0000-C000-000000000046}.
    /// Declares only the DispIds required for live Ribbon invalidation and right-click target capture.
    /// </summary>
    [ComVisible(true)]
    [ComImport]
    [Guid("00024413-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IExcelAppEvents
    {
        [DispId(1558)]
        void SheetSelectionChange([MarshalAs(UnmanagedType.IDispatch)] object sh, [MarshalAs(UnmanagedType.IDispatch)] object target);

        [DispId(1559)]
        void SheetChange([MarshalAs(UnmanagedType.IDispatch)] object sh, [MarshalAs(UnmanagedType.IDispatch)] object target);

        [DispId(1560)]
        void SheetBeforeRightClick([MarshalAs(UnmanagedType.IDispatch)] object sh, [MarshalAs(UnmanagedType.IDispatch)] object target, [In, Out] ref bool cancel);

        [DispId(1561)]
        void SheetActivate([MarshalAs(UnmanagedType.IDispatch)] object sh);

        [DispId(1568)]
        void WorkbookActivate([MarshalAs(UnmanagedType.IDispatch)] object wb);

        [DispId(1569)]
        void WorkbookDeactivate([MarshalAs(UnmanagedType.IDispatch)] object wb);

        [DispId(1570)]
        void WorkbookBeforeClose([MarshalAs(UnmanagedType.IDispatch)] object wb, [In, Out] ref bool cancel);
    }

    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    public sealed class ExcelAppEventsSink : IExcelAppEvents
    {
        public static readonly Guid AppEventsGuid = new Guid("00024413-0000-0000-C000-000000000046");

        private readonly ExcelController _controller;

        internal ExcelAppEventsSink(ExcelController controller)
        {
            _controller = controller;
        }

        public void SheetSelectionChange(object sh, object target)
        {
            try { _controller.OnSheetSelectionChanged(sh, target); }
            catch (Exception ex) { OkoDiagnostics.LogException("Excel.Events.SheetSelectionChange", ex); }
        }

        public void SheetChange(object sh, object target)
        {
            try { _controller.OnSheetChanged(); }
            catch (Exception ex) { OkoDiagnostics.LogException("Excel.Events.SheetChange", ex); }
        }

        public void SheetBeforeRightClick(object sh, object target, ref bool cancel)
        {
            try { _controller.OnBeforeRightClick(sh, target); }
            catch (Exception ex) { OkoDiagnostics.LogException("Excel.Events.SheetBeforeRightClick", ex); }
        }

        public void SheetActivate(object sh)
        {
            try { _controller.OnHostSelectionOrContextChanged(); }
            catch (Exception ex) { OkoDiagnostics.LogException("Excel.Events.SheetActivate", ex); }
        }

        public void WorkbookActivate(object wb)
        {
            try { _controller.OnWorkbookActivated(); }
            catch (Exception ex) { OkoDiagnostics.LogException("Excel.Events.WorkbookActivate", ex); }
        }

        public void WorkbookDeactivate(object wb)
        {
            try { _controller.OnHostSelectionOrContextChanged(); }
            catch (Exception ex) { OkoDiagnostics.LogException("Excel.Events.WorkbookDeactivate", ex); }
        }

        public void WorkbookBeforeClose(object wb, ref bool cancel)
        {
            try { _controller.OnWorkbookClosing(wb); }
            catch (Exception ex) { OkoDiagnostics.LogException("Excel.Events.WorkbookBeforeClose", ex); }
        }
    }
}
