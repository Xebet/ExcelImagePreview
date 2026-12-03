using ExcelImagePreview.Interop;

namespace ExcelImagePreview.Input;

internal interface IWorksheetRegionDetector
{
    bool IsCurrentExcelForeground();
    bool IsWorksheetArea(System.IntPtr hookWindow, NativeMethods.POINT screenPoint);
}
