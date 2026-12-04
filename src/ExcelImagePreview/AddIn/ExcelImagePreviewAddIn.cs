using ExcelDna.Integration;

namespace ExcelImagePreview.AddIn;

public sealed class ExcelImagePreviewAddIn : IExcelAddIn
{
    public void AutoOpen()
    {
        AppServices.Initialize();
    }

    public void AutoClose()
    {
        AppServices.Shutdown(hostExit: false, allowJoin: true);
    }
}
