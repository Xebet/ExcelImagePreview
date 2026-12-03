using ExcelDna.Integration;

namespace ExcelImagePreview.AddIn;

public static class VersionFunction
{
    internal static string Version()
    {
        var version = typeof(VersionFunction).Assembly.GetName().Version;
        return version is null
            ? "0.1.0"
            : $"{version.Major}.{version.Minor}.{version.Build}";
    }

    [ExcelFunction(Description = "Returns the installed ExcelImagePreview version.")]
    public static string ExcelImagePreviewVersion() => Version();
}
