using System;

namespace ExcelImagePreview.Diagnostics;

internal sealed class NullDiagnosticLog : IDiagnosticLog
{
    internal static readonly NullDiagnosticLog Instance = new NullDiagnosticLog();

    private NullDiagnosticLog()
    {
    }

    public void Info(string message)
    {
    }

    public void Error(string message, Exception? exception = null)
    {
    }
}
