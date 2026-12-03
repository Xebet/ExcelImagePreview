using System;

namespace ExcelImagePreview.Diagnostics;

internal interface IDiagnosticLog
{
    void Info(string message);
    void Error(string message, Exception? exception = null);
}
