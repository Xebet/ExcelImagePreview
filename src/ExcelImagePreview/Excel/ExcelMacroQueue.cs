using System;
using ExcelDna.Integration;

namespace ExcelImagePreview.Excel;

internal sealed class ExcelMacroQueue : IExcelMacroQueue
{
    public void Queue(Action action) => ExcelAsyncUtil.QueueAsMacro(() => action());
}
