using System;

namespace ExcelImagePreview.Excel;

internal interface IExcelMacroQueue
{
    void Queue(Action action);
}
