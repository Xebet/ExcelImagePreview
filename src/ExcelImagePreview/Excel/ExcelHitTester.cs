using System;
using ExcelImagePreview.Diagnostics;
using ExcelImagePreview.Input;
using ExcelInterop = Microsoft.Office.Interop.Excel;

namespace ExcelImagePreview.Excel;

internal sealed class ExcelHitTester
{
    internal const int MsoGroup = 6;
    internal const int MsoLinkedPicture = 11;
    internal const int MsoPicture = 13;

    private readonly WorkbookSnapshotProvider _snapshotProvider;
    private readonly IDiagnosticLog _log;

    internal ExcelHitTester(WorkbookSnapshotProvider snapshotProvider, IDiagnosticLog? log = null)
    {
        _snapshotProvider = snapshotProvider ?? throw new ArgumentNullException(nameof(snapshotProvider));
        _log = log ?? NullDiagnosticLog.Instance;
    }

    internal ClickTargetRecord? ProbeAtPoint(
        ExcelInterop.Application app,
        int screenX,
        int screenY,
        IntPtr windowHandle,
        bool includeWpsDispImg,
        long timestampMs)
    {
        try
        {
            var activeWorkbook = app.ActiveWorkbook;
            var activeWindow = app.ActiveWindow;
            var activeSheet = app.ActiveSheet as ExcelInterop.Worksheet;
            if (activeWorkbook is null || activeWindow is null || activeSheet is null)
            {
                return null;
            }

            object? hit = activeWindow.RangeFromPoint(screenX, screenY);
            if (hit is null)
            {
                return null;
            }

            if (hit is ExcelInterop.Shape shape)
            {
                return ProbeFloatingShape(activeSheet, shape, screenX, screenY, windowHandle, timestampMs);
            }

            if (hit is ExcelInterop.Range range)
            {
                return ProbeRange(activeWorkbook, activeSheet, range, screenX, screenY, windowHandle, includeWpsDispImg, timestampMs);
            }

            // Fallback for rare legacy Picture COM wrapper returned by RangeFromPoint
            if (TryGetDynamicShapeDetails(hit, out int shapeId, out string shapeName, out int shapeType) &&
                (shapeType == MsoPicture || shapeType == MsoLinkedPicture))
            {
                return new ClickTargetRecord(
                    HitTargetKind.FloatingShape,
                    activeSheet.Name,
                    shapeId,
                    shapeName,
                    string.Empty,
                    screenX,
                    screenY,
                    windowHandle,
                    timestampMs);
            }

            return null;
        }
        catch (Exception ex)
        {
            _log.Error("RangeFromPoint hit test failed.", ex);
            return null;
        }
    }

    internal ClickTargetRecord? ProbeEmbeddedRange(
        ExcelInterop.Workbook workbook,
        ExcelInterop.Worksheet sheet,
        ExcelInterop.Range range,
        bool includeWpsDispImg,
        long timestampMs)
    {
        return ProbeRange(workbook, sheet, range, 0, 0, IntPtr.Zero, includeWpsDispImg, timestampMs);
    }

    internal ClickTargetRecord? ProbeCurrentSelection(
        ExcelInterop.Application app,
        bool includeWpsDispImg,
        long timestampMs)
    {
        try
        {
            var wb = app.ActiveWorkbook;
            var sheet = app.ActiveSheet as ExcelInterop.Worksheet;
            var selection = app.Selection;
            if (wb is null || sheet is null || selection is null)
            {
                return null;
            }

            if (selection is ExcelInterop.Range range)
            {
                return ProbeRange(wb, sheet, range, 0, 0, IntPtr.Zero, includeWpsDispImg, timestampMs);
            }

            if (selection is ExcelInterop.Shape shape)
            {
                return ProbeFloatingShape(sheet, shape, 0, 0, IntPtr.Zero, timestampMs);
            }

            try
            {
                dynamic dynSel = selection;
                var shapeRange = dynSel.ShapeRange;
                if (shapeRange is not null && (int)shapeRange.Count >= 1)
                {
                    var first = shapeRange.Item(1) as ExcelInterop.Shape;
                    if (first is not null)
                    {
                        return ProbeFloatingShape(sheet, first, 0, 0, IntPtr.Zero, timestampMs);
                    }
                }
            }
            catch
            {
            }

            return null;
        }
        catch (Exception ex)
        {
            _log.Error("Selection hit test failed.", ex);
            return null;
        }
    }

    private static ClickTargetRecord? ProbeFloatingShape(
        ExcelInterop.Worksheet sheet,
        ExcelInterop.Shape shape,
        int screenX,
        int screenY,
        IntPtr windowHandle,
        long timestampMs)
    {
        var shapeType = GetShapeType(shape);
        if (shapeType == MsoPicture || shapeType == MsoLinkedPicture)
        {
            return new ClickTargetRecord(
                HitTargetKind.FloatingShape,
                sheet.Name,
                shape.ID,
                shape.Name,
                string.Empty,
                screenX,
                screenY,
                windowHandle,
                timestampMs);
        }

        if (shapeType == MsoGroup)
        {
            var firstPicture = FindFirstPictureInGroup(shape);
            if (firstPicture is not null)
            {
                return new ClickTargetRecord(
                    HitTargetKind.FloatingShape,
                    sheet.Name,
                    firstPicture.ID,
                    firstPicture.Name,
                    string.Empty,
                    screenX,
                    screenY,
                    windowHandle,
                    timestampMs);
            }
        }

        return null;
    }

    private ClickTargetRecord? ProbeRange(
        ExcelInterop.Workbook workbook,
        ExcelInterop.Worksheet sheet,
        ExcelInterop.Range rawRange,
        int screenX,
        int screenY,
        IntPtr windowHandle,
        bool includeWpsDispImg,
        long timestampMs)
    {
        var cell = NormalizeTopLeftCell(rawRange);
        var address = GetA1Address(cell);
        if (string.IsNullOrEmpty(address))
        {
            return null;
        }

        var formula = GetCellFormula(cell);
        if (includeWpsDispImg && OoxmlWorkbookImageExtractor.IsDispImgFormula(formula))
        {
            return new ClickTargetRecord(
                HitTargetKind.EmbeddedCell,
                sheet.Name,
                0,
                string.Empty,
                address,
                screenX,
                screenY,
                windowHandle,
                timestampMs);
        }

        if (OoxmlWorkbookImageExtractor.IsImageFormula(formula))
        {
            return new ClickTargetRecord(
                HitTargetKind.EmbeddedCell,
                sheet.Name,
                0,
                string.Empty,
                address,
                screenX,
                screenY,
                windowHandle,
                timestampMs);
        }

        if (HasRichDataType(cell) &&
            _snapshotProvider.IsConfirmedRichImageCell(workbook, sheet.Name, address, includeWpsDispImg))
        {
            return new ClickTargetRecord(
                HitTargetKind.EmbeddedCell,
                sheet.Name,
                0,
                string.Empty,
                address,
                screenX,
                screenY,
                windowHandle,
                timestampMs);
        }

        return null;
    }

    internal static ExcelInterop.Range NormalizeTopLeftCell(ExcelInterop.Range range)
    {
        try
        {
            var isMerged = range.MergeCells;
            if (isMerged is bool b && b)
            {
                return (ExcelInterop.Range)range.MergeArea.Cells[1, 1];
            }

            return (ExcelInterop.Range)range.Cells[1, 1];
        }
        catch
        {
            return range;
        }
    }

    internal static string GetA1Address(ExcelInterop.Range cell)
    {
        try
        {
            var addr = (string)cell.get_Address(false, false, ExcelInterop.XlReferenceStyle.xlA1);
            return addr?.Trim().ToUpperInvariant() ?? string.Empty;
        }
        catch
        {
            return string.Empty;
        }
    }

    internal static string? GetCellFormula(ExcelInterop.Range cell)
    {
        try
        {
            dynamic dyn = cell;
            try
            {
                if (dyn.Formula2 is string f2 && !string.IsNullOrEmpty(f2))
                {
                    return f2;
                }
            }
            catch
            {
            }

            return dyn.Formula as string;
        }
        catch
        {
            return null;
        }
    }

    internal static bool HasRichDataType(ExcelInterop.Range cell)
    {
        try
        {
            dynamic dyn = cell;
            return (bool)dyn.HasRichDataType;
        }
        catch
        {
            return false;
        }
    }

    internal static int GetShapeType(ExcelInterop.Shape shape)
    {
        try
        {
            return (int)shape.Type;
        }
        catch
        {
            return 0;
        }
    }

    private static ExcelInterop.Shape? FindFirstPictureInGroup(ExcelInterop.Shape groupShape)
    {
        try
        {
            foreach (ExcelInterop.Shape item in groupShape.GroupItems)
            {
                var itemType = GetShapeType(item);
                if (itemType == MsoPicture || itemType == MsoLinkedPicture)
                {
                    return item;
                }

                if (itemType == MsoGroup)
                {
                    var nested = FindFirstPictureInGroup(item);
                    if (nested is not null)
                    {
                        return nested;
                    }
                }
            }
        }
        catch
        {
        }

        return null;
    }

    private static bool TryGetDynamicShapeDetails(object obj, out int shapeId, out string shapeName, out int shapeType)
    {
        shapeId = 0;
        shapeName = string.Empty;
        shapeType = 0;
        try
        {
            dynamic dyn = obj;
            if (dyn.ShapeRange is not null)
            {
                var s = dyn.ShapeRange.Item(1);
                shapeId = (int)s.ID;
                shapeName = (string)s.Name;
                shapeType = (int)s.Type;
                return true;
            }
        }
        catch
        {
        }

        return false;
    }
}
