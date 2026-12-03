using System;

namespace ExcelImagePreview.Input;

internal enum HitTargetKind
{
    None = 0,
    FloatingShape = 1,
    EmbeddedCell = 2
}

internal sealed class ClickTargetRecord
{
    internal ClickTargetRecord(
        HitTargetKind kind,
        string sheetName,
        int shapeId,
        string shapeName,
        string cellAddress,
        int screenX,
        int screenY,
        IntPtr windowHandle,
        long timestampMs)
    {
        Kind = kind;
        SheetName = sheetName ?? string.Empty;
        ShapeId = shapeId;
        ShapeName = shapeName ?? string.Empty;
        CellAddress = cellAddress ?? string.Empty;
        ScreenX = screenX;
        ScreenY = screenY;
        WindowHandle = windowHandle;
        TimestampMs = timestampMs;
    }

    internal HitTargetKind Kind { get; }
    internal string SheetName { get; }
    internal int ShapeId { get; }
    internal string ShapeName { get; }
    internal string CellAddress { get; }
    internal int ScreenX { get; }
    internal int ScreenY { get; }
    internal IntPtr WindowHandle { get; }
    internal long TimestampMs { get; }
}
