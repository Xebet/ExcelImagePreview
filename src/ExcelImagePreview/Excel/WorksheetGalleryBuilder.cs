using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Windows.Forms;
using ExcelImagePreview.Diagnostics;
using ExcelImagePreview.Imaging;
using ExcelImagePreview.Input;
using ExcelInterop = Microsoft.Office.Interop.Excel;

namespace ExcelImagePreview.Excel;

internal sealed class WorksheetGalleryBuilder
{
    private const int XlScreen = 1;
    private const int XlBitmap = 2;

    private readonly WorkbookSnapshotProvider _snapshotProvider;
    private readonly IDiagnosticLog _log;

    internal WorksheetGalleryBuilder(WorkbookSnapshotProvider snapshotProvider, IDiagnosticLog? log = null)
    {
        _snapshotProvider = snapshotProvider ?? throw new ArgumentNullException(nameof(snapshotProvider));
        _log = log ?? NullDiagnosticLog.Instance;
    }

    internal PreviewGallery? Build(
        ExcelInterop.Application app,
        ClickTargetRecord target,
        bool includeWpsDispImg,
        WorkbookSnapshotLease? existingLease = null)
    {
        WorkbookSnapshotLease? lease = existingLease;
        try
        {
            var workbook = app.ActiveWorkbook;
            if (workbook is null)
            {
                lease?.Dispose();
                return null;
            }

            var sheet = ResolveTargetWorksheet(workbook, target.SheetName);
            if (sheet is null)
            {
                lease?.Dispose();
                return null;
            }

            lease ??= _snapshotProvider.AcquireSnapshot(workbook, includeWpsDispImg);
            var extracted = lease?.Extractor.ExtractSheet(sheet.Name, includeWpsDispImg);

            var entries = new List<GalleryBuildEntry>();

            // 1. Collect all visible floating picture shapes from live sheet
            var liveFloatingShapes = EnumerateLiveFloatingShapes(sheet, target);
            var ooxmlFloatingById = new Dictionary<int, ExtractedFloatingImage>();
            var ooxmlFloatingByName = new Dictionary<string, List<ExtractedFloatingImage>>(StringComparer.OrdinalIgnoreCase);
            if (extracted is not null)
            {
                foreach (var f in extracted.FloatingImages)
                {
                    if (f.ShapeId > 0 && !ooxmlFloatingById.ContainsKey(f.ShapeId))
                    {
                        ooxmlFloatingById[f.ShapeId] = f;
                    }

                    if (!string.IsNullOrEmpty(f.ShapeName))
                    {
                        if (!ooxmlFloatingByName.TryGetValue(f.ShapeName, out var list))
                        {
                            list = new List<ExtractedFloatingImage>();
                            ooxmlFloatingByName[f.ShapeName] = list;
                        }

                        list.Add(f);
                    }
                }
            }

            foreach (var liveShape in liveFloatingShapes)
            {
                var matchedOoxml = MatchOoxmlFloatingShape(liveShape, ooxmlFloatingById, ooxmlFloatingByName);
                var altText = !string.IsNullOrEmpty(liveShape.AltText)
                    ? liveShape.AltText
                    : matchedOoxml?.AltText ?? string.Empty;

                var isTriggered = target.Kind == HitTargetKind.FloatingShape &&
                                  ((target.ShapeId > 0 && target.ShapeId == liveShape.ShapeId) ||
                                   (!string.IsNullOrEmpty(target.ShapeName) &&
                                    string.Equals(target.ShapeName, liveShape.ShapeName, StringComparison.OrdinalIgnoreCase)));

                var bytesLoader = CreateFloatingBytesLoader(lease, liveShape, matchedOoxml, isTriggered);
                if (bytesLoader is null)
                {
                    continue;
                }

                var label = string.IsNullOrWhiteSpace(liveShape.ShapeName)
                    ? $"Picture {liveShape.ShapeId}"
                    : liveShape.ShapeName;
                var suggestedName = $"{sheet.Name}_{label}";

                var item = new PreviewImageItem(
                    id: $"shape:{liveShape.ShapeId}:{liveShape.ShapeName}",
                    displayLabel: label,
                    suggestedFileName: suggestedName,
                    altText: altText,
                    anchorRow: liveShape.AnchorRow,
                    anchorColumn: liveShape.AnchorColumn,
                    topPoint: liveShape.TopPoint,
                    leftPoint: liveShape.LeftPoint,
                    bytesLoader: bytesLoader);

                entries.Add(new GalleryBuildEntry(item, isTriggered));
            }

            // 2. Collect all visible embedded cell images from OOXML snapshot
            if (extracted is not null)
            {
                foreach (var cellImg in extracted.CellImages)
                {
                    var isTriggered = target.Kind == HitTargetKind.EmbeddedCell &&
                                      string.Equals(target.CellAddress, cellImg.CellAddress, StringComparison.OrdinalIgnoreCase);

                    var cellInfo = InspectLiveCell(sheet, cellImg.CellAddress);
                    if (cellInfo.IsHidden && !isTriggered)
                    {
                        continue;
                    }

                    Func<byte[]?>? bytesLoader = null;
                    if (!string.IsNullOrEmpty(cellImg.MediaZipPath) && lease is not null)
                    {
                        var capturedPath = cellImg.MediaZipPath!;
                        bytesLoader = () => lease.ReadEntryBytes(capturedPath);
                    }
                    else if (isTriggered && cellInfo.Range is not null)
                    {
                        var capturedBytes = CaptureRangeBytesViaClipboard(cellInfo.Range);
                        if (capturedBytes is not null)
                        {
                            bytesLoader = () => capturedBytes;
                        }
                    }

                    if (bytesLoader is null)
                    {
                        continue;
                    }

                    var item = new PreviewImageItem(
                        id: $"cell:{cellImg.CellAddress}",
                        displayLabel: cellImg.CellAddress,
                        suggestedFileName: $"{sheet.Name}_{cellImg.CellAddress}",
                        altText: cellImg.AltText,
                        anchorRow: cellImg.Row,
                        anchorColumn: cellImg.Column,
                        topPoint: cellInfo.TopPoint,
                        leftPoint: cellInfo.LeftPoint,
                        bytesLoader: bytesLoader);

                    entries.Add(new GalleryBuildEntry(item, isTriggered));
                }
            }

            // Fallback: if triggered cell wasn't in OOXML snapshot (e.g., fresh uncached =IMAGE() formula), capture triggered cell directly.
            if (target.Kind == HitTargetKind.EmbeddedCell &&
                !entries.Exists(e => e.IsTriggered) &&
                !string.IsNullOrEmpty(target.CellAddress))
            {
                var cellInfo = InspectLiveCell(sheet, target.CellAddress);
                if (cellInfo.Range is not null)
                {
                    var capturedBytes = CaptureRangeBytesViaClipboard(cellInfo.Range);
                    if (capturedBytes is not null &&
                        OoxmlWorkbookImageExtractor.TryParseCellReference(target.CellAddress, out var r, out var c))
                    {
                        var fallbackItem = new PreviewImageItem(
                            id: $"cell:{target.CellAddress}",
                            displayLabel: target.CellAddress,
                            suggestedFileName: $"{sheet.Name}_{target.CellAddress}",
                            altText: string.Empty,
                            anchorRow: r,
                            anchorColumn: c,
                            topPoint: cellInfo.TopPoint,
                            leftPoint: cellInfo.LeftPoint,
                            bytesLoader: () => capturedBytes);
                        entries.Add(new GalleryBuildEntry(fallbackItem, isTriggered: true));
                    }
                }
            }

            if (entries.Count == 0)
            {
                lease?.Dispose();
                return null;
            }

            entries.Sort(CompareEntries);
            var startIndex = entries.FindIndex(e => e.IsTriggered);
            if (startIndex < 0)
            {
                startIndex = 0;
            }

            var items = new List<PreviewImageItem>(entries.Count);
            foreach (var entry in entries)
            {
                items.Add(entry.Item);
            }

            return new PreviewGallery(sheet.Name, items, startIndex, lease);
        }
        catch (Exception ex)
        {
            lease?.Dispose();
            _log.Error("Failed to build worksheet image gallery.", ex);
            return null;
        }
    }

    private static int CompareEntries(GalleryBuildEntry a, GalleryBuildEntry b)
    {
        var cmp = a.Item.AnchorRow.CompareTo(b.Item.AnchorRow);
        if (cmp != 0) return cmp;

        cmp = a.Item.AnchorColumn.CompareTo(b.Item.AnchorColumn);
        if (cmp != 0) return cmp;

        cmp = a.Item.TopPoint.CompareTo(b.Item.TopPoint);
        if (cmp != 0) return cmp;

        cmp = a.Item.LeftPoint.CompareTo(b.Item.LeftPoint);
        if (cmp != 0) return cmp;

        return string.Compare(a.Item.DisplayLabel, b.Item.DisplayLabel, StringComparison.OrdinalIgnoreCase);
    }

    private static ExcelInterop.Worksheet? ResolveTargetWorksheet(ExcelInterop.Workbook workbook, string targetSheetName)
    {
        try
        {
            if (workbook.ActiveSheet is ExcelInterop.Worksheet active &&
                (string.IsNullOrEmpty(targetSheetName) ||
                 string.Equals(active.Name, targetSheetName, StringComparison.OrdinalIgnoreCase)))
            {
                return active;
            }

            if (!string.IsNullOrEmpty(targetSheetName))
            {
                return workbook.Worksheets[targetSheetName] as ExcelInterop.Worksheet;
            }
        }
        catch
        {
        }

        return workbook.ActiveSheet as ExcelInterop.Worksheet;
    }

    private static List<LiveFloatingShape> EnumerateLiveFloatingShapes(ExcelInterop.Worksheet sheet, ClickTargetRecord target)
    {
        var result = new List<LiveFloatingShape>();
        try
        {
            foreach (ExcelInterop.Shape shape in sheet.Shapes)
            {
                CollectLiveShapesRecursive(shape, target, result);
            }
        }
        catch
        {
        }

        return result;
    }

    private static void CollectLiveShapesRecursive(ExcelInterop.Shape shape, ClickTargetRecord target, List<LiveFloatingShape> result)
    {
        try
        {
            if ((int)shape.Visible == 0)
            {
                return;
            }

            var shapeType = ExcelHitTester.GetShapeType(shape);
            if (shapeType == ExcelHitTester.MsoPicture || shapeType == ExcelHitTester.MsoLinkedPicture)
            {
                var shapeId = shape.ID;
                var shapeName = shape.Name ?? string.Empty;
                var isTriggered = target.Kind == HitTargetKind.FloatingShape &&
                                  ((target.ShapeId > 0 && target.ShapeId == shapeId) ||
                                   (!string.IsNullOrEmpty(target.ShapeName) &&
                                    string.Equals(target.ShapeName, shapeName, StringComparison.OrdinalIgnoreCase)));

                // AutoFilter collapses xlMoveAndSize floating pictures inside filtered-out rows to Height == 0.
                if (!isTriggered && (shape.Width <= 0.5 || shape.Height <= 0.5))
                {
                    return;
                }

                var row = 1;
                var col = 1;
                try
                {
                    var topLeft = shape.TopLeftCell;
                    row = topLeft.Row;
                    col = topLeft.Column;
                }
                catch
                {
                }

                string? linkPath = null;
                if (shapeType == ExcelHitTester.MsoLinkedPicture)
                {
                    try
                    {
                        dynamic linkFmt = shape.LinkFormat;
                        linkPath = linkFmt?.SourceFullName as string;
                    }
                    catch
                    {
                    }
                }

                var altText = string.Empty;
                try
                {
                    altText = shape.AlternativeText ?? string.Empty;
                }
                catch
                {
                }

                result.Add(new LiveFloatingShape(
                    shapeId,
                    shapeName,
                    row,
                    col,
                    shape.Top,
                    shape.Left,
                    altText,
                    linkPath,
                    shape));
                return;
            }

            if (shapeType == ExcelHitTester.MsoGroup)
            {
                foreach (ExcelInterop.Shape child in shape.GroupItems)
                {
                    CollectLiveShapesRecursive(child, target, result);
                }
            }
        }
        catch
        {
        }
    }

    private static ExtractedFloatingImage? MatchOoxmlFloatingShape(
        LiveFloatingShape liveShape,
        Dictionary<int, ExtractedFloatingImage> byId,
        Dictionary<string, List<ExtractedFloatingImage>> byName)
    {
        if (liveShape.ShapeId > 0 && byId.TryGetValue(liveShape.ShapeId, out var idMatch))
        {
            return idMatch;
        }

        if (!string.IsNullOrEmpty(liveShape.ShapeName) &&
            byName.TryGetValue(liveShape.ShapeName, out var candidates))
        {
            if (candidates.Count == 1)
            {
                return candidates[0];
            }

            foreach (var c in candidates)
            {
                if (c.AnchorRow == liveShape.AnchorRow && c.AnchorColumn == liveShape.AnchorColumn)
                {
                    return c;
                }
            }

            if (candidates.Count > 0)
            {
                return candidates[0];
            }
        }

        return null;
    }

    private static Func<byte[]?>? CreateFloatingBytesLoader(
        WorkbookSnapshotLease? lease,
        LiveFloatingShape liveShape,
        ExtractedFloatingImage? ooxmlMatch,
        bool isTriggered)
    {
        if (lease is not null && ooxmlMatch is not null && !string.IsNullOrEmpty(ooxmlMatch.MediaZipPath))
        {
            var zipPath = ooxmlMatch.MediaZipPath!;
            return () => lease.ReadEntryBytes(zipPath);
        }

        var externalPath = !string.IsNullOrEmpty(liveShape.LinkSourceFullName)
            ? liveShape.LinkSourceFullName
            : ooxmlMatch?.ExternalTarget;

        if (!string.IsNullOrEmpty(externalPath) && File.Exists(externalPath))
        {
            var capturedFile = externalPath!;
            return () => File.ReadAllBytes(capturedFile);
        }

        // Legacy .xls/.xlsb fallback or uncached shape: capture synchronously on Excel thread
        if (lease is null || isTriggered)
        {
            var captured = CaptureShapeBytesViaClipboard(liveShape.ComShape);
            if (captured is not null)
            {
                return () => captured;
            }
        }

        return null;
    }

    private static (bool IsHidden, double TopPoint, double LeftPoint, ExcelInterop.Range? Range) InspectLiveCell(
        ExcelInterop.Worksheet sheet,
        string cellAddress)
    {
        try
        {
            var range = sheet.Range[cellAddress];
            var rowHidden = range.EntireRow.Hidden is bool rh && rh;
            var colHidden = range.EntireColumn.Hidden is bool ch && ch;
            var topPt = Convert.ToDouble(range.Top);
            var leftPt = Convert.ToDouble(range.Left);
            return (rowHidden || colHidden, topPt, leftPt, range);
        }
        catch
        {
            return (false, 0, 0, null);
        }
    }

    private static byte[]? CaptureShapeBytesViaClipboard(ExcelInterop.Shape shape)
    {
        try
        {
            shape.CopyPicture((ExcelInterop.XlPictureAppearance)XlScreen, (ExcelInterop.XlCopyPictureFormat)XlBitmap);
            return ReadClipboardImageAsPngBytes();
        }
        catch
        {
            return null;
        }
    }

    private static byte[]? CaptureRangeBytesViaClipboard(ExcelInterop.Range range)
    {
        try
        {
            range.CopyPicture((ExcelInterop.XlPictureAppearance)XlScreen, (ExcelInterop.XlCopyPictureFormat)XlBitmap);
            return ReadClipboardImageAsPngBytes();
        }
        catch
        {
            return null;
        }
    }

    private static byte[]? ReadClipboardImageAsPngBytes()
    {
        try
        {
            if (Clipboard.ContainsData("PNG"))
            {
                if (Clipboard.GetData("PNG") is MemoryStream pngMs)
                {
                    return pngMs.ToArray();
                }
            }

            if (Clipboard.ContainsImage())
            {
                using var image = Clipboard.GetImage();
                if (image is not null)
                {
                    using var ms = new MemoryStream();
                    image.Save(ms, ImageFormat.Png);
                    return ms.ToArray();
                }
            }
        }
        catch
        {
        }

        return null;
    }

    private sealed class LiveFloatingShape
    {
        internal LiveFloatingShape(
            int shapeId,
            string shapeName,
            int anchorRow,
            int anchorColumn,
            double topPoint,
            double leftPoint,
            string altText,
            string? linkSourceFullName,
            ExcelInterop.Shape comShape)
        {
            ShapeId = shapeId;
            ShapeName = shapeName;
            AnchorRow = anchorRow;
            AnchorColumn = anchorColumn;
            TopPoint = topPoint;
            LeftPoint = leftPoint;
            AltText = altText;
            LinkSourceFullName = linkSourceFullName;
            ComShape = comShape;
        }

        internal int ShapeId { get; }
        internal string ShapeName { get; }
        internal int AnchorRow { get; }
        internal int AnchorColumn { get; }
        internal double TopPoint { get; }
        internal double LeftPoint { get; }
        internal string AltText { get; }
        internal string? LinkSourceFullName { get; }
        internal ExcelInterop.Shape ComShape { get; }
    }

    private sealed class GalleryBuildEntry
    {
        internal GalleryBuildEntry(PreviewImageItem item, bool isTriggered)
        {
            Item = item;
            IsTriggered = isTriggered;
        }

        internal PreviewImageItem Item { get; }
        internal bool IsTriggered { get; }
    }
}
