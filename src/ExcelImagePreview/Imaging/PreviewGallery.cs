using System;
using System.Collections.Generic;

namespace ExcelImagePreview.Imaging;

internal sealed class PreviewGallery : IDisposable
{
    private readonly IDisposable? _backingLease;
    private bool _disposed;

    internal PreviewGallery(
        string sheetName,
        IReadOnlyList<PreviewImageItem> items,
        int startIndex,
        IDisposable? backingLease = null)
    {
        SheetName = sheetName ?? string.Empty;
        Items = items ?? throw new ArgumentNullException(nameof(items));
        StartIndex = items.Count == 0
            ? 0
            : Math.Max(0, Math.Min(startIndex, items.Count - 1));
        _backingLease = backingLease;
    }

    internal string SheetName { get; }
    internal IReadOnlyList<PreviewImageItem> Items { get; }
    internal int StartIndex { get; }
    internal int Count => Items.Count;

    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;
        _backingLease?.Dispose();
    }
}
