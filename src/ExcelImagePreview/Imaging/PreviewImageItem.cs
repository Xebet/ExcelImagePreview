using System;
using System.IO;
using System.Text;

namespace ExcelImagePreview.Imaging;

internal sealed class PreviewImageItem
{
    private readonly Func<byte[]?> _bytesLoader;
    private readonly object _sync = new object();
    private byte[]? _cachedBytes;
    private bool _loaded;

    internal PreviewImageItem(
        string id,
        string displayLabel,
        string suggestedFileName,
        string altText,
        int anchorRow,
        int anchorColumn,
        double topPoint,
        double leftPoint,
        Func<byte[]?> bytesLoader)
    {
        Id = id ?? string.Empty;
        DisplayLabel = displayLabel ?? string.Empty;
        SuggestedFileName = SanitizeFileName(suggestedFileName);
        AltText = altText ?? string.Empty;
        AnchorRow = anchorRow;
        AnchorColumn = anchorColumn;
        TopPoint = topPoint;
        LeftPoint = leftPoint;
        _bytesLoader = bytesLoader ?? throw new ArgumentNullException(nameof(bytesLoader));
    }

    internal string Id { get; }
    internal string DisplayLabel { get; }
    internal string SuggestedFileName { get; }
    internal string AltText { get; }
    internal int AnchorRow { get; }
    internal int AnchorColumn { get; }
    internal double TopPoint { get; }
    internal double LeftPoint { get; }

    internal byte[]? GetRawBytes()
    {
        lock (_sync)
        {
            if (!_loaded)
            {
                _cachedBytes = _bytesLoader();
                _loaded = true;
            }

            return _cachedBytes;
        }
    }

    internal static string SanitizeFileName(string name)
    {
        if (string.IsNullOrWhiteSpace(name))
        {
            return "excel-image";
        }

        var invalid = Path.GetInvalidFileNameChars();
        var sb = new StringBuilder(name.Length);
        foreach (var ch in name.Trim())
        {
            var isInvalid = false;
            foreach (var bad in invalid)
            {
                if (ch == bad)
                {
                    isInvalid = true;
                    break;
                }
            }

            sb.Append(isInvalid ? '_' : ch);
        }

        var cleaned = sb.ToString().Trim();
        return string.IsNullOrEmpty(cleaned) ? "excel-image" : cleaned;
    }
}
