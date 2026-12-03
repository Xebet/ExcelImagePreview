using System;
using System.Collections.Generic;
using System.IO.Compression;

namespace ExcelImagePreview.Excel;

internal static class OoxmlPathResolver
{
    internal static string NormalizeZipPath(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            return string.Empty;
        }

        var unescaped = Uri.UnescapeDataString(path).Replace('\\', '/').Trim();
        var segments = unescaped.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
        var stack = new List<string>(segments.Length);

        foreach (var segment in segments)
        {
            if (segment == ".")
            {
                continue;
            }

            if (segment == "..")
            {
                if (stack.Count > 0)
                {
                    stack.RemoveAt(stack.Count - 1);
                }

                continue;
            }

            stack.Add(segment);
        }

        return string.Join("/", stack);
    }

    internal static string ResolveTarget(string sourcePartPath, string targetPath)
    {
        if (string.IsNullOrWhiteSpace(targetPath))
        {
            return string.Empty;
        }

        var unescaped = Uri.UnescapeDataString(targetPath).Replace('\\', '/').Trim();
        if (unescaped.StartsWith("/", StringComparison.Ordinal))
        {
            return NormalizeZipPath(unescaped);
        }

        var normalizedSource = NormalizeZipPath(sourcePartPath);
        var lastSlash = normalizedSource.LastIndexOf('/');
        var baseDir = lastSlash > 0 ? normalizedSource.Substring(0, lastSlash) : string.Empty;

        var combined = string.IsNullOrEmpty(baseDir)
            ? unescaped
            : baseDir + "/" + unescaped;

        return NormalizeZipPath(combined);
    }

    internal static string GetRelsPath(string partPath)
    {
        var normalized = NormalizeZipPath(partPath);
        var lastSlash = normalized.LastIndexOf('/');
        if (lastSlash < 0)
        {
            return "_rels/" + normalized + ".rels";
        }

        var dir = normalized.Substring(0, lastSlash);
        var file = normalized.Substring(lastSlash + 1);
        return $"{dir}/_rels/{file}.rels";
    }

    internal static Dictionary<string, ZipArchiveEntry> BuildEntryIndex(ZipArchive archive)
    {
        var index = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in archive.Entries)
        {
            var normalized = NormalizeZipPath(entry.FullName);
            if (!string.IsNullOrEmpty(normalized))
            {
                index[normalized] = entry;
            }
        }

        return index;
    }
}
