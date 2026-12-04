using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using ExcelImagePreview.Diagnostics;
using ExcelInterop = Microsoft.Office.Interop.Excel;

namespace ExcelImagePreview.Excel;

internal sealed class WorkbookSnapshotLease : IDisposable
{
    private readonly object _zipSync = new object();
    private readonly ZipArchive _archive;
    private readonly Stream _stream;
    private readonly Dictionary<string, ZipArchiveEntry> _entryIndex;
    private readonly string? _tempFileToDelete;
    private bool _disposed;

    internal WorkbookSnapshotLease(
        Stream stream,
        ZipArchive archive,
        OoxmlWorkbookImageExtractor extractor,
        string? tempFileToDelete)
    {
        _stream = stream;
        _archive = archive;
        _entryIndex = OoxmlPathResolver.BuildEntryIndex(archive);
        Extractor = extractor;
        _tempFileToDelete = tempFileToDelete;
    }

    internal OoxmlWorkbookImageExtractor Extractor { get; }

    internal byte[]? ReadEntryBytes(string zipPath)
    {
        if (string.IsNullOrWhiteSpace(zipPath))
        {
            return null;
        }

        var normalized = OoxmlPathResolver.NormalizeZipPath(zipPath);
        lock (_zipSync)
        {
            if (_disposed || !_entryIndex.TryGetValue(normalized, out var entry))
            {
                return null;
            }

            using var entryStream = entry.Open();
            using var ms = new MemoryStream();
            entryStream.CopyTo(ms);
            return ms.ToArray();
        }
    }

    public void Dispose()
    {
        lock (_zipSync)
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            try
            {
                _archive.Dispose();
            }
            catch
            {
            }

            try
            {
                _stream.Dispose();
            }
            catch
            {
            }
        }

        if (!string.IsNullOrEmpty(_tempFileToDelete))
        {
            try
            {
                if (File.Exists(_tempFileToDelete))
                {
                    File.Delete(_tempFileToDelete);
                }
            }
            catch
            {
            }
        }
    }
}

internal sealed class WorkbookSnapshotProvider
{
    private const int XlOpenXmlWorkbook = 51;
    private const int XlOpenXmlWorkbookMacroEnabled = 52;
    private const int XlOpenXmlTemplateMacroEnabled = 53;
    private const int XlOpenXmlTemplate = 54;
    private const int XlOpenXmlAddIn = 55;

    private readonly IDiagnosticLog _log;
    private readonly string _tempDirectory;
    private readonly object _probeCacheSync = new object();
    private string? _lastProbeCacheKey;
    private bool _lastProbeIncludeWps;
    private Dictionary<string, HashSet<string>>? _lastRichImageCellsBySheet;

    internal WorkbookSnapshotProvider(IDiagnosticLog? log = null, string? tempDirectory = null)
    {
        _log = log ?? NullDiagnosticLog.Instance;
        _tempDirectory = tempDirectory ?? Path.Combine(
            Path.GetTempPath(),
            "ExcelImagePreview",
            "snapshots");
        CleanupStaleSnapshots();
    }

    internal WorkbookSnapshotLease? AcquireSnapshot(ExcelInterop.Workbook workbook, bool includeWpsDispImg)
    {
        if (workbook is null)
        {
            return null;
        }

        try
        {
            if (TryGetSavedLocalOoxmlPath(workbook, out var localPath))
            {
                var lease = OpenFromPath(localPath!, includeWpsDispImg, deleteOnDispose: false);
                try
                {
                    if (workbook.ActiveSheet is ExcelInterop.Worksheet activeSheet)
                    {
                        UpdateProbeCacheForSheet(
                            BuildFileCacheKey(localPath!),
                            includeWpsDispImg,
                            activeSheet.Name,
                            lease.Extractor);
                    }
                }
                catch
                {
                }

                return lease;
            }

            if (!IsOpenXmlWorkbookFormat(workbook))
            {
                return null;
            }

            Directory.CreateDirectory(_tempDirectory);
            var tempPath = Path.Combine(_tempDirectory, "snap_" + Guid.NewGuid().ToString("N") + ".xlsx");
            workbook.SaveCopyAs(tempPath);

            if (!File.Exists(tempPath))
            {
                return null;
            }

            return OpenFromPath(tempPath, includeWpsDispImg, deleteOnDispose: true);
        }
        catch (Exception ex)
        {
            _log.Error("Failed to acquire workbook OOXML snapshot.", ex);
            return null;
        }
    }

    internal bool TryCheckSavedRichImageCell(
        ExcelInterop.Workbook workbook,
        string sheetName,
        string cellAddress,
        bool includeWpsDispImg,
        out bool isImage)
    {
        isImage = false;
        if (workbook is null || string.IsNullOrWhiteSpace(sheetName) || string.IsNullOrWhiteSpace(cellAddress))
        {
            return false;
        }

        var normalizedAddr = cellAddress.Replace("$", string.Empty).Trim().ToUpperInvariant();

        try
        {
            if (!TryGetSavedLocalOoxmlPath(workbook, out var localPath))
            {
                return false;
            }

            var key = BuildFileCacheKey(localPath!);
            if (TryCheckProbeCache(key, includeWpsDispImg, sheetName, normalizedAddr, out var cachedResult))
            {
                isImage = cachedResult;
                return true;
            }

            using var lease = OpenFromPath(localPath!, includeWpsDispImg, deleteOnDispose: false);
            var sheetCells = UpdateProbeCacheForSheet(key, includeWpsDispImg, sheetName, lease.Extractor);
            isImage = sheetCells.Contains(normalizedAddr);
            return true;
        }
        catch (Exception ex)
        {
            _log.Error("Failed to check saved rich image cell cache.", ex);
            return false;
        }
    }

    internal bool AcquireSnapshotAndConfirmRichImageCell(
        ExcelInterop.Workbook workbook,
        string sheetName,
        string cellAddress,
        bool includeWpsDispImg,
        out WorkbookSnapshotLease? lease)
    {
        lease = null;
        if (workbook is null || string.IsNullOrWhiteSpace(sheetName) || string.IsNullOrWhiteSpace(cellAddress))
        {
            return false;
        }

        var normalizedAddr = cellAddress.Replace("$", string.Empty).Trim().ToUpperInvariant();

        try
        {
            lease = AcquireSnapshot(workbook, includeWpsDispImg);
            if (lease is null)
            {
                return false;
            }

            if (lease.Extractor.TryGetImageCell(sheetName, normalizedAddr, includeWpsDispImg, out _))
            {
                return true;
            }

            lease.Dispose();
            lease = null;
            return false;
        }
        catch (Exception ex)
        {
            lease?.Dispose();
            lease = null;
            _log.Error("Failed to acquire snapshot and verify rich image cell.", ex);
            return false;
        }
    }

    internal bool IsConfirmedRichImageCell(
        ExcelInterop.Workbook workbook,
        string sheetName,
        string cellAddress,
        bool includeWpsDispImg)
    {
        if (TryCheckSavedRichImageCell(workbook, sheetName, cellAddress, includeWpsDispImg, out var savedResult))
        {
            return savedResult;
        }

        if (AcquireSnapshotAndConfirmRichImageCell(workbook, sheetName, cellAddress, includeWpsDispImg, out var lease))
        {
            lease?.Dispose();
            return true;
        }

        return false;
    }

    private WorkbookSnapshotLease OpenFromPath(string path, bool includeWpsDispImg, bool deleteOnDispose)
    {
        Stream? stream = null;
        ZipArchive? archive = null;
        try
        {
            stream = new FileStream(
                path,
                FileMode.Open,
                FileAccess.Read,
                FileShare.ReadWrite | FileShare.Delete);
            archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
            var extractor = OoxmlWorkbookImageExtractor.Parse(archive, includeWpsDispImg);
            return new WorkbookSnapshotLease(stream, archive, extractor, deleteOnDispose ? path : null);
        }
        catch
        {
            archive?.Dispose();
            stream?.Dispose();
            if (deleteOnDispose)
            {
                TryDeleteFile(path);
            }

            throw;
        }
    }

    private static bool TryGetSavedLocalOoxmlPath(ExcelInterop.Workbook workbook, out string? localPath)
    {
        localPath = null;
        try
        {
            if (!workbook.Saved)
            {
                return false;
            }

            var path = workbook.Path;
            var fullName = workbook.FullName;
            if (string.IsNullOrWhiteSpace(path) ||
                string.IsNullOrWhiteSpace(fullName) ||
                path.IndexOf("://", StringComparison.OrdinalIgnoreCase) >= 0 ||
                !IsOpenXmlWorkbookFormat(workbook) ||
                !File.Exists(fullName))
            {
                return false;
            }

            localPath = fullName;
            return true;
        }
        catch
        {
            return false;
        }
    }

    private static bool IsOpenXmlWorkbookFormat(ExcelInterop.Workbook workbook)
    {
        try
        {
            var format = (int)workbook.FileFormat;
            return format == XlOpenXmlWorkbook ||
                   format == XlOpenXmlWorkbookMacroEnabled ||
                   format == XlOpenXmlTemplateMacroEnabled ||
                   format == XlOpenXmlTemplate ||
                   format == XlOpenXmlAddIn;
        }
        catch
        {
            return false;
        }
    }

    private static string BuildFileCacheKey(string path)
    {
        var info = new FileInfo(path);
        return $"{path}|{info.LastWriteTimeUtc.Ticks}|{info.Length}";
    }

    private bool TryCheckProbeCache(
        string cacheKey,
        bool includeWpsDispImg,
        string sheetName,
        string normalizedAddr,
        out bool result)
    {
        lock (_probeCacheSync)
        {
            if (string.Equals(_lastProbeCacheKey, cacheKey, StringComparison.OrdinalIgnoreCase) &&
                _lastProbeIncludeWps == includeWpsDispImg &&
                _lastRichImageCellsBySheet is not null &&
                _lastRichImageCellsBySheet.TryGetValue(sheetName, out var sheetSet))
            {
                result = sheetSet.Contains(normalizedAddr);
                return true;
            }
        }

        result = false;
        return false;
    }

    internal void ClearProbeCache()
    {
        lock (_probeCacheSync)
        {
            _lastProbeCacheKey = null;
            _lastRichImageCellsBySheet = null;
        }
    }

    private HashSet<string> UpdateProbeCacheForSheet(
        string cacheKey,
        bool includeWpsDispImg,
        string sheetName,
        OoxmlWorkbookImageExtractor extractor)
    {
        var extracted = extractor.ExtractSheet(sheetName, includeWpsDispImg);
        var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var cell in extracted.CellImages)
        {
            set.Add(cell.CellAddress);
        }

        lock (_probeCacheSync)
        {
            if (!string.Equals(_lastProbeCacheKey, cacheKey, StringComparison.OrdinalIgnoreCase) ||
                _lastProbeIncludeWps != includeWpsDispImg ||
                _lastRichImageCellsBySheet is null)
            {
                _lastProbeCacheKey = cacheKey;
                _lastProbeIncludeWps = includeWpsDispImg;
                _lastRichImageCellsBySheet = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            }

            _lastRichImageCellsBySheet[sheetName] = set;
        }

        return set;
    }

    private void CleanupStaleSnapshots()
    {
        try
        {
            if (!Directory.Exists(_tempDirectory))
            {
                return;
            }

            var cutoff = DateTime.UtcNow.AddHours(-12);
            foreach (var file in Directory.GetFiles(_tempDirectory, "snap_*.xlsx"))
            {
                try
                {
                    if (File.GetLastWriteTimeUtc(file) < cutoff)
                    {
                        File.Delete(file);
                    }
                }
                catch
                {
                }
            }
        }
        catch
        {
        }
    }

    private static void TryDeleteFile(string path)
    {
        try
        {
            if (File.Exists(path))
            {
                File.Delete(path);
            }
        }
        catch
        {
        }
    }
}
