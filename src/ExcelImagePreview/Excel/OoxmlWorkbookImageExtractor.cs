using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace ExcelImagePreview.Excel;

internal enum ExtractedImageSourceKind
{
    FloatingPicture = 1,
    NativeLocalImage = 2,
    WpsDispImg = 3,
    FormulaWebImage = 4
}

internal sealed class ExtractedCellImage
{
    internal ExtractedCellImage(
        string cellAddress,
        int row,
        int column,
        string? mediaZipPath,
        string? externalUrl,
        string altText,
        ExtractedImageSourceKind kind)
    {
        CellAddress = cellAddress;
        Row = row;
        Column = column;
        MediaZipPath = mediaZipPath;
        ExternalUrl = externalUrl;
        AltText = altText ?? string.Empty;
        Kind = kind;
    }

    internal string CellAddress { get; }
    internal int Row { get; }
    internal int Column { get; }
    internal string? MediaZipPath { get; }
    internal string? ExternalUrl { get; }
    internal string AltText { get; }
    internal ExtractedImageSourceKind Kind { get; }
}

internal sealed class ExtractedFloatingImage
{
    internal ExtractedFloatingImage(
        int shapeId,
        string shapeName,
        int anchorRow,
        int anchorColumn,
        long offsetY,
        long offsetX,
        string? mediaZipPath,
        string? externalTarget,
        string altText,
        bool isHidden)
    {
        ShapeId = shapeId;
        ShapeName = shapeName ?? string.Empty;
        AnchorRow = anchorRow;
        AnchorColumn = anchorColumn;
        OffsetY = offsetY;
        OffsetX = offsetX;
        MediaZipPath = mediaZipPath;
        ExternalTarget = externalTarget;
        AltText = altText ?? string.Empty;
        IsHidden = isHidden;
    }

    internal int ShapeId { get; }
    internal string ShapeName { get; }
    internal int AnchorRow { get; }
    internal int AnchorColumn { get; }
    internal long OffsetY { get; }
    internal long OffsetX { get; }
    internal string? MediaZipPath { get; }
    internal string? ExternalTarget { get; }
    internal string AltText { get; }
    internal bool IsHidden { get; }
}

internal sealed class SheetImageExtractionResult
{
    internal SheetImageExtractionResult(
        IReadOnlyList<ExtractedCellImage> cellImages,
        IReadOnlyList<ExtractedFloatingImage> floatingImages)
    {
        CellImages = cellImages;
        FloatingImages = floatingImages;
    }

    internal IReadOnlyList<ExtractedCellImage> CellImages { get; }
    internal IReadOnlyList<ExtractedFloatingImage> FloatingImages { get; }
}

internal sealed class OoxmlWorkbookImageExtractor
{
    private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly Regex CellRefRegex = new Regex(@"^([A-Za-z]+)(\d+)$", RegexOptions.Compiled);
    private static readonly Regex DispImgFormulaRegex = new Regex(
        @"(?:_xlfn\.)?DISPIMG\s*\(\s*[""']([^""']+)[""']",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex ImageFormulaRegex = new Regex(
        @"(?:^|[=+\s(,;])(?:_xlfn\.)?IMAGE\s*\(",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex ImageUrlLiteralRegex = new Regex(
        @"(?:_xlfn\.)?IMAGE\s*\(\s*[""']([^""']+)[""']",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private readonly Dictionary<string, ZipArchiveEntry> _entries;
    private readonly Dictionary<string, string> _sheetNameToPath;
    private readonly Dictionary<int, RichValueImageInfo> _vmToRichImage;
    private readonly Dictionary<string, string> _wpsDispImgToMedia;

    private OoxmlWorkbookImageExtractor(
        Dictionary<string, ZipArchiveEntry> entries,
        Dictionary<string, string> sheetNameToPath,
        Dictionary<int, RichValueImageInfo> vmToRichImage,
        Dictionary<string, string> wpsDispImgToMedia)
    {
        _entries = entries;
        _sheetNameToPath = sheetNameToPath;
        _vmToRichImage = vmToRichImage;
        _wpsDispImgToMedia = wpsDispImgToMedia;
    }

    internal static OoxmlWorkbookImageExtractor Parse(ZipArchive archive, bool includeWpsDispImg = true)
    {
        if (archive is null)
        {
            throw new ArgumentNullException(nameof(archive));
        }

        var entries = OoxmlPathResolver.BuildEntryIndex(archive);
        var sheetPaths = ParseSheetMap(entries);
        var vmMap = ParseRichValueImageMap(entries);
        var wpsMap = includeWpsDispImg
            ? ParseWpsCellImages(entries)
            : new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        return new OoxmlWorkbookImageExtractor(entries, sheetPaths, vmMap, wpsMap);
    }

    internal SheetImageExtractionResult ExtractSheet(string sheetName, bool includeWpsDispImg = true)
    {
        if (string.IsNullOrEmpty(sheetName) || !_sheetNameToPath.TryGetValue(sheetName, out var sheetPath))
        {
            return new SheetImageExtractionResult(
                Array.Empty<ExtractedCellImage>(),
                Array.Empty<ExtractedFloatingImage>());
        }

        var sheetDoc = LoadXml(entries: _entries, partPath: sheetPath);
        if (sheetDoc?.Root is null)
        {
            return new SheetImageExtractionResult(
                Array.Empty<ExtractedCellImage>(),
                Array.Empty<ExtractedFloatingImage>());
        }

        var cellImages = ExtractCellImages(sheetDoc.Root, includeWpsDispImg);
        var floatingImages = ExtractFloatingImages(sheetDoc.Root, sheetPath);
        return new SheetImageExtractionResult(cellImages, floatingImages);
    }

    internal bool TryGetImageCell(string sheetName, string cellAddress, bool includeWpsDispImg, out ExtractedCellImage? cellImage)
    {
        cellImage = null;
        if (string.IsNullOrWhiteSpace(sheetName) || string.IsNullOrWhiteSpace(cellAddress))
        {
            return false;
        }

        var normalizedAddr = cellAddress.Replace("$", string.Empty).Trim().ToUpperInvariant();
        var extracted = ExtractSheet(sheetName, includeWpsDispImg);
        foreach (var item in extracted.CellImages)
        {
            if (string.Equals(item.CellAddress, normalizedAddr, StringComparison.OrdinalIgnoreCase))
            {
                cellImage = item;
                return true;
            }
        }

        return false;
    }

    internal static bool IsDispImgFormula(string? formula) =>
        !string.IsNullOrWhiteSpace(formula) && DispImgFormulaRegex.IsMatch(formula);

    internal static bool IsImageFormula(string? formula) =>
        !string.IsNullOrWhiteSpace(formula) && ImageFormulaRegex.IsMatch(formula);

    internal static string? TryExtractDispImgId(string? formula)
    {
        if (string.IsNullOrWhiteSpace(formula))
        {
            return null;
        }

        var match = DispImgFormulaRegex.Match(formula);
        return match.Success ? match.Groups[1].Value : null;
    }

    private List<ExtractedCellImage> ExtractCellImages(XElement sheetRoot, bool includeWpsDispImg)
    {
        var results = new List<ExtractedCellImage>();
        foreach (var cell in sheetRoot.Descendants())
        {
            if (!string.Equals(cell.Name.LocalName, "c", StringComparison.Ordinal))
            {
                continue;
            }

            var cellRef = (string?)cell.Attribute("r");
            if (string.IsNullOrWhiteSpace(cellRef) || !TryParseCellReference(cellRef!, out var row, out var col))
            {
                continue;
            }

            var normalizedRef = cellRef!.ToUpperInvariant();
            string? formulaText = null;
            foreach (var child in cell.Elements())
            {
                if (string.Equals(child.Name.LocalName, "f", StringComparison.Ordinal))
                {
                    formulaText = child.Value;
                    break;
                }
            }

            if (includeWpsDispImg && !string.IsNullOrWhiteSpace(formulaText))
            {
                var dispImgId = TryExtractDispImgId(formulaText);
                if (!string.IsNullOrEmpty(dispImgId) &&
                    _wpsDispImgToMedia.TryGetValue(dispImgId!, out var wpsMediaPath))
                {
                    results.Add(new ExtractedCellImage(
                        normalizedRef,
                        row,
                        col,
                        wpsMediaPath,
                        null,
                        dispImgId!,
                        ExtractedImageSourceKind.WpsDispImg));
                    continue;
                }
            }

            var vmAttr = (string?)cell.Attribute("vm");
            if (!string.IsNullOrWhiteSpace(vmAttr) &&
                int.TryParse(vmAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out var vmIndex) &&
                _vmToRichImage.TryGetValue(vmIndex, out var richImage))
            {
                var kind = !string.IsNullOrWhiteSpace(formulaText) && IsImageFormula(formulaText)
                    ? ExtractedImageSourceKind.FormulaWebImage
                    : richImage.Kind;

                results.Add(new ExtractedCellImage(
                    normalizedRef,
                    row,
                    col,
                    richImage.MediaZipPath,
                    richImage.ExternalUrl,
                    richImage.AltText,
                    kind));
                continue;
            }

            if (!string.IsNullOrWhiteSpace(formulaText) && IsImageFormula(formulaText))
            {
                var urlMatch = ImageUrlLiteralRegex.Match(formulaText!);
                var url = urlMatch.Success ? urlMatch.Groups[1].Value : null;
                results.Add(new ExtractedCellImage(
                    normalizedRef,
                    row,
                    col,
                    null,
                    url,
                    string.Empty,
                    ExtractedImageSourceKind.FormulaWebImage));
            }
        }

        return results;
    }

    private List<ExtractedFloatingImage> ExtractFloatingImages(XElement sheetRoot, string sheetPath)
    {
        var results = new List<ExtractedFloatingImage>();
        var sheetRels = LoadRelationships(_entries, sheetPath);
        if (sheetRels.Count == 0)
        {
            return results;
        }

        foreach (var el in sheetRoot.Descendants())
        {
            if (!string.Equals(el.Name.LocalName, "drawing", StringComparison.Ordinal))
            {
                continue;
            }

            var relId = GetRelIdAttribute(el);
            if (string.IsNullOrEmpty(relId) ||
                !sheetRels.TryGetValue(relId!, out var relTarget) ||
                relTarget.IsExternal)
            {
                continue;
            }

            var drawingPath = relTarget.ResolvedTarget;
            var drawingDoc = LoadXml(_entries, drawingPath);
            if (drawingDoc?.Root is null)
            {
                continue;
            }

            var drawingRels = LoadRelationships(_entries, drawingPath);
            foreach (var anchor in drawingDoc.Root.Elements())
            {
                var anchorKind = anchor.Name.LocalName;
                if (anchorKind != "twoCellAnchor" &&
                    anchorKind != "oneCellAnchor" &&
                    anchorKind != "absoluteAnchor")
                {
                    continue;
                }

                ReadAnchorPosition(anchor, out var anchorRow, out var anchorCol, out var offsetY, out var offsetX);
                foreach (var child in anchor.Elements())
                {
                    CollectPicturesRecursive(
                        child,
                        drawingRels,
                        anchorRow,
                        anchorCol,
                        offsetY,
                        offsetX,
                        parentHidden: false,
                        results);
                }
            }
        }

        return results;
    }

    private void CollectPicturesRecursive(
        XElement element,
        Dictionary<string, RelationshipTarget> drawingRels,
        int anchorRow,
        int anchorCol,
        long offsetY,
        long offsetX,
        bool parentHidden,
        List<ExtractedFloatingImage> results)
    {
        var localName = element.Name.LocalName;
        if (localName == "pic")
        {
            var cNvPr = FindChildElement(FindChildElement(element, "nvPicPr"), "cNvPr");
            var shapeId = ParseIntAttr(cNvPr, "id");
            var shapeName = (string?)cNvPr?.Attribute("name") ?? string.Empty;
            var altText = (string?)cNvPr?.Attribute("descr") ?? string.Empty;
            var isHidden = parentHidden || IsTruthyAttr(cNvPr, "hidden");

            var blipFill = FindChildElement(element, "blipFill");
            var blip = FindChildElement(blipFill, "blip");
            if (blip is null)
            {
                return;
            }

            var embedId = GetAttributeByLocalName(blip, "embed");
            var linkId = GetAttributeByLocalName(blip, "link");

            string? mediaZipPath = null;
            string? externalTarget = null;

            if (!string.IsNullOrEmpty(embedId) &&
                drawingRels.TryGetValue(embedId!, out var embedTarget) &&
                !embedTarget.IsExternal &&
                _entries.ContainsKey(embedTarget.ResolvedTarget))
            {
                mediaZipPath = embedTarget.ResolvedTarget;
            }
            else if (!string.IsNullOrEmpty(linkId) &&
                     drawingRels.TryGetValue(linkId!, out var linkTarget))
            {
                externalTarget = linkTarget.RawTarget;
            }

            if (mediaZipPath is not null || !string.IsNullOrEmpty(externalTarget))
            {
                results.Add(new ExtractedFloatingImage(
                    shapeId,
                    shapeName,
                    anchorRow,
                    anchorCol,
                    offsetY,
                    offsetX,
                    mediaZipPath,
                    externalTarget,
                    altText,
                    isHidden));
            }

            return;
        }

        if (localName == "grpSp")
        {
            var grpNvPr = FindChildElement(FindChildElement(element, "nvGrpSpPr"), "cNvPr");
            var grpHidden = parentHidden || IsTruthyAttr(grpNvPr, "hidden");
            foreach (var child in element.Elements())
            {
                CollectPicturesRecursive(
                    child,
                    drawingRels,
                    anchorRow,
                    anchorCol,
                    offsetY,
                    offsetX,
                    grpHidden,
                    results);
            }
        }
    }

    private static Dictionary<string, string> ParseSheetMap(Dictionary<string, ZipArchiveEntry> entries)
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        const string workbookPath = "xl/workbook.xml";
        var workbookDoc = LoadXml(entries, workbookPath);
        if (workbookDoc?.Root is null)
        {
            return map;
        }

        var rels = LoadRelationships(entries, workbookPath);
        foreach (var sheet in workbookDoc.Root.Descendants())
        {
            if (!string.Equals(sheet.Name.LocalName, "sheet", StringComparison.Ordinal))
            {
                continue;
            }

            var name = (string?)sheet.Attribute("name");
            var relId = GetRelIdAttribute(sheet);
            if (!string.IsNullOrEmpty(name) &&
                !string.IsNullOrEmpty(relId) &&
                rels.TryGetValue(relId!, out var target) &&
                !target.IsExternal)
            {
                map[name!] = target.ResolvedTarget;
            }
        }

        return map;
    }

    private static Dictionary<int, RichValueImageInfo> ParseRichValueImageMap(Dictionary<string, ZipArchiveEntry> entries)
    {
        var result = new Dictionary<int, RichValueImageInfo>();
        var metadataDoc = LoadXml(entries, "xl/metadata.xml");
        var rvDoc = LoadXml(entries, "xl/richData/rdrichvalue.xml");
        var structDoc = LoadXml(entries, "xl/richData/rdrichvaluestructure.xml");
        const string richRelPath = "xl/richData/richValueRel.xml";
        var richRelDoc = LoadXml(entries, richRelPath);

        if (metadataDoc?.Root is null ||
            rvDoc?.Root is null ||
            structDoc?.Root is null ||
            richRelDoc?.Root is null)
        {
            return result;
        }

        var richRels = LoadRelationships(entries, richRelPath);
        var relIndexToTarget = new List<RelationshipTarget?>();
        foreach (var rel in richRelDoc.Root.Elements())
        {
            if (!string.Equals(rel.Name.LocalName, "rel", StringComparison.Ordinal))
            {
                continue;
            }

            var relId = GetRelIdAttribute(rel);
            if (!string.IsNullOrEmpty(relId) && richRels.TryGetValue(relId!, out var target))
            {
                relIndexToTarget.Add(target);
            }
            else
            {
                relIndexToTarget.Add(null);
            }
        }

        // Parse structures (0-based) to identify which structures represent images (_localImage / _webImage).
        var structures = new List<RichStructureSpec>();
        foreach (var sEl in structDoc.Root.Elements())
        {
            if (!string.Equals(sEl.Name.LocalName, "s", StringComparison.Ordinal))
            {
                continue;
            }

            var typeName = (string?)sEl.Attribute("t") ?? string.Empty;
            var relKeyIndex = -1;
            var altKeyIndex = -1;
            var webUrlKeyIndex = -1;
            var keyIdx = 0;

            foreach (var kEl in sEl.Elements())
            {
                if (!string.Equals(kEl.Name.LocalName, "k", StringComparison.Ordinal))
                {
                    continue;
                }

                var keyName = (string?)kEl.Attribute("n") ?? string.Empty;
                if (keyName.EndsWith("LocalImageIdentifier", StringComparison.OrdinalIgnoreCase) ||
                    keyName.EndsWith("WebImageIdentifier", StringComparison.OrdinalIgnoreCase))
                {
                    relKeyIndex = keyIdx;
                }
                else if (string.Equals(keyName, "AltText", StringComparison.OrdinalIgnoreCase) ||
                         string.Equals(keyName, "Text", StringComparison.OrdinalIgnoreCase))
                {
                    altKeyIndex = keyIdx;
                }
                else if (string.Equals(keyName, "Source", StringComparison.OrdinalIgnoreCase) ||
                         string.Equals(keyName, "WebImageUrl", StringComparison.OrdinalIgnoreCase))
                {
                    webUrlKeyIndex = keyIdx;
                }

                keyIdx++;
            }

            var isLocal = string.Equals(typeName, "_localImage", StringComparison.OrdinalIgnoreCase);
            var isWeb = string.Equals(typeName, "_webImage", StringComparison.OrdinalIgnoreCase);
            var isImage = isLocal || isWeb || relKeyIndex >= 0;

            structures.Add(new RichStructureSpec(isImage, isWeb, relKeyIndex, altKeyIndex, webUrlKeyIndex));
        }

        // Parse rdrichvalue <rv> elements (0-based).
        var richValues = new List<RichValueImageInfo?>();
        foreach (var rvEl in rvDoc.Root.Elements())
        {
            if (!string.Equals(rvEl.Name.LocalName, "rv", StringComparison.Ordinal))
            {
                continue;
            }

            var structIndex = ParseIntAttr(rvEl, "s", -1);
            if (structIndex < 0 || structIndex >= structures.Count || !structures[structIndex].IsImage)
            {
                richValues.Add(null);
                continue;
            }

            var spec = structures[structIndex];
            var values = new List<string>();
            foreach (var vEl in rvEl.Elements())
            {
                if (string.Equals(vEl.Name.LocalName, "v", StringComparison.Ordinal))
                {
                    values.Add(vEl.Value);
                }
            }

            string? mediaZipPath = null;
            if (spec.RelKeyIndex >= 0 &&
                spec.RelKeyIndex < values.Count &&
                int.TryParse(values[spec.RelKeyIndex], NumberStyles.Integer, CultureInfo.InvariantCulture, out var relIdx) &&
                relIdx >= 0 &&
                relIdx < relIndexToTarget.Count)
            {
                var relTarget = relIndexToTarget[relIdx];
                if (relTarget is not null &&
                    !relTarget.IsExternal &&
                    entries.ContainsKey(relTarget.ResolvedTarget))
                {
                    mediaZipPath = relTarget.ResolvedTarget;
                }
            }

            var altText = spec.AltKeyIndex >= 0 && spec.AltKeyIndex < values.Count
                ? values[spec.AltKeyIndex]
                : string.Empty;

            var webUrl = spec.WebUrlKeyIndex >= 0 && spec.WebUrlKeyIndex < values.Count
                ? values[spec.WebUrlKeyIndex]
                : null;

            if (mediaZipPath is not null || !string.IsNullOrEmpty(webUrl))
            {
                richValues.Add(new RichValueImageInfo(
                    mediaZipPath,
                    webUrl,
                    altText,
                    spec.IsWeb ? ExtractedImageSourceKind.FormulaWebImage : ExtractedImageSourceKind.NativeLocalImage));
            }
            else
            {
                richValues.Add(null);
            }
        }

        // Parse metadataTypes (1-based index for XLRICHVALUE)
        var richTypeIndices = new HashSet<int>();
        var metadataTypesEl = FindChildElement(metadataDoc.Root, "metadataTypes");
        if (metadataTypesEl is not null)
        {
            var typeOneBased = 1;
            foreach (var typeEl in metadataTypesEl.Elements())
            {
                if (string.Equals(typeEl.Name.LocalName, "metadataType", StringComparison.Ordinal))
                {
                    var typeName = (string?)typeEl.Attribute("name");
                    if (string.Equals(typeName, "XLRICHVALUE", StringComparison.Ordinal))
                    {
                        richTypeIndices.Add(typeOneBased);
                    }

                    typeOneBased++;
                }
            }
        }

        if (richTypeIndices.Count == 0)
        {
            return result;
        }

        // Parse futureMetadata[@name='XLRICHVALUE'] (0-based index -> rvb/@i)
        var futureRvIndices = new List<int>();
        foreach (var fmEl in metadataDoc.Root.Elements())
        {
            if (string.Equals(fmEl.Name.LocalName, "futureMetadata", StringComparison.Ordinal) &&
                string.Equals((string?)fmEl.Attribute("name"), "XLRICHVALUE", StringComparison.Ordinal))
            {
                foreach (var bkEl in fmEl.Elements())
                {
                    if (!string.Equals(bkEl.Name.LocalName, "bk", StringComparison.Ordinal))
                    {
                        continue;
                    }

                    var rvIdx = -1;
                    foreach (var desc in bkEl.Descendants())
                    {
                        if (string.Equals(desc.Name.LocalName, "rvb", StringComparison.Ordinal))
                        {
                            rvIdx = ParseIntAttr(desc, "i", -1);
                            break;
                        }
                    }

                    futureRvIndices.Add(rvIdx);
                }
            }
        }

        // Map 1-based valueMetadata <bk> to RichValueImageInfo
        var vmEl = FindChildElement(metadataDoc.Root, "valueMetadata");
        if (vmEl is null)
        {
            return result;
        }

        var vmOneBased = 1;
        foreach (var bkEl in vmEl.Elements())
        {
            if (!string.Equals(bkEl.Name.LocalName, "bk", StringComparison.Ordinal))
            {
                continue;
            }

            foreach (var rcEl in bkEl.Elements())
            {
                if (!string.Equals(rcEl.Name.LocalName, "rc", StringComparison.Ordinal))
                {
                    continue;
                }

                var tVal = ParseIntAttr(rcEl, "t", -1);
                var vVal = ParseIntAttr(rcEl, "v", -1);
                if (richTypeIndices.Contains(tVal) &&
                    vVal >= 0 &&
                    vVal < futureRvIndices.Count)
                {
                    var rvIdx = futureRvIndices[vVal];
                    if (rvIdx >= 0 && rvIdx < richValues.Count && richValues[rvIdx] is not null)
                    {
                        result[vmOneBased] = richValues[rvIdx]!;
                        break;
                    }
                }
            }

            vmOneBased++;
        }

        return result;
    }

    private static Dictionary<string, string> ParseWpsCellImages(Dictionary<string, ZipArchiveEntry> entries)
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        const string cellImagesPath = "xl/cellimages.xml";
        var doc = LoadXml(entries, cellImagesPath);
        if (doc?.Root is null)
        {
            return map;
        }

        var rels = LoadRelationships(entries, cellImagesPath);
        if (rels.Count == 0)
        {
            return map;
        }

        foreach (var cellImage in doc.Root.Descendants())
        {
            if (!string.Equals(cellImage.Name.LocalName, "cellImage", StringComparison.Ordinal))
            {
                continue;
            }

            string? imageId = null;
            string? embedId = null;
            foreach (var desc in cellImage.Descendants())
            {
                if (imageId is null && string.Equals(desc.Name.LocalName, "cNvPr", StringComparison.Ordinal))
                {
                    imageId = (string?)desc.Attribute("name");
                }
                else if (embedId is null && string.Equals(desc.Name.LocalName, "blip", StringComparison.Ordinal))
                {
                    embedId = GetAttributeByLocalName(desc, "embed");
                }

                if (imageId is not null && embedId is not null)
                {
                    break;
                }
            }

            if (!string.IsNullOrEmpty(imageId) &&
                !string.IsNullOrEmpty(embedId) &&
                rels.TryGetValue(embedId!, out var target) &&
                !target.IsExternal &&
                entries.ContainsKey(target.ResolvedTarget))
            {
                map[imageId!] = target.ResolvedTarget;
            }
        }

        return map;
    }

    private static Dictionary<string, RelationshipTarget> LoadRelationships(
        Dictionary<string, ZipArchiveEntry> entries,
        string sourcePartPath)
    {
        var result = new Dictionary<string, RelationshipTarget>(StringComparer.OrdinalIgnoreCase);
        var relsPath = OoxmlPathResolver.GetRelsPath(sourcePartPath);
        var doc = LoadXml(entries, relsPath);
        if (doc?.Root is null)
        {
            return result;
        }

        foreach (var rel in doc.Root.Elements())
        {
            if (!string.Equals(rel.Name.LocalName, "Relationship", StringComparison.Ordinal))
            {
                continue;
            }

            var id = (string?)rel.Attribute("Id");
            var rawTarget = (string?)rel.Attribute("Target");
            var targetMode = (string?)rel.Attribute("TargetMode");
            if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(rawTarget))
            {
                continue;
            }

            var isExternal = string.Equals(targetMode, "External", StringComparison.OrdinalIgnoreCase);
            var resolved = isExternal ? rawTarget! : OoxmlPathResolver.ResolveTarget(sourcePartPath, rawTarget!);
            result[id!] = new RelationshipTarget(rawTarget!, resolved, isExternal);
        }

        return result;
    }

    private static XDocument? LoadXml(Dictionary<string, ZipArchiveEntry> entries, string partPath)
    {
        var normalized = OoxmlPathResolver.NormalizeZipPath(partPath);
        if (!entries.TryGetValue(normalized, out var entry))
        {
            return null;
        }

        using var stream = entry.Open();
        return XDocument.Load(stream, LoadOptions.None);
    }

    private static void ReadAnchorPosition(
        XElement anchor,
        out int anchorRow,
        out int anchorCol,
        out long offsetY,
        out long offsetX)
    {
        anchorRow = 1;
        anchorCol = 1;
        offsetY = 0;
        offsetX = 0;

        var fromEl = FindChildElement(anchor, "from");
        if (fromEl is not null)
        {
            anchorRow = ParseChildInt(fromEl, "row", 0) + 1;
            anchorCol = ParseChildInt(fromEl, "col", 0) + 1;
            offsetY = ParseChildLong(fromEl, "rowOff", 0);
            offsetX = ParseChildLong(fromEl, "colOff", 0);
            return;
        }

        var posEl = FindChildElement(anchor, "pos");
        if (posEl is not null)
        {
            offsetX = ParseLongAttr(posEl, "x", 0);
            offsetY = ParseLongAttr(posEl, "y", 0);
        }
    }

    internal static bool TryParseCellReference(string cellRef, out int row, out int col)
    {
        row = 0;
        col = 0;
        var clean = cellRef.Replace("$", string.Empty).Trim();
        var match = CellRefRegex.Match(clean);
        if (!match.Success)
        {
            return false;
        }

        var letters = match.Groups[1].Value.ToUpperInvariant();
        if (!int.TryParse(match.Groups[2].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out row) || row <= 0)
        {
            return false;
        }

        var columnNumber = 0;
        foreach (var ch in letters)
        {
            columnNumber = (columnNumber * 26) + (ch - 'A' + 1);
        }

        col = columnNumber;
        return col > 0;
    }

    private static XElement? FindChildElement(XElement? parent, string localName)
    {
        if (parent is null)
        {
            return null;
        }

        foreach (var child in parent.Elements())
        {
            if (string.Equals(child.Name.LocalName, localName, StringComparison.Ordinal))
            {
                return child;
            }
        }

        return null;
    }

    private static string? GetRelIdAttribute(XElement element)
    {
        var direct = (string?)element.Attribute(RelNs + "id");
        return !string.IsNullOrEmpty(direct) ? direct : GetAttributeByLocalName(element, "id");
    }

    private static string? GetAttributeByLocalName(XElement element, string localName)
    {
        foreach (var attr in element.Attributes())
        {
            if (string.Equals(attr.Name.LocalName, localName, StringComparison.Ordinal))
            {
                return attr.Value;
            }
        }

        return null;
    }

    private static int ParseChildInt(XElement parent, string localName, int fallback)
    {
        var child = FindChildElement(parent, localName);
        if (child is not null &&
            int.TryParse(child.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed))
        {
            return parsed;
        }

        return fallback;
    }

    private static long ParseChildLong(XElement parent, string localName, long fallback)
    {
        var child = FindChildElement(parent, localName);
        if (child is not null &&
            long.TryParse(child.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed))
        {
            return parsed;
        }

        return fallback;
    }

    private static int ParseIntAttr(XElement? element, string attrName, int fallback = 0)
    {
        var value = (string?)element?.Attribute(attrName);
        return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed)
            ? parsed
            : fallback;
    }

    private static long ParseLongAttr(XElement? element, string attrName, long fallback = 0)
    {
        var value = (string?)element?.Attribute(attrName);
        return long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed)
            ? parsed
            : fallback;
    }

    private static bool IsTruthyAttr(XElement? element, string attrName)
    {
        var value = (string?)element?.Attribute(attrName);
        return string.Equals(value, "1", StringComparison.Ordinal) ||
               string.Equals(value, "true", StringComparison.OrdinalIgnoreCase);
    }

    private sealed class RelationshipTarget
    {
        internal RelationshipTarget(string rawTarget, string resolvedTarget, bool isExternal)
        {
            RawTarget = rawTarget;
            ResolvedTarget = resolvedTarget;
            IsExternal = isExternal;
        }

        internal string RawTarget { get; }
        internal string ResolvedTarget { get; }
        internal bool IsExternal { get; }
    }

    private sealed class RichStructureSpec
    {
        internal RichStructureSpec(bool isImage, bool isWeb, int relKeyIndex, int altKeyIndex, int webUrlKeyIndex)
        {
            IsImage = isImage;
            IsWeb = isWeb;
            RelKeyIndex = relKeyIndex;
            AltKeyIndex = altKeyIndex;
            WebUrlKeyIndex = webUrlKeyIndex;
        }

        internal bool IsImage { get; }
        internal bool IsWeb { get; }
        internal int RelKeyIndex { get; }
        internal int AltKeyIndex { get; }
        internal int WebUrlKeyIndex { get; }
    }

    private sealed class RichValueImageInfo
    {
        internal RichValueImageInfo(
            string? mediaZipPath,
            string? externalUrl,
            string altText,
            ExtractedImageSourceKind kind)
        {
            MediaZipPath = mediaZipPath;
            ExternalUrl = externalUrl;
            AltText = altText;
            Kind = kind;
        }

        internal string? MediaZipPath { get; }
        internal string? ExternalUrl { get; }
        internal string AltText { get; }
        internal ExtractedImageSourceKind Kind { get; }
    }
}
