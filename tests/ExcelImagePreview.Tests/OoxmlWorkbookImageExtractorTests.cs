using System.IO;
using System.IO.Compression;
using System.Text;
using ExcelImagePreview.Excel;
using Xunit;

namespace ExcelImagePreview.Tests;

public sealed class OoxmlWorkbookImageExtractorTests
{
    [Fact]
    public void ExtractSheet_ParsesFloatingNativeLocalImageWpsDispImgAndRejectsNonImageRichData()
    {
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteTextEntry(zip, "xl/workbook.xml", """
                <?xml version="1.0" encoding="utf-8"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets>
                    <sheet name="Gallery" sheetId="1" r:id="rId1"/>
                  </sheets>
                </workbook>
                """);

            WriteTextEntry(zip, "xl/_rels/workbook.xml.rels", """
                <?xml version="1.0" encoding="utf-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                </Relationships>
                """);

            WriteTextEntry(zip, "xl/worksheets/sheet1.xml", """
                <?xml version="1.0" encoding="utf-8"?>
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheetData>
                    <row r="2">
                      <c r="B2" t="e" vm="1"><v>#VALUE!</v></c>
                      <c r="C2" t="e" vm="2"><v>#VALUE!</v></c>
                    </row>
                    <row r="3">
                      <c r="D3" t="str"><f>DISPIMG("ID_WPS_001",1)</f><v/></c>
                      <c r="E3" t="str"><f>_xlfn.IMAGE("https://example.com/photo.png")</f><v/></c>
                    </row>
                  </sheetData>
                  <drawing r:id="rIdDrawing1"/>
                </worksheet>
                """);

            WriteTextEntry(zip, "xl/worksheets/_rels/sheet1.xml.rels", """
                <?xml version="1.0" encoding="utf-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdDrawing1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
                </Relationships>
                """);

            WriteTextEntry(zip, "xl/drawings/drawing1.xml", """
                <?xml version="1.0" encoding="utf-8"?>
                <xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                           xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <xdr:twoCellAnchor>
                    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                    <xdr:pic>
                      <xdr:nvPicPr><xdr:cNvPr id="101" name="FloatPic1" descr="Floating sample"/></xdr:nvPicPr>
                      <xdr:blipFill><a:blip r:embed="rIdImgFloat"/></xdr:blipFill>
                    </xdr:pic>
                  </xdr:twoCellAnchor>
                  <xdr:oneCellAnchor>
                    <xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                    <xdr:grpSp>
                      <xdr:nvGrpSpPr><xdr:cNvPr id="200" name="Group1"/></xdr:nvGrpSpPr>
                      <xdr:pic>
                        <xdr:nvPicPr><xdr:cNvPr id="201" name="GroupedPic" descr="Inside group"/></xdr:nvPicPr>
                        <xdr:blipFill><a:blip r:embed="rIdImgGroup"/></xdr:blipFill>
                      </xdr:pic>
                      <xdr:pic>
                        <xdr:nvPicPr><xdr:cNvPr id="202" name="HiddenPic" hidden="1"/></xdr:nvPicPr>
                        <xdr:blipFill><a:blip r:embed="rIdImgGroup"/></xdr:blipFill>
                      </xdr:pic>
                    </xdr:grpSp>
                  </xdr:oneCellAnchor>
                </xdr:wsDr>
                """);

            WriteTextEntry(zip, "xl/drawings/_rels/drawing1.xml.rels", """
                <?xml version="1.0" encoding="utf-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdImgFloat" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                  <Relationship Id="rIdImgGroup" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.jpg"/>
                </Relationships>
                """);

            // Native _localImage (vm=1) + Stocks non-image rich data (vm=2)
            WriteTextEntry(zip, "xl/metadata.xml", """
                <?xml version="1.0" encoding="utf-8"?>
                <metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <metadataTypes count="1">
                    <metadataType name="XLRICHVALUE" minSupportedVersion="120000"/>
                  </metadataTypes>
                  <futureMetadata name="XLRICHVALUE" count="2">
                    <bk><extLst><ext><rvb i="0"/></ext></extLst></bk>
                    <bk><extLst><ext><rvb i="1"/></ext></extLst></bk>
                  </futureMetadata>
                  <valueMetadata count="2">
                    <bk><rc t="1" v="0"/></bk>
                    <bk><rc t="1" v="1"/></bk>
                  </valueMetadata>
                </metadata>
                """);

            WriteTextEntry(zip, "xl/richData/rdrichvaluestructure.xml", """
                <?xml version="1.0" encoding="utf-8"?>
                <rvStructures xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata">
                  <s t="_localImage">
                    <k n="_rvRel:LocalImageIdentifier" t="i"/>
                    <k n="CalcOrigin" t="i"/>
                    <k n="Text" t="s"/>
                  </s>
                  <s t="_stocks">
                    <k n="Symbol" t="s"/>
                  </s>
                </rvStructures>
                """);

            WriteTextEntry(zip, "xl/richData/rdrichvalue.xml", """
                <?xml version="1.0" encoding="utf-8"?>
                <rvData xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata">
                  <rv s="0"><v>0</v><v>5</v><v>Cell product photo</v></rv>
                  <rv s="1"><v>MSFT</v></rv>
                </rvData>
                """);

            WriteTextEntry(zip, "xl/richData/richValueRel.xml", """
                <?xml version="1.0" encoding="utf-8"?>
                <richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel"
                               xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <rel r:id="rIdLocal1"/>
                </richValueRels>
                """);

            WriteTextEntry(zip, "xl/richData/_rels/richValueRel.xml.rels", """
                <?xml version="1.0" encoding="utf-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdLocal1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image3.png"/>
                </Relationships>
                """);

            // WPS cellimages.xml
            WriteTextEntry(zip, "xl/cellimages.xml", """
                <?xml version="1.0" encoding="utf-8"?>
                <etc:cellImages xmlns:etc="http://www.wps.cn/officeDocument/2017/etCustomData"
                                xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <etc:cellImage>
                    <xdr:pic>
                      <xdr:nvPicPr><xdr:cNvPr id="1" name="ID_WPS_001"/></xdr:nvPicPr>
                      <xdr:blipFill><a:blip r:embed="rIdWps1"/></xdr:blipFill>
                    </xdr:pic>
                  </etc:cellImage>
                </etc:cellImages>
                """);

            WriteTextEntry(zip, "xl/_rels/cellimages.xml.rels", """
                <?xml version="1.0" encoding="utf-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdWps1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image4.png"/>
                </Relationships>
                """);

            WriteBytesEntry(zip, "xl/media/image1.png", new byte[] { 1, 2, 3 });
            WriteBytesEntry(zip, "xl/media/image2.jpg", new byte[] { 4, 5, 6 });
            WriteBytesEntry(zip, "xl/media/image3.png", new byte[] { 7, 8, 9 });
            WriteBytesEntry(zip, "xl/media/image4.png", new byte[] { 10, 11, 12 });
        }

        ms.Position = 0;
        using var readZip = new ZipArchive(ms, ZipArchiveMode.Read);
        var extractor = OoxmlWorkbookImageExtractor.Parse(readZip, includeWpsDispImg: true);
        var sheet = extractor.ExtractSheet("Gallery", includeWpsDispImg: true);

        // Floating: FloatPic1, GroupedPic, HiddenPic (marked hidden)
        Assert.Equal(3, sheet.FloatingImages.Count);
        Assert.Equal("FloatPic1", sheet.FloatingImages[0].ShapeName);
        Assert.Equal("xl/media/image1.png", sheet.FloatingImages[0].MediaZipPath);
        Assert.False(sheet.FloatingImages[0].IsHidden);

        Assert.Equal("GroupedPic", sheet.FloatingImages[1].ShapeName);
        Assert.Equal("xl/media/image2.jpg", sheet.FloatingImages[1].MediaZipPath);
        Assert.Equal(6, sheet.FloatingImages[1].AnchorRow);
        Assert.Equal(5, sheet.FloatingImages[1].AnchorColumn);

        Assert.True(sheet.FloatingImages[2].IsHidden);

        // Embedded: B2 (_localImage), D3 (WpsDispImg), E3 (IMAGE formula). C2 (_stocks) MUST NOT appear!
        Assert.Equal(3, sheet.CellImages.Count);

        var b2 = sheet.CellImages[0];
        Assert.Equal("B2", b2.CellAddress);
        Assert.Equal(ExtractedImageSourceKind.NativeLocalImage, b2.Kind);
        Assert.Equal("xl/media/image3.png", b2.MediaZipPath);
        Assert.Equal("Cell product photo", b2.AltText);

        var d3 = sheet.CellImages[1];
        Assert.Equal("D3", d3.CellAddress);
        Assert.Equal(ExtractedImageSourceKind.WpsDispImg, d3.Kind);
        Assert.Equal("xl/media/image4.png", d3.MediaZipPath);

        var e3 = sheet.CellImages[2];
        Assert.Equal("E3", e3.CellAddress);
        Assert.Equal(ExtractedImageSourceKind.FormulaWebImage, e3.Kind);
        Assert.Equal("https://example.com/photo.png", e3.ExternalUrl);

        Assert.False(extractor.TryGetImageCell("Gallery", "C2", true, out _));
        Assert.True(extractor.TryGetImageCell("Gallery", "$B$2", true, out var lookupB2));
        Assert.Equal("xl/media/image3.png", lookupB2!.MediaZipPath);
    }

    private static void WriteTextEntry(ZipArchive zip, string path, string content)
    {
        var entry = zip.CreateEntry(path);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, new UTF8Encoding(false));
        writer.Write(content.TrimStart());
    }

    private static void WriteBytesEntry(ZipArchive zip, string path, byte[] bytes)
    {
        var entry = zip.CreateEntry(path);
        using var stream = entry.Open();
        stream.Write(bytes, 0, bytes.Length);
    }
}
