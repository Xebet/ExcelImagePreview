using ExcelImagePreview.Excel;
using Xunit;

namespace ExcelImagePreview.Tests;

public sealed class OoxmlPathResolverTests
{
    [Theory]
    [InlineData("xl/richData/richValueRel.xml", "../media/image1.png", "xl/media/image1.png")]
    [InlineData("xl/worksheets/sheet1.xml", "../drawings/drawing1.xml", "xl/drawings/drawing1.xml")]
    [InlineData("xl/workbook.xml", "/xl/worksheets/sheet2.xml", "xl/worksheets/sheet2.xml")]
    [InlineData("xl/workbook.xml", "worksheets/sheet1.xml", "xl/worksheets/sheet1.xml")]
    [InlineData("xl/drawings/drawing1.xml", "../media/photo%201.jpg", "xl/media/photo 1.jpg")]
    [InlineData("xl\\worksheets\\sheet1.xml", "..\\media\\img.png", "xl/media/img.png")]
    public void ResolveTarget_ResolvesRelativeAndRootedOoxmlPaths(string source, string target, string expected)
    {
        var actual = OoxmlPathResolver.ResolveTarget(source, target);
        Assert.Equal(expected, actual);
    }

    [Theory]
    [InlineData("xl/workbook.xml", "xl/_rels/workbook.xml.rels")]
    [InlineData("xl/worksheets/sheet1.xml", "xl/worksheets/_rels/sheet1.xml.rels")]
    [InlineData("workbook.xml", "_rels/workbook.xml.rels")]
    public void GetRelsPath_FormatsRelationshipPartPath(string partPath, string expectedRelsPath)
    {
        var actual = OoxmlPathResolver.GetRelsPath(partPath);
        Assert.Equal(expectedRelsPath, actual);
    }
}
