using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using ExcelImagePreview.Imaging;
using Xunit;

namespace ExcelImagePreview.Tests;

public sealed class ImageDecoderTests
{
    [Fact]
    public void TryDecode_DecodesPngAndJpegAccurately()
    {
        var pngBytes = CreateSolidPngBytes(120, 80, Color.SteelBlue);
        var png = ImageDecoder.TryDecode(pngBytes);
        Assert.NotNull(png);
        Assert.Equal(120, png!.PixelWidth);
        Assert.Equal(80, png.PixelHeight);
        Assert.Equal(".png", png.DetectedExtension);
        Assert.False(png.HasTransparentPixels);

        var jpgBytes = CreateJpegBytes(96, 64, Color.Coral, exifOrientation: null);
        var jpg = ImageDecoder.TryDecode(jpgBytes);
        Assert.NotNull(jpg);
        Assert.Equal(96, jpg!.PixelWidth);
        Assert.Equal(64, jpg.PixelHeight);
        Assert.Equal(".jpg", jpg.DetectedExtension);
        Assert.False(jpg.HasTransparentPixels);
    }

    [Fact]
    public void TryDecode_DetectsGenuineTransparencyOnlyWhenAlphaBelow255()
    {
        using var bmp = new Bitmap(64, 64, PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(Color.Transparent);
            using var brush = new SolidBrush(Color.Crimson);
            g.FillEllipse(brush, 8, 8, 48, 48);
        }

        using var ms = new MemoryStream();
        bmp.Save(ms, ImageFormat.Png);
        var decoded = ImageDecoder.TryDecode(ms.ToArray());

        Assert.NotNull(decoded);
        Assert.True(decoded!.HasTransparentPixels);
    }

    [Fact]
    public void TryDecode_AppliesExifOrientation6Rotation()
    {
        var rotatedBytes = CreateJpegBytes(100, 50, Color.DarkOliveGreen, exifOrientation: 6);
        var decoded = ImageDecoder.TryDecode(rotatedBytes);
        Assert.NotNull(decoded);
        Assert.Equal(50, decoded!.PixelWidth);
        Assert.Equal(100, decoded.PixelHeight);
    }

    [Fact]
    public void TryDecode_CorruptOrEmptyBytes_ReturnsNullSafely()
    {
        Assert.Null(ImageDecoder.TryDecode(null));
        Assert.Null(ImageDecoder.TryDecode(Array.Empty<byte>()));
        Assert.Null(ImageDecoder.TryDecode(new byte[] { 0x01, 0x02, 0x03, 0x04, 0x05 }));
    }

    private static byte[] CreateSolidPngBytes(int width, int height, Color color)
    {
        using var bmp = new Bitmap(width, height, PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(color);
        }

        using var ms = new MemoryStream();
        bmp.Save(ms, ImageFormat.Png);
        return ms.ToArray();
    }

    private static byte[] CreateJpegBytes(int width, int height, Color color, ushort? exifOrientation)
    {
        using var bmp = new Bitmap(width, height, PixelFormat.Format24bppRgb);
        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(color);
        }

        if (exifOrientation.HasValue)
        {
            var prop = (PropertyItem)System.Runtime.Serialization.FormatterServices.GetUninitializedObject(typeof(PropertyItem));
            prop.Id = 0x0112;
            prop.Type = 3;
            prop.Len = 2;
            prop.Value = BitConverter.GetBytes(exifOrientation.Value);
            bmp.SetPropertyItem(prop);
        }

        using var ms = new MemoryStream();
        bmp.Save(ms, ImageFormat.Jpeg);
        return ms.ToArray();
    }
}
