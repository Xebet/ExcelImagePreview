using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace ExcelImagePreview.Imaging;

internal sealed class DecodedImage
{
    internal DecodedImage(
        BitmapSource source,
        int pixelWidth,
        int pixelHeight,
        string detectedExtension,
        bool hasTransparentPixels)
    {
        Source = source;
        PixelWidth = pixelWidth;
        PixelHeight = pixelHeight;
        DetectedExtension = detectedExtension;
        HasTransparentPixels = hasTransparentPixels;
    }

    internal BitmapSource Source { get; }
    internal int PixelWidth { get; }
    internal int PixelHeight { get; }
    internal string DetectedExtension { get; }
    internal bool HasTransparentPixels { get; }
}

internal static class ImageDecoder
{
    private const int MaxMetafileDimension = 2048;

    internal static DecodedImage? TryDecode(byte[]? rawBytes)
    {
        if (rawBytes is null || rawBytes.Length < 4)
        {
            return null;
        }

        var ext = DetectExtension(rawBytes);

        if (ext == ".emf" || ext == ".wmf")
        {
            return TryDecodeMetafile(rawBytes, ext);
        }

        try
        {
            using var stream = new MemoryStream(rawBytes, writable: false);
            var decoder = BitmapDecoder.Create(
                stream,
                BitmapCreateOptions.PreservePixelFormat,
                BitmapCacheOption.OnLoad);

            if (decoder.Frames.Count == 0)
            {
                return null;
            }

            BitmapSource frame = decoder.Frames[0];
            frame = ApplyExifOrientationIfNeeded(frame, ext);

            if (!frame.IsFrozen && frame.CanFreeze)
            {
                frame.Freeze();
            }

            if (frame.PixelWidth <= 0 || frame.PixelHeight <= 0)
            {
                return null;
            }

            var hasTransparency = DetectHasTransparentPixels(frame);
            return new DecodedImage(frame, frame.PixelWidth, frame.PixelHeight, ext, hasTransparency);
        }
        catch
        {
            return TryDecodeViaGdiFallback(rawBytes, ext);
        }
    }

    internal static string DetectExtension(byte[] data)
    {
        if (data.Length >= 8 &&
            data[0] == 0x89 && data[1] == 0x50 && data[2] == 0x4E && data[3] == 0x47 &&
            data[4] == 0x0D && data[5] == 0x0A && data[6] == 0x1A && data[7] == 0x0A)
        {
            return ".png";
        }

        if (data.Length >= 3 && data[0] == 0xFF && data[1] == 0xD8 && data[2] == 0xFF)
        {
            return ".jpg";
        }

        if (data.Length >= 6 &&
            data[0] == 0x47 && data[1] == 0x49 && data[2] == 0x46 && data[3] == 0x38)
        {
            return ".gif";
        }

        if (data.Length >= 2 && data[0] == 0x42 && data[1] == 0x4D)
        {
            return ".bmp";
        }

        if (data.Length >= 12 &&
            data[0] == 0x52 && data[1] == 0x49 && data[2] == 0x46 && data[3] == 0x46 &&
            data[8] == 0x57 && data[9] == 0x45 && data[10] == 0x42 && data[11] == 0x50)
        {
            return ".webp";
        }

        if (data.Length >= 4 &&
            ((data[0] == 0x49 && data[1] == 0x49 && data[2] == 0x2A && data[3] == 0x00) ||
             (data[0] == 0x4D && data[1] == 0x4D && data[2] == 0x00 && data[3] == 0x2A)))
        {
            return ".tif";
        }

        if (data.Length >= 4 && data[0] == 0x00 && data[1] == 0x00 && data[2] == 0x01 && data[3] == 0x00)
        {
            return ".ico";
        }

        if (data.Length >= 44 &&
            data[0] == 0x01 && data[1] == 0x00 && data[2] == 0x00 && data[3] == 0x00 &&
            data[40] == 0x20 && data[41] == 0x45 && data[42] == 0x4D && data[43] == 0x46)
        {
            return ".emf";
        }

        if (data.Length >= 4 &&
            data[0] == 0xD7 && data[1] == 0xCD && data[2] == 0xC6 && data[3] == 0x9A)
        {
            return ".wmf";
        }

        return ".png";
    }

    private static BitmapSource ApplyExifOrientationIfNeeded(BitmapSource frame, string ext)
    {
        if (ext != ".jpg" && ext != ".tif")
        {
            return frame;
        }

        try
        {
            if (frame.Metadata is not BitmapMetadata metadata)
            {
                return frame;
            }

            if (!metadata.ContainsQuery("/app1/ifd/{ushort=274}"))
            {
                return frame;
            }

            var rawOrientation = metadata.GetQuery("/app1/ifd/{ushort=274}");
            if (rawOrientation is null)
            {
                return frame;
            }

            var orientation = Convert.ToUInt16(rawOrientation);
            Transform? transform = orientation switch
            {
                2 => new ScaleTransform(-1, 1),
                3 => new RotateTransform(180),
                4 => new ScaleTransform(1, -1),
                5 => CreateTransformGroup(90, flipX: true),
                6 => new RotateTransform(90),
                7 => CreateTransformGroup(270, flipX: true),
                8 => new RotateTransform(270),
                _ => null
            };

            if (transform is null)
            {
                return frame;
            }

            var transformed = new TransformedBitmap(frame, transform);
            transformed.Freeze();
            return transformed;
        }
        catch
        {
            return frame;
        }
    }

    private static TransformGroup CreateTransformGroup(double angle, bool flipX)
    {
        var group = new TransformGroup();
        if (flipX)
        {
            group.Children.Add(new ScaleTransform(-1, 1));
        }

        group.Children.Add(new RotateTransform(angle));
        return group;
    }

    private static DecodedImage? TryDecodeMetafile(byte[] rawBytes, string ext)
    {
        try
        {
            using var ms = new MemoryStream(rawBytes, writable: false);
            using var metafile = new Metafile(ms);
            var srcWidth = Math.Max(1, metafile.Width);
            var srcHeight = Math.Max(1, metafile.Height);

            var scale = 1.0;
            var maxSide = Math.Max(srcWidth, srcHeight);
            if (maxSide > MaxMetafileDimension)
            {
                scale = (double)MaxMetafileDimension / maxSide;
            }
            else if (maxSide < 400)
            {
                scale = Math.Min(4.0, 800.0 / maxSide);
            }

            var targetWidth = Math.Max(1, (int)Math.Round(srcWidth * scale));
            var targetHeight = Math.Max(1, (int)Math.Round(srcHeight * scale));

            using var bitmap = new Bitmap(targetWidth, targetHeight, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(bitmap))
            {
                g.Clear(System.Drawing.Color.Transparent);
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.SmoothingMode = SmoothingMode.HighQuality;
                g.DrawImage(metafile, 0, 0, targetWidth, targetHeight);
            }

            return ConvertGdiBitmapToWpf(bitmap, ext);
        }
        catch
        {
            return null;
        }
    }

    private static DecodedImage? TryDecodeViaGdiFallback(byte[] rawBytes, string ext)
    {
        try
        {
            using var ms = new MemoryStream(rawBytes, writable: false);
            using var image = Image.FromStream(ms, useEmbeddedColorManagement: true, validateImageData: true);
            using var bitmap = new Bitmap(image);
            return ConvertGdiBitmapToWpf(bitmap, ext);
        }
        catch
        {
            return null;
        }
    }

    private static DecodedImage? ConvertGdiBitmapToWpf(Bitmap bitmap, string ext)
    {
        using var pngStream = new MemoryStream();
        bitmap.Save(pngStream, ImageFormat.Png);
        pngStream.Position = 0;

        var decoder = new PngBitmapDecoder(
            pngStream,
            BitmapCreateOptions.PreservePixelFormat,
            BitmapCacheOption.OnLoad);

        if (decoder.Frames.Count == 0)
        {
            return null;
        }

        var frame = decoder.Frames[0];
        if (!frame.IsFrozen && frame.CanFreeze)
        {
            frame.Freeze();
        }

        var hasTransparency = DetectHasTransparentPixels(frame);
        return new DecodedImage(frame, frame.PixelWidth, frame.PixelHeight, ext, hasTransparency);
    }

    private static bool DetectHasTransparentPixels(BitmapSource frame)
    {
        try
        {
            var fmt = frame.Format;
            if (fmt == PixelFormats.Bgr24 ||
                fmt == PixelFormats.Bgr32 ||
                fmt == PixelFormats.Rgb24 ||
                fmt == PixelFormats.Bgr555 ||
                fmt == PixelFormats.Bgr565 ||
                fmt == PixelFormats.Gray8 ||
                fmt == PixelFormats.Gray16 ||
                fmt == PixelFormats.BlackWhite)
            {
                return false;
            }

            BitmapSource bgra = (fmt == PixelFormats.Bgra32 || fmt == PixelFormats.Pbgra32)
                ? frame
                : new FormatConvertedBitmap(frame, PixelFormats.Bgra32, null, 0);

            var width = bgra.PixelWidth;
            var height = bgra.PixelHeight;
            if (width <= 0 || height <= 0)
            {
                return false;
            }

            var stride = width * 4;
            var rowBuffer = new byte[stride];
            for (var y = 0; y < height; y++)
            {
                bgra.CopyPixels(new System.Windows.Int32Rect(0, y, width, 1), rowBuffer, stride, 0);
                for (var x = 3; x < stride; x += 4)
                {
                    if (rowBuffer[x] < 255)
                    {
                        return true;
                    }
                }
            }

            return false;
        }
        catch
        {
            return false;
        }
    }
}
