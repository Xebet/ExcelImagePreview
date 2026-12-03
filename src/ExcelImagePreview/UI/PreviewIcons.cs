using System.Windows;
using System.Windows.Media;
using System.Windows.Shapes;

namespace ExcelImagePreview.UI;

internal static class PreviewIcons
{
    private static readonly SolidColorBrush DefaultIconBrush = FreezeBrush(Color.FromRgb(0xF5, 0xF7, 0xFA));

    internal static UIElement CreateCloseIcon() =>
        CreateVectorIcon("M 6,6 L 18,18 M 18,6 L 6,18", 16, 1.9);

    internal static UIElement CreateChevronLeftIcon() =>
        CreateVectorIcon("M 15,5 L 8,12 L 15,19", 22, 2.1);

    internal static UIElement CreateChevronRightIcon() =>
        CreateVectorIcon("M 9,5 L 16,12 L 9,19", 22, 2.1);

    internal static UIElement CreateZoomInIcon() =>
        CreateVectorIcon("M 10.5,4 A 6.5,6.5 0 1 0 10.5,17 A 6.5,6.5 0 1 0 10.5,4 Z M 15.2,15.2 L 20,20 M 10.5,7.5 L 10.5,13.5 M 7.5,10.5 L 13.5,10.5", 18, 1.75);

    internal static UIElement CreateZoomOutIcon() =>
        CreateVectorIcon("M 10.5,4 A 6.5,6.5 0 1 0 10.5,17 A 6.5,6.5 0 1 0 10.5,4 Z M 15.2,15.2 L 20,20 M 7.5,10.5 L 13.5,10.5", 18, 1.75);

    internal static UIElement CreatePreviousIcon() =>
        CreateVectorIcon("M 15.5,6 L 9.5,12 L 15.5,18", 18, 1.9);

    internal static UIElement CreateNextIcon() =>
        CreateVectorIcon("M 8.5,6 L 14.5,12 L 8.5,18", 18, 1.9);

    internal static UIElement CreateDownloadIcon() =>
        CreateVectorIcon("M 12,4 L 12,14.5 M 7.5,10.5 L 12,15 L 16.5,10.5 M 5,18.5 L 19,18.5", 18, 1.75);

    private static UIElement CreateVectorIcon(string pathData, double size, double strokeThickness)
    {
        var geometry = Geometry.Parse(pathData);
        if (geometry.CanFreeze)
        {
            geometry.Freeze();
        }

        var path = new Path
        {
            Data = geometry,
            Stroke = DefaultIconBrush,
            StrokeThickness = strokeThickness,
            StrokeStartLineCap = PenLineCap.Round,
            StrokeEndLineCap = PenLineCap.Round,
            StrokeLineJoin = PenLineJoin.Round,
            Stretch = Stretch.Uniform,
            Width = size,
            Height = size,
            SnapsToDevicePixels = false
        };

        return path;
    }

    private static SolidColorBrush FreezeBrush(Color color)
    {
        var brush = new SolidColorBrush(color);
        brush.Freeze();
        return brush;
    }
}
