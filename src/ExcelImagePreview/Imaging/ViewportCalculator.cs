using System;

namespace ExcelImagePreview.Imaging;

internal static class ViewportCalculator
{
    internal const double MinZoom = 0.05;
    internal const double MaxZoom = 16.0;
    internal const double WheelStepFactor = 1.15;
    internal const double ButtonStepFactor = 1.25;

    internal const double HorizontalMarginDipEachSide = 80.0;
    internal const double TopMarginDip = 72.0;
    internal const double BottomToolbarClearanceDip = 108.0;

    internal static (double AvailablePhysicalWidth, double AvailablePhysicalHeight) ComputeAvailablePhysicalSize(
        double screenPhysicalWidth,
        double screenPhysicalHeight,
        double dpiScaleX,
        double dpiScaleY)
    {
        var safeDpiX = dpiScaleX > 0.1 ? dpiScaleX : 1.0;
        var safeDpiY = dpiScaleY > 0.1 ? dpiScaleY : 1.0;

        var dipWidth = screenPhysicalWidth / safeDpiX;
        var dipHeight = screenPhysicalHeight / safeDpiY;

        var effectiveHorizMarginDip = Math.Min(HorizontalMarginDipEachSide, dipWidth * 0.08);
        var effectiveTopMarginDip = Math.Min(TopMarginDip, dipHeight * 0.12);
        var effectiveBottomClearanceDip = Math.Min(BottomToolbarClearanceDip, dipHeight * 0.22);

        var availW = Math.Max(64.0, screenPhysicalWidth - (effectiveHorizMarginDip * 2.0 * safeDpiX));
        var availH = Math.Max(64.0, screenPhysicalHeight - ((effectiveTopMarginDip + effectiveBottomClearanceDip) * safeDpiY));
        return (availW, availH);
    }

    internal static double ComputeFitZoom(
        int imagePixelWidth,
        int imagePixelHeight,
        double screenPhysicalWidth,
        double screenPhysicalHeight,
        double dpiScaleX,
        double dpiScaleY)
    {
        if (imagePixelWidth <= 0 || imagePixelHeight <= 0)
        {
            return 1.0;
        }

        var (availW, availH) = ComputeAvailablePhysicalSize(
            screenPhysicalWidth,
            screenPhysicalHeight,
            dpiScaleX,
            dpiScaleY);

        var ratio = Math.Min(availW / imagePixelWidth, availH / imagePixelHeight);
        return ClampZoom(ratio);
    }

    internal static double ComputeInitialZoom(
        int imagePixelWidth,
        int imagePixelHeight,
        double screenPhysicalWidth,
        double screenPhysicalHeight,
        double dpiScaleX,
        double dpiScaleY)
    {
        if (imagePixelWidth <= 0 || imagePixelHeight <= 0)
        {
            return 1.0;
        }

        var (availW, availH) = ComputeAvailablePhysicalSize(
            screenPhysicalWidth,
            screenPhysicalHeight,
            dpiScaleX,
            dpiScaleY);

        if (imagePixelWidth <= availW && imagePixelHeight <= availH)
        {
            return 1.0;
        }

        return ClampZoom(Math.Min(availW / imagePixelWidth, availH / imagePixelHeight));
    }

    internal static double ZoomByWheelDelta(double currentZoom, int wheelDelta)
    {
        if (wheelDelta == 0)
        {
            return ClampZoom(currentZoom);
        }

        var notches = wheelDelta / 120.0;
        var factor = Math.Pow(WheelStepFactor, notches);
        return ClampZoom(currentZoom * factor);
    }

    internal static double ZoomStepIn(double currentZoom) =>
        ClampZoom(currentZoom * ButtonStepFactor);

    internal static double ZoomStepOut(double currentZoom) =>
        ClampZoom(currentZoom / ButtonStepFactor);

    internal static double ClampZoom(double zoom)
    {
        if (double.IsNaN(zoom) || double.IsInfinity(zoom))
        {
            return 1.0;
        }

        return Math.Max(MinZoom, Math.Min(MaxZoom, zoom));
    }

    internal static (double NewPanX, double NewPanY) ComputePanForZoomAroundOffset(
        double cursorOffsetFromCenterX,
        double cursorOffsetFromCenterY,
        double oldZoom,
        double newZoom,
        double oldPanX,
        double oldPanY)
    {
        if (oldZoom <= 0.0001 || Math.Abs(newZoom - oldZoom) < 1e-6)
        {
            return (oldPanX, oldPanY);
        }

        var scaleRatio = newZoom / oldZoom;
        var newPanX = cursorOffsetFromCenterX - ((cursorOffsetFromCenterX - oldPanX) * scaleRatio);
        var newPanY = cursorOffsetFromCenterY - ((cursorOffsetFromCenterY - oldPanY) * scaleRatio);
        return (newPanX, newPanY);
    }

    internal static string FormatPercentage(double zoom)
    {
        var pct = Math.Max(1, (int)Math.Round(ClampZoom(zoom) * 100.0, MidpointRounding.AwayFromZero));
        return pct + "%";
    }
}
