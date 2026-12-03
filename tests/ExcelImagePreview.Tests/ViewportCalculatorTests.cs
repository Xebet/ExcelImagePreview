using ExcelImagePreview.Imaging;
using Xunit;

namespace ExcelImagePreview.Tests;

public sealed class ViewportCalculatorTests
{
    [Theory]
    [InlineData(400, 300, 1920, 1080, 1.0, 1.0)]
    [InlineData(800, 600, 1920, 1080, 1.25, 1.25)]
    [InlineData(1200, 800, 2560, 1440, 1.5, 1.5)]
    public void ComputeInitialZoom_NormalOrSmallImage_DefaultsToExactActualSize100Percent(
        int imgW,
        int imgH,
        double screenW,
        double screenH,
        double dpiX,
        double dpiY)
    {
        var zoom = ViewportCalculator.ComputeInitialZoom(imgW, imgH, screenW, screenH, dpiX, dpiY);
        Assert.Equal(1.0, zoom);
        Assert.Equal("100%", ViewportCalculator.FormatPercentage(zoom));
    }

    [Fact]
    public void ComputeInitialZoom_OversizedImage_ScalesDownToFitSafeViewport()
    {
        // Screen 1920x1080 at 100% DPI -> safe area = (1920 - 160) x (1080 - 180) = 1760 x 900
        var zoom = ViewportCalculator.ComputeInitialZoom(3520, 1800, 1920, 1080, 1.0, 1.0);
        Assert.Equal(0.50, zoom, precision: 4);
        Assert.Equal("50%", ViewportCalculator.FormatPercentage(zoom));
    }

    [Fact]
    public void ComputeInitialZoom_TallImage_ClampsByHeightClearance()
    {
        // Safe area 1760 x 900; 900 / 2700 = 0.3333...
        var zoom = ViewportCalculator.ComputeInitialZoom(600, 2700, 1920, 1080, 1.0, 1.0);
        Assert.Equal(1.0 / 3.0, zoom, precision: 4);
        Assert.Equal("33%", ViewportCalculator.FormatPercentage(zoom));
    }

    [Fact]
    public void ComputeAvailablePhysicalSize_CompactWindow_UsesProportionalMargins()
    {
        // Compact 760x520 Excel window at 100% DPI: horiz=60.8 each side -> 638.4, top=62.4, bottom=108 -> 349.6
        var (availW, availH) = ViewportCalculator.ComputeAvailablePhysicalSize(760, 520, 1.0, 1.0);
        Assert.InRange(availW, 630, 645);
        Assert.InRange(availH, 345, 355);
    }

    [Fact]
    public void ZoomByWheelDelta_ScalesMultiplicativelyAndClampsBounds()
    {
        var zoomedIn = ViewportCalculator.ZoomByWheelDelta(1.0, 120);
        Assert.Equal(1.15, zoomedIn, precision: 4);

        var zoomedOut = ViewportCalculator.ZoomByWheelDelta(1.0, -120);
        Assert.Equal(1.0 / 1.15, zoomedOut, precision: 4);

        Assert.Equal(ViewportCalculator.MaxZoom, ViewportCalculator.ZoomByWheelDelta(15.5, 600));
        Assert.Equal(ViewportCalculator.MinZoom, ViewportCalculator.ZoomByWheelDelta(0.06, -600));
    }

    [Fact]
    public void ComputePanForZoomAroundOffset_PreservesCursorAnchorPoint()
    {
        // Cursor at (+100, -50) from center, zoom 1.0 -> 2.0 with initial pan (0, 0)
        // New pan should shift by (-100, +50) so pixel under cursor stays stationary.
        var (newPanX, newPanY) = ViewportCalculator.ComputePanForZoomAroundOffset(100, -50, 1.0, 2.0, 0, 0);
        Assert.Equal(-100.0, newPanX, precision: 4);
        Assert.Equal(50.0, newPanY, precision: 4);
    }
}
