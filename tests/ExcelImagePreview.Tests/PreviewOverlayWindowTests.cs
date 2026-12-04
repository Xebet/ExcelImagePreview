using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Threading;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using ExcelImagePreview.Imaging;
using ExcelImagePreview.Settings;
using ExcelImagePreview.UI;
using Xunit;

namespace ExcelImagePreview.Tests;

public sealed class PreviewOverlayWindowTests
{
    [Fact]
    public void OverlayWindow_VerifiesDefaultSizeOversizedFitNavigationZoomWheelToggleAndEscClose()
    {
        RunOnStaThread(() =>
        {
            var normalBytes = CreateSampleCardPng(520, 360, "Product Photo #1", System.Drawing.Color.FromArgb(42, 92, 178));
            var oversizedBytes = CreateSampleCardPng(3400, 2200, "4K Blueprint", System.Drawing.Color.FromArgb(30, 125, 110));
            var transparentBytes = CreateTransparentBadgePng(340, 480);

            var items = new List<PreviewImageItem>
            {
                new PreviewImageItem("1", "B2", "Sheet1_B2", string.Empty, 2, 2, 10, 10, () => normalBytes),
                new PreviewImageItem("2", "C5", "Sheet1_C5", string.Empty, 5, 3, 120, 10, () => oversizedBytes),
                new PreviewImageItem("3", "D8", "Sheet1_D8", string.Empty, 8, 4, 240, 10, () => transparentBytes)
            };

            using var gallery = new PreviewGallery("Sheet1", items, startIndex: 0);
            var settings = new PreviewSettings
            {
                MonitorMode = PreviewMonitorMode.PrimaryScreen,
                BackdropOpacity = 0.80
            };

            var bounds = new Rectangle(0, 0, 1600, 900);
            var window = new PreviewOverlayWindow(gallery, settings, IntPtr.Zero, bounds, overrideIsWindowed: false);
            var closed = false;
            window.Closed += (_, _) => closed = true;

            window.Show();
            WaitForCondition(() => window.IsLoaded && window.PercentageText == "100%" && Math.Abs(window.CurrentZoom - 1.0) < 0.001, 3000);

            // Index 0: opaque 520x360 starts at 100%, percentage integrated in bottom toolbar, no checkerboard, left nav inactive, right nav active
            Assert.Equal(0, window.CurrentIndex);
            Assert.Equal("100%", window.PercentageText);
            Assert.True(window.IsPercentageInsideBottomToolbar);
            Assert.False(window.IsWindowedMode);
            Assert.Equal(0.0, window.BackdropCornerRadius);
            Assert.False(window.IsImageCheckerboardActive);
            Assert.False(window.IsLeftNavActive);
            Assert.True(window.IsRightNavActive);

            // Toolbar zoom in / out + mouse wheel zoom up / down
            window.InvokeZoomIn();
            Assert.Equal("125%", window.PercentageText);
            window.InvokeZoomOut();
            Assert.Equal("100%", window.PercentageText);

            window.SimulateWheelZoom(120, offsetFromCenterX: 60, offsetFromCenterY: -40, anchorCursor: true);
            Assert.Equal("115%", window.PercentageText);
            Assert.True(window.CurrentPanX < 0);
            Assert.True(window.CurrentPanY > 0);

            window.SimulateWheelZoom(-120, offsetFromCenterX: 60, offsetFromCenterY: -40, anchorCursor: true);
            Assert.Equal("100%", window.PercentageText);

            // Pan drag works without closing preview
            window.SimulateImagePan(45, -30);
            Assert.False(closed);

            // Navigate via right proximity nav zone to oversized 3400x2200 image
            window.SimulateRightNavZoneClick();
            WaitForCondition(() => window.CurrentIndex == 1 && window.CurrentZoom < 0.99, 3000);
            Assert.True(window.IsLeftNavActive);
            Assert.True(window.IsRightNavActive);
            var fitZoom = window.CurrentZoom;
            Assert.True(fitZoom > 0.1 && fitZoom < 0.6);
            var renderedBounds = window.GetRenderedImageBoundsDip();
            Assert.InRange(renderedBounds.Width, (3400 * fitZoom) - 10, (3400 * fitZoom) + 10);
            Assert.InRange(renderedBounds.Height, (2200 * fitZoom) - 10, (2200 * fitZoom) + 10);

            // Clicking percentage pill toggles Fit <-> 100% actual size
            window.InvokeToggleActualOrFit();
            Assert.Equal("100%", window.PercentageText);
            window.InvokeToggleActualOrFit();
            Assert.Equal(ViewportCalculator.FormatPercentage(fitZoom), window.PercentageText);

            // Navigate via right zone to transparent PNG -> 100% actual size + checkerboard active + right nav inactive
            window.SimulateRightNavZoneClick();
            WaitForCondition(() => window.CurrentIndex == 2 && Math.Abs(window.CurrentZoom - 1.0) < 0.001, 3000);
            Assert.True(window.IsImageCheckerboardActive);
            Assert.True(window.IsLeftNavActive);
            Assert.False(window.IsRightNavActive);

            // Navigate back via left proximity nav zone
            window.SimulateLeftNavZoneClick();
            WaitForCondition(() => window.CurrentIndex == 1 && window.CurrentZoom < 0.99, 3000);

            // Esc closes window cleanly
            window.HandleKeyInput(Key.Escape);
            PumpDispatcher(50);
            Assert.True(closed);
        });
    }

    [Fact]
    public void OverlayWindow_WindowedExcelModeConstrainsOverlayAndClosesOnDeactivate()
    {
        RunOnStaThread(() =>
        {
            var normalBytes = CreateSampleCardPng(420, 280, "Windowed", System.Drawing.Color.FromArgb(42, 92, 178));
            var oversizedBytes = CreateSampleCardPng(3400, 2200, "4K Blueprint", System.Drawing.Color.FromArgb(30, 125, 110));
            var items = new List<PreviewImageItem>
            {
                new PreviewImageItem("1", "B2", "Sheet1_B2", string.Empty, 2, 2, 10, 10, () => normalBytes),
                new PreviewImageItem("2", "C5", "Sheet1_C5", string.Empty, 5, 3, 120, 10, () => oversizedBytes)
            };

            using var gallery = new PreviewGallery("Sheet1", items, startIndex: 1);
            var settings = new PreviewSettings
            {
                MonitorMode = PreviewMonitorMode.ExcelWindow,
                BackdropOpacity = 0.80
            };

            var excelBounds = new Rectangle(60, 40, 860, 580);
            var window = new PreviewOverlayWindow(gallery, settings, IntPtr.Zero, excelBounds, overrideIsWindowed: true);
            var closed = false;
            window.Closed += (_, _) => closed = true;

            window.Show();
            WaitForCondition(() => window.IsLoaded && window.CurrentZoom < 0.99, 3000);

            var dpiX = 1.0;
            var dpiY = 1.0;
            var source = PresentationSource.FromVisual(window);
            if (source?.CompositionTarget is not null)
            {
                dpiX = source.CompositionTarget.TransformToDevice.M11;
                dpiY = source.CompositionTarget.TransformToDevice.M22;
            }

            Assert.True(window.IsWindowedMode);
            Assert.Equal(8.0, window.BackdropCornerRadius);
            Assert.True(window.IsPercentageInsideBottomToolbar);
            Assert.InRange(window.Left, (excelBounds.Left / dpiX) - 2, (excelBounds.Left / dpiX) + 2);
            Assert.InRange(window.Top, (excelBounds.Top / dpiY) - 2, (excelBounds.Top / dpiY) + 2);
            Assert.InRange(window.Width, (excelBounds.Width / dpiX) - 2, (excelBounds.Width / dpiX) + 2);
            Assert.InRange(window.Height, (excelBounds.Height / dpiY) - 2, (excelBounds.Height / dpiY) + 2);

            var renderedBounds = window.GetRenderedImageBoundsDip();
            Assert.True(renderedBounds.Width < window.Width - 80);
            Assert.True(renderedBounds.Height < window.Height - 100);

            var demoOutPath = Environment.GetEnvironmentVariable("EXCEL_IMAGE_PREVIEW_DEMO_PATH");
            if (!string.IsNullOrWhiteSpace(demoOutPath))
            {
                window.SetNavArrowsVisibleForSnapshot(true);
                PumpDispatcher(100);
                RenderWindowWithSimulatedDesktopBackdrop(window, excelBounds, demoOutPath!);
            }

            // Switching to another app (Deactivated) closes windowed preview cleanly
            window.SimulateDeactivated();
            PumpDispatcher(50);
            Assert.True(closed);
        });
    }

    [Fact]
    public void OverlayWindow_ClosesOnCloseButtonBackdropClickAndImageDoubleClick()
    {
        RunOnStaThread(() =>
        {
            var imgBytes = CreateSampleCardPng(320, 240, "Close Test", System.Drawing.Color.SteelBlue);

            // 1. Close button (×)
            {
                var items = new List<PreviewImageItem> { new PreviewImageItem("1", "A1", "A1", string.Empty, 1, 1, 0, 0, () => imgBytes) };
                using var gallery = new PreviewGallery("Sheet1", items, 0);
                var w = new PreviewOverlayWindow(gallery, new PreviewSettings(), IntPtr.Zero, new Rectangle(0, 0, 1280, 720));
                var closed = false;
                w.Closed += (_, _) => closed = true;
                w.Show();
                WaitForCondition(() => w.IsLoaded, 2000);
                Assert.False(w.IsLeftNavActive);
                Assert.False(w.IsRightNavActive);

                w.InvokeCloseButton();
                PumpDispatcher(50);
                Assert.True(closed);
            }

            // 2. Click empty non-image backdrop
            {
                var items = new List<PreviewImageItem> { new PreviewImageItem("1", "A1", "A1", string.Empty, 1, 1, 0, 0, () => imgBytes) };
                using var gallery = new PreviewGallery("Sheet1", items, 0);
                var w = new PreviewOverlayWindow(gallery, new PreviewSettings(), IntPtr.Zero, new Rectangle(0, 0, 1280, 720));
                var closed = false;
                w.Closed += (_, _) => closed = true;
                w.Show();
                WaitForCondition(() => w.IsLoaded, 2000);

                w.SimulateBackdropClick();
                PumpDispatcher(50);
                Assert.True(closed);
            }

            // 3. Double-click preview image again
            {
                var items = new List<PreviewImageItem> { new PreviewImageItem("1", "A1", "A1", string.Empty, 1, 1, 0, 0, () => imgBytes) };
                using var gallery = new PreviewGallery("Sheet1", items, 0);
                var w = new PreviewOverlayWindow(gallery, new PreviewSettings(), IntPtr.Zero, new Rectangle(0, 0, 1280, 720));
                var closed = false;
                w.Closed += (_, _) => closed = true;
                w.Show();
                WaitForCondition(() => w.IsLoaded, 2000);

                w.SimulateImageDoubleClick();
                PumpDispatcher(50);
                Assert.True(closed);
            }

            // 4. Alt+F4 and unhandled key behavior
            {
                var items = new List<PreviewImageItem> { new PreviewImageItem("1", "A1", "A1", string.Empty, 1, 1, 0, 0, () => imgBytes) };
                using var gallery = new PreviewGallery("Sheet1", items, 0);
                var w = new PreviewOverlayWindow(gallery, new PreviewSettings(), IntPtr.Zero, new Rectangle(0, 0, 1280, 720));
                var closed = false;
                w.Closed += (_, _) => closed = true;
                w.Show();
                WaitForCondition(() => w.IsLoaded, 2000);

                Assert.False(w.HandleKeyInput(Key.A));
                Assert.False(w.HandleKeyInput(Key.Tab));
                Assert.False(closed);

                Assert.True(w.HandleKeyInput(Key.System, ModifierKeys.Alt, Key.F4));
                PumpDispatcher(50);
                Assert.True(closed);
            }

            // 5. CloseForHostShutdown closes cleanly without activating or throwing
            {
                var items = new List<PreviewImageItem> { new PreviewImageItem("1", "A1", "A1", string.Empty, 1, 1, 0, 0, () => imgBytes) };
                using var gallery = new PreviewGallery("Sheet1", items, 0);
                var w = new PreviewOverlayWindow(gallery, new PreviewSettings(), IntPtr.Zero, new Rectangle(0, 0, 1280, 720));
                var closed = false;
                w.Closed += (_, _) => closed = true;
                w.Show();
                WaitForCondition(() => w.IsLoaded, 2000);

                w.CloseForHostShutdown();
                PumpDispatcher(50);
                Assert.True(closed);
            }
        });
    }

    [Fact]
    public void SaveImageBytesToFile_PreservesExactOriginalBytes()
    {
        var original = CreateSampleCardPng(180, 120, "Raw Bytes", System.Drawing.Color.Teal);
        var tempFile = Path.Combine(Path.GetTempPath(), $"ExcelImagePreview_DownloadTest_{Guid.NewGuid():N}.png");
        try
        {
            PreviewOverlayWindow.SaveImageBytesToFile(tempFile, original);
            var saved = File.ReadAllBytes(tempFile);
            Assert.Equal(original, saved);
        }
        finally
        {
            if (File.Exists(tempFile))
            {
                File.Delete(tempFile);
            }
        }
    }

    private static void RenderWindowWithSimulatedDesktopBackdrop(
        PreviewOverlayWindow window,
        Rectangle excelBounds,
        string outputPath)
    {
        var dir = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrEmpty(dir))
        {
            Directory.CreateDirectory(dir);
        }

        window.UpdateLayout();
        var winWidth = Math.Max(1, (int)Math.Round(window.ActualWidth));
        var winHeight = Math.Max(1, (int)Math.Round(window.ActualHeight));

        var windowRt = new RenderTargetBitmap(winWidth, winHeight, 96, 96, PixelFormats.Pbgra32);
        windowRt.Render(window);

        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(windowRt));
        using var overlayStream = new MemoryStream();
        encoder.Save(overlayStream);
        overlayStream.Position = 0;

        const int desktopW = 1280;
        const int desktopH = 720;
        using var overlayBmp = new Bitmap(overlayStream);
        using var composed = new Bitmap(desktopW, desktopH, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(composed))
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;

            // Un-dimmed desktop wallpaper outside the Excel window
            using var desktopBg = new System.Drawing.Drawing2D.LinearGradientBrush(
                new Rectangle(0, 0, desktopW, desktopH),
                System.Drawing.Color.FromArgb(42, 67, 101),
                System.Drawing.Color.FromArgb(88, 120, 150),
                35f);
            g.FillRectangle(desktopBg, 0, 0, desktopW, desktopH);

            // Simulated non-fullscreen Excel window inside desktop
            var ex = excelBounds.Left;
            var ey = excelBounds.Top;
            var ew = winWidth;
            var eh = winHeight;

            using var sheetBrush = new SolidBrush(System.Drawing.Color.FromArgb(245, 246, 248));
            g.FillRectangle(sheetBrush, ex, ey, ew, eh);
            using var headerBrush = new SolidBrush(System.Drawing.Color.FromArgb(33, 115, 70));
            g.FillRectangle(headerBrush, ex, ey, ew, 74);

            using var gridPen = new System.Drawing.Pen(System.Drawing.Color.FromArgb(218, 222, 228), 1);
            for (var x = ex; x < ex + ew; x += 124)
            {
                g.DrawLine(gridPen, x, ey + 74, x, ey + eh);
            }

            for (var y = ey + 74; y < ey + eh; y += 34)
            {
                g.DrawLine(gridPen, ex, y, ex + ew, y);
            }

            // Composite preview strictly inside Excel window bounds
            g.DrawImage(overlayBmp, ex, ey, ew, eh);
        }

        composed.Save(outputPath, ImageFormat.Png);
    }

    private static byte[] CreateSampleCardPng(int width, int height, string title, System.Drawing.Color accent)
    {
        using var bmp = new Bitmap(width, height, System.Drawing.Imaging.PixelFormat.Format24bppRgb);
        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(accent);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using var bg = new System.Drawing.Drawing2D.LinearGradientBrush(
                new Rectangle(0, 0, width, height),
                accent,
                System.Drawing.Color.FromArgb(
                    Math.Max(0, accent.R - 28),
                    Math.Max(0, accent.G - 28),
                    Math.Max(0, accent.B - 28)),
                45f);
            g.FillRectangle(bg, 0, 0, width, height);

            using var ringPen = new System.Drawing.Pen(System.Drawing.Color.FromArgb(70, 255, 255, 255), Math.Max(2f, width / 180f));
            g.DrawEllipse(ringPen, width * 0.12f, height * 0.14f, width * 0.76f, height * 0.72f);

            using var font = new Font("Segoe UI", Math.Max(14f, height / 14f), System.Drawing.FontStyle.Bold);
            using var textBrush = new SolidBrush(System.Drawing.Color.White);
            var format = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
            g.DrawString($"{title}\n{width} × {height}", font, textBrush, new RectangleF(0, 0, width, height), format);
        }

        using var ms = new MemoryStream();
        bmp.Save(ms, ImageFormat.Png);
        return ms.ToArray();
    }

    private static byte[] CreateTransparentBadgePng(int width, int height)
    {
        using var bmp = new Bitmap(width, height, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(System.Drawing.Color.Transparent);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using var brush = new SolidBrush(System.Drawing.Color.FromArgb(148, 72, 128));
            g.FillEllipse(brush, 20, 40, width - 40, height - 80);
        }

        using var ms = new MemoryStream();
        bmp.Save(ms, ImageFormat.Png);
        return ms.ToArray();
    }

    private static void RunOnStaThread(Action action)
    {
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try
            {
                action();
            }
            catch (Exception ex)
            {
                failure = ex;
            }
            finally
            {
                Dispatcher.CurrentDispatcher.InvokeShutdown();
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();

        if (failure is not null)
        {
            throw new AggregateException("STA UI test failed.", failure);
        }
    }

    private static void WaitForCondition(Func<bool> predicate, int timeoutMs)
    {
        var start = Environment.TickCount;
        while (!predicate())
        {
            PumpDispatcher(20);
            if (Environment.TickCount - start > timeoutMs)
            {
                break;
            }
        }

        Assert.True(predicate(), "Timed out waiting for WPF UI condition.");
    }

    private static void PumpDispatcher(int delayMs)
    {
        var frame = new DispatcherFrame();
        var timer = new DispatcherTimer(DispatcherPriority.Background)
        {
            Interval = TimeSpan.FromMilliseconds(delayMs)
        };
        timer.Tick += (_, _) =>
        {
            timer.Stop();
            frame.Continue = false;
        };
        timer.Start();
        Dispatcher.PushFrame(frame);
    }
}
