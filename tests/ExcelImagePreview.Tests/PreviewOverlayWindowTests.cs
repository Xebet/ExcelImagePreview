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
    public void OverlayWindow_VerifiesDefaultActualSizeOversizedFitNavigationZoomAndEscClose()
    {
        RunOnStaThread(() =>
        {
            var normalBytes = CreateSampleCardPng(520, 360, "Product Photo #1", System.Drawing.Color.FromArgb(42, 92, 178));
            var oversizedBytes = CreateSampleCardPng(3400, 2200, "4K Blueprint", System.Drawing.Color.FromArgb(30, 125, 110));
            var portraitBytes = CreateSampleCardPng(340, 480, "Portrait Item", System.Drawing.Color.FromArgb(148, 72, 128));

            var items = new List<PreviewImageItem>
            {
                new PreviewImageItem("1", "B2", "Sheet1_B2", string.Empty, 2, 2, 10, 10, () => normalBytes),
                new PreviewImageItem("2", "C5", "Sheet1_C5", string.Empty, 5, 3, 120, 10, () => oversizedBytes),
                new PreviewImageItem("3", "D8", "Sheet1_D8", string.Empty, 8, 4, 240, 10, () => portraitBytes)
            };

            using var gallery = new PreviewGallery("Sheet1", items, startIndex: 0);
            var settings = new PreviewSettings
            {
                MonitorMode = PreviewMonitorMode.Primary,
                BackdropOpacity = 0.80
            };

            var bounds = new Rectangle(0, 0, 1600, 900);
            var window = new PreviewOverlayWindow(gallery, settings, IntPtr.Zero, bounds);
            var closed = false;
            window.Closed += (_, _) => closed = true;

            window.Show();
            WaitForCondition(() => window.IsLoaded && window.PercentageText == "100%" && Math.Abs(window.CurrentZoom - 1.0) < 0.001, 3000);

            // Index 0: normal 520x360 image starts at 100%, left nav inactive, right nav active
            Assert.Equal(0, window.CurrentIndex);
            Assert.Equal("100%", window.PercentageText);
            Assert.False(window.IsLeftNavActive);
            Assert.True(window.IsRightNavActive);

            // Zoom in updates percentage
            window.InvokeZoomIn();
            Assert.Equal("125%", window.PercentageText);
            window.InvokeZoomOut();
            Assert.Equal("100%", window.PercentageText);

            // Navigate to oversized 3400x2200 image -> auto-fits below 100%, activates both < and >, and is NOT pre-clipped by layout
            window.InvokeNext();
            WaitForCondition(() => window.CurrentIndex == 1 && window.CurrentZoom < 0.99, 3000);
            Assert.True(window.IsLeftNavActive);
            Assert.True(window.IsRightNavActive);
            Assert.True(window.CurrentZoom > 0.1 && window.CurrentZoom < 0.6);
            var renderedBounds = window.GetRenderedImageBoundsDip();
            Assert.InRange(renderedBounds.Width, (3400 * window.CurrentZoom) - 10, (3400 * window.CurrentZoom) + 10);
            Assert.InRange(renderedBounds.Height, (2200 * window.CurrentZoom) - 10, (2200 * window.CurrentZoom) + 10);

            // Navigate to last portrait image -> 100% actual size and right nav disabled
            window.InvokeNext();
            WaitForCondition(() => window.CurrentIndex == 2 && Math.Abs(window.CurrentZoom - 1.0) < 0.001, 3000);
            Assert.True(window.IsLeftNavActive);
            Assert.False(window.IsRightNavActive);

            // Optional demo render capture when explicitly requested
            var demoOutPath = Environment.GetEnvironmentVariable("EXCEL_IMAGE_PREVIEW_DEMO_PATH");
            if (!string.IsNullOrWhiteSpace(demoOutPath))
            {
                window.InvokePrevious();
                WaitForCondition(() => window.CurrentIndex == 1 && window.CurrentZoom < 0.99, 3000);
                window.SetNavArrowsVisibleForSnapshot(true);
                PumpDispatcher(100);
                RenderWindowWithSimulatedDesktopBackdrop(window, demoOutPath!);
            }

            // Esc closes window cleanly
            window.HandleKeyInput(Key.Escape);
            PumpDispatcher(50);
            Assert.True(closed);
        });
    }

    private static void RenderWindowWithSimulatedDesktopBackdrop(PreviewOverlayWindow window, string outputPath)
    {
        var dir = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrEmpty(dir))
        {
            Directory.CreateDirectory(dir);
        }

        window.UpdateLayout();
        var width = Math.Max(1, (int)Math.Round(window.ActualWidth));
        var height = Math.Max(1, (int)Math.Round(window.ActualHeight));

        var windowRt = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
        windowRt.Render(window);

        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(windowRt));
        using var overlayStream = new MemoryStream();
        encoder.Save(overlayStream);
        overlayStream.Position = 0;

        using var overlayBmp = new Bitmap(overlayStream);
        using var composed = new Bitmap(width, height, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(composed))
        {
            // Subtle simulated Excel spreadsheet grid behind the dimmed preview backdrop
            g.Clear(System.Drawing.Color.FromArgb(245, 246, 248));
            using var headerBrush = new SolidBrush(System.Drawing.Color.FromArgb(33, 115, 70));
            g.FillRectangle(headerBrush, 0, 0, width, 74);

            using var gridPen = new System.Drawing.Pen(System.Drawing.Color.FromArgb(218, 222, 228), 1);
            for (var x = 0; x < width; x += 130)
            {
                g.DrawLine(gridPen, x, 74, x, height);
            }

            for (var y = 74; y < height; y += 34)
            {
                g.DrawLine(gridPen, 0, y, width, y);
            }

            g.DrawImage(overlayBmp, 0, 0, width, height);
        }

        composed.Save(outputPath, ImageFormat.Png);
    }

    private static byte[] CreateSampleCardPng(int width, int height, string title, System.Drawing.Color accent)
    {
        using var bmp = new Bitmap(width, height, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
        using (var g = Graphics.FromImage(bmp))
        {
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
