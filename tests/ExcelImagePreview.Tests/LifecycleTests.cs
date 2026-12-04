using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Threading;
using ExcelImagePreview.Imaging;
using ExcelImagePreview.Input;
using ExcelImagePreview.Settings;
using ExcelImagePreview.UI;
using Xunit;

namespace ExcelImagePreview.Tests;

public sealed class LifecycleTests
{
    [Fact]
    public void HookLifetime_InstallAndDisposeAreIdempotent()
    {
        var installCount = 0;
        var uninstallCount = 0;
        var uninstalledHandle = IntPtr.Zero;
        var expectedHandle = new IntPtr(0x12345);

        var lifetime = new HookLifetime(
            () =>
            {
                installCount++;
                return expectedHandle;
            },
            handle =>
            {
                uninstallCount++;
                uninstalledHandle = handle;
                return true;
            });

        lifetime.Install();
        lifetime.Install();
        Assert.True(lifetime.IsInstalled);
        Assert.Equal(1, installCount);

        lifetime.Dispose();
        lifetime.Dispose();
        Assert.False(lifetime.IsInstalled);
        Assert.Equal(1, uninstallCount);
        Assert.Equal(expectedHandle, uninstalledHandle);

        // Install after dispose is a no-op.
        lifetime.Install();
        Assert.False(lifetime.IsInstalled);
        Assert.Equal(1, installCount);
    }

    [Fact]
    public void HookLifetime_ZeroHandleOrDisposeBeforeInstallDoesNotCallUninstall()
    {
        var uninstallCount = 0;
        using (var neverInstalled = new HookLifetime(() => IntPtr.Zero, _ =>
        {
            uninstallCount++;
            return true;
        }))
        {
            neverInstalled.Install();
            Assert.False(neverInstalled.IsInstalled);
        }

        Assert.Equal(0, uninstallCount);
    }

    [Fact]
    public void PreviewHostThread_ShowThenDisposeClosesOverlayAndBackingLease()
    {
        var bytes = CreateTinyPngBytes();
        var backingLease = new TrackingDisposable();
        var items = new List<PreviewImageItem>
        {
            new PreviewImageItem("1", "A1", "Sheet1_A1", string.Empty, 1, 1, 0, 0, () => bytes)
        };
        var gallery = new PreviewGallery("Sheet1", items, startIndex: 0, backingLease: backingLease);

        using var hostThread = new PreviewHostThread();
        hostThread.ShowGallery(gallery, new PreviewSettings(), IntPtr.Zero);

        var opened = SpinWait.SpinUntil(() => hostThread.IsPreviewOpen, TimeSpan.FromSeconds(5));
        Assert.True(opened, "Timed out waiting for PreviewHostThread to open overlay.");

        hostThread.Dispose();
        Assert.False(hostThread.IsPreviewOpen);
        var leaseDisposed = SpinWait.SpinUntil(() => backingLease.DisposeCount > 0, TimeSpan.FromSeconds(3));
        Assert.True(leaseDisposed, "Expected backing lease to be disposed when PreviewHostThread shuts down.");
    }

    [Fact]
    public void PreviewHostThread_DisposeWithoutShowingAndShowAfterDisposeAreSafe()
    {
        var hostThread = new PreviewHostThread();
        hostThread.Dispose();
        hostThread.Dispose();

        var bytes = CreateTinyPngBytes();
        var backingLease = new TrackingDisposable();
        var items = new List<PreviewImageItem>
        {
            new PreviewImageItem("1", "A1", "Sheet1_A1", string.Empty, 1, 1, 0, 0, () => bytes)
        };
        var gallery = new PreviewGallery("Sheet1", items, startIndex: 0, backingLease: backingLease);

        hostThread.ShowGallery(gallery, new PreviewSettings(), IntPtr.Zero);
        Assert.Equal(1, backingLease.DisposeCount);
        Assert.False(hostThread.IsPreviewOpen);
    }

    [Fact]
    public void PreviewHostThread_CanReopenAfterPreviousOverlayCloses()
    {
        var bytes = CreateTinyPngBytes();
        var lease1 = new TrackingDisposable();
        var gallery1 = new PreviewGallery(
            "Sheet1",
            new List<PreviewImageItem> { new PreviewImageItem("1", "A1", "Sheet1_A1", string.Empty, 1, 1, 0, 0, () => bytes) },
            startIndex: 0,
            backingLease: lease1);

        using var hostThread = new PreviewHostThread();
        hostThread.ShowGallery(gallery1, new PreviewSettings(), IntPtr.Zero);
        Assert.True(SpinWait.SpinUntil(() => hostThread.IsPreviewOpen, TimeSpan.FromSeconds(5)));

        hostThread.CloseActivePreviewForTest();
        Assert.True(SpinWait.SpinUntil(() => !hostThread.IsPreviewOpen && lease1.DisposeCount == 1, TimeSpan.FromSeconds(5)));

        var lease2 = new TrackingDisposable();
        var gallery2 = new PreviewGallery(
            "Sheet1",
            new List<PreviewImageItem> { new PreviewImageItem("2", "B2", "Sheet1_B2", string.Empty, 2, 2, 10, 10, () => bytes) },
            startIndex: 0,
            backingLease: lease2);

        hostThread.ShowGallery(gallery2, new PreviewSettings(), IntPtr.Zero);
        Assert.True(SpinWait.SpinUntil(() => hostThread.IsPreviewOpen, TimeSpan.FromSeconds(5)));

        hostThread.Dispose();
        Assert.False(hostThread.IsPreviewOpen);
        Assert.True(SpinWait.SpinUntil(() => lease2.DisposeCount == 1, TimeSpan.FromSeconds(3)));
    }

    private static byte[] CreateTinyPngBytes()
    {
        using var bmp = new Bitmap(24, 24, PixelFormat.Format24bppRgb);
        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(Color.CornflowerBlue);
        }

        using var ms = new MemoryStream();
        bmp.Save(ms, ImageFormat.Png);
        return ms.ToArray();
    }

    private sealed class TrackingDisposable : IDisposable
    {
        private int _disposeCount;
        internal int DisposeCount => Volatile.Read(ref _disposeCount);

        public void Dispose()
        {
            Interlocked.Increment(ref _disposeCount);
        }
    }
}
