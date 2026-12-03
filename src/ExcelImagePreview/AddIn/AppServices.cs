using System;
using System.Threading;
using ExcelDna.Integration;
using ExcelImagePreview.Diagnostics;
using ExcelImagePreview.Excel;
using ExcelImagePreview.Input;
using ExcelImagePreview.Settings;
using ExcelImagePreview.UI;
using ExcelInterop = Microsoft.Office.Interop.Excel;

namespace ExcelImagePreview.AddIn;

internal static class AppServices
{
    private static readonly object Sync = new object();
    private static ServiceHost? _host;
    private static string _status = "Not initialized";

    internal static SettingsManager Settings => EnsureHost().Settings;
    internal static string Status => _status;

    internal static void Initialize()
    {
        lock (Sync)
        {
            if (_host is not null)
            {
                return;
            }

            try
            {
                var host = new ServiceHost();
                host.Start();
                _host = host;
                _status = "Active";
            }
            catch (Exception ex)
            {
                _status = $"Initialization failed: {ex.Message}";
            }
        }
    }

    internal static void Shutdown()
    {
        ServiceHost? hostToDispose;
        lock (Sync)
        {
            hostToDispose = _host;
            _host = null;
            _status = "Stopped";
        }

        hostToDispose?.Dispose();
    }

    internal static bool PreviewCurrentSelection()
    {
        var host = EnsureHost();
        return host.PreviewCurrentSelection();
    }

    private static ServiceHost EnsureHost()
    {
        lock (Sync)
        {
            if (_host is null)
            {
                _host = new ServiceHost();
                _host.Start();
                _status = "Active";
            }

            return _host;
        }
    }

    private sealed class ServiceHost : IPreviewLaunchCoordinator, IDisposable
    {
        private readonly IDiagnosticLog _log;
        private readonly SettingsManager _settings;
        private readonly DoubleClickDecisionEngine _decisionEngine;
        private readonly IExcelMacroQueue _macroQueue;
        private readonly WorkbookSnapshotProvider _snapshotProvider;
        private readonly ExcelHitTester _hitTester;
        private readonly WorksheetGalleryBuilder _galleryBuilder;
        private readonly PreviewHostThread _previewHostThread;
        private readonly ExcelDoubleClickHook _mouseHook;
        private ExcelEventBridge? _eventBridge;
        private int _disposed;

        internal ServiceHost()
        {
            _log = new LocalDiagnosticLog();
            _settings = new SettingsManager(new JsonSettingsStore());
            _decisionEngine = new DoubleClickDecisionEngine();
            _macroQueue = new ExcelMacroQueue();
            _snapshotProvider = new WorkbookSnapshotProvider(_log);
            _hitTester = new ExcelHitTester(_snapshotProvider, _log);
            _galleryBuilder = new WorksheetGalleryBuilder(_snapshotProvider, _log);
            _previewHostThread = new PreviewHostThread(_log);
            _mouseHook = new ExcelDoubleClickHook(
                _decisionEngine,
                _settings,
                new WorksheetRegionDetector(),
                this);
        }

        internal SettingsManager Settings => _settings;

        public bool IsPreviewOpen => _previewHostThread.IsPreviewOpen;

        internal void Start()
        {
            _mouseHook.Install();

            if (ExcelDnaUtil.Application is ExcelInterop.Application app)
            {
                _eventBridge = new ExcelEventBridge(
                    app,
                    _settings,
                    _decisionEngine,
                    _hitTester,
                    () => IsPreviewOpen,
                    LaunchGalleryForTarget,
                    _log);
            }
        }

        public void QueueClickProbe(long probeRequestSeq, int screenX, int screenY, IntPtr windowHandle, long timestampMs)
        {
            if (Volatile.Read(ref _disposed) != 0)
            {
                return;
            }

            _macroQueue.Queue(() =>
            {
                if (Volatile.Read(ref _disposed) != 0 || IsPreviewOpen)
                {
                    return;
                }

                if (ExcelDnaUtil.Application is not ExcelInterop.Application app)
                {
                    return;
                }

                var settings = _settings.Current;
                if (!settings.Enabled)
                {
                    return;
                }

                var hit = _hitTester.ProbeAtPoint(
                    app,
                    screenX,
                    screenY,
                    windowHandle,
                    settings.IncludeWpsDispImg,
                    timestampMs);
                _decisionEngine.RecordProbeHit(probeRequestSeq, hit);
            });
        }

        public void QueueLaunchCached(ClickTargetRecord target)
        {
            if (Volatile.Read(ref _disposed) != 0)
            {
                return;
            }

            _macroQueue.Queue(() =>
            {
                if (Volatile.Read(ref _disposed) != 0 || IsPreviewOpen)
                {
                    return;
                }

                LaunchGalleryForTarget(target);
            });
        }

        public void QueueFallbackProbeAndLaunch(int screenX, int screenY, IntPtr windowHandle, long timestampMs)
        {
            if (Volatile.Read(ref _disposed) != 0)
            {
                return;
            }

            _macroQueue.Queue(() =>
            {
                if (Volatile.Read(ref _disposed) != 0 || IsPreviewOpen)
                {
                    return;
                }

                if (ExcelDnaUtil.Application is not ExcelInterop.Application app)
                {
                    return;
                }

                var settings = _settings.Current;
                if (!settings.Enabled)
                {
                    return;
                }

                var hit = _hitTester.ProbeAtPoint(
                    app,
                    screenX,
                    screenY,
                    windowHandle,
                    settings.IncludeWpsDispImg,
                    timestampMs);

                if (hit is not null && _decisionEngine.TryClaimLaunch(Environment.TickCount & int.MaxValue))
                {
                    LaunchGalleryForTarget(hit);
                }
            });
        }

        internal bool PreviewCurrentSelection()
        {
            if (Volatile.Read(ref _disposed) != 0)
            {
                return false;
            }

            if (ExcelDnaUtil.Application is not ExcelInterop.Application app)
            {
                return false;
            }

            var settings = _settings.Current;
            var hit = _hitTester.ProbeCurrentSelection(
                app,
                settings.IncludeWpsDispImg,
                Environment.TickCount & int.MaxValue);
            if (hit is null)
            {
                return false;
            }

            LaunchGalleryForTarget(hit);
            return true;
        }

        private void LaunchGalleryForTarget(ClickTargetRecord target)
        {
            if (Volatile.Read(ref _disposed) != 0 || IsPreviewOpen)
            {
                return;
            }

            if (ExcelDnaUtil.Application is not ExcelInterop.Application app)
            {
                return;
            }

            var settings = _settings.Current;
            var gallery = _galleryBuilder.Build(app, target, settings.IncludeWpsDispImg);
            if (gallery is null || gallery.Count == 0)
            {
                gallery?.Dispose();
                return;
            }

            var excelHwnd = IntPtr.Zero;
            try
            {
                excelHwnd = new IntPtr(app.Hwnd);
            }
            catch
            {
            }

            _previewHostThread.ShowGallery(gallery, settings, excelHwnd);
        }

        public void Dispose()
        {
            if (Interlocked.Exchange(ref _disposed, 1) != 0)
            {
                return;
            }

            _mouseHook.Dispose();
            _eventBridge?.Dispose();
            _previewHostThread.Dispose();
        }
    }
}
