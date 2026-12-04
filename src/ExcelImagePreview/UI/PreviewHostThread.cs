using System;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;
using ExcelImagePreview.Diagnostics;
using ExcelImagePreview.Imaging;
using ExcelImagePreview.Settings;

namespace ExcelImagePreview.UI;

internal sealed class PreviewHostThread : IDisposable
{
    private readonly IDiagnosticLog _log;
    private readonly object _sync = new object();
    private Thread? _staThread;
    private Dispatcher? _dispatcher;
    private TaskCompletionSource<Dispatcher?>? _startupTcs;
    private PreviewOverlayWindow? _activeWindow;
    private volatile bool _isPreviewOpen;
    private bool _disposed;

    internal PreviewHostThread(IDiagnosticLog? log = null)
    {
        _log = log ?? NullDiagnosticLog.Instance;
    }

    internal bool IsPreviewOpen => _isPreviewOpen;

    internal void ShowGallery(PreviewGallery gallery, PreviewSettings settings, IntPtr excelOwnerHwnd)
    {
        if (gallery is null)
        {
            return;
        }

        if (_disposed || gallery.Count == 0)
        {
            gallery.Dispose();
            return;
        }

        var dispatcher = EnsureDispatcher();
        if (dispatcher is null)
        {
            gallery.Dispose();
            return;
        }

        try
        {
            dispatcher.BeginInvoke(new Action(() =>
            {
                if (_disposed)
                {
                    gallery.Dispose();
                    return;
                }

                try
                {
                    if (_activeWindow is not null)
                    {
                        var existing = _activeWindow;
                        _activeWindow = null;
                        _isPreviewOpen = false;
                        try
                        {
                            existing.CloseForHostShutdown();
                        }
                        catch
                        {
                        }
                    }

                    var window = new PreviewOverlayWindow(gallery, settings, excelOwnerHwnd);
                    _activeWindow = window;
                    _isPreviewOpen = true;

                    window.Closed += (_, _) =>
                    {
                        if (ReferenceEquals(_activeWindow, window))
                        {
                            _activeWindow = null;
                            _isPreviewOpen = false;
                            ShutdownCurrentDispatcherOnClose(Dispatcher.CurrentDispatcher);
                        }
                    };

                    window.Show();
                    window.Activate();
                }
                catch (Exception ex)
                {
                    _isPreviewOpen = false;
                    _activeWindow = null;
                    gallery.Dispose();
                    _log.Error("Failed to open preview overlay window.", ex);
                    ShutdownCurrentDispatcherOnClose(Dispatcher.CurrentDispatcher);
                }
            }));
        }
        catch (Exception ex)
        {
            gallery.Dispose();
            _log.Error("Failed to dispatch preview overlay to STA UI thread.", ex);
        }
    }

    internal void CloseActivePreviewForTest()
    {
        Dispatcher? dispatcher;
        lock (_sync)
        {
            dispatcher = _dispatcher;
        }

        if (dispatcher is null || dispatcher.HasShutdownStarted)
        {
            return;
        }

        try
        {
            dispatcher.Invoke(() => _activeWindow?.CloseForHostShutdown());
        }
        catch
        {
        }
    }

    private void ShutdownCurrentDispatcherOnClose(Dispatcher closingDispatcher)
    {
        lock (_sync)
        {
            if (ReferenceEquals(_dispatcher, closingDispatcher))
            {
                _dispatcher = null;
                _staThread = null;
            }
        }

        if (!closingDispatcher.HasShutdownStarted)
        {
            closingDispatcher.BeginInvokeShutdown(DispatcherPriority.Background);
        }
    }

    private Dispatcher? EnsureDispatcher()
    {
        Task<Dispatcher?> readyTask;
        lock (_sync)
        {
            if (_disposed)
            {
                return null;
            }

            if (_dispatcher is not null && !_dispatcher.HasShutdownStarted)
            {
                return _dispatcher;
            }

            if (_startupTcs is not null && !_startupTcs.Task.IsCompleted)
            {
                readyTask = _startupTcs.Task;
            }
            else
            {
                var readyTcs = new TaskCompletionSource<Dispatcher?>(TaskCreationOptions.RunContinuationsAsynchronously);
                _startupTcs = readyTcs;
                readyTask = readyTcs.Task;

                var thread = new Thread(RunDispatcherLoop)
                {
                    Name = "ExcelImagePreview.WpfUi",
                    IsBackground = true
                };
                thread.SetApartmentState(ApartmentState.STA);
                _staThread = thread;
                thread.Start(readyTcs);
            }
        }

        readyTask.Wait(TimeSpan.FromSeconds(5));
        lock (_sync)
        {
            return _disposed ? null : _dispatcher;
        }
    }

    private void RunDispatcherLoop(object? state)
    {
        var readyTcs = (TaskCompletionSource<Dispatcher?>)state!;
        try
        {
            var currentDispatcher = Dispatcher.CurrentDispatcher;
            lock (_sync)
            {
                if (_disposed)
                {
                    if (ReferenceEquals(_startupTcs, readyTcs))
                    {
                        _startupTcs = null;
                    }

                    readyTcs.TrySetResult(null);
                    currentDispatcher.InvokeShutdown();
                    return;
                }

                _dispatcher = currentDispatcher;
                if (ReferenceEquals(_startupTcs, readyTcs))
                {
                    _startupTcs = null;
                }
            }

            readyTcs.TrySetResult(currentDispatcher);
            Dispatcher.Run();
        }
        catch (Exception ex)
        {
            _log.Error("Preview UI dispatcher terminated unexpectedly.", ex);
            readyTcs.TrySetResult(null);
        }
    }

    public void Dispose() => Dispose(allowJoin: true);

    internal void Dispose(bool allowJoin)
    {
        Dispatcher? dispatcherToStop;
        Thread? threadToJoin;
        TaskCompletionSource<Dispatcher?>? startupToCancel;

        lock (_sync)
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            _isPreviewOpen = false;
            dispatcherToStop = _dispatcher;
            threadToJoin = _staThread;
            startupToCancel = _startupTcs;
            _dispatcher = null;
            _staThread = null;
            _startupTcs = null;
        }

        startupToCancel?.TrySetResult(null);

        if (dispatcherToStop is not null && !dispatcherToStop.HasShutdownStarted)
        {
            try
            {
                dispatcherToStop.BeginInvoke(new Action(() =>
                {
                    try
                    {
                        _activeWindow?.CloseForHostShutdown();
                    }
                    catch
                    {
                    }

                    _activeWindow = null;
                    dispatcherToStop.BeginInvokeShutdown(DispatcherPriority.Normal);
                }));
            }
            catch
            {
            }
        }

        if (allowJoin && threadToJoin is not null && Thread.CurrentThread != threadToJoin)
        {
            threadToJoin.Join(TimeSpan.FromSeconds(2));
        }
    }
}
