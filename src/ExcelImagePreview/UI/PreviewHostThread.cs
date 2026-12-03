using System;
using System.Threading;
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
    private ManualResetEventSlim? _readySignal;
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
                        try
                        {
                            _activeWindow.Close();
                        }
                        catch
                        {
                        }

                        _activeWindow = null;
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
                }
            }));
        }
        catch (Exception ex)
        {
            gallery.Dispose();
            _log.Error("Failed to dispatch preview overlay to STA UI thread.", ex);
        }
    }

    private Dispatcher? EnsureDispatcher()
    {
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

            _readySignal?.Dispose();
            _readySignal = new ManualResetEventSlim(false);
            _staThread = new Thread(RunDispatcherLoop)
            {
                Name = "ExcelImagePreview.WpfUi",
                IsBackground = true
            };
            _staThread.SetApartmentState(ApartmentState.STA);
            _staThread.Start();
        }

        _readySignal?.Wait(TimeSpan.FromSeconds(5));
        lock (_sync)
        {
            return _dispatcher;
        }
    }

    private void RunDispatcherLoop()
    {
        try
        {
            var currentDispatcher = Dispatcher.CurrentDispatcher;
            lock (_sync)
            {
                _dispatcher = currentDispatcher;
            }

            _readySignal?.Set();
            Dispatcher.Run();
        }
        catch (Exception ex)
        {
            _log.Error("Preview UI dispatcher terminated unexpectedly.", ex);
            _readySignal?.Set();
        }
    }

    public void Dispose()
    {
        Dispatcher? dispatcherToStop;
        Thread? threadToJoin;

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
            _dispatcher = null;
            _staThread = null;
        }

        if (dispatcherToStop is not null && !dispatcherToStop.HasShutdownStarted)
        {
            try
            {
                dispatcherToStop.BeginInvoke(new Action(() =>
                {
                    try
                    {
                        _activeWindow?.Close();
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

        if (threadToJoin is not null && Thread.CurrentThread != threadToJoin)
        {
            threadToJoin.Join(TimeSpan.FromSeconds(2));
        }

        _readySignal?.Dispose();
        _readySignal = null;
    }
}
