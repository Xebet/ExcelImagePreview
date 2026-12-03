using System;

namespace ExcelImagePreview.Input;

internal sealed class HookLifetime : IDisposable
{
    private readonly Func<IntPtr> _install;
    private readonly Func<IntPtr, bool> _uninstall;
    private readonly object _sync = new object();
    private IntPtr _hookHandle;
    private bool _disposed;

    internal HookLifetime(Func<IntPtr> install, Func<IntPtr, bool> uninstall)
    {
        _install = install ?? throw new ArgumentNullException(nameof(install));
        _uninstall = uninstall ?? throw new ArgumentNullException(nameof(uninstall));
    }

    internal bool IsInstalled
    {
        get
        {
            lock (_sync)
            {
                return _hookHandle != IntPtr.Zero && !_disposed;
            }
        }
    }

    internal void Install()
    {
        lock (_sync)
        {
            if (_disposed || _hookHandle != IntPtr.Zero)
            {
                return;
            }

            _hookHandle = _install();
        }
    }

    public void Dispose()
    {
        IntPtr handleToRemove;
        lock (_sync)
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            handleToRemove = _hookHandle;
            _hookHandle = IntPtr.Zero;
        }

        if (handleToRemove != IntPtr.Zero)
        {
            _uninstall(handleToRemove);
        }
    }
}
