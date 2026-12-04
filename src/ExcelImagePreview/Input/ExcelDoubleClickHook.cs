using System;
using System.Runtime.InteropServices;
using System.Threading;
using ExcelImagePreview.Interop;
using ExcelImagePreview.Settings;

namespace ExcelImagePreview.Input;

internal interface IPreviewLaunchCoordinator
{
    bool IsPreviewOpen { get; }
    void QueueClickProbe(long probeRequestSeq, int screenX, int screenY, IntPtr windowHandle, long timestampMs);
    void QueueLaunchCached(ClickTargetRecord target);
    void QueueFallbackProbeAndLaunch(int screenX, int screenY, IntPtr windowHandle, long timestampMs);
}

internal sealed class ExcelDoubleClickHook : IDisposable
{
    private const int VkShift = 0x10;
    private const int VkControl = 0x11;
    private const int VkMenu = 0x12;

    private readonly DoubleClickDecisionEngine _decisionEngine;
    private readonly SettingsManager _settings;
    private readonly IWorksheetRegionDetector _regionDetector;
    private readonly IPreviewLaunchCoordinator _coordinator;
    private readonly NativeMethods.MouseProc _callback;
    private readonly HookLifetime _lifetime;
    private int _disposed;

    internal ExcelDoubleClickHook(
        DoubleClickDecisionEngine decisionEngine,
        SettingsManager settings,
        IWorksheetRegionDetector regionDetector,
        IPreviewLaunchCoordinator coordinator)
    {
        _decisionEngine = decisionEngine ?? throw new ArgumentNullException(nameof(decisionEngine));
        _settings = settings ?? throw new ArgumentNullException(nameof(settings));
        _regionDetector = regionDetector ?? throw new ArgumentNullException(nameof(regionDetector));
        _coordinator = coordinator ?? throw new ArgumentNullException(nameof(coordinator));

        _callback = HookCallback;
        _lifetime = new HookLifetime(InstallNativeHook, NativeMethods.UnhookWindowsHookEx);
        _settings.Changed += OnSettingsChanged;
    }

    internal void Install() => _lifetime.Install();

    public void Dispose()
    {
        if (Interlocked.Exchange(ref _disposed, 1) != 0)
        {
            return;
        }

        _settings.Changed -= OnSettingsChanged;
        _lifetime.Dispose();
    }

    private void OnSettingsChanged(object? sender, EventArgs args)
    {
        _decisionEngine.Reset();
    }

    private IntPtr InstallNativeHook() => NativeMethods.SetWindowsHookEx(
        NativeMethods.WhMouse,
        _callback,
        IntPtr.Zero,
        NativeMethods.GetCurrentThreadId());

    private IntPtr HookCallback(int code, IntPtr wParam, IntPtr lParam)
    {
        if (Volatile.Read(ref _disposed) != 0 || code != NativeMethods.HcAction)
        {
            return NativeMethods.CallNextHookEx(IntPtr.Zero, code, wParam, lParam);
        }

        var message = wParam.ToInt32();
        if (message != NativeMethods.WmLButtonDown &&
            message != NativeMethods.WmLButtonUp &&
            message != NativeMethods.WmLButtonDblClk)
        {
            return NativeMethods.CallNextHookEx(IntPtr.Zero, code, wParam, lParam);
        }

        try
        {
            var data = Marshal.PtrToStructure<NativeMethods.MouseHookStructEx>(lParam);
            var settings = _settings.Current;
            if (!settings.Enabled || _coordinator.IsPreviewOpen)
            {
                return NativeMethods.CallNextHookEx(IntPtr.Zero, code, wParam, lParam);
            }

            var isWorksheet = _regionDetector.IsWorksheetArea(data.WindowHandle, data.Point);
            var nowMs = NativeMethods.GetMonotonicTimestampMs();

            if (message == NativeMethods.WmLButtonDown)
            {
                if (isWorksheet)
                {
                    _decisionEngine.OnLeftButtonDown(data.Point.X, data.Point.Y, data.WindowHandle, nowMs);
                }
                else
                {
                    _decisionEngine.Reset();
                }

                return NativeMethods.CallNextHookEx(IntPtr.Zero, code, wParam, lParam);
            }

            if (message == NativeMethods.WmLButtonUp)
            {
                if (HasModifierKeys())
                {
                    _decisionEngine.Reset();
                    return NativeMethods.CallNextHookEx(IntPtr.Zero, code, wParam, lParam);
                }

                var probeSeq = _decisionEngine.OnLeftButtonUp(
                    data.Point.X,
                    data.Point.Y,
                    data.WindowHandle,
                    nowMs,
                    isWorksheet);

                if (probeSeq > 0)
                {
                    _coordinator.QueueClickProbe(probeSeq, data.Point.X, data.Point.Y, data.WindowHandle, nowMs);
                }

                return NativeMethods.CallNextHookEx(IntPtr.Zero, code, wParam, lParam);
            }

            // WM_LBUTTONDBLCLK
            var decision = _decisionEngine.OnLeftButtonDoubleClick(
                data.Point.X,
                data.Point.Y,
                data.WindowHandle,
                nowMs,
                NativeMethods.GetDoubleClickTime(),
                NativeMethods.GetSystemMetrics(NativeMethods.SmCxDoubleClk),
                NativeMethods.GetSystemMetrics(NativeMethods.SmCyDoubleClk),
                settings.Enabled,
                _coordinator.IsPreviewOpen,
                isWorksheet,
                HasModifierKeys());

            switch (decision.Action)
            {
                case DoubleClickAction.SwallowAndLaunchCached when decision.CachedTarget is not null:
                    _coordinator.QueueLaunchCached(decision.CachedTarget);
                    return new IntPtr(1);

                case DoubleClickAction.SwallowOnly:
                    return new IntPtr(1);

                case DoubleClickAction.PassThroughWithFallbackProbe:
                    _coordinator.QueueFallbackProbeAndLaunch(data.Point.X, data.Point.Y, data.WindowHandle, nowMs);
                    return NativeMethods.CallNextHookEx(IntPtr.Zero, code, wParam, lParam);

                default:
                    return NativeMethods.CallNextHookEx(IntPtr.Zero, code, wParam, lParam);
            }
        }
        catch
        {
            return NativeMethods.CallNextHookEx(IntPtr.Zero, code, wParam, lParam);
        }
    }

    internal static bool HasModifierKeys() =>
        IsKeyDown(VkShift) || IsKeyDown(VkControl) || IsKeyDown(VkMenu);

    private static bool IsKeyDown(int virtualKey) =>
        (GetKeyState(virtualKey) & unchecked((short)0x8000)) != 0;

    [DllImport("user32.dll")]
    private static extern short GetKeyState(int virtualKey);
}
