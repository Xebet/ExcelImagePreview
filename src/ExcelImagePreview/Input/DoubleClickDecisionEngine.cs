using System;

namespace ExcelImagePreview.Input;

internal enum DoubleClickAction
{
    PassThrough = 0,
    SwallowAndLaunchCached = 1,
    PassThroughWithFallbackProbe = 2,
    SwallowOnly = 3
}

internal readonly struct DoubleClickDecision
{
    internal DoubleClickDecision(DoubleClickAction action, ClickTargetRecord? cachedTarget)
    {
        Action = action;
        CachedTarget = cachedTarget;
    }

    internal DoubleClickAction Action { get; }
    internal ClickTargetRecord? CachedTarget { get; }
}

internal sealed class DoubleClickDecisionEngine
{
    private const int DragThresholdPixels = 4;
    private const int MinClickTolerancePixels = 12;
    private const long SwallowedUpSuppressMs = 250;
    private const long LaunchDedupeMs = 350;

    private readonly object _sync = new object();

    private bool _hasPendingDown;
    private int _downX;
    private int _downY;
    private IntPtr _downWindow;
    private long _downTimestampMs;

    private long _lastProbeRequestSeq;
    private bool _hasSwallowedDblClk;
    private long _swallowedDblClkAtMs;
    private bool _hasLastLaunch;
    private long _lastLaunchAtMs;
    private ClickTargetRecord? _cachedHit;

    internal void Reset()
    {
        lock (_sync)
        {
            _hasPendingDown = false;
            _cachedHit = null;
            _lastProbeRequestSeq++;
        }
    }

    internal void OnLeftButtonDown(int screenX, int screenY, IntPtr windowHandle, long timestampMs)
    {
        lock (_sync)
        {
            _hasPendingDown = true;
            _downX = screenX;
            _downY = screenY;
            _downWindow = windowHandle;
            _downTimestampMs = timestampMs;
        }
    }

    internal long OnLeftButtonUp(
        int screenX,
        int screenY,
        IntPtr windowHandle,
        long timestampMs,
        bool isWorksheetArea)
    {
        lock (_sync)
        {
            var wasPending = _hasPendingDown;
            var downX = _downX;
            var downY = _downY;
            var downWindow = _downWindow;
            _hasPendingDown = false;

            if (_hasSwallowedDblClk && IsWithinWindow(timestampMs, _swallowedDblClkAtMs, SwallowedUpSuppressMs))
            {
                return 0;
            }

            if (!isWorksheetArea)
            {
                _cachedHit = null;
                return 0;
            }

            if (wasPending && downWindow == windowHandle)
            {
                if (Math.Abs(screenX - downX) > DragThresholdPixels ||
                    Math.Abs(screenY - downY) > DragThresholdPixels)
                {
                    _cachedHit = null;
                    return 0;
                }
            }

            _cachedHit = null;
            _lastProbeRequestSeq++;
            return _lastProbeRequestSeq;
        }
    }

    internal void RecordProbeHit(long probeRequestSeq, ClickTargetRecord? record)
    {
        lock (_sync)
        {
            if (probeRequestSeq != _lastProbeRequestSeq)
            {
                return;
            }

            _cachedHit = record;
        }
    }

    internal DoubleClickDecision OnLeftButtonDoubleClick(
        int screenX,
        int screenY,
        IntPtr windowHandle,
        long timestampMs,
        uint doubleClickTimeMs,
        int maxDoubleClickDx,
        int maxDoubleClickDy,
        bool enabled,
        bool isPreviewOpen,
        bool isWorksheetArea,
        bool modifiersDown)
    {
        lock (_sync)
        {
            _hasPendingDown = false;

            if (!enabled || !isWorksheetArea || modifiersDown)
            {
                return new DoubleClickDecision(DoubleClickAction.PassThrough, null);
            }

            if (isPreviewOpen)
            {
                return new DoubleClickDecision(DoubleClickAction.PassThrough, null);
            }

            if (_hasLastLaunch && IsWithinWindow(timestampMs, _lastLaunchAtMs, LaunchDedupeMs))
            {
                return new DoubleClickDecision(DoubleClickAction.SwallowOnly, null);
            }

            var cached = _cachedHit;
            var tolX = Math.Max(MinClickTolerancePixels, maxDoubleClickDx);
            var tolY = Math.Max(MinClickTolerancePixels, maxDoubleClickDy);
            var maxAgeMs = Math.Max(500L, (long)doubleClickTimeMs + 300L);

            if (cached is not null &&
                cached.Kind != HitTargetKind.None &&
                cached.WindowHandle == windowHandle &&
                IsWithinWindow(timestampMs, cached.TimestampMs, maxAgeMs) &&
                Math.Abs(screenX - cached.ScreenX) <= tolX &&
                Math.Abs(screenY - cached.ScreenY) <= tolY)
            {
                _hasSwallowedDblClk = true;
                _swallowedDblClkAtMs = timestampMs;
                _hasLastLaunch = true;
                _lastLaunchAtMs = timestampMs;
                _cachedHit = null;
                return new DoubleClickDecision(DoubleClickAction.SwallowAndLaunchCached, cached);
            }

            return new DoubleClickDecision(DoubleClickAction.PassThroughWithFallbackProbe, null);
        }
    }

    internal bool TryClaimLaunch(long timestampMs)
    {
        lock (_sync)
        {
            if (_hasLastLaunch && IsWithinWindow(timestampMs, _lastLaunchAtMs, LaunchDedupeMs))
            {
                return false;
            }

            _hasLastLaunch = true;
            _lastLaunchAtMs = timestampMs;
            return true;
        }
    }

    private static bool IsWithinWindow(long nowMs, long previousMs, long windowMs)
    {
        var elapsed = nowMs - previousMs;
        return elapsed >= 0 && elapsed <= windowMs;
    }
}
