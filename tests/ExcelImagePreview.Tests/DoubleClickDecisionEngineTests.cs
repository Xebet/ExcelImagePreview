using System;
using ExcelImagePreview.Input;
using Xunit;

namespace ExcelImagePreview.Tests;

public sealed class DoubleClickDecisionEngineTests
{
    [Fact]
    public void Click1ProbeHitFollowedByClick2WithinThreshold_SwallowsAndLaunches()
    {
        var engine = new DoubleClickDecisionEngine();
        var hwnd = new IntPtr(0x1234);

        engine.OnLeftButtonDown(500, 400, hwnd, 1000);
        var seq = engine.OnLeftButtonUp(501, 400, hwnd, 1020, isWorksheetArea: true);
        Assert.True(seq > 0);

        var hit = new ClickTargetRecord(
            HitTargetKind.FloatingShape,
            "Sheet1",
            42,
            "Picture 1",
            string.Empty,
            501,
            400,
            hwnd,
            1020);
        engine.RecordProbeHit(seq, hit);

        var decision = engine.OnLeftButtonDoubleClick(
            502,
            401,
            hwnd,
            1160,
            doubleClickTimeMs: 500,
            maxDoubleClickDx: 4,
            maxDoubleClickDy: 4,
            enabled: true,
            isPreviewOpen: false,
            isWorksheetArea: true,
            modifiersDown: false);

        Assert.Equal(DoubleClickAction.SwallowAndLaunchCached, decision.Action);
        Assert.NotNull(decision.CachedTarget);
        Assert.Equal(42, decision.CachedTarget!.ShapeId);

        // Trailing button up right after swallowed double click must NOT start a new probe.
        var trailingSeq = engine.OnLeftButtonUp(502, 401, hwnd, 1185, isWorksheetArea: true);
        Assert.Equal(0, trailingSeq);
    }

    [Fact]
    public void DraggingPastThreshold_ClearsCachedHitAndSkipsProbe()
    {
        var engine = new DoubleClickDecisionEngine();
        var hwnd = new IntPtr(0x1234);

        engine.OnLeftButtonDown(100, 100, hwnd, 1000);
        var seq = engine.OnLeftButtonUp(130, 100, hwnd, 1080, isWorksheetArea: true);
        Assert.Equal(0, seq);
    }

    [Fact]
    public void NormalTextCell_WithNullProbe_PassesThrough()
    {
        var engine = new DoubleClickDecisionEngine();
        var hwnd = new IntPtr(0x1234);

        engine.OnLeftButtonDown(250, 250, hwnd, 1000);
        var seq = engine.OnLeftButtonUp(250, 250, hwnd, 1015, isWorksheetArea: true);
        engine.RecordProbeHit(seq, null);

        var decision = engine.OnLeftButtonDoubleClick(
            250,
            250,
            hwnd,
            1150,
            doubleClickTimeMs: 500,
            maxDoubleClickDx: 4,
            maxDoubleClickDy: 4,
            enabled: true,
            isPreviewOpen: false,
            isWorksheetArea: true,
            modifiersDown: false);

        Assert.Equal(DoubleClickAction.PassThroughWithFallbackProbe, decision.Action);
    }

    [Fact]
    public void TryClaimLaunch_DedupesWithinWindow()
    {
        var engine = new DoubleClickDecisionEngine();
        Assert.True(engine.TryClaimLaunch(1000));
        Assert.False(engine.TryClaimLaunch(1100));
        Assert.True(engine.TryClaimLaunch(1500));
    }
}
