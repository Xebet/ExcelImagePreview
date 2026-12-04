using System;
using System.Threading;
using ExcelImagePreview.Diagnostics;
using ExcelImagePreview.Input;
using ExcelImagePreview.Interop;
using ExcelImagePreview.Settings;
using ExcelInterop = Microsoft.Office.Interop.Excel;

namespace ExcelImagePreview.Excel;

internal sealed class ExcelEventBridge : IDisposable
{
    private ExcelInterop.Application? _application;
    private ExcelInterop.AppEvents_Event? _appEvents;
    private readonly SettingsManager _settings;
    private readonly DoubleClickDecisionEngine _decisionEngine;
    private readonly ExcelHitTester _hitTester;
    private readonly Func<bool> _isPreviewOpen;
    private readonly Action<ClickTargetRecord, WorkbookSnapshotLease?> _launchPreview;
    private readonly IDiagnosticLog _log;
    private int _disposed;

    internal ExcelEventBridge(
        ExcelInterop.Application application,
        SettingsManager settings,
        DoubleClickDecisionEngine decisionEngine,
        ExcelHitTester hitTester,
        Func<bool> isPreviewOpen,
        Action<ClickTargetRecord, WorkbookSnapshotLease?> launchPreview,
        IDiagnosticLog? log = null)
    {
        _application = application ?? throw new ArgumentNullException(nameof(application));
        _appEvents = (ExcelInterop.AppEvents_Event)application;
        _settings = settings ?? throw new ArgumentNullException(nameof(settings));
        _decisionEngine = decisionEngine ?? throw new ArgumentNullException(nameof(decisionEngine));
        _hitTester = hitTester ?? throw new ArgumentNullException(nameof(hitTester));
        _isPreviewOpen = isPreviewOpen ?? throw new ArgumentNullException(nameof(isPreviewOpen));
        _launchPreview = launchPreview ?? throw new ArgumentNullException(nameof(launchPreview));
        _log = log ?? NullDiagnosticLog.Instance;

        _appEvents.SheetBeforeDoubleClick += OnSheetBeforeDoubleClick;
    }

    private void OnSheetBeforeDoubleClick(object sheetObject, ExcelInterop.Range targetRange, ref bool cancel)
    {
        if (Volatile.Read(ref _disposed) != 0 || cancel)
        {
            return;
        }

        try
        {
            var settings = _settings.Current;
            if (!settings.Enabled || _isPreviewOpen() || ExcelDoubleClickHook.HasModifierKeys())
            {
                return;
            }

            if (sheetObject is not ExcelInterop.Worksheet sheet)
            {
                return;
            }

            var cell = ExcelHitTester.NormalizeTopLeftCell(targetRange);
            var formula = ExcelHitTester.GetCellFormula(cell);
            var isDispImg = settings.IncludeWpsDispImg && OoxmlWorkbookImageExtractor.IsDispImgFormula(formula);
            var isWebImageFormula = OoxmlWorkbookImageExtractor.IsImageFormula(formula);
            var hasRichData = !isDispImg && !isWebImageFormula && ExcelHitTester.HasRichDataType(cell);

            if (!isDispImg && !isWebImageFormula && !hasRichData)
            {
                return;
            }

            var app = _application;
            if (Volatile.Read(ref _disposed) != 0 || app is null)
            {
                return;
            }

            var workbook = sheet.Parent as ExcelInterop.Workbook ?? app.ActiveWorkbook;
            if (workbook is null)
            {
                return;
            }

            var nowMs = NativeMethods.GetMonotonicTimestampMs();
            var (hit, lease) = _hitTester.ProbeEmbeddedRangeWithLease(
                workbook,
                sheet,
                cell,
                settings.IncludeWpsDispImg,
                nowMs);

            if (hit is null)
            {
                lease?.Dispose();
                return;
            }

            cancel = true;
            if (_decisionEngine.TryClaimLaunch(nowMs))
            {
                _launchPreview(hit, lease);
            }
            else
            {
                lease?.Dispose();
            }
        }
        catch (Exception ex)
        {
            _log.Error("Error in SheetBeforeDoubleClick handler.", ex);
        }
    }

    public void Dispose()
    {
        if (Interlocked.Exchange(ref _disposed, 1) != 0)
        {
            return;
        }

        var appEvents = _appEvents;
        _appEvents = null;
        _application = null;

        if (appEvents is not null)
        {
            try
            {
                appEvents.SheetBeforeDoubleClick -= OnSheetBeforeDoubleClick;
            }
            catch
            {
            }
        }
    }
}
