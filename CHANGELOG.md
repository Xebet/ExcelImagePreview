# Changelog

All notable changes to this project will be documented in this file.

## [0.1.3] - 2026-12-04

### Fixed
- Override `ExcelRibbon.OnBeginShutdown` and `OnDisconnection` (`IDTExtensibility2`) and add `AppDomain` `DomainUnload`/`ProcessExit` safety-net handlers so the Win32 `WH_MOUSE` hook, COM `SheetBeforeDoubleClick` sink, and background WPF UI dispatcher thread tear down cleanly when Excel exits—preventing CLR teardown `0xC0020001` crashes, zombie `EXCEL.EXE` processes, and Windows/Office auto-recovery restarts after closing all Excel windows.
- Automatically shut down the WPF preview STA dispatcher whenever a preview window closes so no idle WPF thread lingers inside `EXCEL.EXE` between previews.
- Guard Ribbon callbacks, macro queue callbacks, and `WH_MOUSE` hook callbacks against post-shutdown re-entry, and ensure `PreviewHostThread` dispatcher startup cannot hit `ObjectDisposedException` under concurrent initialization/disposal.
- Switch internal click/launch debounce timestamps to monotonic 64-bit `GetTickCount64()` with explicit first-event state flags to avoid 32-bit `Environment.TickCount` 24.85-day wraparound bugs.
- Handle `Alt+F4` cleanly in `PreviewOverlayWindow`, avoid re-activating a closing overlay after dismissing the Save File dialog, and guard background decode/prefetch continuations during window close/dispatcher shutdown.
- Avoid redundant full-sheet OOXML XML parses when populating the saved rich-image cell probe cache in `WorkbookSnapshotProvider`, and tighten `=IMAGE(...)` formula regex delimiter matching.

## [0.1.2] - 2026-12-03

### Changed
- Constrain the preview overlay and dimmed backdrop strictly inside Excel's visible window bounds by default (`PreviewMonitorMode.ExcelWindow`) using `DwmGetWindowAttribute` (`DWMWA_EXTENDED_FRAME_BOUNDS`), with rounded window corners when non-fullscreen and automatic close if focus leaves to another application; fullscreen `Primary Monitor` and `Active Monitor` remain selectable from the Ribbon.
- Integrate the interactive zoom percentage indicator (`100%` / `Fit` toggle) directly into the unified bottom-center pill toolbar alongside Zoom In, Zoom Out, Previous, Next, and Download.
- Scale safe viewport margins and proximity navigation hotzones proportionally inside narrower/shorter windowed Excel frames.

## [0.1.1] - 2026-12-03

### Fixed
- Properly extract `Excel.Shape` from legacy Excel 365 `RangeFromPoint` COM wrappers (`Picture` and `GroupObject`) so grouped pictures are reliably hit-tested on double-click.
- Avoid invoking `Workbook.SaveCopyAs` during single-click (`Click-1`) probe on unsaved/dirty workbooks, and reuse a single OOXML snapshot lease between `SheetBeforeDoubleClick` validation and `WorksheetGalleryBuilder`.
- Exclude AutoFilter-collapsed zero-height/zero-width floating shapes (`xlMoveAndSize`) from the preview gallery unless explicitly triggered.
- Inspect actual pixel alpha bytes in `ImageDecoder` so opaque 32bpp images render directly on the dimmed backdrop without a checkerboard.
- Explicitly set window focus/foreground on the STA WPF preview overlay so `Esc` and keyboard navigation work immediately on launch; temporarily release `Topmost` while the save-file dialog is modal.
- Expand left/right proximity hover zones to `180` DIPs with clearer hover visual feedback, and log add-in startup errors to the local diagnostic log.

### Added
- Expanded STA WPF overlay interaction tests (close button, Esc, backdrop click, double-click image close, mouse wheel anchored zoom, percentage toggle, pan, transparency detection, raw download preservation) and full live Excel 365 64-bit COM smoke test coverage.

## [0.1.0] - 2026-12-03

### Added
- Double-click detection for both floating pictures (`msoPicture`, `msoLinkedPicture`, `msoGroup`) and embedded in-cell images (Microsoft 365 native `Place in Cell`, `=IMAGE(...)`, and WPS `=DISPIMG(...)`).
- Full-screen primary-monitor lightbox overlay with dimmed background (`70%` / `80%` / `90%` configurable, `80%` default).
- Four close methods: top-right `×` button, `Esc` key, click empty non-image backdrop, and double-click the preview image again.
- Proximity-revealed left (`<`) and right (`>`) navigation zones to browse visible worksheet images in natural reading order.
- Actual `100%` pixel size by default, automatic fit-to-viewport scaling for oversized images, cursor-anchored mouse wheel zoom (`5%`–`1600%`), left-drag panning, and clickable bottom-right zoom percentage pill.
- Fixed minimalist bottom toolbar with Zoom In, Zoom Out, Previous, Next, and Download Original Image controls.
- Ribbon integration (`Add-ins → Image Preview`) and `=ExcelImagePreviewVersion()` diagnostic function.
- Single-file packed x64 and x86 `.xll` builds with transactional installer/uninstaller scripts and automated unit/UI/smoke tests.
