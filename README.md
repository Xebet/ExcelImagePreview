# ExcelImagePreview

[简体中文](README.zh-CN.md)

WPS-style double-click full-screen image lightbox preview add-in for desktop Microsoft Excel on Windows. Supports both **embedded in-cell images** and **floating picture shapes**, packaged as single-file `.xll` add-ins (`x64` and `x86`) with zero runtime installers required.

![ExcelImagePreview Lightbox Preview](docs/assets/preview-demo.png)

## Features

- **Double-Click Trigger for Both Embedded & Floating Images**
  - Floating pictures (`msoPicture`, `msoLinkedPicture`, and pictures inside `msoGroup`), swallowing Excel's double-click so the "Format Picture" pane does not pop up.
  - Microsoft 365 native **Place in Cell** (`_localImage`) and `=IMAGE(...)` formula cells, preventing cell edit mode from opening.
  - WPS-created `=DISPIMG("ID...", 1)` embedded cell images (`xl/cellimages.xml`).
  - Merged-cell aware; ignores normal text cells and non-image rich data (such as Stocks/Geography).
- **Primary-Screen Full-Screen Lightbox with Dimmed Backdrop**
  - Opens edge-to-edge on the primary monitor by default (switchable to the active Excel monitor via Ribbon), dimming the background behind the image (`80%` opacity default; `70%` / `80%` / `90%` configurable).
- **Four Ways to Close**
  - Click the top-right circular `×` button.
  - Press `Esc`.
  - Click any empty non-image backdrop area (safe against image pan-drag releases).
  - Double-click directly on the previewed image again.
- **Proximity-Revealed Left / Right Navigation (`<` & `>`)**
  - Moving the mouse near the left or right edge smoothly reveals `<` and `>` controls; clicking anywhere inside the edge zone switches to the previous or next visible image on the active worksheet.
- **Actual Size by Default & Smart Auto-Fit**
  - Displays normal images at exact `100%` pixel-for-pixel size (`PixelWidth / DPI`), automatically scales oversized images to fit comfortably inside the preview viewport, and shows the live zoom percentage in the bottom-right corner (click the percentage pill to toggle `100%` / `Fit`).
- **Smooth Zoom, Pan & Minimalist Bottom Toolbar**
  - Scroll mouse wheel to zoom smoothly (`5%`–`1600%`, cursor-anchored when over the image); drag with left mouse button to pan.
  - Fixed minimalist bottom pill toolbar with crisp icons in order: **Zoom In**, **Zoom Out**, **Previous**, **Next**, **Download Original Image** (saves unmodified raw embedded bytes).
- **Keyboard Shortcuts**
  - `Esc` Close · `←` / `→` Previous / Next · `+` / `-` Zoom In / Out · `0` Actual Size (`100%`) · `F` Fit to Window · `Ctrl+S` Download Image
- **Local & Private**
  - Runs 100% locally inside the Excel process; no network calls, telemetry, or external uploads.

## Installation

1. Download `ExcelImagePreview-v0.1.1-x64.zip` (for 64-bit Excel, most common) or `ExcelImagePreview-v0.1.1-x86.zip` (for 32-bit Excel) from [Releases](https://github.com/Xebet/ExcelImagePreview/releases).
2. Extract the ZIP to a folder, close all Excel windows, and run `Install-CurrentUser.ps1` (or manually copy and unblock the `.xll`).
3. Open Excel → **File** → **Options** → **Add-ins** → **Manage: Excel Add-ins** → **Go** → **Browse**, and select `%LocalAppData%\ExcelImagePreview\AddIn\ExcelImagePreview64.xll` (or `ExcelImagePreview32.xll`).
4. See [INSTALL.txt](INSTALL.txt) for step-by-step instructions and troubleshooting.

## Ribbon Controls

Under **Add-ins → Image Preview**, you can:
- Toggle **Double-Click Preview** on/off.
- Click **Preview Selected** to launch preview for the currently selected image or image cell.
- Switch **Preview Monitor** (`Primary Monitor` vs `Active Excel Monitor`).
- Adjust **Backdrop Dimming** (`70%`, `80%`, `90%`).
- Restore defaults, inspect version/architecture (`=ExcelImagePreviewVersion()`), or open the add-in folder.

## Building from Source

Requirements:
- Windows with [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0) (targets `.NET Framework 4.8` via `Microsoft.NETFramework.ReferenceAssemblies`)

```powershell
dotnet restore ExcelImagePreview.sln --configfile NuGet.Config --locked-mode
dotnet build ExcelImagePreview.sln -c Release --no-restore
dotnet test ExcelImagePreview.sln -c Release --no-build --no-restore
./build/Package-Release.ps1 -Version 0.1.1
./build/Verify-Release.ps1
```

## License

MIT License — see [LICENSE](LICENSE) and [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
