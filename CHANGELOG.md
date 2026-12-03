# Changelog

All notable changes to this project will be documented in this file.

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
