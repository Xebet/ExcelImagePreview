# ExcelImagePreview（Excel 图片双击放大预览加载项）

[English](README.md)

为 Windows 桌面版 Microsoft Excel 打造的加载项，实现类似 WPS 的**双击图片主屏放大预览**体验。同时支持**嵌入单元格图片**与**浮动图片**，打包为独立单文件 `.xll`（支持 64 位与 32 位 Excel），无需额外安装运行时。

![ExcelImagePreview 预览界面](docs/assets/preview-demo.png)

## 核心功能

- **双击嵌入图片或浮动图片自动主屏预览**
  - **浮动图片**：支持普通图片（`msoPicture`）、链接图片（`msoLinkedPicture`）以及组合图形中的图片（`msoGroup`）；双击时拦截默认行为，不会弹出“设置图片格式”侧边栏。
  - **嵌入单元格图片**：支持 Microsoft 365 原生“置于单元格中”（`Place in Cell` / `_localImage`）、`=IMAGE(...)` 公式图片以及 WPS 格式 `=DISPIMG("ID...", 1)` 嵌入图片；自动识别合并单元格并阻止进入编辑状态，普通文本单元格与股票/地理等非图片富数据完全不受影响。
- **自适应 Excel 窗口 / 全屏预览与原背景压暗**
  - 默认严格跟随当前 Excel 窗口区域：最大化时全屏铺满，非全屏窗口化时自动限制在 Excel 窗口内部压暗预览，不遮挡桌面其他软件（也可在功能区切换为主屏全屏或当前屏全屏）；背景压暗默认 `80%` 不透明度，支持 `70%` / `80%` / `90%` 调节。
- **四种关闭方式**
  - 点击右上角 `×` 关闭按钮。
  - 按下键盘 `Esc` 键关闭。
  - 点击图片以外的任意空白背景区域关闭（拖动图片不会误触发关闭）。
  - 再次双击正在预览的图片关闭。
- **左右靠近显现 `<` 与 `>` 切换**
  - 鼠标靠近图片左右两侧热区时，柔和显现 `<` 和 `>` 按钮；点击左右附近区域即可切换当前工作表中的上一张 / 下一张可见图片。
- **默认实际大小 + 大图自适应**
  - 普通尺寸图片默认以精确像素 `100%` 实际大小显示；超出窗口尺寸的大图自动等比缩放至适合窗口预览的大小。
- **滚轮缩放、拖拽平移与底部一体化简约工具栏**
  - 鼠标滚轮平滑放大/缩小（`5%`–`1600%`，光标位于图片内时以鼠标为中心缩放），左键按住图片可自由拖拽查看细节。
  - 预览图片下方固定显示简约半透明胶囊工具栏，依次集成：**放大**、**缩小**、**上一张**、**下一张**、**下载图片**（保存原始未重编码图像字节）以及 **缩放百分比**（点击可在 `100%` 与 `适合窗口` 间切换）。
- **键盘快捷键**
  - `Esc` 关闭 · `←` / `→` 上一张 / 下一张 · `+` / `-` 放大 / 缩小 · `0` 100% 实际大小 · `F` 适合窗口 · `Ctrl+S` 下载图片
- **纯本地运行**
  - 全程在本地 Excel 进程内处理，不联网、不上传工作簿、无任何遥测。

## 安装方法

1. 前往 [Releases](https://github.com/Xebet/ExcelImagePreview/releases) 下载对应架构的压缩包：
   - `ExcelImagePreview-v0.1.3-x64.zip`（64 位 Excel，绝大多数用户选择此项）
   - `ExcelImagePreview-v0.1.3-x86.zip`（32 位 Excel）
2. 解压到本地文件夹，关闭所有 Excel 窗口，右键以 PowerShell 运行 `Install-CurrentUser.ps1`。
   - 脚本会校验 SHA-256、解除网络下载阻止标记（`Unblock-File`），并安装到 `%LocalAppData%\ExcelImagePreview\AddIn\`。
3. 打开 Excel → **文件** → **选项** → **加载项** → 底部 **管理：Excel 加载项** → **转到** → **浏览**，选择已安装的 `ExcelImagePreview64.xll`（或 `ExcelImagePreview32.xll`）并勾选确定。
4. 安装与卸载详情请参阅 [INSTALL.txt](INSTALL.txt)。

## 功能区设置项

加载后可在 Excel **加载项 → Image Preview** 分组中进行设置：
- **Double-Click Preview**：启用或暂停双击预览。
- **Preview Selected**：直接预览当前选中的图片或图片单元格。
- **Preview Area**：选择 **Excel Window (Excel 窗口内)**（默认）、**Primary Monitor (主屏全屏)** 或 **Active Monitor (当前屏全屏)**。
- **Backdrop Dimming**：调整背景压暗透明度（`70%` / `80%` / `90%`）。
- **Restore Defaults / About / Open Add-in Folder**：恢复默认配置、查看版本（工作表函数 `=ExcelImagePreviewVersion()`）、打开加载项所在目录。

## 从源码构建

环境要求：Windows + [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0)（通过引用程序集包编译为 `.NET Framework 4.8`）。

```powershell
dotnet restore ExcelImagePreview.sln --configfile NuGet.Config --locked-mode
dotnet build ExcelImagePreview.sln -c Release --no-restore
dotnet test ExcelImagePreview.sln -c Release --no-build --no-restore
./build/Package-Release.ps1 -Version 0.1.3
./build/Verify-Release.ps1
```

## 开源协议

MIT License — 详见 [LICENSE](LICENSE) 与 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。
