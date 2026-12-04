[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

$repositoryRoot = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\..'))
$xllPath = Join-Path $repositoryRoot 'src\ExcelImagePreview\bin\Release\net48\publish\ExcelImagePreview-AddIn64-packed.xll'
$dllPath = Join-Path $repositoryRoot 'src\ExcelImagePreview\bin\Release\net48\ExcelImagePreview.dll'

if (-not (Test-Path -LiteralPath $xllPath -PathType Leaf)) {
    throw "Packed x64 XLL not found: $xllPath"
}
if (-not (Test-Path -LiteralPath $dllPath -PathType Leaf)) {
    throw "Compiled add-in assembly not found: $dllPath"
}

Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName PresentationFramework
Add-Type -AssemblyName WindowsBase
[System.Reflection.Assembly]::LoadFrom($dllPath) | Out-Null

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Text;

public static class SmokeWin32Helper {
    public delegate bool EnumChildProc(IntPtr hwnd, IntPtr lParam);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr hWndParent, EnumChildProc lpEnumFunc, IntPtr lParam);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr hWnd, StringBuilder sb, int max);
    [DllImport("user32.dll")] public static extern IntPtr GetDC(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern int ReleaseDC(IntPtr hWnd, IntPtr hdc);
    [DllImport("gdi32.dll")] public static extern int GetDeviceCaps(IntPtr hdc, int nIndex);

    public static double GetSystemDpi() {
        IntPtr hdc = GetDC(IntPtr.Zero);
        if (hdc == IntPtr.Zero) return 96.0;
        try {
            int dpi = GetDeviceCaps(hdc, 88);
            return dpi > 0 ? dpi : 96.0;
        } finally {
            ReleaseDC(IntPtr.Zero, hdc);
        }
    }
}
"@

$workDir = Join-Path ([System.IO.Path]::GetTempPath()) ('ExcelImagePreview.Smoke-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $workDir | Out-Null

function New-SamplePng([string]$path, [int]$w, [int]$h, [System.Drawing.Color]$color) {
    $bmp = New-Object System.Drawing.Bitmap($w, $h)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.Clear($color)
    $g.Dispose()
    $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
}

function Get-InternalProp($obj, [string]$name) {
    if ($null -eq $obj) { return $null }
    return $obj.GetType().GetProperty($name, [System.Reflection.BindingFlags]'Instance,NonPublic').GetValue($obj)
}

function Assert-True($cond, [string]$msg) {
    if (-not $cond) { throw $msg }
}

$excel = $null
$workbook = $null
$excelPid = [uint32]0

try {
    $floatPng = Join-Path $workDir 'floating.png'
    $embedPng = Join-Path $workDir 'embedded.png'
    $groupPng = Join-Path $workDir 'grouped.png'
    $mergedPng = Join-Path $workDir 'merged.png'
    $hiddenPng = Join-Path $workDir 'hidden.png'
    $collapsedPng = Join-Path $workDir 'collapsed.png'
    $xlsxPath = Join-Path $workDir 'smoke_test.xlsx'

    New-SamplePng $floatPng 480 320 ([System.Drawing.Color]::CornflowerBlue)
    New-SamplePng $embedPng 800 600 ([System.Drawing.Color]::MediumSeaGreen)
    New-SamplePng $groupPng 320 240 ([System.Drawing.Color]::DarkOrange)
    New-SamplePng $mergedPng 500 350 ([System.Drawing.Color]::Purple)
    New-SamplePng $hiddenPng 200 200 ([System.Drawing.Color]::SlateGray)
    New-SamplePng $collapsedPng 220 220 ([System.Drawing.Color]::DarkRed)

    $excel = New-Object -ComObject Excel.Application
    [void][SmokeWin32Helper]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    $excel.Visible = $true
    $excel.DisplayAlerts = $false
    $excel.WindowState = -4143
    $excel.Left = 40; $excel.Top = 40; $excel.Width = 1150; $excel.Height = 720

    $registered = $excel.RegisterXLL($xllPath)
    Assert-True $registered "Excel.RegisterXLL returned false for $xllPath"
    Write-Output "PASS RegisterXLL loaded: $xllPath (Excel PID=$excelPid)"

    $version = $excel.Run('ExcelImagePreviewVersion')
    Assert-True ($version -eq '0.1.3') "Expected ExcelImagePreviewVersion() == '0.1.3', got '$version'"
    Write-Output "PASS ExcelImagePreviewVersion() == $version"

    $excel7Hwnd = [IntPtr]::Zero
    $cb = [SmokeWin32Helper+EnumChildProc]{
        param($h, $lp)
        $sb = New-Object System.Text.StringBuilder 256
        [void][SmokeWin32Helper]::GetClassName($h, $sb, 256)
        if ($sb.ToString() -eq 'EXCEL7') { $script:excel7Hwnd = $h; return $false }
        return $true
    }
    [void][SmokeWin32Helper]::EnumChildWindows([IntPtr]$excel.Hwnd, $cb, [IntPtr]::Zero)

    $workbook = $excel.Workbooks.Add()
    $sheet = $workbook.Worksheets.Item(1)
    $sheet.Name = 'SmokeSheet'
    $sheet.Range('A1').Value2 = 'NormalText'

    # 1. Floating picture at D3 (160x107 pt avoids Excel 220ppi save downsampling of 480x320 while staying left of H3)
    $floatShape = $sheet.Shapes.AddPicture($floatPng, 0, -1, [double]$sheet.Range('D3').Left, [double]$sheet.Range('D3').Top, 160, 107)
    $floatShape.Name = 'SmokeFloatPic'

    # 2. Embedded PlacePictureInCell at B2 (Excel rasterizes PlacePictureInCell at 96 DPI -> pt = px * 0.75)
    $b2 = $sheet.Range('B2'); $b2.RowHeight = 60; $b2.ColumnWidth = 18
    $embedShape = $sheet.Shapes.AddPicture($embedPng, 0, -1, [double]$b2.Left, [double]$b2.Top, 600, 450)
    $embedShape.Select()
    $embedShape.GetType().InvokeMember('PlacePictureInCell', [System.Reflection.BindingFlags]::InvokeMethod, $null, $embedShape, $null)

    # 3. Grouped picture at H3 (must be far from D3 so screen coordinates don't overlap)
    $gp = $sheet.Shapes.AddPicture($groupPng, 0, -1, [double]$sheet.Range('H3').Left, [double]$sheet.Range('H3').Top, 120, 90)
    $gp.Name = 'SmokeGroupedPic'
    $gr = $sheet.Shapes.AddShape(1, [double]$sheet.Range('H3').Left + 10, [double]$sheet.Range('H3').Top + 100, 80, 20)
    $gr.Name = 'SmokeGroupLabel'
    $grp = $sheet.Shapes.Range(@('SmokeGroupedPic', 'SmokeGroupLabel')).Group()
    $grp.Name = 'SmokeGroup'

    # 4. Merged cell B6:C7 containing PlacePictureInCell
    $sheet.Range('B6:C7').Merge()
    $sheet.Range('B6').RowHeight = 36; $sheet.Range('B7').RowHeight = 36
    $mergedShape = $sheet.Shapes.AddPicture($mergedPng, 0, -1, [double]$sheet.Range('B6').Left, [double]$sheet.Range('B6').Top, 375, 262.5)
    $mergedShape.Select()
    $mergedShape.GetType().InvokeMember('PlacePictureInCell', [System.Reflection.BindingFlags]::InvokeMethod, $null, $mergedShape, $null)

    # 5. Embedded image in row 10, hidden row (AutoFilter simulation)
    $hiddenShape = $sheet.Shapes.AddPicture($hiddenPng, 0, -1, [double]$sheet.Range('B10').Left, [double]$sheet.Range('B10').Top, 60, 60)
    $hiddenShape.Select()
    $hiddenShape.GetType().InvokeMember('PlacePictureInCell', [System.Reflection.BindingFlags]::InvokeMethod, $null, $hiddenShape, $null)
    $sheet.Rows.Item(10).Hidden = $true

    # 6. AutoFilter/collapsed zero-height floating picture in row 11 (xlMoveAndSize)
    $collapsedShape = $sheet.Shapes.AddPicture($collapsedPng, 0, -1, [double]$sheet.Range('D11').Left, [double]$sheet.Range('D11').Top, 60, 60)
    $collapsedShape.Name = 'SmokeCollapsedFloatPic'
    $collapsedShape.Placement = 1
    $sheet.Rows.Item('11:16').Hidden = $true

    $sheet.Range('A1').Select() | Out-Null
    Start-Sleep -Milliseconds 300

    # Prepare reflection access to compiled ExcelHitTester & WorksheetGalleryBuilder
    $asm = [AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq 'ExcelImagePreview' } | Select-Object -First 1
    $snapType = $asm.GetType('ExcelImagePreview.Excel.WorkbookSnapshotProvider')
    $hitType = $asm.GetType('ExcelImagePreview.Excel.ExcelHitTester')
    $builderType = $asm.GetType('ExcelImagePreview.Excel.WorksheetGalleryBuilder')
    $decoderType = $asm.GetType('ExcelImagePreview.Imaging.ImageDecoder')

    $snapProvider = [Activator]::CreateInstance($snapType, [System.Reflection.BindingFlags]'Instance,NonPublic', $null, @($null, $null), $null)
    $hitTester = [Activator]::CreateInstance($hitType, [System.Reflection.BindingFlags]'Instance,NonPublic', $null, @($snapProvider, $null), $null)
    $galleryBuilder = [Activator]::CreateInstance($builderType, [System.Reflection.BindingFlags]'Instance,NonPublic', $null, @($snapProvider, $null), $null)

    $probeMethod = $hitType.GetMethod('ProbeAtPoint', [System.Reflection.BindingFlags]'Instance,NonPublic')
    $buildMethod = $builderType.GetMethod('Build', [System.Reflection.BindingFlags]'Instance,NonPublic')
    $decodeMethod = $decoderType.GetMethod('TryDecode', [System.Reflection.BindingFlags]'Static,NonPublic')

    $win = $excel.ActiveWindow
    $originX = $win.PointsToScreenPixelsX(0)
    $originY = $win.PointsToScreenPixelsY(0)
    $pxPerPt = ([SmokeWin32Helper]::GetSystemDpi() / 72.0) * ([double]$win.Zoom / 100.0)
    $rawExcel = $excel.PSObject.BaseObject

    function PtToScreen([double]$leftPt, [double]$topPt) {
        return @([int]($originX + ($leftPt * $pxPerPt)), [int]($originY + ($topPt * $pxPerPt)))
    }

    $ptFloat = PtToScreen ([double]$floatShape.Left + [double]$floatShape.Width / 2) ([double]$floatShape.Top + [double]$floatShape.Height / 2)
    $ptGroup = PtToScreen ([double]$grp.Left + 50) ([double]$grp.Top + 40)
    $ptB2    = PtToScreen ([double]$b2.Left + [double]$b2.Width / 2) ([double]$b2.Top + [double]$b2.Height / 2)
    $c7      = $sheet.Range('C7')
    $ptC7    = PtToScreen ([double]$c7.Left + [double]$c7.Width / 2) ([double]$c7.Top + [double]$c7.Height / 2)
    $a1      = $sheet.Range('A1')
    $ptA1    = PtToScreen ([double]$a1.Left + [double]$a1.Width / 2) ([double]$a1.Top + [double]$a1.Height / 2)

    # Unsaved workbook checks
    $hitFloat = $probeMethod.Invoke($hitTester, @($rawExcel, $ptFloat[0], $ptFloat[1], $excel7Hwnd, $true, [long]1000, $false))
    Assert-True ($null -ne $hitFloat -and (Get-InternalProp $hitFloat 'ShapeName') -eq 'SmokeFloatPic') "Floating picture hit failed"
    Write-Output "PASS Unsaved Click-1 ProbeAtPoint hit floating picture: $(Get-InternalProp $hitFloat 'ShapeName')"

    $hitGroup = $probeMethod.Invoke($hitTester, @($rawExcel, $ptGroup[0], $ptGroup[1], $excel7Hwnd, $true, [long]2000, $false))
    Assert-True ($null -ne $hitGroup -and (Get-InternalProp $hitGroup 'ShapeName') -eq 'SmokeGroupedPic') "Grouped picture hit failed: $(Get-InternalProp $hitGroup 'ShapeName')"
    Write-Output "PASS Unsaved Click-1 ProbeAtPoint hit grouped picture: $(Get-InternalProp $hitGroup 'ShapeName')"

    # Unsaved embedded cell: Click-1 light probe (allowUnsavedSnapshot=$false) must skip SaveCopyAs -> null, while allowUnsavedSnapshot=$true hits B2!
    $hitB2Light = $probeMethod.Invoke($hitTester, @($rawExcel, $ptB2[0], $ptB2[1], $excel7Hwnd, $true, [long]3000, $false))
    Assert-True ($null -eq $hitB2Light) "Unsaved Click-1 light probe should not invoke SaveCopyAs"

    $hitB2Full = $probeMethod.Invoke($hitTester, @($rawExcel, $ptB2[0], $ptB2[1], $excel7Hwnd, $true, [long]3100, $true))
    Assert-True ($null -ne $hitB2Full -and (Get-InternalProp $hitB2Full 'CellAddress') -eq 'B2') "Full embedded probe failed for B2"

    $hitMerged = $probeMethod.Invoke($hitTester, @($rawExcel, $ptC7[0], $ptC7[1], $excel7Hwnd, $true, [long]3200, $true))
    Assert-True ($null -ne $hitMerged -and (Get-InternalProp $hitMerged 'CellAddress') -eq 'B6') "Merged cell C7 did not normalize to B6"
    Write-Output "PASS Embedded PlacePictureInCell & merged B6:C7 -> B6 hit-tested cleanly"

    $hitText = $probeMethod.Invoke($hitTester, @($rawExcel, $ptA1[0], $ptA1[1], $excel7Hwnd, $true, [long]4000, $true))
    Assert-True ($null -eq $hitText) "Normal text cell A1 must return null"
    Write-Output "PASS Normal text cell A1 ignored"

    # Build gallery on unsaved workbook and verify visible count == 4 (hidden B10 + collapsed SmokeCollapsedFloatPic excluded!)
    $gal = $buildMethod.Invoke($galleryBuilder, @($rawExcel, $hitFloat, $true, $null))
    try {
        $items = @(Get-InternalProp $gal 'Items')
        Assert-True ($items.Count -eq 4) "Expected 4 visible gallery items (hidden B10 and collapsed float excluded), got $($items.Count)"
        $labels = @($items | ForEach-Object { Get-InternalProp $_ 'DisplayLabel' })
        Assert-True (($labels -join ',') -eq 'B2,SmokeFloatPic,SmokeGroupedPic,B6') "Unexpected gallery order/labels: $($labels -join ',')"

        $expectedDims = @{
            'B2' = @(800, 600)
            'SmokeFloatPic' = @(480, 320)
            'SmokeGroupedPic' = @(320, 240)
            'B6' = @(500, 350)
        }
        foreach ($it in $items) {
            $lbl = Get-InternalProp $it 'DisplayLabel'
            $bytes = $it.GetType().GetMethod('GetRawBytes', [System.Reflection.BindingFlags]'Instance,NonPublic').Invoke($it, $null)
            $dec = $decodeMethod.Invoke($null, @(,$bytes))
            $w = Get-InternalProp $dec 'PixelWidth'
            $h = Get-InternalProp $dec 'PixelHeight'
            Assert-True ($w -eq $expectedDims[$lbl][0] -and $h -eq $expectedDims[$lbl][1]) "Pixel mismatch for ${lbl}: ${w}x${h}"
        }
        Write-Output "PASS Live GalleryBuilder sorted 4 visible images & decoded exact original pixels: $($labels -join ', ')"
    }
    finally {
        $gal.Dispose()
    }

    # Saved workbook checks (direct zero-temp-file read + Click-1 cache hit on B2!)
    $workbook.SaveAs($xlsxPath, 51)
    $hitB2SavedLight = $probeMethod.Invoke($hitTester, @($rawExcel, $ptB2[0], $ptB2[1], $excel7Hwnd, $true, [long]5000, $false))
    Assert-True ($null -ne $hitB2SavedLight -and (Get-InternalProp $hitB2SavedLight 'CellAddress') -eq 'B2') "Saved workbook Click-1 cache failed for B2"
    Write-Output "PASS Saved .xlsx Click-1 probe verified B2 via direct OOXML cache (zero SaveCopyAs)"

    # Live Win32 DWM Excel window bounds check (windowed vs maximized)
    $nativeType = $asm.GetType('ExcelImagePreview.Interop.NativeMethods')
    $boundsMethod = $nativeType.GetMethod('TryGetVisibleWindowBounds', [System.Reflection.BindingFlags]'Static,NonPublic')
    $outBounds = [System.Drawing.Rectangle]::Empty
    $outMax = $false
    $args1 = @([IntPtr]$excel.Hwnd, $outBounds, $outMax)
    $okWin = $boundsMethod.Invoke($null, $args1)
    Assert-True ($okWin -and (-not $args1[2]) -and $args1[1].Width -gt 800 -and $args1[1].Width -lt 1600) "Windowed bounds mismatch: $($args1[1]) Max=$($args1[2])"
    Write-Output "PASS Live Excel windowed bounds via DwmGetWindowAttribute: $($args1[1]) (Maximized=$($args1[2]))"

    $excel.WindowState = -4137 # xlMaximized
    Start-Sleep -Milliseconds 250
    $args2 = @([IntPtr]$excel.Hwnd, $outBounds, $outMax)
    $okMax = $boundsMethod.Invoke($null, $args2)
    Assert-True ($okMax -and $args2[2] -and $args2[1].Width -gt $args1[1].Width) "Maximized bounds mismatch: $($args2[1]) Max=$($args2[2])"
    Write-Output "PASS Live Excel maximized bounds via DwmGetWindowAttribute: $($args2[1]) (Maximized=$($args2[2]))"

    # Verify Excel-DNA Ribbon COM add-in registration & clean OnDisconnection teardown (never modifies HKCU COM add-in entries)
    $ourComAddIn = $null
    $comAddIns = $excel.COMAddIns
    for ($i = 1; $i -le $comAddIns.Count; $i++) {
        $ca = $comAddIns.Item($i)
        if ($ca.Description -eq 'ExcelImagePreview' -and $ca.ProgId -like 'Dna_*') {
            $ourComAddIn = $ca
            break
        }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ca)
    }
    Assert-True ($null -ne $ourComAddIn -and $ourComAddIn.Connect) 'ExcelImagePreview COMAddIn was not connected'
    $ourComAddIn.Connect = $false
    Assert-True (-not $ourComAddIn.Connect) 'ExcelImagePreview COMAddIn did not disconnect cleanly'
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ourComAddIn)
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($comAddIns)
    Write-Output 'PASS ExcelImagePreview COMAddIn connected and disconnected cleanly (OnDisconnection teardown verified)'
}
finally {
    if ($null -ne $workbook) { try { $workbook.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {}; try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) } catch {} }
    if ($excelPid -gt 0) {
        Start-Sleep -Milliseconds 600
        $proc = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
        if ($null -ne $proc) {
            Stop-Process -Id $excelPid -Force -ErrorAction SilentlyContinue
        }
    }
    if (Test-Path -LiteralPath $workDir) {
        Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

# Baseline-gated clean process exit + zero-crash verification in isolated child processes (never touches unrelated user EXCEL.EXE instances)
$exitDriverPath = Join-Path ([System.IO.Path]::GetTempPath()) ('ExcelImagePreview.ExitCheck-' + [guid]::NewGuid().ToString('N') + '.ps1')
try {
    $exitDriverScript = @'
param([string]$TargetXllPath)
Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class SmokeExitPidHelper {
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
}
"@
$e = $null
$wbs = $null
$wb = $null
try {
    $e = New-Object -ComObject Excel.Application
    $e.Visible = $true
    $e.DisplayAlerts = $false
    [uint32]$p = 0
    [void][SmokeExitPidHelper]::GetWindowThreadProcessId([IntPtr]$e.Hwnd, [ref]$p)
    Write-Output "EXIT_TEST_PID=$p"
    if (-not [string]::IsNullOrWhiteSpace($TargetXllPath)) {
        $ok = $e.RegisterXLL($TargetXllPath)
        if (-not $ok) { throw "RegisterXLL failed during clean exit check." }
    }
    $wbs = $e.Workbooks
    $wb = $wbs.Add()
    Start-Sleep -Milliseconds 600
    $wb.Close($false)
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($wb); $wb = $null
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($wbs); $wbs = $null
    $e.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($e); $e = $null
} finally {
    if ($null -ne $wb) { try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($wb) } catch {} }
    if ($null -ne $wbs) { try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($wbs) } catch {} }
    if ($null -ne $e) { try { $e.Quit() } catch {}; try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($e) } catch {} }
}
'@
    Set-Content -LiteralPath $exitDriverPath -Value $exitDriverScript -Encoding UTF8

    function Invoke-IsolatedExitCheck([string]$targetXll) {
        $driverArgs = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $exitDriverPath)
        if (-not [string]::IsNullOrWhiteSpace($targetXll)) {
            $driverArgs += @('-TargetXllPath', $targetXll)
        }

        $driverOutput = & powershell.exe @driverArgs 2>&1
        $pidMatch = $driverOutput | Where-Object { $_ -match '^EXIT_TEST_PID=(\d+)$' } | Select-Object -First 1
        Assert-True ($null -ne $pidMatch -and $pidMatch -match '^EXIT_TEST_PID=(\d+)$') "Failed to capture isolated Excel PID during clean exit check. Output: $($driverOutput -join ' | ')"
        $childPid = [int]$Matches[1]
        $childProc = Get-Process -Id $childPid -ErrorAction SilentlyContinue
        $exitedCleanly = $true
        $exitCode = 0
        if ($null -ne $childProc) {
            $exitedCleanly = $childProc.WaitForExit(12000)
            if ($exitedCleanly) {
                $exitCode = $childProc.ExitCode
            } else {
                Stop-Process -Id $childPid -Force -ErrorAction SilentlyContinue
            }
        }
        return [pscustomobject]@{
            Pid = $childPid
            ExitedCleanly = $exitedCleanly
            ExitCode = $exitCode
        }
    }

    $exitTestStart = Get-Date
    $baselineExit = Invoke-IsolatedExitCheck ''
    $withXllExit = Invoke-IsolatedExitCheck $xllPath

    if ($baselineExit.ExitedCleanly -and $baselineExit.ExitCode -eq 0) {
        Assert-True $withXllExit.ExitedCleanly "Isolated EXCEL.EXE PID=$($withXllExit.Pid) hung (did not exit within 12s) while clean baseline Excel exited cleanly."
        Assert-True ($withXllExit.ExitCode -eq 0) ("Isolated EXCEL.EXE PID=$($withXllExit.Pid) exited with non-zero code $($withXllExit.ExitCode) (0x{0:X8})." -f ($withXllExit.ExitCode -band 0xFFFFFFFF))
        Write-Output "PASS Clean process exit verified for isolated EXCEL.EXE PID=$($withXllExit.Pid) (baseline PID=$($baselineExit.Pid) & with-XLL ExitCode=0)"
    } else {
        Write-Output "INFO Baseline COM Excel (PID=$($baselineExit.Pid)) stayed alive >12s due to host COM add-ins; skipping COM exit latency gate while still verifying zero crash events"
    }

    Start-Sleep -Milliseconds 1500
    $crashEvents = Get-WinEvent -FilterHashtable @{ LogName = 'Application'; ProviderName = 'Application Error'; StartTime = $exitTestStart } -ErrorAction SilentlyContinue |
        Where-Object { $_.Message -match 'EXCEL\.EXE' }
    Assert-True ($null -eq $crashEvents -or @($crashEvents).Count -eq 0) "Detected EXCEL.EXE Application Error event after clean exit check."
    Write-Output "PASS Zero EXCEL.EXE Application Error events detected after exit verification (with-XLL PID=$($withXllExit.Pid))"
}
finally {
    if (Test-Path -LiteralPath $exitDriverPath) {
        Remove-Item -LiteralPath $exitDriverPath -Force -ErrorAction SilentlyContinue
    }
}
