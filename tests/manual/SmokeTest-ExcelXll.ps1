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
public static class Win32PidHelper {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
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

$excel = $null
$workbook = $null
$excelPid = [uint32]0

try {
    $floatPng = Join-Path $workDir 'floating.png'
    $embedPng = Join-Path $workDir 'embedded.png'
    $xlsxPath = Join-Path $workDir 'smoke_test.xlsx'

    New-SamplePng $floatPng 480 320 ([System.Drawing.Color]::CornflowerBlue)
    New-SamplePng $embedPng 800 600 ([System.Drawing.Color]::MediumSeaGreen)

    $excel = New-Object -ComObject Excel.Application
    [void][Win32PidHelper]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $registered = $excel.RegisterXLL($xllPath)
    if (-not $registered) {
        throw "Excel.RegisterXLL returned false for $xllPath"
    }
    Write-Output "PASS RegisterXLL loaded: $xllPath (Excel PID=$excelPid)"

    $version = $excel.Run('ExcelImagePreviewVersion')
    if ($version -ne '0.1.0') {
        throw "Expected ExcelImagePreviewVersion() == '0.1.0', got '$version'"
    }
    Write-Output "PASS ExcelImagePreviewVersion() == $version"

    $workbook = $excel.Workbooks.Add()
    $sheet = $workbook.Worksheets.Item(1)
    $sheet.Name = 'SmokeSheet'

    # 1. Add floating picture anchored near D4
    $floatLeft = [double]$sheet.Range('D4').Left
    $floatTop = [double]$sheet.Range('D4').Top
    $floatShape = $sheet.Shapes.AddPicture($floatPng, 0, -1, $floatLeft, $floatTop, 180, 120)
    $floatShape.Name = 'SmokeFloatPic'

    # 2. Add second picture and convert to real Excel 365 PlacePictureInCell embedded cell image at B2
    $b2 = $sheet.Range('B2')
    $embedShape = $sheet.Shapes.AddPicture($embedPng, 0, -1, [double]$b2.Left, [double]$b2.Top, 600, 450)
    $embedShape.Select()
    $embedShape.GetType().InvokeMember('PlacePictureInCell', [System.Reflection.BindingFlags]::InvokeMethod, $null, $embedShape, $null)

    $workbook.SaveAs($xlsxPath, 51)
    $workbook.Close($false)
    $workbook = $null

    # 3. Verify our OOXML extractor + ImageDecoder reads BOTH the real Excel 365 floating and PlacePictureInCell images
    $zip = [System.IO.Compression.ZipFile]::OpenRead($xlsxPath)
    try {
        $asm = [AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq 'ExcelImagePreview' } | Select-Object -First 1
        $extractorType = $asm.GetType('ExcelImagePreview.Excel.OoxmlWorkbookImageExtractor')
        $decoderType = $asm.GetType('ExcelImagePreview.Imaging.ImageDecoder')
        $resolverType = $asm.GetType('ExcelImagePreview.Excel.OoxmlPathResolver')

        $parseMethod = $extractorType.GetMethod('Parse', [System.Reflection.BindingFlags]'Static,NonPublic')
        $extractor = $parseMethod.Invoke($null, @($zip, $true))

        $extractMethod = $extractorType.GetMethod('ExtractSheet', [System.Reflection.BindingFlags]'Instance,NonPublic')
        $sheetResult = $extractMethod.Invoke($extractor, @('SmokeSheet', $true))

        function Get-InternalProp($obj, [string]$name) {
            return $obj.GetType().GetProperty($name, [System.Reflection.BindingFlags]'Instance,NonPublic').GetValue($obj)
        }

        $floating = @(Get-InternalProp $sheetResult 'FloatingImages')
        $cells = @(Get-InternalProp $sheetResult 'CellImages')

        if ($floating.Count -ne 1) {
            throw "Expected 1 floating image in SmokeSheet, found $($floating.Count)"
        }
        if ($cells.Count -ne 1) {
            throw "Expected 1 native embedded cell image in SmokeSheet, found $($cells.Count)"
        }

        $entryIndexMethod = $resolverType.GetMethod('BuildEntryIndex', [System.Reflection.BindingFlags]'Static,NonPublic')
        $entries = $entryIndexMethod.Invoke($null, @($zip))
        $decodeMethod = $decoderType.GetMethod('TryDecode', [System.Reflection.BindingFlags]'Static,NonPublic')

        function Read-EntryBytes([string]$zipPath) {
            $entry = $entries[$zipPath]
            $ms = New-Object System.IO.MemoryStream
            $s = $entry.Open()
            try { $s.CopyTo($ms) } finally { $s.Dispose() }
            $bytes = $ms.ToArray()
            $ms.Dispose()
            return ,$bytes
        }

        $floatMedia = Get-InternalProp $floating[0] 'MediaZipPath'
        $floatShapeName = Get-InternalProp $floating[0] 'ShapeName'
        $floatBytes = Read-EntryBytes $floatMedia
        $floatDecoded = $decodeMethod.Invoke($null, @(,$floatBytes))
        $floatW = Get-InternalProp $floatDecoded 'PixelWidth'
        $floatH = Get-InternalProp $floatDecoded 'PixelHeight'
        if ($floatW -ne 480 -or $floatH -ne 320) {
            throw "Floating image pixel mismatch: ${floatW}x${floatH}"
        }
        Write-Output "PASS Real Excel 365 floating image extracted: $floatShapeName -> ${floatW}x${floatH}"

        $cellImg = $cells[0]
        $cellAddr = Get-InternalProp $cellImg 'CellAddress'
        $cellKind = Get-InternalProp $cellImg 'Kind'
        $cellMedia = Get-InternalProp $cellImg 'MediaZipPath'
        if ($cellAddr -ne 'B2') {
            throw "Expected embedded cell image at B2, got $cellAddr"
        }
        $cellBytes = Read-EntryBytes $cellMedia
        $cellDecoded = $decodeMethod.Invoke($null, @(,$cellBytes))
        $cellW = Get-InternalProp $cellDecoded 'PixelWidth'
        $cellH = Get-InternalProp $cellDecoded 'PixelHeight'
        if ($cellW -ne 800 -or $cellH -ne 600) {
            throw "Embedded cell image pixel mismatch: ${cellW}x${cellH}"
        }
        Write-Output "PASS Real Excel 365 PlacePictureInCell embedded image extracted: $cellAddr ($cellKind) -> ${cellW}x${cellH}"
    }
    finally {
        $zip.Dispose()
    }
}
finally {
    if ($null -ne $workbook) {
        try { $workbook.Close($false) } catch {}
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) } catch {}
    }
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
