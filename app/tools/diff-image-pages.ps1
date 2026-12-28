param(
    [string]$BeforePdf = '',
    [string]$AfterPdf = '',
    [Parameter(Mandatory = $true)]
    [string]$OutputDirectory,
    [ValidateSet('modified','changed','added','removed','unknown','unchanged')]
    [string]$Kind = 'modified',
    [int]$Dpi = 120,
    [int]$Threshold = 24,
    [int]$MinimumRegionPixels = 24,
    [int]$Padding = 5
)

$ErrorActionPreference = 'Stop'
$toolsRoot = $PSScriptRoot
$appRoot = Split-Path -Parent $toolsRoot
$engineSource = Join-Path $toolsRoot 'DiffImageEngine.cs'

. (Join-Path $toolsRoot 'PdfEngine.ps1')
if (-not (Test-Path -LiteralPath $engineSource)) { throw "差分画像エンジンが見つかりません: $engineSource" }

$outputFull = [IO.Path]::GetFullPath($OutputDirectory)
if (-not (Test-Path -LiteralPath $outputFull)) { New-Item -ItemType Directory -Path $outputFull -Force | Out-Null }
# 短い一時パスを使用する。
$rasterRoot = Join-Path ([IO.Path]::GetTempPath()) ('rb-diff-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $rasterRoot -Force | Out-Null

function Invoke-PdfRaster([string]$PdfPath, [string]$Prefix) {
    if ([string]::IsNullOrWhiteSpace($PdfPath)) { return @() }
    $full = [IO.Path]::GetFullPath($PdfPath)
    if (-not (Test-Path -LiteralPath $full)) { throw "比較対象PDFが見つかりません: $full" }
    try {
        [WinPdfEngine]::Raster($full,$rasterRoot,"win-$Prefix-",$Dpi)
        return @(Get-ChildItem -LiteralPath $rasterRoot -File -Filter "win-$Prefix-*.png" | Sort-Object Name | ForEach-Object { $_.FullName })
    } catch { throw "WindowsでPDFを画像化できません。$($_.Exception.Message)" }
}

try {
    if (-not ('ReportBinderDiffEngine' -as [type])) {
        Import-RbEngine DiffImageEngine
    }

    if (!(Test-WinPdfEngine)) { throw 'Windows PDF 描画機能を利用できません。' }
    $renderer = 'winrt-pdf'
        $beforePages = @(Invoke-PdfRaster $BeforePdf 'before')
        $afterPages = @(Invoke-PdfRaster $AfterPdf 'after')
    $pageCount = [Math]::Max($beforePages.Count, $afterPages.Count)
    if ($pageCount -eq 0) { throw '比較できるPDFページがありません。' }

    $results = @()
    for ($i = 0; $i -lt $pageCount; $i++) {
        $beforeImage = if ($i -lt $beforePages.Count) { [string]$beforePages[$i] } else { '' }
        $afterImage = if ($i -lt $afterPages.Count) { [string]$afterPages[$i] } else { '' }
        $pageKind = $Kind
        if ($Kind -notin @('added','removed','unknown')) {
            if ([string]::IsNullOrWhiteSpace($beforeImage)) { $pageKind = 'added' }
            elseif ([string]::IsNullOrWhiteSpace($afterImage)) { $pageKind = 'removed' }
        }
        $results += [ReportBinderDiffEngine]::ComparePage(
            $beforeImage,
            $afterImage,
            $outputFull,
            ($i + 1),
            $pageKind,
            $Threshold,
            $MinimumRegionPixels,
            $Padding)
    }
    [ordered]@{
        ok = $true
        renderer = $renderer
        rasterKey = Get-PdfRasterKey $renderer $Dpi
        dpi = $Dpi
        threshold = $Threshold
        minimumRegionPixels = $MinimumRegionPixels
        padding = $Padding
        beforePageCount = $beforePages.Count
        afterPageCount = $afterPages.Count
        pages = @($results)
    } | ConvertTo-Json -Depth 12 -Compress
} finally {
    if (Test-Path -LiteralPath $rasterRoot) {
        Remove-Item -LiteralPath $rasterRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}
