# export_pdf.ps1 - render a docx to PDF with Word (used for visual validation)
param(
    [Parameter(Mandatory = $true)][string]$InputPath,
    [Parameter(Mandatory = $true)][string]$OutputPath
)
$ErrorActionPreference = 'Stop'
$startedAt = Get-Date
$InputPath = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine((Get-Location).Path, $InputPath))
$OutputPath = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine((Get-Location).Path, $OutputPath))
if (-not (Test-Path -LiteralPath $InputPath)) {
    throw "input not found: $InputPath"
}
$outDir = [System.IO.Path]::GetDirectoryName($OutputPath)
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

$running = Get-Process WINWORD -ErrorAction SilentlyContinue
if ($running) {
    throw "Microsoft Word is running (PID $($running.Id -join ',')). Close all Word windows first."
}

$w = $null
$d = $null
try {
    $w = New-Object -ComObject Word.Application
    $w.Visible = $false
    $w.DisplayAlerts = 0
    $d = $w.Documents.Open($InputPath, $false, $true)
    $d.SaveAs2($OutputPath, 17)   # wdFormatPDF
    $d.Close(0)
    $d = $null
}
finally {
    try { if ($null -ne $d) { $d.Close(0) } } catch {}
    try { if ($null -ne $w) { $w.Quit() } } catch {}
    try { if ($null -ne $w) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) | Out-Null } } catch {}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Start-Sleep -Seconds 1
    Get-Process WINWORD -ErrorAction SilentlyContinue |
        Where-Object { $_.StartTime -ge $startedAt } |
        Stop-Process -Force -ErrorAction SilentlyContinue
}
Write-Output "pdf: $OutputPath"
