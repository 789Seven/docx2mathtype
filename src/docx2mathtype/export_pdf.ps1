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

# Wait briefly if a headless Word instance from a previous step is still shutting down
for ($wait = 0; $wait -lt 12; $wait++) {
    $running = @(Get-Process WINWORD -ErrorAction SilentlyContinue)
    if ($running.Count -eq 0) { break }
    $visible = @($running | Where-Object { -not [string]::IsNullOrWhiteSpace($_.MainWindowTitle) })
    if ($visible.Count -gt 0) {
        throw "Microsoft Word is running (PID $($running.Id -join ',')). Close all Word windows first."
    }
    Start-Sleep -Milliseconds 500
}
$running = @(Get-Process WINWORD -ErrorAction SilentlyContinue)
if ($running.Count -gt 0) {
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
    for ($wTry = 0; $wTry -lt 10; $wTry++) {
        $spawned = @(Get-Process WINWORD -ErrorAction SilentlyContinue |
            Where-Object { $_.StartTime -ge $startedAt.AddSeconds(-2) })
        if ($spawned.Count -eq 0) { break }
        if ($wTry -ge 2) {
            $spawned | Stop-Process -Force -ErrorAction SilentlyContinue
        }
        Start-Sleep -Milliseconds 500
    }
}
Write-Output "pdf: $OutputPath"
