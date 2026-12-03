# export_pdf.ps1 - render a docx to PDF with Word (used for visual validation)
param(
    [Parameter(Mandatory = $true)][string]$InputPath,
    [Parameter(Mandatory = $true)][string]$OutputPath
)
$ErrorActionPreference = 'Stop'
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
    $d = $w.Documents.Open($InputPath, $false, $true)
    $d.SaveAs2($OutputPath, 17)   # wdFormatPDF
    $d.Close(0)
}
finally {
    $w.Quit()
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) | Out-Null } catch {}
}
Write-Output "pdf: $OutputPath"
