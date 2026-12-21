$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$docx = Join-Path $root "bao-cao-thiet-ke-luan-ly-so.docx"
$pdf  = "C:\Users\Acer\AppData\Local\Temp\opencode\verilogdb-work\dest\report\bao-cao-thiet-ke-luan-ly-so.pdf"
Write-Output "START"
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
$w.Options.PrintBackground = $false
$w.Options.UpdateFieldsAtPrint = $false
try {
    $d = $w.Documents.Open($docx, $false, $true)
    Write-Output "OPENED"
    $d.ExportAsFixedFormat($pdf, 17, $false, 0, 0, 1, 999, 0, $true, $true, 0, $true, $true, $false)
    Write-Output "EXPORTED"
    $d.Close(0)
} finally { $w.Quit() }
Write-Output "DONE"
