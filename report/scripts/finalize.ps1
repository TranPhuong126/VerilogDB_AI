# Cap nhat truong TOC/LOF/LOT bang Microsoft Word va xuat PDF.
# Chay: powershell -ExecutionPolicy Bypass -File report\scripts\finalize.ps1
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$docx = Join-Path $root "bao-cao-thiet-ke-luan-ly-so.docx"
$pdf  = Join-Path $root "bao-cao-thiet-ke-luan-ly-so.pdf"

Write-Output "STEP 1: open Word"
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$word.Options.SaveNormalPrompt = $false
$word.Options.PrintBackground = $false
$word.Options.UpdateFieldsAtPrint = $false
try {
    Write-Output "STEP 2: open document"
    $doc = $word.Documents.Open($docx, $false, $false)
    Write-Output "STEP 3: update TOC"
    for ($i = 1; $i -le $doc.TablesOfContents.Count; $i++) {
        $doc.TablesOfContents.Item($i).Update() | Out-Null
    }
    Write-Output "STEP 4: update LOF/LOT"
    for ($i = 1; $i -le $doc.TablesOfFigures.Count; $i++) {
        $doc.TablesOfFigures.Item($i).Update() | Out-Null
    }
    Write-Output "STEP 5: update other fields"
    $doc.Fields.Update() | Out-Null
    $doc.Repaginate()
    $pages = $doc.ComputeStatistics(2)
    Write-Output ("PAGES=" + $pages)
    Write-Output "STEP 6: save docx"
    $doc.Save()
    Write-Output "STEP 7: fields updated, PDF se xuat bang export_final.ps1"
    Write-Output ("TOC=" + $doc.TablesOfContents.Count + " LOF_LOT=" + $doc.TablesOfFigures.Count)
    $doc.Close(0)
} catch {
    Write-Output ("ERROR=" + $_.Exception.Message)
    throw
} finally {
    $word.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
