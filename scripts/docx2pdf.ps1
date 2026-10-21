# Render a .docx to PDF using the installed Word COM automation.
#
# Why: the editor SDK's doc_to_image service is remote and frequently
# unavailable (50xxx/437xxx errors). Word is already installed on any machine
# that edits these reports, and its PDF export is the ground truth for how the
# document will actually paginate.
#
# Usage:
#   powershell -ExecutionPolicy Bypass -File docx2pdf.ps1 -Src in.docx -Pdf out.pdf
#
# Then rasterise with:  python pdf2png.py out.pdf pages/
#
# NOTE: keep this file ASCII-only. Windows PowerShell 5.1 reads a .ps1 that has
# no BOM as ANSI, so non-ASCII comments get mangled and can break parsing.
param(
  [Parameter(Mandatory = $true)][string]$Src,
  [Parameter(Mandatory = $true)][string]$Pdf
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path -LiteralPath $Src)) {
  Write-Output "SRC NOT FOUND: $Src"; exit 2
}
if (Test-Path -LiteralPath $Pdf) { Remove-Item -LiteralPath $Pdf -Force }

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
  # 3rd arg $false = NOT read-only: a read-only document cannot be repaginated.
  # Word's first pagination after Open() is only an estimate, so the same docx
  # can export to a different page count on consecutive runs. Repaginate twice
  # (with a short pause) before SaveAs to get a deterministic layout; without
  # this, any layout-tuning loop is meaningless.
  $doc = $word.Documents.Open($Src, $false, $false)
  $doc.Repaginate()
  Start-Sleep -Milliseconds 400
  $doc.Repaginate()
  # 17 = wdFormatPDF
  $doc.SaveAs([ref]$Pdf, [ref]17)
  # 2 = wdStatisticPages
  $pages = $doc.ComputeStatistics(2)
  $doc.Close($false)
  if (-not (Test-Path -LiteralPath $Pdf)) {
    Write-Output "PDF FAILED: no output file written"; exit 1
  }
  Write-Output ("PDF OK: " + (Get-Item -LiteralPath $Pdf).Length + " pages=" + $pages)
}
catch {
  # Word rejects files whose namespace prefixes were dropped by a naive
  # ElementTree re-serialization with "the file may be corrupted".
  Write-Output ("PDF FAILED: " + $_.Exception.Message)
  exit 1
}
finally {
  $word.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
