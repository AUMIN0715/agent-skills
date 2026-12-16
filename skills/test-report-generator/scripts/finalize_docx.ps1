param(
  [Parameter(Mandatory=$true)][string]$Docx,
  [Parameter(Mandatory=$true)][string]$Pdf
)
# Refresh the TOC field and field results with Word, then export a PDF preview.
# Word already exits when the last document closes, so Quit() may fail - that is fine.
$ErrorActionPreference = "Stop"
$word = New-Object -ComObject Word.Application
$word.Visible = $false
try { $word.DisplayAlerts = 0 } catch { }
$doc = $word.Documents.Open($Docx)
try {
  # Two passes: the first rebuilds entries, the second settles page numbers
  # after the TOC length changes pagination.
  for ($pass = 0; $pass -lt 2; $pass++) {
    $doc.Repaginate()
    foreach ($toc in $doc.TablesOfContents) { $toc.Update() }
    $doc.Fields.Update() | Out-Null
    $doc.Repaginate()
    foreach ($toc in $doc.TablesOfContents) { $toc.UpdatePageNumbers() }
  }
  $doc.Save()
  if ($Pdf) { $doc.ExportAsFixedFormat($Pdf, 17) }
  $pages = $doc.ComputeStatistics(2)
  $doc.Close($false)
  Write-Output "OK pages=$pages"
} catch {
  try { $doc.Close($false) } catch { }
  Write-Output ("FAIL: " + $_.Exception.Message)
  exit 1
} finally {
  try { $word.Quit() } catch { }
}
