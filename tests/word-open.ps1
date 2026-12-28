# Opens a .docx in Microsoft Word without repair. Prints OK and exits 0 if Word opens it cleanly.
param([Parameter(Mandatory)][string]$Path)
$ErrorActionPreference = 'Stop'
$full = (Resolve-Path $Path).Path
$word = New-Object -ComObject Word.Application
try {
  $word.Visible = $false
  $word.DisplayAlerts = 0
  # Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, PasswordDocument, PasswordTemplate, Revert,
  #      WritePasswordDocument, WritePasswordTemplate, Format, Encoding, Visible, OpenAndRepair, DocumentDirection, NoEncodingDialog)
  $doc = $word.Documents.Open($full, $false, $true, $false, '', '', $false, '', '', 0, 0, $false, $false, 0, $true)
  $shapes = $doc.Shapes.Count
  $pages = $doc.ComputeStatistics(2)
  # page each floating shape is anchored on (wdActiveEndPageNumber = 3), in document order
  $anchors = @(foreach ($s in $doc.Shapes) { $s.Anchor.Information(3) }) -join ','
  # each shape's top relative to its page (pt), and where Word puts each paragraph's first line (wdVerticalPositionRelativeToPage = 6)
  $tops = @(foreach ($s in $doc.Shapes) { $s.RelativeVerticalPosition = 1; [Math]::Round($s.Top, 1) }) -join ','
  $paras = @(foreach ($p in $doc.Paragraphs) { $r = $p.Range.Duplicate; $r.Collapse(1); [Math]::Round($r.Information(6), 1) }) -join ','
  $doc.Close([ref]0)
  Write-Output "OK shapes=$shapes pages=$pages anchors=$anchors tops=$tops paras=$paras"
  exit 0
} catch {
  Write-Output "FAIL $($_.Exception.Message)"
  exit 1
} finally {
  $word.Quit([ref]0)
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}
