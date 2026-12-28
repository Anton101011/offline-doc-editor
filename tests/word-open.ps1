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
  $doc.Close([ref]0)
  Write-Output "OK shapes=$shapes pages=$pages"
  exit 0
} catch {
  Write-Output "FAIL $($_.Exception.Message)"
  exit 1
} finally {
  $word.Quit([ref]0)
  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}
