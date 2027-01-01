param([string]$Dir)
. "$PSScriptRoot\own-powerpoint.ps1"
$before = Measure-PowerPoint; if ($before -ne 0 -or @(Get-Process EXCEL -ea 0).Count -ne 0) { 'Office is open'; exit 3 }
$record = New-Record $before; Save-Record $Dir $record
$app = New-Object -ComObject PowerPoint.Application; Add-Own $record $app; Save-Record $Dir $record
try { foreach ($n in '01*.pptx', '12*.pptx', '13*.pptx') {
  $file = Get-ChildItem "$Dir\$n"; $deck = $app.Presentations.Open2007($file.FullName, -1, 0, 0, 0); $file.Name
  foreach ($s in $deck.Slides) { $t = @(foreach ($x in $s.NotesPage.Shapes) { if ($x.Type -eq 14 -and $x.PlaceholderFormat.Type -eq 2) { $x.TextFrame.TextRange.Text } }) -join ' / '; "  $($s.SlideIndex) effect $($s.SlideShowTransition.EntryEffect) notes '$($t -replace "[\r\v]", ' // ')'" }
  $deck.Close() } } finally { $x = $s = $deck = $app = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers(); & "$PSScriptRoot\own-powerpoint.ps1" -End $Dir }
