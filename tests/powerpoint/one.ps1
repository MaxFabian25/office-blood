# One deck or several in one PowerPoint. -Charts opens "Edit Data" of each chart; without it each deck becomes a PDF.
# It ends with 1 when a deck didn't open or gave no result. A chart that failed stands in the JSON, and numbers.ts judges it.
param([string]$Dir, [string]$Only = '*', [switch]$Charts, [switch]$Writable, [switch]$ReadFirst, [int]$Slides = 999)
. "$PSScriptRoot\own-powerpoint.ps1"
function Say($t) { [Console]::Out.WriteLine(('{0:HH:mm:ss.f} {1}' -f (Get-Date), $t)); [Console]::Out.Flush() }
$before = Measure-PowerPoint
if ($before -ne 0 -or @(Get-Process EXCEL -ea 0).Count -ne 0) { Say "Office is open ($before)"; exit 3 }
$files = @(Get-ChildItem -Path (Join-Path $Dir $Only) -File | ? { $_.Extension -in '.pptx', '.pptm' } | Sort-Object Name)
if ($files.Count -eq 0) { Say "no deck matches $Only"; exit 1 }
# A result of an earlier run must not stand for this one.
$kind = if ($Charts) { 'json' } else { 'pdf' }; $failed = $false
foreach ($file in $files) { $old = Join-Path $Dir "$($file.BaseName).$kind"; if (Test-Path -LiteralPath $old) { try { Remove-Item -LiteralPath $old -ErrorAction Stop } catch { Say "can't delete the old $old"; exit 1 } } }
$record = New-Record $before; Save-Record $Dir $record
$app = New-Object -ComObject PowerPoint.Application
Add-Own $record $app; Save-Record $Dir $record
# Records the Excel that holds the workbook of a chart, for close-excel.ps1. None was open at the start, so PowerPoint started this one.
function Add-Excel($book) {
  try {
    $id = [uint32]0; [void][PptCom.Win]::GetWindowThreadProcessId([IntPtr]$book.Application.Hwnd, [ref]$id)
    $process = Get-Process -Id ([int]$id) -ErrorAction Stop; if ($process.ProcessName -ne 'EXCEL') { throw "its window belongs to $($process.ProcessName)" }
    $ticks = Get-StartTicks $process
    if (-not @($record.excel | ? { $_.pid -eq $process.Id -and $_.started -eq $ticks }).Count) { $record.excel = @($record.excel | ? { $_ }) + @{ pid = $process.Id; started = $ticks }; Save-Record $Dir $record }
  } catch { Say "    Excel not recorded, so close-excel.ps1 will leave it: $($_.Exception.Message)" }
}
Say "PowerPoint $($app.Version).$($app.Build)"
function Get-Charts($shapes) { foreach ($s in $shapes) { if ($s.Type -eq 6) { Get-Charts $s.GroupItems } elseif ($s.HasChart) { $s } } }
function Get-Series($chart) { $n = $chart.SeriesCollection().Count; for ($i = 1; $i -le $n; $i++) { $x = $chart.SeriesCollection($i); [ordered]@{ name = "$($x.Name)"; values = @($x.Values | % { "$_" }); categories = @($x.XValues | % { "$_" }); formula = "$($x.Formula)" } } }
try {
  # No macro of a deck runs, whatever the settings of this PowerPoint say.
  $app.AutomationSecurity = 3
  foreach ($file in $files) {
    $deck = $null
    try {
      $sha = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash.ToLower()
      $ro = if ($Writable) { 0 } else { -1 }
      $deck = $app.Presentations.Open2007($file.FullName, $ro, 0, -1, 0)
      Say "$($file.Name): opened, $($deck.Slides.Count) slides"
      if (-not $Charts) { $deck.SaveCopyAs((Join-Path $Dir "$($file.BaseName).pdf"), 32); Say '  pdf' }
      else {
        $all = @()
        foreach ($slide in $deck.Slides) { if ($slide.SlideIndex -gt $Slides) { break }; foreach ($shape in Get-Charts $slide.Shapes) {
          $deck.Windows.Item(1).View.GotoSlide($slide.SlideIndex)
          $one = [ordered]@{ slide = $slide.SlideIndex; shape = $shape.Name; error = '' }; $chart = $shape.Chart; $book = $null
          try {
            Say "  slide $($one.slide) '$($one.shape)' type $($chart.ChartType)"; if ($ReadFirst) { Say "    read series"; $one.before = @(Get-Series $chart) }
            Say '    activate'; $chart.ChartData.Activate()
            Say '    workbook'; $book = $chart.ChartData.Workbook; $one.book = $book.Name; Add-Excel $book
            $one.sheets = @(foreach ($w in $book.Worksheets) { $u = $w.UsedRange; [ordered]@{ name = $w.Name; range = $u.Address(0, 0); text = @(foreach ($c in $u.Cells) { "$($c.Address(0,0))=$($c.Value2)" }) } })
            $one.after = @(Get-Series $chart); if ($one.after.Count -eq 0 -or @($one.after | ? { $_.values.Count -eq 0 }).Count) { $one.early = $one.after; Start-Sleep 2; $one.after = @(Get-Series $chart); Say "    EMPTY at first, after 2 s $(@($one.after | % { $_.values.Count }) -join ',') values" }
          } catch { $one.error = $_.Exception.Message; Say "    FAILED $($one.error)" } finally { if ($book) { try { $book.Close($false) } catch { } } }
          $all += $one; if (@(Get-Process POWERPNT -ea 0).Count -eq 0) { throw 'PowerPoint is gone' }
        } }
        [IO.File]::WriteAllText((Join-Path $Dir "$($file.BaseName).json"), (ConvertTo-Json ([ordered]@{ sha256 = $sha; charts = @($all) }) -Depth 9), (New-Object Text.UTF8Encoding $false))
      }
    } catch { $failed = $true; Say "$($file.Name): ERROR $($_.Exception.Message)" } finally { if ($deck) { try { $deck.Close() } catch { } } }
  }
} finally {
  $deck = $chart = $book = $shape = $slide = $s = $x = $u = $w = $c = $app = $null
  [GC]::Collect(); [GC]::WaitForPendingFinalizers(); & "$PSScriptRoot\own-powerpoint.ps1" -End $Dir
}
if ($failed) { exit 1 }
