# One deck or several in one PowerPoint. -Charts opens "Edit Data" of each chart; without it each slide becomes a picture.
param([string]$Dir, [string]$Only = '*.pp*x', [switch]$Charts, [switch]$Writable, [switch]$ReadFirst, [int]$Slides = 999)
. "$PSScriptRoot\own-powerpoint.ps1"
function Say($t) { [Console]::Out.WriteLine(('{0:HH:mm:ss.f} {1}' -f (Get-Date), $t)); [Console]::Out.Flush() }
$before = Measure-PowerPoint
if ($before -ne 0 -or @(Get-Process EXCEL -ea 0).Count -ne 0) { Say "Office is open ($before)"; exit 3 }
$record = New-Record $before; Save-Record $Dir $record
$app = New-Object -ComObject PowerPoint.Application
Add-Own $record $app; Save-Record $Dir $record
Say "PowerPoint $($app.Version).$($app.Build)"
function Get-Charts($shapes) { foreach ($s in $shapes) { if ($s.Type -eq 6) { Get-Charts $s.GroupItems } elseif ($s.HasChart) { $s } } }
function Get-Series($chart) { $n = $chart.SeriesCollection().Count; for ($i = 1; $i -le $n; $i++) { $x = $chart.SeriesCollection($i); [ordered]@{ name = "$($x.Name)"; values = @($x.Values | % { "$_" }); categories = @($x.XValues | % { "$_" }); formula = "$($x.Formula)" } } }
try {
  foreach ($file in Get-ChildItem -Path (Join-Path $Dir $Only) -File | Sort-Object Name) {
    $deck = $null
    try {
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
            Say '    workbook'; $book = $chart.ChartData.Workbook; $one.book = $book.Name
            $one.sheets = @(foreach ($w in $book.Worksheets) { $u = $w.UsedRange; [ordered]@{ name = $w.Name; range = $u.Address(0, 0); text = @(foreach ($c in $u.Cells) { "$($c.Address(0,0))=$($c.Value2)" }) } })
            $one.after = @(Get-Series $chart); if (@($one.after | ? { $_.values.Count -eq 0 }).Count) { $one.early = $one.after; Start-Sleep 2; $one.after = @(Get-Series $chart); Say "    EMPTY at first, after 2 s $(@($one.after | % { $_.values.Count }) -join ',') values" }
          } catch { $one.error = $_.Exception.Message; Say "    FAILED $($one.error)" } finally { if ($book) { try { $book.Close($false) } catch { } } }
          $all += $one; if (@(Get-Process POWERPNT -ea 0).Count -eq 0) { throw 'PowerPoint is gone' }
        } }
        [IO.File]::WriteAllText((Join-Path $Dir "$($file.BaseName).json"), (ConvertTo-Json @($all) -Depth 8), (New-Object Text.UTF8Encoding $false))
      }
    } catch { Say "$($file.Name): ERROR $($_.Exception.Message)" } finally { if ($deck) { try { $deck.Close() } catch { } } }
  }
} finally {
  $deck = $chart = $book = $shape = $slide = $s = $x = $u = $w = $c = $app = $null
  [GC]::Collect(); [GC]::WaitForPendingFinalizers(); & "$PSScriptRoot\own-powerpoint.ps1" -End $Dir
}
