<#
Opens decks in PowerPoint for `check.ts`, which copies this script, `windows.ps1`, the decks and job.json into a new folder.
Each answer is a line of JSON in `said` of the job, written at once, so that nothing is lost when PowerPoint or this script stops.

The modes of a job:
  open   Opens each deck with the repair and its macros switched off, saves a picture of each slide, and reads each chart
         and its workbook through "Edit Data".
  click  Opens each deck as a double-click does, and reads the dialogs.
  end    Closes what an earlier job left, which was stopped.

Whose is what:
  - A process is known by its ID and its start time, because Windows gives an ID out again.
  - A PowerPoint is this program's when a program started it in the moment that this script asked for one, or when its
    command line has the whole path of the deck that was just double-clicked.
  - An Excel is this program's when it holds the workbook of a chart and wasn't there before "Edit Data".
  - Everything else stays as it is, and so does one of these in which somebody else has something open.
#>
param([Parameter(Mandatory = $true)] [string] $Job)
$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $Job
$spec = Get-Content -Raw -Encoding UTF8 -LiteralPath $Job | ConvertFrom-Json
. (Join-Path $dir 'windows.ps1')

$plain = New-Object Text.UTF8Encoding $false
function Say($line) { [IO.File]::AppendAllText($spec.said, ((ConvertTo-Json $line -Depth 12 -Compress) + "`n"), $plain) }
function Get-Cause($record) { $record.Exception.GetBaseException() }
function Get-Code($record) { '0x{0:X8}' -f (Get-Cause $record).HResult }

# --- What this program started. It is in a file, so that `end` knows it too.
$ownFile = Join-Path $dir 'own.json'
$own = New-Object Collections.ArrayList
$earlier = if (Test-Path -LiteralPath $ownFile) { Get-Content -Raw -Encoding UTF8 -LiteralPath $ownFile | ConvertFrom-Json }
if ($earlier) { foreach ($one in $earlier.programs) { [void]$own.Add($one) } }
function Save-Own {
  $shell = Get-Process -Id $PID
  $text = ConvertTo-Json @{ shell = @{ id = $PID; started = [string]$shell.StartTime.ToUniversalTime().Ticks }; programs = $own } -Depth 4
  [IO.File]::WriteAllText($ownFile, $text, $plain)
}
function Test-Same($a, $b) { $a.name -eq $b.name -and $a.id -eq $b.id -and $a.started -eq $b.started }
function Test-In($one, $list) { @($list | Where-Object { Test-Same $_ $one }).Count -gt 0 }
function Add-Own($program) {
  if (Test-In $program $own) { return }
  [void]$own.Add([pscustomobject]@{ name = $program.name; id = $program.id; started = $program.started })
  Save-Own
}
# Those that still run.
function Get-Own([string] $name) { @(Get-Programs | Where-Object { $_.name -eq $name -and (Test-In $_ $own) }) }
function Wait-Gone($program, [double] $seconds) {
  $until = (Get-Clock) + $seconds
  while (Test-In $program (Get-Programs)) { if ((Get-Clock) -ge $until) { return $false }; Wait-Seconds 0.5 }
  $true
}
function Say-Left($program, [string] $why) { Say @{ left = "$($program.name) with the ID $($program.id)"; why = $why } }

function Clear-Objects { $Error.Clear(); for ($i = 0; $i -lt 2; $i++) { [GC]::Collect(); [GC]::WaitForPendingFinalizers() } }

# --- Dialogs
function Get-Dialogs($program) {
  @(Get-Windows $program.id | Where-Object { $_.class -in '#32770', 'NUIDialog' -or $_.ownerWaits })
}
# One text for each dialog: its title, and then its words.
function Read-Dialogs($dialogs) { @($dialogs | ForEach-Object { (@($_.title) + @(Get-Words $_) | Where-Object { $_ } | Select-Object -Unique) -join ' | ' }) }

# --- Closing
# How long a list of Office is. For PowerShell a list that Office didn't give has the length 0, and that would look like an empty PowerPoint.
function Get-Length($list) {
  if ($null -eq $list) { throw 'Office gave no list.' }
  $count = $list.Count
  if ($null -eq $count) { throw 'Office gave no number.' }
  [int]$count
}
function Get-Decks($app) {
  $count = Get-Length $app.Presentations
  for ($i = 1; $i -le $count; $i++) { $app.Presentations.Item($i) }
}

# The PowerPoint that runs, when it is this one of the program.
function Find-PowerPoint($program) { try { $app = Get-PowerPoint; if ($app -and (Get-ProcessOf $app.HWND) -eq $program.id -and (Test-In $program (Get-Programs))) { $app } } catch { } }

# The only place that closes a deck: one of this program, in a PowerPoint of this program, by its whole path, and only while it is unchanged.
# Nothing shows who changed a deck, so a changed one always stays, whether somebody typed into it or PowerPoint did it.
function Close-Deck($deck, $paths) {
  $path = $deck.FullName
  if ($path -notin $paths) { Say @{ left = $path; why = "this program didn't ask for this file" }; return }
  if ($deck.Saved -ne -1) { Say @{ left = $path; why = 'somebody changed this deck, or PowerPoint did' }; return }
  $deck.Close()
}
function Close-Decks($program, $app, $paths) {
  if (-not (Test-In $program (Get-Programs)) -or (Get-ProcessOf $app.HWND) -ne $program.id) { return }
  foreach ($deck in @(Get-Decks $app)) { if ($deck.FullName -in $paths) { Close-Deck $deck $paths } }
}

# How many decks are open in a PowerPoint, or nothing when it doesn't say.
function Measure-Decks($app) { try { @(Get-Decks $app).Count + (Get-Length $app.ProtectedViewWindows) } catch { } }

# Closes the window of a PowerPoint of this program when no deck is open in it, and says whether that worked.
function Close-Empty($program, $app) {
  if (-not (Test-In $program (Get-Programs))) { return $false }
  $open = Measure-Decks $app
  if ($null -eq $open) { Say-Left $program "it didn't say which decks are open"; return $false }
  if ($open -ne 0) { Say-Left $program "$open decks are still open in it"; return $false }
  # The cross of the window asks before it loses anything, and `Quit` doesn't.
  foreach ($window in @(Get-Windows $program.id)) { Close-Window $window }
  $until = (Get-Clock) + 10
  while (@(Get-Windows $program.id).Count -gt 0 -and (Get-Clock) -lt $until) { Wait-Seconds 0.5 }
  if (@(Get-Windows $program.id).Count -eq 0) { return $true }
  Say-Left $program "its window didn't close"
  $false
}

# The end of a PowerPoint without a window and a deck. It ends by itself once no script holds it, so the caller lets go of it first.
function Stop-PowerPoint($program) {
  Clear-Objects
  if (Wait-Gone $program 15) { return }
  if (@(Get-Windows $program.id).Count -gt 0) { Say-Left $program 'it has a window'; return }
  # Another program can have opened a deck in it meanwhile, without a window. So it has to say that it is empty.
  $open = Measure-Decks (Find-PowerPoint $program)
  Clear-Objects
  if ($null -eq $open) { if (-not (Wait-Gone $program 1)) { Say-Left $program "it didn't end, and didn't say which decks are open" }; return }
  if ($open -ne 0) { Say-Left $program 'a deck is open in it'; return }
  if (Test-In $program (Get-Programs)) { Stop-Program $program.id }
  if (-not (Wait-Gone $program 30)) { Say-Left $program "it didn't end" }
}

# Closes the dialogs without a yes to any of them, then the decks of this program, and the PowerPoint behind them when it is empty.
function Close-All($program, $paths) {
  for ($i = 0; $i -lt 10; $i++) {
    $dialogs = @(Get-Dialogs $program)
    if ($dialogs.Count -eq 0) { break }
    foreach ($one in $dialogs) { Close-Window $one }
    Wait-Seconds 1
  }
  if (-not (Test-In $program (Get-Programs))) { return }
  if (@(Get-Dialogs $program).Count -gt 0) { Say-Left $program 'a dialog in it stays open'; return }
  $app = Find-PowerPoint $program
  if (-not $app) { if (Test-In $program (Get-Programs)) { Say-Left $program "it can't be asked about its decks" }; return }
  # What doesn't close is counted in the next step.
  try { Close-Decks $program $app $paths } catch { }
  $is_empty = Close-Empty $program $app
  $app = $null
  if ($is_empty) { Stop-PowerPoint $program }
}

# The Excel objects behind the charts, by the ID of their process. `end` has none of them, and asks Windows for the one that runs.
$excels = @{}
function Find-Excel($program) { try { $excel = Get-Excel; if ($excel -and (Get-ProcessOf $excel.Hwnd) -eq $program.id -and (Test-In $program (Get-Programs))) { $excel } } catch { } }
# How many workbooks are open in an Excel, or nothing when it doesn't say.
function Measure-Books($excel) { try { (Get-Length $excel.Workbooks) + (Get-Length $excel.ProtectedViewWindows) } catch { } }
# Whether an Excel has something that ends with it. Somebody else can use the Excel behind the charts too, also without a window, so one that
# doesn't say that it is empty stays.
function Test-InUse($program, $open) {
  if ($null -eq $open) { Say-Left $program "it didn't say which workbooks are open" }
  elseif ($open -ne 0) { Say-Left $program "$open workbooks are still open in it" }
  elseif (@(Get-Windows $program.id).Count -gt 0) { Say-Left $program 'it has a window' }
  else { return $false }
  $true
}
function Stop-Excel($program) {
  # Nobody else may hold the object, because Excel stays as long as somebody does.
  $excel = $excels["$($program.id)"]
  $excels.Remove("$($program.id)")
  if (-not (Test-In $program (Get-Programs))) { return }
  if (-not $excel) { $excel = Find-Excel $program }
  $until = (Get-Clock) + 5
  do { $open = Measure-Books $excel; if ($open -eq 0) { break }; Wait-Seconds 0.5 } while ((Get-Clock) -lt $until)
  if (-not (Test-In $program (Get-Programs)) -or (Test-InUse $program $open)) { return }
  try { $excel.Quit() } catch { }
  $excel = $null
  Clear-Objects
  if (Wait-Gone $program 10) { return }
  # Time has passed, so it is asked again.
  $open = Measure-Books (Find-Excel $program)
  Clear-Objects
  if ((Wait-Gone $program 1) -or (Test-InUse $program $open)) { return }
  if (Test-In $program (Get-Programs)) { Stop-Program $program.id }
  if (-not (Wait-Gone $program 30)) { Say-Left $program "it didn't end" }
}

# --- open
function ConvertTo-Plain($value) {
  if ($null -eq $value -or $value -is [DBNull]) { return $null }
  if ($value -is [DateTime]) { return $value.ToOADate() }
  if ($value -is [string] -or $value -is [bool]) { return $value }
  # Excel gives an error in a cell as such a number.
  if ($value -is [int] -and $value -lt -2146826000) { return "the error $value" }
  [double]$value
}
function Get-List($values) { $list = New-Object Collections.ArrayList; foreach ($one in $values) { [void]$list.Add((ConvertTo-Plain $one)) }; , $list }

# The charts of a slide from back to front, also those in groups.
function Get-Charts($slide) {
  for ($i = 1; $i -le $slide.Shapes.Count; $i++) {
    $shape = $slide.Shapes.Item($i)
    if ([int]$shape.Type -eq 6) { for ($k = 1; $k -le $shape.GroupItems.Count; $k++) { if ([int]$shape.GroupItems.Item($k).HasChart -ne 0) { $shape.GroupItems.Item($k).Chart } } }
    elseif ([int]$shape.HasChart -ne 0) { $shape.Chart }
  }
}

function Read-Series($chart) {
  $all = New-Object Collections.ArrayList
  $count = $chart.SeriesCollection().Count
  for ($i = 1; $i -le $count; $i++) {
    $one = $chart.SeriesCollection($i)
    [void]$all.Add(@{ name = ConvertTo-Plain $one.Name; categories = Get-List $one.XValues; values = Get-List $one.Values })
  }
  , $all
}

function Read-Cells($book, $at) {
  if ($null -eq $at) { return $null }
  $values = $book.Worksheets.Item($at.sheet).Range($at.area).Value2
  # One empty cell is nothing at all.
  if ($null -eq $values) { $values = @($null) }
  , (Get-List $values)
}

# Closes the workbook of a chart, and says what keeps it open. It follows the same rules as a deck.
function Close-Book($book, $program) {
  if (-not $program) { return "its workbook is in an Excel that this program can't show to be its own" }
  if (-not (Test-In $program (Get-Programs))) { return 'its Excel ended' }
  if ($book.Saved -ne $true) { return 'somebody changed its workbook, or Excel did' }
  $book.Close($false)
}

# The order matters. Reading the series of a chart before "Edit Data" can end PowerPoint, so a chart whose data doesn't open is never read.
function Read-Chart($deck, $want) {
  $out = @{ slide = $want.slide; nth = $want.nth }
  $book = $null; $program = $null
  $where = "slide $($want.slide), chart $($want.nth) of $($deck.FullName)"
  $saved = $deck.Saved
  try {
    $chart = @(Get-Charts $deck.Slides.Item($want.slide))[$want.nth - 1]
    if ($null -eq $chart) { throw 'PowerPoint shows no such chart.' }
    $before = @(Get-Programs)
    try { $chart.ChartData.Activate() } catch { $out.code = Get-Code $_; throw }
    $book = $chart.ChartData.Workbook
    $id = Get-ProcessOf $book.Application.Hwnd
    $excel = Get-Programs | Where-Object { $_.name -eq 'EXCEL' -and $_.id -eq $id }
    if ($excel -and ((Test-In $excel $own) -or -not (Test-In $excel $before))) { Add-Own $excel; $excels["$id"] = $book.Application; $program = $excel }
    $out.cells = New-Object Collections.ArrayList
    foreach ($one in $want.series) { [void]$out.cells.Add(@{ name = Read-Cells $book $one.name; categories = Read-Cells $book $one.categories; values = Read-Cells $book $one.values }) }
    $out.shown = Read-Series $chart
    if ($out.shown.Count -eq 0) {
      $out.askedAgain = $true
      Wait-Seconds 2
      $chart = @(Get-Charts $deck.Slides.Item($want.slide))[$want.nth - 1]
      $out.shown = Read-Series $chart
    }
  } catch { $out.error = (Get-Cause $_).Message }
  finally {
    if ($book) {
      $why = try { Close-Book $book $program } catch { "it didn't close: $((Get-Cause $_).Message)" }
      if ($why) { Say @{ left = "the workbook of $where"; why = $why } }
    }
    # Who changed a deck decides what its fault means, and this is the only moment that shows it.
    try { if ($saved -eq -1 -and $deck.Saved -ne -1) { Say @{ note = "The deck was unchanged before `"Edit Data`" of $where, and changed after it." } } } catch { }
  }
  $out
}

function Open-Deck($app, $asked) {
  $out = @{ deck = $asked.name; sha256 = (Get-FileHash -LiteralPath $asked.path -Algorithm SHA256).Hash.ToLowerInvariant(); opened = $false }
  $deck = $null
  try {
    # Every deck can hold macros, whatever its name says.
    $app.AutomationSecurity = 3
    if ($app.AutomationSecurity -ne 3) { throw "The macros didn't switch off, so the deck wasn't opened." }
    $app.DisplayAlerts = 1
    # It can be written, and it has a window when it has a chart, because "Edit Data" needs both. The last 0 is the repair.
    $deck = $app.Presentations.Open2007($asked.path, 0, 0, $(if (@($asked.charts).Count -gt 0) { -1 } else { 0 }), 0)
    if ($null -eq $deck -or $deck.FullName -ne $asked.path) { throw 'PowerPoint opened another file.' }
    $out.opened = $true
    $out.slides = [int]$deck.Slides.Count
    $out.charts = New-Object Collections.ArrayList
    $height = [int][Math]::Round(1280 * $deck.PageSetup.SlideHeight / $deck.PageSetup.SlideWidth)
    [void](New-Item -ItemType Directory -Force $asked.pictures)
    $out.chartsOnSlides = New-Object Collections.ArrayList
    for ($i = 1; $i -le $out.slides; $i++) {
      $slide = $deck.Slides.Item($i)
      $slide.Export((Join-Path $asked.pictures ('slide-{0:00}.png' -f $i)), 'PNG', 1280, $height)
      [void]$out.chartsOnSlides.Add(@(Get-Charts $slide).Count)
    }
    foreach ($want in @($asked.charts)) {
      if ($want.workbook -eq 'inside') { [void]$out.charts.Add((Read-Chart $deck $want)) }
      if (@(Get-Own 'POWERPNT').Count -eq 0) { throw 'PowerPoint ended.' }
    }
  } catch { $out.error = (Get-Cause $_).Message; $out.code = Get-Code $_ }
  # A deck that doesn't close here is still counted in the PowerPoint at the end.
  finally { if ($deck) { try { Close-Deck $deck @($asked.path) } catch { } } }
  $out
}

function Start-OpenJob {
  $before = @(Get-Programs)
  Save-Own
  $app = New-PowerPoint
  $id = Get-ProcessOf $app.HWND
  $program = Get-Programs | Where-Object { $_.name -eq 'POWERPNT' -and $_.id -eq $id }
  # A PowerPoint that somebody opened in this moment is the one that Windows gives.
  if (-not $program -or (Test-In $program $before) -or $program.command -notmatch '(?i)[/-](automation|embedding)\b') {
    Say @{ stopped = "Somebody else started PowerPoint (ID $id) in the same moment, and it stays as it is." }
    return
  }
  Add-Own $program
  try {
    Say @{ powerpoint = "$($app.Version).$($app.Build)" }
    foreach ($each in $spec.decks) {
      Say @{ at = $each.name }
      $out = Open-Deck $app $each
      $out.ended = -not (Test-In $program (Get-Programs))
      Say $out
      if ($out.ended) { break }
    }
  } finally {
    Clear-Objects
    try { Close-Decks $program $app @($spec.decks | ForEach-Object { $_.path }) } catch { }
    foreach ($one in @(Get-Own 'EXCEL')) { Stop-Excel $one }
    $is_empty = Close-Empty $program $app
    $app = $null
    if ($is_empty) { Stop-PowerPoint $program }
    foreach ($one in @(Get-Programs)) {
      if (-not (Test-In $one $before) -and -not (Test-In $one $own)) { Say @{ note = "$($one.name) with the ID $($one.id) started meanwhile. Nothing shows that it is this program's, so it stays." } }
    }
  }
}

# --- click
# Whether one of the words of a command line is exactly this path. `board.pptx (1).pptx` isn't `board.pptx`.
function Test-Names([string] $command, [string] $path) {
  foreach ($word in [regex]::Matches($command, '"([^"]*)"|(\S+)')) { if (($word.Groups[1].Value + $word.Groups[2].Value) -eq $path) { return $true } }
  $false
}

# Whether the settings keep the macros of a file off until somebody clicks. 2 offers them in a bar, which is also what Office does without a
# setting, and 4 doesn't. 1 runs all and 3 runs the signed ones. A policy beats a setting, so each that is there has to keep them off. In a
# trusted folder they run whatever the settings say.
function Test-MacrosOff([string] $path) {
  try { $settings = Get-MacroSettings } catch { return $false }
  if (-not $settings -or @($settings.warnings | Where-Object { $_ -notin 2, 4 }).Count -gt 0) { return $false }
  $slash = [string][IO.Path]::DirectorySeparatorChar
  $folder = (Split-Path -Parent $path) + $slash
  foreach ($one in @($settings.trusted | Where-Object { $_.path })) {
    $trusted = $one.path.TrimEnd('\', '/') + $slash
    if ($folder -eq $trusted -or ($one.below -and $folder.StartsWith($trusted, [StringComparison]::OrdinalIgnoreCase))) { return $false }
  }
  $true
}

function Invoke-Click($asked) {
  $out = @{ deck = $asked.name; sha256 = (Get-FileHash -LiteralPath $asked.path -Algorithm SHA256).Hash.ToLowerInvariant(); opened = $false }
  if ($asked.macros -and -not (Test-MacrosOff $asked.path)) { $out.notChecked = "Nothing shows that the settings of PowerPoint keep the macros of this deck off, and a double-click would run them."; return $out }
  $before = @(Get-Programs)
  foreach ($one in $before) {
    if ($one.name -ne 'POWERPNT') { continue }
    if (-not (Test-In $one $own)) { $out.notChecked = "Somebody else's PowerPoint (ID $($one.id)) is open, and a double-click would open the deck there."; return $out }
    if (@(Get-Dialogs $one).Count -gt 0) { $out.notChecked = "A dialog of an earlier deck stays open in PowerPoint (ID $($one.id))."; return $out }
  }
  try { Watch-Click $asked $before $out }
  catch { $out.opened = $false; $out.error = (Get-Cause $_).Message; $out.code = Get-Code $_ }
  # Whatever went wrong, what this program started goes.
  finally { foreach ($one in @(Get-Own 'POWERPNT')) { try { Close-All $one @($asked.path) } catch { Say-Left $one "the clean-up failed: $((Get-Cause $_).Message)" } } }
  $out
}

# Opens the deck, and writes into the answer what came up.
function Watch-Click($asked, $before, $out) {
  Start-Deck $asked.path
  $until = (Get-Clock) + 90
  $calm = $null; $program = $null; $texts = @()
  while ((Get-Clock) -lt $until) {
    Wait-Seconds 0.5
    foreach ($one in @(Get-Programs)) { if ($one.name -eq 'POWERPNT' -and -not (Test-In $one $before) -and (Test-Names $one.command $asked.path)) { Add-Own $one } }
    $mine = @(Get-Own 'POWERPNT')
    $dialogs = @($mine | ForEach-Object { Get-Dialogs $_ })
    if ($dialogs.Count -gt 0) {
      # A dialog can come before its words.
      Wait-Seconds 1
      $texts = @($mine | ForEach-Object { Read-Dialogs @(Get-Dialogs $_) })
      if ($texts.Count -eq 0) { $texts = @('a dialog that closed again before anybody could read it') }
      break
    }
    # A deck that came up counts when it is still there after two seconds without a dialog.
    if ($null -ne $calm -and (Get-Clock) -lt $calm + 2) { continue }
    try {
      $app = Get-PowerPoint
      if (-not $app) { if ($null -ne $calm) { break }; continue }
      $id = Get-ProcessOf $app.HWND
      $deck = @(Get-Decks $app | Where-Object { $_.FullName -eq $asked.path })
      if ($deck.Count -eq 1) {
        $program = $mine | Where-Object { $_.id -eq $id }
        if (-not $program) { $out.notChecked = "The deck is open in a PowerPoint (ID $id) that this program can't show to be its own."; Say @{ left = $asked.path; why = "the PowerPoint with the ID $id isn't this program's" }; break }
        $out.slides = [int]$deck[0].Slides.Count
        if ($null -ne $calm) { $out.opened = $true; break }
        $calm = Get-Clock
      }
      elseif ($null -ne $calm) { break }
      elseif (($mine | Where-Object { $_.id -eq $id }) -and $app.ProtectedViewWindows.Count -gt 0) { $texts = @('PowerPoint opened the deck in Protected View.'); break }
    } catch { }
    finally { $deck = $null; $app = $null }
  }
  $out.dialogs = New-Object Collections.ArrayList; foreach ($text in $texts) { [void]$out.dialogs.Add([string]$text) }
  if (-not $out.opened -and -not $out.notChecked -and $texts.Count -eq 0) {
    $out.error = if ($null -ne $calm) { 'The deck came up, and was gone again without a dialog.' } else { "The deck didn't come up within 90 seconds, and PowerPoint showed no dialog." }
  }
}

# --- end
function Stop-Left {
  # Nothing holds PowerPoint any more without the PowerShell of that job.
  if ($earlier) {
    $process = Get-Process -Id $earlier.shell.id -ErrorAction SilentlyContinue
    if ($process -and [string]$process.StartTime.ToUniversalTime().Ticks -eq $earlier.shell.started) { Stop-Process -Id $process.Id -Force; [void]$process.WaitForExit(30000) }
  }
  foreach ($one in @(Get-Own 'POWERPNT')) { Close-All $one $spec.paths }
  foreach ($one in @(Get-Own 'EXCEL')) { Stop-Excel $one }
}

try {
  if ($spec.closed) {
    $open = @(Get-Programs | Where-Object { $_.name -in $spec.closed })
    if ($open.Count -gt 0) {
      Say @{ stopped = "These have to be closed first: $(@($open | ForEach-Object { "$($_.name) with the ID $($_.id)" }) -join ', ')." }
      return
    }
  }
  switch ($spec.mode) {
    'open' { Start-OpenJob }
    'click' { Save-Own; foreach ($each in $spec.decks) { Say @{ at = $each.name }; Say (Invoke-Click $each) } }
    'end' { Stop-Left }
  }
} catch { Say @{ stopped = "$((Get-Cause $_).Message) (line $($_.InvocationInfo.ScriptLineNumber))" } }
finally { Say @{ done = $true } }
