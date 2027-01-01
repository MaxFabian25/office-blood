<#
Opens one deck in PowerPoint and writes what happens to answer.jsonl beside the job. check.ts starts it, once for each opening.

It never ends a program by force and has no way to do that. It closes a deck or a workbook that it opened itself, when that says that nothing
changed in it. It asks a PowerPoint or an Excel to quit when that is shown to be its own and says that nothing is open in it. All else stays.

Each line of the answer has the name of this opening, and is written before the thing that it announces. So when this script breaks off, the
answer still names everything that may be open:
  open / shut  a deck, a workbook or a program that may be open from now on, and that it is closed for certain
  own          a process that belongs to this check, by its ID and its exact start
  quit / gone  such a process was asked to quit, and has ended
  fault, note  a sentence for the report
  end          nothing more comes
#>
param(
  [Parameter(Mandatory = $true)] [string] $Job,
  # The folder with office.ps1, which holds everything that touches Windows and Office. Tests give another one.
  [Parameter(Mandatory = $true)] [string] $Office,
  $Shared
)
$ErrorActionPreference = 'Stop'
$spec = [IO.File]::ReadAllText($Job) | ConvertFrom-Json
$folder = Split-Path -Parent $Job

function Say([hashtable] $line) {
  $line.opening = $spec.opening
  $text = (ConvertTo-Json $line -Compress -Depth 9) + "`n"
  foreach ($try in 1..20) {
    try { [IO.File]::AppendAllText((Join-Path $folder 'answer.jsonl'), $text); return }
    catch [IO.IOException] { if ($try -eq 20) { throw }; [Threading.Thread]::Sleep(50) }
  }
}

if (-not $Shared) {
  # The work runs beside this thread, because a call to a PowerPoint that hangs never comes back. This thread only looks at the clock and then
  # ends its own process. Nobody has to find that process by its ID and end it from outside.
  $Shared = [hashtable]::Synchronized(@{ doing = 'start'; until = [DateTime]::UtcNow.AddSeconds($spec.limit); end = [DateTime]::UtcNow.AddSeconds($spec.limit) })
  $self = Get-Process -Id $PID
  Say @{ kind = 'helper'; id = $PID; start = $self.StartTime.ToUniversalTime().Ticks.ToString() }
  $space = [runspacefactory]::CreateRunspace()
  if ($PSVersionTable.PSEdition -ne 'Core') { $space.ApartmentState = 'STA' }
  $space.Open()
  $work = [powershell]::Create()
  $work.Runspace = $space
  [void]$work.AddScript('param($file, $job, $office, $shared) & $file -Job $job -Office $office -Shared $shared')
  foreach ($value in $PSCommandPath, $Job, $Office, $Shared) { [void]$work.AddArgument($value) }
  $running = $work.BeginInvoke()
  while (-not $running.AsyncWaitHandle.WaitOne(100)) {
    if ([DateTime]::UtcNow -lt $Shared.until) { continue }
    Say @{ kind = 'late'; text = "no answer while this was asked: $($Shared.doing)" }
    [Environment]::Exit(0)
  }
  try { [void]$work.EndInvoke($running) } catch { Say @{ kind = 'fault'; text = "The check broke off: $($_.Exception.GetBaseException().Message)" } }
  [Environment]::Exit(0)
}

# ---- What the other file has to have. A test that lacks one of these must never get the real one in its place.
$needed = 'Get-Moment', 'Wait-Moment', 'Get-ProcessList', 'Get-CommandLine', 'New-PowerPoint', 'Get-RunningPowerPoint', 'Get-RunningExcel',
'Get-WindowProcess', 'Get-Dialogs', 'Close-Dialog', 'Open-LikeDoubleClick', 'Get-OfficeSettings', 'Get-RealFolder', 'Clear-References'
$source = Join-Path $Office 'office.ps1'
if (-not (Test-Path -LiteralPath $source -PathType Leaf)) { throw "$source isn't there" }
. $source
foreach ($name in $needed) {
  $found = Get-Command $name -CommandType Function -ErrorAction SilentlyContinue
  if (-not $found -or -not $found.ScriptBlock.File) { throw "$source has no $name" }
}

# Says what is asked next. A question can have a limit of its own, and the whole opening has one.
function Doing([string] $what, [int] $seconds = $spec.limit) {
  $until = [DateTime]::UtcNow.AddSeconds($seconds)
  $Shared.doing = $what
  $Shared.until = if ($until -lt $Shared.end) { $until } else { $Shared.end }
}
function Fault([string] $text) { Say @{ kind = 'fault'; text = $text } }
function Note([string] $text) { Say @{ kind = 'note'; text = $text } }
function Open-Entry([string] $key, [string] $text) { Say @{ kind = 'open'; key = $key; text = $text } }
function Shut-Entry([string] $key) { Say @{ kind = 'shut'; key = $key } }

function Get-Cause($record) { $record.Exception.GetBaseException() }
function Get-Why($record) {
  $cause = Get-Cause $record
  '0x{0:X8} {1}' -f $cause.HResult, ($cause.Message -replace '\s+', ' ').Trim()
}

# ---- Answers of Office. PowerShell turns a missing one into $null, and $null.Count into 0, so each one has to be what it should be.
function Read-Count($value, [string] $what) {
  if ($value -isnot [int] -and $value -isnot [long]) { throw "$what gave no number" }
  [int] $value
}
function Read-Saved($value, [string] $what) {
  if ($value -is [bool]) { return $value }
  if ($value -is [int] -and $value -in 0, -1) { return $value -eq -1 }
  throw "$what didn't say whether it changed"
}
function Read-Text($value, [string] $what) {
  if ($value -isnot [string] -or $value -eq '') { throw "$what gave no name" }
  $value
}
# A value as a text that says its kind.
function Write-Value($value) {
  if ($null -eq $value -or $value -is [DBNull]) { return 'nothing' }
  if ($value -is [string]) { return "text:$value" }
  if ($value -is [bool]) { return "truth:$value".ToLowerInvariant() }
  # Excel gives an error such as #N/A as a whole number, and every number as a double.
  if ($value -is [int]) { return "error:$value" }
  if ($value -is [double]) { return 'number:' + $value.ToString('G17', [Globalization.CultureInfo]::InvariantCulture) }
  "unknown:$($value.GetType().FullName)"
}

# ---- Processes. One is the same only when its ID and its exact start are.
function Get-Programs([string] $name) {
  $all = @(Get-ProcessList)
  if (@($all | Where-Object { $_.id -eq $PID }).Count -ne 1) { throw 'Windows gave no list of processes' }
  @($all | Where-Object { $_.name -eq $name })
}
function Test-Same($a, $b) { $a -and $b -and $a.start -and $b.start -and $a.id -eq $b.id -and "$($a.start)" -ceq "$($b.start)" }
function Test-In($process, $list) { @($list | Where-Object { Test-Same $process $_ }).Count -gt 0 }
function Show-Process($process) { "$($process.name) with the ID $($process.id)" }
# Gone is only what the list doesn't have any more. An ID whose start can't be read may still be it.
function Test-Gone($process, $list) { @($list | Where-Object { $_.id -eq $process.id -and (-not $_.start -or (Test-Same $_ $process)) }).Count -eq 0 }
function Wait-Gone($process, [int] $seconds) {
  $until = (Get-Moment) + 1000 * $seconds
  while (-not (Test-Gone $process (Get-Programs $process.name))) {
    if ((Get-Moment) -ge $until) { return $false }
    Wait-Moment 250
  }
  Say @{ kind = 'gone'; id = $process.id; start = $process.start }
  $true
}
# The process behind a window that an object of Office gave.
function Find-Process($window, [string] $name) {
  if ($window -isnot [int] -and $window -isnot [long]) { throw "$name gave no window" }
  $id = Get-WindowProcess $window
  $found = @(Get-Programs $name | Where-Object { $_.id -eq $id -and $_.start })
  if ($found.Count -ne 1) { throw "Windows doesn't say which $name this is" }
  $found[0]
}
function Say-Own($process) { Say @{ kind = 'own'; id = $process.id; start = $process.start; name = $process.name } }

$Mine = New-Object Collections.ArrayList
foreach ($process in @($spec.own)) { if ($process) { [void]$Mine.Add($process) } }

# What an earlier opening asked to quit may need a moment.
function Wait-Earlier {
  foreach ($process in @($spec.ending)) { if ($process) { [void](Wait-Gone $process 30) } }
}

# ---- The deck and its PowerPoint
function Get-Hash([string] $file) {
  $stream = [IO.File]::Open($file, 'Open', 'Read', 'ReadWrite, Delete')
  try { $sha = [Security.Cryptography.SHA256]::Create(); [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-', '').ToLowerInvariant() } finally { $stream.Dispose() }
}
function Test-Path-Same([string] $a, [string] $b) { [string]::Equals($a, $b, [StringComparison]::OrdinalIgnoreCase) }

# The deck with exactly this path, or nothing.
function Find-Deck($app) {
  $count = Read-Count $app.Presentations.Count 'PowerPoint'
  for ($i = 1; $i -le $count; $i++) {
    $deck = $app.Presentations.Item($i)
    if (Test-Path-Same (Read-Text $deck.FullName 'A deck') $spec.deck) { return $deck }
  }
}
function Get-OpenNames($app) {
  $names = @()
  $count = Read-Count $app.Presentations.Count 'PowerPoint'
  for ($i = 1; $i -le $count; $i++) { $names += Read-Text $app.Presentations.Item($i).FullName 'A deck' }
  $names
}

# Closes the deck of this opening, and asks its PowerPoint to quit when nothing else is open there. Nothing waits between a question and what
# follows from it.
function Close-All($app, $process) {
  Doing 'whether the deck can be closed'
  if (-not (Test-In $process $Mine)) { Fault "$(Show-Process $process) isn't shown to belong to this check, so nothing was closed there"; return }
  if (-not (Test-In $process (Get-Programs 'POWERPNT'))) { Fault "$(Show-Process $process) ended by itself"; return }
  $deck = Find-Deck $app
  if ($deck) {
    if ($Edits.Count -gt 0 -and -not (Test-Edits)) {
      Fault "The deck stays open, because this may still be open behind it: $(@($Edits.Values) -join ', ')"
      return
    }
    if (-not (Read-Saved $deck.Saved 'The deck')) { Fault 'The deck changed while it was open, so it stays open'; return }
    $deck.Close()
    $deck = $null
    if (Find-Deck $app) { Fault "The deck didn't close"; return }
  }
  Shut-Entry 'deck'
  if ($Edits.Count -gt 0) { return }
  $names = @(Get-OpenNames $app)
  # A deck of an earlier opening that had to stay is in the report already.
  if ($names.Count -gt 0 -and @($names | Where-Object { $_ -notin @($spec.stays) }).Count -eq 0) { return }
  if ($names.Count -gt 0) { Fault "$(Show-Process $process) stays open, because this is open in it: $($names -join ', ')"; return }
  # With its dialogs on, PowerPoint asks somebody before it loses anything.
  $app.DisplayAlerts = 2
  $views = Read-Count $app.ProtectedViewWindows.Count 'PowerPoint'
  $count = Read-Count $app.Presentations.Count 'PowerPoint'
  if ($count -eq 0 -and $views -eq 0) {
    $app.Quit()
    Say @{ kind = 'quit'; id = $process.id; start = $process.start }
  } else { Fault "$(Show-Process $process) stays open, because something was opened in it" }
}

# ---- "Edit Data". Each one is here from before it starts until its workbook is shown to be closed.
$Edits = [ordered]@{}
# An "Edit Data" that failed can have left its workbook in any Excel. So every Excel has to say that nothing is open in it.
function Test-Edits {
  if (@($Edits.Keys | Where-Object { -not $Failed.Contains($_) }).Count -gt 0) { return $false }
  $until = (Get-Moment) + 10000
  while ($true) {
    $isEmpty = $true
    foreach ($excel in @(Get-Programs 'EXCEL')) {
      try {
        $app = Get-RunningExcel
        if (-not $app -or -not (Test-Same (Find-Process $app.Hwnd 'EXCEL') $excel)) { throw 'It gives no answer' }
        if ((Read-Count $app.Workbooks.Count 'Excel') -ne 0) { $isEmpty = $false }
      } catch { $isEmpty = $false }
    }
    if ($isEmpty) { break }
    if ((Get-Moment) -ge $until) { return $false }
    Wait-Moment 500
  }
  foreach ($key in @($Edits.Keys)) { Shut-Entry $key }
  $Edits.Clear()
  $true
}
$Failed = New-Object Collections.ArrayList

function Read-Series($chart) {
  $count = Read-Count $chart.SeriesCollection().Count 'The chart'
  for ($i = 1; $i -le $count; $i++) {
    $one = $chart.SeriesCollection($i)
    @{
      name = Write-Value $one.Name
      categories = @($one.XValues | ForEach-Object { Write-Value $_ })
      values = @($one.Values | ForEach-Object { Write-Value $_ })
    }
  }
}

function Test-Chart($shape, $wanted) {
  $key = "edit-$($wanted.number)"
  $text = "the workbook of chart $($wanted.number), `"$($wanted.name)`" on slide $($wanted.slide)"
  $chart = $shape.Chart
  $before = @(Get-Programs 'EXCEL')
  Doing "`"Edit Data`" of chart $($wanted.number)"
  $Edits[$key] = $text
  Open-Entry $key $text
  try { $chart.ChartData.Activate() } catch {
    [void]$Failed.Add($key)
    Say @{ kind = 'chart'; number = $wanted.number; failed = ('0x{0:X8}' -f (Get-Cause $_).HResult); text = (Get-Why $_) }
    return
  }
  $book = $chart.ChartData.Workbook
  if ($null -eq $book) { throw "`"Edit Data`" of chart $($wanted.number) gave no workbook" }
  $excel = $book.Application
  $process = Find-Process $excel.Hwnd 'EXCEL'
  # Its own is the Excel that came with this "Edit Data" and has its workbook, and no second one that came at the same time.
  $new = @(Get-Programs 'EXCEL' | Where-Object { -not (Test-In $_ $before) })
  if (-not (Test-In $process $Mine) -and $new.Count -eq 1 -and (Test-Same $new[0] $process)) {
    [void]$Mine.Add($process)
    Say-Own $process
  }
  try {
    $sheet = $book.Worksheets.Item($wanted.sheet)
    $cells = @{}
    foreach ($place in $wanted.cells) { $cells[$place] = Write-Value $sheet.Range($place).Value2 }
    $series = @(Read-Series $chart)
    $again = $false
    if ($series.Count -eq 0) { $again = $true; Wait-Moment 2000; $series = @(Read-Series $chart) }
    Say @{ kind = 'chart'; number = $wanted.number; cells = $cells; series = $series; again = $again }
  } catch { Fault "Chart $($wanted.number) couldn't be compared: $(Get-Why $_)" }
  $sheet = $null
  Close-Workbook $book $excel $process $key $wanted.number
}

function Get-BookNames($excel) {
  $count = Read-Count $excel.Workbooks.Count 'Excel'
  for ($i = 1; $i -le $count; $i++) { Read-Text $excel.Workbooks.Item($i).Name 'A workbook' }
}

function Close-Workbook($book, $excel, $process, [string] $key, [int] $number) {
  Doing "whether the workbook of chart $number can be closed"
  if (-not (Test-In $process (Get-Programs 'EXCEL'))) { Fault "$(Show-Process $process) ended by itself while chart $number was compared"; return }
  if (-not (Test-In $process $Mine)) { Fault "The workbook of chart $number stays open, because $(Show-Process $process) isn't shown to belong to this check"; return }
  $name = Read-Text $book.Name 'The workbook'
  $count = @(Get-BookNames $excel | Where-Object { $_ -ceq $name }).Count
  if ($count -eq 0) { Fault "Excel doesn't list the workbook of chart $number, so it stays open"; return }
  if (-not (Read-Saved $book.Saved 'The workbook')) { Fault "The workbook of chart $number changed while it was open, so it stays open"; return }
  # Without an argument, Excel asks somebody before it loses a change of this very moment.
  $book.Close()
  $book = $null
  # This Excel may end by itself now, and may not answer while it does.
  $until = (Get-Moment) + 30000
  while (-not (Test-Gone $process (Get-Programs 'EXCEL'))) {
    try {
      $left = @(Get-BookNames $excel)
      if (@($left | Where-Object { $_ -ceq $name }).Count -ge $count) { Fault "The workbook of chart $number didn't close"; return }
      if ($Edits.Contains($key)) { Shut-Entry $key; $Edits.Remove($key) }
      if ($left.Count -eq 0 -and (Read-Count $excel.Workbooks.Count 'Excel') -eq 0) {
        $excel.Quit()
        Say @{ kind = 'quit'; id = $process.id; start = $process.start }
        Clear-References $excel
        [void](Wait-Gone $process 30)
      } else {
        Fault "$(Show-Process $process) stays open, because this is open in it: $(@(Get-BookNames $excel) -join ', ')"
      }
      return
    } catch {
      if ((Get-Moment) -ge $until) { Fault "$(Show-Process $process) doesn't say what is open in it, so it stays: $(Get-Why $_)"; return }
      Wait-Moment 500
    }
  }
  Say @{ kind = 'gone'; id = $process.id; start = $process.start }
  if ($Edits.Contains($key)) { Shut-Entry $key; $Edits.Remove($key) }
}

function Get-Charts($shapes, [int] $slide) {
  $count = Read-Count $shapes.Count 'A slide'
  for ($i = 1; $i -le $count; $i++) {
    $shape = $shapes.Item($i)
    # 6 is a group. It lists the shapes of inner groups too.
    if ($shape.Type -eq 6) { Get-Charts $shape.GroupItems $slide }
    elseif (Read-Saved $shape.HasChart 'A shape') { @{ slide = $slide; name = [string] $shape.Name; shape = $shape } }
  }
}

# A PowerPoint that isn't this check's may have somebody's work in it.
function Test-Free($before) {
  $others = @($before | Where-Object { -not (Test-In $_ $Mine) })
  if ($others.Count -eq 0) { return $true }
  Fault "Not opened, because this isn't shown to belong to the check: $(@($others | ForEach-Object { Show-Process $_ }) -join ', ')"
  $false
}

# Whether the PowerPoint behind an object is this check's. Windows starts one for a script with /AUTOMATION, and for a person without.
function Confirm-PowerPoint($app, $before) {
  $process = Find-Process $app.HWND 'POWERPNT'
  $new = @(Get-Programs 'POWERPNT' | Where-Object { -not (Test-In $_ $before) })
  if (-not (Test-In $process $Mine) -and $new.Count -eq 1 -and (Test-Same $new[0] $process) -and (Get-CommandLine $process.id) -match '(?i)/AUTOMATION') {
    [void]$Mine.Add($process)
    Say-Own $process
  }
  if (-not (Test-In $process $Mine)) { throw "$(Show-Process $process) isn't shown to belong to this check, so nothing was opened in it" }
  # From here on, the report names this process.
  Shut-Entry 'powerpoint'
  $process
}

function Test-Copy([string] $when) {
  if ((Get-Hash $spec.deck) -cne $spec.sha) { throw "The copy of the deck isn't the file that was read, $when" }
}

# ---- The three jobs
function Invoke-Program {
  $before = @(Get-Programs 'POWERPNT')
  if (-not (Test-Free $before)) { return }
  Doing 'PowerPoint' 60
  Open-Entry 'powerpoint' 'a PowerPoint that this opening asked for'
  $app = New-PowerPoint
  $process = Confirm-PowerPoint $app $before
  Say @{ kind = 'version'; text = [string] $app.Version + '.' + [string] $app.Build }
  try {
    # 3 switches all macros off, for decks that a program opens.
    $app.AutomationSecurity = 3
    if ($app.AutomationSecurity -ne 3) { throw 'PowerPoint keeps its macros on' }
    $app.DisplayAlerts = 1
    Test-Copy 'before it was opened'
    Doing 'to open the deck'
    Open-Entry 'deck' $spec.deck
    # It can be written, is no copy without a name, has a window, and isn't repaired.
    try { $deck = $app.Presentations.Open2007($spec.deck, 0, 0, -1, 0) } catch { Fault "PowerPoint didn't open it: $(Get-Why $_)"; return }
    if ($null -eq $deck -or -not (Test-Path-Same (Read-Text $deck.FullName 'The deck') $spec.deck)) { throw "Another deck came up, $($deck.FullName)" }
    Test-Copy 'after it was opened'
    $slides = Read-Count $deck.Slides.Count 'The deck'
    Say @{ kind = 'slides'; count = $slides }
    Doing 'a picture of each slide'
    for ($i = 1; $i -le $slides; $i++) { $deck.Slides.Item($i).Export((Join-Path $folder ('slide-{0:00}.png' -f $i)), 'PNG') }
    Doing 'which charts there are'
    $charts = @(for ($i = 1; $i -le $slides; $i++) { Get-Charts $deck.Slides.Item($i).Shapes $i })
    $seen = @($charts | ForEach-Object { @{ slide = $_.slide; name = $_.name } })
    Say @{ kind = 'charts'; charts = $seen }
    $wanted = @($spec.charts)
    $isSame = $seen.Count -eq $wanted.Count
    for ($i = 0; $isSame -and $i -lt $wanted.Count; $i++) { $isSame = $seen[$i].slide -eq $wanted[$i].slide -and $seen[$i].name -ceq $wanted[$i].name }
    if (-not $isSame) { Fault 'PowerPoint shows other charts than the file has'; return }
    for ($i = 0; $i -lt $wanted.Count; $i++) {
      if (-not $wanted[$i].sheet) { continue }
      try { Test-Chart $charts[$i].shape $wanted[$i] } catch { Fault "Chart $($i + 1): $(Get-Why $_)" }
    }
    $charts = $null
    if (-not (Test-In $process (Get-Programs 'POWERPNT'))) { throw "$(Show-Process $process) ended by itself" }
    Say @{ kind = 'done' }
  } finally {
    $deck = $null
    Close-All $app $process
  }
}

# Every word of the dialogs over a PowerPoint, also those that came or changed later.
$Dialogs = [ordered]@{}
function Read-Dialogs($processes) {
  foreach ($process in $processes) {
    foreach ($dialog in @(Get-Dialogs $process.id)) {
      if (-not $dialog) { continue }
      $key = "$($dialog.window)"
      $isNew = -not $Dialogs.Contains($key)
      if ($isNew) { $Dialogs[$key] = New-Object Collections.ArrayList }
      foreach ($word in @($dialog.title) + @($dialog.words)) { if ($word -and -not $Dialogs[$key].Contains($word)) { [void]$Dialogs[$key].Add($word); $isNew = $true } }
      if ($isNew) { Say @{ kind = 'dialog'; window = $key; words = @($Dialogs[$key]); isRead = (@($dialog.words | Where-Object { $_ }).Count -gt 0) } }
      $dialog
    }
  }
}

function Invoke-DoubleClick {
  $before = @(Get-Programs 'POWERPNT')
  if (-not (Test-Free $before)) { return }
  Test-Copy 'before it was opened'
  Open-Entry 'powerpoint' 'a PowerPoint that the double-click started'
  Open-Entry 'deck' $spec.deck
  Doing 'what comes up after the double-click'
  Open-LikeDoubleClick $spec.deck
  $until = (Get-Moment) + 90000
  $seen = $null
  $app = $null
  while (-not $seen -and (Get-Moment) -lt $until) {
    Wait-Moment 500
    $now = @(Get-Programs 'POWERPNT')
    if (@(Read-Dialogs $now).Count -gt 0) { $seen = 'dialog'; break }
    try {
      $app = Get-RunningPowerPoint $spec.deck
      if ($app -and (Find-Deck $app)) { $seen = 'deck' }
    } catch { $app = $null }
  }
  $new = @(Get-Programs 'POWERPNT' | Where-Object { -not (Test-In $_ $before) })
  # The double-click started it when it is the only one that came, and nobody else's was there before.
  if ($before.Count -eq 0 -and $new.Count -eq 1 -and $new[0].start) { [void]$Mine.Add($new[0]); Say-Own $new[0] }
  # It can still end, show a dialog or change the words of one.
  $until = (Get-Moment) + 3000
  while ((Get-Moment) -lt $until) { Wait-Moment 250; $open = @(Read-Dialogs @(Get-Programs 'POWERPNT')) }
  $process = @(Get-Programs 'POWERPNT' | Where-Object { Test-In $_ $Mine })
  if ($process.Count -ne 1) { Fault $(if ($seen) { 'PowerPoint came up, and has ended by itself or is joined by another one' } else { "No PowerPoint came up that is shown to be the double-click's" }); return }
  $process = $process[0]
  Shut-Entry 'powerpoint'
  if (-not $seen) { Fault 'PowerPoint showed neither the deck nor a dialog' }
  # To close such a dialog is what Cancel does, and loses nothing. One that gave no words stays.
  foreach ($round in 1..5) {
    $open = @(Read-Dialogs @($process))
    if ($open.Count -eq 0) { break }
    if (@($open | Where-Object { @($_.words | Where-Object { $_ }).Count -eq 0 }).Count -gt 0) { Fault 'A dialog stays open, because its words can''t be read'; return }
    foreach ($dialog in $open) { Close-Dialog $dialog.window }
    Wait-Moment 1000
  }
  if ($open.Count -gt 0) { Fault 'A dialog stays open, because it didn''t close'; return }
  Doing 'which decks are open' 60
  $app = Get-RunningPowerPoint $spec.deck
  if (-not $app) {
    if (Test-Gone $process (Get-Programs 'POWERPNT')) { Say @{ kind = 'gone'; id = $process.id; start = $process.start }; Shut-Entry 'deck'; return }
    # An empty one isn't in the list of running programs. Windows gives it to whoever asks for a PowerPoint.
    $app = New-PowerPoint
  }
  $behind = Confirm-PowerPoint $app @($process)
  try {
    $deck = Find-Deck $app
    if ($deck) {
      Test-Copy 'after it was opened'
      Say @{ kind = 'slides'; count = (Read-Count $deck.Slides.Count 'The deck') }
      Say @{ kind = 'done' }
    } elseif ($seen -eq 'deck') { Fault 'The deck came up, and is gone again' }
    if ((Read-Count $app.ProtectedViewWindows.Count 'PowerPoint') -ne 0) { Fault 'Something is open in Protected View' }
  } finally {
    $deck = $null
    Close-All $app $behind
  }
}

function Invoke-Look {
  foreach ($name in 'POWERPNT', 'EXCEL') {
    foreach ($process in @(Get-Programs $name)) { Say @{ kind = 'process'; id = $process.id; start = [string] $process.start; name = $name } }
  }
  if (-not $spec.settings) { Say @{ kind = 'done' }; return }
  Say @{ kind = 'folder'; text = (Get-RealFolder $spec.settings) }
  $settings = @(Get-OfficeSettings)
  foreach ($one in $settings) {
    if ($one.key -match '\\Trusted Locations\\[^\\]+$' -and $one.name -eq 'Path') {
      $real = $null
      try { $real = Get-RealFolder ([Environment]::ExpandEnvironmentVariables([string] $one.value)) } catch { }
      Say @{ kind = 'trusted'; key = $one.key; text = $real }
    } elseif ($one.key -match '\\Trusted Locations\\[^\\]+$' -and $one.name -eq '') { Say @{ kind = 'location'; key = $one.key } }
    elseif ($one.name -eq 'VBAWarnings') { Say @{ kind = 'warnings'; key = $one.key; text = (Write-Setting $one.value) } }
  }
  Say @{ kind = 'done' }
}
function Write-Setting($value) { if ($value -is [int]) { "$value" } else { 'unknown' } }

try {
  Doing 'what has ended' 120
  Wait-Earlier
  Doing 'what is running' 60
  switch ($spec.job) {
    'look' { Invoke-Look }
    'program' { Invoke-Program }
    'double-click' { Invoke-DoubleClick }
    default { throw "Nobody knows the job $($spec.job)" }
  }
} catch { Fault (Get-Why $_) }
Clear-References
Say @{ kind = 'end' }
