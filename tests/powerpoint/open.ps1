<#
Opens decks in PowerPoint and writes what it sees. `open.ts` starts it, and judges what it wrote.

  open.ps1 -Job job.json -From N    does the steps from N on, each in its own folder, with `result.json` at the end of each
  open.ps1 -Job job.json -Clean N   closes what a step left behind that hung or broke off, and writes `clean.json`

What it may close:
- A program is its own only when it can show that. `record.json` of the step has its number and its start, so a later run knows it again.
- A deck or a workbook is closed only in such a program, by its whole path or name, and only while it has no change.
- A program is ended only right after it said that nothing is open in it. No answer is never taken for "nothing".
What stays is in the record, with the reason.
#>
param([Parameter(Mandatory = $true)][string]$Job, [int]$From = 0, [int]$Clean = -1)
$ErrorActionPreference = 'Stop'
$spec = [IO.File]::ReadAllText($Job) | ConvertFrom-Json
$dir = Split-Path -Parent $Job

# A call to a PowerPoint that hangs never returns. This thread ends the script then, or when `open.ts` asks for it.
Add-Type -TypeDefinition @'
using System;
using System.Diagnostics;
using System.IO;
using System.Threading;
namespace OfficeCheck {
  public static class Watch {
    static long until = long.MaxValue;
    public static void Start(string stop) {
      var thread = new Thread(() => {
        while (true) {
          Thread.Sleep(100);
          if (DateTime.UtcNow.Ticks > Interlocked.Read(ref until) || (stop != "" && File.Exists(stop))) { Process.GetCurrentProcess().Kill(); }
        }
      });
      thread.IsBackground = true; thread.Start();
    }
    public static void Limit(double seconds) { Interlocked.Exchange(ref until, DateTime.UtcNow.AddSeconds(seconds).Ticks); }
  }
}
'@
[OfficeCheck.Watch]::Limit($spec.pace.step)
# A clean-up after "stop" has to run to its end.
[OfficeCheck.Watch]::Start($(if ($Clean -ge 0) { '' } else { $spec.stop }))

. $spec.office
foreach ($name in 'Get-Programs', 'Stop-Program', 'Get-WindowOwner', 'New-PowerPoint', 'Get-RunningPowerPoint', 'Get-RunningExcel', 'Start-ByDoubleClick', 'Get-Windows', 'Close-Dialog', 'Read-Words', 'Get-LongPath', 'Get-Settings', 'Get-SettingKeys') {
  if (-not (Get-Command $name -CommandType Function -ErrorAction SilentlyContinue)) { throw "$($spec.office) has no $name" }
}

function Write-Json([string]$path, $value) {
  $new = "$path.new"
  [IO.File]::WriteAllText($new, (ConvertTo-Json $value -Depth 12), (New-Object Text.UTF8Encoding $false))
  if (Test-Path -LiteralPath $path) { [IO.File]::Replace($new, $path, [NullString]::Value) } else { [IO.File]::Move($new, $path) }
}
function Get-Reason($record) { $record.Exception.GetBaseException().Message.Trim() }
function Get-Code($record) { '{0:X8}' -f $record.Exception.GetBaseException().HResult }
function Wait-Moment([double]$seconds) { Start-Sleep -Milliseconds ([int]($seconds * 1000)) }

# COM gives nothing where a question fails, and PowerShell counts nothing as 0.
function Assert-Known($value, [string]$what) { if ($null -eq $value) { throw "it didn't say $what" } }
function Get-Count($list, [string]$what) {
  Assert-Known $list $what
  $count = $list.Count
  Assert-Known $count $what
  if ($count -isnot [int]) { throw "it didn't say $what" }
  $count
}
function Test-SamePath([string]$a, [string]$b) { [string]::Equals((Get-LongPath $a), (Get-LongPath $b), [StringComparison]::OrdinalIgnoreCase) }

# --- What a step started -------------------------------------------------------------------------------------------

# The object of Office behind each program of this run.
$script:live = @{}
$script:record = $null
$script:step = $null

function Save-Record { Write-Json (Join-Path $script:step.folder 'record.json') $script:record }
# `pending` is set while "Edit Data" may have opened a workbook that isn't in `books` yet.
function New-Record { @{ token = [string]$script:step.token; before = $null; programs = @(); books = @(); pending = $false; deck = 'none'; why = ''; dialogs = @(); others = @() } }

# The programs of earlier steps that had to stay open, so that the decks after them can go on in there.
$owned = Join-Path $dir 'own.json'
function Get-Owned { if (Test-Path -LiteralPath $owned) { @([IO.File]::ReadAllText($owned) | ConvertFrom-Json | ForEach-Object { $_ }) } }
function Save-Owned {
  $all = @(Get-Owned | Where-Object { $one = $_; -not @($script:record.programs | Where-Object { $_.id -eq $one.id -and $_.started -eq $one.started }) })
  Write-Json $owned @($all + $script:record.programs)
}

function Get-Key($program) { "$($program.kind):$($program.id):$($program.started)" }
function Find-Program($program) { Get-Programs | Where-Object { (Get-Key $_) -eq (Get-Key $program) } }
function Add-Program($program) {
  $mine = @($script:record.programs | Where-Object { (Get-Key $_) -eq (Get-Key $program) })
  if ($mine.Count -gt 0) { return $mine[0] }
  $new = @{ kind = $program.kind; id = $program.id; started = $program.started; state = 'open'; why = '' }
  $script:record.programs += $new
  Save-Record
  Save-Owned
  $new
}
function Test-Owned($program) { @(@(Get-Owned) + $script:record.programs | Where-Object { $_ -and (Get-Key $_) -eq (Get-Key $program) }).Count -gt 0 }

# Windows starts PowerPoint for a double-click with the path of the deck, and no other PowerPoint ever has this one.
function Test-StartedFor($program, [string]$path) {
  if (-not $program.started) { return $false }
  foreach ($word in [regex]::Matches($program.command, '"([^"]*)"|(\S+)')) { if (Test-SamePath ($word.Groups[1].Value + $word.Groups[2].Value) $path) { return $true } }
  $false
}

# The PowerPoint that this object belongs to. PowerPoint runs only once, so without an answer the only one is meant.
function Find-Behind($app, [string]$kind) {
  $handle = if ($kind -eq 'Excel') { $app.Hwnd } else { $app.HWND }
  $all = @(Get-Programs | Where-Object { $_.kind -eq $kind })
  if ($handle) { $id = Get-WindowOwner $handle; return $all | Where-Object { $_.id -eq $id } }
  if ($kind -eq 'PowerPoint' -and $all.Count -eq 1) { return $all[0] }
}

function Get-App($program) {
  $key = Get-Key $program
  if ($script:live[$key]) { return $script:live[$key] }
  if ($program.kind -eq 'Excel') { $app = Get-RunningExcel $program.id } else { $app = Get-RunningPowerPoint }
  Assert-Known $app 'anything'
  $behind = Find-Behind $app $program.kind
  if (-not $behind -or (Get-Key $behind) -ne $key) { throw 'another program answered in its place' }
  $script:live[$key] = $app
  $app
}

# --- Closing -------------------------------------------------------------------------------------------------------

# What is open in a program. The last question is how many there are, because it may be ended right after that.
function Get-Open($program) {
  $app = Get-App $program
  if ($program.kind -eq 'Excel') { $list = $app.Workbooks } else { $list = $app.Presentations }
  $names = @()
  $count = Get-Count $list 'what is open'
  for ($i = 1; $i -le $count; $i++) { $name = $list.Item($i).FullName; Assert-Known $name 'the name of what is open'; $names += [string]$name }
  $protected = Get-Count $app.ProtectedViewWindows 'what is open in Protected View'
  if ($protected -gt 0) { $names += "$protected in Protected View" }
  if ((Get-Count $list 'what is open') -ne $count) { throw 'it opened or closed something meanwhile' }
  $names
}

# The only place that ends a program.
function Close-Program($program) {
  $program.state = 'unknown'
  foreach ($try in 1..4) {
    try {
      $process = Find-Program $program
      if (-not $process) { $program.state = 'ended'; $program.why = ''; return }
      $open = @(Get-Open $program)
      if ($open.Count -gt 0) { $program.state = 'kept'; $program.why = "still open in it: $($open -join ', ')"; return }
      Stop-Program $process
      foreach ($wait in 1..50) {
        if (-not (Find-Program $program)) { $program.state = 'ended'; $program.why = ''; return }
        Wait-Moment 0.2
      }
      $program.why = 'it was told to end and still runs'
      return
    } catch { $program.why = Get-Reason $_ }
    Wait-Moment $spec.pace.again
  }
}

function Close-Books {
  foreach ($book in @($script:record.books | Where-Object { $_.state -notin 'closed', 'foreign', 'ended', 'gone' })) {
    try {
      $program = @($script:record.programs | Where-Object { $_.kind -eq 'Excel' -and $_.id -eq $book.id -and $_.started -eq $book.started })[0]
      if (-not (Find-Program $program)) {
        if ($book.state -eq 'closing') { $book.state = 'closed' } else { $book.state = 'ended'; $book.why = 'its Excel ended before this check closed it' }
        continue
      }
      $list = (Get-App $program).Workbooks
      $mine = @()
      for ($i = Get-Count $list 'its workbooks'; $i -ge 1; $i--) { $one = $list.Item($i); Assert-Known $one.FullName 'the name of a workbook'; if ($one.FullName -eq $book.name) { $mine += $one } }
      if ($mine.Count -eq 0) {
        if ($book.state -eq 'closing') { $book.state = 'closed' } else { $book.state = 'gone'; $book.why = 'it was gone before this check closed it' }
        continue
      }
      if ($mine.Count -gt 1) { throw 'two workbooks have this name' }
      $saved = $mine[0].Saved
      Assert-Known $saved 'whether the workbook changed'
      if (-not $saved) { $book.state = 'changed'; $book.why = 'it has a change that nobody saved'; continue }
      # When this breaks off, the clean-up has to know that this check closed it, and nobody else.
      $book.state = 'closing'
      Save-Record
      [void]$mine[0].Close()
      $book.state = 'closed'
      $book.why = ''
    } catch { $book.state = 'unknown'; $book.why = Get-Reason $_ }
  }
}

# Closes the deck of this step in this PowerPoint. Other decks stay, also one whose name only begins with the same letters.
function Close-Deck($program) {
  $list = (Get-App $program).Presentations
  $mine = @()
  for ($i = Get-Count $list 'its decks'; $i -ge 1; $i--) { $one = $list.Item($i); Assert-Known $one.FullName 'the path of a deck'; if (Test-SamePath $one.FullName $script:step.path) { $mine += $one } }
  if ($mine.Count -eq 0 -and $script:record.deck -eq 'open') { $script:record.deck = 'gone'; $script:record.why = 'it was gone before this check closed it'; return }
  foreach ($one in $mine) {
    $saved = $one.Saved
    Assert-Known $saved 'whether the deck changed'
    if ($saved -ne -1) { $script:record.deck = 'changed'; $script:record.why = 'it has a change that nobody saved'; return }
    $script:record.deck = 'closing'
    Save-Record
    [void]$one.Close()
  }
  $script:record.deck = 'closed'
  $script:record.why = ''
}

# A dialog by its kind, or because the window behind it waits for it. Before PowerPoint has its own window, each other one with a title is one.
function Test-Dialog($window, [bool]$framed) {
  if ($window.kind -in 'PPTFrameClass', 'XLMAIN', 'MsoSplash') { return $false }
  $window.kind -in '#32770', 'NUIDialog' -or ($window.kind -eq 'NetUIHWND' -and "$($window.title)" -ne '') -or $window.kind -like 'bosa_sdm*' -or $window.ownerWaits -or (-not $framed -and "$($window.title)" -ne '')
}
# Notes each dialog before it reads the words, so that one that can't be read is reported too.
function Find-Dialogs($program) {
  $all = @(Get-Windows $program.id)
  $framed = @($all | Where-Object { $_.kind -eq 'PPTFrameClass' }).Count -gt 0
  foreach ($window in @($all | Where-Object { Test-Dialog $_ $framed })) {
    $seen = @($script:record.dialogs | Where-Object { $_.handle -eq "$($window.handle)" })
    if ($seen.Count -gt 0) { $seen[0]; continue }
    $dialog = @{ handle = "$($window.handle)"; title = [string]$window.title; words = @(); why = '' }
    $script:record.dialogs += $dialog
    Save-Record
    # A window can be there a moment before its words.
    foreach ($try in 1..5) {
      try { $dialog.words = @(Read-Words $window.handle | ForEach-Object { [string]$_ }); $dialog.why = '' } catch { $dialog.why = Get-Reason $_ }
      if ($dialog.words.Count -gt 0) { break }
      Wait-Moment ($spec.pace.again / 4)
    }
    Save-Record
    $dialog
  }
}
# A dialog keeps PowerPoint from answering. Closing it is the same as "Cancel", and the next one can follow.
function Close-Dialogs($program) {
  foreach ($round in 1..10) {
    $open = @(Find-Dialogs $program)
    if ($open.Count -eq 0) { return }
    foreach ($dialog in $open) { Close-Dialog ([long]$dialog.handle) }
    Wait-Moment ($spec.pace.again / 2)
  }
}

# Every way out of a step ends here, also when it broke off and another PowerShell does this for it.
function Close-Step {
  $record = $script:record
  foreach ($program in @($record.programs | Where-Object { $_.kind -eq 'PowerPoint' })) { try { if (Find-Program $program) { Close-Dialogs $program } } catch { $program.why = Get-Reason $_ } }
  Close-Books
  Save-Record
  # A workbook that is gone together with its Excel can't be lost any more.
  $stays = @($record.books | Where-Object { $_.state -notin 'closed', 'ended' })
  $powerpoints = @($record.programs | Where-Object { $_.kind -eq 'PowerPoint' })
  if ($record.pending) { $record.deck = 'kept'; $record.why = 'nothing shows whether "Edit Data" opened a workbook, which would close with it' }
  elseif ($stays.Count -gt 0) { $record.deck = 'kept'; $record.why = 'the workbook of a chart stays open, and would close with it' }
  else {
    foreach ($program in $powerpoints) {
      try {
        if (Find-Program $program) { Close-Deck $program }
        elseif ($record.deck -eq 'open') { $record.deck = 'ended'; $record.why = 'PowerPoint ended before this check closed it' }
        else { $record.deck = 'closed' }
      }
      catch { $record.deck = 'unknown'; $record.why = Get-Reason $_ }
    }
  }
  Save-Record
  foreach ($kind in 'Excel', 'PowerPoint') { foreach ($program in @($record.programs | Where-Object { $_.kind -eq $kind })) { Close-Program $program; Save-Record } }
  # Whatever came up since the step began and isn't shown to be this check's.
  try {
    if ($null -eq $record.before) { throw 'the list from before the step is missing' }
    foreach ($one in @(Get-Programs)) {
      if ((Get-Key $one) -in $record.before -or (Test-Owned $one) -or @($record.others | Where-Object { (Get-Key $_) -eq (Get-Key $one) }).Count -gt 0) { continue }
      $record.others += @{ kind = $one.kind; id = $one.id; started = $one.started; maybe = $false }
    }
    $still = @(Get-Programs | ForEach-Object { Get-Key $_ })
    $record.others = @($record.others | Where-Object { (Get-Key $_) -in $still })
  } catch { if (-not $record.why) { $record.why = "Windows didn't say what else runs: $(Get-Reason $_)" }; $record.blind = $true }
  Save-Record
  Save-Owned
}

# --- Opening ------------------------------------------------------------------------------------------------------

# Why no deck can be opened now, or nothing. A PowerPoint of an earlier step that still answers can take the next deck.
function Get-Hindrance {
  foreach ($one in @(Get-Programs | Where-Object { $_.kind -eq 'PowerPoint' })) {
    $known = @(Get-Owned | Where-Object { (Get-Key $_) -eq (Get-Key $one) })
    if ($known.Count -eq 0) { return "PowerPoint (process $($one.id)) is open, and this check didn't start it" }
    if ($known[0].state -ne 'kept') { return "PowerPoint (process $($one.id)) of an earlier deck doesn't answer" }
  }
}

function Assert-SameBytes {
  $hash = (Get-FileHash -LiteralPath $script:step.path -Algorithm SHA256).Hash
  if ($hash -ne $script:step.sha256) { throw 'the copy of the deck changed before PowerPoint opened it' }
}

function Get-ChartShapes($shapes) {
  for ($i = 1; $i -le (Get-Count $shapes 'its shapes'); $i++) {
    $shape = $shapes.Item($i)
    if ($shape.HasChart -eq -1) { $shape }
    elseif ($shape.Type -eq 6) { Get-ChartShapes $shape.GroupItems }
  }
}

# One value with its kind in front, because JSON of PowerShell loses the difference between a number, a word and nothing.
function Format-Value($value) {
  if ($null -eq $value -or $value -is [DBNull]) { '-' }
  elseif ($value -is [bool]) { "b:$value" }
  elseif ($value -is [int]) { if ($value -lt -2146820000) { "e:$value" } else { "n:$value" } }
  elseif ($value -is [string]) { "t:$value" }
  else { 'n:' + ([double]$value).ToString('G17', [Globalization.CultureInfo]::InvariantCulture) }
}
function Format-Values($values) { @(foreach ($value in $values) { Format-Value $value }) }

# PowerPoint's own numbers come last: asking for them before "Edit Data" can end it.
function Read-Chart($chart, $wanted, $seen) {
  $before = @(Get-Programs | ForEach-Object { Get-Key $_ })
  $program = $null
  # The deck stays open until the workbook is known, because closing a deck closes the workbooks of its charts.
  $old = Get-OpenBooks
  $script:record.pending = $true
  Save-Record
  try {
    try { [void]$chart.ChartData.Activate() }
    catch {
      $seen.code = Get-Code $_; $seen.why = Get-Reason $_
      # It failed, and can have opened something all the same.
      $new = @(Get-Programs | Where-Object { $_.kind -eq 'Excel' -and (Get-Key $_) -notin $before })
      if ($new.Count -eq 0 -and (Get-OpenBooks) -eq $old) { $script:record.pending = $false; Save-Record }
      return
    }
    $book = $chart.ChartData.Workbook
    Assert-Known $book 'which workbook it opened'
    $excel = $book.Application
    Assert-Known $excel 'which Excel has the workbook'
    $program = Find-Behind $excel 'Excel'
    $name = $book.FullName
    Assert-Known $name 'the name of the workbook'
  } finally {
    # Without an answer about the workbook, an Excel that is new may be the one behind it, and nothing shows that.
    if (-not $program) { foreach ($one in @(Get-Programs | Where-Object { $_.kind -eq 'Excel' -and (Get-Key $_) -notin $before })) { $script:record.others += @{ kind = 'Excel'; id = $one.id; started = $one.started; maybe = $true } } }
  }
  if (-not $program) { $script:record.books += @{ id = 0; started = ''; name = $name; state = 'foreign'; why = 'nothing shows in which Excel it is open' } }
  elseif ($program.started -and ((Get-Key $program) -notin $before -or (Test-Owned $program))) {
    $mine = Add-Program $program
    $script:live[(Get-Key $mine)] = $excel
    $script:record.books += @{ id = $program.id; started = $program.started; name = $name; state = 'open'; why = '' }
  } else { $script:record.books += @{ id = $program.id; started = $program.started; name = $name; state = 'foreign'; why = "it opened in an Excel (process $($program.id)) that ran before" } }
  $script:record.pending = $false
  Save-Record
  foreach ($area in $wanted.areas) {
    $cells = @{ sheet = $area.sheet; area = $area.area; values = @(); why = '' }
    try { $cells.values = @(Format-Values $book.Worksheets.Item([string]$area.sheet).Range([string]$area.area).Value2) } catch { $cells.why = Get-Reason $_ }
    $seen.cells += $cells
  }
  $series = $chart.SeriesCollection()
  if ((Get-Count $series 'its series') -eq 0) { $seen.again = $true; Wait-Moment $spec.pace.again; $series = $chart.SeriesCollection() }
  for ($i = 1; $i -le (Get-Count $series 'its series'); $i++) {
    $one = $series.Item($i)
    $seen.series += @{ name = [string]$one.Name; values = @(Format-Values $one.Values) }
  }
  $seen.read = $true
  $excel = $book = $series = $null
  Close-Books
  Save-Record
}

# The workbooks in every Excel of this check, as one text. An Excel that doesn't answer throws.
function Get-OpenBooks { @(foreach ($one in @(Get-Programs | Where-Object { $_.kind -eq 'Excel' -and (Test-Owned $_) })) { "$(Get-Key $one): $(@(Get-Open $one) -join ', ')" }) -join '; ' }

function Invoke-Edit($result) {
  $path = $script:step.path
  $app = New-PowerPoint
  Assert-Known $app 'anything'
  $program = Find-Behind $app 'PowerPoint'
  if (-not $program) { throw "nothing shows which PowerPoint this check started, so it opened nothing" }
  if (-not (Test-Owned $program) -and ((Get-Key $program) -in $script:record.before -or $program.command -notmatch '(?i)(^|\s)[/-]automation(\s|$)')) { throw "PowerPoint (process $($program.id)) isn't shown to be the one of this check, so it opened nothing" }
  $mine = Add-Program $program
  $script:live[(Get-Key $mine)] = $app
  $old = @{ macros = $app.AutomationSecurity; alerts = $app.DisplayAlerts }
  try {
    $app.AutomationSecurity = 3
    if ($app.AutomationSecurity -ne 3) { throw "PowerPoint didn't switch the macros off" }
    $app.DisplayAlerts = 1
    Assert-SameBytes
    # To write, with its name, in a window, and without a repair.
    try { $deck = $app.Presentations.Open2007($path, 0, 0, -1, 0) } catch { $result.refused = Get-Reason $_; $result.code = Get-Code $_; return }
    Assert-Known $deck 'which deck it opened'
    Assert-Known $deck.FullName 'which deck it opened'
    if (-not (Test-SamePath $deck.FullName $path)) { throw "PowerPoint gave $($deck.FullName) in place of this deck" }
    $script:record.deck = 'open'
    Save-Record
    $result.opened = $true
    $result.slides = Get-Count $deck.Slides 'its slides'
    # Saving a PDF can take away the mark of a change, so a deck that changed already gets none.
    if ($deck.Saved -ne -1) { $result.faults += 'The deck was changed as soon as it was open, so there is no PDF of it.' }
    else { $deck.SaveAs($script:step.pdf, 32) }
    for ($s = 1; $s -le $result.slides; $s++) {
      $i = 0
      foreach ($shape in @(Get-ChartShapes $deck.Slides.Item($s).Shapes)) {
        $seen = @{ slide = $s; index = $i; read = $false; code = ''; why = ''; again = $false; cells = @(); series = @() }
        $result.charts += $seen
        $wanted = @($script:step.charts | Where-Object { $_.slide -eq $s -and $_.index -eq $i })
        $i++
        if ($wanted.Count -eq 1 -and $wanted[0].edit) { try { Read-Chart $shape.Chart $wanted[0] $seen } catch { $seen.why = Get-Reason $_ } }
      }
    }
  } finally {
    try { if ($null -ne $old.macros) { $app.AutomationSecurity = $old.macros }; if ($null -ne $old.alerts) { $app.DisplayAlerts = $old.alerts } } catch { }
  }
}

# Why a double-click could run the macros of a deck in this folder, or nothing. "Ask first" (2) is what Office does without a setting.
function Get-MacroRisk([string]$folder) {
  try {
    $roots = foreach ($top in 'HKEY_CURRENT_USER', 'HKEY_LOCAL_MACHINE') {
      "$top\Software\Microsoft\Office\16.0"; "$top\Software\Policies\Microsoft\Office\16.0"; "$top\Software\Policies\Microsoft\Cloud\Office\16.0"
      # Where an Office of 32 bits looks.
      "$top\Software\WOW6432Node\Microsoft\Office\16.0"; "$top\Software\WOW6432Node\Policies\Microsoft\Office\16.0"
    }
    foreach ($root in $roots) {
      $found = Get-Settings "$root\PowerPoint\Security"
      if ($null -ne $found -and $found.ContainsKey('VBAWarnings') -and "$($found['VBAWarnings'])" -notin '2', '4') { return "VBAWarnings is $($found['VBAWarnings']) in $root" }
      foreach ($part in 'PowerPoint', 'Common') {
        foreach ($key in @(Get-SettingKeys "$root\$part\Security\Trusted Locations")) {
          $place = Get-Settings $key
          if ($null -eq $place -or -not $place.ContainsKey('Path') -or "$($place['Path'])" -eq '') { continue }
          $trusted = [Environment]::ExpandEnvironmentVariables($place['Path'])
          if ($trusted -match '%' -or -not [IO.Path]::IsPathRooted($trusted)) { return "nobody can say where the trusted location $trusted is" }
          $trusted = (Get-LongPath $trusted).TrimEnd('\', '/') + '/'
          $here = (Get-LongPath $folder).TrimEnd('\', '/') + '/'
          $trusted = $trusted.Replace('\', '/'); $here = $here.Replace('\', '/')
          if ([string]::Equals($here, $trusted, 'OrdinalIgnoreCase') -or ("$($place['AllowSubFolders'])" -notin '', '0' -and $here.StartsWith($trusted, 'OrdinalIgnoreCase'))) { return "$($place['Path']) is a trusted location" }
        }
      }
    }
  } catch { return "the settings for macros can't be read: $(Get-Reason $_)" }
}

# Whether PowerPoint shows the deck now, and nothing else beside it.
function Test-Shown($program, $result) {
  if (-not (Find-Program $program)) { throw 'PowerPoint ended' }
  if (@(Find-Dialogs $program).Count -gt 0) { return $false }
  $frames = @(Get-Windows $program.id | Where-Object { $_.kind -eq 'PPTFrameClass' })
  if ($frames.Count -eq 0) { return $false }
  $list = (Get-App $program).Presentations
  for ($i = 1; $i -le (Get-Count $list 'its decks'); $i++) {
    $one = $list.Item($i)
    Assert-Known $one.FullName 'the path of a deck'
    if ((Test-SamePath $one.FullName $script:step.path) -and (Get-Count $one.Windows 'its windows') -gt 0) {
      $result.titles = @($frames | ForEach-Object { [string]$_.title })
      $script:record.deck = 'open'
      Save-Record
      return $true
    }
  }
  $false
}

function Invoke-Click($result) {
  $path = $script:step.path
  if ($script:step.macros) {
    $risk = Get-MacroRisk $script:step.folder
    if ($risk) { $result.skipped = "a double-click could run its macros: $risk"; return }
  }
  Assert-SameBytes
  $program = @(Get-Owned | Where-Object { $_.kind -eq 'PowerPoint' -and (Get-Key $_) -in $script:record.before })[0]
  if ($program) { $program = Add-Program $program }
  Start-ByDoubleClick $path
  $until = [DateTime]::UtcNow.AddSeconds($spec.pace.open)
  $why = 'no PowerPoint came up for it'
  while ([DateTime]::UtcNow -lt $until) {
    Wait-Moment $spec.pace.poll
    if (-not $program) {
      $new = @(Get-Programs | Where-Object { $_.kind -eq 'PowerPoint' -and (Get-Key $_) -notin $script:record.before -and (Test-StartedFor $_ $path) })
      if ($new.Count -eq 0) { continue }
      $program = Add-Program $new[0]
    }
    try { $shown = Test-Shown $program $result } catch { $why = Get-Reason $_; if ($why -eq 'PowerPoint ended') { break }; continue }
    if ($script:record.dialogs.Count -gt 0) { return }
    if (-not $shown) { $why = 'PowerPoint came up without this deck'; continue }
    # PowerPoint can show a deck and end a moment later.
    Wait-Moment $spec.pace.look
    try { if (Test-Shown $program $result) { $result.opened = $true; return } } catch { $result.faults += "PowerPoint showed the deck, and then: $(Get-Reason $_)"; return }
    if ($script:record.dialogs.Count -eq 0) { $result.faults += 'PowerPoint showed the deck, and a moment later it was gone.' }
    return
  }
  $result.faults += "The deck didn't open within $($spec.pace.open) seconds: $why."
}

# --- The steps ----------------------------------------------------------------------------------------------------

# Two of these at once could close the same things, so a clean-up first ends the one that it follows.
$worker = Join-Path $dir 'worker.json'
function Get-Started($process) { $process.StartTime.ToUniversalTime().Ticks }
if (Test-Path -LiteralPath $worker) {
  $last = [IO.File]::ReadAllText($worker) | ConvertFrom-Json
  $process = Get-Process -Id $last.id -ErrorAction SilentlyContinue
  # Linux works the start out anew each time, a few milliseconds apart.
  if ($process -and $process.Id -ne $PID -and [Math]::Abs((Get-Started $process) - [long]$last.started) -lt [TimeSpan]::TicksPerSecond) {
    Stop-Process -InputObject $process -Force
    if (-not $process.WaitForExit(20000)) { throw "the PowerShell before this one (process $($last.id)) doesn't end" }
  }
}
Write-Json $worker @{ id = $PID; started = "$(Get-Started (Get-Process -Id $PID))" }

if ($Clean -ge 0) {
  [OfficeCheck.Watch]::Limit($spec.pace.clean)
  $script:step = $spec.steps[$Clean]
  $script:record = New-Record
  $file = Join-Path $script:step.folder 'record.json'
  if (Test-Path -LiteralPath $file) {
    $old = [IO.File]::ReadAllText($file) | ConvertFrom-Json
    foreach ($name in 'deck', 'why', 'pending') { $script:record[$name] = $old.$name }
    if ($null -ne $old.before) { $script:record.before = @($old.before) }
    foreach ($name in 'programs', 'books', 'dialogs', 'others') {
      $script:record[$name] = @(foreach ($one in $old.$name) { $row = @{}; foreach ($field in $one.PSObject.Properties) { $row[$field.Name] = $field.Value }; $row })
    }
  }
  # A double-click may have started it after the record was written for the last time.
  if ($null -ne $script:record.before -and $script:step.mode -eq 'click') {
    try { foreach ($one in @(Get-Programs | Where-Object { $_.kind -eq 'PowerPoint' -and (Get-Key $_) -notin $script:record.before -and (Test-StartedFor $_ $script:step.path) })) { [void](Add-Program $one) } } catch { }
  }
  Close-Step
  Write-Json (Join-Path $script:step.folder 'clean.json') @{ token = $script:step.token }
  exit 0
}

if ($From -eq 0) {
  $open = @(Get-Programs | ForEach-Object { "$($_.kind) (process $($_.id))" })
  Write-Json (Join-Path $dir 'start.json') @{ open = $open }
  if ($open.Count -gt 0) { exit 0 }
}
for ($n = $From; $n -lt @($spec.steps).Count; $n++) {
  [OfficeCheck.Watch]::Limit($spec.pace.step)
  $script:step = @($spec.steps)[$n]
  $script:live = @{}
  $script:record = New-Record
  $result = @{ token = [string]$script:step.token; opened = $false; slides = 0; refused = ''; code = ''; skipped = ''; faults = @(); charts = @(); titles = @() }
  Save-Record
  try {
    $script:record.before = @(Get-Programs | ForEach-Object { Get-Key $_ })
    Save-Record
    $hindrance = Get-Hindrance
    if ($hindrance) { $result.skipped = $hindrance }
    elseif ($script:step.mode -eq 'edit') { Invoke-Edit $result }
    else { Invoke-Click $result }
  } catch { $result.faults += "$(Get-Reason $_) (line $($_.InvocationInfo.ScriptLineNumber))" }
  # What the step saw is kept, even when closing hangs.
  Write-Json (Join-Path $script:step.folder 'seen.json') $result
  [OfficeCheck.Watch]::Limit($spec.pace.clean)
  Close-Step
  $script:live = @{}
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  Write-Json (Join-Path $script:step.folder 'done.json') @{ token = $script:step.token }
}
