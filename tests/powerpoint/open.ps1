<#
Opens decks in PowerPoint, one after the other and as a double-click does, and writes what it sees to answer.jsonl beside the job.
open.ts starts it.

It closes no program, deck, workbook or dialog, and deletes no file. So it never has to know what is its own. Everything stays open for the
person who started it.

Each line of the answer has the path of its deck, or nothing when it is about the computer. open.ts knows what each kind means.
#>
param(
  [Parameter(Mandatory = $true)] [string] $Job,
  # The folder with office.ps1, which holds everything that touches Windows and Office. Tests give another one.
  [Parameter(Mandatory = $true)] [string] $Office
)
$ErrorActionPreference = 'Stop'
$spec = [IO.File]::ReadAllText($Job) | ConvertFrom-Json
$answer = $spec.answer

Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Threading;
namespace OfficeBlood {
  /// A call to a PowerPoint that hangs never comes back. So another thread looks at the clock, and ends this script and nothing else.
  public static class Watch {
    static readonly object turn = new object();
    static Timer timer;
    static string late;
    static string file;
    public static void Start(string answer) { file = answer; timer = new Timer(End, null, Timeout.Infinite, Timeout.Infinite); }
    public static void Next(string line, int seconds) { lock (turn) { late = line; timer.Change(seconds * 1000, Timeout.Infinite); } }
    public static void Write(string line) { lock (turn) { File.AppendAllText(file, line + "\n"); } }
    static void End(object state) { lock (turn) { File.AppendAllText(file, late + "\n"); Environment.Exit(0); } }
  }
}
'@
[OfficeBlood.Watch]::Start($answer)
$Now = $null
function Write-Line([hashtable] $line) { $line.deck = $Now; ConvertTo-Json $line -Compress -Depth 9 }
function Say([hashtable] $line) { [OfficeBlood.Watch]::Write((Write-Line $line)) }
function Fault([string] $text) { Say @{ kind = 'fault'; text = $text } }
# Says what is asked next, and how long it may take.
function Doing([string] $what) { [OfficeBlood.Watch]::Next((Write-Line @{ kind = 'late'; text = $what }), $spec.limit) }
function Get-Cause($record) { $record.Exception.GetBaseException() }
function Get-Why($record) {
  $cause = Get-Cause $record
  '0x{0:X8} {1}' -f $cause.HResult, ($cause.Message -replace '\s+', ' ').Trim()
}

# ---- What the other file has to have. A test that lacks one of these must never get the real one in its place.
$source = Join-Path $Office 'office.ps1'
Doing 'to load office.ps1'
. $source
foreach ($name in 'Get-Moment', 'Wait-Moment', 'Get-ProcessList', 'Get-RunningPowerPoint', 'Get-Showing', 'Get-Dialogs', 'Get-Messages', 'Open-LikeDoubleClick', 'Get-OfficeSettings', 'Get-RealFolder', 'Get-FreeMemory') {
  $found = Get-Command $name -CommandType Function -ErrorAction SilentlyContinue
  if (-not $found -or -not $found.ScriptBlock.File) { throw "$source has no $name" }
}

# ---- Answers of Office. PowerShell gives $null and no error for a property that fails, and 0 for $null.Count. So everything that Office is
# asked goes through Ask, where a failure stays one, and each answer has to be what it should be.
function Ask($object, [string] $name) {
  if ($null -eq $object) { throw "nothing is there to ask for $name" }
  $property = $object.PSObject.Properties[$name]
  if (-not $property) { throw "there is no $name to ask for" }
  # The comma keeps a list in one piece, and .Value would lose the failure again.
  , $property.get_Value()
}
function Ask-List($object, [string] $name, [string] $what) {
  $list = Ask $object $name
  if ($null -eq $list) { throw "$what gave no $name" }
  , $list
}
function Read-Count($value, [string] $what) {
  if ($value -isnot [int] -and $value -isnot [long]) { throw "$what gave no number" }
  [int] $value
}
function Ask-Count($object, [string] $name, [string] $what) { Read-Count (Ask (Ask-List $object $name $what) 'Count') $what }
function Read-Truth($value, [string] $what) {
  if ($value -is [bool]) { return $value }
  if ($value -is [int] -and $value -in 0, -1) { return $value -eq -1 }
  throw "$what gave neither yes nor no"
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

function Get-Programs([string[]] $names) {
  $all = @(Get-ProcessList)
  if (@($all | Where-Object { $_.id -eq $PID }).Count -ne 1) { throw 'Windows gave no list of processes' }
  @($all | Where-Object { $_.name -in $names })
}

# ---- A deck
# The open deck with exactly this path and the ID of its PowerPoint, or nothing. PowerPoint doesn't say its ID, so the title of the window does.
function Find-Deck([string] $path) {
  $app = Get-RunningPowerPoint $path
  if (-not $app) { return }
  $all = Ask-List $app 'Presentations' 'PowerPoint'
  $count = Read-Count (Ask $all 'Count') 'PowerPoint'
  for ($i = 1; $i -le $count; $i++) {
    $deck = $all.Item($i)
    if ([string]::Equals((Read-Text (Ask $deck 'FullName') 'A deck'), $path, [StringComparison]::OrdinalIgnoreCase)) {
      $window = (Ask-List $deck 'Windows' 'A deck').Item(1)
      $processes = @(Get-Showing (Read-Text (Ask $window 'Caption') 'A window'))
      if ($processes.Count -ne 1) { throw "$($processes.Count) programs show a window with the title of this deck" }
      return @{ deck = $deck; process = $processes[0]; version = "$(Ask $app 'Version').$(Ask $app 'Build')" }
    }
  }
}

# The words of every dialog over any PowerPoint. Each window is said again when it has other words, and $true says that one is there.
$Dialogs = @{}
function Read-Dialogs {
  $isThere = $false
  foreach ($process in Get-Programs 'POWERPNT') {
    foreach ($dialog in @(Get-Dialogs $process.id)) {
      if (-not $dialog) { continue }
      $isThere = $true
      $words = @($dialog.words | Where-Object { $_ })
      $key = "$($process.id)-$($dialog.window)"
      $text = @($dialog.title) + $words -join "`n"
      if ($Dialogs[$key] -ceq $text) { continue }
      $Dialogs[$key] = $text
      Say @{ kind = 'dialog'; process = $process.id; title = [string] $dialog.title; words = $words }
    }
  }
  $isThere
}

# What PowerPoint says in a window in place of a deck. It says "Opening" there too, so the same words have to stand for 20 seconds. Each
# window is said once, and $true says that there is a new one. PowerPoint still answers then.
$Messages = @{}
function Read-Messages {
  $isNew = $false
  foreach ($process in Get-Programs 'POWERPNT') {
    foreach ($message in @(Get-Messages $process.id)) {
      if (-not $message) { continue }
      $key = "$($process.id)-$($message.window)"
      $text = $message.words -join "`n"
      $known = $Messages[$key]
      if (-not $known -or $known.text -cne $text) { $Messages[$key] = @{ text = $text; since = (Get-Moment); isSaid = $false } }
      elseif (-not $known.isSaid -and (Get-Moment) - $known.since -ge 20000) {
        $known.isSaid = $true
        $isNew = $true
        Say @{ kind = 'dialog'; process = $process.id; title = [string] $message.title; words = @($message.words) }
      }
    }
  }
  $isNew
}

# Opens a deck, and waits until PowerPoint shows it, a dialog, or a message in its place.
function Open-Deck([string] $path) {
  Doing 'what comes up after the double-click'
  Open-LikeDoubleClick $path
  $until = (Get-Moment) + 90000
  $found = $null
  $isBlocked = $false
  $isRefused = $false
  $why = $null
  while (-not $found -and -not $isBlocked -and -not $isRefused -and (Get-Moment) -lt $until) {
    Wait-Moment 500
    # A dialog comes first, because PowerPoint may not answer while one is open.
    $isBlocked = Read-Dialogs
    if ($isBlocked) { break }
    try { $found = Find-Deck $path } catch { $why = Get-Why $_ }
    if (-not $found) { $isRefused = Read-Messages }
  }
  # Another dialog can still come, or its words can change.
  $until = (Get-Moment) + 2000
  while ((Get-Moment) -lt $until) { Wait-Moment 500; $isBlocked = (Read-Dialogs) -or $isBlocked }
  if (-not $found -and -not $isBlocked -and -not $isRefused) { Fault "PowerPoint showed neither the deck nor a dialog$(if ($why) { ": $why" })" }
  @{ found = $found; isBlocked = $isBlocked; isRefused = $isRefused }
}

# Each picture comes under a name that nobody knows, and then gets its own one. Windows refuses that when a file has the name already, so a
# file that somebody puts there at any moment stays.
function Save-Pictures($slides, [int] $count, [string] $folder) {
  for ($i = 1; $i -le $count; $i++) {
    $name = 'slide-{0:00}.png' -f $i
    Doing "a picture of slide $i"
    try {
      $new = Join-Path $folder "$([guid]::NewGuid().ToString('N')).png"
      $slides.Item($i).Export($new, 'PNG')
      [IO.File]::Move($new, (Join-Path $folder $name))
      Say @{ kind = 'picture'; number = $i; name = $name }
    } catch { Fault "There is no picture of slide ${i}: $(Get-Why $_)" }
  }
}

function Get-Charts($shapes, [int] $slide) {
  $count = Read-Count (Ask $shapes 'Count') 'A slide'
  for ($i = 1; $i -le $count; $i++) {
    $shape = $shapes.Item($i)
    # 6 is a group. It lists the shapes of inner groups too.
    if ((Read-Count (Ask $shape 'Type') 'A shape') -eq 6) { Get-Charts (Ask-List $shape 'GroupItems' 'A group') $slide }
    elseif (Read-Truth (Ask $shape 'HasChart') 'A shape') { @{ slide = $slide; id = (Read-Count (Ask $shape 'Id') 'A shape'); shape = $shape } }
  }
}
function Read-Series($chart) {
  $count = Read-Count (Ask $chart.SeriesCollection() 'Count') 'The chart'
  for ($i = 1; $i -le $count; $i++) {
    $one = $chart.SeriesCollection($i)
    @{
      name = Write-Value (Ask $one 'Name')
      categories = @(Ask-List $one 'XValues' 'A series' | ForEach-Object { $_ } | ForEach-Object { Write-Value $_ })
      values = @(Ask-List $one 'Values' 'A series' | ForEach-Object { $_ } | ForEach-Object { Write-Value $_ })
    }
  }
}
# "Edit Data" comes before the series, because PowerPoint can end when it is asked for them first. The workbook stays open.
function Read-Chart($shape, $wanted) {
  Doing "`"Edit Data`" of chart $($wanted.number)"
  $chart = Ask $shape 'Chart'
  $data = Ask-List $chart 'ChartData' 'The chart'
  try { $data.Activate() } catch {
    Say @{ kind = 'chart'; number = $wanted.number; failed = ('0x{0:X8}' -f (Get-Cause $_).HResult); text = (Get-Why $_) }
    return
  }
  $book = Ask-List $data 'Workbook' '"Edit Data"'
  $sheet = (Ask-List $book 'Worksheets' 'The workbook').Item($wanted.sheet)
  $cells = @{}
  foreach ($place in $wanted.cells) { $cells[$place] = Write-Value (Ask $sheet.Range($place) 'Value2') }
  $series = @(Read-Series $chart)
  $again = $series.Count -eq 0
  if ($again) { Wait-Moment 2000; $series = @(Read-Series $chart) }
  Say @{ kind = 'chart'; number = $wanted.number; cells = $cells; series = $series; again = $again }
}

function Read-Deck($deck, $wanted) {
  Doing 'what the deck shows'
  # "Edit Data" fails otherwise, with the same number as for the old charts of deck 01.
  if (Read-Truth (Ask $deck 'ReadOnly') 'The deck') { Fault "It can't be written, and `"Edit Data`" needs that" }
  $slides = Ask-List $deck 'Slides' 'The deck'
  $count = Read-Count (Ask $slides 'Count') 'The deck'
  Say @{ kind = 'slides'; count = $count }
  Save-Pictures $slides $count (Split-Path -Parent $wanted.path)
  Doing 'which charts there are'
  $charts = @(for ($i = 1; $i -le $count; $i++) { Get-Charts (Ask-List $slides.Item($i) 'Shapes' 'A slide') $i })
  $all = @($wanted.charts)
  $isSame = $charts.Count -eq $all.Count
  for ($i = 0; $isSame -and $i -lt $all.Count; $i++) { $isSame = $charts[$i].slide -eq $all[$i].slide -and $charts[$i].id -eq $all[$i].id }
  if (-not $isSame) {
    Fault "PowerPoint shows other charts than the file has: $(@($charts | ForEach-Object { "the one with the ID $($_.id) on slide $($_.slide)" }) -join ', ')"
    return
  }
  for ($i = 0; $i -lt $all.Count; $i++) {
    if (-not $all[$i].sheet) { continue }
    try { Read-Chart $charts[$i].shape $all[$i] } catch { Fault "Chart $($i + 1) couldn't be compared: $(Get-Why $_)" }
  }
}

# ---- The three jobs: to look at the settings, to open the decks, and to read the dialogs of a PowerPoint that gave no answer
# The settings that decide whether macros can run after a double-click.
function Invoke-Look {
  Say @{ kind = 'folder'; text = (Get-RealFolder $spec.folder) }
  foreach ($one in @(Get-OfficeSettings)) {
    if ($one.name -eq 'VBAWarnings') { Say @{ kind = 'warnings'; key = $one.key; text = $(if ($one.value -is [int]) { "$($one.value)" } else { 'unknown' }) } }
    elseif ($one.name -eq 'Path') {
      $real = $null
      try { $real = Get-RealFolder ([Environment]::ExpandEnvironmentVariables([string] $one.value)) } catch { }
      Say @{ kind = 'trusted'; key = $one.key; text = $real }
    } else { Say @{ kind = 'location'; key = $one.key } }
  }
}
function Invoke-Open {
  foreach ($wanted in $spec.decks) {
    $script:Now = $wanted.path
    try {
      $state = Open-Deck $wanted.path
      if ($state.found) {
        Say @{ kind = 'open'; process = $state.found.process; version = $state.found.version }
        # An open dialog would hold up every question, so the rest waits for the person too.
        if (-not $state.isBlocked) { Read-Deck $state.found.deck $wanted; Doing 'what dialogs are open'; [void](Read-Dialogs) }
      }
      Say @{ kind = 'done' }
      if ($state.isBlocked -or (-not $state.found -and -not $state.isRefused)) { break }
    } catch { Fault (Get-Why $_) }
    $state = $null
    Doing 'how much memory is free'
    Say @{ kind = 'memory'; free = (Get-FreeMemory); excels = @(Get-Programs 'EXCEL').Count }
  }
  $script:Now = $null
}

try {
  Doing 'what is running'
  if ($spec.job -eq 'words') { [void](Read-Dialogs); Say @{ kind = 'end' }; [Environment]::Exit(0) }
  $running = @(Get-Programs 'POWERPNT', 'EXCEL')
  foreach ($one in $running) { Say @{ kind = 'running'; name = $one.name; process = $one.id } }
  if ($running.Count -eq 0) { if ($spec.job -eq 'look') { Invoke-Look } else { Invoke-Open } }
  Doing 'what runs at the end'
  if ($spec.job -eq 'open') { foreach ($one in @(Get-Programs 'POWERPNT', 'EXCEL')) { Say @{ kind = 'left'; name = $one.name; process = $one.id } } }
} catch { Fault (Get-Why $_) }
$Now = $null
Say @{ kind = 'end' }
# Objects of Office may hold up a normal end, and there is nothing left to do.
[Environment]::Exit(0)
