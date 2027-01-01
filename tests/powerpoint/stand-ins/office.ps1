# Takes the place of Windows, PowerPoint and Excel for check.ps1. Its computer is world.json beside it: the processes with what is open in
# them, a clock that only Wait-Moment moves, and a log of what was closed. decks.json has what each deck shows, and scenario.ps1 of a test
# can change the computer at each event. It touches nothing outside of this folder but the files of the check.
$Here = Split-Path -Parent $PSCommandPath
$World = [IO.File]::ReadAllText((Join-Path $Here 'world.json')) | ConvertFrom-Json
$Decks = [IO.File]::ReadAllText((Join-Path $Here 'decks.json')) | ConvertFrom-Json
function Save-World { [IO.File]::WriteAllText((Join-Path $Here 'world.json'), (ConvertTo-Json $World -Depth 9)) }
function Write-Log([string] $text) { $World.log += $text; Save-World }
# $deck is the number of a deck, or "on" for the damaged one. A change stays for the next opening once Save-World ran, and the end of each
# opening does that too.
function On([string] $event, [string] $deck, [int] $chart) { }
. (Join-Path $Here 'scenario.ps1')
function Send-Event([string] $event, [string] $path = '', [int] $chart = 0) {
  On $event $(if ($path) { (Split-Path -Leaf $path).Substring(0, 2) } else { '' }) $chart
}

function New-Process([string] $name, [string] $command = '') {
  $World.next += 4
  $process = [pscustomobject]@{ id = [int] $World.next; name = $name; start = "63$($World.clock)0$($World.next)"; command = $command; answers = $true; ends = -1; decks = @(); books = @(); dialogs = @(); views = 0 }
  $World.processes += $process
  Save-World
  $process
}
function Get-Alive([string] $name) { @($World.processes | Where-Object { $_.name -eq $name -and ($_.ends -lt 0 -or $_.ends -gt $World.clock) }) }
function Stop-Alive($process, [int] $delay) { $process.ends = $World.clock + $delay; Save-World }
# $World.fail names the properties that fail, as they do in an Office that is busy or ending.
function Add-Getter($object, [string] $name, [scriptblock] $get) {
  Add-Member -InputObject $object -MemberType ScriptProperty -Name $name -Value ([scriptblock]::Create("if (@(`$World.fail) -contains '$name') { throw '$name failed' }`n$get"))
}
function Add-Call($object, [string] $name, [scriptblock] $call) { Add-Member -InputObject $object -MemberType ScriptMethod -Name $name -Value $call }
function Read-Plain([string] $text) {
  $kind, $rest = $text -split ':', 2
  switch ($kind) { 'nothing' { $null } 'text' { $rest } 'truth' { $rest -eq 'true' } 'error' { [int] $rest } 'number' { [double]::Parse($rest, [Globalization.CultureInfo]::InvariantCulture) } }
}

function Get-Moment { $World.clock }
function Wait-Moment([int] $milliseconds) { $World.clock += $milliseconds; Send-Event 'wait' }
function Get-ProcessList {
  Send-Event 'list'
  if ($World.noList) { return }
  @{ id = $PID; name = 'POWERSHELL'; start = '1' }
  foreach ($name in 'POWERPNT', 'EXCEL') { foreach ($one in Get-Alive $name) { @{ id = $one.id; name = $name; start = $one.start } } }
}
function Get-CommandLine([int] $id) { @($World.processes | Where-Object { $_.id -eq $id })[-1].command }
function Get-WindowProcess([long] $window) { [int] ($window / 10) }
function Clear-References { Save-World }
function Get-RealFolder([string] $folder) {
  if ($folder -match 'missing') { throw 'Windows cannot find it' }
  $folder
}
function Get-OfficeSettings {
  if ($World.noSettings) { throw 'Access denied' }
  foreach ($one in $World.settings) { @{ key = $one.key; name = $one.name; value = $(if ($one.value -is [long]) { [int] $one.value } else { $one.value }) } }
}

# ---- Excel
function New-Workbook($excel, $book) {
  $object = [pscustomobject]@{ excel = $excel; book = $book; Name = $book.name }
  Add-Getter $object 'Application' { New-ExcelObject $this.excel }
  Add-Getter $object 'Saved' { Send-Event 'book-saved' $this.book.deck $this.book.chart; if ($null -ne $this.book.saved) { [bool] $this.book.saved } }
  Add-Getter $object 'Worksheets' {
    $sheets = [pscustomobject]@{ book = $this.book }
    Add-Call $sheets 'Item' {
      param($name)
      if ($name -cne $this.book.sheet) { throw "There is no sheet $name" }
      $sheet = [pscustomobject]@{ book = $this.book }
      Add-Call $sheet 'Range' { param($place) Send-Event 'cell' $this.book.deck $this.book.chart; $range = [pscustomobject]@{ text = $(if ($this.book.cells.$place) { $this.book.cells.$place } else { 'nothing' }) }; Add-Getter $range 'Value2' { Read-Plain $this.text }; $range }
      $sheet
    }
    $sheets
  }
  Add-Call $object 'Close' {
    Send-Event 'book-close' $this.book.deck $this.book.chart
    Write-Log "closed the workbook of chart $($this.book.chart), saved $($this.book.saved)"
    $this.excel.books = @($this.excel.books | Where-Object { $_.key -ne $this.book.key })
    Send-Event 'book-closed' $this.book.deck $this.book.chart
  }
  $object
}
function New-ExcelObject($process) {
  $object = [pscustomobject]@{ process = $process; Hwnd = [int] ($process.id * 10) }
  Add-Getter $object 'ProtectedViewWindows' { [pscustomobject]@{ Count = [int] $this.process.views } }
  Add-Getter $object 'Workbooks' {
    $books = [pscustomobject]@{ process = $this.process }
    Add-Getter $books 'Count' { Send-Event 'book-count'; if ($this.process.ends -ge 0) { throw 'Excel is ending' }; if ($this.process.answers) { @($this.process.books).Count } }
    Add-Call $books 'Item' { param($i) New-Workbook $this.process $this.process.books[$i - 1] }
    $books
  }
  Add-Call $object 'Quit' {
    Write-Log "asked Excel $($this.process.id) to quit, with $(@($this.process.books).Count) workbooks"
    if (@($this.process.books).Count -eq 0) { Stop-Alive $this.process $World.excelDelay }
  }
  $object
}
function Get-RunningExcel {
  $all = @(Get-Alive 'EXCEL')
  if ($all.Count -eq 0 -or -not $all[0].answers) { throw 'No Excel answers' }
  New-ExcelObject $all[0]
}

# ---- PowerPoint
function New-ChartObject($process, $deck, $chart, [int] $number) {
  $data = [pscustomobject]@{ process = $process; deck = $deck; chart = $chart; number = $number; Workbook = $null }
  Add-Call $data 'Activate' {
    Send-Event 'activate' $this.deck.path $this.number
    if ($this.chart.fails) { throw (New-Object Runtime.InteropServices.COMException 'Method Activate of ChartData failed', $this.chart.fails) }
    $excel = @(Get-Alive 'EXCEL' | Where-Object { $_.command -eq $World.reuse })[0]
    if (-not $excel) { $excel = New-Process 'EXCEL' '"EXCEL.EXE" -Embedding' }
    $World.next += 1
    $book = [pscustomobject]@{ key = $World.next; name = 'Chart in Microsoft PowerPoint'; saved = $true; sheet = $this.chart.sheet; cells = $this.chart.cells; chart = $this.number; deck = $this.deck.path }
    $excel.books += $book
    Save-World
    Send-Event 'activated' $this.deck.path $this.number
    if (-not $World.noBook) { $this.Workbook = New-Workbook $excel $book }
  }
  $object = [pscustomobject]@{ ChartData = $data; chart = $chart; deck = $deck; number = $number }
  Add-Call $object 'SeriesCollection' {
    Send-Event 'series' $this.deck.path $this.number
    $all = @(if (-not $World.noSeries) { $this.chart.series })
    if ($args.Count -eq 0) { return [pscustomobject]@{ Count = $all.Count } }
    $one = $all[$args[0] - 1]
    [pscustomobject]@{ Name = (Read-Plain $one.name); XValues = @($one.categories | ForEach-Object { Read-Plain $_ }); Values = @($one.values | ForEach-Object { Read-Plain $_ }) }
  }
  $object
}
function New-List($items) {
  $list = [pscustomobject]@{ items = @($items); Count = @($items).Count }
  Add-Call $list 'Item' { param($i) $this.items[$i - 1] }
  $list
}
function New-DeckObject($process, $deck) {
  $shown = $Decks.$(Split-Path -Leaf $deck.path)
  if (-not $shown) { $shown = [pscustomobject]@{ slides = 1; charts = @() } }
  $object = [pscustomobject]@{ process = $process; deck = $deck; shown = $shown; FullName = $deck.path; ReadOnly = [int] $World.readOnly; Windows = (New-List @(1)) }
  Add-Getter $object 'Saved' { Send-Event 'deck-saved' $this.deck.path; if ($null -ne $this.deck.saved) { [int] $this.deck.saved } }
  Add-Getter $object 'Slides' {
    $slides = for ($i = 1; $i -le $this.shown.slides; $i++) {
      $shapes = @([pscustomobject]@{ Type = 1; HasChart = 0; Name = 'Title' })
      $number = 0
      foreach ($chart in $this.shown.charts) {
        $number++
        if ($chart.slide -ne $i) { continue }
        $shape = [pscustomobject]@{ Type = 3; HasChart = -1; Name = $chart.name; Chart = (New-ChartObject $this.process $this.deck $chart $number) }
        # Every second chart is in a group, where a slide shows it too.
        $shapes += if ($number % 2) { $shape } else { [pscustomobject]@{ Type = 6; GroupItems = (New-List @($shape)) } }
      }
      $slide = [pscustomobject]@{ deck = $this.deck; Shapes = (New-List $shapes) }
      Add-Call $slide 'Export' {
        param($file)
        Send-Event 'export' $this.deck.path
        [IO.File]::WriteAllBytes($file, [Convert]::FromBase64String($World.picture))
      }
      $slide
    }
    New-List $slides
  }
  Add-Call $object 'Close' {
    Write-Log "closed $(Split-Path -Leaf $this.deck.path) of a $((Split-Path -Leaf (Split-Path -Parent $this.deck.path)) -replace '^\d+-')$(if ($this.deck.saved -ne -1) { ', changed' })"
    $this.process.decks = @($this.process.decks | Where-Object { $_.path -ne $this.deck.path })
    Save-World
    Send-Event 'deck-closed' $this.deck.path
  }
  $object
}
function New-PowerPointObject($process) {
  $object = [pscustomobject]@{ process = $process; HWND = [int] ($process.id * 10); Version = '16.0'; Build = '20625'; AutomationSecurity = 1; DisplayAlerts = 2 }
  Add-Getter $object 'Presentations' {
    $list = [pscustomobject]@{ app = $this; process = $this.process }
    Add-Getter $list 'Count' { Send-Event 'deck-count'; if ($this.process.answers) { @($this.process.decks).Count } }
    Add-Call $list 'Item' { param($i) New-DeckObject $this.process $this.process.decks[$i - 1] }
    Add-Call $list 'Open2007' {
      param($path, $isReadOnly, $isUntitled, $hasWindow, $isRepaired)
      if ($isReadOnly -ne 0 -or $hasWindow -ne -1 -or $isRepaired -ne 0 -or $this.app.AutomationSecurity -ne 3) { throw 'The deck has to be opened in another way' }
      Write-Log "opened $(Split-Path -Leaf $path)"
      $World.other = ''
      Send-Event 'open' $path
      $deck = [pscustomobject]@{ path = $(if ($World.other) { $World.other } else { $path }); saved = -1 }
      $this.process.decks += $deck
      Send-Event 'opened' $path
      New-DeckObject $this.process $deck
    }
    $list
  }
  Add-Getter $object 'ProtectedViewWindows' { [pscustomobject]@{ Count = [int] $this.process.views } }
  Add-Call $object 'Quit' {
    Write-Log "asked PowerPoint $($this.process.id) to quit, with $(@($this.process.decks).Count) decks"
    if (@($this.process.decks).Count -eq 0) { Stop-Alive $this.process 1000 }
  }
  $object
}
function New-PowerPoint {
  Send-Event 'new-powerpoint'
  $process = @(Get-Alive 'POWERPNT')[0]
  if (-not $process) { $process = New-Process 'POWERPNT' '"POWERPNT.EXE" /AUTOMATION -Embedding' }
  New-PowerPointObject $process
}
# An empty PowerPoint that somebody started isn't in the list of running programs.
function Get-RunningPowerPoint([string] $deck) {
  Send-Event 'ask-powerpoint' $deck
  $process = @(Get-Alive 'POWERPNT' | Where-Object { @($_.decks).Count -gt 0 })[0]
  if ($process) { New-PowerPointObject $process }
}
function Open-LikeDoubleClick([string] $file) {
  Write-Log "double-clicked $(Split-Path -Leaf $file)"
  $World.skip = $false
  Send-Event 'click' $file
  if ($World.skip) { return }
  $process = @(Get-Alive 'POWERPNT')[0]
  $isNew = -not $process
  if ($isNew) { $process = New-Process 'POWERPNT' '"POWERPNT.EXE" "deck"' }
  if ((Split-Path -Leaf $file) -eq 'one-slide-is-cut.pptx') { $process.dialogs += [pscustomobject]@{ window = 77; title = 'Microsoft PowerPoint'; words = @($World.damage) } }
  else { $process.decks += [pscustomobject]@{ path = $file; saved = -1 } }
  Save-World
  if ($isNew) { @{ id = $process.id; start = $process.start } }
  Send-Event 'clicked' $file
}
function Get-Dialogs([int] $process) {
  Send-Event 'dialogs'
  foreach ($one in @(Get-Alive 'POWERPNT' | Where-Object { $_.id -eq $process })[0].dialogs) { if ($one) { @{ window = $one.window; title = $one.title; words = @($one.words) } } }
}
function Close-Dialog([long] $window) {
  Write-Log "closed the dialog $window"
  foreach ($process in Get-Alive 'POWERPNT') { $process.dialogs = @($process.dialogs | Where-Object { $_.window -ne $window }) }
  Save-World
}
