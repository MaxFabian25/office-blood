# Takes the place of Windows, PowerPoint and Excel for open.ps1. Its computer is world.json beside it: the processes with what is open in
# them, and a clock that only Wait-Moment moves. decks.json has what each deck shows, and scenario.ps1 of a test can change the computer at
# each event. Like the real Office it has Close and Quit, and it logs each use of them.
$Here = Split-Path -Parent $PSCommandPath
$World = [IO.File]::ReadAllText((Join-Path $Here 'world.json')) | ConvertFrom-Json
$Decks = [IO.File]::ReadAllText((Join-Path $Here 'decks.json')) | ConvertFrom-Json
function Save-World { [IO.File]::WriteAllText((Join-Path $Here 'world.json'), (ConvertTo-Json $World -Depth 9)) }
function Write-Log([string] $text) { $World.log += $text; Save-World }
# $deck is the number of a deck, or "cu" for the damaged one.
function On([string] $event, [string] $path, [string] $deck, [int] $chart) { }
. (Join-Path $Here 'scenario.ps1')
function Send-Event([string] $event, [string] $path = '', [int] $chart = 0) {
  On $event $path $(if ($path) { (Split-Path -Leaf $path).Substring(0, 2) } else { '' }) $chart
}
function New-Process([string] $name) {
  $World.next += 4
  $process = [pscustomobject]@{ id = [int] $World.next; name = $name; start = "$($World.clock)"; decks = @(); books = 0; dialogs = @(); messages = @() }
  $World.processes += $process
  Save-World
  $process
}
function Get-Alive([string] $name) { @($World.processes | Where-Object { $_.name -eq $name }) }
# $World.fail names the properties that fail, as they do in an Office that is busy.
function Add-Getter($object, [string] $name, [scriptblock] $get) {
  Add-Member -InputObject $object -MemberType ScriptProperty -Name $name -Value ([scriptblock]::Create("if (@(`$World.fail) -contains '$name') { Send-Event 'failed'; throw '$name failed' }`n$get"))
}
function Add-Call($object, [string] $name, [scriptblock] $call) { Add-Member -InputObject $object -MemberType ScriptMethod -Name $name -Value $call }
function Add-Ends($object, [string] $what) {
  foreach ($name in 'Close', 'Quit', 'Save', 'SaveAs') { Add-Call $object $name ([scriptblock]::Create("Write-Log '$name of $what'")) }
}
function Read-Plain([string] $text) {
  $kind, $rest = $text -split ':', 2
  switch ($kind) { 'nothing' { $null } 'text' { $rest } 'truth' { $rest -eq 'true' } 'error' { [int] $rest } 'number' { [double]::Parse($rest, [Globalization.CultureInfo]::InvariantCulture) } }
}

function Get-Moment { $World.clock }
function Wait-Moment([int] $milliseconds) { $World.clock += $milliseconds; Send-Event 'wait' }
function Get-ProcessList {
  Send-Event 'list'
  if ($World.noList) { return }
  @{ id = $PID; name = 'POWERSHELL' }
  foreach ($one in $World.processes) { @{ id = $one.id; name = $one.name; start = $one.start } }
}
function Get-Showing([string] $caption) { @(Get-Alive 'POWERPNT' | Where-Object { @($_.decks | Where-Object { (Split-Path -Leaf $_.path) -ceq $caption }).Count -gt 0 } | ForEach-Object { $_.id }) }
function Get-FreeMemory { 4.5 }
function Get-RealFolder([string] $folder) {
  if ($folder -match 'missing') { throw 'Windows cannot find it' }
  $folder
}
function Get-OfficeSettings {
  foreach ($one in $World.settings) { @{ key = $one.key; name = $one.name; value = $(if ($one.value -is [long]) { [int] $one.value } else { $one.value }) } }
}

function New-ChartObject($deck, $chart, [int] $number) {
  $data = [pscustomobject]@{ deck = $deck; chart = $chart; number = $number; Workbook = $null }
  Add-Call $data 'Activate' {
    Send-Event 'activate' $this.deck.path $this.number
    if ($this.chart.fails) { throw (New-Object Runtime.InteropServices.COMException 'Method Activate of ChartData failed', $this.chart.fails) }
    $excel = @(Get-Alive 'EXCEL')[0]
    if (-not $excel) { $excel = New-Process 'EXCEL' }
    $excel.books++
    Save-World
    $book = [pscustomobject]@{ chart = $this.chart; deck = $this.deck; number = $this.number }
    Add-Ends $book 'a workbook'
    Add-Getter $book 'Worksheets' {
      $sheets = [pscustomobject]@{ book = $this }
      Add-Call $sheets 'Item' {
        param($name)
        if ($name -cne $this.book.chart.sheet) { throw "There is no sheet $name" }
        $sheet = [pscustomobject]@{ book = $this.book }
        Add-Call $sheet 'Range' { param($place) Send-Event 'cell' $this.book.deck.path $this.book.number; $text = $this.book.chart.cells.$place; $range = [pscustomobject]@{ text = $(if ($text) { $text } else { 'nothing' }) }; Add-Getter $range 'Value2' { Read-Plain $this.text }; $range }
        $sheet
      }
      $sheets
    }
    $this.Workbook = $book
    Send-Event 'activated' $this.deck.path $this.number
  }
  $object = [pscustomobject]@{ ChartData = $data; chart = $chart; deck = $deck; number = $number }
  Add-Call $object 'SeriesCollection' {
    Send-Event 'series' $this.deck.path $this.number
    # The real PowerPoint can end here.
    if (-not $this.ChartData.Workbook) { throw 'The series were read before "Edit Data"' }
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
function New-DeckObject($deck) {
  $object = [pscustomobject]@{ deck = $deck; shown = $Decks.$(Split-Path -Leaf $deck.path); FullName = $deck.path; ReadOnly = [int] $World.readOnly; Windows = (New-List @([pscustomobject]@{ Caption = (Split-Path -Leaf $deck.path) })) }
  Add-Ends $object 'a deck'
  Add-Getter $object 'Slides' {
    $slides = for ($i = 1; $i -le $this.shown.slides; $i++) {
      $shapes = @([pscustomobject]@{ Type = 1; HasChart = 0; Id = 1; Name = 'Title' })
      $number = 0
      foreach ($chart in $this.shown.charts) {
        $number++
        if ($chart.slide -ne $i) { continue }
        $shape = [pscustomobject]@{ Type = 3; HasChart = -1; Id = [int] $chart.id; Name = $chart.name; Chart = (New-ChartObject $this.deck $chart $number) }
        # Every second chart is in a group, where a slide shows it too.
        $shapes += if ($number % 2) { $shape } else { [pscustomobject]@{ Type = 6; GroupItems = (New-List @($shape)) } }
      }
      $slide = [pscustomobject]@{ deck = $this.deck; number = $i; Shapes = (New-List $shapes) }
      Add-Call $slide 'Export' {
        param($file)
        Send-Event 'export' $this.deck.path
        [IO.File]::WriteAllBytes($file, [Convert]::FromBase64String($World.picture))
        Send-Event 'exported' $this.deck.path
      }
      $slide
    }
    New-List $slides
  }
  $object
}
# An empty PowerPoint isn't in the list of running programs.
function Get-RunningPowerPoint([string] $deck) {
  Send-Event 'ask-powerpoint' $deck
  $process = @(Get-Alive 'POWERPNT' | Where-Object { @($_.decks).Count -gt 0 })[0]
  if (-not $process) { return }
  $object = [pscustomobject]@{ process = $process; Version = '16.0'; Build = '20625' }
  Add-Ends $object 'PowerPoint'
  Add-Getter $object 'Presentations' { New-List @($this.process.decks | ForEach-Object { New-DeckObject $_ }) }
  $object
}
function Open-LikeDoubleClick([string] $file) {
  Write-Log "double-clicked $(Split-Path -Leaf $file)"
  $World.skip = $false
  Send-Event 'click' $file
  if ($World.skip) { return }
  $process = @(Get-Alive 'POWERPNT')[0]
  if (-not $process) { $process = New-Process 'POWERPNT' }
  if ((Split-Path -Leaf $file) -like 'cut-*') { if ($World.damage) { $process.messages += [pscustomobject]@{ window = 77; title = 'PowerPoint'; words = @($World.damage -replace 'DECK', (Split-Path -Leaf $file)) } } }
  else { $process.decks += [pscustomobject]@{ path = $file } }
  Save-World
}
function Get-Dialogs([int] $process) {
  Send-Event 'dialogs'
  foreach ($one in @($World.processes | Where-Object { $_.id -eq $process })[0].dialogs) { if ($one) { @{ window = $one.window; title = $one.title; words = @($one.words) } } }
}
# The real PowerPoint offers a repair in a window of its own, with no dialog.
function Get-Messages([int] $process) {
  Send-Event 'messages'
  foreach ($one in @($World.processes | Where-Object { $_.id -eq $process })[0].messages) { if ($one) { @{ window = $one.window; title = $one.title; words = @($one.words) } } }
}
