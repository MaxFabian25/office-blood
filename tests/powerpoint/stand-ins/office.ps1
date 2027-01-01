<#
Takes the place of `../office.ps1` in the tests. PowerPoint, Excel, their processes and windows are rows of `world.json` in the folder
above the run, so that the next PowerShell finds what the last one left. `decks.json` beside it says what is in each deck.

`scenario.ps1` there can have a function `Invoke-Scenario $event $count $what`, which changes `$world` at a moment, throws or waits.
Losing something writes a line with LOST into `log`, and no test may have one.
#>
$place = Split-Path -Parent $dir
$worldFile = Join-Path $place 'world.json'
$content = [IO.File]::ReadAllText((Join-Path $place 'decks.json')) | ConvertFrom-Json

function ConvertTo-Table($value) {
  if ($value -is [Management.Automation.PSCustomObject]) { $table = @{}; foreach ($one in $value.PSObject.Properties) { $table[$one.Name] = ConvertTo-Table $one.Value }; return $table }
  if ($value -is [Array]) { $all = @(foreach ($one in $value) { ConvertTo-Table $one }); return , $all }
  $value
}
$script:world = @{ next = 100; processes = @(); decks = @(); books = @(); log = @(); events = @{}; mute = @(); settings = @{} }
if (Test-Path -LiteralPath $worldFile) { $old = ConvertTo-Table ([IO.File]::ReadAllText($worldFile) | ConvertFrom-Json); foreach ($name in $old.Keys) { $script:world[$name] = $old[$name] } }
foreach ($name in 'processes', 'decks', 'books', 'log', 'mute') { $script:world[$name] = @($script:world[$name] | Where-Object { $null -ne $_ }) }

function Save-World { [IO.File]::WriteAllText($worldFile, (ConvertTo-Json $script:world -Depth 12), (New-Object Text.UTF8Encoding $false)) }
function Write-Log([string]$line) { $script:world.log += $line; Save-World }
if (Test-Path -LiteralPath (Join-Path $place 'scenario.ps1')) { . (Join-Path $place 'scenario.ps1') }
function Invoke-Event([string]$name, $what) {
  $script:world.events[$name] = 1 + $script:world.events[$name]
  # The next PowerShell has to know that this moment is over, also when the scenario waits until somebody ends this one.
  Save-World
  if (Test-Path function:Invoke-Scenario) { Invoke-Scenario $name $script:world.events[$name] $what }
  Save-World
}
# A call that never returns, at the moment when the time of the step is over. A busy computer can't change the order then.
function Wait-Forever { Save-World; [OfficeCheck.Watch]::Limit(0); Start-Sleep 600 }
function Test-Mute([string]$name) { $name -in $script:world.mute }

function Add-Process([string]$kind, [string]$command, $windows = @()) {
  $script:world.next++
  $new = @{ id = $script:world.next; kind = $kind; started = "$($script:world.next)000"; command = $command; windows = @($windows) }
  $script:world.processes += $new
  Save-World
  $new
}
function Add-Deck([int]$id, [string]$path, [int]$saved = -1, [int]$windows = 1) { $script:world.decks += @{ process = $id; path = $path; saved = $saved; windows = $windows }; Save-World }
function Add-Book([int]$id, [string]$name, [bool]$saved = $true) { $script:world.books += @{ process = $id; name = $name; saved = $saved }; Save-World }
function Get-Running([string]$kind) { @($script:world.processes | Where-Object { $_.kind -eq $kind }) }
function Get-First([string]$kind) { Get-Running $kind | Select-Object -First 1 }
function Remove-Process([int]$id) {
  $script:world.processes = @($script:world.processes | Where-Object { $_.id -ne $id })
  $script:world.decks = @($script:world.decks | Where-Object { $_.process -ne $id })
  $script:world.books = @($script:world.books | Where-Object { $_.process -ne $id })
  Save-World
}
function New-Frame([string]$title) { @{ handle = ++$script:world.next; kind = 'PPTFrameClass'; title = $title; ownerWaits = $false; words = @() } }
function New-Dialog([string]$title, $words) { @{ handle = ++$script:world.next; kind = '#32770'; title = $title; ownerWaits = $true; words = @($words) } }

function New-Object2($notes, $getters, $methods) {
  $made = New-Object PSObject -Property $notes
  foreach ($name in $getters.Keys) { $made | Add-Member ScriptProperty $name $getters[$name] }
  foreach ($name in $methods.Keys) { $made | Add-Member ScriptMethod $name $methods[$name] }
  $made
}
function ConvertFrom-Tag([string]$value) {
  $rest = if ($value.Length -gt 2) { $value.Substring(2) } else { '' }
  switch ($value.Substring(0, 1)) { 'n' { [double]::Parse($rest, [Globalization.CultureInfo]::InvariantCulture) } 'b' { $rest -eq 'True' } 't' { $rest } 'e' { [int]$rest } default { $null } }
}

function New-Chart([int]$process, [string]$deck, $chart) {
  $data = New-Object2 @{ process = $process; deck = $deck; chart = $chart; name = '' } @{
    Workbook = { if ($this.name -and -not (Test-Mute 'ChartData.Workbook')) { New-Book $this.name $this.chart } }
  } @{
    Activate = {
      Invoke-Event 'activate' $this
      if ($this.chart.code) { throw (New-Object Runtime.InteropServices.COMException "it can't be opened", ([Convert]::ToInt32($this.chart.code, 16))) }
      $this.chart | Add-Member NoteProperty activated $true -Force
      $mine = @(Get-Running 'Excel' | Where-Object { $_.command -like "*-Embedding $($this.process)" })
      $excel = if ($script:world.useExcel) { $script:world.useExcel } elseif ($mine.Count) { $mine[0].id } else { (Add-Process 'Excel' "EXCEL.EXE /automation -Embedding $($this.process)").id }
      $this.name = "Workbook $($this.chart.index) of $($this.deck)"
      Add-Book $excel $this.name
      Invoke-Event 'activated' $this
    }
  }
  New-Object2 @{ ChartData = $data; chart = $chart; process = $process } @{} @{
    SeriesCollection = {
      if (-not $this.chart.activated) { Remove-Process $this.process; throw 'PowerPoint ended, because it was asked for the series too early' }
      Invoke-Event 'series' $this
      $series = if ($script:world.noSeries -gt 0) { $script:world.noSeries--; @() } else { @($this.chart.series) }
      New-Object2 @{ series = $series } @{ Count = { @($this.series).Count } } @{
        Item = { param($i) $one = @($this.series)[$i - 1]; New-Object PSObject -Property @{ Name = $one.name; Values = @(foreach ($value in $one.values) { ConvertFrom-Tag $value }) } }
      }
    }
  }
}

function New-Book([string]$name, $chart) {
  New-Object2 @{ name = $name; chart = $chart } @{
    row = { @($script:world.books | Where-Object { $_.name -eq $this.name })[0] }
    FullName = { if (-not (Test-Mute 'Book.FullName')) { $this.name } }
    Saved = { if (-not (Test-Mute 'Book.Saved')) { $this.row.saved } }
    Application = { New-Excel $this.row.process }
    Worksheets = {
      New-Object2 @{ chart = $this.chart } @{} @{ Item = {
          param($sheet)
          New-Object2 @{ chart = $this.chart; sheet = $sheet } @{} @{ Range = {
              param($area)
              $cells = @($this.chart.cells | Where-Object { $_.sheet -eq $this.sheet -and $_.area -eq $area })
              if (-not $cells.Count) { throw "no cells $area" }
              New-Object PSObject -Property @{ Value2 = @(foreach ($value in $cells[0].values) { ConvertFrom-Tag $value }) }
            }
          }
        }
      }
    }
  } @{
    Close = {
      Invoke-Event 'close book' $this
      if (-not $this.row.saved) { Write-Log "LOST the changes of $($this.name)" }
      $script:world.books = @($script:world.books | Where-Object { $_.name -ne $this.name })
      Write-Log "closed $($this.name)"
    }
  }
}
function New-Excel([int]$id) {
  New-Object2 @{ id = $id } @{
    Hwnd = { $this.id * 10 }
    Workbooks = {
      New-Object2 @{ id = $this.id } @{
        Count = { Invoke-Event 'count books' $this.id; if (-not (Test-Mute 'Workbooks.Count')) { @($script:world.books | Where-Object { $_.process -eq $this.id }).Count } }
      } @{ Item = { param($i) New-Book @($script:world.books | Where-Object { $_.process -eq $this.id })[$i - 1].name $null } }
    }
    ProtectedViewWindows = { New-Object PSObject -Property @{ Count = 0 } }
  } @{}
}

function New-Deck($row) {
  New-Object2 @{ row = $row } @{
    FullName = { if (-not (Test-Mute 'Deck.FullName')) { $this.row.path } }
    Saved = { if (-not (Test-Mute 'Deck.Saved')) { $this.row.saved } }
    Windows = { New-Object PSObject -Property @{ Count = $this.row.windows } }
    Slides = {
      $leaf = Split-Path -Leaf $this.row.path
      New-Object2 @{ leaf = $leaf; process = $this.row.process; has = $content.$leaf } @{ Count = { [int]$this.has.slides } } @{ Item = {
          param($slide)
          $shapes = @(foreach ($chart in @($this.has.charts | Where-Object { $_.slide -eq $slide })) { New-Object PSObject -Property @{ HasChart = -1; Type = 3; Chart = (New-Chart $this.process $this.leaf $chart) } })
          $list = New-Object2 @{ shapes = $shapes } @{ Count = { @($this.shapes).Count } } @{ Item = { param($i) @($this.shapes)[$i - 1] } }
          New-Object PSObject -Property @{ Shapes = $list }
        }
      }
    }
  } @{
    SaveAs = { param($path, $format) if ($format -eq 32) { [IO.File]::WriteAllText($path, '%PDF-1.7 made up') } }
    Close = {
      if ($this.row.saved -ne -1) { Write-Log "LOST the changes of $($this.row.path)" }
      $script:world.decks = @($script:world.decks | Where-Object { -not ($_.process -eq $this.row.process -and $_.path -eq $this.row.path) })
      Write-Log "closed $(Split-Path -Leaf $this.row.path)"
      Invoke-Event 'closed deck' $this
    }
  }
}
function New-App([int]$id) {
  New-Object2 @{ id = $id; AutomationSecurity = 1; DisplayAlerts = 2 } @{
    HWND = { $this.id * 10 }
    ProtectedViewWindows = { New-Object PSObject -Property @{ Count = 0 } }
    Presentations = {
      New-Object2 @{ id = $this.id; app = $this } @{
        Count = { Invoke-Event 'count decks' $this.id; if (-not (Test-Mute 'Presentations.Count')) { @($script:world.decks | Where-Object { $_.process -eq $this.id }).Count } }
      } @{
        Item = { param($i) New-Deck @($script:world.decks | Where-Object { $_.process -eq $this.id })[$i - 1] }
        Open2007 = {
          param($path, $readOnly, $untitled, $window, $repair)
          if ($this.app.AutomationSecurity -ne 3) { Write-Log 'LOST: the macros were on' }
          if ($readOnly -ne 0 -or $window -ne -1 -or $repair -ne 0) { throw 'It was opened in another way.' }
          Invoke-Event 'open' $path
          if ((Split-Path -Leaf $path) -eq 'damaged.pptx' -and -not $script:world.blindToDamage) { throw 'PowerPoint found a problem with the content of damaged.pptx.' }
          $shown = if ($script:world.opensInstead) { $script:world.opensInstead } else { $path }
          Add-Deck $this.id $shown
          Write-Log "opened $(Split-Path -Leaf $path)"
          $deck = New-Deck $script:world.decks[-1]
          Invoke-Event 'opened' $path
          $deck
        }
      }
    }
  } @{}
}

# --- What `open.ps1` asks for --------------------------------------------------------------------------------------

function Get-Programs {
  Invoke-Event 'list' $null
  if (Test-Mute 'processes') { throw 'Windows gave no list of processes' }
  foreach ($one in $script:world.processes) { [pscustomobject]@{ kind = $one.kind; id = $one.id; started = $one.started; command = $one.command; process = $one } }
}
function Stop-Program($program) {
  foreach ($one in @($script:world.decks | Where-Object { $_.process -eq $program.id })) { Write-Log "LOST $($one.path), which was open" }
  foreach ($one in @($script:world.books | Where-Object { $_.process -eq $program.id })) { Write-Log "LOST $($one.name), which was open" }
  Remove-Process $program.id
  Write-Log "ended $($program.kind) $($program.id)"
}
function Get-WindowOwner($handle) { [int]($handle / 10) }
function New-PowerPoint {
  Invoke-Event 'new' $null
  $running = @(Get-Running 'PowerPoint')
  if (-not $running.Count) { $running = @(Add-Process 'PowerPoint' 'POWERPNT.EXE /AUTOMATION -Embedding' (New-Frame 'PowerPoint')) }
  New-App $running[0].id
}
function Get-RunningPowerPoint { Invoke-Event 'attach' 'PowerPoint'; $running = @(Get-Running 'PowerPoint'); if (-not $running.Count) { throw 'it is not running' }; New-App $running[0].id }
function Get-RunningExcel([int]$id) { Invoke-Event 'attach' 'Excel'; New-Excel $id }
function Start-ByDoubleClick([string]$path) {
  Invoke-Event 'click' $path
  if ($script:world.noClick) { return }
  $leaf = Split-Path -Leaf $path
  $broken = $leaf -eq 'damaged.pptx' -and -not $script:world.blindToDamage
  $windows = if ($broken) { New-Dialog 'Microsoft PowerPoint' @('PowerPoint found a problem with content.', 'Repair', 'Cancel') } else { New-Frame "$leaf - PowerPoint" }
  $running = @(Get-Running 'PowerPoint')
  if ($running.Count) { $running[0].windows = @($running[0].windows) + $windows; $id = $running[0].id }
  else { $id = (Add-Process 'PowerPoint' "`"C:\Office\POWERPNT.EXE`" `"$path`" /ou `"`"" $windows).id }
  if (-not $broken) { Add-Deck $id $path; Write-Log "opened $leaf by a double-click" }
  Invoke-Event 'clicked' $path
}
function Get-Windows([int]$id) { Invoke-Event 'windows' $id; foreach ($one in @($script:world.processes | Where-Object { $_.id -eq $id })) { foreach ($window in $one.windows) { [pscustomobject]$window } } }
function Close-Dialog($handle) { foreach ($one in $script:world.processes) { $one.windows = @($one.windows | Where-Object { $_.handle -ne $handle }) }; Write-Log 'cancelled a dialog' }
function Read-Words($handle) { Invoke-Event 'words' $handle; foreach ($one in $script:world.processes) { foreach ($window in $one.windows) { if ($window.handle -eq $handle) { $window.words } } } }
function Get-LongPath([string]$path) { $path }
function Get-Settings([string]$key) { Invoke-Event 'setting' $key; $script:world.settings[$key] }
function Get-SettingKeys([string]$key) { @($script:world.settings.Keys | Where-Object { $_ -like "$key\*" }) }
