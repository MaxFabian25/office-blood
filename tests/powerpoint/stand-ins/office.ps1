<#
Takes the place of `../office.ps1` in the tests. PowerPoint, its processes and windows are rows of `world.json` in the folder
above the run, so that the next PowerShell finds what the last one left. `decks.json` beside it says how many slides each deck has.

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
$script:world = @{ next = 100; processes = @(); decks = @(); log = @(); events = @{}; mute = @(); settings = @{} }
if (Test-Path -LiteralPath $worldFile) { $old = ConvertTo-Table ([IO.File]::ReadAllText($worldFile) | ConvertFrom-Json); foreach ($name in $old.Keys) { $script:world[$name] = $old[$name] } }
foreach ($name in 'processes', 'decks', 'log', 'mute') { $script:world[$name] = @($script:world[$name] | Where-Object { $null -ne $_ }) }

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

function Add-Process([string]$command, $windows = @()) {
  $script:world.next++
  $new = @{ id = $script:world.next; started = "$($script:world.next)000"; command = $command; windows = @($windows) }
  $script:world.processes += $new
  Save-World
  $new
}
function Add-Deck([int]$id, [string]$path, [int]$saved = -1, [int]$windows = 1) { $script:world.decks += @{ process = $id; path = $path; saved = $saved; windows = $windows }; Save-World }
function Get-First { $script:world.processes | Select-Object -First 1 }
function Remove-Process([int]$id) {
  $script:world.processes = @($script:world.processes | Where-Object { $_.id -ne $id })
  $script:world.decks = @($script:world.decks | Where-Object { $_.process -ne $id })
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
function New-Deck($row) {
  New-Object2 @{ row = $row } @{
    FullName = { if (-not (Test-Mute 'Deck.FullName')) { $this.row.path } }
    Saved = { if (-not (Test-Mute 'Deck.Saved')) { $this.row.saved } }
    Windows = { New-Object PSObject -Property @{ Count = $this.row.windows } }
    Slides = { $leaf = Split-Path -Leaf $this.row.path; New-Object PSObject -Property @{ Count = [int]$content.$leaf } }
  } @{
    SaveAs = { param($path, $format) Invoke-Event 'pdf' $path; if ($format -eq 32) { [IO.File]::WriteAllText($path, '%PDF-1.7 made up') } }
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
    ProtectedViewWindows = { Invoke-Event 'count protected' $this.id; New-Object PSObject -Property @{ Count = 0 } }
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
  foreach ($one in $script:world.processes) { [pscustomobject]@{ id = $one.id; started = $one.started; command = $one.command; process = $one } }
}
function Stop-Program($program) {
  foreach ($one in @($script:world.decks | Where-Object { $_.process -eq $program.id })) { Write-Log "LOST $($one.path), which was open" }
  Remove-Process $program.id
  Write-Log "ended $($program.id)"
}
function Get-WindowOwner($handle) { [int]($handle / 10) }
function New-PowerPoint {
  Invoke-Event 'new' $null
  $running = @($script:world.processes)
  if (-not $running.Count) { $running = @(Add-Process 'POWERPNT.EXE /AUTOMATION -Embedding' (New-Frame 'PowerPoint')) }
  New-App $running[0].id
}
function Get-RunningPowerPoint { Invoke-Event 'attach' $null; $running = @($script:world.processes); if (-not $running.Count) { throw 'it is not running' }; New-App $running[0].id }
function Start-ByDoubleClick([string]$path) {
  Invoke-Event 'click' $path
  if ($script:world.noClick) { return }
  $leaf = Split-Path -Leaf $path
  $windows = New-Frame "$leaf - PowerPoint"
  $running = @($script:world.processes)
  if ($running.Count) { $running[0].windows = @($running[0].windows) + $windows; $id = $running[0].id }
  else { $id = (Add-Process "`"C:\Office\POWERPNT.EXE`" `"$path`" /ou `"`"" $windows).id }
  Add-Deck $id $path
  Write-Log "opened $leaf by a double-click"
  Invoke-Event 'clicked' $path
}
function Get-Windows([int]$id) { Invoke-Event 'windows' $id; foreach ($one in @($script:world.processes | Where-Object { $_.id -eq $id })) { foreach ($window in $one.windows) { [pscustomobject]$window } } }
function Close-Dialog($handle) { foreach ($one in $script:world.processes) { $one.windows = @($one.windows | Where-Object { $_.handle -ne $handle }) }; Write-Log 'cancelled a dialog' }
function Read-Words($handle) { Invoke-Event 'words' $handle; foreach ($one in $script:world.processes) { foreach ($window in $one.windows) { if ($window.handle -eq $handle) { $window.words } } } }
function Get-LongPath([string]$path) { $path }
function Get-Settings([string]$key) { Invoke-Event 'setting' $key; $script:world.settings[$key] }
function Get-SettingKeys([string]$key) { @($script:world.settings.Keys | Where-Object { $_ -like "$key\*" }) }
