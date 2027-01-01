<#
Takes the place of `../windows.ps1` in the tests: the same functions, and a Windows, a PowerPoint and an Excel that are only
data. scenario.json beside it says what the decks hold and what goes wrong. The file `world` of the scenario always has the
processes that run and everything that was done to them. Time passes only in `Wait-Seconds`, and at once.

It behaves as PowerPoint 16.0.20625 did: "Edit Data" needs a deck that can be written and a window, reading the series of a
chart before "Edit Data" ends PowerPoint, a closed chart leaves an Excel without a window, and a deck with a window leaves an
empty PowerPoint.
#>
$scenario = Get-Content -Raw -Encoding UTF8 -LiteralPath (Join-Path $dir 'scenario.json') | ConvertFrom-Json
$global:World = [pscustomobject]@{ next = 1000; processes = @($scenario.processes | Where-Object { $_ }); events = @() }
if (Test-Path -LiteralPath $scenario.world) { $global:World = Get-Content -Raw -Encoding UTF8 -LiteralPath $scenario.world | ConvertFrom-Json }
$global:Now = 0.0
function Save-World { [IO.File]::WriteAllText($scenario.world, (ConvertTo-Json $World -Depth 9), (New-Object Text.UTF8Encoding $false)) }
function Add-Event([string] $what) { $World.events = @($World.events) + $what; Save-World }
function Get-One([int] $id) { $World.processes | Where-Object { $_.id -eq $id } | Select-Object -First 1 }
function Remove-One([int] $id, [string] $how) { $one = Get-One $id; if ($one) { $World.processes = @($World.processes | Where-Object { $_.id -ne $id }); Add-Event "$($one.name) $id $how" } }
function Add-One([string] $name, [string] $command, $windows) {
  $World.next++
  $one = [pscustomobject]@{ name = $name; id = $World.next; started = "s$($World.next)"; command = $command; windows = @($windows); decks = @(); workbooks = 0 }
  $World.processes = @($World.processes) + $one
  Add-Event "$name $($one.id) started"
  $one
}
function New-Window([string] $class, [string] $title, $words, [bool] $ownerWaits) { $World.next++; [pscustomobject]@{ handle = $World.next; class = $class; title = $title; words = @($words); ownerWaits = $ownerWaits } }
function Get-Plan([string] $path) { $scenario.decks.((Split-Path -Leaf $path) -replace '-.*|\..*', '') }
function Stop-Com([string] $message, [int] $code) { throw (New-Object Runtime.InteropServices.COMException $message, $code) }

# An object of Office: values, values that are worked out each time, and methods.
function New-Fake([hashtable] $values, [hashtable] $gets, [hashtable] $calls) {
  $fake = [pscustomobject]$values
  foreach ($name in $gets.Keys) { $fake | Add-Member ScriptProperty $name $gets[$name] }
  foreach ($name in $calls.Keys) { $fake | Add-Member ScriptMethod $name $calls[$name] }
  $fake
}

$global:ListFails = 0
function Get-Programs { if ($ListFails -gt 0) { $global:ListFails--; throw 'Windows gave no list of its processes.' }; foreach ($one in @($World.processes)) { [pscustomobject]@{ name = $one.name; id = $one.id; started = $one.started; command = $one.command } } }
function Get-Windows([int] $id) { foreach ($one in @((Get-One $id).windows)) { if ($one) { $one } } }
function Get-Words($window) { if ($scenario.wordsFail) { throw 'The window gave no words.' }; $window.words }
function Get-ProcessOf($handle) { [int]$handle }
function Close-Window($window) {
  $owner = $World.processes | Where-Object { @($_.windows | ForEach-Object { $_.handle }) -contains $window.handle }
  if ($window.class -eq 'PPTFrameClass' -and @($owner.decks).Count -gt 0) { Add-Event "$($owner.id) was asked to close with a deck in it"; return }
  $owner.windows = @($owner.windows | Where-Object { $_.handle -ne $window.handle })
  Add-Event "window '$($window.title)' of $($owner.id) closed"
}
function Stop-Program([int] $id) { Remove-One $id 'stopped' }
# HERE in the path of a trusted folder is the folder of this run, whose name no test knows before.
function Get-MacroSettings {
  $macros = $scenario.macros
  if ($macros.unreadable) { throw 'No access.' }
  [pscustomobject]@{
    warnings = @($macros.warnings | Where-Object { $null -ne $_ })
    trusted = @($macros.trusted | Where-Object { $_ } | ForEach-Object { [pscustomobject]@{ path = $_.path.Replace('HERE', $dir); below = $_.below } })
  }
}
function Get-Clock { $Now }
function Wait-Seconds([double] $seconds) {
  $global:Now += $seconds
  foreach ($one in @($World.processes)) {
    if ($one.crashesAt -and $Now -ge $one.crashesAt) { Remove-One $one.id 'crashed'; continue }
    if ($one.name -eq 'POWERPNT' -and -not $one.theirs -and -not $scenario.powerpointStays -and @($one.windows).Count -eq 0 -and @($one.decks).Count -eq 0) { Remove-One $one.id 'ended' }
  }
}

function New-PowerPoint {
  $one = if ($scenario.somebodyStarts) { Add-One 'POWERPNT' '"C:\Office\POWERPNT.EXE"' @(New-Window 'PPTFrameClass' 'PowerPoint' @() $false) } else { Add-One 'POWERPNT' '"C:\Office\POWERPNT.EXE" /AUTOMATION -Embedding' @() }
  if ($scenario.somebodyStarts) { $one | Add-Member theirs $true }
  foreach ($more in @($scenario.later)) { if ($more -and -not (Get-One $more.id)) { $World.processes = @($World.processes) + $more; Add-Event "$($more.name) $($more.id) started" } }
  if ($scenario.replaces) { [IO.File]::WriteAllText((Join-Path (Join-Path $dir 'open') $scenario.replaces), 'another deck') }
  New-App $one.id
}
function Get-PowerPoint { if ($scenario.powerpointHidden) { return }; $one = $World.processes | Where-Object { $_.name -eq 'POWERPNT' } | Select-Object -First 1; if ($one) { New-App $one.id } }

function New-App([int] $id) {
  New-Fake @{ HWND = $id; Version = '16.0'; Build = '1'; AutomationSecurity = 1; DisplayAlerts = 2; ProtectedViewWindows = [pscustomobject]@{ Count = 0 }; Presentations = (New-Decks $id) } @{} @{}
}
function New-Decks([int] $id) {
  New-Fake @{ id = $id } @{ Count = { @((Get-One $this.id).decks).Count } } @{
    Item = { param($i) New-Deck $this.id @((Get-One $this.id).decks)[$i - 1].path }
    Open2007 = {
      param($path, $readOnly, $untitled, $window, $repair)
      $plan = Get-Plan $path
      Add-Event "open $(Split-Path -Leaf $path) repair=$repair macros=$($app.AutomationSecurity) alerts=$($app.DisplayAlerts)"
      # Somebody else's program takes the Excel that already runs, without a window.
      if ($plan.othersWorkbook) { ($World.processes | Where-Object { $_.command -eq 'behind a chart' }).workbooks++; Save-World }
      if ($plan.hangs) { Start-Sleep -Seconds 600 }
      if ($plan.opensOther) { $path += ' (1).pptx' }
      if ($plan.ends) { Remove-One $this.id 'ended'; Stop-Com 'The RPC server is unavailable.' 0x800706BA }
      if ($plan.damaged) { Stop-Com 'PowerPoint could not open the file.' 0x80004005 }
      $one = Get-One $this.id
      $one.decks = @($one.decks) + [pscustomobject]@{ path = $path; saved = -1; window = $window; readOnly = $readOnly }
      if ($window -and @($one.windows).Count -eq 0) { $one.windows = @(New-Window 'PPTFrameClass' 'PowerPoint' @() $false) }
      Save-World
      New-Deck $this.id $path
    }
  }
}
function New-Deck([int] $id, [string] $path) {
  $plan = Get-Plan $path
  New-Fake @{ id = $id; FullName = $path; PageSetup = [pscustomobject]@{ SlideWidth = 960; SlideHeight = 540 }; Slides = (New-Slides $id $path $plan) } @{
    Saved = { $path = $this.FullName; ((Get-One $this.id).decks | Where-Object { $_.path -eq $path }).saved }
  } @{
    Close = {
      $path = $this.FullName; $one = Get-One $this.id
      if (-not $one) { Stop-Com 'The RPC server is unavailable.' 0x800706BA }
      $one.decks = @($one.decks | Where-Object { $_.path -ne $path })
      Add-Event "deck $(Split-Path -Leaf $path) closed in $($one.id)"
      # Three times is long enough to break the clean-up of the job too.
      if ((Get-Plan $path).listFails -and $spec.mode -eq 'open') { $global:ListFails = 3 }
    }
  }
}
function New-Slides([int] $id, [string] $path, $plan) {
  New-Fake @{ id = $id; path = $path; plan = $plan; Count = [int]$plan.slides } @{} @{
    Item = {
      param($i)
      $charts = @($this.plan.charts | Where-Object { $_.slide -eq $i })
      # The last chart of a slide is in a group, and the first shape is a text.
      $shapes = @([pscustomobject]@{ Type = 17; HasChart = 0 })
      for ($k = 0; $k -lt $charts.Count; $k++) {
        $shape = [pscustomobject]@{ Type = 3; HasChart = -1; Chart = (New-Chart $this.id $this.path $charts[$k]) }
        $shapes += if ($k -eq $charts.Count - 1) { [pscustomobject]@{ Type = 6; HasChart = 0; GroupItems = (New-List @($shape)) } } else { $shape }
      }
      New-Fake @{ Shapes = (New-List $shapes) } @{} @{ Export = { param($file, $kind, $width, $height) [IO.File]::WriteAllBytes($file, [byte[]](0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a)) } }
    }
  }
}
function New-List($all) { New-Fake @{ all = @($all); Count = @($all).Count } @{} @{ Item = { param($i) $this.all[$i - 1] } } }

function New-Chart([int] $id, [string] $path, $plan) {
  New-Fake @{ id = $id; plan = $plan; ChartData = (New-ChartData $id $path $plan) } @{} @{
    SeriesCollection = {
      param($i)
      if (-not $this.plan.active) { Remove-One $this.id 'ended by reading a chart'; Stop-Com 'The RPC server is unavailable.' 0x800706BA }
      $all = @($this.plan.shown)
      if ($null -ne $i) { return [pscustomobject]@{ Name = $all[$i - 1].name; XValues = $all[$i - 1].categories; Values = $all[$i - 1].values } }
      if ($this.plan.emptyTimes -gt 0) { $this.plan.emptyTimes--; $all = @() }
      [pscustomobject]@{ Count = $all.Count }
    }
  }
}
function New-ChartData([int] $id, [string] $path, $plan) {
  New-Fake @{ id = $id; path = $path; plan = $plan } @{ Workbook = { New-Workbook $this.plan } } @{
    Activate = {
      $path = $this.path
      $deck = (Get-One $this.id).decks | Where-Object { $_.path -eq $path }
      Add-Event "edit data $(Split-Path -Leaf $path)"
      if ($this.plan.refuses -or -not $deck.window -or $deck.readOnly) { Stop-Com 'Error HRESULT E_FAIL has been returned from a call to a COM component.' 0xB0D7019E }
      $command = if ($this.plan.inTheirs) { 'C:\Office\EXCEL.EXE' } else { 'behind a chart' }
      $excel = $World.processes | Where-Object { $_.name -eq 'EXCEL' -and $_.command -eq $command } | Select-Object -First 1
      if (-not $excel) { $excel = Add-One 'EXCEL' 'behind a chart' @() }
      $excel.workbooks++
      if ($this.plan.marks) { $deck.saved = 0 }
      $this.plan | Add-Member -Force active $excel.id
      Save-World
    }
  }
}
function New-Excel([int] $id) {
  New-Fake @{ Hwnd = $id; ProtectedViewWindows = [pscustomobject]@{ Count = 0 } } @{
    Workbooks = { if ($scenario.excelSilent) { Stop-Com 'The server is busy.' 0x8001010A }; [pscustomobject]@{ Count = (Get-One $this.Hwnd).workbooks } }
  } @{ Quit = { if (-not $scenario.excelStays) { Remove-One $this.Hwnd 'quit' } } }
}
function Get-Excel { $one = $World.processes | Where-Object { $_.name -eq 'EXCEL' -and -not $_.theirs } | Select-Object -First 1; if ($one) { New-Excel $one.id } }
function New-Workbook($plan) {
  New-Fake @{ plan = $plan; Saved = -not $plan.bookChanged; Application = (New-Excel $plan.active); Worksheets = (New-Fake @{ plan = $plan } @{} @{
        Item = { param($sheet) New-Fake @{ sheet = $sheet; plan = $this.plan } @{} @{ Range = { param($area) [pscustomobject]@{ Value2 = $this.plan.cells."$($this.sheet)!$area" } } } }
      }) } @{} @{ Close = { param($save) (Get-One $this.plan.active).workbooks--; Save-World } }
}

function Start-Deck([string] $path) {
  $plan = Get-Plan $path
  Add-Event "double-click $(Split-Path -Leaf $path)"
  if ($plan.never) { return }
  $open = [pscustomobject]@{ path = $path; saved = $(if ($plan.changed) { 0 } else { -1 }); window = -1; readOnly = 0 }
  if ($plan.theirs) {
    # Somebody else's PowerPoint starts at the same moment, and gets the deck.
    $one = Add-One 'POWERPNT' $plan.theirs @(New-Window 'PPTFrameClass' 'PowerPoint' @() $false)
    $one | Add-Member theirs $true
    $one.decks = @($open)
    Save-World
    return
  }
  $one = $World.processes | Where-Object { $_.name -eq 'POWERPNT' } | Select-Object -First 1
  if (-not $one) { $one = Add-One 'POWERPNT' "`"C:\Office\POWERPNT.EXE`" `"$path`" /ou `"`"" @(New-Window 'PPTFrameClass' 'PowerPoint' @() $false) }
  if ($plan.dialog) { $one.windows = @($one.windows) + (New-Window 'NUIDialog' 'Microsoft PowerPoint' @($plan.dialog) $true) }
  # A second after the deck came up.
  if ($plan.crashes) { $one | Add-Member -Force crashesAt ($Now + 1.5) }
  if (-not $plan.damaged) { $one.decks = @($one.decks) + $open }
  Save-World
}
