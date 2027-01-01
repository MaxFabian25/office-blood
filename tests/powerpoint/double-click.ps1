# Opens each deck as a double-click does and says which windows PowerPoint shows: its title, or a dialog with its words. Cancels a dialog and closes the deck.
param([string]$Dir, [string[]]$Folders)
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
$src = Get-Content -Raw "$PSScriptRoot\windows.ps1"; Invoke-Expression ($src.Substring(0, $src.IndexOf('foreach ($p in')))
if (@(Get-Process POWERPNT, EXCEL -ea 0).Count) { 'Office is open'; exit 3 }
$mine = $null
# The PowerPoint that opened a deck of this run. Its command line has the path of the deck. Another one is somebody else's.
function Find-Mine($deck) {
  if ($script:mine) { $p = Get-Process -Id $script:mine.pid -ea 0; if ($p -and "$($p.StartTime.ToUniversalTime().Ticks)" -eq $script:mine.started) { return $p } }
  $id = Get-CimInstance Win32_Process -Filter "Name='POWERPNT.EXE'" | ? { $_.CommandLine -and $_.CommandLine.IndexOf($deck, [StringComparison]::OrdinalIgnoreCase) -ge 0 } | select -First 1 -ExpandProperty ProcessId
  $p = if ($id) { Get-Process -Id $id -ea 0 }; if (-not $p) { return }
  $script:mine = @{ pid = $p.Id; started = "$($p.StartTime.ToUniversalTime().Ticks)" }; [IO.File]::WriteAllText("$Dir\powerpoint.json", (@{ powerpoint = $script:mine } | ConvertTo-Json)); $p
}
foreach ($f in ($Folders -split ',' | % { Get-ChildItem "$Dir\$_\*.pptx" | sort Name })) {
  Start-Process -FilePath $f.FullName; $seen = ''; $end = (Get-Date).AddSeconds(15)
  while ((Get-Date) -lt $end) {
    Start-Sleep -Milliseconds 400
    $p = Find-Mine $f.FullName; if (-not $p) { continue }
    $w = [Wn]::Of([uint32]$p.Id); $d = @($w | ? { $_ -match '\[(#32770|NUIDialog)\]' })
    if ($d.Count) {
      Start-Sleep -Milliseconds 500; $e = [Windows.Automation.AutomationElement]::FromHandle([IntPtr][int64]($d[0] -split ' ')[0])
      $kids = $e.FindAll('Descendants', [Windows.Automation.Condition]::TrueCondition)
      $seen = 'DIALOG ' + (@($kids | % { $_.Current.Name } | ? { $_ } | select -Unique) -join ' | ')
      $b = $kids | ? { $_.Current.ControlType.ProgrammaticName -eq 'ControlType.Button' -and $_.Current.Name -match 'Cancel|Annuller|Close|Luk|OK' } | select -Last 1
      if ($b) { $b.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke() }; Start-Sleep -Milliseconds 600; break
    }
    if ($w | ? { $_ -like "*PPTFrameClass*$($f.BaseName)*" }) { Start-Sleep -Milliseconds 1200; $w = [Wn]::Of([uint32]$p.Id); if (-not ($w | ? { $_ -match '\[(#32770|NUIDialog)\]' })) { $seen = 'OPEN ' + ($w -join ' ; '); break } }
  }
  "{0:HH:mm:ss} {1}: {2}" -f (Get-Date), $f.Name, $(if ($seen) { $seen } else { "NOTHING in 15 s: $($w -join ' ; ')" })
  try { $a = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application'); foreach ($x in @($a.Presentations)) { if ($x.FullName -eq $f.FullName) { $x.Saved = -1; $x.Close() } } } catch { "  close: $($_.Exception.Message)" }
  $x = $a = $null
}
[GC]::Collect(); [GC]::WaitForPendingFinalizers()
