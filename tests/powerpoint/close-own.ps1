# Closes the empty frame of the PowerPoint that powerpoint.json of -Dir records, when it is that very process and has no deck open.
param([string]$Dir)
$r = Get-Content -Raw (Join-Path $Dir 'powerpoint.json') | ConvertFrom-Json
if (-not $r.powerpoint) { 'nothing recorded'; exit }
$p = Get-Process -Id $r.powerpoint.pid -ErrorAction SilentlyContinue
if (-not $p) { 'own PowerPoint is gone'; exit }
if ($p.ProcessName -ne 'POWERPNT' -or "$($p.StartTime.ToUniversalTime().Ticks)" -ne $r.powerpoint.started) { 'another process'; exit }
if (@(Get-Process POWERPNT).Count -ne 1) { 'a second PowerPoint, left alone'; exit }
$a = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
$n = $a.Presentations.Count; $a = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
if ($n -ne 0) { "$n decks open, left alone"; exit }
[void]$p.CloseMainWindow(); "closed the empty frame: $($p.WaitForExit(10000))"
