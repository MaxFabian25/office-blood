# Ends the Excel that PowerPoint started for "Edit Data": the very processes that one.ps1 recorded, and only without a window.
param([string]$Dir)
$r = Get-Content -Raw (Join-Path $Dir 'powerpoint.json') | ConvertFrom-Json
for ($i = 0; $i -lt 6 -and (Get-Process EXCEL -ea 0); $i++) { Start-Sleep -Milliseconds 500 }
foreach ($p in @(Get-Process EXCEL -ea 0)) {
  $own = @($r.excel | ? { $_ -and $_.pid -eq $p.Id -and $_.started -eq "$($p.StartTime.ToUniversalTime().Ticks)" }).Count -eq 1
  if ($own -and $p.MainWindowHandle -eq 0) { Stop-Process -Id $p.Id; "ended own Excel $($p.Id)" } else { "left Excel $($p.Id) '$($p.MainWindowTitle)'" }
}
"Excel left: $(@(Get-Process EXCEL -ea 0).Count)"
