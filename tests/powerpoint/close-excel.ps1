# Ends the Excel that the job's PowerPoint started for "Edit Data": begun after it by automation, and without a window.
param([string]$Dir)
$r = Get-Content -Raw (Join-Path $Dir 'powerpoint.json') | ConvertFrom-Json
for ($i = 0; $i -lt 6 -and (Get-Process EXCEL -ea 0); $i++) { Start-Sleep -Milliseconds 500 }
foreach ($p in @(Get-Process EXCEL -ea 0)) {
  $c = (Get-CimInstance Win32_Process -Filter "ProcessId=$($p.Id)").CommandLine
  if ($p.StartTime.ToUniversalTime().Ticks -gt [long]$r.powerpoint.started -and $c -like '*/automation -Embedding*' -and $p.MainWindowHandle -eq 0) { Stop-Process -Id $p.Id; "ended own Excel $($p.Id)" } else { "left Excel $($p.Id) '$($p.MainWindowTitle)'" }
}
"Excel left: $(@(Get-Process EXCEL -ea 0).Count)"
