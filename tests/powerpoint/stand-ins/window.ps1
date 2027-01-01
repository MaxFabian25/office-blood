<#
Tries the part of `../office.ps1` that reads windows on a real one, without Office: a dialog above a window of the same program. It prints
what it read as JSON. With -Show it is that program.
#>
param([switch]$Show)
$ErrorActionPreference = 'Stop'
if ($Show) {
  Add-Type -AssemblyName System.Windows.Forms
  $form = New-Object Windows.Forms.Form -Property @{ Text = 'Window behind'; ShowInTaskbar = $false }
  $form.Add_Shown({ [void][Windows.Forms.MessageBox]::Show($form, 'Words of the dialog', 'Title of the dialog', 'OKCancel'); $form.Close() })
  # It never stays, whatever happens to the other side.
  $timer = New-Object Windows.Forms.Timer -Property @{ Interval = 30000 }
  $timer.Add_Tick({ [Environment]::Exit(1) })
  $timer.Start()
  [void]$form.ShowDialog()
  exit 0
}
. (Join-Path $PSScriptRoot '../office.ps1')
$other = Start-Process powershell.exe -PassThru -WindowStyle Hidden -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"", '-Show'
$null = $other.Handle
$dialog = $null
foreach ($try in 1..100) {
  $dialog = @(Get-Windows $other.Id | Where-Object { $_.kind -eq '#32770' })[0]
  if ($dialog) { break }
  Start-Sleep -Milliseconds 100
}
$words = @(Read-Words $dialog.handle)
Close-Dialog $dialog.handle
@{ title = $dialog.title; ownerWaits = $dialog.ownerWaits; words = $words; ended = $other.WaitForExit(10000) } | ConvertTo-Json -Compress
