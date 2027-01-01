<#
Runs steps in one hidden Excel of its own and writes what it finds to result.json beside the job. `excel.ts` starts it.

A step is {"open": file} with any of
  "read":  ["Sheet!A1"]  the value, text, formula, number format and lock of single cells,
  "cells": file          every cell of every sheet, one line of JSON for each,
  "save":  file          where Excel saves the workbook, with "format" 51 (.xlsx) or 52 (.xlsm),
  "do":    script        PowerShell that gets $xl and $wb before the rest is read, and whose output is kept,
or {"new": true} in place of "open" for an empty workbook.

With "keep" in the job, Excel calculates nothing, so every cell has the result that its file holds.

An Excel that the user has open is another process, and this script never touches it.
#>
param([Parameter(Mandatory = $true)] [string] $Job)
$ErrorActionPreference = "Stop"
$dir = Split-Path -Parent $Job
$spec = Get-Content -Raw -Encoding UTF8 -LiteralPath $Job | ConvertFrom-Json
Set-Content -LiteralPath (Join-Path $dir "ps.pid") -Value $PID
$result = [ordered]@{ ok = $false; error = $null; excel = $null; steps = New-Object Collections.ArrayList }
Add-Type -TypeDefinition @"
using System;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
namespace OfficeBlood {
  public static class Window {
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
  }
  [ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
  public interface IOleMessageFilter {
    [PreserveSig] int HandleInComingCall(int callType, IntPtr caller, int tick, IntPtr info);
    [PreserveSig] int RetryRejectedCall(IntPtr callee, int tick, int rejectType);
    [PreserveSig] int MessagePending(IntPtr callee, int tick, int pendingType);
  }
  /// Waits for an Excel that is busy, for up to two minutes, instead of failing at once.
  public class Patience : IOleMessageFilter {
    [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter filter, out IOleMessageFilter previous);
    static Patience registered;
    public static int Limit = 120000;
    public static int Register() { IOleMessageFilter previous; registered = new Patience(); return CoRegisterMessageFilter(registered, out previous); }
    public int HandleInComingCall(int callType, IntPtr caller, int tick, IntPtr info) { return 0; }
    public int RetryRejectedCall(IntPtr callee, int tick, int rejectType) { return rejectType != 2 || tick >= Limit ? -1 : 200; }
    public int MessagePending(IntPtr callee, int tick, int pendingType) { return 2; }
  }
  /// Writes a block of cells as lines of JSON: sheet, row, column, type, value, formula.
  public static class Cells {
    static object At(object block, int r, int c) { var many = block as object[,]; return many == null ? block : many[r, c]; }
    static void Quote(StringBuilder s, string text) {
      s.Append('"');
      foreach (char c in text) {
        if (c == '"' || c == '\\') { s.Append('\\').Append(c); }
        else if (c < 32 || c > 126) { s.Append("\\u").Append(((int)c).ToString("x4")); }
        else { s.Append(c); }
      }
      s.Append('"');
    }
    public static long Write(TextWriter to, int sheet, int row, int column, object values, object formulas) {
      var many = values as object[,];
      int rows = many == null ? 1 : many.GetLength(0), columns = many == null ? 1 : many.GetLength(1);
      long count = 0;
      for (int r = 1; r <= rows; r++) for (int c = 1; c <= columns; c++) {
        object v = At(values, r, c), f = At(formulas, r, c);
        string formula = f as string;
        bool computed = formula != null && formula.StartsWith("=");
        if (v == null && !computed) { continue; }
        var s = new StringBuilder();
        s.Append('[').Append(sheet).Append(',').Append(row + r - 2).Append(',').Append(column + c - 2).Append(',');
        if (v == null) { s.Append("\"none\",null"); }
        else if (v is double) { s.Append("\"number\",").Append(((double)v).ToString("G17", CultureInfo.InvariantCulture)); }
        else if (v is bool) { s.Append("\"bool\",").Append((bool)v ? "true" : "false"); }
        else if (v is int) { s.Append("\"error\",").Append((int)v + 2146828288); }
        else { s.Append("\"text\","); Quote(s, Convert.ToString(v, CultureInfo.InvariantCulture)); }
        s.Append(',');
        if (computed) { Quote(s, formula.Substring(1)); } else { s.Append("null"); }
        s.Append(']');
        to.Write(s.Append('\n').ToString());
        count++;
      }
      return count;
    }
  }
}
"@

function Get-Reason($record) { if ($record.Exception.InnerException) { $record.Exception.InnerException.Message } else { $record.Exception.Message } }

# Excel takes CorruptLoad only by name. It first opens the file normally, then tries to repair it. Without a password and
# without ReadOnly, a file that has one makes Excel ask for it on the desktop and wait.
function Open-Book($xl, [string] $path, $seen) {
  $names = [string[]]@('Filename', 'UpdateLinks', 'ReadOnly', 'IgnoreReadOnlyRecommended', 'AddToMru', 'CorruptLoad', 'Password', 'WriteResPassword')
  foreach ($mode in @(@('normal', 0), @('repair', 1))) {
    $values = [object[]]@([string]$path, [int]0, [bool]$true, [bool]$true, [bool]$false, [int]$mode[1], [string]'none', [string]'none')
    $books = $xl.Workbooks
    try { $wb = $books.GetType().InvokeMember('Open', [Reflection.BindingFlags]::InvokeMethod, $null, $books, $values, $null, $null, $names); $seen.load = $mode[0]; return $wb }
    catch { $seen.why = Get-Reason $_ }
  }
  $seen.load = 'refused'
}

function Get-Sheets($wb) {
  foreach ($ws in $wb.Worksheets) {
    [ordered]@{
      name = $ws.Name; used = $ws.UsedRange.Address($false, $false); charts = $ws.ChartObjects().Count; pivots = $ws.PivotTables().Count
      rules = $ws.Cells.FormatConditions.Count; comments = $ws.Comments.Count; sparklines = $ws.Cells.SparklineGroups.Count; shapes = $ws.Shapes.Count
      tables = @(foreach ($t in $ws.ListObjects) { [ordered]@{ name = $t.Name; area = $t.Range.Address($false, $false); columns = @(foreach ($c in $t.ListColumns) { $c.Name }) } })
    }
  }
}

function Write-Cells($wb, [string] $path) {
  $to = New-Object IO.StreamWriter $path, $false, (New-Object Text.UTF8Encoding $false)
  $skipped = @()
  try {
    $i = 0
    foreach ($ws in $wb.Worksheets) {
      $used = $ws.UsedRange; $row = $used.Row; $column = $used.Column; $rows = $used.Rows.Count; $columns = $used.Columns.Count
      if ([double]$rows * $columns -gt 6000000) { $skipped += $ws.Name; $i++; continue }
      $step = [Math]::Max(1, [Math]::Floor(300000 / $columns))
      for ($r = 0; $r -lt $rows; $r += $step) {
        $block = $ws.Range($ws.Cells.Item($row + $r, $column), $ws.Cells.Item($row + [Math]::Min($rows, $r + $step) - 1, $column + $columns - 1))
        [void][OfficeBlood.Cells]::Write($to, $i, $row + $r, $column, $block.Value2, $block.Formula)
      }
      $i++
    }
  } finally { $to.Close() }
  return $skipped
}

function Invoke-Step($xl, $step) {
  $seen = [ordered]@{ load = $null }
  $script:wb = if ($step.new) { $xl.Workbooks.Add() } else { Open-Book $xl $step.open $seen }
  if (-not $script:wb) { return $seen }
  $wb = $script:wb
  if ($step.do) { $seen.did = @(& ([ScriptBlock]::Create($step.do))) }
  $seen.macros = $wb.HasVBProject; $seen.slicers = $wb.SlicerCaches.Count
  $links = $wb.LinkSources(1); $seen.links = @(foreach ($link in $links) { [string]$link })
  $seen.names = @(foreach ($n in $wb.Names) { [ordered]@{ name = $n.Name; refers = [string]$n.RefersTo } })
  $seen.sheets = @(Get-Sheets $wb)
  if ($step.read) {
    $seen.read = [ordered]@{}
    foreach ($ref in $step.read) {
      $at = $ref.LastIndexOf("!"); $cell = $wb.Worksheets.Item($ref.Substring(0, $at)).Range($ref.Substring($at + 1))
      $seen.read[$ref] = [ordered]@{ value = $cell.Value2; text = $cell.Text; formula = $cell.Formula; formula2 = $cell.Formula2; format = $cell.NumberFormat; locked = $cell.Locked; array = $cell.HasArray; spills = $cell.HasSpill }
    }
  }
  if ($step.cells) { $seen.skipped = @(Write-Cells $wb $step.cells) }
  if ($step.save) { $wb.SaveAs($step.save, [int]$step.format) }
  return $seen
}

$xl = $null; $wb = $null; $still = $null; $excelPid = 0
try {
  if ([OfficeBlood.Patience]::Register() -ne 0) { throw "The filter for a busy Excel didn't register." }
  $xl = New-Object -ComObject Excel.Application
  $p = [uint32]0; [void][OfficeBlood.Window]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$p); $excelPid = [int]$p
  Set-Content -LiteralPath (Join-Path $dir "excel.pid") -Value $excelPid
  if ($spec.logs) { try { [void](& $spec.logs -Dir $dir -Record) } catch { } }
  $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false; $xl.AskToUpdateLinks = $false
  # No macro of an opened file runs.
  $xl.EnableEvents = $false; $xl.AutomationSecurity = 3
  $result.excel = "$($xl.Version).$($xl.Build)"
  # Excel takes the way it calculates from the first workbook, so this one stays open. In the folder of the job, `excel.ts` finds what Excel keeps about it.
  if ($spec.keep) { $still = $xl.Workbooks.Add(); $xl.Calculation = -4135; $still.SaveAs((Join-Path $dir "still.xlsx"), 51) }
  $kept = if ($still) { $still.Name } else { "" }
  foreach ($step in $spec.steps) {
    try { $done = Invoke-Step $xl $step }
    catch { $done = [ordered]@{ load = 'failed'; why = Get-Reason $_; line = $_.InvocationInfo.ScriptLineNumber } }
    # A file can end Excel itself, and then each question to it fails. `excel.ts` starts another one for the files after it.
    $lives = $false
    try { foreach ($left in @($xl.Workbooks)) { if ($left.Name -eq $kept) { continue }; try { $left.Close($false) } catch { } }; $lives = [bool]$xl.Build } catch { }
    $left = $null; $wb = $null; $Error.Clear()
    [void]$result.steps.Add($done)
    if (-not $lives) { $done.load = 'failed'; $done.why = "Excel ended."; break }
  }
  $result.ok = $true
} catch { $result.error = "$(Get-Reason $_) (line $($_.InvocationInfo.ScriptLineNumber))" }
finally {
  [OfficeBlood.Patience]::Limit = 10000
  if ($wb) { try { $wb.Close($false) } catch { }; try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($wb) } catch { } }
  if ($still) { try { $still.Close($false) } catch { } }
  $still = $null; $wb = $null; $Error.Clear()
  # Excel can crash when it is released before the objects that hang on it.
  for ($i = 0; $i -lt 2; $i++) { [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
  if ($xl) { try { $xl.Quit() } catch { }; try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl) } catch { } }
  $xl = $null
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
  if ($excelPid) {
    $deadline = (Get-Date).AddSeconds(15)
    while ((Get-Process -Id $excelPid -ErrorAction SilentlyContinue) -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 300 }
    $left = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
    if ($left -and $left.ProcessName -eq 'EXCEL') { try { Stop-Process -Id $excelPid -Force } catch { }; [void]$left.WaitForExit(60000) }
    if ($spec.logs) { try { $result.logs = & $spec.logs -Dir $dir | ConvertFrom-Json } catch { } }
  }
  [IO.File]::WriteAllText((Join-Path $dir "result.json"), ($result | ConvertTo-Json -Depth 10), (New-Object Text.UTF8Encoding $false))
}
