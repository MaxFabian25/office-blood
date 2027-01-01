<#
The only file of this check that touches Office and Windows. `open.ps1` loads it, or the stand-in of the tests in its place. It
decides nothing: it starts, lists, reads and ends what it is told to, and throws when it gets no answer. For Windows PowerShell 5.1.
#>
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
namespace OfficeCheck {
  public class Window { public long Handle; public string Kind; public string Title; public bool OwnerWaits; }
  public static class Win {
    delegate bool Each(IntPtr window, IntPtr data);
    [DllImport("user32.dll")] static extern bool EnumWindows(Each each, IntPtr data);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent, Each each, IntPtr data);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr window);
    [DllImport("user32.dll")] static extern IntPtr GetWindow(IntPtr window, uint which);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr window, StringBuilder name, int size);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr window, StringBuilder text, int size);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr SendMessageTimeout(IntPtr window, uint message, IntPtr size, StringBuilder text, uint flags, uint wait, out IntPtr result);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr window, uint message, IntPtr a, IntPtr b);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern uint GetLongPathName(string path, StringBuilder full, uint size);
    [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(IntPtr window, uint what, ref Guid kind, [MarshalAs(UnmanagedType.IDispatch)] out object found);
    [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IFilter filter, out IFilter old);

    public static int ProcessOf(long window) {
      uint process; GetWindowThreadProcessId(new IntPtr(window), out process); return (int)process;
    }
    static string Kind(IntPtr window) { var s = new StringBuilder(256); GetClassName(window, s, 256); return s.ToString(); }
    // Every window that somebody can see, also one that belongs to another window. UI Automation puts those below their owner.
    public static List<Window> Of(int process) {
      var all = new List<Window>();
      EnumWindows((window, data) => {
        uint owner; GetWindowThreadProcessId(window, out owner);
        if (owner != process || !IsWindowVisible(window)) { return true; }
        var title = new StringBuilder(1024); GetWindowText(window, title, 1024);
        IntPtr above = GetWindow(window, 4);
        all.Add(new Window { Handle = window.ToInt64(), Kind = Kind(window), Title = title.ToString(), OwnerWaits = above != IntPtr.Zero && !IsWindowEnabled(above) });
        return true;
      }, IntPtr.Zero);
      return all;
    }
    public static List<string> Texts(long parent) {
      var all = new List<string>();
      EnumChildWindows(new IntPtr(parent), (window, data) => {
        IntPtr done; var text = new StringBuilder(4096);
        if (IsWindowVisible(window) && SendMessageTimeout(window, 13, new IntPtr(4096), text, 2, 1000, out done) != IntPtr.Zero && text.Length > 0) { all.Add(text.ToString()); }
        return true;
      }, IntPtr.Zero);
      return all;
    }
    // The same as Escape or the cross of a dialog.
    public static bool Cancel(long window) { return PostMessage(new IntPtr(window), 16, IntPtr.Zero, IntPtr.Zero); }
    public static string LongPath(string path) {
      var full = new StringBuilder(32768);
      return GetLongPathName(path, full, 32768) == 0 ? path : full.ToString();
    }
    public static object Running(string name) { return Marshal.GetActiveObject(name); }
    // A window of a workbook gives the object model of its own Excel, which the list of running objects may not have.
    public static object BookWindow(int process) {
      object found = null;
      EnumWindows((window, data) => {
        uint owner; GetWindowThreadProcessId(window, out owner);
        if (owner != process) { return true; }
        EnumChildWindows(window, (child, more) => {
          var dispatch = new Guid("00020400-0000-0000-C000-000000000046");
          if (Kind(child) == "EXCEL7") { AccessibleObjectFromWindow(child, 0xFFFFFFF0, ref dispatch, out found); }
          return found == null;
        }, IntPtr.Zero);
        return found == null;
      }, IntPtr.Zero);
      return found;
    }
    public static int WaitWhenBusy() { IFilter old; return CoRegisterMessageFilter(new Filter(), out old); }
  }
  [ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
  public interface IFilter {
    [PreserveSig] int HandleInComingCall(int kind, IntPtr caller, int tick, IntPtr info);
    [PreserveSig] int RetryRejectedCall(IntPtr callee, int tick, int kind);
    [PreserveSig] int MessagePending(IntPtr callee, int tick, int kind);
  }
  // Office refuses a call while it is busy. Asking again for 15 seconds is better than failing at once.
  public class Filter : IFilter {
    public int HandleInComingCall(int kind, IntPtr caller, int tick, IntPtr info) { return 0; }
    public int RetryRejectedCall(IntPtr callee, int tick, int kind) { return tick < 15000 ? 250 : -1; }
    public int MessagePending(IntPtr callee, int tick, int kind) { return 2; }
  }
}
'@
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
[void][OfficeCheck.Win]::WaitWhenBusy()

# Every PowerPoint and Excel. Windows sometimes gives an empty list of processes, and a real one has this PowerShell in it.
function Get-Programs {
  $all = @()
  foreach ($ask in 1, 2) {
    $all = @(Get-Process -ErrorAction SilentlyContinue)
    if (@($all | ForEach-Object { $_.Id }) -contains $PID) { break }
    $all = @()
  }
  if ($all.Count -eq 0) { throw 'Windows gave no list of processes' }
  $ours = @($all | Where-Object { $_.ProcessName -in 'POWERPNT', 'EXCEL' })
  $commands = @{}
  if ($ours.Count -gt 0) {
    try { foreach ($row in @(Get-CimInstance Win32_Process -Filter "Name='POWERPNT.EXE' OR Name='EXCEL.EXE'" -OperationTimeoutSec 10 -ErrorAction Stop)) { $commands[[int]$row.ProcessId] = [string]$row.CommandLine } } catch { }
  }
  foreach ($one in $ours) {
    # Windows tells nobody when the program of another user started. Such a program is never one of this check.
    $started = try { $one.StartTime.ToUniversalTime().Ticks.ToString() } catch { '' }
    if ($one.HasExited) { continue }
    [pscustomobject]@{ kind = $(if ($one.ProcessName -eq 'EXCEL') { 'Excel' } else { 'PowerPoint' }); id = [int]$one.Id; started = $started; command = [string]$commands[[int]$one.Id]; process = $one }
  }
}

# `process` holds the program itself and not only its number, so another one with the same number is never ended.
function Stop-Program($program) { $program.process.Kill() }

function Get-WindowOwner($handle) { [OfficeCheck.Win]::ProcessOf([long]$handle) }
function New-PowerPoint { New-Object -ComObject PowerPoint.Application }
function Get-RunningPowerPoint { [OfficeCheck.Win]::Running('PowerPoint.Application') }

function Get-RunningExcel([int]$id) {
  try {
    $excel = [OfficeCheck.Win]::Running('Excel.Application')
    if ((Get-WindowOwner $excel.Hwnd) -eq $id) { return $excel }
  } catch { }
  $window = [OfficeCheck.Win]::BookWindow($id)
  if ($null -eq $window) { throw 'it gives no way to ask it' }
  $window.Application
}

function Start-ByDoubleClick([string]$path) { Start-Process -FilePath $path }

function Get-Windows([int]$id) { foreach ($one in [OfficeCheck.Win]::Of($id)) { [pscustomobject]@{ handle = $one.Handle; kind = $one.Kind; title = $one.Title; ownerWaits = $one.OwnerWaits } } }
function Close-Dialog($handle) { [void][OfficeCheck.Win]::Cancel([long]$handle) }

# The words of a dialog. Office draws most of its own, and only UI Automation reads those.
function Read-Words($handle) {
  $words = New-Object Collections.Generic.List[string]
  try {
    $top = [Windows.Automation.AutomationElement]::FromHandle([IntPtr][long]$handle)
    foreach ($one in $top.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition)) { $words.Add([string]$one.Current.Name) }
  } catch { }
  foreach ($one in [OfficeCheck.Win]::Texts([long]$handle)) { $words.Add($one) }
  $words | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' } | Select-Object -Unique
}

function Get-LongPath([string]$path) { [OfficeCheck.Win]::LongPath($path) }

# The values below a key of the registry, or nothing where there is no such key. A key that can't be read throws.
function Get-Settings([string]$key) {
  if (-not (Test-Path -LiteralPath "Registry::$key" -ErrorAction Stop)) { return }
  $found = Get-Item -LiteralPath "Registry::$key" -ErrorAction Stop
  $values = @{}
  foreach ($name in $found.GetValueNames()) { $values[$name] = $found.GetValue($name) }
  $values
}
function Get-SettingKeys([string]$key) {
  if (-not (Test-Path -LiteralPath "Registry::$key" -ErrorAction Stop)) { return }
  foreach ($one in @(Get-ChildItem -LiteralPath "Registry::$key" -ErrorAction Stop)) { $one.Name }
}
