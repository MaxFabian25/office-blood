<#
The only place where `powerpoint.ps1` touches Windows, PowerPoint and Excel. Nothing here decides anything. The tests put
`stand-in/windows.ps1` in its place, which has the same functions.
#>
Add-Type -ReferencedAssemblies UIAutomationClient, UIAutomationTypes -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
namespace OfficeBlood {
  public class TopWindow { public long Handle; public string Class; public string Title; public bool OwnerWaits; }
  public static class Win {
    delegate bool Each(IntPtr window, IntPtr more);
    [DllImport("user32.dll")] static extern bool EnumWindows(Each each, IntPtr more);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent, Each each, IntPtr more);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr window);
    [DllImport("user32.dll")] static extern IntPtr GetWindow(IntPtr window, uint which);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr window, StringBuilder text, int size);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr window, StringBuilder text, int size);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr window, uint message, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
    static string Text(IntPtr window) { var s = new StringBuilder(4096); GetWindowText(window, s, s.Capacity); return s.ToString(); }
    public static int ProcessOf(long window) { uint process; GetWindowThreadProcessId(new IntPtr(window), out process); return (int)process; }
    /// The visible windows of a process.
    public static TopWindow[] Of(int process) {
      var found = new List<TopWindow>();
      EnumWindows((window, more) => {
        if (ProcessOf(window.ToInt64()) != process || !IsWindowVisible(window)) { return true; }
        var name = new StringBuilder(256); GetClassName(window, name, name.Capacity);
        var owner = GetWindow(window, 4);
        found.Add(new TopWindow { Handle = window.ToInt64(), Class = name.ToString(), Title = Text(window), OwnerWaits = owner != IntPtr.Zero && !IsWindowEnabled(owner) });
        return true;
      }, IntPtr.Zero);
      return found.ToArray();
    }
    /// The texts in a window. Office draws most of its dialogs itself, and only UI Automation sees the words in those.
    public static string[] Words(long handle) {
      var words = new List<string>();
      EnumChildWindows(new IntPtr(handle), (window, more) => { words.Add(Text(window)); return true; }, IntPtr.Zero);
      try {
        var all = System.Windows.Automation.AutomationElement.FromHandle(new IntPtr(handle)).FindAll(System.Windows.Automation.TreeScope.Descendants, System.Windows.Automation.Condition.TrueCondition);
        foreach (System.Windows.Automation.AutomationElement one in all) { words.Add(one.Current.Name); }
      } catch (Exception) { }
      var seen = new List<string>();
      foreach (var word in words) { var w = (word ?? "").Trim(); if (w != "" && !seen.Contains(w)) { seen.Add(w); } }
      return seen.ToArray();
    }
    /// What the cross of a window does, which answers no question with yes.
    public static void Close(long window) { PostMessage(new IntPtr(window), 0x10, IntPtr.Zero, IntPtr.Zero); }
  }
  [ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
  public interface IOleMessageFilter {
    [PreserveSig] int HandleInComingCall(int callType, IntPtr caller, int tick, IntPtr info);
    [PreserveSig] int RetryRejectedCall(IntPtr callee, int tick, int rejectType);
    [PreserveSig] int MessagePending(IntPtr callee, int tick, int pendingType);
  }
  /// Waits for an Office that is busy instead of failing at once.
  public class Patience : IOleMessageFilter {
    [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter filter, out IOleMessageFilter previous);
    static Patience registered;
    public static int Limit = 20000;
    public static int Register() { IOleMessageFilter previous; registered = new Patience(); return CoRegisterMessageFilter(registered, out previous); }
    public int HandleInComingCall(int callType, IntPtr caller, int tick, IntPtr info) { return 0; }
    public int RetryRejectedCall(IntPtr callee, int tick, int rejectType) { return tick >= Limit ? -1 : 200; }
    public int MessagePending(IntPtr callee, int tick, int pendingType) { return 2; }
  }
}
"@
if ([OfficeBlood.Patience]::Register() -ne 0) { throw "The filter for a busy PowerPoint didn't register." }

# Every PowerPoint and Excel. Windows can give an empty list by mistake, so this PowerShell has to be in it.
function Get-Programs {
  $all = @(Get-CimInstance Win32_Process -Filter "Name='POWERPNT.EXE' or Name='EXCEL.EXE' or ProcessId=$PID" -ErrorAction Stop)
  if (@($all | Where-Object { $_.ProcessId -eq $PID }).Count -ne 1) { throw 'Windows gave no list of its processes.' }
  foreach ($one in $all) {
    if ($one.ProcessId -eq $PID) { continue }
    [pscustomobject]@{ name = $one.Name -replace '\.EXE$', ''; id = [int]$one.ProcessId; started = [string]$one.CreationDate.ToUniversalTime().Ticks; command = [string]$one.CommandLine }
  }
}

function Get-Windows([int] $id) { foreach ($one in [OfficeBlood.Win]::Of($id)) { [pscustomobject]@{ handle = $one.Handle; class = $one.Class; title = $one.Title; ownerWaits = $one.OwnerWaits } } }
function Get-Words($window) { [OfficeBlood.Win]::Words($window.handle) }
function Close-Window($window) { [OfficeBlood.Win]::Close($window.handle) }
function Get-ProcessOf($handle) { [OfficeBlood.Win]::ProcessOf([long]$handle) }

function New-PowerPoint { New-Object -ComObject PowerPoint.Application }
# The PowerPoint that runs, or nothing.
function Get-PowerPoint { try { [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') } catch { } }
# The same for Excel.
function Get-Excel { try { [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') } catch { } }
# What a double-click does.
function Start-Deck([string] $path) { Start-Process -FilePath $path }

# Only with the ID of a process whose start time was compared just before.
function Stop-Program([int] $id) { Stop-Process -Id $id -Force }

# What the settings and policies say about macros, and the folders in which all of them run.
function Get-MacroSettings {
  $warnings = @(); $trusted = @()
  foreach ($root in 'HKCU:\Software\Policies\Microsoft\Office\16.0', 'HKLM:\Software\Policies\Microsoft\Office\16.0', 'HKCU:\Software\Microsoft\Office\16.0', 'HKLM:\Software\Microsoft\Office\16.0') {
    $key = "$root\PowerPoint\Security"
    if (Test-Path -LiteralPath $key) { $value = (Get-ItemProperty -LiteralPath $key).VBAWarnings; if ($null -ne $value) { $warnings += [int]$value } }
    foreach ($list in "$key\Trusted Locations", "$root\Common\Security\Trusted Locations") {
      if (-not (Test-Path -LiteralPath $list)) { continue }
      foreach ($one in @(Get-ChildItem -LiteralPath $list)) {
        $values = Get-ItemProperty -LiteralPath $one.PSPath
        $trusted += [pscustomobject]@{ path = [Environment]::ExpandEnvironmentVariables([string]$values.Path); below = $values.AllowSubFolders -eq 1 }
      }
    }
  }
  [pscustomobject]@{ warnings = $warnings; trusted = $trusted }
}

$clock = [Diagnostics.Stopwatch]::StartNew()
function Get-Clock { $clock.Elapsed.TotalSeconds }
function Wait-Seconds([double] $seconds) { Start-Sleep -Milliseconds ($seconds * 1000) }
