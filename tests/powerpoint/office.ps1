# Everything of check.ps1 that touches Windows, PowerPoint and Excel. Nothing here decides anything, and nothing here ends a program. The
# tests give check.ps1 another file with the same functions, and it never mixes the two.
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Drawing, System.Runtime.WindowsRuntime
Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using Microsoft.Win32.SafeHandles;
namespace OfficeBlood {
  [ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
  public interface IOleMessageFilter {
    [PreserveSig] int HandleInComingCall(int callType, IntPtr caller, int tick, IntPtr info);
    [PreserveSig] int RetryRejectedCall(IntPtr callee, int tick, int rejectType);
    [PreserveSig] int MessagePending(IntPtr callee, int tick, int pendingType);
  }
  /// Asks a program that is busy again, for up to a minute, instead of failing at once.
  public class Patience : IOleMessageFilter {
    [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter filter, out IOleMessageFilter previous);
    static Patience registered;
    public static void Register() { IOleMessageFilter previous; registered = new Patience(); CoRegisterMessageFilter(registered, out previous); }
    public int HandleInComingCall(int callType, IntPtr caller, int tick, IntPtr info) { return 0; }
    public int RetryRejectedCall(IntPtr callee, int tick, int rejectType) { return rejectType != 2 || tick >= 60000 ? -1 : 200; }
    public int MessagePending(IntPtr callee, int tick, int pendingType) { return 2; }
  }
  public static class Desktop {
    delegate bool Visit(IntPtr window, IntPtr data);
    [StructLayout(LayoutKind.Sequential)] struct Box { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] static extern bool EnumWindows(Visit visit, IntPtr data);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr window);
    [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr window, out Box box);
    [DllImport("user32.dll")] static extern bool GetClientRect(IntPtr window, out Box box);
    [DllImport("user32.dll")] static extern int GetWindowLong(IntPtr window, int index);
    [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr window, IntPtr target, uint flags);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr window, StringBuilder text, int size);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr window, uint message, IntPtr a, IntPtr b);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
    public static long ProcessOf(long window) { uint id; GetWindowThreadProcessId(new IntPtr(window), out id); return id; }
    public static void Close(long window) { PostMessage(new IntPtr(window), 0x10, IntPtr.Zero, IntPtr.Zero); }
    static string ClassOf(IntPtr window) { var text = new StringBuilder(256); GetClassName(window, text, 256); return text.ToString(); }
    /// The windows that stand over a program or in its place. While a frame takes no input, every other window of some size is one.
    public static long[] Dialogs(long process) {
      var others = new List<IntPtr>(); var blocked = false;
      EnumWindows((window, data) => {
        if (ProcessOf(window.ToInt64()) != process || !IsWindowVisible(window)) { return true; }
        var name = ClassOf(window);
        if (name == "PPTFrameClass" || name == "MDIFrameClass" || name == "screenClass" || name == "MsoSplash") { blocked |= !IsWindowEnabled(window); }
        else { others.Add(window); }
        return true;
      }, IntPtr.Zero);
      var found = new List<long>();
      foreach (var window in others) {
        Box box; GetWindowRect(window, out box);
        if (box.Right - box.Left < 60 || box.Bottom - box.Top < 30) { continue; }
        var name = ClassOf(window);
        var isDialog = name == "#32770" || name == "NUIDialog" || name.StartsWith("bosa_sdm") || (GetWindowLong(window, -16) & 0xC00000) == 0xC00000;
        if (isDialog || blocked) { found.Add(window.ToInt64()); }
      }
      return found.ToArray();
    }
    /// What a window shows below its title, at twice its size, for a dialog that draws its words itself.
    public static byte[] Picture(long window) {
      Box box; GetClientRect(new IntPtr(window), out box);
      using (var plain = new Bitmap(Math.Max(1, box.Right - box.Left), Math.Max(1, box.Bottom - box.Top))) {
        using (var on = Graphics.FromImage(plain)) { var target = on.GetHdc(); PrintWindow(new IntPtr(window), target, 3); on.ReleaseHdc(target); }
        using (var large = new Bitmap(plain, plain.Width * 2, plain.Height * 2)) using (var to = new System.IO.MemoryStream()) {
          large.Save(to, System.Drawing.Imaging.ImageFormat.Png); return to.ToArray();
        }
      }
    }
  }
  public static class Files {
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern SafeFileHandle CreateFile(string name, uint access, uint share, IntPtr security, uint mode, uint flags, IntPtr template);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern uint GetFinalPathNameByHandle(SafeFileHandle file, StringBuilder path, uint size, uint flags);
    /// The one name of a folder, whichever short name or link somebody took for it.
    public static string Real(string path) {
      using (var file = CreateFile(path, 0, 7, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero)) {
        var text = new StringBuilder(32768);
        if (file.IsInvalid || GetFinalPathNameByHandle(file, text, 32768, 0) == 0) { throw new System.ComponentModel.Win32Exception(); }
        var real = text.ToString();
        return real.StartsWith(@"\\?\UNC\") ? @"\\" + real.Substring(8) : real.StartsWith(@"\\?\") ? real.Substring(4) : real;
      }
    }
  }
  public static class Running {
    [DllImport("ole32.dll")] static extern int GetRunningObjectTable(int reserved, out IRunningObjectTable table);
    [DllImport("ole32.dll")] static extern int CreateBindCtx(int reserved, out IBindCtx context);
    /// The document with exactly this path that a program has told Windows about. It starts and opens nothing.
    public static object Document(string path) {
      IRunningObjectTable table; IEnumMoniker all; IBindCtx context;
      Marshal.ThrowExceptionForHR(GetRunningObjectTable(0, out table)); table.EnumRunning(out all);
      Marshal.ThrowExceptionForHR(CreateBindCtx(0, out context));
      var one = new IMoniker[1];
      while (all.Next(1, one, IntPtr.Zero) == 0) {
        string name; object found;
        try { one[0].GetDisplayName(context, null, out name); } catch (Exception) { continue; }
        if (string.Equals(name, path, StringComparison.OrdinalIgnoreCase) && table.GetObject(one[0], out found) == 0) { return found; }
      }
      return null;
    }
  }
}
'@
[OfficeBlood.Patience]::Register()

function Get-Moment { [Environment]::TickCount -band 0x7FFFFFFF }
function Wait-Moment([int] $milliseconds) { Start-Sleep -Milliseconds $milliseconds }

function Get-ProcessList {
  foreach ($process in [Diagnostics.Process]::GetProcesses()) {
    $start = $null
    # Windows keeps the start of somebody else's process to itself.
    try { $start = $process.StartTime.ToUniversalTime().Ticks.ToString() } catch { }
    @{ id = $process.Id; name = $process.ProcessName.ToUpperInvariant(); start = $start }
  }
}
function Get-CommandLine([int] $id) { (Get-CimInstance Win32_Process -Filter "ProcessId=$id" -OperationTimeoutSec 20).CommandLine }
function Get-WindowProcess([long] $window) { [OfficeBlood.Desktop]::ProcessOf($window) }

function New-PowerPoint { New-Object -ComObject PowerPoint.Application }
function Get-RunningPowerPoint([string] $deck) {
  try { return [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') } catch [Runtime.InteropServices.COMException] { }
  $open = [OfficeBlood.Running]::Document($deck)
  if ($open) { $open.Application }
}
function Get-RunningExcel { [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') }
# Gives the process that Windows started for it, or nothing when Windows names none.
function Open-LikeDoubleClick([string] $file) {
  $process = [Diagnostics.Process]::Start((New-Object Diagnostics.ProcessStartInfo $file -Property @{ UseShellExecute = $true }))
  if (-not $process) { return }
  $start = $null
  try { $start = $process.StartTime.ToUniversalTime().Ticks.ToString() } catch { }
  if ($start) { @{ id = $process.Id; start = $start } }
}
function Clear-References {
  foreach ($one in $args) { if ($null -ne $one -and [Runtime.InteropServices.Marshal]::IsComObject($one)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($one) } }
  foreach ($round in 1, 2) { [GC]::Collect(); [GC]::WaitForPendingFinalizers() }
}

# Waits for an operation of the newer Windows interfaces, which PowerShell can't do itself.
function Wait-Operation($operation, [type] $result) {
  $waiter = [WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
  $task = $waiter.MakeGenericMethod($result).Invoke($null, @($operation))
  if (-not $task.Wait(10000)) { throw 'Windows needs too long' }
  $task.Result
}
function Read-Picture([byte[]] $picture) {
  [void][Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
  [void][Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime]
  [void][Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics, ContentType = WindowsRuntime]
  $reader = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
  if (-not $reader) { return }
  $memory = New-Object IO.MemoryStream (, $picture)
  $stream = [IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($memory)
  $decoder = Wait-Operation ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
  $bitmap = Wait-Operation ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
  (Wait-Operation ($reader.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])).Text
}

# Each dialog with its words: first what it tells a screen reader, and then what can be read in its picture.
function Get-Dialogs([int] $process) {
  $scope = [Windows.Automation.TreeScope]
  $kind = [Windows.Automation.AutomationElement]::ControlTypeProperty
  foreach ($window in [OfficeBlood.Desktop]::Dialogs($process)) {
    $title = ''
    $words = @()
    $buttons = @()
    try {
      $top = [Windows.Automation.AutomationElement]::FromHandle([IntPtr] $window)
      $title = $top.Current.Name
      $bar = @($top.FindAll($scope::Children, (New-Object Windows.Automation.PropertyCondition $kind, ([Windows.Automation.ControlType]::TitleBar))) | ForEach-Object { $_.FindAll($scope::Subtree, [Windows.Automation.Condition]::TrueCondition) } | ForEach-Object { $_.GetRuntimeId() -join '.' })
      foreach ($one in $top.FindAll($scope::Descendants, [Windows.Automation.Condition]::TrueCondition)) {
        if (-not $one.Current.Name -or $bar -contains ($one.GetRuntimeId() -join '.')) { continue }
        if ($one.Current.ControlType.Id -eq [Windows.Automation.ControlType]::Button.Id -or $one.Current.ClassName -match 'button') { $buttons += $one.Current.Name } else { $words += $one.Current.Name }
      }
    } catch { }
    try { $drawn = Read-Picture ([OfficeBlood.Desktop]::Picture($window)); $rest = $drawn; foreach ($name in $buttons) { $rest = $rest -replace [regex]::Escape($name), '' }; if ($rest -match '\p{L}{2}') { $words += "(in its picture) $drawn" } } catch { }
    @{ window = $window; title = $title; words = @($words | Select-Object -Unique) }
  }
}
function Close-Dialog([long] $window) { [OfficeBlood.Desktop]::Close($window) }

function Get-RealFolder([string] $folder) { [OfficeBlood.Files]::Real($folder) }
# The settings that decide about macros: of the user and the computer, of a policy, of Office in 32 and 64 bits, and of the copy of the
# registry that an installation from the web keeps.
function Get-OfficeSettings {
  $office = 'Microsoft\Office\16.0'
  $roots = "Software\$office", "Software\Policies\$office", 'Software\Policies\Microsoft\Cloud\Office\16.0', "Software\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\$office", "Software\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Wow6432Node\$office"
  foreach ($hive in 'CurrentUser', 'LocalMachine') {
    foreach ($view in 'Registry64', 'Registry32') {
      $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey($hive, $view)
      foreach ($root in $roots) {
        foreach ($part in 'PowerPoint\Security', 'Common\Security') {
          $key = $base.OpenSubKey("$root\$part")
          if (-not $key) { continue }
          $name = "$hive ($view)\$root\$part"
          foreach ($value in $key.GetValueNames()) { if ($value -eq 'VBAWarnings') { @{ key = $name; name = 'VBAWarnings'; value = $key.GetValue($value) } } }
          $trusted = $key.OpenSubKey('Trusted Locations')
          if (-not $trusted) { continue }
          foreach ($place in $trusted.GetSubKeyNames()) {
            @{ key = "$name\Trusted Locations\$place"; name = '' }
            $path = $trusted.OpenSubKey($place).GetValue('Path', $null, 'DoNotExpandEnvironmentNames')
            if ($null -ne $path) { @{ key = "$name\Trusted Locations\$place"; name = 'Path'; value = $path } }
          }
        }
      }
    }
  }
}
