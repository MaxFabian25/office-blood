<#
The eyes and the hands of `open.ts`. It gets one line of JSON for each request on its standard input, and answers with one line of JSON.

It stops no program, and closes no deck and no workbook. It deletes nothing and overwrites nothing. It ends itself when its input ends, also when
PowerPoint keeps it waiting.

`open-test.ps1` loads its functions with a dot in front, which starts nothing.
#>
$ErrorActionPreference = 'Stop'

if (-not ('OfficeBlood.Screen' -as [type])) {
  Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
namespace OfficeBlood {
  public class Window {
    public long Handle; public uint Process; public string Class; public string Title; public string Kind;
  }
  public static class Screen {
    delegate bool Each(IntPtr window, IntPtr state);
    [StructLayout(LayoutKind.Sequential)] struct Rect { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] [return: MarshalAs(UnmanagedType.Bool)] static extern bool EnumWindows(Each each, IntPtr state);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr window);
    [DllImport("user32.dll")] static extern IntPtr GetWindow(IntPtr window, uint which);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr window, StringBuilder text, int size);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr window, StringBuilder text, int size);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string name, string title);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
    [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr window, out Rect rect);
    [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr window, IntPtr to, uint flags);
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();

    // A dialog has one of these classes, or keeps the window behind it from being used.
    static string KindOf(IntPtr window, string name, string title) {
      if (name == "#32770" || name == "NUIDialog" || name.StartsWith("bosa_sdm")) return "dialog";
      IntPtr owner = GetWindow(window, 4);
      if (owner != IntPtr.Zero && IsWindowVisible(owner) && !IsWindowEnabled(owner) && IsWindowEnabled(window)) return "dialog";
      // PowerPoint draws the offer to repair a deck inside of such a window, and also what it shows while a deck opens.
      if (name == "PPTFrameClass" && title == "PowerPoint" && FindWindowEx(window, IntPtr.Zero, "MDIClient", null) != IntPtr.Zero) return "bare";
      return "other";
    }
    public static List<Window> Windows(ICollection<int> processes) {
      var found = new List<Window>();
      bool whole = EnumWindows((window, state) => {
        uint process;
        GetWindowThreadProcessId(window, out process);
        if (!processes.Contains((int)process) || !IsWindowVisible(window)) return true;
        var name = new StringBuilder(256); var title = new StringBuilder(1024);
        GetClassName(window, name, 256); GetWindowText(window, title, 1024);
        found.Add(new Window { Handle = window.ToInt64(), Process = process, Class = name.ToString(), Title = title.ToString(), Kind = KindOf(window, name.ToString(), title.ToString()) });
        return true;
      }, IntPtr.Zero);
      if (!whole) throw new Exception("Windows didn't list all windows");
      return found;
    }
    /// What a window shows, twice as large, as a picture in memory. The window can lie behind others.
    public static byte[] Picture(long handle) {
      Rect rect;
      if (!GetWindowRect(new IntPtr(handle), out rect)) throw new Exception("The window is gone");
      int width = rect.Right - rect.Left, height = rect.Bottom - rect.Top;
      if (width < 200 || height < 60) throw new Exception("The window is too small to be read");
      using (var seen = new Bitmap(width, height)) {
        using (var g = Graphics.FromImage(seen)) {
          IntPtr to = g.GetHdc();
          bool printed = PrintWindow(new IntPtr(handle), to, 2);
          g.ReleaseHdc(to);
          if (!printed) throw new Exception("Windows gave no picture of the window");
        }
        int times = Math.Max(width, height) > 4000 ? 1 : 2;
        using (var large = new Bitmap(width * times, height * times)) {
          using (var g = Graphics.FromImage(large)) {
            g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
            g.DrawImage(seen, 0, 0, large.Width, large.Height);
          }
          var bytes = new MemoryStream();
          large.Save(bytes, System.Drawing.Imaging.ImageFormat.Png);
          return bytes.ToArray();
        }
      }
    }
  }

  public static class Shell {
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] struct Info {
      public int Size; public uint Mask; public IntPtr Window; public string Verb, File, Parameters, Folder; public int Show; public IntPtr Instance;
      public IntPtr List; public string Class; public IntPtr Key; public uint HotKey; public IntPtr Icon; public IntPtr Process;
    }
    [DllImport("shell32.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern bool ShellExecuteEx(ref Info info);
    /// What a double-click does. The name of the class keeps Windows from asking which program should open the file. 0, or the error of Windows.
    public static int DoubleClick(string file, string name) {
      // SEE_MASK_CLASSNAME, SEE_MASK_NOASYNC and SEE_MASK_FLAG_NO_UI. Without a verb, Windows takes the one of a double-click.
      var info = new Info { Mask = 0x1 | 0x100 | 0x400, File = file, Class = name, Show = 1 };
      info.Size = Marshal.SizeOf(typeof(Info));
      return ShellExecuteEx(ref info) ? 0 : Math.Max(1, Marshal.GetLastWin32Error());
    }
  }

  [ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
  public interface IOleMessageFilter {
    [PreserveSig] int HandleInComingCall(int callType, IntPtr caller, int tick, IntPtr info);
    [PreserveSig] int RetryRejectedCall(IntPtr callee, int tick, int rejectType);
    [PreserveSig] int MessagePending(IntPtr callee, int tick, int pendingType);
  }
  /// Waits for an Office that is busy, instead of failing at once.
  public class Patience : IOleMessageFilter {
    [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter filter, out IOleMessageFilter previous);
    static Patience registered;
    public static int Limit = 60000;
    public static void Register() { IOleMessageFilter previous; registered = new Patience(); CoRegisterMessageFilter(registered, out previous); }
    public int HandleInComingCall(int callType, IntPtr caller, int tick, IntPtr info) { return 0; }
    public int RetryRejectedCall(IntPtr callee, int tick, int rejectType) { return rejectType != 2 || tick >= Limit ? -1 : 200; }
    public int MessagePending(IntPtr callee, int tick, int pendingType) { return 2; }
  }

  /// The requests. When `open.ts` has ended, this process ends too, whatever it waits for.
  public static class Requests {
    public static readonly BlockingCollection<string> Lines = new BlockingCollection<string>();
    public static void Listen() {
      var from = new StreamReader(Console.OpenStandardInput(), new UTF8Encoding(false));
      var thread = new Thread(() => {
        try { string line; while ((line = from.ReadLine()) != null) Lines.Add(line); } catch (Exception) { }
        System.Diagnostics.Process.GetCurrentProcess().Kill();
      });
      thread.IsBackground = true;
      thread.Start();
    }
  }
}
'@
}

# ---- What can be seen

$programs = 'POWERPNT', 'EXCEL'

function Get-Look {
  $processes = @(Get-Process | Where-Object { $_.ProcessName -in $programs })
  # Windows can hide when a process started, and then nobody can tell it from another one that gets its number.
  $listed = @(foreach ($p in $processes) {
      $start = try { $p.StartTime.ToUniversalTime().Ticks.ToString() } catch { $null }
      [ordered]@{ name = $p.ProcessName.ToUpperInvariant(); id = $p.Id; start = $start }
    })
  $windows = @(if ($processes.Count -gt 0) {
      foreach ($w in [OfficeBlood.Screen]::Windows([int[]]@($processes | ForEach-Object { $_.Id }))) {
        # Office has windows for shadows and borders without a title.
        if ($w.Kind -eq 'other' -and $w.Title -eq '') { continue }
        [ordered]@{ handle = [string]$w.Handle; process = [int]$w.Process; kind = $w.Kind; title = $w.Title; class = $w.Class }
      }
    })
  [ordered]@{ processes = $listed; windows = $windows }
}

function Wait-Runtime($operation, [type] $type) {
  $method = [System.WindowsRuntimeSystemExtensions].GetMethods() |
    Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } |
    Select-Object -First 1
  $task = $method.MakeGenericMethod($type).Invoke($null, @($operation))
  if (-not $task.Wait(20000)) { throw 'The text recognition of Windows gave no answer' }
  $task.Result
}

# UI Automation gives nothing of what PowerPoint draws itself, so Windows also reads the words from a picture.
function Get-Words([long] $handle) {
  $words = New-Object Collections.ArrayList
  $why = $null
  try {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    [void][Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
    [void][Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType = WindowsRuntime]
    $stream = New-Object IO.MemoryStream (, [OfficeBlood.Screen]::Picture($handle))
    $decoder = Wait-Runtime ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync([IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($stream))) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bitmap = Wait-Runtime ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
    if (-not $engine) { throw 'Windows has no text recognition for the languages of this user' }
    $read = Wait-Runtime ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
    foreach ($line in $read.Lines) { [void]$words.Add([string]$line.Text) }
  } catch { $why = Get-Reason $_ }
  [ordered]@{ words = @($words); why = $why }
}

function Get-Names([long] $handle) {
  Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
  $root = [Windows.Automation.AutomationElement]::FromHandle([IntPtr]$handle)
  $all = $root.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition)
  $names = @(foreach ($x in $all) { $x.Current.Name }) | Where-Object { $_ } | Select-Object -Unique -First 40
  [ordered]@{ words = @($names); why = $null }
}

function Get-Reason($record) {
  $x = $record.Exception
  while ($x.InnerException) { $x = $x.InnerException }
  $x.Message
}

# ---- Macros

function Get-SecurityKeys {
  foreach ($root in 'HKCU:\Software', 'HKLM:\SOFTWARE', 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software') {
    foreach ($app in 'PowerPoint', 'Common') {
      "$root\Microsoft\Office\16.0\$app\Security"
      "$root\Policies\Microsoft\Office\16.0\$app\Security"
      "$root\Policies\Microsoft\Cloud\Office\16.0\$app\Security"
    }
  }
}

# A folder has many names, such as with "..", "/" or a short name. This gives the one that can be compared, or an error when it isn't certain.
function Get-FullPath([string] $path) {
  $whole = [Environment]::ExpandEnvironmentVariables($path)
  if ($whole -match '^[A-Za-z]:[\\/]' -and $whole -notmatch '%') { $whole = [IO.Path]::GetFullPath($whole) }
  if ($whole -notmatch '^[A-Za-z]:\\' -or $whole -match '[%~/]') { throw "Nobody knows where the folder $path is" }
  $whole.TrimEnd('\') + '\'
}

# Why it isn't certain that PowerPoint keeps the macros of a deck in this folder off, or nothing when it is.
function Get-MacroDoubt([string] $folder, [string[]] $keys = (Get-SecurityKeys)) {
  foreach ($key in $keys) {
    if (-not (Test-Path -LiteralPath $key)) { continue }
    $item = Get-Item -LiteralPath $key
    # 2 switches macros off and says so, and 4 switches them off. Without a value, PowerPoint does what 2 says. 3 runs signed ones.
    $value = $item.GetValue('VBAWarnings')
    if ($item.GetValueNames() -contains 'VBAWarnings' -and -not ($value -is [int] -and $value -in 2, 4)) { return "$key has VBAWarnings $value" }
    $trusted = Join-Path $key 'Trusted Locations'
    if (-not (Test-Path -LiteralPath $trusted)) { continue }
    foreach ($place in Get-ChildItem -LiteralPath $trusted) {
      $path = [string]$place.GetValue('Path')
      if ($path -eq '') { continue }
      if ((Get-FullPath $folder).StartsWith((Get-FullPath $path), [StringComparison]::OrdinalIgnoreCase)) { return "PowerPoint trusts the folder $path" }
    }
  }
}

# PowerPoint can keep the settings that it started with. So one doubt, at any look since the first click, stays.
$script:doubt = $null
function Update-Doubt([string] $folder) {
  if ($script:doubt) { return }
  $script:doubt = try { Get-MacroDoubt $folder } catch { "The settings can't be read: $(Get-Reason $_)" }
}

# ---- What PowerPoint does

function Invoke-DoubleClick([string] $path, [string] $class) { [OfficeBlood.Shell]::DoubleClick($path, $class) }

# As long as this is open, Windows lets nobody change, replace or move the file.
function Open-Held([string] $path) { [IO.File]::Open($path, 'Open', 'Read', 'Read') }

# Nothing may stand between the look and the double-click, so both are in one request. The file is let go right before the double-click, because
# PowerPoint opens a file that somebody else holds as read-only.
function Open-Deck($ask) {
  $class = if ($ask.path -like '*.pptm') { 'PowerPoint.ShowMacroEnabled.12' } else { 'PowerPoint.Show.12' }
  if (-not (Test-Path -LiteralPath $ask.path -PathType Leaf)) { return [ordered]@{ clicked = $false; why = 'file'; said = "Its copy isn't in the folder any more"; look = $null } }
  $held = Open-Held $ask.path
  try {
    if ((Get-FileHash -InputStream $held -Algorithm SHA256).Hash -ne $ask.sum) { return [ordered]@{ clicked = $false; why = 'file'; said = 'Somebody changed its copy'; look = $null } }
    Update-Doubt (Split-Path -Parent $ask.path)
    if ($ask.macros -and $script:doubt) { return [ordered]@{ clicked = $false; why = 'macros'; said = $script:doubt; look = $null } }
    $look = Get-Look
    if ($ask.first -and $look.processes.Count -gt 0) { return [ordered]@{ clicked = $false; why = 'running'; said = $null; look = $look } }
    if (@($look.windows | Where-Object { $_.kind -ne 'other' }).Count -gt 0) { return [ordered]@{ clicked = $false; why = 'windows'; said = $null; look = $look } }
  } finally { $held.Dispose() }
  $code = Invoke-DoubleClick $ask.path $class
  if ($code -ne 0) { return [ordered]@{ clicked = $false; why = 'file'; said = "Windows didn't open it: $((New-Object ComponentModel.Win32Exception $code).Message)"; look = $null } }
  [ordered]@{ clicked = $true; why = $null; said = $null; look = $null }
}

function Get-PowerPoint { [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application') }

function Get-Deck([string] $path) {
  foreach ($deck in (Get-PowerPoint).Presentations) { if ($deck.FullName -eq $path) { return $deck } }
}
function Get-OpenDeck([string] $path) {
  $deck = Get-Deck $path
  if (-not $deck) { throw "PowerPoint doesn't have the deck any more" }
  $deck
}

# The charts of a slide, also those in groups.
function Get-Charts($shapes) {
  foreach ($shape in $shapes) {
    if ($shape.Type -eq 6) { Get-Charts $shape.GroupItems } elseif ($shape.HasChart) { $shape }
  }
}

function Get-State($ask) {
  Update-Doubt (Split-Path -Parent $ask.path)
  [OfficeBlood.Patience]::Limit = 3000
  try {
    $deck = Get-Deck $ask.path
    if (-not $deck -or $deck.Windows.Count -eq 0) { return [ordered]@{ open = $false; said = $null } }
    $charts = @(foreach ($slide in $deck.Slides) { foreach ($shape in Get-Charts $slide.Shapes) { , @([int]$slide.SlideIndex, [int]$shape.Id) } })
    # From here, `Application.HWND` gives nothing, so the title of its window says which process has the deck.
    $caption = [string]$deck.Windows.Item(1).Caption
    $look = Get-Look
    $ids = @($look.windows | Where-Object { $caption -ne '' -and $_.class -eq 'PPTFrameClass' -and $_.title.StartsWith($caption, [StringComparison]::Ordinal) } | ForEach-Object { $_.process } | Select-Object -Unique)
    $process = if ($ids.Count -eq 1) { $look.processes | Where-Object { $_.id -eq $ids[0] } } else { $null }
    [ordered]@{ open = $true; slides = [int]$deck.Slides.Count; width = [double]$deck.PageSetup.SlideWidth; height = [double]$deck.PageSetup.SlideHeight; charts = $charts; readonly = $deck.ReadOnly -ne 0; look = $look; process = $process }
  } catch { [ordered]@{ open = $false; said = Get-Reason $_ } }
  finally { [OfficeBlood.Patience]::Limit = 60000 }
}

# PowerPoint overwrites a file without asking. So it writes to a name that nobody can guess, and Windows renames that only to a free name.
function Save-Picture($ask) {
  $own = Join-Path (Split-Path -Parent $ask.to) "$([guid]::NewGuid().ToString('N')).png"
  (Get-OpenDeck $ask.path).Slides.Item([int]$ask.slide).Export($own, 'PNG', [int]$ask.width, [int]$ask.height)
  try { [IO.File]::Move($own, $ask.to) }
  catch {
    if (-not (Test-Path -LiteralPath $ask.to)) { throw }
    throw "A file with its name was there already, so it is $(Split-Path -Leaf $own)"
  }
  @{}
}

function Get-Chart($ask) {
  $shapes = @(Get-Charts (Get-OpenDeck $ask.path).Slides.Item([int]$ask.slide).Shapes | Where-Object { $_.Id -eq $ask.shape })
  if ($shapes.Count -ne 1) { throw "PowerPoint has $($shapes.Count) charts with the number $($ask.shape) on slide $($ask.slide)" }
  $shapes[0].Chart
}

# A value with its kind, because JSON would make one thing of an error and a number.
function Write-Value($value) {
  if ($null -eq $value -or $value -is [DBNull]) { return , @('none', '') }
  if ($value -is [string]) { return , @('text', $value) }
  if ($value -is [bool]) { return , @('bool', $(if ($value) { 'true' } else { 'false' })) }
  if ($value -is [int]) { return , @('error', [string]$value) }
  if ($value -is [double] -or $value -is [decimal]) { return , @('number', ([double]$value).ToString('G17', [Globalization.CultureInfo]::InvariantCulture)) }
  return , @('error', $value.GetType().Name)
}

# "Edit Data", and then the cells behind it. Each area is one row or one column.
function Get-Cells($ask) {
  $data = (Get-Chart $ask).ChartData
  $data.Activate()
  $sheet = $null
  foreach ($x in $data.Workbook.Worksheets) { if ($x.Name -eq $ask.sheet) { $sheet = $x } }
  if (-not $sheet) { throw "The workbook has no sheet $($ask.sheet)" }
  $areas = @(foreach ($area in $ask.areas) {
      $block = $sheet.Range($area).Value2
      $values = New-Object Collections.ArrayList
      if ($block -is [array]) { foreach ($x in $block) { [void]$values.Add((Write-Value $x)) } } else { [void]$values.Add((Write-Value $block)) }
      , $values.ToArray()
    })
  [ordered]@{ areas = $areas }
}

function Get-Series($ask) {
  $all = (Get-Chart $ask).SeriesCollection()
  $count = [int]$all.Count
  $series = @(for ($i = 1; $i -le $count; $i++) {
      $one = $all.Item($i)
      [ordered]@{
        name = Write-Value $one.Name
        categories = @(foreach ($x in $one.XValues) { , (Write-Value $x) })
        values = @(foreach ($x in $one.Values) { , (Write-Value $x) })
      }
    })
  [ordered]@{ series = $series }
}

# ---- Requests

function Invoke-Request($ask) {
  switch ($ask.do) {
    'hello' { [ordered]@{ temp = (Get-Item -LiteralPath ([IO.Path]::GetTempPath())).FullName } }
    'look' { Get-Look }
    'words' { Get-Words ([long]$ask.handle) }
    'names' { Get-Names ([long]$ask.handle) }
    'click' { Open-Deck $ask }
    'state' { Get-State $ask }
    'picture' { Save-Picture $ask }
    'cells' { Get-Cells $ask }
    'series' { Get-Series $ask }
    default { throw "Nobody knows the request $($ask.do)" }
  }
}

function Get-Answer([string] $line) {
  $ask = $line | ConvertFrom-Json
  $answer = try { [ordered]@{ id = $ask.id; ok = $true; value = Invoke-Request $ask } }
  catch {
    $x = $_.Exception
    while ($x.InnerException) { $x = $x.InnerException }
    [ordered]@{ id = $ask.id; ok = $false; said = $x.Message; code = '0x{0:X8}' -f $x.HResult }
  }
  $answer | ConvertTo-Json -Compress -Depth 8
}

if ($MyInvocation.InvocationName -eq '.') { return }
[void][OfficeBlood.Screen]::SetProcessDPIAware()
[OfficeBlood.Patience]::Register()
$to = New-Object IO.StreamWriter ([Console]::OpenStandardOutput()), (New-Object Text.UTF8Encoding $false)
$to.AutoFlush = $true
[OfficeBlood.Requests]::Listen()
while ($true) { $to.WriteLine((Get-Answer ([OfficeBlood.Requests]::Lines.Take()))) }
