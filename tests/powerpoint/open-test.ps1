<#
Tests `open.ps1` in Windows PowerShell, with stand-ins for PowerPoint and Excel. Run it after each change to `open.ps1`:

  powershell.exe -NoProfile -ExecutionPolicy Bypass -File open-test.ps1

It starts no Office, clicks on nothing and changes no settings. Its windows lie outside of the screen and never take the keyboard.
#>
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\open.ps1"
[void][OfficeBlood.Screen]::SetProcessDPIAware()

$script:bad = 0
function Assert-Same([string] $what, $expected, $found) {
  $a = ConvertTo-Json -InputObject $expected -Compress -Depth 8
  $b = ConvertTo-Json -InputObject $found -Compress -Depth 8
  if ($a -ceq $b) { "ok    $what" } else { $script:bad++; "WRONG $what`n  expected $a`n  found    $b" }
}
function Assert-Like([string] $what, [string] $pattern, [string] $found) {
  if ($found -like $pattern) { "ok    $what" } else { $script:bad++; "WRONG $what`n  expected $pattern`n  found    $found" }
}

# ---- Windows with the classes of Office

Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
namespace OfficeBlood {
  public static class Stage {
    delegate IntPtr Proc(IntPtr window, uint message, IntPtr a, IntPtr b);
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] struct Kind {
      public uint Style; public Proc Proc; public int Extra, More; public IntPtr Instance, Icon, Cursor, Brush; public string Menu, Name;
    }
    [StructLayout(LayoutKind.Sequential)] struct Message { public IntPtr Window; public uint Id; public IntPtr A, B; public uint Time; public int X, Y; }
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern ushort RegisterClass(ref Kind kind);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr CreateWindowEx(uint more, string name, string title, uint style, int x, int y, int width, int height, IntPtr parent, IntPtr menu, IntPtr instance, IntPtr data);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr DefWindowProc(IntPtr window, uint message, IntPtr a, IntPtr b);
    [DllImport("user32.dll")] static extern int GetMessage(out Message message, IntPtr window, uint from, uint to);
    [DllImport("user32.dll")] static extern IntPtr DispatchMessage(ref Message message);
    [DllImport("user32.dll")] static extern bool EnableWindow(IntPtr window, bool enabled);
    static readonly Dictionary<IntPtr, string> texts = new Dictionary<IntPtr, string>();
    static readonly Proc proc = Answer;
    static IntPtr Answer(IntPtr window, uint message, IntPtr a, IntPtr b) {
      string text;
      // WM_ERASEBKGND with the place to draw, which `PrintWindow` asks for too.
      if (message == 0x14 && texts.TryGetValue(window, out text)) {
        using (var g = Graphics.FromHdc(a)) using (var font = new Font("Segoe UI", 12)) {
          g.Clear(Color.White);
          g.DrawString(text, font, Brushes.Black, new RectangleF(40, 60, 420, 300));
        }
        return new IntPtr(1);
      }
      return DefWindowProc(window, message, a, b);
    }
    static IntPtr Show(string name, string title, string text, IntPtr owner) {
      // WS_EX_NOACTIVATE and WS_EX_TOOLWINDOW, and WS_POPUP, WS_VISIBLE and WS_CAPTION.
      IntPtr window = CreateWindowEx(0x08000080, name, title, 0x90C00000, -4000, -4000, 520, 400, owner, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
      if (window == IntPtr.Zero) throw new Exception("No window of the class " + name);
      if (text != null) texts[window] = text;
      return window;
    }
    public static long[] Open(string offer) {
      var found = new long[6]; Exception wrong = null;
      var ready = new ManualResetEvent(false);
      var thread = new Thread(() => {
        try {
          foreach (string name in new[] { "PPTFrameClass", "NUIDialog", "XLMAIN", "Other" }) {
            var kind = new Kind { Proc = proc, Name = name };
            RegisterClass(ref kind);
          }
          IntPtr deck = Show("PPTFrameClass", "24-deck-from-nothing - PowerPoint", null, IntPtr.Zero);
          IntPtr bare = Show("PPTFrameClass", "PowerPoint", null, IntPtr.Zero);
          texts[bare] = offer;
          CreateWindowEx(0, "MDIClient", "", 0x40000000, 0, 0, 10, 10, bare, IntPtr.Zero, IntPtr.Zero, new Client().Pin());
          IntPtr dialog = Show("NUIDialog", "Microsoft Excel", "Cannot update links", IntPtr.Zero);
          IntPtr book = Show("XLMAIN", "Chart - Excel", null, IntPtr.Zero);
          IntPtr modal = Show("Other", "Something new", null, book);
          EnableWindow(book, false);
          IntPtr start = Show("PPTFrameClass", "PowerPoint", null, IntPtr.Zero);
          found = new[] { deck.ToInt64(), bare.ToInt64(), dialog.ToInt64(), book.ToInt64(), modal.ToInt64(), start.ToInt64() };
        } catch (Exception x) { wrong = x; }
        ready.Set();
        Message message;
        while (wrong == null && GetMessage(out message, IntPtr.Zero, 0, 0) > 0) DispatchMessage(ref message);
      });
      thread.IsBackground = true;
      thread.Start();
      ready.WaitOne();
      if (wrong != null) throw wrong;
      return found;
    }
    class Client {
      public IntPtr Menu = IntPtr.Zero; public uint First = 1;
      // The class MDIClient wants to know its menu and the number of its first child.
      public IntPtr Pin() {
        IntPtr at = Marshal.AllocHGlobal(16);
        Marshal.WriteIntPtr(at, Menu); Marshal.WriteInt32(at, 8, (int)First);
        return at;
      }
    }
  }
}
'@

$offer = "PowerPoint found a problem with content in Damaged walnut winter wizard.pptx. PowerPoint can attempt to repair the presentation."
$handles = [OfficeBlood.Stage]::Open($offer)
$kinds = @{}
foreach ($w in [OfficeBlood.Screen]::Windows([int[]]@($PID))) { $kinds[$w.Handle] = $w.Kind }
Assert-Same 'the kind of each window' @('other', 'bare', 'dialog', 'other', 'dialog', 'other') @($handles | ForEach-Object { $kinds[$_] })

$words = Get-Words $handles[1]
Assert-Like 'the words of an offer that PowerPoint draws itself' '*Damaged walnut winter wizard*repair*' ($words.words -join ' ')
Assert-Like 'the words of a dialog' '*Cannot update links*' ((Get-Words $handles[2]).words -join ' ')
Assert-Like 'a window that is gone' '*gone*' (Get-Words 1).why

Assert-Like 'the name of a dialog' '*' ((Get-Names $handles[2]).words -join ' ')

$programs = @((Get-Process -Id $PID).ProcessName)
$look = Get-Look
$own = @($look.processes | Where-Object { $_.id -eq $PID })
Assert-Same 'the start of a process' (Get-Process -Id $PID).StartTime.ToUniversalTime().Ticks.ToString() $own[0].start
Assert-Same 'its windows with a title' 6 @($look.windows | Where-Object { $_.process -eq $PID -and $_.title -ne 'Default IME' }).Count

# ---- Macros

$settings = @{}
function Test-Path { param([string] $LiteralPath, $PathType) if ($PathType) { $true } else { $settings.ContainsKey($LiteralPath) } }
function Get-Item { param([string] $LiteralPath) $settings[$LiteralPath] }
function Get-ChildItem { param([string] $LiteralPath) $settings[$LiteralPath] }
function New-Key([hashtable] $values) {
  [pscustomobject]@{ Values = $values } |
    Add-Member -PassThru ScriptMethod GetValue { param($name) $this.Values[$name] } |
    Add-Member -PassThru ScriptMethod GetValueNames { @($this.Values.Keys) }
}
$folder = 'C:\Users\somebody\Temp\office-blood-decks-x'
Assert-Same 'macros without any setting' $null (Get-MacroDoubt $folder)
foreach ($case in @(2, $false), @(4, $false), @(1, $true), @(3, $true), @('2', $true), @($null, $true)) {
  $settings = @{ 'K' = New-Key @{ VBAWarnings = $case[0] } }
  Assert-Same "VBAWarnings $($case[0]) as $(if ($null -ne $case[0]) { $case[0].GetType().Name })" $case[1] ([bool](Get-MacroDoubt $folder @('K')))
}
foreach ($case in @('C:\Users\somebody\temp\', $true), @('C:\', $true), @('C:\Users\somebody\Tem', $false), @('D:\', $false), @('', $false),
  @('C:\Users\nobody\..\somebody\temp', $true), @('C:/Users/somebody/temp/', $true), @('C:\Users\nobody\..\somebody\temp2', $false)) {
  $settings = @{ 'K' = New-Key @{}; 'K\Trusted Locations' = New-Key @{ Path = $case[0] } }
  Assert-Same "the trusted folder '$($case[0])'" $case[1] ([bool](Get-MacroDoubt $folder @('K')))
}

foreach ($path in '\\server\share', '\\?\C:\Users', '%NoSuchName%\x', 'D:\NOSUCH~1', 'Users') {
  $settings = @{ 'K' = New-Key @{}; 'K\Trusted Locations' = New-Key @{ Path = $path } }
  $script:doubt = $null
  function Get-SecurityKeys { 'K' }
  Update-Doubt $folder
  Assert-Like "the trusted folder '$path', which can't be compared" "*Nobody knows where*" $script:doubt
}
$script:doubt = $null

# ---- The double-click

$programs = @('no-such-program')
$clicks = New-Object Collections.ArrayList
function Invoke-DoubleClick([string] $path, [string] $class) { [void]$clicks.Add("$class $path"); $script:clickCode }
$clickCode = 0
$settings = @{}
function Open-Held([string] $path) { New-Object IO.MemoryStream }
function Get-FileHash { param($InputStream, $Algorithm) @{ Hash = 'AB' } }
function New-Click([string] $file, [bool] $macros, [bool] $first, [string] $sum = 'ab') { [pscustomobject]@{ path = "$folder\$file"; sum = $sum; macros = $macros; first = $first } }
Assert-Same 'a click' $true (Open-Deck (New-Click '24.pptx' $false $true)).clicked
Assert-Same 'a click on a deck with macros' $true (Open-Deck (New-Click '18.pptm' $true $false)).clicked
Assert-Same 'the classes' @("PowerPoint.Show.12 $folder\24.pptx", "PowerPoint.ShowMacroEnabled.12 $folder\18.pptm") @($clicks)
$clickCode = 2
Assert-Same 'a click that Windows refuses' 'file' (Open-Deck (New-Click '24.pptx' $false $false)).why
$clickCode = 0
$clicks.Clear()
Assert-Same 'a click on a copy that somebody changed' 'Somebody changed its copy' (Open-Deck (New-Click '24.pptx' $false $false 'cd')).said
$programs = @((Get-Process -Id $PID).ProcessName)
Assert-Same 'a click while Office runs already' 'running' (Open-Deck (New-Click '24.pptx' $false $true)).why
Assert-Same 'a click while a dialog is open' 'windows' (Open-Deck (New-Click '24.pptx' $false $false)).why
$programs = @('no-such-program')
# The settings were open once, so PowerPoint may have kept them.
$settings = @{ 'K' = New-Key @{ VBAWarnings = 1 } }
Assert-Same 'macros that may run' 'macros' (Open-Deck (New-Click '18.pptm' $true $false)).why
$settings = @{}
Assert-Same 'macros that could run before' 'macros' (Open-Deck (New-Click '18.pptm' $true $false)).why
Assert-Same 'nothing was clicked' 0 $clicks.Count
foreach ($name in 'Test-Path', 'Get-Item', 'Get-ChildItem', 'Get-FileHash') { Remove-Item "function:$name" }

# A save while it looks at the windows, with a real file.
. "$PSScriptRoot\open.ps1"
function Get-SecurityKeys { }
$copy = Join-Path ([IO.Path]::GetTempPath()) "office-blood-test-$([guid]::NewGuid().ToString('N')).pptx"
[IO.File]::WriteAllText($copy, 'checked')
function Get-Look {
  $script:saved = try { [IO.File]::WriteAllText($copy, 'saved'); $true } catch { $false }
  [ordered]@{ processes = @(); windows = @() }
}
function Invoke-DoubleClick([string] $path, [string] $class) {
  # PowerPoint has to be able to write to it.
  $file = [IO.File]::Open($path, 'Open', 'ReadWrite', 'None')
  $script:given = (New-Object IO.StreamReader $file).ReadToEnd()
  $file.Dispose()
  0
}
$sum = (Get-FileHash -LiteralPath $copy -Algorithm SHA256).Hash.ToLowerInvariant()
Assert-Same 'a click with a real file' $true (Open-Deck ([pscustomobject]@{ path = $copy; sum = $sum; macros = $false; first = $true })).clicked
Assert-Same 'a save between the check and the click' @($false, 'checked') @($saved, $given)
[IO.File]::WriteAllText($copy, 'changed')
Assert-Same 'a save before the check' 'Somebody changed its copy' (Open-Deck ([pscustomobject]@{ path = $copy; sum = $sum; macros = $false; first = $true })).said
Assert-Same 'what somebody saved' 'changed' ([IO.File]::ReadAllText($copy))
Remove-Item -LiteralPath $copy
. "$PSScriptRoot\open.ps1"

# ---- PowerPoint

function New-Fake([hashtable] $values, [hashtable] $methods = @{}) {
  $fake = [pscustomobject]$values
  foreach ($name in $methods.Keys) { $fake | Add-Member ScriptMethod $name $methods[$name] }
  $fake
}
# A list of Office counts from 1.
function New-List($items) {
  $list = New-Object Collections.ArrayList
  foreach ($x in $items) { [void]$list.Add($x) }
  Add-Member -Force -InputObject $list ScriptMethod Item { param($i) $this[$i - 1] }
  , $list
}
$order = New-Object Collections.ArrayList
$column = New-Object 'object[,]' 3, 1
$column[0, 0] = 3.5; $column[1, 0] = $null; $column[2, 0] = -2146826246
$sheet = New-Fake @{ Name = 'S1' } @{ Range = { param($area) if ($area -eq 'B1') { @{ Value2 = 'North' } } else { @{ Value2 = $column } } } }
$data = New-Fake @{ Workbook = @{ Worksheets = @($sheet) } } @{ Activate = { [void]$order.Add('Activate') } }
$chart = New-Fake @{ ChartData = $data } @{
  SeriesCollection = { [void]$order.Add('Series'); , (New-List @(@{ Name = 'North'; XValues = @('Jan', 'Feb'); Values = @([double]0.1, $null) })) }
}
$shapes = @(
  (New-Fake @{ Type = 14; Id = 3; HasChart = -1; Chart = $chart })
  (New-Fake @{ Type = 1; Id = 9; HasChart = 0 })
  (New-Fake @{ Type = 6; Id = 4; GroupItems = @((New-Fake @{ Type = 3; Id = 5; HasChart = -1; Chart = $chart })) })
)
$slide = New-Fake @{ SlideIndex = 1; Shapes = $shapes } @{ Export = { param($to, $kind, $width, $height) [IO.File]::WriteAllText($to, "$kind $width $height") } }
$work = Join-Path ([IO.Path]::GetTempPath()) "office-blood-test-$([guid]::NewGuid().ToString('N'))"
[void](New-Item -ItemType Directory $work)
$path = "$work\24.pptx"
$deck = New-Fake @{
  FullName = $path.ToUpperInvariant(); ReadOnly = 0; Slides = (New-List @($slide)); Windows = (New-List @(@{ Caption = '24-deck-from-nothing' }))
  PageSetup = @{ SlideWidth = 720; SlideHeight = 405 }
}
function Get-PowerPoint { @{ Presentations = @($deck) } }
$programs = @((Get-Process -Id $PID).ProcessName)
$state = Get-State ([pscustomobject]@{ path = $path })
Assert-Same 'an open deck' @($true, 1, @(@(1, 3), @(1, 5)), $PID) @($state.open, $state.slides, $state.charts, $state.process.id)
Assert-Same 'a deck that can be written' $false $state.readonly
$deck.ReadOnly = -1
Assert-Same 'a deck that is read-only' $true (Get-State ([pscustomobject]@{ path = $path })).readonly
Assert-Same 'another deck' $false (Get-State ([pscustomobject]@{ path = "$work\25.pptx" })).open

$ask = [pscustomobject]@{ path = $path; slide = 1; shape = 3; sheet = 'S1'; areas = @('B1', 'B2:B4'); to = "$work\24-slide-01.png"; width = 1280; height = 720 }
$cells = Get-Answer (ConvertTo-Json -Compress -InputObject ($ask | Add-Member -PassThru id 1 | Add-Member -PassThru do 'cells'))
Assert-Same 'cells' '{"id":1,"ok":true,"value":{"areas":[[["text","North"]],[["number","3.5"],["none",""],["error","-2146826246"]]]}}' $cells
$ask.do = 'series'
$series = Get-Answer (ConvertTo-Json -Compress -InputObject $ask)
Assert-Same 'series' '{"id":1,"ok":true,"value":{"series":[{"name":["text","North"],"categories":[["text","Jan"],["text","Feb"]],"values":[["number","0.10000000000000001"],["none",""]]}]}}' $series
Assert-Same 'the series come after "Edit Data"' @('Activate', 'Series') @($order)
$ask.shape = 9
Assert-Like 'a shape without a chart' '*"ok":false*0 charts with the number 9*' (Get-Answer (ConvertTo-Json -Compress -InputObject $ask))

$ask.do = 'picture'
Assert-Like 'a picture' '*"ok":true*' (Get-Answer (ConvertTo-Json -Compress -InputObject $ask))
Assert-Same 'its file' 'PNG 1280 720' ([IO.File]::ReadAllText($ask.to))
$ask.width = 1
Assert-Like 'a picture whose name is taken' '*"ok":false*was there already*' (Get-Answer (ConvertTo-Json -Compress -InputObject $ask))
Assert-Same 'the file that was there' 'PNG 1280 720' ([IO.File]::ReadAllText($ask.to))
Remove-Item -Recurse -LiteralPath $work

if ($script:bad -gt 0) { "$($script:bad) are wrong."; exit 1 }
'All is right.'
# The thread of the windows would go on.
[Environment]::Exit(0)
