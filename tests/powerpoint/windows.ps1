Add-Type -TypeDefinition @'
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public static class Wn { delegate bool P(IntPtr h, IntPtr l);
[DllImport("user32.dll")] static extern bool EnumWindows(P p, IntPtr l);
[DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
[DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint p);
[DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
[DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
public static List<string> Of(uint id) { var r = new List<string>(); EnumWindows((h,l)=>{ uint p; GetWindowThreadProcessId(h, out p); if (p==id && IsWindowVisible(h)) { var t=new StringBuilder(300); var c=new StringBuilder(300); GetWindowText(h,t,300); GetClassName(h,c,300); r.Add(h+" ["+c+"] "+t);} return true;}, IntPtr.Zero); return r; } }
'@
foreach ($p in @(Get-Process | ? { $_.ProcessName -match '^(POWERPNT|EXCEL|WerFault)$' })) {
  $c = Get-CimInstance Win32_Process -Filter "ProcessId=$($p.Id)"
  "$($p.Id) $($p.ProcessName) started $($p.StartTime.ToString('HH:mm:ss')) ticks $($p.StartTime.ToUniversalTime().Ticks) : $($c.CommandLine)"; [Wn]::Of([uint32]$p.Id) | % { "   $_" } }
try { $a = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application'); "decks: $($a.Presentations.Count)"; foreach ($d in $a.Presentations) { "  $($d.FullName) saved $($d.Saved)" } } catch { "attach: $($_.Exception.Message)" }
