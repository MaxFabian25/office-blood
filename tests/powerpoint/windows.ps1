# Tries what the stand-ins can't: office.ps1 reads and closes real windows, and check.ps1 asks a real object of Windows whose property fails.
# It makes its own windows outside of the screen and never touches Office. tests/powerpoint.test.ts runs it where there is a Windows.
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'office.ps1')
$program = [Management.Automation.Language.Parser]::ParseFile((Join-Path $PSScriptRoot 'check.ps1'), [ref] $null, [ref] $null)
foreach ($one in $program.FindAll({ param($x) $x -is [Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -in 'Ask', 'Ask-List', 'Ask-Count', 'Read-Count' }, $true)) { . ([scriptblock]::Create($one.Extent.Text)) }

function Confirm-That([bool] $isSo, [string] $what) { if (-not $isSo) { throw "Not so: $what" } }
function Get-Failure([scriptblock] $try) { try { [void](& $try); '' } catch { $_.Exception.GetBaseException().Message } }

# ---- A property that fails. PowerShell alone gives nothing for it, and no error.
$closed = New-Object -ComObject ADODB.Recordset
Confirm-That ($null -eq $closed.RecordCount) 'PowerShell hides a property that fails'
Confirm-That ((Get-Failure { Ask $closed 'RecordCount' }) -match '800A0E78') 'Ask shows the failure'
Confirm-That ((Get-Failure { Ask $closed 'Nothing' }) -match 'there is no Nothing') 'Ask shows a property that is missing'
Confirm-That ((Ask-Count $closed 'Fields' 'It') -eq 0) 'an empty list has 0'
$drives = Ask-List (New-Object -ComObject Scripting.FileSystemObject) 'Drives' 'It'
Confirm-That ([Runtime.InteropServices.Marshal]::IsComObject($drives)) 'a list stays one object'

# ---- Windows
Add-Type -ReferencedAssemblies System.Windows.Forms, System.Drawing -TypeDefinition @'
using System.Drawing;
using System.Windows.Forms;
public class Painted : Form {
  protected override bool ShowWithoutActivation { get { return true; } }
  protected override void OnPaint(PaintEventArgs e) {
    e.Graphics.Clear(Color.White);
    using (var font = new Font("Segoe UI", 12)) { e.Graphics.DrawString("There is a problem with content", font, Brushes.Black, 10, 20); }
  }
}
public class Plain : Form { protected override bool ShowWithoutActivation { get { return true; } } }
'@ -WarningAction Ignore
function New-Window($window, [string] $title) {
  $window.Text = $title
  $window.ShowInTaskbar = $false
  $window.StartPosition = 'Manual'
  $window.Location = New-Object Drawing.Point -20000, -20000
  $window.ClientSize = New-Object Drawing.Size 420, 90
  $window
}
# A window answers only while its thread takes messages, so another one reads.
function Read-All {
  $reader = [powershell]::Create()
  try {
    [void]$reader.AddScript('param($file, $id) $ErrorActionPreference = "Stop"; . $file; Get-Dialogs $id').AddArgument((Join-Path $PSScriptRoot 'office.ps1')).AddArgument($PID)
    $running = $reader.BeginInvoke()
    while (-not $running.IsCompleted) { [Windows.Forms.Application]::DoEvents(); [Threading.Thread]::Sleep(10) }
    $reader.EndInvoke($running)
  } finally { $reader.Dispose() }
}
function Get-Words([string] $title) { @(Read-All | Where-Object { $_.title -eq $title })[0].words -join "`n" }

$painted = New-Window (New-Object Painted) 'Painted'
$plain = New-Window (New-Object Plain) 'Plain'
$label = New-Object Windows.Forms.Label -Property @{ AutoSize = $true; Text = 'Reading the file' }
$plain.Controls.Add($label)
try {
  $painted.Show()
  $plain.Show()
  Confirm-That ((Get-Words 'Plain') -match 'Reading the file') 'the words of a dialog are read'
  $label.Text = 'The file needs a repair'
  Confirm-That ((Get-Words 'Plain') -match 'The file needs a repair') 'words that changed are read'
  Confirm-That ((Get-Words 'Painted') -match 'problem with content') 'words that a dialog paints are read'
  Close-Dialog ([long] $plain.Handle)
  foreach ($i in 1..50) { [Windows.Forms.Application]::DoEvents(); if ($plain.IsDisposed) { break }; [Threading.Thread]::Sleep(20) }
  Confirm-That $plain.IsDisposed 'a dialog closes'
  Confirm-That (-not $painted.IsDisposed) 'another window stays'
} finally { $painted.Dispose(); $plain.Dispose() }
'All good'
