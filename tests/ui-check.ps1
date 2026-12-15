# End-to-end ribbon check: opens a visible Word window with the add-in, takes a
# picture of the ribbon tab, then clicks "Lotin -> Kirill" through UI Automation
# and verifies the document changed.  Your other Word windows are not touched.
#   powershell -ExecutionPolicy Bypass -File tests\ui-check.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$dotm = Join-Path $root 'dist\UzAlifbo.dotm'
$shot = Join-Path $PSScriptRoot 'ribbon.png'
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Drawing
Add-Type @"
using System; using System.Runtime.InteropServices;
public static class Snap {
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint f);
  public static void Save(IntPtr h, string path, int height) {
    RECT r; GetWindowRect(h, out r);
    var bmp = new System.Drawing.Bitmap(r.R - r.L, r.B - r.T);
    using (var g = System.Drawing.Graphics.FromImage(bmp)) { var dc = g.GetHdc(); PrintWindow(h, dc, 2); g.ReleaseHdc(dc); }
    var crop = bmp.Clone(new System.Drawing.Rectangle(0, 0, bmp.Width, Math.Min(height, bmp.Height)), bmp.PixelFormat);
    crop.Save(path, System.Drawing.Imaging.ImageFormat.Png);
  }
}
"@ -ReferencedAssemblies System.Drawing
function Invoke-Com($obj, [string]$method, [object[]]$a) {
    [System.__ComObject].InvokeMember($method, [Reflection.BindingFlags]::InvokeMethod, $null, $obj, $a)
}

$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$mine = @(Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | ForEach-Object Id)
if ($word.Documents.Count -gt 0) { throw 'Got an existing Word instance; aborting.' }
$ok = $false
try {
    # unload an installed copy (Word\STARTUP) so the build under test owns the ribbon
    foreach ($a in @($word.AddIns)) { if ($a.Name -like 'UzAlifbo*' -and $a.Installed) { $a.Installed = $false } }
    $addin = $word.AddIns.Add($dotm, $true)
    $doc = $word.Documents.Add()
    $doc.Content.Text = "Salom, O'zbekiston! Shahar, choy, tog' va g'alaba."
    $word.Visible = $true
    $word.WindowState = 0
    $word.Width = 1100; $word.Height = 520
    $doc.Content.Select()
    Start-Sleep -Seconds 2
    Invoke-Com $word 'Run' @('UzShowTab') | Out-Null
    Start-Sleep -Seconds 2
    $hwnd = [IntPtr]$word.ActiveWindow.Hwnd
    [Snap]::Save($hwnd, $shot, 230)

    $label = 'Lotin ' + [char]0x2192 + ' ' + [char]0x041A + [char]0x0438 + [char]0x0440 + [char]0x0438 + [char]0x043B + [char]0x043B
    $el = [Windows.Automation.AutomationElement]::FromHandle($hwnd)
    $cond = New-Object Windows.Automation.PropertyCondition ([Windows.Automation.AutomationElement]::NameProperty), $label
    $btn = $el.FindFirst([Windows.Automation.TreeScope]::Descendants, $cond)
    if (-not $btn) { throw "ribbon button not found: $label" }
    $btn.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
    Start-Sleep -Seconds 3
    $text = $doc.Content.Text.TrimEnd([char]13)
    $want = [string]::Concat([char]0x0421, 'алом, ', [char]0x040E, 'збекистон! ', [char]0x0428, 'аҳар, чой, тоғ ва ғалаба.')
    $ok = ($text -ceq $want)
    [IO.File]::WriteAllText((Join-Path $PSScriptRoot 'ui-check.txt'), "after click: $text`r`nexpected:    $want`r`nok: $ok", (New-Object Text.UTF8Encoding $true))
    [void](Invoke-Com $doc 'Close' @(0))
}
finally {
    try { if ($addin) { $addin.Delete() } } catch { }
    try { [void](Invoke-Com $word 'Quit' @(0)) } catch { }
    Start-Sleep -Milliseconds 500
    foreach ($id in $mine) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
}
if ($ok) { 'ribbon click OK' } else { 'ribbon click FAILED'; exit 1 }
