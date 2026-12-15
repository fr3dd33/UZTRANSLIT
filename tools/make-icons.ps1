# Draws the ribbon icons (64x64 PNG) into assets\.  Run once; build.js packs them.
# Pure ASCII on purpose: Windows PowerShell 5.1 reads BOM-less scripts as ANSI.
Add-Type -AssemblyName System.Drawing
$out = Join-Path $PSScriptRoot '..\assets'
New-Item -ItemType Directory -Force $out | Out-Null

function New-Icon([string]$file, [string]$text, [string]$hex, [float]$size) {
    $bmp = New-Object System.Drawing.Bitmap 64, 64
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.Clear([System.Drawing.Color]::Transparent)

    $r = 14; $x = 2; $y = 2; $w = 60; $h = 60
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $path.AddArc($x, $y, $r, $r, 180, 90)
    $path.AddArc($x + $w - $r, $y, $r, $r, 270, 90)
    $path.AddArc($x + $w - $r, $y + $h - $r, $r, $r, 0, 90)
    $path.AddArc($x, $y + $h - $r, $r, $r, 90, 90)
    $path.CloseFigure()
    $brush = New-Object System.Drawing.SolidBrush ([System.Drawing.ColorTranslator]::FromHtml($hex))
    $g.FillPath($brush, $path)

    $font = New-Object System.Drawing.Font 'Segoe UI Semibold', $size, ([System.Drawing.FontStyle]::Regular), ([System.Drawing.GraphicsUnit]::Pixel)
    $fmt = New-Object System.Drawing.StringFormat
    $fmt.Alignment = [System.Drawing.StringAlignment]::Center
    $fmt.LineAlignment = [System.Drawing.StringAlignment]::Center
    $rect = New-Object System.Drawing.RectangleF 0, 1, 64, 64
    $g.DrawString($text, $font, [System.Drawing.Brushes]::White, $rect, $fmt)

    $bmp.Save((Join-Path $out $file), [System.Drawing.Imaging.ImageFormat]::Png)
    $g.Dispose(); $bmp.Dispose()
}

$cyr = [string][char]0x040E + [char]0x0437          # U-short + ze
$lat = 'O' + [char]0x02BB + 'z'                     # O-turned-comma + z
$new = [string][char]0x00D6 + 'z'                   # O-umlaut + z

New-Icon 'cyr.png'  $cyr '#1D4ED8' 30
New-Icon 'lat.png'  $lat '#047857' 28
New-Icon 'new.png'  $new '#B91C1C' 30
New-Icon 'help.png' '?'  '#4B5563' 40
Get-ChildItem $out
