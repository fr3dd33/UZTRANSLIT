# Installs O'zbek Alifbo: copies UzAlifbo.dotm into Word's STARTUP folder, so the
# "O'zbek Alifbo" ribbon tab appears in every Word session.
#   powershell -ExecutionPolicy Bypass -File install.ps1
$ErrorActionPreference = 'Stop'
$src = Join-Path $PSScriptRoot 'dist\UzAlifbo.dotm'
if (-not (Test-Path $src)) { throw "dist\UzAlifbo.dotm not found. Build it first:  node build.js" }

# Word's startup folder (a custom one set in Word Options wins)
$custom = (Get-ItemProperty 'HKCU:\Software\Microsoft\Office\16.0\Word\Options' -ErrorAction SilentlyContinue).'STARTUP-PATH'
$startup = if ($custom) { $custom } else { Join-Path $env:APPDATA 'Microsoft\Word\STARTUP' }
New-Item -ItemType Directory -Force $startup | Out-Null
$dst = Join-Path $startup 'UzAlifbo.dotm'

try { Copy-Item $src $dst -Force }
catch { throw "Could not write $dst - close Word and run install.ps1 again." }
Unblock-File $dst

Write-Host "Installed: $dst" -ForegroundColor Green
if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
    Write-Host "Restart Word to see the new ribbon tab."
} else {
    Write-Host "Start Word: the new ribbon tab is ready."
}
