# Removes O'zbek Alifbo from Word's STARTUP folder and deletes its saved options.
#   powershell -ExecutionPolicy Bypass -File uninstall.ps1
$ErrorActionPreference = 'Stop'
$custom = (Get-ItemProperty 'HKCU:\Software\Microsoft\Office\16.0\Word\Options' -ErrorAction SilentlyContinue).'STARTUP-PATH'
$startup = if ($custom) { $custom } else { Join-Path $env:APPDATA 'Microsoft\Word\STARTUP' }
$dst = Join-Path $startup 'UzAlifbo.dotm'

if (Test-Path $dst) {
    try { Remove-Item $dst -Force }
    catch { throw "Could not delete $dst - close Word and run uninstall.ps1 again." }
    Write-Host "Removed: $dst" -ForegroundColor Green
} else {
    Write-Host "Not installed ($dst not found)."
}
Remove-Item 'HKCU:\Software\VB and VBA Program Settings\UzAlifbo' -Recurse -Force -ErrorAction SilentlyContinue
