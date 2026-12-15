# Loads dist\UzAlifbo.dotm into a separate, hidden Word instance and checks the
# converter.  Documents already open in Word are never touched.
#   powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$dotm = Join-Path $root 'dist\UzAlifbo.dotm'
$cases = Get-Content (Join-Path $PSScriptRoot 'cases.json') -Raw -Encoding UTF8 | ConvertFrom-Json

$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$mine = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object Id)
if ($word.Documents.Count -gt 0) { throw 'Got an existing Word instance; aborting so your documents are not touched.' }

$log = Join-Path $PSScriptRoot 'last-run.txt'
Set-Content $log '' -Encoding UTF8
function Log([string]$m) { Add-Content $log $m -Encoding UTF8 }
$pass = 0; $fail = 0
function RunW([string]$macro, [object[]]$a) {
    [System.__ComObject].InvokeMember('Run', [Reflection.BindingFlags]::InvokeMethod, $null, $script:word, (@($macro) + $a))
}
function Check([string]$name, $got, $want) {
    if ($got -ceq $want) { $script:pass++ }
    else { $script:fail++; $m = ("FAIL {0}`r`n   got:  {1}`r`n   want: {2}" -f $name, $got, $want); Log $m; Write-Host $m -ForegroundColor Red }
}

try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $null = $word.AddIns.Add($dotm, $true)
    (RunW 'UzSetOption' @('Typographic', $false))
    (RunW 'UzSetOption' @('SkipLinks', $true))

    # --- string conversions, all six directions
    foreach ($mode in 1..6) {
        foreach ($c in $cases."$mode") {
            Check "mode $mode : $($c[0])" ((RunW 'UzTransliterate' @($c[0], $mode))) $c[1]
        }
    }

    # --- typographic apostrophes
    (RunW 'UzSetOption' @('Typographic', $true))
    foreach ($c in $cases.typographic) {
        Check "typographic mode $($c[0]) : $($c[1])" ((RunW 'UzTransliterate' @($c[1], [int]$c[0]))) $c[2]
    }

    # --- round trips Lotin -> Kirill -> Lotin and Lotin -> Yangi -> Kirill -> Yangi -> Lotin
    foreach ($t in $cases.roundtrip) {
        $typo = $t.Contains([string][char]0x02BB)
        (RunW 'UzSetOption' @('Typographic', $typo))
        $cyr = (RunW 'UzTransliterate' @($t, 1))
        Check "roundtrip lat-cyr-lat : $t" ((RunW 'UzTransliterate' @($cyr, 2))) $t
        $new = (RunW 'UzTransliterate' @($t, 3))
        $cyr2 = (RunW 'UzTransliterate' @($new, 6))
        Check "new->cyr equals lat->cyr : $t" $cyr2 $cyr
        $new2 = (RunW 'UzTransliterate' @($cyr2, 5))
        Check "cyr->new equals lat->new : $t" $new2 $new
        Check "roundtrip new->lat : $t" ((RunW 'UzTransliterate' @($new2, 4))) $t
    }
    (RunW 'UzSetOption' @('Typographic', $false))

    Log 'strings done'
    # --- real document: formatting inside a word, header, link, undo
    $doc = $word.Documents.Add()
    $doc.Content.Text = "Salom, O'zbekiston! Bugun shahar juda go'zal. Sayt: www.kun.uz, pochta: info@gov.uz"
    $r = $doc.Range(9, 13); $r.Font.Bold = $true                  # "zbek" bold inside O'zbekiston
    $r = $doc.Range(26, 32); $r.Font.Color = 255                  # "shahar" red
    $doc.Sections(1).Headers(1).Range.Text = "Choy va non"
    $n = (RunW 'UzConvertActive' @(1))
    $text = $doc.Content.Text.TrimEnd([char]13)
    Check 'document body' $text ([string]::Concat('Салом, ', [char]0x40E, 'збекистон! Бугун шаҳар жуда гўзал. Сайт: www.kun.uz, почта: info@gov.uz'))
    Check 'document header' ($doc.Sections(1).Headers(1).Range.Text.TrimEnd([char]13)) ([string][char]0x0427 + 'ой ва нон')
    $w = $doc.Range(7, 17)
    Check 'bold kept on "збек"' (($doc.Range(8, 12).Font.Bold) -and -not ($doc.Range(7, 8).Font.Bold) -and -not ($doc.Range(12, 17).Font.Bold)) $true
    Check 'colour kept on "шаҳар"' ($doc.Range(25, 30).Font.Color) 255
    Check 'changed word count' $n 11
    Log 'undo'
    $doc.Undo() | Out-Null
    Check 'single undo restores text' ($doc.Content.Text.TrimEnd([char]13).StartsWith("Salom, O'zbekiston")) $true

    Log 'selection'
    # selection only
    $doc.Content.Text = "Birinchi gap. Ikkinchi gap."
    $doc.Range(14, 27).Select()
    $null = (RunW 'UzConvertSelection' @(1))
    Check 'selection only' ($doc.Content.Text.TrimEnd([char]13)) 'Birinchi gap. Иккинчи гап.'
    [void][System.__ComObject].InvokeMember('Close', [Reflection.BindingFlags]::InvokeMethod, $null, $doc, @(0))
}
finally {
    try { (RunW 'UzSetOption' @('Typographic', $false)) } catch { }
    [void][System.__ComObject].InvokeMember('Quit', [Reflection.BindingFlags]::InvokeMethod, $null, $word, @(0))
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    Start-Sleep -Milliseconds 500
    foreach ($id in $mine) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
}

Log ("{0} passed, {1} failed" -f $pass, $fail)
Write-Host ("{0} passed, {1} failed" -f $pass, $fail) -ForegroundColor ($(if ($fail) { 'Red' } else { 'Green' }))
if ($fail) { exit 1 }
