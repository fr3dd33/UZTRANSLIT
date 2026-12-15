# Loads dist\UzAlifbo.dotm into a separate, hidden Word instance and checks the
# converter.  Documents already open in Word are never touched.
#   powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1
param([string]$dotm)                                   # default: dist\UzAlifbo.dotm
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
if (-not $dotm) { $dotm = Join-Path $root 'dist\UzAlifbo.dotm' }
$dotm = (Resolve-Path $dotm).Path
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
    # An installed copy (Word\STARTUP) would answer the macro calls instead of the
    # build under test: unload it in this hidden instance only.
    foreach ($a in @($word.AddIns)) { if ($a.Name -like 'UzAlifbo*' -and $a.Installed) { $a.Installed = $false } }
    $addin = $word.AddIns.Add($dotm, $true)
    $loaded = @($word.Templates | Where-Object { $_.Name -like 'UzAlifbo*' } | ForEach-Object FullName)
    if (-not $addin.Installed -or $loaded.Count -ne 1 -or $loaded[0] -ne $dotm) { throw "The add-in under test did not load alone: $($loaded -join ', ')" }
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

    # every direction on a real document (each uses its own Find pattern)
    $docCases = @(
        @(1, "Bugun shahar go'zal: www.kun.uz", 'Бугун шаҳар гўзал: www.kun.uz'),
        @(2, 'Бугун шаҳар гўзал', "Bugun shahar go'zal"),
        @(3, "Bugun shahar go'zal, info@gov.uz", 'Bugun şahar gözal, info@gov.uz'),
        @(4, 'Bugun şahar gözal', "Bugun shahar go'zal"),
        @(5, 'Бугун шаҳар гўзал', 'Bugun şahar gözal'),
        @(6, 'Bugun şahar gözal, https://lex.uz/docs', 'Бугун шаҳар гўзал, https://lex.uz/docs')
    )
    foreach ($c in $docCases) {
        $doc.Content.Text = $c[1]
        $null = (RunW 'UzConvertActive' @([int]$c[0]))
        Check "document mode $($c[0])" ($doc.Content.Text.TrimEnd([char]13)) $c[2]
    }
    [void][System.__ComObject].InvokeMember('Close', [Reflection.BindingFlags]::InvokeMethod, $null, $doc, @(0))

    # a letter that starts with a table and has a hyperlink whose text ends in a
    # word: 1.0.0 looped forever on the table and failed on the field end marker
    $cell = { param($t, $c) $t.Cell(1, $c).Range.Text.TrimEnd([char]7).TrimEnd([char]13) }
    foreach ($c in @(@(3, 'Davlat şahar', 'Çoy', 'Bugun çoy sayt şahar'), @(1, 'Давлат шаҳар', 'Чой', 'Бугун чой сайт шаҳар'))) {
        $doc = $word.Documents.Add()
        $doc.Content.Text = "Tabel`rBugun choy "
        $t = $doc.Tables.Add($doc.Paragraphs(1).Range, 1, 2)
        $t.Cell(1, 1).Range.Text = 'Davlat shahar'
        $t.Cell(1, 2).Range.Text = 'Choy'
        $at = $doc.Content
        $at.SetRange($doc.Content.End - 1, $doc.Content.End - 1)
        $null = $doc.Hyperlinks.Add($at, 'http://kun.uz/', '', '', 'sayt shahar')
        $null = (RunW 'UzConvertActive' @([int]$c[0]))
        Check "table doc mode $($c[0]) cell 1" (& $cell $t 1) $c[1]
        Check "table doc mode $($c[0]) cell 2" (& $cell $t 2) $c[2]
        Check "table doc mode $($c[0]) paragraph" ($doc.Paragraphs($doc.Paragraphs.Count).Range.Text.TrimEnd([char]13)) $c[3]
        Check "table doc mode $($c[0]) link kept" ($doc.Hyperlinks.Count.ToString() + ' ' + $doc.Hyperlinks(1).Address) '1 http://kun.uz/'
        [void][System.__ComObject].InvokeMember('Close', [Reflection.BindingFlags]::InvokeMethod, $null, $doc, @(0))
    }

    # the built-in self-test (UzSelfTest, what Mac testers run) must pass here too
    Log 'self-test'
    $rep = [string](RunW 'UzSelfTestRun' @())
    $last = ($rep -split "`r")[-1]
    if ($last -notmatch '^RESULT: (\d+) passed, 0 failed$' -or [int]$Matches[1] -lt 90) { Log $rep }
    Check 'built-in self-test' ($last -replace '\d+ passed', 'N passed') 'RESULT: N passed, 0 failed'
    Check 'self-test left no documents open' $word.Documents.Count 0
    Check 'self-test restored options' ((RunW 'UzGetOption' @('Typographic')).ToString() + (RunW 'UzGetOption' @('SkipLinks')).ToString()) 'FalseTrue'
}
finally {
    try { (RunW 'UzSetOption' @('Typographic', $false)) } catch { }
    try { if ($addin) { $addin.Delete() } } catch { }  # keep dist\ out of Word's Templates and Add-ins list
    [void][System.__ComObject].InvokeMember('Quit', [Reflection.BindingFlags]::InvokeMethod, $null, $word, @(0))
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    Start-Sleep -Milliseconds 500
    foreach ($id in $mine) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
}

Log ("{0} passed, {1} failed" -f $pass, $fail)
Write-Host ("{0} passed, {1} failed" -f $pass, $fail) -ForegroundColor ($(if ($fail) { 'Red' } else { 'Green' }))
if ($fail) { exit 1 }
