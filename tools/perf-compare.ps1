<#
.SYNOPSIS
  Opening times on a quiet computer: a new exe, and where it can be compared an old one, in turns.

.DESCRIPTION
  Runs tools\perf.ps1 again and again and prints the median of every number, with the fastest and the slowest run. Every set takes about a
  minute, so that it fits into a short pause of whoever works on this computer:
    slides-start   a small presentation of every kind (pptx, pptm, potx, ppsx, ppt) on the command line: process start -> first slide,
                   old and new exe in turns
    slides-large   150 slides, 63 MB of pictures, the same as ppt
    slides-open    all of them one after the other in the running program: first slide, thumbnails in sight, everything read
    office-start   docx and xlsx on the command line, old and new exe in turns
    office-open    docx and xlsx in the running program, old and new exe in turns
    text-start     the program with a text file, old and new exe in turns
    formats-start, formats-open   odt, ods, odp, rtf, xlsb and doc: with the converter process
    files-start, files-open       the files of -Files, old and new exe in turns
  The first run of each exe only unpacks it and does not count. Drawn by the processor, unless -GraphicsCard: nobody picks up the frames of the
  card on the hidden desktop the probe runs on, and WPF waits for them.
  Says before and after how busy the computer was without it: above some 10 % the times mean little.

.EXAMPLE
  tools\perf-compare.ps1 -New artifacts\publish\BetterNotepad.exe -Old artifacts\publish-081\BetterNotepad.exe -Set office-start
#>
param(
    [Parameter(Mandatory)] [string] $New,
    [string] $Old = '',
    [Parameter(Mandatory)] [ValidateSet('slides-start', 'slides-large', 'slides-open', 'office-start', 'office-open', 'text-start', 'formats-start', 'formats-open', 'files-start', 'files-open')] [string[]] $Set,
    [int] $Rounds = 0,
    [string] $Corpus = '',
    [string[]] $Files = @(),
    [switch] $GraphicsCard
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if ($Corpus -eq '') {
    # the test files lie in the main checkout, also when this is a linked working tree
    $Corpus = Join-Path (Split-Path (& git -C $PSScriptRoot rev-parse --path-format=absolute --git-common-dir) -Parent) 'artifacts'
}
$slides = Join-Path $Corpus 'slides-corpus'
$office = Join-Path $Corpus 'office-corpus'
$text = Join-Path $root 'tests\output\perf\words.txt'
New-Item -ItemType Directory -Force (Split-Path $text) | Out-Null
Set-Content $text (@(1..400 | ForEach-Object { "Line $_ of a text for measuring" }) -join "`r`n") -Encoding utf8
$report = Join-Path $root 'tests\output\perf\report.md'
$Files = @($Files | ForEach-Object { $_ -split ';' } | Where-Object { $_ -ne '' })
$sets = @{
    'slides-start' = @{ Scenario = 'start'; Rounds = 3; Compare = $true; Files = "$slides\pptx\13-sections-hidden.pptx", "$slides\pptx\23-macros.pptm", "$slides\pptx\23-template.potx", "$slides\pptx\23-show.ppsx", "$slides\old\13-sections-hidden.ppt" }
    'slides-large' = @{ Scenario = 'start'; Rounds = 3; Files = "$slides\pptx\17-long.pptx", "$slides\pptx\18-heavy-pictures.pptx", "$slides\old\17-long.ppt", "$slides\old\18-heavy-pictures.ppt" }
    'slides-open' = @{ Scenario = 'open'; Rounds = 3; Compare = $true; Files = "$slides\pptx\02-company-report.pptx", "$slides\pptx\23-macros.pptm", "$slides\pptx\23-template.potx", "$slides\pptx\23-show.ppsx", "$slides\pptx\17-long.pptx", "$slides\pptx\18-heavy-pictures.pptx", "$slides\old\02-company-report.ppt", "$slides\old\18-heavy-pictures.ppt" }
    'office-start' = @{ Scenario = 'start'; Rounds = 4; Compare = $true; Files = "$office\docx\01-letter.docx", "$office\xlsx\01-budget.xlsx" }
    'office-open' = @{ Scenario = 'open'; Rounds = 3; Compare = $true; Files = "$office\docx\01-letter.docx", "$office\docx\03-thesis.docx", "$office\xlsx\01-budget.xlsx", "$office\xlsx\09-charts.xlsx" }
    'text-start' = @{ Scenario = 'start'; Rounds = 6; Compare = $true; Files = , $text }
    'files-start' = @{ Scenario = 'start'; Rounds = 5; Compare = $true; Files = $Files }
    'files-open' = @{ Scenario = 'open'; Rounds = 5; Compare = $true; Files = $Files }
}
$formats = "$office\odf\01-letter.odt", "$office\odf\03-thesis.odt", "$office\odf\01-budget.ods", "$slides\odf\02-company-report.odp", "$office\rtf\01-letter.rtf", "$office\xlsb\01-budget.xlsb", "$office\legacy\03-thesis.doc"
$sets += @{
    'formats-start' = @{ Scenario = 'start'; Rounds = 5; Files = $formats }
    'formats-open' = @{ Scenario = 'open'; Rounds = 5; Files = $formats }
}

function Busy { [Math]::Round((Get-CimInstance Win32_PerfFormattedData_PerfOS_Processor -Filter "Name='_Total'").PercentProcessorTime) }
function Quiet([string] $when) {
    $values = foreach ($i in 1..3) { Start-Sleep -Milliseconds 700; Busy }
    "$when the computer was busy to $(($values | Measure-Object -Average).Average.ToString('0')) % ($($values -join ', '))"
}
function Median([double[]] $v) { $s = @($v | Sort-Object); $n = $s.Count; if ($n % 2) { $s[($n - 1) / 2] } else { ($s[$n / 2 - 1] + $s[$n / 2]) / 2 } }

$numbers = [ordered]@{}
function Keep([string] $what, [string] $of, [string] $value) {
    if ($value -eq '') { return }
    $key = "$what|$of"
    if (-not $numbers.Contains($key)) { $numbers[$key] = New-Object System.Collections.Generic.List[double] }
    $numbers[$key].Add([double]::Parse($value.Replace(',', '.'), [Globalization.CultureInfo]::InvariantCulture))
}

# One run of the probe; what it adds to the report is read number by number.
function Invoke-Run([string] $exe, [string] $name, [string] $scenario, [string[]] $files, [bool] $counts) {
    $from = if (Test-Path $report) { @(Get-Content $report -Encoding UTF8).Count } else { 0 }
    & (Join-Path $PSScriptRoot 'perf.ps1') -Exe $exe -Scenario $scenario -Files $files -Label "$name $scenario" -TimeoutSec 120 6>$null | Out-Null
    if (-not $counts) { return }
    foreach ($line in (Get-Content $report -Encoding UTF8 | Select-Object -Skip $from)) {
        if ($line -match '^startup to first idle: (\d+) ms') { $idle = $Matches[1] }
        if ($line -match 'first page on screen: (\d+) ms \((.+)\)') { Keep "$($Matches[2]): start -> first page, ms" $name $Matches[1] }
        if ($line -match '^open (.+?): first page (\d+) ms, (?:thumbnails in sight (\d+) ms, )?everything (\d+) ms; CPU (\d+) ms') {
            $m = $Matches
            Keep "$($m[1]): first page, ms" $name $m[2]; Keep "$($m[1]): thumbnails, ms" $name "$($m[3])"; Keep "$($m[1]): everything, ms" $name $m[4]; Keep "$($m[1]): processor, ms" $name $m[5]
        }
        if ($line -match '^\| start \+ 1\.5 s \| \*\*([\d.,]+)\*\* \| [\d.,]+ \| \*\*([\d.,]+)\*\*(?: \| [^|]+){7} \| (\d+) \|') {
            $file = Split-Path $files[0] -Leaf
            Keep "$file`: start, processor, ms" $name $Matches[3]; Keep "$file`: start, private memory, MB" $name $Matches[2]
            if ($file -like '*.txt') { Keep "$file`: start -> idle, ms" $name $idle }
        }
        if ($line -match 'NOT SHOWN|PERF FAIL') { Write-Host "  ! $name $line" -ForegroundColor Yellow }
    }
}

if (-not $GraphicsCard) { $env:BETTERNOTEPAD_PERF_SOFTWARE = '1' }
try {
    foreach ($s in $Set) {
        $numbers.Clear()
        $it = $sets[$s]
        foreach ($f in $it.Files) { if (-not (Test-Path $f)) { throw "missing: $f" } }
        $exes = @(@{ Name = 'new'; Exe = $New }) + $(if ($it.Compare -and $Old -ne '') { @(@{ Name = 'old'; Exe = $Old }) } else { @() })
        foreach ($e in $exes) { Invoke-Run $e.Exe $e.Name 'start' @($text) $false }
        "== $s"
        Quiet 'before'
        $began = Get-Date
        $count = if ($Rounds -gt 0) { $Rounds } else { $it.Rounds }
        foreach ($round in 1..$count) {
            # whoever goes first changes from round to round
            $turn = if ($round % 2) { $exes } else { @($exes)[($exes.Count - 1)..0] }
            if ($it.Scenario -eq 'open') { foreach ($e in $turn) { Invoke-Run $e.Exe $e.Name 'open' $it.Files $true } }
            else { foreach ($f in $it.Files) { foreach ($e in $turn) { Invoke-Run $e.Exe $e.Name 'start' @($f) $true } } }
        }
        "$count rounds in $([int]((Get-Date) - $began).TotalSeconds) s"
        Quiet 'after'
        $what = @($numbers.Keys | ForEach-Object { ($_ -split '\|')[0] } | Select-Object -Unique)
        foreach ($w in $what) {
            $cells = foreach ($n in 'old', 'new') { $v = $numbers["$w|$n"]; if ($v) { '{0} {1:0.#} ({2:0.#}-{3:0.#})' -f $n, (Median $v), ($v | Measure-Object -Minimum).Minimum, ($v | Measure-Object -Maximum).Maximum } }
            '{0,-58} {1}' -f $w, ($cells -join '   ')
        }
    }
}
finally { Remove-Item Env:\BETTERNOTEPAD_PERF_SOFTWARE -ErrorAction SilentlyContinue }
