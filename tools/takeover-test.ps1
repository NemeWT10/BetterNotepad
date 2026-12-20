<#
.SYNOPSIS
  A newer exe started while an older version runs takes its place; an older or equal one hands over as always.

.DESCRIPTION
  Copies an older released exe (-Old) and a newer one (-New) into tests\output\takeover and runs them with --test-mode on
  the hidden desktop (tools\HiddenDesktopRunner) against one data folder, own fixture files only:
    1. older runs, newer starts with a file      -> the older one quits, the newer one runs with both files;
    2. newer runs, older starts with a file      -> the older one hands the file over and exits;
    3. newer runs, newer starts again            -> hands over, one process, no new tab;
    4. older waits in the light tray mode, newer starts -> the newer one takes over (when the older has that mode).
  Exit code 0 = all checks passed.
#>
param(
    [Parameter(Mandatory = $true)] [string] $Old,
    [Parameter(Mandatory = $true)] [string] $New
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$out = Join-Path $root 'tests\output\takeover'
$runner = Join-Path $root 'tools\HiddenDesktopRunner\bin\Release\net10.0-windows\HiddenDesktopRunner.exe'
$Old = (Resolve-Path $Old).Path
$New = (Resolve-Path $New).Path
foreach ($f in @($runner, $Old, $New)) { if (-not (Test-Path $f)) { throw "missing: $f" } }
foreach ($f in @($Old, $New)) { if (-not $f.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { throw "the exe must live inside the repository: $f" } }

if (Test-Path $out) { Remove-Item $out -Recurse -Force }
$data = Join-Path $out 'data'
New-Item -ItemType Directory -Force (Join-Path $out 'old'), (Join-Path $out 'new'), $data | Out-Null
$oldExe = Join-Path $out 'old\BetterNotepad.exe'
$newExe = Join-Path $out 'new\BetterNotepad.exe'
Copy-Item $Old $oldExe
Copy-Item $New $newExe
$oldVersion = (Get-Item $oldExe).VersionInfo.ProductVersion
$newVersion = (Get-Item $newExe).VersionInfo.ProductVersion
$files = @{}
foreach ($n in 'a', 'b', 'c') { $files[$n] = Join-Path $out "file $n.txt"; Set-Content -Path $files[$n] -Value "takeover test $n" -Encoding utf8 }
$session = Join-Path $data 'local\session\session.json'
$log = Join-Path $data 'local\logs\app.log'
$env:DOTNET_BUNDLE_EXTRACT_BASE_DIR = Join-Path $out 'extract'
$failures = New-Object System.Collections.Generic.List[string]
function Check([bool] $ok, [string] $what) { if ($ok) { Write-Host "  ok   $what" } else { Write-Host "  FAIL $what" -ForegroundColor Red; $failures.Add($what) } }
# every start goes through the runner: nothing may put a window on the user's desktop
function Start-App([string] $exe, [string[]] $appArgs, [int] $timeout = 120) {
    $all = @('--timeout', "$timeout", '--', $exe, '--test-mode', '--data-dir', $data) + $appArgs
    Start-Process -FilePath $runner -ArgumentList ($all | ForEach-Object { if ($_ -match '\s') { '"' + $_ + '"' } else { $_ } }) -PassThru -WindowStyle Hidden
}
function Run-App([string] $exe, [string[]] $appArgs) { $p = Start-App $exe $appArgs 40; $p.WaitForExit(); $p.ExitCode }
function Running([string] $exe) { @(Get-Process BetterNotepad -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq $exe }).Count }
function Wait-For([scriptblock] $condition, [int] $seconds = 25) { for ($i = 0; $i -lt $seconds * 4; $i++) { if (& $condition) { return $true }; Start-Sleep -Milliseconds 250 }; $false }
function Quit { [void](Run-App $newExe @('--quit')); if (-not (Wait-For { (Running $oldExe) + (Running $newExe) -eq 0 } 15)) { throw 'a test instance did not quit' } }
function Tabs {
    $s = Get-Content $session -Raw -Encoding UTF8 | ConvertFrom-Json
    @($s.Documents | ForEach-Object { if ($_.Path) { Split-Path $_.Path -Leaf } else { $_.UntitledName } })
}
function LogLines { if (Test-Path $log) { @(Get-Content $log).Count } else { 0 } }

try {
    Write-Host "older $oldVersion, newer $newVersion"
    Write-Host '1. the older version runs, the newer one is started with a file'
    $null = Start-App $oldExe @($files.a)
    Check (Wait-For { (Running $oldExe) -eq 1 }) 'the older version is running'
    Start-Sleep -Seconds 3
    $null = Start-App $newExe @($files.b)
    Check (Wait-For { (Running $oldExe) -eq 0 -and (Running $newExe) -eq 1 }) 'the newer version took its place'
    Start-Sleep -Seconds 4
    Check ((Running $newExe) -eq 1) 'the newer version keeps running'
    Check ((Test-Path $log) -and @(Select-String -Path $log -Pattern 'took over from an older running version' -SimpleMatch).Count -eq 1) 'the takeover is in the log'
    Quit
    $tabs = Tabs
    Check (($tabs -contains 'file a.txt') -and ($tabs -contains 'file b.txt')) "the older version's tab and the new file are both there: $($tabs -join ' | ')"

    Write-Host '2. the newer version runs, the older one is started with a file'
    $null = Start-App $newExe @()
    Check (Wait-For { (Running $newExe) -eq 1 }) 'the newer version is running'
    Start-Sleep -Seconds 3
    Check ((Run-App $oldExe @($files.c)) -eq 0) 'the older version handed over and exited'
    Start-Sleep -Seconds 2
    Check ((Running $newExe) -eq 1 -and (Running $oldExe) -eq 0) 'the newer version keeps running'

    Write-Host '3. the newer version is started again'
    Check ((Run-App $newExe @()) -eq 0) 'the second start handed over and exited'
    Start-Sleep -Seconds 1
    Check ((Running $newExe) -eq 1) 'still one process'
    Quit
    $tabs = Tabs
    Check (($tabs -join ' | ') -eq 'file a.txt | file b.txt | file c.txt') "tabs: $($tabs -join ' | ')"
    Check (@(Select-String -Path $log -Pattern 'took over from an older running version' -SimpleMatch).Count -eq 1) 'no takeover between equal or newer-first versions'

    if ([version]($oldVersion -replace '\+.*$', '') -ge [version]'0.7.3') {
        Write-Host '4. the older version waits in the light tray mode, the newer one is started'
        $env:BETTERNOTEPAD_STUB = '1'
        $from = LogLines
        $null = Start-App $oldExe @('--minimized')
        Check (Wait-For { (Test-Path $log) -and @(Get-Content $log | Select-Object -Skip $from | Select-String -Pattern 'tray: light mode, the program loads' -SimpleMatch).Count -gt 0 }) 'the older version is in light mode'
        Remove-Item Env:\BETTERNOTEPAD_STUB
        $null = Start-App $newExe @()
        Check (Wait-For { (Running $oldExe) -eq 0 -and (Running $newExe) -eq 1 }) 'the newer version took its place'
        Start-Sleep -Seconds 4
        Quit
        $tabs = Tabs
        Check (($tabs -join ' | ') -eq 'file a.txt | file b.txt | file c.txt') "tabs: $($tabs -join ' | ')"
    }

    $errors = @(Select-String -Path $log -Pattern '\[ERROR\]' | ForEach-Object { $_.Line })
    Check ($errors.Count -eq 0) 'no errors in the log'
    $errors | Select-Object -First 10 | ForEach-Object { Write-Host "  ! $_" -ForegroundColor Yellow }
}
finally {
    Remove-Item Env:\BETTERNOTEPAD_STUB, Env:\DOTNET_BUNDLE_EXTRACT_BASE_DIR -ErrorAction SilentlyContinue
    if ((Running $oldExe) + (Running $newExe) -gt 0) {
        [void](Run-App $newExe @('--quit'))
        Start-Sleep -Seconds 3
        Get-Process BetterNotepad -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq $oldExe -or $_.Path -eq $newExe } | Stop-Process -Force
    }
}
if ($failures.Count -gt 0) { Write-Host "TAKEOVER TEST FAILED: $($failures.Count)" -ForegroundColor Red; exit 1 }
Write-Host 'TAKEOVER TEST OK'
