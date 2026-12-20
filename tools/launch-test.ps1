<#
.SYNOPSIS
  Which ways of starting the program add a tab? End-to-end check on the hidden desktop.

.DESCRIPTION
  Runs BetterNotepad.exe --test-mode (tools\HiddenDesktopRunner) with a data folder under tests\output\launch and own
  fixture files, quits it cleanly after every step and reads the tabs from the saved session. Rule under test: starting
  the program never adds a tab unless there is none (or a file was passed); only the "new note" hotkey makes one.
  Exit code 0 = all checks passed.
#>
param(
    [ValidateSet('Debug', 'Release')] [string] $Configuration = 'Release',
    [string] $Exe = ''
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$out = Join-Path $root 'tests\output\launch'
$runner = Join-Path $root 'tools\HiddenDesktopRunner\bin\Release\net10.0-windows\HiddenDesktopRunner.exe'
if ($Exe -eq '') { $Exe = Join-Path $root "src\BetterNotepad\bin\$Configuration\net10.0-windows\win-x64\BetterNotepad.exe" }
$Exe = (Resolve-Path $Exe).Path
foreach ($f in @($runner, $Exe)) { if (-not (Test-Path $f)) { throw "missing: $f" } }
if (-not $Exe.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { throw "the exe must live inside the repository: $Exe" }

$data = Join-Path $out 'data'
if (Test-Path $out) { Remove-Item $out -Recurse -Force }
New-Item -ItemType Directory -Force $data | Out-Null
$fileA = Join-Path $out 'notes a.txt'
$fileB = Join-Path $out 'readme b.md'
Set-Content -Path $fileA -Value "launch test A`nline 2" -Encoding utf8
Set-Content -Path $fileB -Value "# launch test B`n`ntext" -Encoding utf8
$session = Join-Path $data 'local\session\session.json'
$log = Join-Path $data 'local\logs\app.log'
$env:DOTNET_BUNDLE_EXTRACT_BASE_DIR = Join-Path $out 'extract'
$failures = New-Object System.Collections.Generic.List[string]
function Check([bool] $ok, [string] $what) { if ($ok) { Write-Host "  ok   $what" } else { Write-Host "  FAIL $what" -ForegroundColor Red; $failures.Add($what) } }

function Start-App([string[]] $appArgs, [int] $timeout = 90) {
    $all = @('--timeout', "$timeout", '--', $Exe, '--test-mode', '--data-dir', $data) + $appArgs
    Start-Process -FilePath $runner -ArgumentList ($all | ForEach-Object { if ($_ -match '\s') { '"' + $_ + '"' } else { $_ } }) -PassThru -WindowStyle Hidden
}
function Run-App([string[]] $appArgs, [int] $timeout = 30) { $p = Start-App $appArgs $timeout; $p.WaitForExit(); $p.ExitCode }
function Instance { Get-Process BetterNotepad -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq $Exe } | Select-Object -First 1 }
function Wait-Gone([int] $seconds = 15) { for ($i = 0; $i -lt $seconds * 4; $i++) { if (-not (Instance)) { return $true }; Start-Sleep -Milliseconds 250 }; $false }
function Quit { [void](Run-App @('--quit')); if (-not (Wait-Gone)) { throw 'the test instance did not quit' } }
# the tabs of the saved session, in order: file name or the untitled name
function Tabs {
    $s = Get-Content $session -Raw -Encoding UTF8 | ConvertFrom-Json
    $byId = @{}
    foreach ($d in $s.Documents) { $byId[$d.Id] = if ($d.Path) { Split-Path $d.Path -Leaf } else { $d.UntitledName } }
    @($s.Windows | ForEach-Object { $_.Groups } | ForEach-Object { $_.Tabs } | ForEach-Object { $byId[$_] })
}
function Step([string] $what, [scriptblock] $do, [string[]] $expect) {
    & $do
    Quit
    $tabs = Tabs
    $same = ($tabs -join ' | ') -eq ($expect -join ' | ')
    Check $same ("{0}: {1}" -f $what, ($tabs -join ' | '))
    if (-not $same) { Write-Host "       expected: $($expect -join ' | ')" }
}
function Up([int] $ms = 2500) { Start-Sleep -Milliseconds $ms }

try {
    Write-Host 'A. nothing open yet'
    Step 'first start' { $null = Start-App @(); Up 3500 } @('nowy 1')
    Step 'second start' { $null = Start-App @(); Up } @('nowy 1')
    Step 'third start' { $null = Start-App @(); Up } @('nowy 1')

    Write-Host 'B. a file open from earlier (it takes the place of the untouched empty tab)'
    Step 'start with a file' { $null = Start-App @($fileA); Up } @('notes a.txt')
    Step 'plain start' { $null = Start-App @(); Up } @('notes a.txt')
    Step 'plain start again' { $null = Start-App @(); Up } @('notes a.txt')
    Step 'start with the file that is already open' { $null = Start-App @($fileA); Up } @('notes a.txt')

    Write-Host 'C. started again while it runs'
    Step 'second start without a file, twice' { $null = Start-App @(); Up; [void](Run-App @()); Up 800; [void](Run-App @()); Up 800 } @('notes a.txt')
    Step 'second start with another file' { $null = Start-App @(); Up; [void](Run-App @($fileB)); Up 1200 } @('notes a.txt', 'readme b.md')

    Write-Host 'D. autostart: light tray mode'
    $env:BETTERNOTEPAD_STUB = '1'
    Step 'light mode, then started again without a file' { $null = Start-App @('--minimized'); Up 1500; [void](Run-App @()); Up } @('notes a.txt', 'readme b.md')
    $env:BETTERNOTEPAD_STUB_WAKE = '800:Show'
    Step 'light mode, tray icon clicked' { $null = Start-App @('--minimized'); Up 3500 } @('notes a.txt', 'readme b.md')
    $env:BETTERNOTEPAD_STUB_WAKE = '800:Menu'
    Step 'light mode, tray menu opened' { $null = Start-App @('--minimized'); Up 3500 } @('notes a.txt', 'readme b.md')
    Remove-Item Env:\BETTERNOTEPAD_STUB_WAKE
    Step 'light mode, quit without ever opening' { $null = Start-App @('--minimized'); Up 1500 } @('notes a.txt', 'readme b.md')

    Write-Host 'E. the "new note" hotkey is the one way that adds a tab'
    $env:BETTERNOTEPAD_STUB_WAKE = '800:Summon'
    Step 'light mode, hotkey' { $null = Start-App @('--minimized'); Up 3500 } @('notes a.txt', 'readme b.md', 'nowy 1')
    Step 'light mode, hotkey again: the empty note is reused' { $null = Start-App @('--minimized'); Up 3500 } @('notes a.txt', 'readme b.md', 'nowy 1')
    Remove-Item Env:\BETTERNOTEPAD_STUB_WAKE, Env:\BETTERNOTEPAD_STUB

    if (Test-Path $log) {
        $errors = @(Select-String -Path $log -Pattern '\[ERROR\]' | ForEach-Object { $_.Line })
        Check ($errors.Count -eq 0) 'no errors in the log'
        $errors | Select-Object -First 10 | ForEach-Object { Write-Host "  ! $_" -ForegroundColor Yellow }
    }
}
finally {
    Remove-Item Env:\BETTERNOTEPAD_STUB, Env:\BETTERNOTEPAD_STUB_WAKE, Env:\DOTNET_BUNDLE_EXTRACT_BASE_DIR -ErrorAction SilentlyContinue
    $left = Instance
    if ($left) { [void](Run-App @('--quit')); if (-not (Wait-Gone 5)) { Stop-Process -Id $left.Id -Force } }
}
if ($failures.Count -gt 0) { Write-Host "LAUNCH TEST FAILED: $($failures.Count)" -ForegroundColor Red; exit 1 }
Write-Host 'LAUNCH TEST OK'
