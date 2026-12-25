<#
.SYNOPSIS
  Light tray mode (autostart with Windows): end-to-end check and memory numbers.

.DESCRIPTION
  Runs BetterNotepad.exe --test-mode on the hidden desktop (tools\HiddenDesktopRunner) with a data folder under
  tests\output\stub and own fixture files only. Steps:
    1. a normal start and a clean quit (writes settings, session and tray.state);
    2. "--minimized": the light mode must run and load nothing of the UI framework; its counters are sampled from outside;
    3. a second start with a file: the program takes over in the same process and opens the file;
    4. "--quit" while in light mode ends the process;
    5. every other way out (icon click, menu, hotkeys, update found) through BETTERNOTEPAD_STUB_WAKE.
  A test instance has no tray icon and registers no hotkeys. Exit code 0 = all checks passed.
#>
param(
    [ValidateSet('Debug', 'Release')] [string] $Configuration = 'Release',
    [string] $Exe = ''
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$out = Join-Path $root 'tests\output\stub'
$runner = Join-Path $root 'tools\HiddenDesktopRunner\bin\Release\net10.0-windows\HiddenDesktopRunner.exe'
if ($Exe -eq '') { $Exe = Join-Path $root "src\BetterNotepad\bin\$Configuration\net10.0-windows\win-x64\BetterNotepad.exe" }
$Exe = (Resolve-Path $Exe).Path
foreach ($f in @($runner, $Exe)) { if (-not (Test-Path $f)) { throw "missing: $f" } }
if (-not $Exe.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { throw "the exe must live inside the repository: $Exe" }

$data = Join-Path $out 'data'
if (Test-Path $out) { Remove-Item $out -Recurse -Force }
New-Item -ItemType Directory -Force $data | Out-Null
$fixture = Join-Path $out 'opened by second start.txt'
Set-Content -Path $fixture -Value "light tray mode fixture`nline 2" -Encoding utf8
$log = Join-Path $data 'local\logs\app.log'
$env:DOTNET_BUNDLE_EXTRACT_BASE_DIR = Join-Path $root 'tests\output\perf\extract'
$failures = New-Object System.Collections.Generic.List[string]
function Check([bool] $ok, [string] $what) { if ($ok) { Write-Host "  ok   $what" } else { Write-Host "  FAIL $what" -ForegroundColor Red; $failures.Add($what) } }

# every start goes through the runner: even a start that should only talk to the running copy must never put a window on the user's desktop
function Start-App([string[]] $appArgs, [int] $timeout = 120) {
    $all = @('--timeout', "$timeout", '--', $Exe, '--test-mode', '--data-dir', $data) + $appArgs
    Start-Process -FilePath $runner -ArgumentList ($all | ForEach-Object { if ($_ -match '\s') { '"' + $_ + '"' } else { $_ } }) -PassThru -WindowStyle Hidden
}
function Run-App([string[]] $appArgs, [int] $timeout = 30) { $p = Start-App $appArgs $timeout; $p.WaitForExit(); $p.ExitCode }
function Instance { Get-Process BetterNotepad -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq $Exe } | Select-Object -First 1 }
function Wait-Gone([int] $seconds = 15) { for ($i = 0; $i -lt $seconds * 4; $i++) { if (-not (Instance)) { return $true }; Start-Sleep -Milliseconds 250 }; $false }
function Wait-Log([string] $pattern, [int] $seconds = 30, [int] $from = 0) {
    for ($i = 0; $i -lt $seconds * 4; $i++) {
        if ((Test-Path $log) -and (@(Get-Content $log | Select-Object -Skip $from | Select-String -Pattern $pattern -SimpleMatch).Count -gt 0)) { return $true }
        Start-Sleep -Milliseconds 250
    }
    $false
}
function LogLines { if (Test-Path $log) { @(Get-Content $log).Count } else { 0 } }
function Counters([string] $label) {
    $p = Instance
    if (-not $p) { Write-Host "  $label : no process"; return $null }
    $p.Refresh()
    $native = @($p.Modules | ForEach-Object { $_.ModuleName })
    $c = [pscustomobject]@{ label = $label; ws_mb = [math]::Round($p.WorkingSet64 / 1MB, 1); private_mb = [math]::Round($p.PrivateMemorySize64 / 1MB, 1); threads = $p.Threads.Count; handles = $p.HandleCount; cpu_ms = [math]::Round($p.TotalProcessorTime.TotalMilliseconds); modules = $native.Count; wpfgfx = [bool]($native -match 'wpfgfx'); d3d = [bool]($native -match '^d3d9') }
    Write-Host ("  {0}: private {1} MB, working set {2} MB, threads {3}, handles {4}, CPU {5} ms, native modules {6}, wpfgfx {7}, d3d9 {8}" -f $c.label, $c.private_mb, $c.ws_mb, $c.threads, $c.handles, $c.cpu_ms, $c.modules, $c.wpfgfx, $c.d3d)
    $c
}

try {
    Write-Host '1. normal start, clean quit'
    $first = Start-App @()
    for ($i = 0; $i -lt 60 -and -not (Test-Path (Join-Path $data 'local\tray.state')); $i++) { Start-Sleep -Milliseconds 250 }
    Check (Test-Path (Join-Path $data 'local\tray.state')) 'tray.state written by the full program'
    Start-Sleep -Seconds 2
    [void](Run-App @('--quit'))
    Check (Wait-Gone) 'quit on request'
    Check (Test-Path (Join-Path $data 'local\session\session.json')) 'session saved'

    Write-Host '2. autostart: light tray mode'
    $env:BETTERNOTEPAD_STUB = '1'
    $from = LogLines
    $stub = Start-App @('--minimized')
    Check (Wait-Log 'tray: light mode, the program loads' 20 $from) 'light mode entered'
    Start-Sleep -Seconds 8 # its own trim runs 3 s after the start
    $c = Counters 'light mode'
    @(Get-Content $log | Select-Object -Skip $from | Select-String -Pattern 'tray: light mode at rest:' -SimpleMatch | ForEach-Object { $_.Line -replace '^.*at rest: ', '  light mode, its own counters: ' }) | Select-Object -First 1 | Write-Host
    Check ($null -ne $c -and -not $c.wpfgfx -and -not $c.d3d) 'no graphics libraries loaded'
    $cpu0 = if ($c) { $c.cpu_ms } else { 0 }
    Start-Sleep -Seconds 10
    $c2 = Counters 'light mode +10 s'
    Check ($null -ne $c2 -and ($c2.cpu_ms - $cpu0) -le 16) 'no CPU used while waiting'

    Write-Host '3. second start with a file: the program takes over'
    Check ((Run-App @($fixture)) -eq 0) 'second start handed the file over'
    Check (Wait-Log 'tray: the program took over (Message)' 30 $from) 'program took over in the same process'
    $loaded = @(Get-Content $log | Select-Object -Skip $from | Select-String -Pattern 'tray: light mode had loaded:' -SimpleMatch | ForEach-Object { $_.Line })
    Check ($loaded.Count -gt 0 -and $loaded[0] -notmatch 'Presentation|WindowsBase|System\.Xaml') 'light mode had nothing of the UI framework loaded'
    Start-Sleep -Seconds 3
    [void](Counters 'full program (window shown)')
    [void](Run-App @('--quit'))
    Check (Wait-Gone) 'quit on request'
    $session = Get-Content (Join-Path $data 'local\session\session.json') -Raw
    Check ($session -match 'opened by second start') 'the file is in the session'

    Write-Host '4. --quit while in light mode'
    $from = LogLines
    $stub = Start-App @('--minimized')
    Check (Wait-Log 'tray: light mode, the program loads' 20 $from) 'light mode entered'
    [void](Run-App @('--quit'))
    Check (Wait-Gone 10) 'light mode ended the process'
    Check (Wait-Log 'tray: light mode ends (Quit)' 5 $from) 'ended by the quit request'

    Write-Host '5. the other ways out'
    foreach ($reason in 'Show', 'Summon', 'Menu', 'Ghost', 'Update') {
        $from = LogLines
        # Show waits until the light mode has settled (3 s after its start): what is loaded then is what stays loaded
        $env:BETTERNOTEPAD_STUB_WAKE = "$(if ($reason -eq 'Show') { 5000 } else { 1500 }):$reason"
        $stub = Start-App @('--minimized')
        $took = Wait-Log "tray: the program took over ($reason)" 30 $from
        Check $took "$reason -> program took over"
        if ($reason -eq 'Show') {
            $loaded = @(Get-Content $log | Select-Object -Skip $from | Select-String -Pattern 'tray: light mode had loaded:' -SimpleMatch | ForEach-Object { $_.Line })
            Check ($loaded.Count -gt 0 -and $loaded[0] -notmatch 'Presentation|WindowsBase|System\.Xaml|System\.Text\.Json|System\.Net') 'light mode at rest: no UI framework, no JSON, no network libraries'
            if ($loaded.Count -gt 0) { Write-Host "  $($loaded[0] -replace '^.*had loaded: ', 'assemblies in light mode: ')" }
        }
        $line = @(Get-Content $log | Select-Object -Skip $from | Select-String -Pattern 'tray: the program took over' -SimpleMatch | ForEach-Object { $_.Line }) | Select-Object -First 1
        $visible = $line -match 'visible: True'
        if ($reason -in 'Show', 'Summon') { Check $visible "$reason shows the main window" } else { Check (-not $visible) "$reason leaves the main window hidden" }
        [void](Run-App @('--quit'))
        Check (Wait-Gone) "$reason quit"
    }
    Remove-Item Env:\BETTERNOTEPAD_STUB_WAKE

    Write-Host '6. the daily update check from the light mode (local fake server, own process)'
    function Start-FakeReleases([string] $tag) {
        $probe = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, 0)
        $probe.Start(); $port = $probe.LocalEndpoint.Port; $probe.Stop()
        $job = Start-Job -ArgumentList $port, $tag -ScriptBlock {
            param($port, $tag)
            $listener = New-Object System.Net.HttpListener
            $listener.Prefixes.Add("http://127.0.0.1:$port/")
            $listener.Start()
            while ($true) {
                # waiting in short steps: Stop-Job cannot end a job inside one long call
                $next = $listener.GetContextAsync()
                while (-not $next.Wait(200)) { }
                $ctx = $next.Result
                $bytes = [Text.Encoding]::UTF8.GetBytes('{"tag_name":"' + $tag + '","body":"test","assets":[]}')
                $ctx.Response.ContentType = 'application/json'
                $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
                $ctx.Response.Close()
            }
        }
        Start-Sleep -Seconds 2
        @{ Job = $job; Url = "http://127.0.0.1:$port/releases/latest" }
    }
    $state = Join-Path $data 'local\tray.state'

    $fake = Start-FakeReleases 'v0.0.1'
    try {
        $env:BETTERNOTEPAD_UPDATE_URL = $fake.Url
        $from = LogLines
        $stub = Start-App @('--minimized')
        Check (Wait-Log 'tray: light mode, the program loads' 20 $from) 'light mode entered'
        $noted = $false
        for ($i = 0; $i -lt 160 -and -not $noted; $i++) { Start-Sleep -Milliseconds 250; $noted = (Get-Content $state -Raw) -notmatch 'lastCheck=0\s' }
        Check $noted 'nothing newer: the time of the check is noted (first check 20 s after the start)'
        Check (@(Get-Content $log | Select-Object -Skip $from | Select-String -Pattern 'tray: light mode ends' -SimpleMatch).Count -eq 0) 'still in light mode after the check'
        [void](Counters 'light mode after a check')
        [void](Run-App @('--quit'))
        Check (Wait-Gone 10) 'quit'
        Remove-Item Env:\BETTERNOTEPAD_STUB
        $full = Start-App @()
        Start-Sleep -Seconds 4
        [void](Run-App @('--quit'))
        Check (Wait-Gone) 'full program quit'
        $env:BETTERNOTEPAD_STUB = '1'
        Check ((Get-Content (Join-Path $data 'roaming\settings.json') -Raw) -match '(?i)lastCheckUtc"\s*:\s*"\d{4}') 'the full program took the time of the check into its settings'
    }
    finally { Stop-Job $fake.Job; Remove-Job $fake.Job -Force }

    $fake = Start-FakeReleases 'v99.0.0'
    try {
        $env:BETTERNOTEPAD_UPDATE_URL = $fake.Url
        # a day has to have passed since the check above: the state says so
        (Get-Content $state -Raw) -replace 'lastCheck=\d+', 'lastCheck=0' | Set-Content -Path $state -NoNewline -Encoding utf8
        $from = LogLines
        $stub = Start-App @('--minimized')
        Check (Wait-Log 'tray: light mode, the program loads' 20 $from) 'light mode entered'
        Check (Wait-Log 'tray: the program took over (Update)' 45 $from) 'a newer release: the program took over to report it'
        [void](Run-App @('--quit'))
        Check (Wait-Gone) 'quit'
    }
    finally { Stop-Job $fake.Job; Remove-Job $fake.Job -Force; Remove-Item Env:\BETTERNOTEPAD_UPDATE_URL -ErrorAction SilentlyContinue }

    $errors = @(Select-String -Path $log -Pattern '\[ERROR\]' | ForEach-Object { $_.Line })
    Check ($errors.Count -eq 0) 'no errors in the log'
    $errors | Select-Object -First 10 | ForEach-Object { Write-Host "  ! $_" -ForegroundColor Yellow }
}
finally {
    Remove-Item Env:\BETTERNOTEPAD_STUB, Env:\BETTERNOTEPAD_STUB_WAKE, Env:\BETTERNOTEPAD_UPDATE_URL, Env:\DOTNET_BUNDLE_EXTRACT_BASE_DIR -ErrorAction SilentlyContinue
    $left = Instance
    if ($left) { [void](Run-App @('--quit')); if (-not (Wait-Gone 5)) { Stop-Process -Id $left.Id -Force } }
}
if ($failures.Count -gt 0) { Write-Host "STUB TEST FAILED: $($failures.Count)" -ForegroundColor Red; exit 1 }
Write-Host 'STUB TEST OK'
