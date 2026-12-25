<#
.SYNOPSIS
  The in-app update, end to end: an older exe finds a newer release, downloads it, verifies it, swaps itself and the
  new exe starts with the same tabs.

.DESCRIPTION
  Copies the older exe (-From) into tests\output\update\app, starts it with --test-mode on the hidden desktop
  (tools\HiddenDesktopRunner) in automatic update mode against a local fake of the releases endpoint that serves the
  newer exe (-To) and its .sha256. A test instance never restarts itself, so the script quits it and starts the swapped
  exe. Everything stays under tests\output\update; own fixture files only. Exit code 0 = all checks passed.
#>
param(
    [Parameter(Mandatory = $true)] [string] $From,
    [Parameter(Mandatory = $true)] [string] $To,
    [string] $Tag = ''
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$out = Join-Path $root 'tests\output\update'
$runner = Join-Path $root 'tools\HiddenDesktopRunner\bin\Release\net10.0-windows\HiddenDesktopRunner.exe'
$From = (Resolve-Path $From).Path
$To = (Resolve-Path $To).Path
foreach ($f in @($runner, $From, $To)) { if (-not (Test-Path $f)) { throw "missing: $f" } }
foreach ($f in @($From, $To)) { if (-not $f.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { throw "the exe must live inside the repository: $f" } }
$newVersion = (Get-Item $To).VersionInfo.ProductVersion
$oldVersion = (Get-Item $From).VersionInfo.ProductVersion
if ($Tag -eq '') { $Tag = 'v' + ($newVersion -replace '\+.*$', '') }

if (Test-Path $out) { Remove-Item $out -Recurse -Force }
$app = Join-Path $out 'app'
$data = Join-Path $out 'data'
$served = Join-Path $out 'served'
New-Item -ItemType Directory -Force $app, $served, (Join-Path $data 'roaming') | Out-Null
$exe = Join-Path $app 'BetterNotepad.exe'
Copy-Item $From $exe
Copy-Item $To (Join-Path $served 'BetterNotepad.exe')
$hash = (Get-FileHash $To -Algorithm SHA256).Hash.ToLower()
[IO.File]::WriteAllText((Join-Path $served 'BetterNotepad.exe.sha256'), "$hash  BetterNotepad.exe`n")
[IO.File]::WriteAllText((Join-Path $data 'roaming\settings.json'), '{ "schemaVersion": 1, "updates": { "mode": "auto" } }')
$fixture = Join-Path $out 'kept across the update.txt'
Set-Content -Path $fixture -Value "update test`nline 2" -Encoding utf8
$log = Join-Path $data 'local\logs\app.log'
$session = Join-Path $data 'local\session\session.json'
$env:DOTNET_BUNDLE_EXTRACT_BASE_DIR = Join-Path $out 'extract'
$failures = New-Object System.Collections.Generic.List[string]
function Check([bool] $ok, [string] $what) { if ($ok) { Write-Host "  ok   $what" } else { Write-Host "  FAIL $what" -ForegroundColor Red; $failures.Add($what) } }
function Start-App([string[]] $appArgs, [int] $timeout = 150) {
    $all = @('--timeout', "$timeout", '--', $exe, '--test-mode', '--data-dir', $data) + $appArgs
    Start-Process -FilePath $runner -ArgumentList ($all | ForEach-Object { if ($_ -match '\s') { '"' + $_ + '"' } else { $_ } }) -PassThru -WindowStyle Hidden
}
function Run-App([string[]] $appArgs) { $p = Start-App $appArgs 30; $p.WaitForExit(); $p.ExitCode }
function Instance { Get-Process BetterNotepad -ErrorAction SilentlyContinue | Where-Object { $_.Path -eq $exe } | Select-Object -First 1 }
function Wait-Gone([int] $seconds = 15) { for ($i = 0; $i -lt $seconds * 4; $i++) { if (-not (Instance)) { return $true }; Start-Sleep -Milliseconds 250 }; $false }
function Tabs {
    $s = Get-Content $session -Raw -Encoding UTF8 | ConvertFrom-Json
    @($s.Documents | ForEach-Object { if ($_.Path) { Split-Path $_.Path -Leaf } else { $_.UntitledName } })
}

$probe = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, 0)
$probe.Start(); $port = $probe.LocalEndpoint.Port; $probe.Stop()
$server = Start-Job -ArgumentList $port, $Tag, $served -ScriptBlock {
    param($port, $tag, $served)
    $listener = New-Object System.Net.HttpListener
    $listener.Prefixes.Add("http://127.0.0.1:$port/")
    $listener.Start()
    $size = (Get-Item (Join-Path $served 'BetterNotepad.exe')).Length
    $json = '{"tag_name":"' + $tag + '","body":"- test release","html_url":"http://127.0.0.1:' + $port + '/page","assets":[' +
        '{"name":"BetterNotepad.exe","size":' + $size + ',"browser_download_url":"http://127.0.0.1:' + $port + '/BetterNotepad.exe"},' +
        '{"name":"BetterNotepad.exe.sha256","size":84,"browser_download_url":"http://127.0.0.1:' + $port + '/BetterNotepad.exe.sha256"}]}'
    while ($true) {
        # waiting in short steps: Stop-Job cannot end a job inside one long call
        $next = $listener.GetContextAsync()
        while (-not $next.Wait(200)) { }
        $ctx = $next.Result
        $name = $ctx.Request.Url.AbsolutePath.TrimStart('/')
        $file = Join-Path $served $name
        if ($name -eq 'latest') { $bytes = [Text.Encoding]::UTF8.GetBytes($json); $ctx.Response.ContentType = 'application/json' }
        elseif (Test-Path $file) { $bytes = [IO.File]::ReadAllBytes($file); $ctx.Response.ContentType = 'application/octet-stream' }
        else { $bytes = @(); $ctx.Response.StatusCode = 404 }
        $ctx.Response.ContentLength64 = $bytes.Length
        if ($bytes.Length -gt 0) { $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length) }
        $ctx.Response.Close()
    }
}
Start-Sleep -Seconds 2

try {
    Write-Host "update $oldVersion -> $newVersion ($Tag)"
    $env:BETTERNOTEPAD_UPDATE_URL = "http://127.0.0.1:$port/latest"
    $null = Start-App @($fixture)
    $swapped = $false
    for ($i = 0; $i -lt 280 -and -not $swapped; $i++) { Start-Sleep -Milliseconds 500; $swapped = (Get-Item $exe).VersionInfo.ProductVersion -eq $newVersion }
    Check $swapped 'the older program downloaded the release, verified it and swapped its exe (first check 20 s after the start)'
    Check ((Get-FileHash $exe -Algorithm SHA256).Hash.ToLower() -eq $hash) 'the exe in place is the released file'
    # the running exe was renamed out of the way: the process now lives at another name in the same folder
    $running = @(Get-Process BetterNotepad* -ErrorAction SilentlyContinue | Where-Object { $_.Path -and $_.Path.StartsWith($app, [StringComparison]::OrdinalIgnoreCase) })
    Check ($running.Count -eq 1) 'the older program keeps running until it is restarted'
    [void](Run-App @('--quit'))
    Check (Wait-Gone) 'quit on request'
    Check ((Tabs) -contains 'kept across the update.txt') 'the open file is in the session'

    Remove-Item Env:\BETTERNOTEPAD_UPDATE_URL
    $null = Start-App @()
    Start-Sleep -Seconds 6
    $running = Instance
    Check ($null -ne $running -and $running.MainModule.FileVersionInfo.ProductVersion -eq $newVersion) "the new exe runs ($newVersion)"
    [void](Run-App @('--quit'))
    Check (Wait-Gone) 'quit on request'
    Check ((Tabs) -contains 'kept across the update.txt') 'the tabs came across the update'
    Check (@(Get-ChildItem $app -File).Count -eq 1) "nothing left next to the exe: $((Get-ChildItem $app -File).Name -join ', ')"
    if (Test-Path $log) {
        $errors = @(Select-String -Path $log -Pattern '\[ERROR\]|update failed|update: .*(error|denied)' | ForEach-Object { $_.Line })
        Check ($errors.Count -eq 0) 'no errors in the log'
        $errors | Select-Object -First 10 | ForEach-Object { Write-Host "  ! $_" -ForegroundColor Yellow }
        @(Select-String -Path $log -Pattern 'update' | ForEach-Object { $_.Line }) | Select-Object -First 6 | ForEach-Object { Write-Host "  log: $_" }
    }
}
finally {
    Stop-Job $server -ErrorAction SilentlyContinue; Remove-Job $server -Force -ErrorAction SilentlyContinue
    Remove-Item Env:\BETTERNOTEPAD_UPDATE_URL, Env:\DOTNET_BUNDLE_EXTRACT_BASE_DIR -ErrorAction SilentlyContinue
    $left = Instance
    if ($left) { [void](Run-App @('--quit')); if (-not (Wait-Gone 5)) { Stop-Process -Id $left.Id -Force } }
}
if ($failures.Count -gt 0) { Write-Host "UPDATE TEST FAILED: $($failures.Count)" -ForegroundColor Red; exit 1 }
Write-Host 'UPDATE TEST OK'
