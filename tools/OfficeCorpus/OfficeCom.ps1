# Shared helpers for driving the installed Word / Excel: one automation at a time (named mutex), always a new
# hidden instance, a watchdog that stops only that instance, and a clean shutdown.
# Dot-source it. Scripts that contain non-ASCII text must be saved as UTF-8 with BOM (Windows PowerShell 5.1).

$ErrorActionPreference = 'Stop'
$script:Missing = [Type]::Missing
# Every file the automation opens lies under here: the main checkout of the repository, also when the scripts
# run from a linked working tree or from a copy inside it.
$script:ProjectRoot = & git -C $PSScriptRoot rev-parse --path-format=absolute --git-common-dir 2>$null
if (-not $script:ProjectRoot) { throw 'Run these scripts from inside the repository.' }
$script:ProjectRoot = [IO.Path]::GetFullPath((Split-Path $script:ProjectRoot -Parent))

if (-not ('OfficeCorpus.Native' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
namespace OfficeCorpus
{
    public static class Native
    {
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
        public static int ProcessOfWindow(long hwnd) { uint pid; GetWindowThreadProcessId(new IntPtr(hwnd), out pid); return (int)pid; }
    }

    // Kills one process (ours, identified by id and start time) when the automation takes too long.
    public sealed class Watchdog : IDisposable
    {
        readonly Timer _timer;
        public bool Fired;
        public Watchdog(int pid, DateTime started, int seconds)
        {
            _timer = new Timer(_ =>
            {
                try { var p = Process.GetProcessById(pid); if (p.StartTime == started) { Fired = true; p.Kill(); } }
                catch (Exception) { }
            }, null, seconds * 1000, Timeout.Infinite);
        }
        public void Dispose() { _timer.Dispose(); }
    }
}
'@
}

# The parameter names here and in Invoke-Office must differ: script blocks see the caller's variables.
function Invoke-OfficeExclusive([scriptblock]$ExclusiveBody, [int]$WaitSeconds = 900) {
    $mutex = New-Object System.Threading.Mutex($false, 'Global\BetterNotepadOffice')
    $owned = $false
    try {
        try { $owned = $mutex.WaitOne([TimeSpan]::FromSeconds($WaitSeconds)) }
        catch [System.Threading.AbandonedMutexException] { $owned = $true }
        if (-not $owned) { throw "Another Office automation held the mutex for more than $WaitSeconds s." }
        & $ExclusiveBody
    }
    finally {
        if ($owned) { $mutex.ReleaseMutex() }
        $mutex.Dispose()
    }
}

# Automation instances of Word / Excel now running (anybody's); the user's own windows have no /Automation switch.
function Get-AutomationProcesses([string]$Image) {
    @(Get-CimInstance Win32_Process -Filter "Name='$Image.EXE'" | Where-Object { $_.CommandLine -match '/automation' })
}

function Start-OfficeApp([ValidateSet('Word', 'Excel')][string]$Kind, [int]$TimeoutSeconds) {
    $image = if ($Kind -eq 'Word') { 'WINWORD' } else { 'EXCEL' }
    $running = Get-AutomationProcesses $image
    if ($running.Count -gt 1) {
        throw "$($running.Count) automation instances of $image are already running (ids $($running.ProcessId -join ', ')). Something is leaking them; not starting another."
    }
    $before = @(Get-Process -Name $image -ErrorAction SilentlyContinue | ForEach-Object Id)
    $app = New-Object -ComObject "$Kind.Application"
    $process = $null
    $ours = $false
    try {
        $probe = $null
        if ($Kind -eq 'Word') {
            # A window is needed to learn which process we got.
            $probe = $app.Documents.Add()
            $hwnd = $probe.ActiveWindow.Hwnd
        }
        else { $hwnd = $app.Hwnd }
        $processId = [OfficeCorpus.Native]::ProcessOfWindow($hwnd)
        if ($processId -eq 0 -or $before -contains $processId) {
            if ($probe) { $probe.Saved = $true; $probe.Close($false) }
            throw "$Kind did not start a separate instance; nothing was touched."
        }
        $ours = $true
        $process = Get-Process -Id $processId
        if ($probe) { $probe.Saved = $true; $probe.Close($false) }
        $app.Visible = $false
        $app.DisplayAlerts = if ($Kind -eq 'Word') { 0 } else { $false }
        $app.AutomationSecurity = 3
        if ($Kind -eq 'Excel') { $app.ScreenUpdating = $false; $app.EnableEvents = $false }
        [pscustomobject]@{
            Kind = $Kind; App = $app; Process = $process
            Watchdog = New-Object OfficeCorpus.Watchdog($processId, $process.StartTime, $TimeoutSeconds)
        }
    }
    catch {
        # Whatever failed, the instance New-Object started must not stay behind. A shared one is left alone.
        if ($ours -or $before.Count -eq 0) {
            try { if ($Kind -eq 'Word') { $app.NormalTemplate.Saved = $true; $app.Quit([ref]$false) } else { $app.Quit() } } catch { }
            if ($process -and -not $process.WaitForExit(15000)) { try { $process.Kill() } catch { } }
        }
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch { }
        throw
    }
}

function Stop-OfficeApp($Session) {
    $app = $Session.App
    $Session.Watchdog.Dispose()
    # A file the user opened meanwhile may have landed in our instance: then it is handed over, not closed.
    $files = if ($Session.Kind -eq 'Word') { @($app.Documents) } else { @($app.Workbooks) }
    $foreign = @($files | Where-Object { $_.Path -and -not $_.FullName.StartsWith($script:ProjectRoot, [StringComparison]::OrdinalIgnoreCase) })
    if ($foreign.Count -gt 0) {
        $app.DisplayAlerts = if ($Session.Kind -eq 'Word') { -1 } else { $true }
        $app.Visible = $true
        Write-Warning "$($Session.Kind): a file from outside the project is open in the automation instance; it was left running."
        return
    }
    try {
        if ($Session.Kind -eq 'Word') {
            while ($app.Documents.Count -gt 0) { $d = $app.Documents.Item(1); $d.Saved = $true; $d.Close($false) }
            $app.NormalTemplate.Saved = $true
            $app.Quit([ref]$false)
        }
        else {
            while ($app.Workbooks.Count -gt 0) { $app.Workbooks.Item(1).Close($false) }
            $app.Quit()
        }
    }
    catch { Write-Warning "$($Session.Kind) did not quit cleanly: $($_.Exception.Message)" }
    try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) } catch { }
    $Session.App = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
    # Excel often lingers after Quit while the script still holds references; it has nothing open by then.
    if (-not $Session.Process.WaitForExit(6000)) {
        try { $Session.Process.Kill() } catch { }
        Write-Verbose "$($Session.Kind) (process $($Session.Process.Id), started by this script) was stopped."
    }
}

# Runs $Body with a new hidden Word / Excel passed as the only argument.
function Invoke-Office([ValidateSet('Word', 'Excel')][string]$Kind, [scriptblock]$OfficeWork, [int]$TimeoutSeconds = 300) {
    if ($global:OfficeCorpusRunning) { throw 'Invoke-Office calls cannot be nested.' }
    Invoke-OfficeExclusive {
        $global:OfficeCorpusRunning = $true
        $session = $null
        try {
        $session = Start-OfficeApp $Kind $TimeoutSeconds
        try { & $OfficeWork $session.App }
        catch {
            if ($session.Watchdog.Fired) { throw "$Kind was stopped after $TimeoutSeconds s: $($_.Exception.Message)" }
            throw
        }
        finally { Stop-OfficeApp $session }
        }
        finally { $global:OfficeCorpusRunning = $false }
    }
}

function Get-RefTool {
    $dll = Join-Path $PSScriptRoot 'RefTool\bin\Release\net10.0-windows\RefTool.exe'
    if (-not (Test-Path $dll)) {
        $out = & dotnet build (Join-Path $PSScriptRoot 'RefTool\RefTool.csproj') -c Release -nologo -v q -m:3 -nodeReuse:false 2>&1
        if ($LASTEXITCODE -ne 0) { throw "RefTool build failed: $($out -join "`n")" }
    }
    $dll
}

# Excel reads number formats and conditional-format formulas in the language of the caller: these pass en-US.
$script:EnUs = [Globalization.CultureInfo]'en-US'
function Set-En($Target, [string]$Name, $Value) {
    # Built by hand: @($Value) would unroll a two-dimensional array.
    $arguments = New-Object 'object[]' 1
    # Assigned in a branch each, not from an "if" expression, which unrolls arrays as well.
    if ($Value -is [psobject]) { $arguments[0] = $Value.psobject.BaseObject } else { $arguments[0] = $Value }
    [void]$Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::SetProperty, $null, $Target, $arguments, $script:EnUs)
}
function Get-En($Target, [string]$Name) { $Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::GetProperty, $null, $Target, $null, $script:EnUs) }
function Invoke-En($Target, [string]$Name, [object[]]$Arguments) {
    $Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::InvokeMethod, $null, $Target, $Arguments, $script:EnUs)
}

# Strings that must not appear in any produced file: the account, computer and Office user names.
function Get-PrivateStrings($App) {
    $list = @($env:USERNAME, $env:COMPUTERNAME)
    if ($App) { try { $list += $App.UserName; $list += $App.UserInitials } catch { } }
    $office = Get-ItemProperty 'HKCU:\Software\Microsoft\Office\Common\UserInfo' -ErrorAction SilentlyContinue
    if ($office) { $list += $office.UserName; $list += $office.UserInitials; $list += $office.Company }
    @($list | Where-Object { $_ -and $_.Trim().Length -ge 3 } | ForEach-Object { $_.Trim() } | Select-Object -Unique)
}
