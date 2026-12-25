# Lets the installed PowerPoint open presentations of the test corpus and writes what it shows, as the reference for our own drawing:
#   <OutDir>\<name>\slides.pdf, slide-N.png (1920 px wide), lines.json (every text line PowerPoint laid out), pdf-lines.json (the same from
#   the PDF, with baselines and words).
#
#   powershell -File powerpoint-ref.ps1 -In a.pptx -OutDir root                          one file
#   powershell -File powerpoint-ref.ps1 -InDir folder -OutDir root [-Filter 0*] [-Force]  a folder, in batches; files with newer references are skipped
#   ... -CopyDir dir      also saves PowerPoint's own copy there, to compare with the original; the name of the user is taken out of it
#   ... -SaveOld dir      also saves the presentation there in the format of PowerPoint 97-2003 (.ppt, .pps or .pot), without the names of the user and
#                         the computer. Files of that format can be given like all others; what is written about them goes to old-<name>.
#   ... -Refit            fits shapes to their text anew before anything is written: PowerPoint works out "resize shape" only when a text is
#                         edited, so every such shape has its setting turned off and on again, in memory only. Results go to <name>-refit.
#                         "Shrink text" is NOT worked out again: without a window PowerPoint drops the stored scale and does not find a new one
#                         (tried: setting off and on, editing the text, changing the height), so those texts are left as the file has them.
#   ... -Sites            instead of the usual files writes sites.json: the connection sites of every shape, found by gluing connectors to them in
#                         memory. "shape" is the name of the shape, idx counts from 0 as in a:stCxn, x and y are parts of its width and height.
#   ... -Looks            on a deck with one shape: how PowerPoint writes every animation, transition, shape style and freshly inserted object, and
#                         the names of its commands (animations.pptx, transitions.pptx, styles.pptx, new.pptx, looks.json, ui-labels.json).
#   ... -Behaviour        what becomes of slides that are duplicated, given each other layout or followed by a new one: <name>-result.pptx.
#   ... -Setup            other slide sizes, placeholders put on layouts, footers of new slides: <name>-<what was done>.pptx.
#   ... -Film             makes a film of the show with the times of the file: <name>.mp4, 1280 x 720, 30 pictures per second. Only for
#                         show-moments.pptx (24 s; -In), and given 4 minutes. A file the user opens meanwhile: the film goes on to its end in the
#                         background, messages are switched on again at once, then the program is left to them.
#
# How it stays out of the way of the person at the computer:
#   - PowerPoint runs only once per user. The script does nothing while any POWERPNT process exists, and looks at nothing but its existence.
#   - One automation at a time, shared with the Word / Excel scripts (mutex Global\BetterNotepadOffice); never parallel, never nested.
#   - Files are opened read-only and without a window, macros off, no alerts; only files inside this project.
#   - Before closing, and between files, the list of open presentations is compared with ours. Anything else means that somebody opened a
#     file meanwhile and got our instance: then PowerPoint is made visible and left running, and the script ends with code 3.
#   - A watchdog ends a hanging PowerPoint, only the process started here (id and start time), and only while it shows no window.
#
# What remains risky:
#   - Between the check and the start (well under a second) the user could start PowerPoint; the script then notices that the process is not
#     its own and lets go of it without closing anything.
#   - A file the user opens during a run lands in our instance. It is left alone, but it opens with macros disabled and without alerts until
#     PowerPoint is closed. Short batches keep that time small.
#   - PowerPoint decides by itself whether an opened file enters its list of recent files; there is no switch for it, and the list is not
#     looked at here.
#   - With alerts off a repair can be silent. That is why slides and shapes are counted against the file and a copy can be compared.
#   - Fonts missing on this computer are replaced silently; references hold only for the same set of fonts.
param([string]$In, [string]$InDir, [Parameter(Mandatory)][string]$OutDir, [string]$Filter = '*', [string]$CopyDir = '', [string]$SaveOld = '', [switch]$OpenOnly, [switch]$Refit, [switch]$Sites, [switch]$Looks, [switch]$Behaviour, [switch]$Setup, [switch]$Film, [switch]$NoImages, [switch]$Force,
    [int]$BatchSize = 6, [int]$SecondsPerFile = 45)

$officeCom = @('..\..\OfficeCorpus\OfficeCom.ps1', '..\..\office-corpus\tool\OfficeCom.ps1') | ForEach-Object { Join-Path $PSScriptRoot $_ } | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $officeCom) { throw 'OfficeCom.ps1 of the Word / Excel corpus was not found.' }
. $officeCom
$refTool = @('..\..\office-corpus\tool', '..\..\OfficeCorpus') | ForEach-Object { Join-Path $PSScriptRoot "$_\RefTool\bin\Release\net10.0-windows\RefTool.exe" } | Where-Object { Test-Path $_ } | Select-Object -First 1
if ([bool]$In -eq [bool]$InDir) { throw 'Give either -In or -InDir.' }
if ($Film -and (-not $In -or $CopyDir -or $SaveOld -or $OpenOnly -or $Refit -or $Sites -or $Looks -or $Behaviour -or $Setup)) { throw '-Film goes with -In and with no other task.' }
if ($Film -and (Split-Path $In -Leaf) -ne 'show-moments.pptx') { throw '-Film is only for show-moments.pptx.' }
# The film has a limit of its own (240 s); the watchdog comes after it, not before.
if ($Film) { $SecondsPerFile = [Math]::Max($SecondsPerFile, 270) }

if (-not ('SlidesCorpus.PowerPoint' -as [type])) {
    $code = Get-ChildItem -LiteralPath $PSScriptRoot -Filter 'PowerPoint*.cs' | Sort-Object Name | ForEach-Object { [IO.File]::ReadAllText($_.FullName) }
    Add-Type -ReferencedAssemblies Microsoft.CSharp, System.Core, System.Management -TypeDefinition ($code -join "`n")
}

function Get-InProject([string]$Path) {
    $full = [IO.Path]::GetFullPath($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path))
    if (-not $full.StartsWith($script:ProjectRoot + '\', [StringComparison]::OrdinalIgnoreCase)) { throw "Only files inside $($script:ProjectRoot) are used: $full" }
    $full
}

function Test-Old([string]$File) { [IO.Path]::GetExtension($File) -in '.ppt', '.pps', '.pot' }
function Get-Target([string]$File) { Join-Path $OutDir ($(if (Test-Old $File) { 'old-' }) + [IO.Path]::GetFileNameWithoutExtension($File) + $(if ($Refit) { '-refit' })) }

# PowerPoint signs what it saves with the name of the user.
function Remove-Author([string]$File) {
    $zip = [IO.Compression.ZipFile]::Open($File, 'Update')
    try {
        foreach ($part in 'docProps/core.xml', 'docProps/app.xml') {
            $entry = $zip.GetEntry($part)
            if (-not $entry) { continue }
            $reader = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
            $xml = $reader.ReadToEnd(); $reader.Dispose()
            $xml = $xml -replace '(<(dc:creator|cp:lastModifiedBy)>)[^<]*', '$1Autor Testowy' -replace '(<(Company|Manager)>)[^<]*', '$1'
            $entry.Delete()
            $writer = New-Object IO.StreamWriter($zip.CreateEntry($part).Open(), (New-Object Text.UTF8Encoding($false)))
            $writer.Write($xml); $writer.Dispose()
        }
    }
    finally { $zip.Dispose() }
}

# A film cannot be cleaned like a presentation. This only tells whether what is written beside its pictures ("mdat") names the user or the computer.
function Test-FilmNames([string]$File) {
    if (-not (Test-Path -LiteralPath $File)) { return }
    $bytes = [IO.File]::ReadAllBytes($File)
    $latin = [Text.Encoding]::GetEncoding(28591)
    $texts = ''
    for ($at = 0L; $at + 8 -le $bytes.Length; $at += $size) {
        $size = [long]$bytes[$at] * 16777216 + $bytes[$at + 1] * 65536 + $bytes[$at + 2] * 256 + $bytes[$at + 3]
        if ($size -eq 1) { $size = 0L; foreach ($i in 8..15) { $size = $size * 256 + $bytes[$at + $i] } }
        if ($size -lt 8 -or $at + $size -gt $bytes.Length) { $size = $bytes.Length - $at }
        if ($latin.GetString($bytes, $at + 4, 4) -ne 'mdat') { $texts += $latin.GetString($bytes, $at, $size) }
    }
    $named = @(Get-PrivateStrings | Where-Object { $texts.Contains($latin.GetString([Text.Encoding]::UTF8.GetBytes($_))) -or $texts.Contains($latin.GetString([Text.Encoding]::Unicode.GetBytes($_))) })
    if ($named) { "  $(Split-Path $File -Leaf) names the user or the computer: it must not be passed on." }
}

Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$OutDir = Get-InProject $OutDir
if ($CopyDir) { $CopyDir = Get-InProject $CopyDir; New-Item -ItemType Directory -Force $CopyDir | Out-Null }
if ($SaveOld) { $SaveOld = Get-InProject $SaveOld; New-Item -ItemType Directory -Force $SaveOld | Out-Null }
if ($In) { $files = @(Get-InProject $In) }
else {
    $files = @(Get-ChildItem -LiteralPath (Get-InProject $InDir) -File | Where-Object { $_.Extension -in '.pptx', '.pptm', '.potx', '.ppsx', '.ppt', '.pps', '.pot' -and $_.BaseName -like $Filter -and -not $_.Name.StartsWith('~$') } | Sort-Object Name | ForEach-Object FullName)
}
$todo = @($files | Where-Object {
        $done = Get-Item -LiteralPath (Join-Path (Get-Target $_) 'lines.json') -ErrorAction SilentlyContinue
        $Force -or $Sites -or $Looks -or $Behaviour -or $Setup -or $Film -or $OpenOnly -or -not $done -or $done.LastWriteTime -lt (Get-Item -LiteralPath $_).LastWriteTime
    })
if ($todo.Count -eq 0) { 'All references are up to date.'; exit 0 }

$failed = @()
for ($at = 0; $at -lt $todo.Count; $at += $BatchSize) {
    $batch = @($todo[$at..([Math]::Min($at + $BatchSize, $todo.Count) - 1)])
    $run = New-Object SlidesCorpus.PowerPoint
    $run.Root = $script:ProjectRoot
    if ($CopyDir) { $run.CopyDir = $CopyDir }
    if ($SaveOld) { $run.OldDir = $SaveOld; $run.PrivateNames = [string[]]@(Get-PrivateStrings) }
    $run.OpenOnly = $OpenOnly
    $run.NoImages = $NoImages
    $run.Refit = $Refit
    $run.Sites = $Sites
    $run.Looks = $Looks
    $run.Behaviour = $Behaviour
    $run.Setup = $Setup
    $run.Film = $Film
    Invoke-OfficeExclusive { $run.Run([string[]]$batch, [string[]]@($batch | ForEach-Object { Get-Target $_ }), 30 + $SecondsPerFile * $batch.Count) }
    if ($CopyDir) { foreach ($file in $batch) { $copy = Join-Path $CopyDir ((Split-Path (Get-Target $file) -Leaf) + '.pptx'); if (Test-Path $copy) { Remove-Author $copy } } }
    if ($Looks -or $Behaviour -or $Setup) { foreach ($file in $batch) { Get-ChildItem -LiteralPath (Get-Target $file) -Filter '*.pptx' | ForEach-Object { Remove-Author $_.FullName } } }
    if ($Film) { foreach ($file in $batch) { Test-FilmNames (Join-Path (Get-Target $file) ([IO.Path]::GetFileNameWithoutExtension($file) + '.mp4')) } }
    $failed += $run.Failed
    if ($run.LeftToUser) { 'Stopped: a presentation that is not ours is open in this PowerPoint, or it shows a window. It was left running.'; exit 3 }
    if ($run.Problem) { "Stopped: $($run.Problem)"; exit 2 }
}
if ($refTool -and -not $OpenOnly -and -not $Sites -and -not $Looks -and -not $Behaviour -and -not $Setup -and -not $Film) {
    # Baselines and words, from the PDF.
    foreach ($file in $todo) {
        $target = Get-Target $file
        if (-not (Test-Path "$target\slides.pdf")) { continue }
        $temp = Join-Path $target 'pdf-temp'
        & $refTool pages "$target\slides.pdf" $temp --max-images 0 | Out-Null
        if (Test-Path "$temp\lines.json") { Move-Item -Force "$temp\lines.json" "$target\pdf-lines.json" }
        if (Test-Path $temp) { Remove-Item -Recurse -Force -Confirm:$false $temp }
    }
}
if ($failed) { "Failed: $($failed.Count) of $($todo.Count)"; exit 1 }
