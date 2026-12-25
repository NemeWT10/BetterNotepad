<#
.SYNOPSIS
  What is inside the published single-file exe, and what every file costs there compressed.

.DESCRIPTION
  Reads the bundle manifest of the exe (nothing is unpacked or started) and prints the files with their size and their
  compressed size, largest first, and the sums per group. -Compare lists the differences to another exe.
#>
param(
    [Parameter(Mandatory)] [string] $Exe,
    [string] $Compare = '',
    [int] $Top = 45
)

$ErrorActionPreference = 'Stop'

function Read-Bundle([string] $path) {
    $fs = [IO.File]::OpenRead((Resolve-Path $path).Path)
    $r = New-Object IO.BinaryReader($fs, [Text.Encoding]::UTF8)
    try {
        # the host's placeholder: the offset of the manifest, then this signature
        $signature = '8B1202B96A612038727B930214D7A03213F5B9E6EFAE3318EE3B2DCE24B36AAE'
        $head = $r.ReadBytes([Math]::Min(24MB, $fs.Length))
        $text = [Text.Encoding]::GetEncoding(28591).GetString($head)
        $needle = -join ($signature -split '(..)' | Where-Object { $_ } | ForEach-Object { [char][Convert]::ToInt32($_, 16) })
        $at = $text.IndexOf($needle, [StringComparison]::Ordinal)
        if ($at -lt 8) { throw "no bundle in $path" }
        $fs.Position = [BitConverter]::ToInt64($head, $at - 8)
        $major = $r.ReadUInt32(); [void]$r.ReadUInt32(); $count = $r.ReadInt32(); [void]$r.ReadString()
        if ($major -ge 2) { foreach ($i in 1..4) { [void]$r.ReadInt64() }; [void]$r.ReadUInt64() }
        $files = foreach ($i in 1..$count) {
            [void]$r.ReadInt64(); $size = $r.ReadInt64(); $packed = if ($major -ge 6) { $r.ReadInt64() } else { 0 }
            [void]$r.ReadByte(); $name = $r.ReadString()
            [pscustomobject]@{ Name = $name; Size = $size; Packed = if ($packed -gt 0) { $packed } else { $size } }
        }
        [pscustomobject]@{ Path = $path; Length = $fs.Length; Files = $files }
    }
    finally { $r.Dispose() }
}

function Group-Of([string] $name) {
    switch -Regex ($name) {
        '^BetterNotepad\.(Office|Word|Sheet|Slides)' { return 'Office files (own)' }
        '^BetterNotepad' { return 'app (own)' }
        '^(DocumentFormat|AvalonEdit|ICSharp|Markdig|Microsoft\.Web|WebView2|PDFium|pdfium|MetadataExtractor|XmpCore|PdfPig|UglyToad|Svg|DocSharp)' { return 'libraries' }
        '^(Presentation|WindowsBase|wpfgfx|System\.Windows|System\.Xaml|WindowsForms|UIAutomation|ReachFramework|DirectWrite|D3DCompiler|PenImc|vcruntime|Microsoft\.Win32\.SystemEvents|System\.Drawing|Microsoft\.VisualBasic|Accessibility|System\.Printing|System\.Design|System\.Private\.Windows)' { return 'desktop runtime' }
        default { return '.NET runtime' }
    }
}

$b = Read-Bundle $Exe
"{0}: {1:n0} bytes, {2} files, {3:n0} bytes unpacked, host {4:n0} bytes" -f $b.Path, $b.Length, $b.Files.Count, ($b.Files | Measure-Object Size -Sum).Sum, ($b.Length - ($b.Files | Measure-Object Packed -Sum).Sum)
$b.Files | Group-Object { Group-Of $_.Name } | ForEach-Object { [pscustomobject]@{ Group = $_.Name; Files = $_.Count; Size = ($_.Group | Measure-Object Size -Sum).Sum; Packed = ($_.Group | Measure-Object Packed -Sum).Sum } } |
    Sort-Object Packed -Descending | ForEach-Object { '{0,-24} {1,4} files {2,12:n0} -> {3,12:n0}' -f $_.Group, $_.Files, $_.Size, $_.Packed }
''
if ($Compare -ne '') {
    $old = @{}; (Read-Bundle $Compare).Files | ForEach-Object { $old[$_.Name] = $_ }
    $new = @{}; $b.Files | ForEach-Object { $new[$_.Name] = $_ }
    $changes = @(
    foreach ($n in (@($old.Keys) + @($new.Keys) | Sort-Object -Unique)) {
        $o = $old[$n]; $f = $new[$n]
        $d = $(if ($f) { $f.Packed } else { 0 }) - $(if ($o) { $o.Packed } else { 0 })
        if ([Math]::Abs($d) -ge 1024) { [pscustomobject]@{ Name = $n; Delta = $d; Text = '{0,12:n0}  {1} {2}' -f $d, $n, $(if (-not $o) { '(new)' } elseif (-not $f) { '(gone)' } else { '' }) } }
    })
    $changes | Sort-Object { [Math]::Abs($_.Delta) } -Descending | Select-Object -First $Top | ForEach-Object { $_.Text }
}
else { $b.Files | Sort-Object Packed -Descending | Select-Object -First $Top | ForEach-Object { '{0,12:n0} -> {1,12:n0}  {2}' -f $_.Size, $_.Packed, $_.Name } }
