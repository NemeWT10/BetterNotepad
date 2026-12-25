# Opens HTML and RTF files that our copy commands wrote (without the header of the clipboard) in the real Word and Excel and writes what
# they understood: texts, bold, colors, lists, tables, pictures; values, number formats, fills, merged cells.
#   powershell -File read-back.ps1 -InDir dir        *.htm, *.rtf; tables also in Excel
param([Parameter(Mandatory)][string]$InDir, [int]$TimeoutSeconds = 120)
. (Join-Path $PSScriptRoot 'OfficeCom.ps1')
$InDir = [IO.Path]::GetFullPath($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($InDir))
if (-not $InDir.StartsWith($script:ProjectRoot + '\', [StringComparison]::OrdinalIgnoreCase)) { throw "Only files inside $($script:ProjectRoot) are used: $InDir" }

function Get-Hex($Color) { if ($Color -isnot [ValueType]) { 'several' } elseif ($Color -lt 0) { 'auto' } else { $Color = [long]$Color; '{0:X2}{1:X2}{2:X2}' -f ($Color -band 255), (($Color -shr 8) -band 255), (($Color -shr 16) -band 255) } }

Invoke-Office Word {
    param($app)
    foreach ($f in Get-ChildItem -LiteralPath $InDir -File | Where-Object { $_.Extension -in '.htm', '.rtf' } | Sort-Object Name) {
        "== Word: $($f.Name)"
        # read-only, no question about the kind of file, not into the list of recent files
        $d = $app.Documents.Open($f.FullName, $false, $true, $false)
        try {
            foreach ($p in $d.Paragraphs) {
                $r = $p.Range
                if ($r.Information(12)) { continue }
                $looks = @(foreach ($w in $r.Words) { if ($w.Bold -eq -1 -or $w.Italic -eq -1 -or $w.Font.Color -gt 0) { "$($w.Text.Trim())[$(if ($w.Bold -eq -1) { 'b' })$(if ($w.Italic -eq -1) { 'i' }) $(Get-Hex $w.Font.Color)]" } })
                "  P style=$($p.Style.NameLocal) outline=$($p.OutlineLevel) list=$($r.ListFormat.ListType)/$($r.ListFormat.ListLevelNumber) align=$($p.Alignment) size=$($r.Font.Size) font=$($r.Font.Name) : $($r.Text.Trim()) | $($looks -join ' ')"
            }
            foreach ($t in $d.Tables) {
                "  TABLE $($t.Rows.Count) x $($t.Columns.Count)"
                foreach ($c in $t.Range.Cells) { "    [$($c.RowIndex),$($c.ColumnIndex)] align=$($c.Range.ParagraphFormat.Alignment) b=$($c.Range.Bold) fill=$(Get-Hex $c.Shading.BackgroundPatternColor) color=$(Get-Hex $c.Range.Font.Color) : $($c.Range.Text.TrimEnd([char]7, [char]13))" }
            }
            "  PICTURES inline $($d.InlineShapes.Count), floating $($d.Shapes.Count)" + $(foreach ($i in $d.InlineShapes) { "  $([Math]::Round($i.Width)) x $([Math]::Round($i.Height)) type $($i.Type)" })
        }
        finally { $d.Saved = $true; $d.Close($false) }
    }
} $TimeoutSeconds

Invoke-Office Excel {
    param($app)
    foreach ($f in Get-ChildItem -LiteralPath $InDir -Filter '*.htm' -File | Sort-Object Name) {
        "== Excel: $($f.Name)"
        $b = $app.Workbooks.Open($f.FullName, 0, $true)
        try {
            $u = $b.Worksheets.Item(1).UsedRange
            foreach ($c in $u.Cells) {
                if ($null -eq $c.Value2 -and $c.Interior.ColorIndex -lt 0) { continue }
                "  $($c.Address($false, $false)) value=$($c.Value2) ($(if ($null -ne $c.Value2) { $c.Value2.GetType().Name })) shown=$($c.Text) format=$(Get-En $c 'NumberFormat') b=$($c.Font.Bold) i=$($c.Font.Italic) color=$(Get-Hex $c.Font.Color) fill=$(if ($c.Interior.ColorIndex -lt 0) { '-' } else { Get-Hex $c.Interior.Color }) align=$($c.HorizontalAlignment)$(if ($c.MergeCells) { " merged=$($c.MergeArea.Address($false, $false))" })"
            }
        }
        finally { $b.Close($false) }
    }
} $TimeoutSeconds
