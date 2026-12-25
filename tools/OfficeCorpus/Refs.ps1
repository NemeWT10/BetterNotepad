# Reference export with the real programs: PDF, page images and line positions; for Excel also every cell.
. (Join-Path $PSScriptRoot 'OfficeCom.ps1')

function Assert-InProject([string]$Path) {
    $full = [IO.Path]::GetFullPath($Path)
    if (-not $full.StartsWith($script:ProjectRoot + '\', [StringComparison]::OrdinalIgnoreCase)) { throw "Only files inside $($script:ProjectRoot) are opened: $full" }
    $full
}

function ConvertTo-PageImages([string]$Pdf, [string]$OutDir, [int]$MaxImages = 120) {
    $tool = Get-RefTool
    $out = & $tool pages $Pdf $OutDir --max-images $MaxImages
    if ($LASTEXITCODE -ne 0) { throw "RefTool failed for $Pdf" }
    "  $out"
}

function Export-WordRef($Word, [string]$In, [string]$OutDir, [string]$Password = '', [switch]$Markup, [switch]$NoImages) {
    $In = Assert-InProject $In
    $OutDir = Assert-InProject $OutDir
    New-Item -ItemType Directory -Force $OutDir | Out-Null
    $doc = $Word.Documents.Open($In, $false, $true, $false, $Password)
    try {
        $doc.ExportAsFixedFormat("$OutDir\word.pdf", 17, $false, 0, 0, 1, 1, 0, $false)
        # A second PDF with comments and tracked changes drawn in the margin.
        if ($Markup) { $doc.ExportAsFixedFormat("$OutDir\markup.pdf", 17, $false, 0, 0, 1, 1, 7, $false) }
    }
    finally { $doc.Saved = $true; $doc.Close([ref]0) }
    ConvertTo-PageImages "$OutDir\word.pdf" $OutDir $(if ($NoImages) { 0 } else { 120 })
}

function Add-JsonString([Text.StringBuilder]$Sb, [string]$Text) {
    [void]$Sb.Append('"')
    foreach ($ch in $Text.ToCharArray()) {
        if ($ch -eq '"') { [void]$Sb.Append('\"') }
        elseif ($ch -eq '\') { [void]$Sb.Append('\\') }
        elseif ([int]$ch -lt 32) { [void]$Sb.AppendFormat('\u{0:x4}', [int]$ch) }
        else { [void]$Sb.Append($ch) }
    }
    [void]$Sb.Append('"')
}

function Format-JsonNumber($Value) { ([double]$Value).ToString('R', [Globalization.CultureInfo]::InvariantCulture) }

$script:ErrorNames = @{ 2000 = '#NULL!'; 2007 = '#DIV/0!'; 2015 = '#VALUE!'; 2023 = '#REF!'; 2029 = '#NAME?'; 2036 = '#NUM!'; 2042 = '#N/A'
    2043 = '#GETTING_DATA'; 2045 = '#SPILL!'; 2046 = '#CONNECT!'; 2047 = '#BLOCKED!'; 2048 = '#UNKNOWN!'; 2049 = '#FIELD!'; 2050 = '#CALC!' }

# Range.Value2 / Formula2 give a 1-based two-dimensional array, or a single value for a single cell.
function Get-Item2($Array, [int]$Row, [int]$Column) { if ($Array -is [Array]) { $Array.GetValue($Row, $Column) } else { $Array } }

function Write-CellsJson($App, $Book, [string]$Path, [switch]$FormulaLocal, [int]$MaxRows = 2000, [int]$TextBudget = 6000) {
    $sb = New-Object Text.StringBuilder
    $format = [Globalization.CultureInfo]::CurrentCulture
    [void]$sb.Append('{"decimalSeparator":'); Add-JsonString $sb $App.International(3)
    [void]$sb.Append(',"thousandsSeparator":'); Add-JsonString $sb $App.International(4)
    [void]$sb.Append(',"listSeparator":'); Add-JsonString $sb $App.International(5)
    [void]$sb.Append(',"locale":'); Add-JsonString $sb $format.Name
    [void]$sb.Append(',"standardFont":'); Add-JsonString $sb $App.StandardFont
    [void]$sb.Append(",`"sheets`":[`n")
    $firstSheet = $true
    $textLeft = $TextBudget
    foreach ($sheet in @($Book.Worksheets)) {
        if (-not $firstSheet) { [void]$sb.Append(",`n") }
        $firstSheet = $false
        $used = $sheet.UsedRange
        $r0 = $used.Row; $c0 = $used.Column; $rows = $used.Rows.Count; $cols = $used.Columns.Count
        $lastRow = $r0 + $rows - 1; $lastCol = $c0 + $cols - 1
        [void]$sb.Append('{"name":'); Add-JsonString $sb $sheet.Name
        [void]$sb.Append(",`"visible`":$(if ($sheet.Visible -eq -1) { 'true' } else { 'false' }),`"usedRange`":{`"firstRow`":$r0,`"firstColumn`":$c0,`"lastRow`":$lastRow,`"lastColumn`":$lastCol}")
        [void]$sb.Append(",`"standardRowHeight`":$(Format-JsonNumber $sheet.StandardHeight),`"standardColumnWidth`":$(Format-JsonNumber $sheet.StandardWidth)")
        [void]$sb.Append(",`n`"columns`":[")
        $lastListed = [Math]::Min([Math]::Max($lastCol, 26), 1000)
        for ($c = 1; $c -le $lastListed; $c++) {
            $column = $sheet.Columns.Item($c)
            $width = [double]$column.Width
            if ($c -gt 1) { [void]$sb.Append(',') }
            [void]$sb.Append("{`"c`":$c,`"chars`":$(Format-JsonNumber $column.ColumnWidth),`"points`":$(Format-JsonNumber $width),`"pixels`":$([int][Math]::Round($width * 96 / 72)),`"hidden`":$(if ($column.Hidden) { 'true' } else { 'false' })}")
        }
        [void]$sb.Append("],`n`"rows`":[")
        $listedRows = [Math]::Min([Math]::Max($lastRow, 40), $MaxRows)
        for ($r = 1; $r -le $listedRows; $r++) {
            $row = $sheet.Rows.Item($r)
            if ($r -gt 1) { [void]$sb.Append(',') }
            [void]$sb.Append("{`"r`":$r,`"points`":$(Format-JsonNumber $row.RowHeight),`"hidden`":$(if ($row.Hidden) { 'true' } else { 'false' })}")
        }
        [void]$sb.Append("],`n`"cells`":[`n")
        $take = [Math]::Min($rows, [Math]::Max(0, $MaxRows - $r0 + 1))
        $firstCell = $true
        if ($take -gt 0) {
            $area = $sheet.Range($sheet.Cells.Item($r0, $c0), $sheet.Cells.Item($r0 + $take - 1, $lastCol))
            $values = $area.Value2
            $formulas = $area.Formula2
            # Not "$x = if ...": that would unroll the two-dimensional array.
            $local = $null
            if ($FormulaLocal) { $local = $area.FormulaLocal }
            for ($i = 1; $i -le $take; $i++) {
                for ($j = 1; $j -le $cols; $j++) {
                    $value = Get-Item2 $values $i $j
                    $formula = [string](Get-Item2 $formulas $i $j)
                    # A text cell that starts with '=' reads back the same as its value and is not a formula.
                    $hasFormula = $formula.StartsWith('=') -and -not ($value -is [string] -and $value -ceq $formula)
                    if ($null -eq $value -and -not $hasFormula) { continue }
                    $r = $r0 + $i - 1; $c = $c0 + $j - 1
                    if (-not $firstCell) { [void]$sb.Append(",`n") }
                    $firstCell = $false
                    [void]$sb.Append("{`"r`":$r,`"c`":$c")
                    if ($textLeft -gt 0) { $textLeft--; [void]$sb.Append(',"text":'); Add-JsonString $sb ([string]$sheet.Cells.Item($r, $c).Text) }
                    if ($null -eq $value) { [void]$sb.Append(',"type":"empty","value":null') }
                    elseif ($value -is [bool]) { [void]$sb.Append(",`"type`":`"boolean`",`"value`":$($value.ToString().ToLowerInvariant())") }
                    elseif ($value -is [int]) {
                        $name = $script:ErrorNames[[int]($value -band 0xFFFF)]
                        [void]$sb.Append(',"type":"error","value":'); Add-JsonString $sb $(if ($name) { $name } else { "#ERR$value" })
                    }
                    elseif ($value -is [string]) { [void]$sb.Append(',"type":"string","value":'); Add-JsonString $sb $value }
                    else { [void]$sb.Append(",`"type`":`"number`",`"value`":$(Format-JsonNumber $value)") }
                    if ($hasFormula) {
                        [void]$sb.Append(',"formula":'); Add-JsonString $sb $formula
                        if ($FormulaLocal) { [void]$sb.Append(',"formulaLocal":'); Add-JsonString $sb ([string](Get-Item2 $local $i $j)) }
                    }
                    [void]$sb.Append('}')
                }
            }
        }
        [void]$sb.Append("`n]}")
    }
    [void]$sb.Append("`n]}`n")
    [IO.File]::WriteAllText($Path, $sb.ToString(), (New-Object Text.UTF8Encoding $false))
}

function Export-ExcelRef($Excel, [string]$In, [string]$OutDir, [string]$Password = '', [switch]$FormulaLocal, [int]$MaxPages = 60) {
    $In = Assert-InProject $In
    $OutDir = Assert-InProject $OutDir
    New-Item -ItemType Directory -Force $OutDir | Out-Null
    $m = [Type]::Missing
    $book = $Excel.Workbooks.Open($In, 0, $true, $m, $Password, $m, $true, $m, $m, $m, $false, $m, $false)
    try {
        $Excel.ScreenUpdating = $true
        Write-CellsJson $Excel $book "$OutDir\cells.json" -FormulaLocal:$FormulaLocal
        Remove-Item "$OutDir\excel.pdf" -ErrorAction SilentlyContinue
        $large = @($book.Worksheets | Where-Object { $_.UsedRange.Rows.Count * $_.UsedRange.Columns.Count -gt 20000 }).Count -gt 0
        try {
            if ($large) { $book.ExportAsFixedFormat(0, "$OutDir\excel.pdf", 0, $false, $false, 1, $MaxPages) }
            else { $book.ExportAsFixedFormat(0, "$OutDir\excel.pdf", 0, $false, $false) }
        }
        catch { Write-Warning "No PDF for $($In): $($_.Exception.Message)" }
    }
    finally { $book.Saved = $true; $book.Close($false) }
    if (Test-Path "$OutDir\excel.pdf") { ConvertTo-PageImages "$OutDir\excel.pdf" $OutDir $MaxPages }
}
