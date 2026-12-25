# Small helpers over the Excel object model for authoring test workbooks.

function ConvertTo-Raw($Value) { if ($Value -is [psobject]) { $Value.psobject.BaseObject } else { $Value } }

# Writes an array of row arrays starting at $At; strings starting with '=' become formulas (English syntax).
function Set-Block($Sheet, [string]$At, $Rows) {
    $n = $Rows.Count
    $m = 1
    foreach ($row in $Rows) { if ($row.Count -gt $m) { $m = $row.Count } }
    $data = New-Object 'object[,]' $n, $m
    $formulas = @()
    for ($i = 0; $i -lt $n; $i++) {
        for ($j = 0; $j -lt $Rows[$i].Count; $j++) {
            $v = ConvertTo-Raw $Rows[$i][$j]
            if ($v -is [string] -and $v.StartsWith('=')) { $formulas += , @(($i + 1), ($j + 1), $v) }
            else { $data[$i, $j] = $v }
        }
    }
    $target = $Sheet.Range($At).Resize($n, $m)
    # Not "$target.Value2 = ...": PowerShell remembers the type of an earlier call and then refuses an array.
    Set-En $target 'Value2' $data
    foreach ($f in $formulas) { $target.Cells.Item($f[0], $f[1]).Formula = [string]$f[2] }
}

# Built-in styles answer only to the names of the Office language, and assigning .Style from PowerShell
# trips over its type memory: pass the local name through here.
function Set-CellStyle($Range, [string]$LocalName) { Set-En $Range 'Style' $LocalName }

function Get-StyleList { @(for ($i = 1; $i -le $script:Book.Styles.Count; $i++) { [string]$script:Book.Styles.Item($i).NameLocal }) }

function Set-NumberFormat($Range, [string]$Format) { Set-En $Range 'NumberFormat' $Format }

# Conditional formats and validation read formulas in the language of the user interface.
function ConvertTo-Local($Sheet, [string]$Formula) {
    $cell = $Sheet.Range('XFD1048000')
    $cell.Formula = $Formula
    $local = [string]$cell.FormulaLocal
    $null = $cell.Clear()
    $local
}

function Set-ColumnWidths($Sheet, [double[]]$Widths, [int]$From = 1) {
    for ($i = 0; $i -lt $Widths.Count; $i++) { $Sheet.Columns.Item($From + $i).ColumnWidth = [double]$Widths[$i] }
}

function Add-Sheet($Book, [string]$Name) {
    $last = $Book.Worksheets.Item($Book.Worksheets.Count)
    $sheet = $Book.Worksheets.Add([Type]::Missing, $last)
    $sheet.Name = $Name
    $sheet
}

# A new workbook with one sheet and a fixed default font (Calibri unless $Font is empty).
function New-Book($Excel, [string]$SheetName = 'Arkusz1', [string]$Font = 'Calibri') {
    $book = $Excel.Workbooks.Add()
    while ($book.Worksheets.Count -gt 1) { $book.Worksheets.Item($book.Worksheets.Count).Delete() }
    if ($Font) {
        $normal = $book.Styles.Item('Normal')
        $normal.Font.Name = $Font
        $normal.Font.Size = 11
    }
    $book.Worksheets.Item(1).Name = $SheetName
    $script:Book = $book
    $book
}
