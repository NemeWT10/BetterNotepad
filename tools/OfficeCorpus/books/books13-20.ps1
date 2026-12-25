# Big and wide sheets, text overflow, pivot table, sparklines, print setup, theme colors.

$script:Books['13-big'] = @{ Write = {
    $b = New-Book $args[0] 'Dane'
    $s = $b.Worksheets.Item(1)
    $rows = 100000
    $cities = 'Kraków', 'Łódź', 'Gdańsk', 'Wrocław', 'Poznań', 'Lublin', 'Białystok'
    $goods = 'Śruba', 'Nakrętka', 'Podkładka', 'Kołek', 'Wkręt', 'Gwóźdź', 'Zawias', 'Uchwyt', 'Listwa', 'Profil', 'Kątownik'
    $head = 'Id', 'Data', 'Miasto', 'Produkt', 'Ilość', 'Cena', 'Wartość', 'VAT', 'Brutto', 'Status', 'Uwagi', 'Kod'
    for ($j = 0; $j -lt 12; $j++) { $s.Cells.Item(1, $j + 1).Value2 = $head[$j] }
    $chunk = 20000
    for ($from = 0; $from -lt $rows; $from += $chunk) {
        $data = New-Object 'object[,]' $chunk, 12
        for ($k = 0; $k -lt $chunk; $k++) {
            $i = $from + $k + 1
            $data[$k, 0] = $i
            $data[$k, 1] = 45292 + ($i % 731)
            $data[$k, 2] = $cities[$i % 7]
            $data[$k, 3] = $goods[$i % 11]
            $data[$k, 4] = 1 + ($i * 37) % 500
            $data[$k, 5] = (25 + ($i * 53) % 4000) / 100.0
            $data[$k, 9] = if ($i % 13 -eq 0) { 'anulowane' } elseif ($i % 5 -eq 0) { 'w realizacji' } else { 'zrealizowane' }
            $data[$k, 10] = if ($i % 97 -eq 0) { "Dostawa częściowa, pozycja $i — sprawdzić stan magazynu" } else { $null }
            $data[$k, 11] = 'K-{0:000000}' -f (($i * 7919) % 1000000)
        }
        Set-En $s.Range("A$($from + 2)").Resize($chunk, 12) 'Value2' $data
    }
    $last = $rows + 1
    $s.Range("G2:G$last").Formula = '=E2*F2'
    $s.Range("H2:H$last").Formula = '=G2*0.23'
    $s.Range("I2:I$last").Formula = '=G2+H2'
    Set-NumberFormat $s.Range("B2:B$last") 'yyyy-mm-dd'
    Set-NumberFormat $s.Range("F2:I$last") '#,##0.00'
    $s.Range('A1:L1').Font.Bold = $true
    Set-ColumnWidths $s @(8, 12, 11, 12, 7, 8, 11, 10, 11, 13, 40, 10)
    $s.Activate(); $w = $b.Windows.Item(1); $w.SplitRow = 1; $w.FreezePanes = $true
} }

$script:Books['14-wide'] = @{ Write = {
    $b = New-Book $args[0] 'Szeroki'
    $s = $b.Worksheets.Item(1)
    $data = New-Object 'object[,]' 40, 500
    for ($i = 0; $i -lt 40; $i++) {
        for ($j = 0; $j -lt 500; $j++) {
            $data[$i, $j] = if ($i -eq 0) { "Kolumna $($j + 1)" } elseif ($j % 25 -eq 0) { "wiersz $i" } else { ($i * 31 + $j * 7) % 1000 }
        }
    }
    Set-En $s.Range('A1').Resize(40, 500) 'Value2' $data
    $s.Rows.Item(1).Font.Bold = $true
    foreach ($j in 1..50) { $s.Columns.Item($j * 10).ColumnWidth = [double](4 + $j % 20) }
    $s.Range('A42').Resize(1, 500).Formula = '=SUM(A2:A40)'
} }

$script:Books['15-text-overflow'] = @{ Write = {
    $b = New-Book $args[0] 'Teksty'
    $s = $b.Worksheets.Item(1)
    Set-ColumnWidths $s @(14, 14, 14, 14, 14, 14, 14)
    $long = 'Ten długi tekst nie mieści się w jednej komórce i przechodzi na sąsiednie puste komórki po prawej stronie.'
    $s.Range('A1').Value2 = $long
    $s.Range('A2').Value2 = $long; $s.Range('C2').Value2 = 'stop'
    $s.Range('D3').Value2 = 'Tekst wyrównany do prawej wylewa się w lewo'; $s.Range('D3').HorizontalAlignment = -4152
    $s.Range('D4').Value2 = 'Tekst wyśrodkowany wylewa się na obie strony'; $s.Range('D4').HorizontalAlignment = -4108
    $s.Range('A5').Value2 = $long; $s.Range('B5').Formula = '=""'
    $s.Range('A6').Value2 = 1234567890123; $s.Range('B6').Value2 = 'liczba nie wylewa się'
    $s.Columns.Item(8).ColumnWidth = 5; $s.Range('H6').Value2 = 123456789
    $s.Range('A7').Value2 = "Pierwsza linia`nDruga linia`nTrzecia linia"; $s.Range('A7').WrapText = $true
    $s.Range('B7').Value2 = "Łamanie bez`nzawijania"
    $s.Range('C7').Value2 = $long; $s.Range('C7').WrapText = $true
    $s.Range('A9').Value2 = 'W jednej komórce: pogrubienie, kursywa, czerwony, duży oraz indeks m2.'
    function Get-Run([string]$Word) { $t = [string]$s.Range('A9').Value2; $s.Range('A9').Characters($t.IndexOf($Word) + 1, $Word.Length) }
    (Get-Run 'pogrubienie').Font.Bold = $true
    (Get-Run 'kursywa').Font.Italic = $true
    (Get-Run 'czerwony').Font.Color = 0x0000C0
    (Get-Run 'duży').Font.Size = 16
    $t = [string]$s.Range('A9').Value2; $s.Range('A9').Characters($t.IndexOf('m2') + 2, 1).Font.Superscript = $true
    $s.Range('A10').Value2 = "Bogaty tekst zawijany: pierwsza część w Arial, druga w Cambria, trzecia podkreślona i przekreślona na końcu."
    $s.Range('A10:C10').Merge(); $s.Range('A10').WrapText = $true; $s.Rows.Item(10).RowHeight = 48
    function Get-Run2([string]$Word) { $t = [string]$s.Range('A10').Value2; $s.Range('A10').Characters($t.IndexOf($Word) + 1, $Word.Length) }
    (Get-Run2 'pierwsza część').Font.Name = 'Arial'
    (Get-Run2 'druga w Cambria').Font.Name = 'Cambria'
    (Get-Run2 'podkreślona').Font.Underline = 2
    (Get-Run2 'przekreślona').Font.Strikethrough = $true
    $s.Range('A12').Value2 = 'Spacje    wielokrotne    i wiodące:'; $s.Range('A13').Value2 = '     od piątej pozycji'
    $s.Range('A14').Value2 = "'00123"; $s.Range('A15').Value2 = "'=to nie jest formuła"
    $s.Range('A16').Value2 = ('bardzo długie słowo bez przerw: ' + ('abcdefghij' * 12))
    $s.Range('A17').Value2 = 'Znaki: → ≤ ✓ ★ 中文 😀 αβγ'
    $s.Range('E18').Value2 = 'obrócony tekst wylewa się ukośnie'; $s.Range('E18').Orientation = 45
    $s.Rows.Item(18).RowHeight = 80
} }

$script:Books['16-pivot'] = @{ Write = {
    $b = New-Book $args[0] 'Źródło'
    $s = $b.Worksheets.Item(1)
    $rows = @(, @('Region', 'Kwartał', 'Handlowiec', 'Produkt', 'Sprzedaż', 'Sztuk'))
    $regions = 'Północ', 'Południe', 'Wschód', 'Zachód'
    $people = 'Kowalska', 'Nowak', 'Lis', 'Zając', 'Król'
    $goods = 'Okna', 'Drzwi', 'Parapety'
    foreach ($i in 1..120) { $rows += , @($regions[($i * 3) % 4], "K$(1 + ($i % 4))", $people[($i * 7) % 5], $goods[($i * 11) % 3], (500 + ($i * 977) % 9000), (1 + ($i * 13) % 20)) }
    Set-Block $s 'A1' $rows
    $s.Range('A1:F1').Font.Bold = $true
    Set-ColumnWidths $s @(12, 9, 13, 11, 11, 8)
    $p = Add-Sheet $b 'Przestawna'
    $cache = $b.PivotCaches().Create(1, "Źródło!R1C1:R121C6")
    $t = $cache.CreatePivotTable($p.Range('A3'), 'Sprzedaz')
    $t.PivotFields('Region').Orientation = 1
    $t.PivotFields('Produkt').Orientation = 1
    $t.PivotFields('Kwartał').Orientation = 2
    $t.PivotFields('Handlowiec').Orientation = 3
    $null = $t.AddDataField($t.PivotFields('Sprzedaż'), 'Suma sprzedaży', -4157)
    $t.TableStyle2 = 'PivotStyleMedium9'
    $p2 = Add-Sheet $b 'Druga'
    $t2 = $cache.CreatePivotTable($p2.Range('B2'), 'Liczby')
    $t2.PivotFields('Handlowiec').Orientation = 1
    $null = $t2.AddDataField($t2.PivotFields('Sztuk'), 'Średnio sztuk', -4106)
    $null = $t2.AddDataField($t2.PivotFields('Sprzedaż'), 'Liczba transakcji', -4112)
    $t2.RowAxisLayout(1)
} }

$script:Books['17-sparklines'] = @{ Write = {
    $b = New-Book $args[0] 'Wykresy w komórkach'
    $s = $b.Worksheets.Item(1)
    $rows = @(, (@('Pozycja') + (1..12 | ForEach-Object { "M$_" }) + @('Linia', 'Kolumny', 'Zysk/strata')))
    foreach ($i in 1..10) { $rows += , (@("Pozycja $i") + (1..12 | ForEach-Object { (($i * 29 + $_ * 41 + $_ * $_) % 90) - 30 })) }
    Set-Block $s 'A1' $rows
    $s.Range('A1:P1').Font.Bold = $true
    Set-ColumnWidths $s @(14, 6, 6, 6, 6, 6, 6, 6, 6, 6, 6, 6, 6, 22, 22, 22)
    foreach ($r in 2..11) { $s.Rows.Item($r).RowHeight = 24 }
    $line = $s.Range('N2:N11').SparklineGroups.Add(1, 'B2:M11')
    $line.Points.Highpoint.Visible = $true; $line.Points.Highpoint.Color.Color = 0x00B000
    $line.Points.Lowpoint.Visible = $true; $line.Points.Lowpoint.Color.Color = 0x0000C0
    $line.Points.Markers.Visible = $true
    $columns = $s.Range('O2:O11').SparklineGroups.Add(2, 'B2:M11')
    $columns.SeriesColor.Color = 0x8F6D2D
    $columns.Points.Negative.Visible = $true; $columns.Points.Negative.Color.Color = 0x0000C0
    $win = $s.Range('P2:P11').SparklineGroups.Add(3, 'B2:M11')
    $win.Axes.Horizontal.Axis.Visible = $true
} }

$script:Books['18-print-setup'] = @{ Write = {
    $b = New-Book $args[0] 'Lista'
    $s = $b.Worksheets.Item(1)
    $rows = @(, @('Lp.', 'Nazwisko', 'Dział', 'Stanowisko', 'Staż', 'Stawka', 'Premia', 'Razem', 'Uwagi'))
    foreach ($i in 1..140) { $rows += , @($i, "Pracownik $i", "Dział $(1 + $i % 6)", "Stanowisko $(1 + $i % 9)", ($i % 17), (4200 + ($i * 137) % 3000), (($i * 71) % 900), "=F$($i + 1)+G$($i + 1)", $(if ($i % 11 -eq 0) { 'urlop' } else { '' })) }
    Set-Block $s 'A1' $rows
    $s.Range('A1:I1').Font.Bold = $true; $s.Range('A1:I1').Interior.Color = 0xD9D9D9
    $s.Range('A1:I141').Borders.LineStyle = 1
    Set-ColumnWidths $s @(6, 22, 12, 18, 6, 10, 10, 10, 24)
    $p = $s.PageSetup
    $p.PrintArea = '$A$1:$I$141'
    $p.PrintTitleRows = '$1:$1'
    $p.LeftHeader = 'Zakład Przykładów'
    $p.CenterHeader = '&"Calibri,Bold"&14Lista płac'
    $p.RightHeader = 'Wydruk: &D'
    $p.LeftFooter = '&F'
    $p.CenterFooter = 'Strona &P z &N'
    $p.RightFooter = '&A'
    $p.Orientation = 2
    $p.CenterHorizontally = $true
    $p.PrintGridlines = $false
    $null = $s.HPageBreaks.Add($s.Range('A31'))
    $null = $s.HPageBreaks.Add($s.Range('A71'))
    $f = Add-Sheet $b 'Dopasowane'
    Set-Block $f 'A1' @(, (1..20 | ForEach-Object { "Kolumna $_" }))
    foreach ($r in 2..30) { Set-En $f.Range("A$r").Resize(1, 20) 'Value2' $r }
    $f.PageSetup.Zoom = $false; $f.PageSetup.FitToPagesWide = 1; $f.PageSetup.FitToPagesTall = 1
    $f.PageSetup.PrintGridlines = $true; $f.PageSetup.PrintHeadings = $true
    $g = Add-Sheet $b 'Skala 75'
    Set-Block $g 'A1' @(@('Wydruk w skali 75%, marginesy wąskie, od strony 5.'), @('Druga linia'))
    $g.PageSetup.Zoom = 75; $g.PageSetup.LeftMargin = 18; $g.PageSetup.RightMargin = 18; $g.PageSetup.FirstPageNumber = 5
    $g.PageSetup.CenterFooter = '&P'
} }

# Default theme fonts (Aptos Narrow in current Excel) and colors taken from the theme with tints.
# The document set has a 20-theme too, so the references of this workbook get their own folder.
$script:Books['20-theme'] = @{ RefSuffix = '-xlsx'; Write = {
    $b = New-Book $args[0] 'Motyw' ''
    $s = $b.Worksheets.Item(1)
    $s.Range('A1').Value2 = 'Kolory motywu z odcieniami'
    try { Set-CellStyle $s.Range('A1') 'Tytuł' } catch { $s.Range('A1').Font.Size = 18 }
    $tints = 0, 0.8, 0.6, 0.4, -0.25, -0.5
    for ($theme = 1; $theme -le 10; $theme++) {
        for ($i = 0; $i -lt $tints.Count; $i++) {
            $c = $s.Cells.Item(3 + $i, $theme)
            $c.Interior.ThemeColor = $theme
            $c.Interior.TintAndShade = [double]$tints[$i]
            $c.Value2 = "m$theme $($tints[$i])"
            $f = $s.Cells.Item(10 + $i, $theme)
            $f.Value2 = 'Ąę 123'
            $f.Font.ThemeColor = $theme
            $f.Font.TintAndShade = [double]$tints[$i]
            $f.Borders.Item(9).LineStyle = 1; $f.Borders.Item(9).ThemeColor = $theme
        }
    }
    foreach ($j in 1..10) { $s.Columns.Item($j).ColumnWidth = 11 }
    Set-Block $s 'A17' @(@('Produkt', 'Ilość', 'Wartość'), @('Alfa', 10, 1200.5), @('Beta', 7, 830), @('Gamma', 22, 410.25))
    $t = $s.ListObjects.Add(1, $s.Range('A17:C20'), [Type]::Missing, 1)
    $t.TableStyle = 'TableStyleMedium7'
    Set-NumberFormat $s.Range('C18:C20') '#,##0.00'
    $names = @(Get-StyleList | Where-Object { $_ -match 'akcent|Nag|Suma' } | Select-Object -First 12)
    for ($i = 0; $i -lt $names.Count; $i++) {
        $c = $s.Cells.Item(23, $i + 1)
        Set-En $c 'Value2' ([string]$names[$i])
        Set-CellStyle $c ([string]$names[$i])
    }
} }
