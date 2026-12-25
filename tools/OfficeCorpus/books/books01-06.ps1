# Budget, number formats, cell styles, merged cells and dimensions, frozen panes, filters and tables.

$script:Books['01-budget'] = @{ Write = {
    $b = New-Book $args[0] 'Budżet'
    $s = $b.Worksheets.Item(1)
    $s.Range('A1').Value2 = 'Budżet domowy 2026'
    $s.Range('A1').Font.Size = 18; $s.Range('A1').Font.Bold = $true; $s.Range('A1').Font.Color = 0x5E3A1F
    $months = 'Styczeń', 'Luty', 'Marzec', 'Kwiecień', 'Maj', 'Czerwiec'
    $rows = @(, (@('Kategoria') + $months + @('Razem', 'Średnio')))
    $items = @(
        @('Czynsz', 1850), @('Prąd', 210), @('Gaz', 160), @('Internet i telefon', 119), @('Żywność', 1900), @('Transport', 420), @('Zdrowie', 230), @('Rozrywka', 350), @('Oszczędności', 1000))
    $r = 4
    foreach ($item in $items) {
        $r++
        $values = 0..5 | ForEach-Object { $item[1] + (($r * 31 + $_ * 17) % 90) - 40 + 0.5 * (($_ + $r) % 3) }
        $rows += , (@($item[0]) + $values + @("=SUM(B$($r):G$($r))", "=AVERAGE(B$($r):G$($r))"))
    }
    $rows += , (@('Razem wydatki') + (('B', 'C', 'D', 'E', 'F', 'G', 'H', 'I') | ForEach-Object { "=SUM($($_)5:$($_)13)" }))
    Set-Block $s 'A4' $rows
    Set-Block $s 'A16' @(
        @('Przychody', 8200, 8200, 8450, 8450, 8450, 8900, '=SUM(B16:G16)', '=AVERAGE(B16:G16)'),
        @('Saldo', '=B16-B14', '=C16-C14', '=D16-D14', '=E16-E14', '=F16-F14', '=G16-G14', '=H16-H14', '=I16-I14'),
        @('Udział czynszu', '=B5/B14', '=C5/C14', '=D5/D14', '=E5/E14', '=F5/F14', '=G5/G14', '=H5/H14'))
    Set-NumberFormat $s.Range('B5:I17') '#,##0.00 "zł";[Red]-#,##0.00 "zł"'
    Set-NumberFormat $s.Range('B18:H18') '0.0%'
    $head = $s.Range('A4:I4')
    $head.Font.Bold = $true; $head.Font.Color = 0xFFFFFF; $head.Interior.Color = 0x8F6D2D; $head.HorizontalAlignment = -4108
    $sum = $s.Range('A14:I14')
    $sum.Font.Bold = $true; $sum.Borders.Item(8).LineStyle = 1; $sum.Borders.Item(9).LineStyle = -4119
    $s.Range('A17:I17').Font.Bold = $true
    $s.Range('A17:I17').Interior.Color = 0xDAEFE2
    foreach ($i in 7..10 + 12) { $s.Range('A4:I14').Borders.Item($i).LineStyle = 1; $s.Range('A4:I14').Borders.Item($i).Color = 0xBFBFBF }
    Set-ColumnWidths $s @(22, 12, 12, 12, 12, 12, 12, 14, 13)
    $s.Range('A20').Value2 = 'Uwaga: kwoty prognozowane; marzec obejmuje dopłatę za ogrzewanie.'
    $s.Range('A20').Font.Italic = $true
} }

$script:Books['02-number-formats'] = @{ Write = {
    $b = New-Book $args[0] 'Wbudowane'
    $s = $b.Worksheets.Item(1)
    $builtin = 'General', '0', '0.00', '#,##0', '#,##0.00', '#,##0_);(#,##0)', '#,##0_);[Red](#,##0)', '#,##0.00_);(#,##0.00)', '#,##0.00_);[Red](#,##0.00)',
        '0%', '0.00%', '0.00E+00', '# ?/?', '# ??/??', 'm/d/yyyy', 'd-mmm-yy', 'd-mmm', 'mmm-yy', 'h:mm AM/PM', 'h:mm:ss AM/PM', 'h:mm', 'h:mm:ss', 'm/d/yyyy h:mm',
        '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)', '_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)', '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
        '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)', 'mm:ss', '[h]:mm:ss', 'mm:ss.0', '##0.0E+0', '@', '$#,##0_);($#,##0)', '$#,##0_);[Red]($#,##0)',
        '$#,##0.00_);($#,##0.00)', '$#,##0.00_);[Red]($#,##0.00)'
    $samples = 1234.5678, -1234.5678, 0, 45123.6789, 0.0005
    Set-Block $s 'A1' @(, @('Kod formatu', 'dodatnia', 'ujemna', 'zero', 'data/czas', 'mała'))
    $r = 1
    foreach ($f in $builtin) {
        $r++
        $s.Cells.Item($r, 1).Value2 = "'$f"
        $line = $s.Range("B$($r):F$($r)")
        Set-NumberFormat $line $f
        Set-Block $s "B$r" @(, $samples)
    }
    $s.Range('A1:F1').Font.Bold = $true
    Set-ColumnWidths $s @(52, 18, 18, 14, 22, 18)
    $c = Add-Sheet $b 'Własne'
    $custom = @(
        @('#,##0.0,', 1234567), @('#,##0.00,," mln"', 1234567890), @('0,"tys."', 45600), @('[Blue]#,##0;[Red]-#,##0;[Green]"zero";[Magenta]@', 15), @('[Blue]#,##0;[Red]-#,##0;[Green]"zero";[Magenta]@', -15),
        @('[Blue]#,##0;[Red]-#,##0;[Green]"zero";[Magenta]@', 0), @('[Blue]#,##0;[Red]-#,##0;[Green]"zero";[Magenta]@', 'tekst'), @('[Red][<0]0.00;[Blue][>=1000]#,##0;0.00', -5), @('[Red][<0]0.00;[Blue][>=1000]#,##0;0.00', 5000),
        @('[Red][<0]0.00;[Blue][>=1000]#,##0;0.00', 12), @('[Color10]0.0;[Color3]-0.0', 3.25), @('yyyy-mm-dd', 45123), @('dd.mm.yyyy hh:mm', 45123.6789), @('dddd, d mmmm yyyy', 45123), @('ddd d mmm', 45123), @('mmmm yyyy', 45123), @('mmmmm', 45123), @('yy/m/d', 45123),
        @('[h]:mm', 2.5625), @('[mm]:ss', 0.04321), @('[ss]', 0.001), @('h:mm:ss.000', 0.123456789), @('h "godz." m "min"', 0.6), @('# ?/8', 3.3), @('# ??/100', 3.3333), @('?/?', 0.6), @('# ???/???', 3.14159), @('0.000E+00', 0.000012345), @('##0.0E+0', 12345678),
        @('"Kwota: "0.00" zł"', 12.5), @('0 "szt."', 7), @('000000', 42), @('00-000', 31100), @('+48 000 000 000', 600123456), @('#.##', 5), @('0.??', 5.5), @('???.???', 12.5), @(';;;', 123), @('0;(0);-', -8), @('@" — sprawdzone"', 'pozycja'), @('"tekst: "@', 'abc'),
        @('_(#,##0_);_((#,##0)', -1200), @('*-0', 12), @('0*.', 12), @('\A000', 7), @('[$€-x-euro2] #,##0.00', 99.9), @('#,##0.00 [$zł-415]', 1999.99), @('[$-415]d mmmm yyyy', 45123), @('[$-409]mmm d, yyyy', 45123), @('General" kg"', 2.5), @('0%;[Red]-0%', -0.125))
    Set-Block $c 'A1' @(, @('Kod formatu', 'Wartość', 'Ta sama w wąskiej'))
    $r = 1
    foreach ($item in $custom) {
        $r++
        $c.Cells.Item($r, 1).Value2 = "'$($item[0])"
        $line = $c.Range("B$($r):C$($r)")
        try { Set-NumberFormat $line $item[0] } catch { $c.Cells.Item($r, 4).Value2 = 'format odrzucony przez Excela' }
        $line.Value2 = $item[1]
    }
    $c.Range('A1:C1').Font.Bold = $true
    Set-ColumnWidths $c @(48, 24, 7)
    $g = Add-Sheet $b 'Ogólny'
    Set-Block $g 'A1' @(, @('szerokość 8', 'szerokość 12', 'szerokość 20'))
    $numbers = 1, -1, 0.1, 100000, 1234567, 12345678901, 123456789012345, 0.000001234567, 1234.56789012, -0.333333333333333, 1e21, 1e-12, 99999999.99
    $r = 1
    foreach ($v in $numbers) { $r++; Set-Block $g "A$r" @(, @($v, $v, $v)) }
    $r += 2
    Set-Block $g "A$r" @(@($true, $false, '=1/0'), @('=NA()', '=SQRT(-1)', 'długi tekst, który się nie mieści'))
    Set-ColumnWidths $g @(8, 12, 20)
} }

$script:Books['03-styles'] = @{ Write = {
    $b = New-Book $args[0] 'Czcionki'
    $s = $b.Worksheets.Item(1)
    Set-ColumnWidths $s @(28, 28, 28)
    $fonts = 'Calibri', 'Arial', 'Times New Roman', 'Cambria', 'Consolas', 'Segoe UI'
    $r = 0
    foreach ($font in $fonts) {
        $r++
        Set-Block $s "A$r" @(, @("$font 11 — Zażółć", "$font pogrubiona", "$font kursywa"))
        $s.Range("A$($r):C$($r)").Font.Name = $font
        $s.Cells.Item($r, 2).Font.Bold = $true
        $s.Cells.Item($r, 3).Font.Italic = $true
    }
    $k = $r + 1
    foreach ($size in 6, 8, 14, 20, 28) { $k++; $s.Cells.Item($k, 1).Value2 = "Rozmiar $size pkt"; $s.Cells.Item($k, 1).Font.Size = $size }
    $k += 2
    Set-Block $s "A$k" @(@('podkreślenie pojedyncze', 'podkreślenie podwójne', 'przekreślenie'), @('indeks górny m2', 'indeks dolny H2O', 'kolor czcionki'))
    $s.Cells.Item($k, 1).Font.Underline = 2; $s.Cells.Item($k, 2).Font.Underline = -4119; $s.Cells.Item($k, 3).Font.Strikethrough = $true
    $s.Cells.Item($k + 1, 1).Characters(15, 1).Font.Superscript = $true
    $s.Cells.Item($k + 1, 2).Characters(15, 1).Font.Subscript = $true
    $s.Cells.Item($k + 1, 3).Font.Color = 0x0000C0

    $f = Add-Sheet $b 'Wypełnienia'
    Set-ColumnWidths $f @(20, 20, 20, 20)
    $patterns = 1, -4125, -4124, -4126, 17, 18, -4128, -4166, -4121, -4162, 9, 10, 11, 12, 13, 14, 15, 16
    for ($i = 0; $i -lt $patterns.Count; $i++) {
        $cell = $f.Cells.Item(1 + [int][Math]::Floor($i / 4), 1 + $i % 4)
        $cell.Value2 = "wzór $($patterns[$i])"
        $cell.Interior.Pattern = $patterns[$i]
        $cell.Interior.Color = 0x99E6FF
        if ($patterns[$i] -ne 1) { $cell.Interior.PatternColor = 0x7F3F00 }
    }
    $k = 7
    foreach ($c in 0x0000FF, 0x00C000, 0xFF0000, 0x00FFFF, 0x000000, 0x808080) { $k++; $f.Cells.Item($k, 1).Interior.Color = $c; $f.Cells.Item($k, 2).Value2 = 'tekst na tle'; $f.Cells.Item($k, 2).Interior.Color = $c; $f.Cells.Item($k, 2).Font.Color = 0xFFFFFF }
    foreach ($t in 1..10) { $f.Cells.Item(7 + $t, 3).Interior.ThemeColor = $t; $f.Cells.Item(7 + $t, 3).Value2 = "motyw $t"; $f.Cells.Item(7 + $t, 4).Interior.ThemeColor = $t; $f.Cells.Item(7 + $t, 4).Interior.TintAndShade = 0.6; $f.Cells.Item(7 + $t, 4).Value2 = "motyw $t jaśniej" }
    $g = $f.Range('A20:D20'); $g.Interior.Pattern = 4000; $g.Interior.Gradient.Degree = 90

    $o = Add-Sheet $b 'Obramowania'
    $kinds = @(@(1, 1, 'ciągła włosowa'), @(1, 2, 'ciągła cienka'), @(1, -4138, 'ciągła średnia'), @(1, 4, 'ciągła gruba'), @(-4115, 2, 'kreskowa'), @(-4115, -4138, 'kreskowa średnia'), @(4, 2, 'kreska-kropka'), @(4, -4138, 'kreska-kropka średnia'), @(5, 2, 'kreska-kropka-kropka'), @(-4118, 2, 'kropkowana'), @(-4119, 4, 'podwójna'), @(13, -4138, 'skośna kreska-kropka'))
    $o.Columns.Item(2).ColumnWidth = 26
    $o.Columns.Item(4).ColumnWidth = 26
    $k = 0
    foreach ($kind in $kinds) {
        $k++
        $cell = $o.Cells.Item(2 * $k, 2)
        $cell.Value2 = $kind[2]
        foreach ($i in 7, 8, 9, 10) { $line = $cell.Borders.Item($i); $line.LineStyle = $kind[0]; if ($kind[0] -ne -4119) { $line.Weight = $kind[1] } }
        $u = $o.Cells.Item(2 * $k, 4)
        $u.Value2 = "tylko dół: $($kind[2])"
        $line = $u.Borders.Item(9); $line.LineStyle = $kind[0]; if ($kind[0] -ne -4119) { $line.Weight = $kind[1] }
        $line.Color = 0x0000C0
    }
    $o.Range('F2').Borders.Item(5).LineStyle = 1
    $o.Range('F4').Borders.Item(6).LineStyle = 1
    $o.Range('F6').Borders.Item(5).LineStyle = 1; $o.Range('F6').Borders.Item(6).LineStyle = 1
    $o.Range('F6').Borders.Item(5).Color = 0xFF0000
    $o.Range('H2:J4').BorderAround(1, -4138) | Out-Null

    $a = Add-Sheet $b 'Wyrównanie'
    Set-ColumnWidths $a @(24, 24, 24, 24)
    $h = @(@(1, 'ogólne'), @(-4131, 'do lewej'), @(-4108, 'do środka'), @(-4152, 'do prawej'), @(5, 'wypełnij'), @(-4130, 'wyjustowane w wielu wierszach tekstu, aby było widać efekt'), @(7, 'przez zaznaczenie'), @(-4117, 'rozproszone słowa w komórce'))
    $k = 0
    foreach ($x in $h) { $k++; $a.Cells.Item($k, 1).Value2 = $x[1]; $a.Cells.Item($k, 1).HorizontalAlignment = $x[0]; $a.Cells.Item($k, 2).Value2 = 1234.5; $a.Cells.Item($k, 2).HorizontalAlignment = $x[0] }
    $v = @(@(-4160, 'góra'), @(-4108, 'środek'), @(-4107, 'dół'), @(-4130, 'justowanie pionowe z zawijaniem tekstu w komórce'))
    $k = 10
    foreach ($x in $v) { $k++; $a.Rows.Item($k).RowHeight = 48; $a.Cells.Item($k, 1).Value2 = $x[1]; $a.Cells.Item($k, 1).VerticalAlignment = $x[0]; if ($x[0] -eq -4130) { $a.Cells.Item($k, 1).WrapText = $true } }
    $k = 16
    $a.Rows.Item($k).RowHeight = 90
    $col = 0
    foreach ($angle in 45, 90, -45, -90) { $col++; $c = $a.Cells.Item($k, $col); $c.Value2 = "obrót $angle"; $c.Orientation = $angle }
    $a.Range('A17').Value2 = 'pionowo'; $a.Range('A17').Orientation = -4166; $a.Rows.Item(17).RowHeight = 110
    $a.Range('A19').Value2 = 'Długi tekst zawijany w komórce, który zajmuje kilka wierszy i powiększa wysokość wiersza automatycznie.'; $a.Range('A19').WrapText = $true
    foreach ($i in 0..3) { $c = $a.Cells.Item(20 + $i, 1); $c.Value2 = "wcięcie $i"; $c.HorizontalAlignment = -4131; $c.IndentLevel = $i; $c = $a.Cells.Item(20 + $i, 2); $c.Value2 = 100; $c.HorizontalAlignment = -4152; $c.IndentLevel = $i }
    $a.Range('A25').Value2 = 'Bardzo długi tekst zmniejszany, aby się zmieścił w tej komórce'; $a.Range('A25').ShrinkToFit = $true
    $st = Add-Sheet $b 'Style'
    Set-ColumnWidths $st @(24, 16)
    $k = 0
    foreach ($name in Get-StyleList) {
        $k++
        Set-En $st.Cells.Item($k, 1) 'Value2' $name
        Set-CellStyle $st.Cells.Item($k, 1) $name
        Set-CellStyle $st.Cells.Item($k, 2) $name
        Set-En $st.Cells.Item($k, 2) 'Value2' 1234.5
    }
} }

$script:Books['04-merged-dimensions'] = @{ Write = {
    $b = New-Book $args[0] 'Scalone'
    $s = $b.Worksheets.Item(1)
    $s.Range('A1').Value2 = 'Harmonogram dyżurów — tydzień 12'
    $s.Range('A1:H1').Merge(); $s.Range('A1').HorizontalAlignment = -4108; $s.Range('A1').Font.Size = 16; $s.Rows.Item(1).RowHeight = 30; $s.Range('A1').VerticalAlignment = -4108
    Set-Block $s 'A3' @(, @('Zmiana', 'Godziny', 'Pon', 'Wt', 'Śr', 'Czw', 'Pt', 'Sob'))
    Set-Block $s 'A4' @(
        @('Ranna', '6–14', 'Kowalska', 'Kowalska', 'Nowak', 'Nowak', 'Wiśniewski', 'Zając'), @('', '6–14', 'Mazur', 'Mazur', 'Mazur', 'Król', 'Król', ''),
        @('Dzienna', '14–22', 'Wójcik', 'Wójcik', 'Lis', 'Lis', 'Wójcik', 'Lis'), @('', '14–22', 'Dudek', 'Sikora', 'Sikora', 'Dudek', 'Dudek', ''),
        @('Nocna', '22–6', 'Baran', '', '', 'Czarnecki', '', ''))
    foreach ($m in 'A4:A5', 'A6:A7', 'D4:E4', 'C8:E8', 'F8:H8', 'H5:H7') { $s.Range($m).Merge(); $s.Range($m).VerticalAlignment = -4108; $s.Range($m).HorizontalAlignment = -4108 }
    $s.Range('A3:H8').Borders.LineStyle = 1
    $s.Range('A3:H3').Font.Bold = $true; $s.Range('A3:H3').Interior.Color = 0xEBDDC6
    $s.Range('A10').Value2 = 'Scalony blok z zawijanym tekstem: zmiany w grafiku należy zgłaszać najpóźniej na dwa dni przed planowanym terminem dyżuru, osobiście lub pisemnie.'
    $s.Range('A10:F13').Merge(); $s.Range('A10').WrapText = $true; $s.Range('A10').VerticalAlignment = -4160
    Set-ColumnWidths $s @(14, 9, 13.5, 13.5, 13.5, 13.5, 13.5, 9)
    $d = Add-Sheet $b 'Wymiary'
    $widths = 0.5, 1, 2, 3, 5, 8.43, 9.14, 12, 17.3, 25, 40, 80
    for ($i = 0; $i -lt $widths.Count; $i++) { $d.Cells.Item(1, $i + 1).Value2 = $widths[$i]; $d.Cells.Item(2, $i + 1).Value2 = 'abcdefgh'; $d.Columns.Item($i + 1).ColumnWidth = [double]$widths[$i] }
    $r = 3
    foreach ($h in 3, 9, 15, 20.25, 33, 60, 120) { $r++; $d.Rows.Item($r).RowHeight = [double]$h; $d.Cells.Item($r, 11).Value2 = "wysokość $h" }
    $d.Cells.Item(12, 6).Value2 = 'duża czcionka'; $d.Cells.Item(12, 6).Font.Size = 24
    $g = Add-Sheet $b 'Ukryte i grupy'
    $rows = @(, @('Lp', 'Dział', 'Styczeń', 'Luty', 'Marzec', 'I kwartał'))
    foreach ($i in 1..18) { $rows += , @($i, "Dział $([char](64 + 1 + ($i - 1) % 6))", (100 + $i * 7), (90 + $i * 11), (120 + $i * 5), "=SUM(C$($i + 1):E$($i + 1))") }
    Set-Block $g 'A1' $rows
    $g.Range('A1:F1').Font.Bold = $true
    $null = $g.Rows('3:6').Group()
    $null = $g.Rows('9:14').Group()
    $null = $g.Rows('11:12').Group()
    $null = $g.Columns('C:E').Group()
    $g.Outline.ShowLevels(1, 2) | Out-Null
    $g.Rows.Item(16).Hidden = $true
    $g.Rows.Item(17).Hidden = $true
    $g.Columns.Item(2).Hidden = $true
    $h = Add-Sheet $b 'Ukryty arkusz'
    $h.Range('A1').Value2 = 'Tego arkusza nie widać na liście kart.'
    $h.Visible = 0
} }

$script:Books['05-freeze-split'] = @{ Write = {
    $excel = $args[0]
    $b = New-Book $excel 'Zamrożone'
    $sheets = @($b.Worksheets.Item(1), (Add-Sheet $b 'Tylko wiersz'), (Add-Sheet $b 'Tylko kolumna'), (Add-Sheet $b 'Podział'), (Add-Sheet $b 'Zoom i siatka'))
    foreach ($s in $sheets) {
        $rows = @(, (@('Pracownik') + (1..14 | ForEach-Object { "Tydzień $_" }) + @('Suma')))
        foreach ($i in 1..60) { $rows += , (@("Osoba $i") + (1..14 | ForEach-Object { 30 + ($i * 3 + $_ * 5) % 12 }) + @("=SUM(B$($i + 1):O$($i + 1))")) }
        Set-Block $s 'A1' $rows
        $s.Range('A1:P1').Font.Bold = $true; $s.Range('A1:P1').Interior.Color = 0xD9D9D9
        $s.Columns.Item(1).ColumnWidth = 18
    }
    $setup = @(@(1, 1, $true), @(1, 0, $true), @(0, 2, $true), @(12, 3, $false), @(0, 0, $false))
    for ($i = 0; $i -lt 5; $i++) {
        $sheets[$i].Activate()
        $w = $b.Windows.Item(1)
        if ($setup[$i][0] -or $setup[$i][1]) { $w.SplitColumn = $setup[$i][1]; $w.SplitRow = $setup[$i][0] }
        if ($setup[$i][2]) { $w.FreezePanes = $true }
        if ($i -eq 4) { $w.Zoom = 130; $w.DisplayGridlines = $false; $sheets[$i].Range('C5').Select() | Out-Null }
    }
} }

$script:Books['06-filter-table'] = @{ Write = {
    $b = New-Book $args[0] 'Filtr'
    $s = $b.Worksheets.Item(1)
    $cities = 'Kraków', 'Łódź', 'Gdańsk', 'Wrocław', 'Poznań'
    $products = 'Śruby M6', 'Nakrętki M6', 'Podkładki', 'Kołki rozporowe', 'Wkręty do drewna', 'Gwoździe'
    $rows = @(, @('Data', 'Miasto', 'Produkt', 'Ilość', 'Cena', 'Wartość'))
    foreach ($i in 1..60) { $rows += , @((46023 + $i * 2), $cities[($i * 3) % 5], $products[($i * 5) % 6], (10 + ($i * 37) % 490), (0.25 + (($i * 7) % 40) / 10), "=D$($i + 1)*E$($i + 1)") }
    Set-Block $s 'A1' $rows
    Set-NumberFormat $s.Range('A2:A61') 'yyyy-mm-dd'
    Set-NumberFormat $s.Range('E2:F61') '#,##0.00'
    $s.Range('A1:F1').Font.Bold = $true
    Set-ColumnWidths $s @(12, 14, 20, 9, 9, 12)
    $null = $s.Range('A1:F61').AutoFilter(2, [object[]]@('Kraków', 'Gdańsk'), 7)
    $null = $s.Range('A1:F61').AutoFilter(4, '>100')
    $s.Range('H1').Value2 = 'Suma widocznych'
    $s.Range('H2').Formula = '=SUBTOTAL(9,F2:F61)'
    $s.Columns.Item(8).ColumnWidth = 18
    $t = Add-Sheet $b 'Tabela'
    Set-Block $t 'B2' $rows[0..25]
    $table = $t.ListObjects.Add(1, $t.Range('B2:G27'), [Type]::Missing, 1)
    $table.Name = 'Sprzedaz'
    $table.TableStyle = 'TableStyleMedium2'
    Set-NumberFormat $t.Range('B3:B27') 'yyyy-mm-dd'
    Set-NumberFormat $t.Range('F3:G27') '#,##0.00'
    $table.ListColumns.Item(6).DataBodyRange.Formula = '=[@Ilość]*[@Cena]'
    $table.Sort.SortFields.Clear()
    $null = $table.Sort.SortFields.Add($table.ListColumns.Item(2).Range, 0, 1)
    $null = $table.Sort.SortFields.Add($table.ListColumns.Item(4).Range, 0, 2)
    $table.Sort.Header = 1
    $table.Sort.Apply()
    $table.ShowTotals = $true
    $table.ListColumns.Item(4).TotalsCalculation = 1
    $table.ListColumns.Item(6).TotalsCalculation = 1
    $t.Range('I2').Value2 = 'Odwołania strukturalne'
    $t.Range('I3').Formula = '=SUM(Sprzedaz[Wartość])'
    $t.Range('I4').Formula = '=COUNTIF(Sprzedaz[Miasto],"Łódź")'
    $t.Range('I5').Formula = '=Sprzedaz[[#Totals],[Ilość]]'
    $t.Columns.Item(1).ColumnWidth = 3
    Set-ColumnWidths $t @(12, 14, 20, 9, 9, 12) 2
    $t.Columns.Item(9).ColumnWidth = 24
    $u = Add-Sheet $b 'Ciemna tabela'
    Set-Block $u 'A1' $rows[0..12]
    $second = $u.ListObjects.Add(1, $u.Range('A1:F13'), [Type]::Missing, 1)
    $second.TableStyle = 'TableStyleDark3'
    $second.ShowTableStyleColumnStripes = $true
    $second.ShowTableStyleFirstColumn = $true
    Set-NumberFormat $u.Range('A2:A13') 'yyyy-mm-dd'
    Set-ColumnWidths $u @(12, 14, 20, 9, 9, 12)
} }
