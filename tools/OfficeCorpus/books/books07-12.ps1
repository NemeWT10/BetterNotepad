# Conditional formats, validation and comments, charts, pictures and shapes, many sheets, dates.

$script:Books['07-conditional'] = @{ Write = {
    $b = New-Book $args[0] 'Skale'
    $s = $b.Worksheets.Item(1)
    function Add-Values($Sheet, [int]$Columns) {
        $rows = @(, @(1..$Columns | ForEach-Object { "Kolumna $_" }))
        foreach ($i in 1..20) { $rows += , @(1..$Columns | ForEach-Object { (($i * 17 + $_ * 29) % 101) - 30 }) }
        Set-Block $Sheet 'A1' $rows
        $Sheet.Range('A1').Resize(1, $Columns).Font.Bold = $true
    }
    # The comma keeps PowerShell from unrolling the range into its cells.
    function Get-Column($Sheet, [int]$c) { , $Sheet.Range($Sheet.Cells.Item(2, $c), $Sheet.Cells.Item(21, $c)) }
    Add-Values $s 6
    $null = (Get-Column $s 1).FormatConditions.AddColorScale(2)
    $null = (Get-Column $s 2).FormatConditions.AddColorScale(3)
    $scale = (Get-Column $s 3).FormatConditions.AddColorScale(3)
    $scale.ColorScaleCriteria.Item(1).FormatColor.Color = 0x0000FF
    $scale.ColorScaleCriteria.Item(2).Type = 0; $scale.ColorScaleCriteria.Item(2).Value = 0; $scale.ColorScaleCriteria.Item(2).FormatColor.Color = 0xFFFFFF
    $scale.ColorScaleCriteria.Item(3).FormatColor.Color = 0xFF0000
    $null = (Get-Column $s 4).FormatConditions.AddDatabar()
    $bar = (Get-Column $s 5).FormatConditions.AddDatabar()
    $bar.BarColor.Color = 0x2F9E44; $bar.BarFillType = 0
    $bar = (Get-Column $s 6).FormatConditions.AddDatabar()
    $bar.ShowValue = $false
    Set-ColumnWidths $s @(12, 12, 12, 16, 16, 16)
    $i = Add-Sheet $b 'Ikony'
    Add-Values $i 6
    $sets = 1, 4, 5, 8, 13, 18
    foreach ($c in 1..6) {
        $icons = (Get-Column $i $c).FormatConditions.AddIconSetCondition()
        $icons.IconSet = $b.IconSets.Item([int]$sets[$c - 1])
        if ($c -eq 2) { $icons.ReverseOrder = $true }
        if ($c -eq 3) { $icons.ShowIconOnly = $true }
    }
    $r = Add-Sheet $b 'Reguły'
    Add-Values $r 8
    Set-ColumnWidths $r @(12, 12, 12, 12, 12, 12, 12, 12)
    function Set-Look($Condition, [int]$Fill, [int]$Text) { $Condition.Interior.Color = $Fill; $Condition.Font.Color = $Text }
    Set-Look ((Get-Column $r 1).FormatConditions.Add(1, 5, '=30')) 0xCEC7FF 0x06009C
    Set-Look ((Get-Column $r 1).FormatConditions.Add(1, 6, '=0')) 0xCEEFC6 0x006100
    Set-Look ((Get-Column $r 2).FormatConditions.Add(1, 1, '=10', '=40')) 0x9CEBFF 0x005A9C
    $top = (Get-Column $r 3).FormatConditions.AddTop10(); $top.TopBottom = 1; $top.Rank = 5; $top.Interior.Color = 0xCEEFC6
    $bottom = (Get-Column $r 3).FormatConditions.AddTop10(); $bottom.TopBottom = 0; $bottom.Rank = 3; $bottom.Font.Bold = $true; $bottom.Font.Color = 0x0000C0
    $above = (Get-Column $r 4).FormatConditions.AddAboveAverage(); $above.Interior.Color = 0xF7EBDD
    $below = (Get-Column $r 4).FormatConditions.AddAboveAverage(); $below.AboveBelow = 1; $below.Font.Italic = $true
    $dup = (Get-Column $r 5).FormatConditions.AddUniqueValues(); $dup.DupeUnique = 1; $dup.Interior.Color = 0x99CCFF
    $uni = (Get-Column $r 6).FormatConditions.AddUniqueValues(); $uni.DupeUnique = 0; $uni.Interior.Color = 0xD9D9D9
    $formula = (Get-Column $r 7).FormatConditions.Add(2, [Type]::Missing, (ConvertTo-Local $r '=MOD(ROW(),2)=0'))
    $formula.Interior.Color = 0xEFEFEF
    $rule = (Get-Column $r 8).FormatConditions.Add(2, [Type]::Missing, (ConvertTo-Local $r '=AND($H2>20,$A2>0)'))
    $rule.Font.Bold = $true; $rule.Interior.Color = 0x66E6FF
    Set-Block $r 'J1' @(@('Teksty'), @('zakończone'), @('w toku'), @('wstrzymane'), @('zakończone częściowo'), @(''), @('=1/0'), @('nowe'))
    $text = $r.Range('J2:J8').FormatConditions.Add(9, [Type]::Missing, [Type]::Missing, [Type]::Missing, 'zakończone', 0)
    $text.Font.Color = 0x006100; $text.Interior.Color = 0xCEEFC6
    $blank = $r.Range('J2:J8').FormatConditions.Add(10); $blank.Interior.Color = 0x9CEBFF
    $err = $r.Range('J2:J8').FormatConditions.Add(16); $err.Interior.Color = 0x0000FF
    $r.Columns.Item(10).ColumnWidth = 24
    Set-Block $r 'A23' @(@(1, 2, 3, 4, 5, 6, 7, 8), @(-1, -2, -3, -4, -5, -6, -7, -8))
    $nf = $r.Range('A23:H24').FormatConditions.Add(1, 6, '=0')
    $nf.Font.Color = 0x0000C0; $nf.Font.Strikethrough = $true
} }

$script:Books['08-validation-comments'] = @{ Write = {
    $b = New-Book $args[0] 'Formularz'
    $s = $b.Worksheets.Item(1)
    Set-ColumnWidths $s @(28, 24, 6, 16)
    Set-Block $s 'A1' @(@('Pole', 'Wartość'), @('Dział', 'Magazyn'), @('Priorytet', 'wysoki'), @('Liczba sztuk (1–100)', 25), @('Data od 2026-01-01', 46100), @('Kod (6 znaków)', 'AB1234'), @('Tylko liczby parzyste', 8), @('Godzina pracy', 0.375))
    $s.Range('A1:B1').Font.Bold = $true
    Set-NumberFormat $s.Range('B5') 'yyyy-mm-dd'
    Set-NumberFormat $s.Range('B8') 'h:mm'
    Set-Block $s 'D1' @(@('Działy'), @('Magazyn'), @('Sprzedaż'), @('Księgowość'), @('Serwis'), @('Transport'))
    $s.Range('B2').Validation.Add(3, 1, 1, '=$D$2:$D$6')
    $s.Range('B3').Validation.Add(3, 1, 1, 'niski;średni;wysoki')
    $s.Range('B3').Validation.InputTitle = 'Priorytet'
    $s.Range('B3').Validation.InputMessage = 'Wybierz z listy.'
    $s.Range('B4').Validation.Add(1, 1, 1, '1', '100')
    $s.Range('B4').Validation.ErrorTitle = 'Zła liczba'
    $s.Range('B4').Validation.ErrorMessage = 'Podaj liczbę od 1 do 100.'
    $s.Range('B5').Validation.Add(4, 2, 5, '46023')
    $s.Range('B6').Validation.Add(6, 1, 3, '6')
    $s.Range('B7').Validation.Add(7, 1, 1, (ConvertTo-Local $s '=MOD(B7,2)=0'))
    $s.Range('B8').Validation.Add(5, 1, 1, (ConvertTo-Local $s '=0.25'), (ConvertTo-Local $s '=0.75'))
    $note = $s.Range('A2').AddComment('Lista działów jest w kolumnie D.')
    $note = $s.Range('A4').AddComment("Notatka wielowierszowa.`nDrugi wiersz notatki z polskimi znakami: zażółć.`nTrzeci wiersz.")
    $note.Shape.Width = 220; $note.Shape.Height = 70
    $note = $s.Range('A6').AddComment('Ta notatka jest zawsze widoczna.')
    $note.Visible = $true
    $t = $s.Range('B2').AddCommentThreaded('Czy magazyn to właściwy dział dla tego zlecenia?')
    $null = $t.AddReply('Tak, potwierdzone telefonicznie.')
    $null = $t.AddReply('Zamykam wątek.')
    $t = $s.Range('B5').AddCommentThreaded('Termin jest wstępny.')
    $c = Add-Sheet $b 'Cel'
    $c.Range('C10').Value2 = 'Tu prowadzi odnośnik.'
    $s.Range('A11').Value2 = 'Odnośniki'
    $s.Range('A11').Font.Bold = $true
    $null = $s.Hyperlinks.Add($s.Range('A12'), 'https://www.example.com/', '', 'Strona przykładowa', 'Strona www')
    $null = $s.Hyperlinks.Add($s.Range('A13'), 'mailto:biuro@example.com', '', '', 'Napisz wiadomość')
    $null = $s.Hyperlinks.Add($s.Range('A14'), '', "'Cel'!C10", 'Skok do innego arkusza', 'Przejdź do celu')
    $s.Range('A15').Formula = '=HYPERLINK("https://www.example.com/formula","Odnośnik z formuły")'
    $null = $s.Hyperlinks.Add($s.Range('A16'), 'https://www.example.com/bardzo/dlugi/adres?strona=1&sekcja=2')
} }

$script:Books['09-charts'] = @{ Write = {
    $excel = $args[0]
    $b = New-Book $excel 'Dane'
    $s = $b.Worksheets.Item(1)
    Set-Block $s 'A1' @(
        @('Miesiąc', 'Sklep A', 'Sklep B', 'Internet', 'Marża %'), @('sty', 120, 90, 45, 0.21), @('lut', 135, 80, 60, 0.19), @('mar', 150, 110, 75, 0.23),
        @('kwi', 110, 130, 90, 0.25), @('maj', 170, 120, 105, 0.22), @('cze', 190, 140, 130, 0.27))
    Set-Block $s 'H1' @(@('Temperatura', 'Zużycie'), @(-5, 310), @(0, 270), @(4, 240), @(9, 190), @(14, 130), @(19, 90), @(24, 85))
    Set-NumberFormat $s.Range('E2:E7') '0%'
    $s.Range('A1:I1').Font.Bold = $true
    function Add-Chart([int]$Index, [int]$Type, $Source, [string]$Title) {
        $left = 20 + (($Index - 1) % 2) * 390
        $top = 140 + [Math]::Floor(($Index - 1) / 2) * 235
        $co = $s.ChartObjects().Add($left, $top, 372, 220)
        $co.Name = "Wykres $Index"
        $chart = $co.Chart
        $chart.ChartType = $Type
        $chart.SetSourceData($Source, 2)
        $chart.HasTitle = $true
        $chart.ChartTitle.Text = $Title
        $chart
    }
    $three = $s.Range('A1:D7')
    $c = Add-Chart 1 51 $three 'Sprzedaż według kanałów (kolumny)'
    $c = Add-Chart 2 52 $three 'Kolumny skumulowane'
    $c.SeriesCollection(1).HasDataLabels = $true
    $c = Add-Chart 3 57 $three 'Słupki'
    $c = Add-Chart 4 65 $three 'Liniowy ze znacznikami'
    $c.Axes(2).HasTitle = $true; $c.Axes(2).AxisTitle.Text = 'tys. zł'
    $c.Axes(1).HasTitle = $true; $c.Axes(1).AxisTitle.Text = 'miesiąc'
    $c = Add-Chart 5 1 $three 'Warstwowy'
    $c.HasLegend = $true; $c.Legend.Position = -4107
    $c = Add-Chart 6 5 $s.Range('A1:B7') 'Udział miesięcy (kołowy)'
    $c.SeriesCollection(1).HasDataLabels = $true
    $c.SeriesCollection(1).DataLabels().ShowPercentage = $true
    $c.SeriesCollection(1).DataLabels().ShowValue = $false
    $c = Add-Chart 7 -4120 $s.Range('A1:B7') 'Pierścieniowy'
    $c = Add-Chart 8 -4169 $s.Range('H1:I8') 'Punktowy: zużycie a temperatura'
    $trend = $c.SeriesCollection(1).Trendlines().Add()
    $c = Add-Chart 9 51 $s.Range('A1:B7') 'Kombinowany z osią pomocniczą'
    $line = $c.SeriesCollection().NewSeries()
    $line.Name = '=Dane!$E$1'
    $line.Values = $s.Range('E2:E7')
    $line.XValues = $s.Range('A2:A7')
    $line.AxisGroup = 2
    $line.ChartType = 65
    $c = Add-Chart 10 53 $three 'Skumulowany 100%'
    $c.HasLegend = $false
    $c.ChartGroups(1).GapWidth = 40
    # One printed page, so that the reference shows every chart whole.
    $s.PageSetup.Zoom = $false; $s.PageSetup.FitToPagesWide = 1; $s.PageSetup.FitToPagesTall = 1
    $own = $b.Charts.Add()
    $own.Move([Type]::Missing, $s)
    $own.Name = 'Arkusz wykresu'
    $own.ChartType = 51
    $own.SetSourceData($three, 2)
} }

$script:Books['10-pictures-shapes'] = @{ Write = {
    $b = New-Book $args[0] 'Obrazy'
    $s = $b.Worksheets.Item(1)
    $s.Range('A1').Value2 = 'Katalog z obrazami'
    $s.Range('A1').Font.Size = 16
    Set-Block $s 'A3' @(@('Produkt', 'Cena'), @('Okno', 1200), @('Drzwi', 2400), @('Parapet', 90))
    $p = $s.Shapes.AddPicture("$script:Img\a.png", 0, -1, 200, 20, 180, 120)
    $p = $s.Shapes.AddPicture("$script:Img\logo.png", 0, -1, 400, 20, 120, 40)
    $p = $s.Shapes.AddPicture("$script:Img\a.png", 0, -1, 200, 160, 90, 60)
    $p.Rotation = 30
    $p = $s.Shapes.AddPicture("$script:Img\a.png", 0, -1, 330, 160, 150, 100)
    $p.PictureFormat.CropLeft = 100; $p.PictureFormat.CropTop = 80
    $p.Line.Visible = -1; $p.Line.ForeColor.RGB = 0x0000C0; $p.Line.Weight = 3
    $f = Add-Sheet $b 'Kształty'
    $kinds = 1, 5, 9, 7, 4, 33, 92, 10, 52, 21
    for ($i = 0; $i -lt $kinds.Count; $i++) {
        $x = $f.Shapes.AddShape($kinds[$i], 20 + ($i % 5) * 95, 20 + [Math]::Floor($i / 5) * 75, 75, 55)
        if ($i % 3 -eq 1) { $x.Fill.ForeColor.RGB = 0x66C2F2; $x.Line.Weight = 2 }
        if ($i % 3 -eq 2) { $x.Fill.ForeColor.ObjectThemeColor = 6; $x.Shadow.Visible = -1 }
        if ($i -eq 1) { $x.TextFrame2.TextRange.Text = 'Tekst w kształcie' }
    }
    $l = $f.Shapes.AddLine(20, 190, 300, 230); $l.Line.EndArrowheadStyle = 2; $l.Line.Weight = 2
    $t = $f.Shapes.AddTextbox(1, 20, 250, 220, 80); $t.TextFrame2.TextRange.Text = "Pole tekstowe`nz dwoma wierszami."
    $w = $f.Shapes.AddTextEffect(0, 'Napis ozdobny', 'Calibri', 30, -1, 0, 260, 260)
    $a = $f.Shapes.AddShape(1, 20, 360, 60, 40); $c = $f.Shapes.AddShape(9, 100, 360, 60, 40)
    $null = $f.Shapes.Range([object[]]@($a.Name, $c.Name)).Group()
    $f.Range('A30').Value2 = 'Komórka pod kształtami'
} }

$script:Books['11-many-sheets'] = @{ Write = {
    $b = New-Book $args[0] 'Podsumowanie'
    $months = 'Styczeń', 'Luty', 'Marzec', 'Kwiecień', 'Maj', 'Czerwiec', 'Lipiec', 'Sierpień', 'Wrzesień', 'Październik', 'Listopad', 'Grudzień'
    $colors = 0x0000C0, 0x0066FF, 0x00C0FF, 0x50D092, 0x50B000, 0xF0B000, 0xC07000, 0x602000, 0xA03070, 0x808080, 0x000000, 0x66E6FF
    for ($m = 0; $m -lt 12; $m++) {
        $s = Add-Sheet $b $months[$m]
        $rows = @(, @('Pozycja', 'Plan', 'Wykonanie', 'Różnica'))
        foreach ($i in 1..10) { $rows += , @("Pozycja $i", (1000 + $i * 50 + $m * 10), (990 + (($i * 37 + $m * 53) % 130)), "=C$($i + 1)-B$($i + 1)") }
        $rows += , @('Razem', '=SUM(B2:B11)', '=SUM(C2:C11)', '=SUM(D2:D11)')
        Set-Block $s 'A1' $rows
        $s.Range('A1:D1').Font.Bold = $true; $s.Range('A12:D12').Font.Bold = $true
        $s.Tab.Color = $colors[$m]
        Set-ColumnWidths $s @(16, 10, 12, 10)
    }
    $sum = $b.Worksheets.Item(1)
    $sum.Tab.ThemeColor = 5
    $rows = @(, @('Miesiąc', 'Plan', 'Wykonanie', 'Różnica', 'Narastająco'))
    for ($m = 0; $m -lt 12; $m++) {
        $n = $months[$m]; $r = $m + 2
        $rows += , @($n, "='$n'!B12", "=$n!C12", "=C$r-B$r", "=SUM(`$C`$2:C$r)")
    }
    $rows += , @('Rok', '=SUM(B2:B13)', '=SUM(C2:C13)', '=SUM(D2:D13)', '')
    $null = $b.Names.Add('PlanRoczny', '=Podsumowanie!$B$2:$B$13')
    Set-En ($b.Names.Add('Premia', '=1')) 'RefersTo' '=0.05'
    $null = $b.Names.Add('Lokalna', '=Luty!$A$1')
    $null = $b.Worksheets.Item('Marzec').Names.Add('Cel', '=Marzec!$B$2')
    $rows += , @('Przez wszystkie arkusze', '=SUM(Styczeń:Grudzień!B12)', '=SUM(Styczeń:Grudzień!C12)', '', '')
    $rows += , @('Z nazwami', '=SUM(PlanRoczny)', '=C14*(1+Premia)', '', '')
    Set-Block $sum 'A1' $rows
    $sum.Range('A1:E1').Font.Bold = $true
    Set-ColumnWidths $sum @(26, 12, 12, 12, 14)
} }

$script:Books['12-dates-1904'] = @{ Write = {
    $b = New-Book $args[0] 'Daty 1904'
    $b.Date1904 = $true
    $s = $b.Worksheets.Item(1)
    Set-ColumnWidths $s @(30, 16, 22, 34, 16)
    Set-Block $s 'A1' @(, @('Opis', 'Liczba', 'Data', 'Data i godzina', 'Czas'))
    $values = @(@('zero (1904-01-01)', 0), @('jeden', 1), @('59', 59), @('60', 60), @('rok 1950', 16803), @('Nowy Rok 2000', 35064), @('14 marca 2026', 44633), @('z godziną', 44633.6043), @('31 grudnia 2099', 71587), @('pół doby', 0.5), @('ponad dobę', 2.75))
    $r = 1
    foreach ($v in $values) {
        $r++
        Set-Block $s "A$r" @(, @($v[0], $v[1], "=B$r", "=B$r", "=B$r"))
    }
    Set-NumberFormat $s.Range('C2:C12') 'yyyy-mm-dd'
    Set-NumberFormat $s.Range('D2:D12') 'dddd, d mmmm yyyy h:mm'
    Set-NumberFormat $s.Range('E2:E12') '[h]:mm:ss'
    Set-Block $s 'A14' @(@('DATE(2026,3,14)', '=DATE(2026,3,14)'), @('YEAR', '=YEAR(B14)'), @('WEEKDAY', '=WEEKDAY(B14)'), @('różnica dni', '=B14-DATE(2025,1,1)'), @('TEXT', '=TEXT(B14,"yyyy-mm-dd")'))
    Set-NumberFormat $s.Range('B14') 'm/d/yyyy'
    $s.Range('A1:E1').Font.Bold = $true
} }
