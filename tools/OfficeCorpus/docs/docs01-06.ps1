# Letter, CV, thesis chapter, report with tables, lists, pictures.

$script:Docs['01-letter'] = @{ Write = {
    $null = New-Doc $args[0] 'Calibri' 11
    $null = Add-Para 'Anna Przykładowa' -Align 2 -After 0 -Bold
    $null = Add-Para 'ul. Lipowa 14/3' -Align 2 -After 0
    $null = Add-Para '31-000 Kraków' -Align 2 -After 0
    $null = Add-Para 'Kraków, 14 marca 2026 r.' -Align 2 -Before 12 -After 24
    foreach ($line in 'Spółdzielnia Mieszkaniowa „Źródło”', 'Dział Techniczny', 'ul. Długa 2', '31-100 Kraków') { $null = Add-Para $line -After 0 }
    $null = Add-Para 'Sprawa: wymiana stolarki okiennej na klatce schodowej' -Before 18 -After 18 -Bold
    $null = Add-Para 'Szanowni Państwo,'
    foreach ($i in 1..4) { $null = Add-Para (Get-Text ($i * 3) 4) -Align 3 -First 35.4 }
    $p = Add-Para 'Proszę o odpowiedź w terminie 14 dni od daty otrzymania pisma, na adres e-mail anna@example.com lub listownie.' -Align 3 -First 35.4
    Set-Part $p '14 dni' { $args[0].Font.Bold = -1 }
    $null = Add-Para 'Z wyrazami szacunku' -Align 2 -Before 24 -After 36 -Indent 280
    $null = Add-Para 'Anna Przykładowa' -Align 2 -Indent 280
    $null = Add-Para 'Załączniki:' -Before 24 -After 0 -Size 9
    $null = Add-Para "1. Dokumentacja zdjęciowa (4 szt.).`v2. Kopia poprzedniego zgłoszenia z dnia 2 lutego 2026 r." -Size 9
    $f = $script:Doc.Sections.Item(1).Footers.Item(1).Range
    $f.Text = 'Pismo w sprawie nr DT/2026/114'
    $f.ParagraphFormat.Alignment = 1
    $f.Font.Size = 8
} }

$script:Docs['02-cv-table'] = @{ Write = {
    $d = New-Doc $args[0] 'Calibri' 10.5 4 1
    $rows = @(
        @('', 'Jan Testowy'), @('', 'Inżynier oprogramowania'), @('Kontakt', 'DOŚWIADCZENIE'), @('', ''), @('Umiejętności', 'WYKSZTAŁCENIE'), @('', ''))
    $t = Add-Table $rows
    $t.Borders.Enable = 0
    $t.Columns.Item(1).Width = 150
    $t.Columns.Item(2).Width = 303
    $t.LeftPadding = 8; $t.RightPadding = 8; $t.TopPadding = 2; $t.BottomPadding = 2
    $t.Cell(1, 1).Merge($t.Cell(2, 1))
    $pic = $t.Cell(1, 1).Range.InlineShapes.AddPicture("$script:Img\b.png", $false, $true)
    $pic.Width = 110; $pic.Height = 110
    $t.Cell(1, 2).Range.Font.Size = 26
    $t.Cell(1, 2).Range.Font.Color = 0x5E3A1F
    $t.Cell(2, 2).Range.Font.Size = 14
    $t.Cell(2, 2).Range.Font.Italic = -1
    foreach ($cell in @($t.Cell(3, 1), $t.Cell(3, 2), $t.Cell(5, 1), $t.Cell(5, 2))) {
        $cell.Range.Font.Bold = -1
        $cell.Range.Font.Size = 12
        $cell.Borders.Item(-3).LineStyle = 1
        $cell.Borders.Item(-3).LineWidth = 12
        $cell.Borders.Item(-3).Color = 0x8F6D2D
        $cell.TopPadding = 10
    }
    $t.Cell(4, 1).Range.Text = "jan.testowy@example.com`r+48 600 000 000`rGdańsk, Polska`rwww.example.com/jan"
    $t.Cell(4, 2).Range.Text = "Starszy programista — Zakład Przykładów Sp. z o.o.`r2021 – obecnie`rProjektowanie usług przetwarzania danych i narzędzi wewnętrznych dla trzydziestu użytkowników.`rSkrócenie czasu generowania raportów z 40 minut do 3 minut.`rProgramista — Pracownia Żuraw`r2017 – 2021`rRozwój aplikacji magazynowej, integracja z wagami i czytnikami kodów."
    $t.Cell(6, 1).Range.Text = "C# i .NET`rSQL`rPython`rangielski (C1)`rniemiecki (A2)"
    $t.Cell(6, 2).Range.Text = "Politechnika Przykładowa, informatyka, studia magisterskie`r2015 – 2017`rUniwersytet Wzorcowy, matematyka, studia licencjackie`r2012 – 2015"
    foreach ($r in 4, 6) { $t.Cell($r, 1).Shading.BackgroundPatternColor = 0xF7EFE6 }
    $list = $t.Cell(6, 1).Range
    $list.ListFormat.ApplyListTemplate($args[0].ListGalleries.Item(1).ListTemplates.Item(1))
    $c = $t.Cell(4, 2).Range
    foreach ($i in 1, 5) { $c.Paragraphs.Item($i).Range.Font.Bold = -1 }
    foreach ($i in 2, 6) { $c.Paragraphs.Item($i).Range.Font.Italic = -1; $c.Paragraphs.Item($i).Range.Font.Color = 0x666666 }
    $null = Add-Para 'Wyrażam zgodę na przetwarzanie moich danych osobowych dla potrzeb niezbędnych do realizacji procesu rekrutacji.' -Before 24 -Size 8 -Align 3
} }

$script:Docs['03-thesis'] = @{ Write = {
    $d = New-Doc $args[0] 'Cambria' 12 6 1.15
    $d.PageSetup.LeftMargin = 99.25; $d.PageSetup.RightMargin = 56.7
    $n = $d.Styles.Item(-1).ParagraphFormat
    $n.Alignment = 3
    $h = $d.Styles.Item($script:H1); $h.Font.Size = 16; $h.ParagraphFormat.PageBreakBefore = -1; $h.ParagraphFormat.SpaceAfter = 18
    $d.Styles.Item($script:H2).Font.Size = 14
    $d.Styles.Item($script:H3).Font.Size = 12
    $cap = $d.Styles.Item($script:Caption); $cap.Font.Size = 10; $cap.Font.Italic = 0; $cap.Font.Color = 0
    Set-HeadingNumbers

    $null = Add-Para 'POLITECHNIKA PRZYKŁADOWA' -Align 1 -Size 16 -Before 60 -Bold
    $null = Add-Para 'Wydział Inżynierii Środowiska' -Align 1 -Size 13
    $null = Add-Para 'Analiza zużycia energii w budynkach użyteczności publicznej' -Style $script:Title -Align 1 -Before 100 -Size 24
    $null = Add-Para 'Praca magisterska' -Align 1 -Before 24
    $null = Add-Para "Autor: Autor Testowy`vPromotor: dr hab. inż. Jan Wzorcowy" -Align 2 -Before 140
    $null = Add-Para 'Kraków 2026' -Align 1 -Before 120
    Add-Break 7
    $null = Add-Para 'Spis treści' -Size 16 -Bold
    $toc = Add-Para ''
    Add-Break 2

    $chapters = @(
        @('Wstęp', @('Cel i zakres pracy', 'Układ pracy')),
        @('Przegląd literatury', @('Zapotrzebowanie na ciepło', 'Metody pomiaru', 'Normy i przepisy')),
        @('Metodyka badań', @('Obiekty badawcze', 'Aparatura pomiarowa', 'Opracowanie wyników')),
        @('Wyniki i dyskusja', @('Sezon grzewczy', 'Okres letni', 'Porównanie obiektów')),
        @('Podsumowanie', @('Wnioski', 'Kierunki dalszych badań')))
    $seed = 1; $footnote = 0
    foreach ($chapter in $chapters) {
        $null = Add-Para $chapter[0] -Style $script:H1
        $null = Add-Para (Get-Text ($seed++) 5) -First 35.4
        foreach ($section in $chapter[1]) {
            $null = Add-Para $section -Style $script:H2
            $p = Add-Para (Get-Text ($seed++) 6) -First 35.4
            if ($seed % 2 -eq 0) { $footnote++; Add-Footnote $p '.' "Por. opracowanie własne nr $footnote — dane z sezonu 2024/2025, przeliczone na warunki standardowe." }
            $null = Add-Para (Get-Text ($seed++) 5) -First 35.4
            $null = Add-Para (Get-Text ($seed++) 4) -First 35.4
            if ($section -in 'Zapotrzebowanie na ciepło', 'Aparatura pomiarowa', 'Sezon grzewczy', 'Porównanie obiektów') {
                $where = Add-Para '' -Align 1 -After 0
                $pic = $d.InlineShapes.AddPicture("$script:Img\a.png", $false, $true, $d.Range($where.Start, $where.Start))
                $pic.Width = 300; $pic.Height = 200
                Add-Caption 'Rysunek' "Schemat stanowiska: $($section.ToLower())"
            }
            if ($section -eq 'Obiekty badawcze') {
                Add-Caption 'Tabela' 'Zestawienie badanych obiektów'
                $null = Add-Table @(
                    @('Obiekt', 'Rok budowy', 'Powierzchnia [m²]', 'EP [kWh/(m²·rok)]'),
                    @('Szkoła podstawowa', '1974', '3 120', '186'), @('Przedszkole', '1988', '940', '214'),
                    @('Urząd gminy', '2003', '1 560', '132'), @('Biblioteka', '2016', '720', '78')) -Header
                $null = Add-Para (Get-Text ($seed++) 3) -Before 8 -First 35.4
            }
            if ($section -eq 'Opracowanie wyników') {
                $null = Add-Para 'Pierwszy krok obliczeń' -Style $script:H3
                $null = Add-Para (Get-Text ($seed++) 4) -First 35.4
            }
        }
    }
    $null = Add-Para 'Bibliografia' -Style $script:H1
    $d.Paragraphs.Item($d.Paragraphs.Count - 1).Range.ListFormat.RemoveNumbers()
    foreach ($i in 1..12) {
        $null = Add-Para "[$i] Kowalski A., Nowak B.: Efektywność energetyczna budynków, część $i. Wydawnictwo Przykładowe, Warszawa $(2008 + $i)." -Indent 28 -First -28
    }

    $s2 = $d.Sections.Item(2)
    $f = $s2.Footers.Item(1)
    $f.LinkToPrevious = $false
    $f.Range.ParagraphFormat.Alignment = 1
    $null = Add-Field $f.Range 'PAGE'
    $f.PageNumbers.RestartNumberingAtSection = $true
    $f.PageNumbers.StartingNumber = 1
    $d.Sections.Item(1).Footers.Item(1).Range.Text = ''
    $h2 = $s2.Headers.Item(1)
    $h2.LinkToPrevious = $false
    $h2.Range.Text = 'Analiza zużycia energii w budynkach użyteczności publicznej'
    $h2.Range.Font.Size = 9
    $h2.Range.Font.Italic = -1
    $h2.Range.ParagraphFormat.Alignment = 2
    $d.Sections.Item(1).Headers.Item(1).Range.Text = ''
    $t = $d.TablesOfContents.Add($d.Range($toc.Start, $toc.Start), $true, 1, 3)
    $null = $d.Fields.Update()
    $t.Update()
} }

$script:Docs['04-report-tables'] = @{ Write = {
    $d = New-Doc $args[0] 'Calibri' 11
    $null = Add-Para 'Raport kwartalny — sprzedaż i magazyn' -Style $script:H1
    $null = Add-Para (Get-Text 2 4) -Align 3
    $null = Add-Para 'Wyniki według regionów' -Style $script:H2
    $rows = @(, @('Region', 'I kw.', 'II kw.', 'III kw.', 'IV kw.', 'Razem'))
    $k = 0
    foreach ($region in 'Północ', 'Południe', 'Wschód', 'Zachód', 'Śląsk', 'Mazowsze') {
        $k++
        $v = 1..4 | ForEach-Object { 120 + (($k * 37 + $_ * 53) % 190) }
        $rows += , @($region, "$($v[0])", "$($v[1])", "$($v[2])", "$($v[3])", "$(($v | Measure-Object -Sum).Sum)")
    }
    $t = Add-Table $rows (Get-StyleNames 0 4 1) -Header
    foreach ($c in 2..6) { $t.Columns.Item($c).Select(); foreach ($r in 1..$rows.Count) { $t.Cell($r, $c).Range.ParagraphFormat.Alignment = 2 } }
    $null = Add-Para (Get-Text 5 3) -Before 8 -Align 3
    $null = Add-Para 'Zestawienie ze scalonymi komórkami' -Style $script:H2
    $m = Add-Table @(
        @('Kategoria', 'Produkt', 'Stan magazynu', '', 'Uwagi'),
        @('', '', 'sztuki', 'wartość [zł]', ''),
        @('Narzędzia', 'Wiertarka udarowa', '42', '12 558,00', 'zamówić przed sezonem'),
        @('', 'Szlifierka kątowa', '17', '3 383,00', ''),
        @('', 'Wkrętarka akumulatorowa', '63', '18 837,00', 'promocja do końca miesiąca'),
        @('Ogród', 'Kosiarka', '8', '9 592,00', ''),
        @('', 'Sekator', '120', '4 680,00', ''),
        @('Razem', '', '250', '49 050,00', '')) (Get-StyleNames 0 2 6)
    $m.Rows.Item(1).HeadingFormat = -1
    $m.Rows.Item(2).HeadingFormat = -1
    $m.Cell(8, 1).Merge($m.Cell(8, 2))
    $m.Cell(1, 3).Merge($m.Cell(1, 4))
    $m.Cell(3, 1).Merge($m.Cell(5, 1))
    $m.Cell(6, 1).Merge($m.Cell(7, 1))
    $m.Cell(1, 1).Merge($m.Cell(2, 1))
    $m.Cell(1, 2).Merge($m.Cell(2, 2))
    $m.Range.Cells.VerticalAlignment = 1
    $null = Add-Para (Get-Text 9 3) -Before 8 -Align 3
    $null = Add-Para 'Rejestr zamówień' -Style $script:H2
    $long = @(, @('Nr', 'Data', 'Odbiorca', 'Opis', 'Kwota [zł]'))
    $buyers = 'Zakład Stolarski Dąb', 'Hurtownia Żagiel', 'P.H. Łąka', 'Spółka Świerk', 'Gmina Przykładowo'
    foreach ($i in 1..90) {
        $note = if ($i % 7 -eq 0) { 'Dostawa w dwóch częściach, z rozładunkiem po stronie odbiorcy i fakturą zbiorczą.' } else { "Zamówienie standardowe, pozycji: $(1 + $i % 9)" }
        $long += , @("$i", ('{0:00}.{1:00}.2026' -f (1 + ($i * 3) % 28), (1 + [int][Math]::Floor($i / 31))), $buyers[$i % 5], $note, ('{0},{1:00}' -f (150 + ($i * 173) % 4800), ($i * 7) % 100))
    }
    $l = Add-Table $long (Get-StyleNames 1 3 2) -Header
    $widths = 30, 62, 110, 180, 68
    foreach ($c in 1..5) { $l.Columns.Item($c).Width = $widths[$c - 1] }
    $l.Rows.AllowBreakAcrossPages = 0
    $null = Add-Para (Get-Text 11 4) -Before 8 -Align 3
    $f = $d.Sections.Item(1).Footers.Item(1).Range
    $f.Text = 'Strona '
    $f.Collapse(0); $x = Add-Field $f 'PAGE'
    $f = $d.Sections.Item(1).Footers.Item(1).Range
    $f.End = $f.End - 1; $f.Collapse(0); $f.InsertAfter(' z '); $f.Collapse(0); $x = Add-Field $f 'NUMPAGES'
    $d.Sections.Item(1).Footers.Item(1).Range.ParagraphFormat.Alignment = 1
} }

$script:Docs['05-lists'] = @{ Write = {
    $d = New-Doc $args[0] 'Calibri' 11
    $gallery = $args[0].ListGalleries
    $null = Add-Para 'Listy wypunktowane i numerowane' -Style $script:H1
    function Add-List($Items, $Template, [int]$Continue = 0) {
        $first = $null
        $levels = @()
        foreach ($item in $Items) {
            $level = 1
            while ($item.StartsWith('>')) { $level++; $item = $item.Substring(1) }
            $p = Add-Para $item -After 0
            if (-not $first) { $first = $p }
            $levels += , @($p, $level)
        }
        $all = $script:Doc.Range($first.Start, $levels[-1][0].End)
        $all.ListFormat.ApplyListTemplate($Template, [bool]$Continue, 0)
        # Setting ListLevelNumber fails on a fresh list; indenting works.
        foreach ($l in $levels) { for ($i = 1; $i -lt $l[1]; $i++) { $l[0].Paragraphs.Item(1).Range.ListFormat.ListIndent() } }
    }
    $null = Add-Para 'Punktory w trzech poziomach' -Style $script:H2
    Add-List @('Przygotowanie stanowiska', '>sprawdzenie zasilania i uziemienia', '>>pomiar rezystancji przewodu ochronnego', '>ustawienie przyrządów', 'Wykonanie pomiarów', 'Sporządzenie protokołu z uwagami i podpisami wszystkich osób biorących udział w badaniu, wraz z datą oraz numerem zlecenia') $gallery.Item(1).ListTemplates.Item(1)
    $null = Add-Para 'Inne znaki punktorów' -Style $script:H2
    Add-List @('Pierwszy element listy', 'Drugi element listy', '>Element zagnieżdżony') $gallery.Item(1).ListTemplates.Item(4)
    $null = Add-Para 'Numerowanie' -Style $script:H2
    Add-List @('Zgłoszenie usterki', 'Weryfikacja zgłoszenia', 'Przydzielenie wykonawcy', 'Naprawa i odbiór') $gallery.Item(2).ListTemplates.Item(1)
    $null = Add-Para 'Ten akapit przerywa listę; dalsza numeracja jest kontynuowana.'
    Add-List @('Rozliczenie kosztów', 'Zamknięcie zgłoszenia') $gallery.Item(2).ListTemplates.Item(1) 1
    $null = Add-Para 'Numeracja rozpoczęta od nowa' -Style $script:H2
    Add-List @('Znów pierwszy', 'Znów drugi', '>podpunkt', '>drugi podpunkt') $gallery.Item(2).ListTemplates.Item(1)
    $null = Add-Para 'Litery i cyfry rzymskie' -Style $script:H2
    $lt = $d.ListTemplates.Add($true)
    $spec = @(@('%1)', 4), @('%2.', 2), @('(%3)', 0))
    foreach ($i in 1..3) {
        $v = $lt.ListLevels.Item($i)
        $v.NumberFormat = $spec[$i - 1][0]; $v.NumberStyle = $spec[$i - 1][1]
        $v.NumberPosition = 18 * ($i - 1); $v.TextPosition = 18 * $i + 6; $v.TabPosition = 18 * $i + 6
    }
    Add-List @('wariant podstawowy', '>zakres pierwszy', '>>pozycja szczegółowa', '>>druga pozycja szczegółowa', '>zakres drugi', 'wariant rozszerzony') $lt
    $null = Add-Para 'Numeracja prawnicza' -Style $script:H2
    $legal = $d.ListTemplates.Add($true)
    $formats = '§ %1.', '%1.%2.', '%1.%2.%3.'
    foreach ($i in 1..3) {
        $v = $legal.ListLevels.Item($i)
        $v.NumberFormat = $formats[$i - 1]; $v.NumberStyle = 0
        $v.NumberPosition = 0; $v.TextPosition = 36 + 6 * $i; $v.TabPosition = 36 + 6 * $i
    }
    Add-List @('Przedmiot umowy', '>Wykonawca zobowiązuje się do wykonania prac opisanych w załączniku nr 1.', '>Zakres obejmuje:', '>>dostawę materiałów,', '>>montaż i uruchomienie.', 'Wynagrodzenie', '>Strony ustalają wynagrodzenie ryczałtowe w kwocie 24 600,00 zł brutto.', '>Płatność nastąpi przelewem w terminie 14 dni.', 'Postanowienia końcowe') $legal
    $null = Add-Para 'Długa lista' -Style $script:H2
    Add-List (1..24 | ForEach-Object { "Pozycja kontrolna $_ — $($script:Sentences[$_ % $script:Sentences.Count])" }) $gallery.Item(2).ListTemplates.Item(2)
} }

$script:Docs['06-images'] = @{ Write = {
    $d = New-Doc $args[0] 'Calibri' 11
    $null = Add-Para 'Obrazy i opływanie tekstem' -Style $script:H1
    $null = Add-Para (Get-Text 1 3) -Align 3
    $p = Add-Para 'Obraz w wierszu tekstu:  — mała grafika stoi w linii jak zwykły znak.'
    $at = Get-Part $p ': '
    $at.Collapse(0)
    $pic = $d.InlineShapes.AddPicture("$script:Img\logo.png", $false, $true, $at)
    $pic.Width = 60; $pic.Height = 20
    $where = Add-Para '' -Align 1
    $pic = $d.InlineShapes.AddPicture("$script:Img\c.jpg", $false, $true, $d.Range($where.Start, $where.Start))
    $pic.Width = 320; $pic.Height = 200
    $kinds = @(
        @{ Title = 'Kwadratowe opływanie (z lewej)'; Wrap = 0; Left = 0; Top = 6; W = 170; H = 113; Img = 'a.png' },
        @{ Title = 'Kwadratowe opływanie (z prawej)'; Wrap = 0; Left = 290; Top = 6; W = 160; H = 107; Img = 'c.jpg' },
        @{ Title = 'Opływanie ścisłe'; Wrap = 1; Left = 150; Top = 10; W = 140; H = 140; Img = 'b.png' },
        @{ Title = 'Góra i dół'; Wrap = 4; Left = 100; Top = 20; W = 240; H = 160; Img = 'a.png' },
        @{ Title = 'Za tekstem'; Wrap = 5; Left = 90; Top = 10; W = 270; H = 180; Img = 'c.jpg' },
        @{ Title = 'Przed tekstem'; Wrap = 3; Left = 260; Top = 15; W = 150; H = 100; Img = 'b.png' })
    $seed = 4
    foreach ($k in $kinds) {
        $null = Add-Para $k.Title -Style $script:H2
        $p = Add-Para ((Get-Text ($seed++) 5) + ' ' + (Get-Text ($seed++) 4)) -Align 3
        $pic = $d.InlineShapes.AddPicture("$script:Img\$($k.Img)", $false, $true, $d.Range($p.Start, $p.Start))
        $s = $pic.ConvertToShape()
        $s.LockAspectRatio = 0
        $s.Width = $k.W; $s.Height = $k.H
        $s.WrapFormat.Type = $k.Wrap
        $s.RelativeHorizontalPosition = 0
        $s.RelativeVerticalPosition = 2
        $s.Left = $k.Left; $s.Top = $k.Top
        $null = Add-Para (Get-Text ($seed++) 4) -Align 3
    }
    $null = Add-Para 'Obraz obrócony i przycięty' -Style $script:H2
    $where = Add-Para '' -Align 1
    $pic = $d.InlineShapes.AddPicture("$script:Img\a.png", $false, $true, $d.Range($where.Start, $where.Start))
    $pic.Width = 240; $pic.Height = 160
    $pic.PictureFormat.CropLeft = 40; $pic.PictureFormat.CropBottom = 30
    $pic.Borders.Enable = 1
    $null = Add-Para (Get-Text $seed 3) -Align 3
    $p = Add-Para (Get-Text ($seed + 1) 6) -Align 3
    $pic = $d.InlineShapes.AddPicture("$script:Img\b.png", $false, $true, $d.Range($p.Start, $p.Start))
    $s = $pic.ConvertToShape()
    $s.Width = 100; $s.Height = 100
    $s.WrapFormat.Type = 0
    $s.RelativeHorizontalPosition = 0; $s.RelativeVerticalPosition = 2
    $s.Left = 340; $s.Top = 0
    $s.Rotation = 20
} }
