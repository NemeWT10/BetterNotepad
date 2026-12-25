# Paragraph spacing, tabs and borders, character formats, contract, long text, invoice, theme.

$script:Docs['14-justification-spacing'] = @{ Write = {
    $d = New-Doc $args[0] 'Calibri' 11 8 1.08
    $null = Add-Para 'Justowanie, interlinie i odstępy' -Style $script:H1
    $seed = 1
    foreach ($face in @(@('Calibri', 11), @('Times New Roman', 12), @('Arial', 10), @('Cambria', 11))) {
        $null = Add-Para "$($face[0]) $($face[1]) pkt" -Style $script:H2
        foreach ($spec in @(@('interlinia pojedyncza', 0, 12), @('interlinia 1,15', 5, 13.8), @('interlinia 1,5', 1, 18), @('dokładnie 14 pkt', 4, 14), @('co najmniej 16 pkt', 3, 16))) {
            $p = Add-Para "($($spec[0])) $(Get-Text ($seed++) 4)" -Align 3 -Font $face[0] -Size $face[1]
            $p.ParagraphFormat.LineSpacingRule = [int]$spec[1]
            if ($spec[1] -in 3, 4, 5) { $p.ParagraphFormat.LineSpacing = [single]$spec[2] }
        }
    }
    $null = Add-Para 'Odstępy przed i po' -Style $script:H2
    foreach ($s in @(@(0, 0), @(12, 0), @(0, 24), @(18, 6))) { $null = Add-Para "Przed $($s[0]), po $($s[1]). $(Get-Text ($seed++) 3)" -Before $s[0] -After $s[1] -Align 3 }
    $null = Add-Para 'Bez odstępu między akapitami tego samego stylu' -Style $script:H2
    $style = $d.Styles.Add('Zwarty', 1)
    $style.BaseStyle = $d.Styles.Item(-1).NameLocal
    $style.ParagraphFormat.SpaceAfter = 12
    $style.NoSpaceBetweenParagraphsOfSameStyle = -1
    foreach ($i in 1..5) { $null = Add-Para "Zwarty akapit $i. $($script:Sentences[$i])" -Style 'Zwarty' }
    $null = Add-Para 'Akapit w innym stylu po zwartych.'
    $null = Add-Para 'Kontrola wdów, razem z następnym, razem wiersze' -Style $script:H2
    foreach ($i in 1..9) {
        $p = Add-Para (Get-Text ($seed++) 6) -Align 3
        if ($i % 3 -eq 0) { $p.ParagraphFormat.KeepTogether = -1 }
        if ($i % 4 -eq 0) { $p.ParagraphFormat.WidowControl = 0 }
        if ($i % 2 -eq 0) { $h = Add-Para "Podtytuł $i trzymany z następnym akapitem" -Bold; $h.ParagraphFormat.KeepWithNext = -1 }
    }
} }

$script:Docs['15-tabs-borders-dropcap'] = @{ Write = {
    $d = New-Doc $args[0] 'Calibri' 11
    $null = Add-Para 'Menu restauracji „Pod Żaglem”' -Style $script:H1 -Align 1
    $null = Add-Para "Zapraszamy do naszej restauracji nad samym jeziorem. $(Get-Text 2 5)" -Align 3
    foreach ($section in 'Przystawki', 'Zupy', 'Dania główne', 'Desery') {
        $h = Add-Para $section -Bold -Size 13 -Before 12 -After 4
        $h.ParagraphFormat.Borders.Item(-3).LineStyle = 1
        $h.ParagraphFormat.Borders.Item(-3).LineWidth = 12
        $h.ParagraphFormat.Borders.Item(-3).Color = 0x3C6EA5
        $k = 0
        foreach ($dish in 'Śledź w śmietanie', 'Żurek z jajkiem', 'Pierogi z kaczką', 'Sernik z rosą') {
            $k++
            $p = Add-Para "$dish`t$($k * 2 + $section.Length),50 zł" -After 2
            $null = $p.ParagraphFormat.TabStops.Add(453, 2, 1)
        }
    }
    $null = Add-Para 'Tabulatory prawe i dziesiętne' -Style $script:H2
    foreach ($line in "Pozycja`tIlość`tCena`tRabat", "Deska dębowa`t12`t1 234,5`t5%", "Listwa`t140`t7,25`t12,5%", "Klej`t3`t19`t0%") {
        $p = Add-Para $line -After 0
        $null = $p.ParagraphFormat.TabStops.Add(220, 2); $null = $p.ParagraphFormat.TabStops.Add(320, 3); $null = $p.ParagraphFormat.TabStops.Add(400, 3, 2)
    }
    $null = Add-Para 'Wcięcia i wysunięcia' -Style $script:H2
    $p = Add-Para "Wcięcie z obu stron po 36 pkt. $(Get-Text 4 3)" -Indent 36 -Align 3
    $p.ParagraphFormat.RightIndent = 36
    $null = Add-Para "Pierwszy wiersz wcięty o 35 pkt. $(Get-Text 5 3)" -First 35.4 -Align 3
    $null = Add-Para "Termin:`t$(Get-Text 6 3)" -Indent 72 -First -72
    $null = Add-Para 'Ramki i cieniowanie' -Style $script:H2
    $p = Add-Para "Ramka ze wszystkich stron z cieniowaniem. $(Get-Text 7 3)"
    foreach ($i in -1, -2, -3, -4) { $p.ParagraphFormat.Borders.Item($i).LineStyle = 1 }
    $p.ParagraphFormat.Shading.BackgroundPatternColor = 0xF2E6DA
    $null = Add-Para 'Odstęp.'
    $p = Add-Para 'Dwa akapity w jednej ramce podwójnej — pierwszy.' -After 0
    $q = Add-Para 'Drugi akapit tej samej ramki.'
    $both = $d.Range($p.Start, $q.End)
    foreach ($i in -1, -2, -3, -4) { $both.ParagraphFormat.Borders.Item($i).LineStyle = 7 }
    $p = Add-Para 'Tylko lewa gruba linia, jak w cytacie. Cytat zajmuje dwa wiersze, aby było widać wysokość linii przy tekście zawiniętym do następnego wiersza.'
    $p.ParagraphFormat.Borders.Item(-2).LineStyle = 1; $p.ParagraphFormat.Borders.Item(-2).LineWidth = 36; $p.ParagraphFormat.Borders.Item(-2).Color = 0x2F6DC4
    $p = Add-Para 'Cieniowanie fragmentu tekstu i ramka wokół słowa.'
    Set-Part $p 'fragmentu tekstu' { $args[0].Font.Shading.BackgroundPatternColor = 0x66FFFF }
    Set-Part $p 'słowa' { $args[0].Font.Borders.Item(1).LineStyle = 1 }
    $null = Add-Para 'Inicjały' -Style $script:H2
    $first = Add-Para (Get-Text 8 8) -Align 3
    $second = Add-Para (Get-Text 12 6) -Align 3
    $null = Add-Para (Get-Text 13 3) -Align 3
    # The second one first: a drop cap splits its paragraph and moves everything after it.
    $cap = $second.Paragraphs.Item(1).DropCap
    $cap.Position = 2; $cap.LinesToDrop = 2
    $cap = $first.Paragraphs.Item(1).DropCap
    $cap.Position = 1; $cap.LinesToDrop = 3
} }

$script:Docs['16-character-formats'] = @{ Write = {
    $d = New-Doc $args[0] 'Calibri' 11 4 1.08
    $null = Add-Para 'Formatowanie znaków' -Style $script:H1
    function Add-Sample([string]$Label, [scriptblock]$Change, $Value) {
        $p = Add-Para "$Label — Zażółć gęślą jaźń 0123456789"
        $r = Get-Part $p 'Zażółć gęślą jaźń 0123456789'
        & $Change $r $Value
    }
    Add-Sample 'pogrubienie' { $args[0].Font.Bold = -1 }
    Add-Sample 'kursywa' { $args[0].Font.Italic = -1 }
    foreach ($u in @(@(1, 'pojedyncze'), @(2, 'tylko słowa'), @(3, 'podwójne'), @(4, 'kropkowane'), @(6, 'grube'), @(7, 'kreskowe'), @(9, 'kreska-kropka'), @(10, 'kreska-kropka-kropka'), @(11, 'faliste'), @(27, 'faliste grube'), @(39, 'długie kreski'), @(43, 'faliste podwójne'))) {
        Add-Sample "podkreślenie $($u[1])" { $args[0].Font.Underline = [int]$args[1] } $u[0]
    }
    Add-Sample 'podkreślenie kolorowe' { $args[0].Font.Underline = 1; $args[0].Font.UnderlineColor = 0x0000FF }
    Add-Sample 'przekreślenie' { $args[0].Font.StrikeThrough = -1 }
    Add-Sample 'podwójne przekreślenie' { $args[0].Font.DoubleStrikeThrough = -1 }
    Add-Sample 'kapitaliki' { $args[0].Font.SmallCaps = -1 }
    Add-Sample 'wersaliki' { $args[0].Font.AllCaps = -1 }
    Add-Sample 'kolor czerwony' { $args[0].Font.Color = 0x0000C0 }
    Add-Sample 'kolor motywu' { $args[0].Font.TextColor.ObjectThemeColor = 4 }
    foreach ($h in @(@(7, 'żółte'), @(4, 'zielone'), @(3, 'turkusowe'), @(9, 'granatowe'), @(16, 'szare'))) {
        Add-Sample "wyróżnienie $($h[1])" { $args[0].HighlightColorIndex = [int]$args[1] } $h[0]
    }
    Add-Sample 'rozstrzelenie 2 pkt' { $args[0].Font.Spacing = 2 }
    Add-Sample 'zagęszczenie 0,8 pkt' { $args[0].Font.Spacing = -0.8 }
    Add-Sample 'skala 150%' { $args[0].Font.Scaling = 150 }
    Add-Sample 'skala 66%' { $args[0].Font.Scaling = 66 }
    Add-Sample 'uniesione 5 pkt' { $args[0].Font.Position = 5 }
    Add-Sample 'obniżone 5 pkt' { $args[0].Font.Position = -5 }
    Add-Sample 'kontur' { $args[0].Font.Outline = -1 }
    Add-Sample 'cień' { $args[0].Font.Shadow = -1 }
    Add-Sample 'uwypuklenie' { $args[0].Font.Emboss = -1 }
    Add-Sample 'wgłębienie' { $args[0].Font.Engrave = -1 }
    Add-Sample 'kerning i ligatury' { $args[0].Font.Kerning = 8; $args[0].Font.Ligatures = 3 }
    $p = Add-Para 'Indeksy: E = mc2, H2O, 1st, x2 + y2 = r2, tekst[1].'
    foreach ($x in 'mc2', 'x2', 'y2', 'r2') { $r = Get-Part $p $x; $d.Range($r.End - 1, $r.End).Font.Superscript = -1 }
    $r = Get-Part $p 'H2'; $d.Range($r.End - 1, $r.End).Font.Subscript = -1
    $p = Add-Para 'Tekst ukryty: tego fragmentu nie widać na wydruku, a dalszy tekst już tak.'
    Set-Part $p 'tego fragmentu nie widać na wydruku, ' { $args[0].Font.Hidden = -1 }
    $p = Add-Para 'Wiele rozmiarów: osiem dziesięć czternaście osiemnaście dwadzieścia-sześć czterdzieści-osiem.'
    foreach ($x in @(@('osiem', 8), @('dziesięć', 10), @('czternaście', 14), @('osiemnaście', 18), @('dwadzieścia-sześć', 26), @('czterdzieści-osiem', 48))) { $r = Get-Part $p $x[0]; $r.Font.Size = [single]$x[1] }
    $p = Add-Para 'Wiele czcionek: Arial, Times New Roman, Cambria, Consolas, Segoe UI, Verdana, Georgia, Courier New, Symbol abgd.'
    foreach ($x in 'Arial', 'Times New Roman', 'Cambria', 'Consolas', 'Segoe UI', 'Verdana', 'Georgia', 'Courier New') { $r = Get-Part $p $x; $r.Font.Name = [string]$x }
    $r = Get-Part $p 'abgd'; $r.Font.Name = 'Symbol'
    $null = Add-Para 'Znaki specjalne: © ® ™ € § ¶ † ‡ • ‰ ′ ″ ≈ ≠ ≤ ≥ ± × ÷ √ ∞ ← ↑ → ↓ ☑ ☐ α β γ Ω π Δ'
} }

$script:Docs['17-contract'] = @{ Write = {
    $d = New-Doc $args[0] 'Times New Roman' 11 6 1.15
    $null = Add-Para 'UMOWA O DZIEŁO nr 7/2026' -Align 1 -Size 16 -Bold
    $p = Add-Para 'zawarta w dniu  w Gdańsku pomiędzy:'
    $at = Get-Part $p 'dniu '; $at.Collapse(0)
    $cc = $d.ContentControls.Add(6, $at); $cc.Title = 'Data zawarcia'; $cc.DateDisplayFormat = 'd MMMM yyyy'; $cc.Range.Text = '3 marca 2026'
    $outer = Add-Table @(@('Zamawiający', 'Wykonawca'), @('', ''), @('Uwagi stron', ''))
    $outer.Cell(1, 1).Range.Font.Bold = -1; $outer.Cell(1, 2).Range.Font.Bold = -1
    foreach ($c in 1, 2) {
        $inner = $d.Tables.Add($outer.Cell(2, $c).Range, 3, 2)
        $inner.Borders.Enable = 1
        $inner.Range.ParagraphFormat.SpaceAfter = 0
        $values = if ($c -eq 1) { @('Nazwa', 'Zakład Przykładów', 'NIP', '000-000-00-00', 'Adres', 'ul. Długa 2, Gdańsk') } else { @('Imię i nazwisko', 'Jan Testowy', 'NIP', '111-111-11-11', 'Adres', 'ul. Krótka 5, Sopot') }
        foreach ($i in 0..5) { $inner.Cell([int][Math]::Floor($i / 2) + 1, $i % 2 + 1).Range.Text = [string]$values[$i] }
    }
    $outer.Cell(3, 1).Merge($outer.Cell(3, 2))
    $inner = $d.Tables.Add($outer.Cell(3, 1).Range.Paragraphs.Item(1).Range, 1, 1)
    $inner.Borders.Enable = 1
    $inner.Cell(1, 1).Range.Text = 'Uwagi stron: brak zastrzeżeń.'
    $titles = 'Przedmiot umowy', 'Termin wykonania', 'Wynagrodzenie', 'Odbiór dzieła', 'Kary umowne', 'Poufność', 'Postanowienia końcowe'
    $k = 0
    foreach ($title in $titles) {
        $k++
        $h = Add-Para "§ $k. $title" -Style $script:H2 -Align 1
        $null = $d.Bookmarks.Add("Par$k", $d.Range($h.Start, $h.End - 1))
        foreach ($i in 1..3) { $null = Add-Para "$i. $(Get-Text ($k * 3 + $i) 2)" -Align 3 }
    }
    $p = Add-Para 'Szczegóły terminu określa [A], a zasady płatności [B] (strona [C]). Wzór protokołu: strona projektu.'
    foreach ($f in @(@('[A]', 'REF Par2 \h'), @('[B]', 'REF Par3 \h'), @('[C]', 'PAGEREF Par3 \h'))) {
        $at = Get-Part $p $f[0]; $at.Text = ''; $null = Add-Field $at $f[1]
        $p = $d.Paragraphs.Item($d.Paragraphs.Count - 1).Range
    }
    $link = Get-Part $p 'strona projektu'
    $null = $d.Hyperlinks.Add($link, 'https://www.example.com/wzory/protokol')
    $p = Add-Para 'Przejdź na początek umowy albo napisz na adres biuro@example.com.'
    $at = Get-Part $p 'biuro@example.com'; $null = $d.Hyperlinks.Add($at, 'mailto:biuro@example.com')
    $p = $d.Paragraphs.Item($d.Paragraphs.Count - 1).Range
    $at = Get-Part $p 'początek umowy'; $null = $d.Hyperlinks.Add($at, '', 'Par1')
    $null = Add-Para 'Dane do uzupełnienia' -Style $script:H2
    function Add-Control([string]$Label, [int]$Type, [scriptblock]$Setup) {
        $p = Add-Para "$Label "
        $cc = $script:Doc.ContentControls.Add($Type, (Get-End $p))
        $cc.Title = $Label.TrimEnd(':')
        & $Setup $cc
    }
    Add-Control 'Numer zlecenia:' 1 { $args[0].Range.Text = 'ZL-2026-0042' }
    Add-Control 'Opis (tekst sformatowany):' 0 { $args[0].Range.Text = 'Dowolny opis z pogrubieniem' }
    Add-Control 'Forma płatności:' 4 { $c = $args[0]; foreach ($v in 'przelew', 'gotówka', 'karta') { $null = $c.DropdownListEntries.Add($v, $v) }; $c.DropdownListEntries.Item(2).Select() }
    Add-Control 'Waluta (pole kombi):' 3 { $c = $args[0]; foreach ($v in 'PLN', 'EUR') { $null = $c.DropdownListEntries.Add($v, $v) }; $c.Range.Text = 'PLN' }
    Add-Control 'Zgoda na fakturę elektroniczną:' 8 { $args[0].Checked = $true }
    Add-Control 'Przesłano egzemplarz:' 8 { $args[0].Checked = $false }
    Add-Control 'Pole puste z tekstem zastępczym:' 1 { }
    $null = Add-Para 'Zamawiający: ........................                    Wykonawca: ........................' -Before 36
    $null = $d.Fields.Update()
} }

$script:Docs['18-long'] = @{ Write = {
    $d = New-Doc $args[0] 'Calibri' 11 8 1.08
    $null = Add-Para 'Kronika projektu' -Style $script:Title
    $seed = 1
    foreach ($chapter in 1..30) {
        $null = Add-Para "Rozdział $chapter. Tydzień $($chapter * 2) prac" -Style $script:H1
        foreach ($section in 1..3) {
            $null = Add-Para "Zadanie $chapter.$section" -Style $script:H2
            foreach ($i in 1..5) { $null = Add-Para (Get-Text ($seed++) (3 + ($seed % 4))) }
        }
    }
    $f = $d.Sections.Item(1).Footers.Item(1).Range
    $f.ParagraphFormat.Alignment = 2
    $null = Add-Field $f 'PAGE'
} }

$script:Docs['19-invoice'] = @{ Write = {
    $d = New-Doc $args[0] 'Arial' 10 2 1
    $d.PageSetup.LeftMargin = 42.5; $d.PageSetup.RightMargin = 42.5; $d.PageSetup.TopMargin = 42.5; $d.PageSetup.BottomMargin = 42.5
    $p = Add-Para "`tFAKTURA VAT nr 114/03/2026" -Size 16 -Bold
    $null = $p.ParagraphFormat.TabStops.Add(510, 2)
    $pic = $d.InlineShapes.AddPicture("$script:Img\logo.png", $false, $true, $d.Range($p.Start, $p.Start))
    $pic.Width = 108; $pic.Height = 36
    foreach ($line in "Data wystawienia:`t14.03.2026", "Data sprzedaży:`t12.03.2026", "Termin płatności:`t28.03.2026", "Sposób zapłaty:`tprzelew") {
        $p = Add-Para $line
        $null = $p.ParagraphFormat.TabStops.Add(400, 0); $p.ParagraphFormat.LeftIndent = 300
    }
    $who = Add-Table @(@('Sprzedawca', 'Nabywca'), @('', ''))
    $who.Cell(2, 1).Range.Text = "Zakład Przykładów Sp. z o.o.`vul. Długa 2`v80-000 Gdańsk`vNIP 000-000-00-00"
    $who.Cell(2, 2).Range.Text = "Spółdzielnia `„Źródło`”`vul. Lipowa 14`v31-000 Kraków`vNIP 111-111-11-11"
    $who.Borders.Enable = 0
    $who.Rows.Item(1).Range.Font.Bold = -1
    $who.Rows.Item(1).Shading.BackgroundPatternColor = 0xE6E6E6
    $null = Add-Para ''
    $rows = @(, @('Lp.', 'Nazwa towaru lub usługi', 'Ilość', 'J.m.', 'Cena netto', 'VAT', 'Wartość brutto'))
    $names = 'Montaż okna PCV 1465×1435', 'Parapet wewnętrzny', 'Obróbka tynkarska', 'Demontaż i utylizacja', 'Dojazd ekipy', 'Uszczelka przylgowa', 'Nawiewnik higrosterowany'
    $total = 0
    for ($i = 1; $i -le $names.Count; $i++) {
        $qty = 1 + ($i * 3) % 7; $price = 35 + ($i * 137) % 600
        $gross = [Math]::Round($qty * $price * 1.23, 2); $total += $gross
        $rows += , @("$i", $names[$i - 1], "$qty", 'szt.', ('{0:N2}' -f $price), '23%', ('{0:N2}' -f $gross))
    }
    $rows += , @('', 'Razem do zapłaty', '', '', '', '', ('{0:N2}' -f $total))
    $t = Add-Table $rows -Header
    $widths = 28, 213, 36, 34, 70, 34, 95
    foreach ($c in 1..7) { $t.Columns.Item($c).Width = [single]$widths[$c - 1] }
    foreach ($r in 1..$rows.Count) { foreach ($c in 3, 5, 6, 7) { $t.Cell($r, $c).Range.ParagraphFormat.Alignment = 2 } }
    $t.Rows.Item(1).Range.Font.Bold = -1
    $t.Rows.Item(1).Shading.BackgroundPatternColor = 0xE6E6E6
    $last = $t.Rows.Item($rows.Count)
    $last.Range.Font.Bold = -1
    $t.Borders.Item(-1).LineWidth = 12
    $t.Cell($rows.Count, 2).Merge($t.Cell($rows.Count, 6))
    $t.Cell($rows.Count, 2).Range.ParagraphFormat.Alignment = 2
    $p = Add-Para "Do zapłaty:`t$('{0:N2}' -f $total) zł" -Before 12 -Size 14 -Bold
    $null = $p.ParagraphFormat.TabStops.Add(510, 2)
    foreach ($label in 'Konto bankowe', 'Numer zamówienia', 'Uwagi') {
        $p = Add-Para "$($label):`t" -Before 8
        $null = $p.ParagraphFormat.TabStops.Add(510, 0, 1)
    }
    $p = Add-Para "`t`t" -Before 60 -After 0
    $null = $p.ParagraphFormat.TabStops.Add(200, 0, 1); $null = $p.ParagraphFormat.TabStops.Add(510, 2, 1)
    $p = Add-Para "Osoba upoważniona do odbioru`tOsoba upoważniona do wystawienia" -Size 8
    $null = $p.ParagraphFormat.TabStops.Add(510, 2)
} }

# Keeps the fonts of the default theme (Aptos in current Office) and colors taken from the theme.
$script:Docs['20-theme'] = @{ Write = {
    $d = New-Doc $args[0] '' 12 8 1.16
    $null = Add-Para 'Nowości w ofercie' -Style $script:Title
    $null = Add-Para 'Wydanie na rok 2026' -Style $script:Subtitle
    foreach ($k in 1..3) {
        $null = Add-Para "Kierunek $k" -Style $script:H1
        $null = Add-Para (Get-Text $k 5)
        $null = Add-Para 'Najważniejsze cechy' -Style $script:H2
        foreach ($i in 1..3) { $null = Add-Para $script:Sentences[$k * 3 + $i] -Style $script:BulletStyle }
        $null = Add-Para 'Szczegóły' -Style $script:H3
        $null = Add-Para (Get-Text ($k + 8) 4)
    }
    $p = Add-Para 'Tekst w kolorach motywu: akcent1, akcent2, akcent3, akcent4, akcent5, akcent6, jaśniejszy i ciemniejszy.'
    foreach ($i in 1..6) { $r = Get-Part $p "akcent$i"; $r.Font.TextColor.ObjectThemeColor = [int](3 + $i) }
    $r = Get-Part $p 'jaśniejszy'; $r.Font.TextColor.ObjectThemeColor = 4; $r.Font.TextColor.TintAndShade = 0.4
    $r = Get-Part $p 'ciemniejszy'; $r.Font.TextColor.ObjectThemeColor = 4; $r.Font.TextColor.TintAndShade = -0.5
    $null = Add-Table @(@('Model', 'Cena', 'Dostępność'), @('Alfa', '1 200 zł', 'od ręki'), @('Beta', '2 450 zł', '2 tygodnie'), @('Gamma', '990 zł', 'na zamówienie')) (Get-StyleNames 0 5 1) -Header
    $s = $d.Sections.Item(1)
    foreach ($i in -1, -2, -3, -4) { $b = $s.Borders.Item($i); $b.LineStyle = 1; $b.LineWidth = 18; $b.Color = 0x8F6D2D }
    $w = $s.Headers.Item(1).Shapes.AddTextEffect(0, 'WERSJA ROBOCZA', 'Aptos', 60, 0, 0, 0, 0)
    $w.Fill.ForeColor.RGB = 0xC0C0C0
    $w.Fill.Transparency = 0.5
    $w.Line.Visible = 0
    $w.Rotation = 315
    $w.WrapFormat.Type = 3
    $w.RelativeHorizontalPosition = 0; $w.RelativeVerticalPosition = 0
    $w.Left = -999995; $w.Top = -999995
    $d.Background.Fill.ForeColor.RGB = 0xEFF9FD
    $d.Background.Fill.Visible = -1
    $d.Background.Fill.Solid()
    $s.Footers.Item(1).Range.Text = 'Katalog — strona wewnętrzna'
    $s.Footers.Item(1).Range.ParagraphFormat.Alignment = 1
} }
