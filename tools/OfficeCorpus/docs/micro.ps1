# One-page documents that each pin down one layout rule.

# Paragraphs without any default spacing, so that only the tested property matters.
function Add-MicroDoc([string]$Name, [scriptblock]$Write, $Arg) { $script:Docs["micro-$Name"] = @{ Path = "docx\micro\$Name.docx"; Write = $Write; Arg = $Arg } }
function New-Micro($Word, [string]$Font = 'Calibri', [double]$Size = 11, [double]$After = 0, [double]$Lines = 1) { $null = New-Doc $Word $Font $Size $After $Lines; $script:Doc }

$script:Long = 'Zespół zakończył pierwszy etap prac zgodnie z przyjętym harmonogramem i przedstawił wyniki na spotkaniu, a następnie omówił ograniczenia zastosowanej metody oraz plan dalszych pomiarów.'

Add-MicroDoc 'spacing-before-after' {
    $null = New-Micro $args[0]
    $pairs = @(@(0, 0), @(0, 12), @(12, 0), @(12, 12), @(24, 6), @(6, 24), @(0, 8), @(18, 18), @(3, 0), @(0, 0), @(36, 0), @(0, 36))
    $i = 0
    foreach ($p in $pairs) { $i++; $null = Add-Para "Akapit $i — przed $($p[0]) pkt, po $($p[1]) pkt." -Before $p[0] -After $p[1] }
    foreach ($i in 1..3) { $r = Add-Para "Styl Lista $i z odstępem i opcją «nie dodawaj odstępu między akapitami tego samego stylu»." -Style $script:BulletStyle -After 10 -Before 10 }
    $script:Doc.Styles.Item($script:BulletStyle).NoSpaceBetweenParagraphsOfSameStyle = -1
    $null = Add-Para 'Akapit po liście.'
}

foreach ($font in @(@('calibri', 'Calibri'), @('cambria', 'Cambria'), @('times', 'Times New Roman'), @('arial', 'Arial'), @('consolas', 'Consolas'), @('segoeui', 'Segoe UI'), @('aptos', 'Aptos'))) {
    Add-MicroDoc "line-height-$($font[0])" {
        $face = $args[1]
        $null = New-Micro $args[0] $face
        foreach ($size in 8, 10, 11, 12, 16, 24) {
            foreach ($i in 1..2) { $null = Add-Para "$face $size pkt, wiersz $i — Ągjy" -Size $size }
        }
        foreach ($m in 1.15, 1.5, 2) {
            foreach ($i in 1..2) {
                $p = Add-Para "Interlinia $m, wiersz $i — Ągjy"
                $p.ParagraphFormat.LineSpacingRule = 5
                $p.ParagraphFormat.LineSpacing = [single](12 * $m)
            }
        }
    } $font[1]
}

# The same sentence at right indents that change by one point: where does one more word still fit?
foreach ($variant in @(@('calibri', 'Calibri', 11), @('times', 'Times New Roman', 12), @('arial', 'Arial', 11), @('cambria', 'Cambria', 11))) {
    Add-MicroDoc "justify-squeeze-$($variant[0])" {
        $null = New-Micro $args[0] $args[1][1] $args[1][2]
        foreach ($i in 0..19) { $null = Add-Para $script:Long -Align 3 -Indent 0 -After 4; $script:Doc.Paragraphs.Item($script:Doc.Paragraphs.Count - 1).Format.RightIndent = [single]($i * 1.0) }
    } $variant
}

Add-MicroDoc 'tabs' {
    $null = New-Micro $args[0]
    $null = Add-Para "Domyślne:`ta`tbb`tccc`tdddd`te"
    $null = Add-Para "Długi tekst przed tabulatorem`tpo`tdalej"
    $sets = @(@(200, 0, 0, 'lewy 200'), @(250, 1, 0, 'środkowy 250'), @(400, 2, 0, 'prawy 400'), @(300, 3, 0, 'dziesiętny 300'), @(453, 2, 1, 'kropki'), @(453, 2, 2, 'kreski'), @(453, 2, 3, 'linia'), @(453, 2, 4, 'gruba linia'), @(453, 2, 5, 'kropka środkowa'))
    foreach ($s in $sets) {
        foreach ($value in '12,5', '1234,567', 'tekst') {
            $p = Add-Para "$($s[3])`t$value"
            $null = $p.ParagraphFormat.TabStops.Add([single]$s[0], [int]$s[1], [int]$s[2])
        }
    }
    $p = Add-Para "lewy`tśrodek`tprawy`tdziesiętny 3,14"
    foreach ($s in @(@(100, 0), @(210, 1), @(320, 2), @(400, 3))) { $null = $p.ParagraphFormat.TabStops.Add([single]$s[0], [int]$s[1]) }
    $p = Add-Para "za marginesem`ttekst"
    $null = $p.ParagraphFormat.TabStops.Add([single]480, 2)
}

Add-MicroDoc 'table-margins-borders' {
    $null = New-Micro $args[0]
    $rows = @(@('Komórka A1', 'Komórka B1', 'Komórka C1'), @('Ag', 'dłuższy tekst, który zawija się w komórce o stałej szerokości', '1'), @('A3', 'B3', 'C3'))
    function Add-Sample([string]$Label, [scriptblock]$Change) {
        $null = Add-Para $Label -Before 8
        $t = Add-Table $rows
        & $Change $t
    }
    Add-Sample 'Domyślne marginesy, linie 0,5 pkt' { }
    Add-Sample 'Marginesy 0' { $args[0].LeftPadding = 0; $args[0].RightPadding = 0 }
    Add-Sample 'Marginesy 6 pkt z każdej strony' { $t = $args[0]; $t.LeftPadding = 6; $t.RightPadding = 6; $t.TopPadding = 6; $t.BottomPadding = 6 }
    Add-Sample 'Linie 3 pkt' { $t = $args[0]; foreach ($i in -1, -2, -3, -4, -5, -6) { $t.Borders.Item($i).LineStyle = 1; $t.Borders.Item($i).LineWidth = 24 } }
    Add-Sample 'Linie podwójne' { $t = $args[0]; foreach ($i in -1, -2, -3, -4, -5, -6) { $t.Borders.Item($i).LineStyle = 7 } }
    Add-Sample 'Bez linii' { $args[0].Borders.Enable = 0 }
    Add-Sample 'Odstęp między komórkami 3 pkt' { $args[0].Spacing = 3 }
}

Add-MicroDoc 'table-row-heights' {
    $null = New-Micro $args[0]
    $rows = @(@('wysokość automatyczna', 'x'), @('co najmniej 40 pkt', 'x'), @('dokładnie 40 pkt', 'x'), @("dokładnie 10 pkt — tekst przycięty", 'x'), @('góra', "a`vb`vc`vd"), @('środek', "a`vb`vc`vd"), @('dół', "a`vb`vc`vd"))
    $t = Add-Table $rows
    $t.Rows.Item(2).HeightRule = 1; $t.Rows.Item(2).Height = 40
    $t.Rows.Item(3).HeightRule = 2; $t.Rows.Item(3).Height = 40
    $t.Rows.Item(4).HeightRule = 2; $t.Rows.Item(4).Height = 10
    $t.Cell(6, 1).VerticalAlignment = 1
    $t.Cell(7, 1).VerticalAlignment = 3
    $null = Add-Para 'Odstępy akapitu w komórce (przed 6, po 6, interlinia 1,5):' -Before 12
    $t = Add-Table @(@('raz', 'dwa'), @('trzy', 'cztery'))
    $t.Range.ParagraphFormat.SpaceBefore = 6; $t.Range.ParagraphFormat.SpaceAfter = 6
    $t.Range.ParagraphFormat.LineSpacingRule = 1
}

Add-MicroDoc 'table-autofit-fixed' {
    $null = New-Micro $args[0]
    $rows = @(@('Id', 'Nazwa', 'Opis pozycji'), @('1', 'Śruba', 'krótki'), @('2', 'Nakrętka samohamowna', 'bardzo długi opis pozycji, który wymusza zawijanie wierszy w tej kolumnie tabeli i zmienia rozkład szerokości'))
    $null = Add-Para 'Stała szerokość kolumn'
    $t = Add-Table $rows
    $null = Add-Para 'Autodopasowanie do zawartości' -Before 10
    $t = Add-Table $rows
    $t.AutoFitBehavior(1)
    $null = Add-Para 'Autodopasowanie do okna' -Before 10
    $t = Add-Table $rows
    $t.AutoFitBehavior(1); $t.AutoFitBehavior(2)
    $null = Add-Para 'Autodopasowanie, krótkie teksty' -Before 10
    $t = Add-Table @(@('a', 'bb', 'ccc'), @('1', '2', '3'))
    $t.AutoFitBehavior(1)
    $null = Add-Para 'Szerokość 50% i wyśrodkowanie' -Before 10
    $t = Add-Table $rows
    $t.PreferredWidthType = 2; $t.PreferredWidth = 50
    $t.Rows.Alignment = 1
}

Add-MicroDoc 'footnote-area' {
    $null = New-Micro $args[0] 'Calibri' 11 8 1.08
    foreach ($i in 1..12) {
        $p = Add-Para (Get-Text $i 3) -Align 3
        if ($i -in 1, 3, 4, 8, 12) { Add-Footnote $p '.' "Przypis przy akapicie $i. $(Get-Text ($i + 5) $(if ($i -eq 4) { 4 } else { 1 }))" }
    }
}

Add-MicroDoc 'widow-orphan' {
    $null = New-Micro $args[0] 'Calibri' 12
    # The last lines of page 1 are filled so that a three-line paragraph has room for one line only.
    foreach ($i in 1..46) { $null = Add-Para "Wiersz wypełniający $i" }
    $null = Add-Para ((Get-Text 3 4))
    foreach ($i in 1..44) { $null = Add-Para "Kolejny wiersz $i" }
    $p = Add-Para (Get-Text 5 4)
    $p.ParagraphFormat.WidowControl = 0
    $null = Add-Para 'Koniec.'
}

Add-MicroDoc 'keep-with-next' {
    $null = New-Micro $args[0] 'Calibri' 12
    foreach ($i in 1..42) { $null = Add-Para "Wiersz wypełniający $i" }
    foreach ($i in 1..5) { $p = Add-Para "Nagłówek trzymany z następnym $i" -Bold; $p.ParagraphFormat.KeepWithNext = -1 }
    $p = Add-Para (Get-Text 2 6)
    $p.ParagraphFormat.KeepTogether = -1
    $null = Add-Para 'Koniec.'
}

Add-MicroDoc 'header-taller-than-margin' {
    $null = New-Micro $args[0]
    $d = $script:Doc
    $d.PageSetup.TopMargin = 56; $d.PageSetup.BottomMargin = 56
    $s = $d.Sections.Item(1)
    $s.Headers.Item(1).Range.Text = (1..9 | ForEach-Object { "Wiersz nagłówka $_" }) -join "`r"
    $s.Footers.Item(1).Range.Text = (1..7 | ForEach-Object { "Wiersz stopki $_" }) -join "`r"
    foreach ($i in 1..30) { $null = Add-Para "Wiersz treści $i" }
}

Add-MicroDoc 'superscript-subscript' {
    $null = New-Micro $args[0] 'Calibri' 12
    foreach ($i in 1..3) { $null = Add-Para "Zwykły wiersz $i — Ągjy" }
    foreach ($i in 1..3) { $p = Add-Para "Wiersz z indeksem górnym x2 i tekstem $i"; Set-Part $p 'x2' { $script:Doc.Range($args[0].End - 1, $args[0].End).Font.Superscript = -1 } }
    foreach ($i in 1..3) { $p = Add-Para "Wiersz z indeksem dolnym H2O i tekstem $i"; Set-Part $p 'H2' { $script:Doc.Range($args[0].End - 1, $args[0].End).Font.Subscript = -1 } }
    foreach ($i in 1..3) { $p = Add-Para "Wiersz z uniesionym słowem GÓRA o 6 pkt, numer $i"; Set-Part $p 'GÓRA' { $args[0].Font.Position = 6 } }
    foreach ($i in 1..3) { $p = Add-Para "Wiersz z obniżonym słowem DÓŁ o 6 pkt, numer $i"; Set-Part $p 'DÓŁ' { $args[0].Font.Position = -6 } }
    foreach ($i in 1..2) { $null = Add-Para "Zwykły wiersz końcowy $i" }
}

Add-MicroDoc 'exact-atleast-spacing' {
    $null = New-Micro $args[0] 'Calibri' 14
    foreach ($spec in @(@(4, 8), @(4, 12), @(4, 14), @(4, 18), @(4, 30), @(3, 8), @(3, 14), @(3, 30))) {
        $rule = if ($spec[0] -eq 4) { 'dokładnie' } else { 'co najmniej' }
        $p = Add-Para "Interlinia $rule $($spec[1]) pkt — Ąłgjy`vdrugi wiersz ŻÓŁĆ`vtrzeci wiersz" -After 10
        $p.ParagraphFormat.LineSpacingRule = [int]$spec[0]
        $p.ParagraphFormat.LineSpacing = [single]$spec[1]
    }
}

Add-MicroDoc 'list-indents' {
    $null = New-Micro $args[0]
    $d = $script:Doc
    $indents = @(@(0, 18, 18), @(18, 36, 36), @(36, 72, 72), @(0, 36, 100), @(18, 18, 18), @(30, 12, 12))
    foreach ($x in $indents) {
        $lt = $d.ListTemplates.Add($true)
        $v = $lt.ListLevels.Item(1)
        $v.NumberFormat = '%1.'; $v.NumberStyle = 0
        $v.NumberPosition = [single]$x[0]; $v.TextPosition = [single]$x[1]; $v.TabPosition = [single]$x[2]
        $p = Add-Para "Numer na $($x[0]), tekst od $($x[1]), tabulator $($x[2]). $($script:Long)" -After 4
        $p.ListFormat.ApplyListTemplate($lt, $false, 0)
    }
    foreach ($follow in 1, 2) {
        $lt = $d.ListTemplates.Add($true)
        $v = $lt.ListLevels.Item(1)
        $v.NumberFormat = 'Punkt %1:'; $v.NumberStyle = 0; $v.NumberPosition = 0; $v.TextPosition = 36; $v.TrailingCharacter = $follow
        $p = Add-Para "Po numerze $(@('spacja', 'nic')[$follow - 1]). $($script:Long)" -After 4
        $p.ListFormat.ApplyListTemplate($lt, $false, 0)
    }
    $lt = $d.ListTemplates.Add($true)
    $v = $lt.ListLevels.Item(1)
    $v.NumberFormat = '%1)'; $v.NumberStyle = 0; $v.Alignment = 2; $v.NumberPosition = 36; $v.TextPosition = 48; $v.TabPosition = 48
    $first = Add-Para 'numer wyrównany do prawej' -After 0
    foreach ($i in 2..10) { $last = Add-Para "pozycja $i" -After 0 }
    $d.Range($first.Start, $last.End).ListFormat.ApplyListTemplate($lt, $false, 0)
}

Add-MicroDoc 'mixed-sizes' {
    $null = New-Micro $args[0] 'Calibri' 11 6 1.08
    foreach ($big in 14, 20, 36) {
        $p = Add-Para "Mały tekst, potem DUŻY $big i znowu mały; $($script:Long)"
        Set-Part $p "DUŻY $big" { $args[0].Font.Size = [single]$big }
    }
    foreach ($face in 'Cambria', 'Consolas', 'Segoe UI', 'Times New Roman') {
        $p = Add-Para "Calibri obok czcionki WSTAWKA w tym samym wierszu."
        Set-Part $p 'WSTAWKA' { $args[0].Font.Name = $face }
    }
    $p = Add-Para 'Wiersz ze znakami spoza czcionki: → ≤ ✓ ☐ ★ 中文 😀 koniec.'
    $null = Add-Para 'Zwykły akapit kończący.'
}

Add-MicroDoc 'empty-paragraphs' {
    $null = New-Micro $args[0] 'Calibri' 11 8 1.08
    $null = Add-Para 'Początek.'
    foreach ($size in 6, 11, 20, 36) { $null = Add-Para "Poniżej pusty akapit w rozmiarze $size."; $null = Add-Para '' -Size $size }
    $null = Add-Para 'Trzy puste pod rząd:'
    foreach ($i in 1..3) { $null = Add-Para '' }
    $null = Add-Para '' -Font 'Cambria' -Size 24
    $null = Add-Para 'Koniec.'
}

Add-MicroDoc 'page-break-before' {
    $null = New-Micro $args[0] 'Calibri' 11 8 1.08
    $null = Add-Para 'Pierwsza strona.'
    $p = Add-Para 'Druga strona: „podział strony przed” i odstęp przed 30 pkt.' -Before 30
    $p.ParagraphFormat.PageBreakBefore = -1
    $null = Add-Para 'Dalej ręczny podział strony.'
    Add-Break 7
    $null = Add-Para 'Trzecia strona po ręcznym podziale, odstęp przed 30 pkt.' -Before 30
    Add-Break 2
    $null = Add-Para 'Czwarta strona po podziale sekcji, odstęp przed 30 pkt.' -Before 30
}

Add-MicroDoc 'column-balancing' {
    $null = New-Micro $args[0] 'Calibri' 11 6 1
    foreach ($count in 2, 3) {
        $null = Add-Para "Sekcja ciągła, łamy: $count" -Bold
        Add-Break 3
        foreach ($i in 1..3) { $null = Add-Para (Get-Text ($i * $count) 3) -Align 3 }
        Add-Break 3
        $d = $script:Doc
        $d.Sections.Item($d.Sections.Count - 1).PageSetup.TextColumns.SetCount($count)
        $d.Sections.Item($d.Sections.Count).PageSetup.TextColumns.SetCount(1)
    }
    $null = Add-Para 'Tekst pod łamami na całą szerokość.'
}

Add-MicroDoc 'indents' {
    $null = New-Micro $args[0] 'Calibri' 11 8 1.08
    foreach ($x in @(@(0, 0, 0), @(36, 0, 0), @(0, 36, 0), @(0, 0, 36), @(36, 36, -36), @(72, 0, -36), @(-36, -36, 0), @(100, 100, 20))) {
        $p = Add-Para "Lewe $($x[0]), prawe $($x[1]), pierwszy wiersz $($x[2]). $($script:Long)" -Indent $x[0] -First $x[2]
        $p.ParagraphFormat.RightIndent = [single]$x[1]
    }
    foreach ($align in 0, 1, 2, 3, 4) {
        $p = Add-Para "Wyrównanie $align. $($script:Long)`vkrótki wiersz ręcznie złamany`vostatni" -Align $align
    }
}

Add-MicroDoc 'long-words-hyphens' {
    $null = New-Micro $args[0]
    $d = $script:Doc
    $d.PageSetup.RightMargin = 260
    $null = Add-Para 'Słowo dłuższe niż wiersz: Konstantynopolitańczykowianeczkakonstantynopolitańczykowianeczka i dalej.'
    $null = Add-Para 'Łączniki: polsko-angielski, czarno-biały, południowo-wschodni, dwu-, trzy- i czteropokojowe mieszkania.'
    $null = Add-Para "Twarda spacja: 10$([char]0xA0)000$([char]0xA0)zł, § $([char]0xA0)5, i$([char]0xA0)tak dalej; łącznik nierozdzielający: e$([char]30)mail, miękki: kon$([char]31)stan$([char]31)ty$([char]31)no$([char]31)po$([char]31)li$([char]31)tań$([char]31)czyk."
    $null = Add-Para 'Adres: https://www.example.com/bardzo/dluga/sciezka/do/zasobu?parametr=wartosc&inny=12345 koniec.'
    $null = Add-Para "Wiele     spacji     w     środku     i na końcu wiersza                                                  dalej."
    $null = Add-Para 'Myślniki — pauzy – półpauzy / ukośniki/bez/spacji oraz wielokropek… i cudzysłowy „polskie”.'
}
