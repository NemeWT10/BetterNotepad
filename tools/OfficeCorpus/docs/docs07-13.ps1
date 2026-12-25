# Columns, sections, equations, comments, tracked changes, shapes, charts.

$script:Docs['07-columns'] = @{ Write = {
    $d = New-Doc $args[0] 'Calibri' 11 6 1.08
    $null = Add-Para 'Biuletyn osiedlowy — wydanie wiosenne' -Style $script:H1 -Align 1
    $null = Add-Para (Get-Text 1 3) -Align 3
    Add-Break 3
    $null = Add-Para 'Remont chodników' -Style $script:H2
    foreach ($i in 1..7) { $null = Add-Para (Get-Text ($i * 2) 5) -Align 3 }
    Add-Break 3
    $null = Add-Para 'Trzy łamy z linią rozdzielającą' -Style $script:H2
    Add-Break 3
    foreach ($i in 1..4) { $null = Add-Para (Get-Text ($i * 3) 3) -Align 3 }
    Add-Break 8
    $null = Add-Para 'Ten akapit zaczyna nowy łam po ręcznym podziale łamu.' -Bold
    foreach ($i in 1..3) { $null = Add-Para (Get-Text ($i + 9) 3) -Align 3 }
    Add-Break 3
    $null = Add-Para 'Łamy o nierównej szerokości' -Style $script:H2
    Add-Break 3
    foreach ($i in 1..6) { $null = Add-Para (Get-Text ($i + 4) 4) }
    Add-Break 3
    $null = Add-Para 'Stopka wydania na całą szerokość strony.' -Align 1 -Italic -Before 12
    $d.Sections.Item(2).PageSetup.TextColumns.SetCount(2)
    $d.Sections.Item(2).PageSetup.TextColumns.Spacing = 18
    $d.Sections.Item(4).PageSetup.TextColumns.SetCount(3)
    $d.Sections.Item(4).PageSetup.TextColumns.LineBetween = -1
    $c = $d.Sections.Item(6).PageSetup.TextColumns
    $c.SetCount(2)
    $c.EvenlySpaced = 0
    $c.Item(1).Width = 140; $c.Item(1).SpaceAfter = 24; $c.Item(2).Width = 289.6
} }

$script:Docs['08-sections-headers'] = @{ Write = {
    $d = New-Doc $args[0] 'Calibri' 11
    $null = Add-Para 'Instrukcja eksploatacji' -Style $script:Title
    foreach ($i in 1..16) { $null = Add-Para (Get-Text $i 5) -Align 3 }
    Add-Break 2
    $null = Add-Para 'Załącznik poziomy' -Style $script:H1
    $rows = @(, @('Miesiąc', 'Przegląd', 'Wymiana filtrów', 'Kontrola szczelności', 'Pomiar hałasu', 'Uwagi'))
    foreach ($m in 'styczeń', 'luty', 'marzec', 'kwiecień', 'maj', 'czerwiec', 'lipiec', 'sierpień', 'wrzesień', 'październik', 'listopad', 'grudzień') { $rows += , @($m, 'tak', 'nie', 'tak', 'nie', 'według harmonogramu rocznego') }
    $null = Add-Table $rows (Get-StyleNames 0 4 5) -Header
    foreach ($i in 1..8) { $null = Add-Para (Get-Text ($i + 3) 6) }
    Add-Break 2
    $null = Add-Para 'Dalsze postanowienia' -Style $script:H1
    foreach ($i in 1..18) { $null = Add-Para (Get-Text ($i + 7) 5) -Align 3 }

    $s1 = $d.Sections.Item(1); $s2 = $d.Sections.Item(2); $s3 = $d.Sections.Item(3)
    $s1.PageSetup.DifferentFirstPageHeaderFooter = -1
    $s1.PageSetup.OddAndEvenPagesHeaderFooter = -1
    foreach ($s in $s2, $s3) {
        $s.PageSetup.DifferentFirstPageHeaderFooter = 0
        foreach ($i in 1, 3) { $s.Headers.Item($i).LinkToPrevious = $false; $s.Footers.Item($i).LinkToPrevious = $false }
    }
    $s2.PageSetup.Orientation = 1
    function Set-Edge($Part, [string]$Text, [int]$Align, [switch]$Page) {
        $Part.Range.Text = $Text
        $Part.Range.ParagraphFormat.Alignment = $Align
        if ($Page) { $r = $Part.Range; $r.End = $r.End - 1; $r.Collapse(0); $null = Add-Field $r 'PAGE' }
    }
    Set-Edge $s1.Headers.Item(2) 'PIERWSZA STRONA — nagłówek tytułowy' 1
    Set-Edge $s1.Footers.Item(2) 'Egzemplarz kontrolowany' 1
    Set-Edge $s1.Headers.Item(1) 'Instrukcja eksploatacji — strony nieparzyste' 2
    Set-Edge $s1.Footers.Item(1) 'Strona ' 2 -Page
    Set-Edge $s1.Headers.Item(3) 'Zakład Przykładów — strony parzyste' 0
    Set-Edge $s1.Footers.Item(3) 'Strona ' 0 -Page
    Set-Edge $s2.Headers.Item(1) 'Sekcja pozioma (nieparzyste)' 1
    Set-Edge $s2.Headers.Item(3) 'Sekcja pozioma (parzyste)' 1
    Set-Edge $s2.Footers.Item(1) 'Zał. ' 2 -Page
    Set-Edge $s2.Footers.Item(3) 'Zał. ' 0 -Page
    Set-Edge $s3.Headers.Item(1) 'Postanowienia końcowe (nieparzyste)' 2
    Set-Edge $s3.Headers.Item(3) 'Postanowienia końcowe (parzyste)' 0
    Set-Edge $s3.Footers.Item(1) 'Strona ' 2 -Page
    Set-Edge $s3.Footers.Item(3) 'Strona ' 0 -Page
    # A floating logo: inline pictures cannot be inserted into these headers through automation.
    $null = $s1.Headers.Item(1).Shapes.AddPicture("$script:Img\logo.png", $false, $true, 0, 0, 72, 24)
} }

$script:Docs['09-equations'] = @{ Write = {
    $d = New-Doc $args[0] 'Calibri' 11
    $null = Add-Para 'Wzory matematyczne' -Style $script:H1
    function Add-Equation([string]$Linear, [switch]$Inline, [string]$Before = 'Wzór ', [string]$After = ' w tekście.') {
        if ($Inline) {
            $p = Add-Para "$Before$After"
            $at = $script:Doc.Range($p.Start + $Before.Length, $p.Start + $Before.Length)
            $at.InsertAfter($Linear)
        }
        else {
            $p = Add-Para $Linear
            $at = $script:Doc.Range($p.Start, $p.End - 1)
        }
        $m = $script:Doc.OMaths.Add($at)
        $eq = $m.OMaths.Item(1)
        $eq.BuildUp()
        if ($Inline) { $eq.Type = 1 } else { $eq.Type = 0 }
    }
    $items = @(
        @('Równanie kwadratowe ma rozwiązania:', 'x_(1,2)=(-b±√(b^2-4ac))/2a'),
        @('Całka oznaczona funkcji Gaussa:', '∫_(-∞)^∞▒〖e^(-x^2 ) dx〗=√π'),
        @('Suma szeregu odwrotności kwadratów:', '∑_(n=1)^∞▒1/n^2 =π^2/6'),
        @('Macierz obrotu:', 'R(α)=[■(cos⁡α&-sin⁡α@sin⁡α&cos⁡α)]'),
        @('Pierwiastki stopnia trzeciego i czwartego:', '√(3&x^2+1)+√(4&y)≤z'),
        @('Iloczyn i granica:', 'lim_(n→∞)⁡〖(1+1/n)^n 〗=∏_(k=1)^∞▒a_k'),
        @('Ułamek piętrowy:', '1/(1+1/(1+1/(1+x)))'),
        @('Funkcja przedziałami:', 'f(x)={█(x^2,&x≥0@-x,&x<0)┤'),
        @('Dwumian Newtona:', '(a+b)^n=∑_(k=0)^n▒〖(n¦k) a^k b^(n-k) 〗'),
        @('Całka podwójna i pochodne:', '∬_D▒〖f(x,y) dA〗=∂^2 u/∂x^2 +∂^2 u/∂y^2'),
        @('Macierz trzy na trzy z nawiasami okrągłymi:', 'A=(■(a_11&a_12&a_13@a_21&a_22&a_23@a_31&a_32&a_33))'),
        @('Akcenty i nadkreślenia:', "v$([char]0x20D7)=x$([char]0x302)+y$([char]0x305)+z$([char]0x307)"))
    foreach ($item in $items) {
        $null = Add-Para $item[0] -Before 6
        Add-Equation $item[1]
    }
    $null = Add-Para 'Wzory w wierszu' -Style $script:H2
    Add-Equation 'E=mc^2' -Inline -Before 'Energia spoczynkowa ' -After ' jest jednym z najbardziej znanych wzorów fizyki.'
    Add-Equation 'a^2+b^2=c^2' -Inline -Before 'W trójkącie prostokątnym zachodzi ' -After ', gdzie c to przeciwprostokątna.'
    Add-Equation '(x+1)/(x-1)' -Inline -Before 'Ułamek ' -After ' w środku zdania powiększa wysokość wiersza.'
    Add-Equation '∑_(i=1)^n▒x_i' -Inline -Before 'Suma ' -After ' zapisana w linii ma granice obok znaku.'
    $null = Add-Para (Get-Text 3 4) -Align 3
} }

$script:Docs['10-comments'] = @{ Markup = $true; Write = {
    $d = New-Doc $args[0] 'Calibri' 11
    $null = Add-Para 'Projekt regulaminu parkingu' -Style $script:H1
    $paragraphs = @()
    foreach ($i in 1..14) { $paragraphs += Add-Para "$i. $(Get-Text $i 3)" -Align 3 }
    function Add-Note($Where, [string]$Text, [string[]]$Replies, [bool]$Done) {
        $c = $script:Doc.Comments.Add($Where, $Text)
        foreach ($reply in $Replies) { $null = $c.Replies.Add($Where, $reply) }
        if ($Done) { $c.Done = $true }
    }
    function Get-Words([int]$Paragraph, [int]$From, [int]$Length) { $script:Doc.Range($paragraphs[$Paragraph].Start + $From, $paragraphs[$Paragraph].Start + $From + $Length) }
    Add-Note (Get-Words 0 3 24) 'Czy harmonogram został już zatwierdzony?' @('Tak, na zebraniu w lutym.') $false
    Add-Note (Get-Words 1 10 18) 'Proszę dodać daty pomiarów.' @() $false
    Add-Note (Get-Words 3 3 30) 'To zdanie można skrócić.' @('Zgoda, poprawię.', 'Poprawione w kolejnej wersji.') $true
    Add-Note (Get-Words 6 20 12) 'Sprawdzone.' @() $true
    Add-Note ($d.Range($paragraphs[9].Start + 40, $paragraphs[10].Start + 30)) "Dłuższy komentarz: należy jeszcze raz przeanalizować zapisy dotyczące odpowiedzialności za szkody, ponieważ obecne brzmienie jest nieprecyzyjne.`vDrugi wiersz komentarza." @('Przekazane do działu prawnego.') $false
} }

$script:Docs['11-tracked-changes'] = @{ Markup = $true; Write = {
    $d = New-Doc $args[0] 'Calibri' 11
    $null = Add-Para 'Umowa serwisowa — wersja robocza' -Style $script:H1
    $paragraphs = @()
    foreach ($i in 1..10) { $paragraphs += Add-Para "§ $i. $(Get-Text ($i + 2) 3)" -Align 3 }
    $null = Add-Table @(@('Usługa', 'Cena'), @('Przegląd', '250 zł'), @('Naprawa', '400 zł'), @('Dojazd', '80 zł'))
    $null = Add-Para 'Podpisy stron.' -Before 24
    $d.TrackRevisions = $true
    $r = $d.Range($paragraphs[0].Start + 6, $paragraphs[0].Start + 20); $r.Text = 'po zmianach'
    $r = $d.Range($d.Paragraphs.Item(4).Range.Start, $d.Paragraphs.Item(4).Range.Start); $r.InsertBefore('Nowe zdanie dodane w trybie śledzenia. ')
    $start = $d.Paragraphs.Item(5).Range.Start
    $r = $d.Range($start + 10, $start + 60); $null = $r.Delete()
    $d.Paragraphs.Item(6).Range.Font.Bold = -1
    $d.Paragraphs.Item(7).Range.ParagraphFormat.Alignment = 0
    $null = $d.Paragraphs.Item(9).Range.Delete()
    $p = $d.Paragraphs.Item(9).Range; $p.Collapse(1); $p.InsertBefore("§ 9a. Cały nowy akapit wstawiony przez recenzenta.`r")
    $t = $d.Tables.Item(1)
    $t.Cell(2, 2).Range.Text = '300 zł'
    $t.Rows.Item(4).Delete()
    $null = $t.Rows.Add()
    $t.Cell(4, 1).Range.Text = 'Części zamienne'
    $d.TrackRevisions = $false
} }

$script:Docs['12-shapes'] = @{ Write = {
    $d = New-Doc $args[0] 'Calibri' 11
    $null = Add-Para 'Kształty, pola tekstowe i ozdobne napisy' -Style $script:H1
    function Add-Room([int]$Lines) { foreach ($i in 1..$Lines) { $null = Add-Para '' } }
    # AddShape positions are relative to the page unless the reference is set and the offsets written again.
    function Set-Place($Shape, [single]$Left, [single]$Top) {
        $Shape.RelativeHorizontalPosition = 0; $Shape.RelativeVerticalPosition = 2
        $Shape.Left = $Left; $Shape.Top = $Top
    }
    $p = Add-Para 'Podstawowe kształty:'
    $kinds = 1, 5, 9, 7, 4, 33, 92, 10, 52, 21
    for ($i = 0; $i -lt $kinds.Count; $i++) {
        $s = $d.Shapes.AddShape([int]$kinds[$i], [single](10 + ($i % 5) * 92), [single](24 + [Math]::Floor($i / 5) * 70), 70, 50, $p)
        Set-Place $s (10 + ($i % 5) * 92) (24 + [Math]::Floor($i / 5) * 70)
        if ($i % 3 -eq 1) { $s.Fill.ForeColor.RGB = 0x66C2F2; $s.Line.ForeColor.RGB = 0x1F1F7A; $s.Line.Weight = 2.25 }
        if ($i % 3 -eq 2) { $s.Fill.ForeColor.ObjectThemeColor = 6; $s.Line.Visible = 0; $s.Shadow.Visible = -1 }
        if ($i -eq 1) { $s.TextFrame.TextRange.Text = 'Tekst'; $s.TextFrame.TextRange.Font.Color = 0 }
        if ($i -eq 3) { $s.Rotation = 25 }
    }
    Add-Room 9
    $p = Add-Para 'Linie i strzałki:'
    $l = $d.Shapes.AddLine(20, 30, 220, 30, $p); $l.Line.Weight = 1; Set-Place $l 20 30
    $l = $d.Shapes.AddLine(20, 50, 220, 80, $p); $l.Line.Weight = 3; $l.Line.EndArrowheadStyle = 2; Set-Place $l 20 50
    $l = $d.Shapes.AddLine(250, 40, 440, 40, $p); $l.Line.Weight = 2; $l.Line.DashStyle = 4; $l.Line.BeginArrowheadStyle = 6; $l.Line.EndArrowheadStyle = 3; Set-Place $l 250 40
    Add-Room 5
    $p = Add-Para 'Pola tekstowe:'
    $t = $d.Shapes.AddTextbox(1, 0, 24, 200, 90, $p)
    $t.TextFrame.TextRange.Text = "Pole tekstowe z ramką.`rDrugi akapit w polu: $($script:Sentences[10])"
    $t.TextFrame.TextRange.Font.Size = 9
    Set-Place $t 0 24
    $t = $d.Shapes.AddTextbox(1, 230, 24, 220, 90, $p)
    $t.TextFrame.TextRange.Text = 'Pole bez ramki z wypełnieniem, tekst wyśrodkowany w pionie i poziomie.'
    $t.Line.Visible = 0; $t.Fill.ForeColor.RGB = 0xDFF2E2; $t.TextFrame.VerticalAnchor = 3; $t.TextFrame.TextRange.ParagraphFormat.Alignment = 1
    Set-Place $t 230 24
    Add-Room 8
    $p = Add-Para 'WordArt:'
    $w = $d.Shapes.AddTextEffect(0, 'Wielka promocja', 'Calibri', 36, -1, 0, 20, 24, $p)
    Set-Place $w 0 24
    $w = $d.Shapes.AddTextEffect(10, 'Jesień 2026', 'Cambria', 28, 0, -1, 260, 30, $p)
    Set-Place $w 270 30
    Add-Room 6
    Add-Break 7
    $p = Add-Para 'Grupa kształtów:'
    # Current documents refuse grouping through automation; the group is made in the old mode and converted.
    $d.SetCompatibilityMode(12)
    $a = $d.Shapes.AddShape(5, 20, 30, 120, 50, $p); $a.TextFrame.TextRange.Text = 'Początek'
    $b = $d.Shapes.AddShape(33, 150, 40, 60, 30, $p)
    $c = $d.Shapes.AddShape(9, 220, 30, 120, 50, $p); $c.TextFrame.TextRange.Text = 'Koniec'
    Set-Place $a 20 30; Set-Place $b 150 40; Set-Place $c 220 30
    # Default names can repeat, and a repeated name cannot be grouped.
    $a.Name = 'group-start'; $b.Name = 'group-arrow'; $c.Name = 'group-end'
    $group = $d.Shapes.Range([object[]]@('group-start', 'group-arrow', 'group-end')).Group()
    Set-Place $group 20 30
    $d.SetCompatibilityMode(15)
    Add-Room 6
    $null = Add-Para (Get-Text 4 4) -Align 3
} }

# Charts come from the chart workbook (Excel writes the same chart XML), then Word saves the result as its own.
function Add-ChartParts([string]$Docx, [string]$Workbook, [int]$Count) {
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    function Read-Entry($Zip, [string]$Name) { $r = New-Object IO.StreamReader($Zip.GetEntry($Name).Open()); try { $r.ReadToEnd() } finally { $r.Dispose() } }
    function Write-Entry($Zip, [string]$Name, [string]$Text) {
        $old = $Zip.GetEntry($Name); if ($old) { $old.Delete() }
        $w = New-Object IO.StreamWriter($Zip.CreateEntry($Name).Open(), (New-Object Text.UTF8Encoding $false)); $w.Write($Text); $w.Dispose()
    }
    $source = [IO.Compression.ZipFile]::OpenRead($Workbook)
    $target = [IO.Compression.ZipFile]::Open($Docx, 'Update')
    try {
        $types = Read-Entry $target '[Content_Types].xml'
        $rels = Read-Entry $target 'word/_rels/document.xml.rels'
        $body = Read-Entry $target 'word/document.xml'
        $overrides = '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'
        $charts = @($source.Entries | Where-Object { $_.FullName -match '^xl/charts/chart\d+\.xml$' } | Sort-Object { [int]($_.Name -replace '\D') } | Select-Object -First $Count)
        for ($i = 1; $i -le $charts.Count; $i++) {
            $xml = Read-Entry $source $charts[$i - 1].FullName
            $external = '<c:externalData xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdData"><c:autoUpdate val="0"/></c:externalData>'
            $xml = $xml -replace '(?s)<c:printSettings>.*?</c:printSettings>', ''
            $xml = $xml -replace '<c:userShapes[^>]*/>', ''
            $xml = $xml.Replace('</c:chartSpace>', "$external</c:chartSpace>")
            Write-Entry $target "word/charts/chart$i.xml" $xml
            $stream = $target.CreateEntry("word/embeddings/Workbook$i.xlsx").Open()
            $bytes = [IO.File]::ReadAllBytes($Workbook); $stream.Write($bytes, 0, $bytes.Length); $stream.Dispose()
            Write-Entry $target "word/charts/_rels/chart$i.xml.rels" ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                "<Relationship Id=`"rIdData`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/package`" Target=`"../embeddings/Workbook$i.xlsx`"/></Relationships>")
            $overrides += "<Override PartName=`"/word/charts/chart$i.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.drawingml.chart+xml`"/>"
            $rels = $rels.Replace('</Relationships>', "<Relationship Id=`"rIdChart$i`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart`" Target=`"charts/chart$i.xml`"/></Relationships>")
            $drawing = "<w:r><w:drawing><wp:inline distT=`"0`" distB=`"0`" distL=`"0`" distR=`"0`"><wp:extent cx=`"5486400`" cy=`"3017520`"/><wp:docPr id=`"$(100 + $i)`" name=`"Wykres $i`"/>" +
                "<a:graphic xmlns:a=`"http://schemas.openxmlformats.org/drawingml/2006/main`"><a:graphicData uri=`"http://schemas.openxmlformats.org/drawingml/2006/chart`">" +
                "<c:chart xmlns:c=`"http://schemas.openxmlformats.org/drawingml/2006/chart`" xmlns:r=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships`" r:id=`"rIdChart$i`"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"
            $pattern = "<w:r\b[^>]*>(?:(?!</w:r>).)*?CHARTHERE$i(?:(?!</w:r>).)*</w:r>"
            if ($body -notmatch $pattern) { throw "Placeholder $i not found." }
            $body = [regex]::Replace($body, $pattern, $drawing)
        }
        if ($types -match 'Extension="xlsx"') { $overrides = $overrides -replace '<Default Extension="xlsx"[^>]*/>', '' }
        Write-Entry $target '[Content_Types].xml' $types.Replace('</Types>', "$overrides</Types>")
        Write-Entry $target 'word/_rels/document.xml.rels' $rels
        Write-Entry $target 'word/document.xml' $body
    }
    finally { $target.Dispose(); $source.Dispose() }
}

$script:Docs['13-charts'] = @{ Write = {
    $word = $args[0]
    $workbook = Join-Path $OutRoot 'xlsx\09-charts.xlsx'
    if (-not (Test-Path $workbook)) { throw 'Make the chart workbook (09-charts) first.' }
    $d = New-Doc $word 'Calibri' 11
    $null = Add-Para 'Sprawozdanie z wykresami' -Style $script:H1
    for ($i = 1; $i -le 8; $i++) {
        $null = Add-Para "Wykres $i" -Style $script:H2
        $null = Add-Para (Get-Text ($i * 2) 3) -Align 3
        $null = Add-Para "CHARTHERE$i" -Align 1
        Add-Caption 'Rysunek' 'Dane z arkusza sprzedaży'
    }
    $temp = Join-Path $OutRoot '_work\charts.docx'
    if (Test-Path $temp) { Remove-Item -LiteralPath $temp }
    $d.SaveAs2([string]$temp, 16, $false, '', $false)
    $d.Close([ref]0)
    Add-ChartParts $temp $workbook 8
    $script:Doc = $word.Documents.Open([string]$temp, $false, $false, $false)
} }
