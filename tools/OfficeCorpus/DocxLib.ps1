# Small helpers over the Word object model for authoring test documents. $script:Doc is the document being written.

$script:Normal = -1; $script:H1 = -2; $script:H2 = -3; $script:H3 = -4; $script:Title = -63; $script:Caption = -35
$script:Subtitle = -75; $script:BulletStyle = -49; $script:NumberStyle = -50

# A blank A4 document with fixed defaults, independent of the local Normal template.
function New-Doc($Word, [string]$Font = 'Calibri', [double]$Size = 11, [double]$After = 8, [double]$Lines = 1.08) {
    $d = $Word.Documents.Add()
    $script:Doc = $d
    $p = $d.PageSetup
    $p.PageWidth = 595.3; $p.PageHeight = 841.9
    $p.TopMargin = 70.85; $p.BottomMargin = 70.85; $p.LeftMargin = 70.85; $p.RightMargin = 70.85
    $p.HeaderDistance = 35.4; $p.FooterDistance = 35.4
    $n = $d.Styles.Item($script:Normal)
    if ($Font) { $n.Font.Name = $Font }
    $n.Font.Size = $Size
    $n.LanguageID = 1045
    $n.ParagraphFormat.SpaceBefore = 0
    $n.ParagraphFormat.SpaceAfter = $After
    $n.ParagraphFormat.LineSpacingRule = 5
    $n.ParagraphFormat.LineSpacing = 12 * $Lines
    if ($Font) {
        foreach ($id in $script:H1, $script:H2, $script:H3, $script:Title, $script:Subtitle) { $d.Styles.Item($id).Font.Name = $Font }
    }
    $d
}

# Appends one paragraph and returns its range (with the paragraph mark).
function Add-Para([string]$Text = '', $Style = -1, $Align, $Size, $Font, [switch]$Bold, [switch]$Italic, $After, $Before, $Indent, $First) {
    $last = $script:Doc.Paragraphs.Last.Range
    # COM rejects values still wrapped by PowerShell: a style is a name or a built-in number.
    if ($Style -is [string]) { $last.Style = [string]$Style } else { $last.Style = [int]$Style }
    $last.ParagraphFormat.Reset()
    $last.Font.Reset()
    $start = $last.Start
    if ($Text) { $last.InsertBefore($Text) }
    $r = $script:Doc.Paragraphs.Last.Range
    if ($null -ne $Align) { $r.ParagraphFormat.Alignment = [int]$Align }
    if ($null -ne $Size) { $r.Font.Size = [single]$Size }
    if ($Font) { $r.Font.Name = [string]$Font }
    if ($Bold) { $r.Font.Bold = -1 }
    if ($Italic) { $r.Font.Italic = -1 }
    if ($null -ne $After) { $r.ParagraphFormat.SpaceAfter = [single]$After }
    if ($null -ne $Before) { $r.ParagraphFormat.SpaceBefore = [single]$Before }
    if ($null -ne $Indent) { $r.ParagraphFormat.LeftIndent = [single]$Indent }
    if ($null -ne $First) { $r.ParagraphFormat.FirstLineIndent = [single]$First }
    $r.InsertParagraphAfter()
    $script:Doc.Range($start, $script:Doc.Paragraphs.Last.Range.Start)
}

# The first occurrence of $Find inside $Range, as a range of its own.
function Get-Part($Range, [string]$Find) {
    $r = $Range.Duplicate
    if (-not $r.Find.Execute($Find, $true)) { throw "Text not found: $Find" }
    $r
}

function Set-Part($Range, [string]$Find, [scriptblock]$Change) { $r = Get-Part $Range $Find; & $Change $r }

# An empty range at the end of a paragraph, before its mark.
function Get-End($Range) { $script:Doc.Range($Range.End - 1, $Range.End - 1) }

function Add-Field($At, [string]$Code) { $script:Doc.Fields.Add($At, -1, $Code, $false) }

# An empty last paragraph in Normal style, to anchor an object (table, picture, break).
function Get-LastPlace([int]$Style = -1) {
    $r = $script:Doc.Paragraphs.Last.Range
    $r.Style = $Style
    $r.ParagraphFormat.Reset()
    $r.Font.Reset()
    $r
}

function Add-Break([int]$Kind) { $r = Get-LastPlace; $r.Collapse(1); $r.InsertBreak($Kind) }

# $Rows: array of arrays of cell texts. $Style: names to try, the first that exists wins.
function Add-Table($Rows, [string[]]$Style = @(), [switch]$Header) {
    $r = Get-LastPlace
    $start = $r.Start
    $text = ($Rows | ForEach-Object { $_ -join "`t" }) -join "`r"
    $r.InsertBefore($text)
    $range = $script:Doc.Range($start, $script:Doc.Paragraphs.Last.Range.End)
    $t = $range.ConvertToTable(1, $Rows.Count, $Rows[0].Count)
    $done = $false
    foreach ($name in $Style) { try { $t.Style = $name; $done = $true; break } catch { } }
    if (-not $done) { $t.Borders.Enable = 1 }
    $t.Range.ParagraphFormat.SpaceAfter = 0
    $t.Range.ParagraphFormat.LineSpacingRule = 0
    if ($Header) { $t.Rows.Item(1).HeadingFormat = -1 }
    $t
}

# Built-in table styles carry the names of the Office language.
function Get-StyleNames([int]$Family, [int]$Number, [int]$Accent) {
    $en = @('Grid Table', 'List Table')[$Family]
    $pl = @('Tabela siatki', 'Tabela listy')[$Family]
    if ($Accent -gt 0) { "$pl $Number $([char]0x2014) akcent $Accent"; "$en $Number - Accent $Accent" }
    else { "$pl $Number"; "$en $Number" }
}

function Add-Footnote($Paragraph, [string]$After, [string]$Text) {
    $r = Get-Part $Paragraph $After
    $r.Collapse(0)
    [void]$script:Doc.Footnotes.Add($r, [Type]::Missing, $Text)
}

# Heading 1-3 numbered 1. / 1.1. / 1.1.1.
function Set-HeadingNumbers {
    $lt = $script:Doc.ListTemplates.Add($true)
    $formats = '%1.', '%1.%2.', '%1.%2.%3.'
    foreach ($i in 1..3) {
        $lv = $lt.ListLevels.Item($i)
        $lv.NumberFormat = $formats[$i - 1]
        $lv.NumberStyle = 0
        $lv.NumberPosition = 0
        $lv.TextPosition = 36
        $lv.TabPosition = 36
        $lv.LinkedStyle = $script:Doc.Styles.Item(-1 - $i).NameLocal
    }
}

# A paragraph holding only a numbered caption, e.g. "Rysunek 2. Text".
function Add-Caption([string]$Label, [string]$Text) {
    $p = Add-Para "$Label " -Style $script:Caption -Align 1
    $at = Get-End $p
    $field = Add-Field $at "SEQ $Label \* ARABIC"
    $end = $field.Result.Paragraphs.Item(1).Range.End - 1
    $script:Doc.Range($end, $end).InsertAfter(". $Text")
}
