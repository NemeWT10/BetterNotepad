namespace BetterNotepad.Office.Wpf.Ribbon;

public static partial class RibbonTexts
{
    private const string Word = """
        word.undo | Cofnij | Undo
        word.redo | Ponów | Redo
        word.tab.home | Narzędzia główne | Home
        word.tab.insert | Wstawianie | Insert
        word.tab.layout | Układ | Layout
        word.tab.references | Odwołania | References
        word.tab.review | Recenzja | Review
        word.tab.view | Widok | View
        word.tab.table | Tabela | Table
        word.tab.picture | Obraz | Picture
        word.tab.shape | Kształt | Shape
        word.tab.chart | Wykres | Chart
        word.tab.equation | Równanie | Equation
        word.tab.headerfooter | Nagłówek i stopka | Header and footer

        # home
        word.group.clipboard | Schowek | Clipboard
        word.group.font | Czcionka | Font
        word.group.paragraph | Akapit | Paragraph
        word.group.styles | Style | Styles
        word.group.editing | Edytowanie | Editing
        word.paste | Wklej | Paste
        word.paste.tip | Wkleja zawartość schowka. Strzałka: inne sposoby wklejania. | Pastes the clipboard. Arrow: other ways to paste.
        word.paste.keep | Zachowaj formatowanie źródłowe | Keep source formatting
        word.paste.merge | Dopasuj do otoczenia | Match the surroundings
        word.paste.text | Tylko tekst | Text only
        word.cut | Wytnij | Cut
        word.copy | Kopiuj | Copy
        word.painter | Malarz formatów | Format painter
        word.painter.tip | Przenosi wygląd zaznaczenia na inny tekst. Dwukrotne kliknięcie: wiele razy, aż do Esc. | Carries the look of the selection to other text. Double-click: as often as you like, until Esc.
        word.font | Czcionka | Font
        word.font.size | Rozmiar czcionki | Font size
        word.font.grow | Zwiększ czcionkę | Larger text
        word.font.shrink | Zmniejsz czcionkę | Smaller text
        word.font.dialog | Czcionka… | Font…
        word.case | Wielkość liter | Letter case
        case.sentence | Jak w zdaniu. | Sentence case.
        case.lower | małe litery | lowercase
        case.upper | WIELKIE LITERY | UPPERCASE
        case.title | Każdy Wyraz Wielką Literą | Capitalize Each Word
        case.toggle | oDWRÓĆ wIELKOŚĆ lITER | tOGGLE cASE
        word.format.clear | Wyczyść formatowanie | Clear formatting
        word.format.clear.tip | Usuwa ręczne formatowanie zaznaczenia; zostaje zwykły tekst. | Removes the selection's own formatting; plain text stays.
        word.bold | Pogrubienie | Bold
        word.italic | Kursywa | Italic
        word.underline | Podkreślenie | Underline
        word.strike | Przekreślenie | Strikethrough
        word.subscript | Indeks dolny | Subscript
        word.superscript | Indeks górny | Superscript
        word.highlight | Zakreślenie | Highlight
        word.font.color | Kolor czcionki | Font color
        word.bullets | Punktory | Bullets
        word.bullets.library | Punktory | Bullets
        word.numbering | Numerowanie | Numbering
        word.numbering.library | Numerowanie | Numbering
        word.multilevel | Lista wielopoziomowa | Multilevel list
        word.multilevel.library | Listy wielopoziomowe | Multilevel lists
        word.list.dialog | Zdefiniuj listę… | Define a list…
        word.numbering.restart | Zacznij numerowanie od nowa | Restart numbering
        word.numbering.continue | Kontynuuj numerowanie | Continue numbering
        bullet.disc | Kółko | Disc
        bullet.circle | Okrąg | Circle
        bullet.square | Kwadrat | Square
        bullet.dash | Myślnik | Dash
        bullet.arrow | Strzałka | Arrow
        bullet.check | Znacznik | Check mark
        bullet.diamond | Romb | Diamond
        bullet.star | Gwiazdka | Star
        bullet.triangle | Trójkąt | Triangle
        bullet.none | Bez punktorów | No bullets
        number.decimal.dot | 1. 2. 3. | 1. 2. 3.
        number.decimal.paren | 1) 2) 3) | 1) 2) 3)
        number.roman.upper | I. II. III. | I. II. III.
        number.letter.upper | A. B. C. | A. B. C.
        number.letter.paren | a) b) c) | a) b) c)
        number.letter.dot | a. b. c. | a. b. c.
        number.roman.lower | i. ii. iii. | i. ii. iii.
        number.none | Bez numerów | No numbers
        multilevel.none | Bez listy | No list
        multilevel.paren | 1) a) i) | 1) a) i)
        multilevel.decimal | 1. 1.1. 1.1.1. | 1. 1.1. 1.1.1.
        multilevel.bullets | Punktory | Bullets
        multilevel.headings | Numerowane nagłówki | Numbered headings
        multilevel.chapters | Rozdziały | Chapters
        word.outdent | Zmniejsz wcięcie | Decrease indent
        word.indent | Zwiększ wcięcie | Increase indent
        word.sort | Sortuj | Sort
        word.sort.tip | Układa zaznaczone akapity lub wiersze tabeli w kolejności. | Puts the selected paragraphs or table rows in order.
        word.marks | Znaki formatowania | Formatting marks
        word.marks.tip | Pokazuje końce akapitów, spacje, tabulatory i podziały. | Shows paragraph ends, spaces, tabs and breaks.
        word.align.left | Do lewej | Align left
        word.align.center | Do środka | Center
        word.align.right | Do prawej | Align right
        word.align.justify | Wyjustuj | Justify
        word.spacing | Interlinia i odstępy | Line and paragraph spacing
        spacing.1.0 | 1,0 | 1.0
        spacing.1.15 | 1,15 | 1.15
        spacing.1.5 | 1,5 | 1.5
        spacing.2.0 | 2,0 | 2.0
        spacing.2.5 | 2,5 | 2.5
        spacing.3.0 | 3,0 | 3.0
        word.space.before.toggle | Odstęp przed akapitem | Space before the paragraph
        word.space.after.toggle | Odstęp po akapicie | Space after the paragraph
        word.paragraph.dialog | Opcje akapitu… | Paragraph options…
        word.shading | Cieniowanie | Shading
        word.borders | Obramowanie | Borders
        word.borders.dialog | Opcje obramowania… | Border options…
        word.style | Style | Styles
        word.style.new | Utwórz styl z zaznaczenia… | New style from selection…
        word.styles.pane | Wszystkie style | All styles
        word.find | Znajdź | Find
        word.replace | Zamień | Replace
        word.select | Zaznacz | Select
        word.select.all | Zaznacz wszystko | Select all
        word.select.similar | Tekst o podobnym formatowaniu | Text with similar formatting

        # insert
        word.group.pages | Strony | Pages
        word.group.tables | Tabele | Tables
        word.group.illustrations | Ilustracje | Illustrations
        word.group.links | Linki | Links
        word.group.comments | Komentarze | Comments
        word.group.headerfooter | Nagłówek i stopka | Header and footer
        word.group.text | Tekst | Text
        word.group.symbols | Symbole | Symbols
        word.page.blank | Pusta strona | Blank page
        word.page.break | Podział strony | Page break
        word.table | Tabela | Table
        word.table.dialog | Wstaw tabelę… | Insert table…
        word.table.fromtext | Zamień tekst na tabelę… | Convert text to table…
        word.picture | Obraz | Picture
        word.picture.tip | Wstawia obraz z pliku. Obraz można też po prostu przeciągnąć albo wkleić w tekst. | Inserts a picture from a file. You can also simply drop or paste one into the text.
        word.picture.paste | Obraz ze schowka | Picture from the clipboard
        word.shape | Kształty | Shapes
        word.chart | Wykres | Chart
        word.link | Link | Link
        word.bookmark | Zakładka | Bookmark
        word.bookmark.tip | Nazywa miejsce w dokumencie, do którego może prowadzić link lub odsyłacz. | Names a place in the document for links and cross-references.
        word.crossref | Odsyłacz | Cross-reference
        word.crossref.tip | Wstawia „patrz rysunek 3” lub numer strony, który sam się aktualizuje. | Inserts “see figure 3” or a page number that keeps itself up to date.
        word.comment.new | Nowy komentarz | New comment
        word.header | Nagłówek | Header
        word.footer | Stopka | Footer
        word.header.edit | Edytuj nagłówek | Edit header
        word.footer.edit | Edytuj stopkę | Edit footer
        word.header.remove | Usuń nagłówek | Remove header
        word.footer.remove | Usuń stopkę | Remove footer
        hf.blank | Pusty | Blank
        hf.three | Trzy kolumny | Three columns
        hf.title | Tytuł i linia | Title and line
        word.pagenumber | Numer strony | Page number
        pagenumber.top | Góra strony | Top of page
        pagenumber.bottom | Dół strony | Bottom of page
        pagenumber.current | W tym miejscu | At the cursor
        word.pagenumber.from | Numeruj strony od… | Number pages from…
        word.pagenumber.dialog | Format numerów… | Number format…
        word.pagenumber.remove | Usuń numery stron | Remove page numbers
        word.textbox | Pole tekstowe | Text box
        word.date | Data i godzina | Date and time
        word.equation | Równanie | Equation
        word.symbol | Symbol | Symbol
        equation.new | Nowe równanie | New equation
        word.equation.tip | Wstawia nowe równanie. Strzałka: gotowe wzory. | Inserts a new equation. Arrow: ready-made ones.

        # layout
        word.group.page | Ustawienia strony | Page setup
        word.group.spacing | Akapit | Paragraph
        word.group.arrange | Rozmieszczanie | Arrange
        word.margins | Marginesy | Margins
        word.margins.dialog | Własne marginesy… | Custom margins…
        word.orientation | Orientacja | Orientation
        word.page.turn | Ta strona poziomo | Turn this page sideways
        word.blankpage.remove | Usuń pustą stronę | Remove the blank page
        word.paper | Rozmiar | Size
        word.paper.dialog | Inny rozmiar… | Other size…
        word.columns | Kolumny | Columns
        word.columns.dialog | Więcej kolumn… | More columns…
        word.breaks | Znaki podziału | Breaks
        word.breaks.pages | Podziały stron | Page breaks
        word.breaks.sections | Podziały sekcji | Section breaks
        word.break.page | Strona | Page
        word.break.column | Kolumna | Column
        word.break.section.next | Od następnej strony | Next page
        word.break.section.continuous | Na tej samej stronie | Continuous
        word.break.section.even | Od strony parzystej | Even page
        word.break.section.odd | Od strony nieparzystej | Odd page
        word.hyphenation | Dzielenie wyrazów | Hyphenation
        word.hyphenation.tip | Długie wyrazy dzielą się na końcu wiersza, więc tekst wypełnia go równiej. Działa po polsku i po angielsku. | Long words are divided at the end of a line, so the text fills it more evenly. Works for English and Polish.
        hyphenation.none | Brak | None
        hyphenation.auto | Automatyczne | Automatic
        word.hyphenation.paragraph | Nie dziel wyrazów w tym akapicie | Do not hyphenate this paragraph
        word.hyphenation.dialog | Opcje dzielenia… | Hyphenation options…
        word.page.dialog | Ustawienia strony… | Page setup…
        word.caption.indent | Wcięcie | Indent
        word.caption.spacing | Odstępy | Spacing
        word.indent.left | Z lewej | Left
        word.indent.right | Z prawej | Right
        word.space.before | Przed | Before
        word.space.after | Po | After
        word.object.position | Położenie | Position
        word.object.wrap | Zawijaj tekst | Wrap text
        word.object.align | Wyrównaj | Align
        word.object.anchor.move | Przenoś z tekstem | Move with text
        word.object.anchor.fixed | Trzymaj miejsce na stronie | Keep its place on the page
        word.object.front | Przesuń do przodu | Bring forward
        word.object.front.all | Przesuń na wierzch | Bring to front
        word.object.back | Przesuń do tyłu | Send backward
        word.object.back.all | Przesuń na spód | Send to back
        word.object.rotate | Obróć | Rotate
        word.object.rotate.right | Obróć w prawo o 90° | Rotate right 90°
        word.object.rotate.left | Obróć w lewo o 90° | Rotate left 90°
        word.object.flip.v | Odbij w pionie | Flip vertically
        word.object.flip.h | Odbij w poziomie | Flip horizontally

        # references
        word.group.toc | Spis treści | Table of contents
        word.group.footnotes | Przypisy | Footnotes
        word.group.captions | Podpisy | Captions
        word.toc | Spis treści | Table of contents
        toc.auto1 | Spis automatyczny | Automatic table
        toc.auto2 | Spis automatyczny z linią kropek | Automatic table with dots
        word.toc.dialog | Własny spis treści… | Custom table…
        word.toc.remove | Usuń spis treści | Remove table
        word.toc.level | Dodaj tekst | Add text
        word.toc.level.tip | Wybiera, na którym poziomie spisu pojawi się ten akapit. | Chooses the level this paragraph gets in the table of contents.
        toc.level.0 | Nie pokazuj w spisie | Not in the table
        toc.level.1 | Poziom 1 | Level 1
        toc.level.2 | Poziom 2 | Level 2
        toc.level.3 | Poziom 3 | Level 3
        word.toc.update | Aktualizuj spis | Update table
        word.footnote | Wstaw przypis dolny | Insert footnote
        word.endnote | Przypis końcowy | Insert endnote
        word.footnote.next | Następny przypis | Next footnote
        word.footnote.show | Pokaż przypisy | Show notes
        word.footnote.dialog | Opcje przypisów… | Note options…
        word.caption | Wstaw podpis | Insert caption
        word.caption.tip | Dodaje „Rysunek 1” z numerem, który sam się aktualizuje. | Adds “Figure 1” with a number that keeps itself up to date.
        word.tof | Spis ilustracji | Table of figures

        # review, view
        word.group.proofing | Sprawdzanie | Proofing
        word.spelling | Pisownia | Spelling
        word.language | Język | Language
        word.shortwords | Przenieś sieroty | Fix short words
        word.shortwords.tip | Krótkie słowa („i”, „w”, „z”) z końca wiersza przechodzą na początek następnego. | Short words ("a", "I", "to") at the end of a line move to the start of the next one.
        word.count | Statystyka wyrazów | Word count
        word.comment.delete | Usuń | Delete
        word.comment.delete.all | Usuń wszystkie komentarze | Delete all comments
        word.comment.prev | Poprzedni | Previous
        word.comment.next | Następny | Next
        word.comment.show | Pokaż komentarze | Show comments
        word.group.show | Pokazywanie | Show
        word.group.zoom | Powiększenie | Zoom
        word.group.paper | Kartka | Paper
        word.view.ruler | Linijka | Ruler
        word.view.marks | Znaki formatowania | Formatting marks
        word.view.navigation | Okienko nawigacji | Navigation pane
        word.zoom | Powiększ | Zoom
        word.zoom.100 | 100% | 100%
        word.zoom.page | Jedna strona | One page
        word.zoom.pages | Wiele stron | Multiple pages
        word.zoom.width | Szerokość strony | Page width
        word.view.light | Biała kartka | White paper
        word.view.dark | Ciemna kartka | Dark paper
        word.view.dark.tip | Tylko na ekranie; plik i wydruk się nie zmieniają. | On screen only; the file and prints stay as they are.

        # table
        word.group.table.options | Opcje stylu | Style options
        word.group.table.styles | Style tabeli | Table styles
        word.group.table.rows | Wiersze i kolumny | Rows and columns
        word.group.table.merge | Scalanie | Merge
        word.group.table.size | Rozmiar komórki | Cell size
        word.group.table.align | Wyrównanie | Alignment
        word.table.header | Wiersz nagłówka | Header row
        word.table.total | Wiersz sumy | Total row
        word.table.banded | Wiersze naprzemienne | Banded rows
        word.table.first | Pierwsza kolumna | First column
        word.table.last | Ostatnia kolumna | Last column
        word.table.bandedcols | Kolumny naprzemienne | Banded columns
        word.table.style | Style tabeli | Table styles
        word.table.style.clear | Wyczyść styl | Clear the style
        word.table.shading | Cieniowanie | Shading
        word.table.borders | Obramowanie | Borders
        word.table.delete | Usuń | Delete
        word.table.delete.cells | Usuń komórki… | Delete cells…
        word.table.delete.columns | Usuń kolumny | Delete columns
        word.table.delete.rows | Usuń wiersze | Delete rows
        word.table.delete.table | Usuń tabelę | Delete table
        word.table.row.above | Wstaw powyżej | Insert above
        word.table.row.below | Wstaw poniżej | Insert below
        word.table.col.left | Wstaw z lewej | Insert left
        word.table.col.right | Wstaw z prawej | Insert right
        word.table.merge | Scal komórki | Merge cells
        word.table.split | Podziel komórki | Split cells
        word.table.splittable | Podziel tabelę | Split table
        word.table.height | Wysokość | Height
        word.table.width | Szerokość | Width
        word.table.autofit | Autodopasowanie | AutoFit
        autofit.contents | Do zawartości | To the contents
        autofit.window | Do szerokości strony | To the page width
        autofit.fixed | Stała szerokość kolumn | Fixed column width
        word.table.distribute.rows | Rozłóż wiersze | Distribute rows
        word.table.distribute.cols | Rozłóż kolumny | Distribute columns
        word.table.header.repeat | Powtarzaj nagłówek | Repeat header
        word.table.header.repeat.tip | Pokazuje wiersz nagłówka na początku każdej strony, na którą przechodzi tabela. | Shows the header row at the top of every page the table runs onto.
        word.table.align.top.left | Góra, lewa | Top left
        word.table.align.top.center | Góra, środek | Top center
        word.table.align.top.right | Góra, prawa | Top right
        word.table.align.middle.left | Środek, lewa | Middle left
        word.table.align.middle.center | Środek | Center
        word.table.align.middle.right | Środek, prawa | Middle right
        word.table.align.bottom.left | Dół, lewa | Bottom left
        word.table.align.bottom.center | Dół, środek | Bottom center
        word.table.align.bottom.right | Dół, prawa | Bottom right

        # picture, shape, chart
        word.group.picture.adjust | Dopasowywanie | Adjust
        word.group.picture.layout | Układ w tekście | Place in the text
        word.group.object.look | Wygląd | Look
        word.group.object.size | Rozmiar | Size
        word.picture.edit | Edytuj obraz | Edit picture
        word.picture.edit.tip | Otwiera edytor obrazów: strzałki, tekst, rozmycie, kadrowanie. | Opens the picture editor: arrows, text, blur, crop.
        word.picture.replace | Zamień obraz | Replace picture
        word.picture.replace.tip | Wstawia inny obraz w to samo miejsce i w tym samym rozmiarze. | Puts another picture in the same place at the same size.
        word.picture.reset | Przywróć oryginał | Reset picture
        word.picture.crop | Przytnij | Crop
        word.picture.inline | W tekście | In the text
        word.picture.left | Z lewej | Left
        word.picture.center | Na środku | Center
        word.picture.right | Z prawej | Right
        word.picture.free | Swobodnie | Free
        word.picture.free.tip | Obraz można położyć w dowolnym miejscu strony. | The picture can lie anywhere on the page.
        word.object.alt | Tekst alternatywny | Alt text
        word.group.object.text | Tekst | Text
        word.object.text | Edytuj tekst | Edit text
        word.object.text.tip | Przenosi kursor do tekstu w kształcie. Klawisz Esc wraca do kształtu. | Puts the caret into the text of the shape. Esc goes back to the shape.
        word.object.text.direction | Kierunek tekstu | Text direction
        textdirection.horz | Poziomo | Horizontal
        textdirection.vert | Obrócony o 90° w prawo | Rotated 90° to the right
        textdirection.vert270 | Obrócony o 90° w lewo | Rotated 90° to the left
        word.object.text.align | Wyrównaj tekst | Align text
        textalign.t | Do góry | Top
        textalign.ctr | Do środka | Middle
        textalign.b | Do dołu | Bottom
        word.object.text.margins | Marginesy tekstu | Text margins
        word.object.text.fit | Dopasuj do tekstu | Resize to fit text
        word.object.text.fit.tip | Kształt jest zawsze tak wysoki jak jego tekst. | The shape is always as high as its text.
        word.object.fill | Wypełnienie | Fill
        word.object.outline | Kontur | Outline
        word.object.height | Wysokość | Height
        word.object.width | Szerokość | Width
        word.object.lock | Zachowaj proporcje | Keep proportions
        word.group.chart.data | Dane | Data
        word.group.chart.parts | Elementy | Elements
        word.chart.type | Typ wykresu | Chart type
        word.chart.data | Edytuj dane | Edit data
        word.chart.title | Tytuł | Title
        word.chart.legend | Legenda | Legend
        word.chart.labels | Etykiety danych | Data labels

        # equation
        word.group.equation.structures | Struktury | Structures
        word.group.equation.symbols | Symbole | Symbols
        word.group.equation.place | Równanie | Equation
        word.equation.fraction | Ułamek | Fraction
        word.equation.script | Indeks | Script
        word.equation.radical | Pierwiastek | Radical
        word.equation.integral | Całka | Integral
        word.equation.operator | Duży operator | Large operator
        word.equation.bracket | Nawias | Bracket
        word.equation.function | Funkcja | Function
        word.equation.accent | Akcent | Accent
        word.equation.limit | Granica | Limit
        word.equation.relation | Operator | Operator
        word.equation.matrix | Macierz | Matrix
        word.equation.symbols | Symbole | Symbols
        word.equation.display | W osobnym wierszu | On its own line
        word.equation.inline | W tekście | In the text
        word.equation.done | Gotowe | Done

        # header and footer
        word.group.hf.insert | Wstawianie | Insert
        word.group.hf.go | Nawigacja | Navigation
        word.group.hf.options | Opcje | Options
        word.group.hf.position | Położenie | Position
        word.group.hf.close | Zamykanie | Close
        word.field | Pole | Field
        word.field.tip | Tekst, który sam się aktualizuje: tytuł, autor, liczba stron. | Text that keeps itself up to date: title, author, page count.
        word.hf.header | Do nagłówka | Go to header
        word.hf.footer | Do stopki | Go to footer
        word.hf.prev | Poprzednia sekcja | Previous section
        word.hf.next | Następna sekcja | Next section
        word.hf.linked | Połącz z poprzednią | Link to previous
        word.hf.linked.tip | Ta sekcja używa nagłówka i stopki poprzedniej. | This section uses the header and footer of the one before.
        word.hf.first | Inna pierwsza strona | Different first page
        word.hf.oddeven | Inne nieparzyste i parzyste | Different odd and even
        word.hf.body | Pokaż tekst dokumentu | Show document text
        word.hf.top | Od góry | From top
        word.hf.bottom | Od dołu | From bottom
        word.hf.close | Zamknij nagłówek i stopkę | Close header and footer
        """;
}
