namespace BetterNotepad.Office.Wpf.Ribbon;

public static partial class RibbonTexts
{
    private const string Sheet = """
        sheet.undo | Cofnij | Undo
        sheet.redo | Ponów | Redo
        sheet.tab.home | Narzędzia główne | Home
        sheet.tab.insert | Wstawianie | Insert
        sheet.tab.layout | Układ strony | Page layout
        sheet.tab.formulas | Formuły | Formulas
        sheet.tab.data | Dane | Data
        sheet.tab.review | Recenzja | Review
        sheet.tab.view | Widok | View
        sheet.tab.table | Tabela | Table
        sheet.tab.chart | Wykres | Chart
        sheet.tab.shape | Format kształtu | Shape Format
        sheet.tab.picture | Obraz | Picture

        # home
        sheet.group.clipboard | Schowek | Clipboard
        sheet.group.font | Czcionka | Font
        sheet.group.alignment | Wyrównanie | Alignment
        sheet.group.number | Liczba | Number
        sheet.group.styles | Style | Styles
        sheet.group.cells | Komórki | Cells
        sheet.group.editing | Edytowanie | Editing
        sheet.paste | Wklej | Paste
        sheet.paste.tip | Wkleja zawartość schowka. Strzałka: same wartości, formuły lub formaty. | Pastes the clipboard. Arrow: only values, formulas or formats.
        sheet.paste.values | Tylko wartości | Values only
        sheet.paste.formulas | Tylko formuły | Formulas only
        sheet.paste.formats | Tylko formatowanie | Formatting only
        sheet.paste.transpose | Zamień wiersze z kolumnami | Swap rows and columns
        sheet.paste.dialog | Wklej specjalnie… | Paste special…
        sheet.cut | Wytnij | Cut
        sheet.copy | Kopiuj | Copy
        sheet.painter | Malarz formatów | Format painter
        sheet.painter.tip | Przenosi wygląd komórek na inne. Dwukrotne kliknięcie: wiele razy, aż do Esc. | Carries the look of cells to others. Double-click: as often as you like, until Esc.
        sheet.font | Czcionka | Font
        sheet.font.size | Rozmiar czcionki | Font size
        sheet.font.grow | Zwiększ czcionkę | Larger text
        sheet.font.shrink | Zmniejsz czcionkę | Smaller text
        sheet.bold | Pogrubienie | Bold
        sheet.italic | Kursywa | Italic
        sheet.underline | Podkreślenie | Underline
        sheet.strike | Przekreślenie | Strikethrough
        sheet.borders | Obramowanie | Borders
        sheet.fill | Kolor wypełnienia | Fill color
        sheet.font.color | Kolor czcionki | Font color
        sheet.format.font | Format czcionki… | Font format…
        sheet.format.align | Format wyrównania… | Alignment format…
        sheet.format.number | Więcej formatów liczb… | More number formats…
        sheet.format.border | Więcej obramowań… | More borders…
        sheet.format.cells | Formatuj komórki… | Format cells…
        sheet.valign.top | Do góry | Top
        sheet.valign.middle | Do środka w pionie | Middle
        sheet.valign.bottom | Do dołu | Bottom
        sheet.align.left | Do lewej | Align left
        sheet.align.center | Do środka | Center
        sheet.align.right | Do prawej | Align right
        sheet.rotate | Kierunek tekstu | Text direction
        rotation.up45 | Pod kątem w górę | Angled up
        rotation.down45 | Pod kątem w dół | Angled down
        rotation.stacked | Litery jedna pod drugą | Stacked letters
        rotation.up90 | Obrócony w górę | Rotated up
        rotation.down90 | Obrócony w dół | Rotated down
        rotation.none | Poziomo | Horizontal
        sheet.wrap | Zawijaj tekst | Wrap text
        sheet.outdent | Zmniejsz wcięcie | Decrease indent
        sheet.indent | Zwiększ wcięcie | Increase indent
        sheet.merge | Scal i wyśrodkuj | Merge and center
        sheet.merge.across | Scal w wierszach | Merge across
        sheet.merge.cells | Scal komórki | Merge cells
        sheet.unmerge | Rozdziel komórki | Unmerge cells
        sheet.unmergefill | Rozłącz i wypełnij | Unmerge and fill
        sheet.centeracross | Wyśrodkuj tytuł bez scalania | Center a title without merging
        sheet.numfmt | Format liczb | Number format
        sheet.numfmt.currency | Format walutowy | Currency format
        sheet.numfmt.percent | Format procentowy | Percent format
        sheet.numfmt.thousands | Separator tysięcy | Thousands separator
        sheet.decimals.more | Więcej miejsc dziesiętnych | More decimals
        sheet.decimals.less | Mniej miejsc dziesiętnych | Fewer decimals
        numfmt.general | Ogólny | General
        numfmt.number | Liczbowy | Number
        numfmt.currency | Walutowy | Currency
        numfmt.accounting | Księgowy | Accounting
        numfmt.date | Data krótka | Short date
        numfmt.longdate | Data długa | Long date
        numfmt.time | Czas | Time
        numfmt.percent | Procentowy | Percent
        numfmt.fraction | Ułamkowy | Fraction
        numfmt.scientific | Naukowy | Scientific
        numfmt.text | Tekstowy | Text
        currency.pln | Złoty (zł) | Polish zloty (zł)
        currency.eur | Euro (€) | Euro (€)
        currency.usd | Dolar (USD) | US dollar ($)
        currency.gbp | Funt (£) | Pound (£)
        currency.chf | Frank (CHF) | Swiss franc (CHF)
        sheet.cf | Formatowanie warunkowe | Conditional formatting
        sheet.cf.tip | Koloruje komórki zależnie od ich wartości. | Colors cells depending on their values.
        cf.highlight | Wyróżnianie komórek | Highlight cells
        cf.top | Pierwsze i ostatnie | Top and bottom
        cf.bars | Paski danych | Data bars
        cf.scales | Skale kolorów | Color scales
        cf.icons | Zestawy ikon | Icon sets
        cf.clear | Wyczyść reguły | Clear rules
        sheet.cf.greater | Większe niż… | Greater than…
        sheet.cf.less | Mniejsze niż… | Less than…
        sheet.cf.between | Między… | Between…
        sheet.cf.equal | Równe… | Equal to…
        sheet.cf.text | Zawiera tekst… | Text that contains…
        sheet.cf.date | Data występująca… | A date occurring…
        sheet.cf.duplicates | Powtarzające się wartości… | Duplicate values…
        sheet.cf.top10 | 10 największych… | Top 10 items…
        sheet.cf.top10percent | Pierwsze 10%… | Top 10%…
        sheet.cf.bottom10 | 10 najmniejszych… | Bottom 10 items…
        sheet.cf.bottom10percent | Ostatnie 10%… | Bottom 10%…
        sheet.cf.above | Powyżej średniej… | Above average…
        sheet.cf.below | Poniżej średniej… | Below average…
        cf.bar.blue | Niebieski | Blue
        cf.bar.green | Zielony | Green
        cf.bar.red | Czerwony | Red
        cf.bar.orange | Pomarańczowy | Orange
        cf.bar.lightblue | Jasnoniebieski | Light blue
        cf.bar.purple | Fioletowy | Purple
        cf.scale.green-yellow-red | Zielony – żółty – czerwony | Green – yellow – red
        cf.scale.red-yellow-green | Czerwony – żółty – zielony | Red – yellow – green
        cf.scale.green-white-red | Zielony – biały – czerwony | Green – white – red
        cf.scale.red-white-green | Czerwony – biały – zielony | Red – white – green
        cf.scale.blue-white-red | Niebieski – biały – czerwony | Blue – white – red
        cf.scale.red-white-blue | Czerwony – biały – niebieski | Red – white – blue
        cf.scale.white-red | Biały – czerwony | White – red
        cf.scale.red-white | Czerwony – biały | Red – white
        cf.scale.green-white | Zielony – biały | Green – white
        cf.scale.white-green | Biały – zielony | White – green
        cf.scale.green-yellow | Zielony – żółty | Green – yellow
        cf.scale.yellow-green | Żółty – zielony | Yellow – green
        cf.icon.3Arrows | 3 strzałki | 3 arrows
        cf.icon.3TrafficLights1 | 3 światła | 3 traffic lights
        cf.icon.3Symbols | 3 symbole | 3 symbols
        cf.icon.3Flags | 3 flagi | 3 flags
        cf.icon.3Signs | 3 znaki | 3 signs
        cf.icon.4Arrows | 4 strzałki | 4 arrows
        cf.icon.4Rating | 4 klasyfikacje | 4 ratings
        cf.icon.5Arrows | 5 strzałek | 5 arrows
        cf.icon.5Quarters | 5 ćwiartek | 5 quarters
        sheet.cf.new | Nowa reguła… | New rule…
        sheet.cf.clear.selection | Z zaznaczonych komórek | From the selected cells
        sheet.cf.clear.sheet | Z całego arkusza | From the whole sheet
        sheet.cf.manage | Zarządzaj regułami… | Manage rules…
        sheet.table.format | Formatuj jako tabelę | Format as table
        sheet.styles | Style komórki | Cell styles
        sheet.style.new | Nowy styl komórki… | New cell style…
        sheet.cells.insert | Wstaw | Insert
        sheet.rows.insert | Wstaw wiersze | Insert rows
        sheet.columns.insert | Wstaw kolumny | Insert columns
        sheet.sheet.insert | Wstaw arkusz | Insert sheet
        sheet.cells.delete | Usuń | Delete
        sheet.rows.delete | Usuń wiersze | Delete rows
        sheet.columns.delete | Usuń kolumny | Delete columns
        sheet.sheet.delete | Usuń arkusz | Delete sheet
        sheet.cells.format | Formatuj | Format
        sheet.format.size | Rozmiar komórki | Cell size
        sheet.format.visibility | Widoczność | Visibility
        sheet.format.sheets | Arkusz | Sheet
        sheet.row.height | Wysokość wiersza… | Row height…
        sheet.row.autofit | Autodopasowanie wysokości | AutoFit row height
        sheet.column.width | Szerokość kolumny… | Column width…
        sheet.column.autofit | Autodopasowanie szerokości | AutoFit column width
        sheet.hide | Ukryj i odkryj | Hide and unhide
        sheet.rows.hide | Ukryj wiersze | Hide rows
        sheet.columns.hide | Ukryj kolumny | Hide columns
        sheet.sheet.hide | Ukryj arkusz | Hide sheet
        sheet.rows.unhide | Odkryj wiersze | Unhide rows
        sheet.columns.unhide | Odkryj kolumny | Unhide columns
        sheet.sheet.unhide | Odkryj arkusz… | Unhide sheet…
        sheet.sheet.rename | Zmień nazwę arkusza | Rename sheet
        sheet.sheet.move | Przenieś lub kopiuj arkusz… | Move or copy sheet…
        sheet.sheet.color | Kolor karty | Tab color
        sheet.sum | Autosumowanie | AutoSum
        sheet.sum.tip | Dodaje liczby powyżej lub obok. Strzałka: średnia, liczba, maksimum, minimum. | Adds up the numbers above or beside. Arrow: average, count, maximum, minimum.
        sum.sum | Suma | Sum
        sum.average | Średnia | Average
        sum.count | Liczba wartości | Count numbers
        sum.max | Maksimum | Maximum
        sum.min | Minimum | Minimum
        sheet.fillrange | Wypełnij | Fill
        sheet.fill.down | W dół | Down
        sheet.fill.right | W prawo | Right
        sheet.fill.up | W górę | Up
        sheet.fill.left | W lewo | Left
        sheet.fill.series | Seria danych… | Series…
        sheet.fill.flash | Wypełnianie błyskawiczne | Flash fill
        sheet.fill.flash.tip | Wpisz obok danych jeden lub dwa przykłady, resztę kolumny program uzupełni tak samo. | Write one or two examples beside your data, the rest of the column is made the same way.
        sheet.clear | Wyczyść | Clear
        sheet.clear.all | Wszystko | Everything
        sheet.clear.formats | Formaty | Formats
        sheet.clear.contents | Zawartość | Contents
        sheet.clear.comments | Komentarze | Comments
        sheet.clear.links | Linki | Links
        sheet.sortfilter | Sortuj i filtruj | Sort and filter
        sheet.sort.asc | Sortuj rosnąco | Sort ascending
        sheet.sort.desc | Sortuj malejąco | Sort descending
        sheet.sort.dialog | Sortuj… | Sort…
        sheet.filter | Filtruj | Filter
        sheet.filter.clear | Wyczyść filtr | Clear filter
        sheet.filter.again | Zastosuj ponownie | Reapply
        sheet.findselect | Znajdź i zaznacz | Find and select
        sheet.find | Znajdź… | Find…
        sheet.replace | Zamień… | Replace…
        sheet.goto | Przejdź do… | Go to…
        sheet.select.formulas | Formuły | Formulas
        sheet.select.comments | Komentarze | Comments
        sheet.select.constants | Stałe | Constants
        sheet.select.blanks | Puste komórki | Blank cells

        tablestyle.light | Jasny | Light
        tablestyle.medium | Średni | Medium
        tablestyle.dark | Ciemny | Dark
        tablestyle.heading.light | Jasne | Light
        tablestyle.heading.medium | Średnie | Medium
        tablestyle.heading.dark | Ciemne | Dark
        cellstyle.heading.good | Dobre, złe i neutralne | Good, bad and neutral
        cellstyle.heading.data | Dane i model | Data and model
        cellstyle.heading.titles | Tytuły i nagłówki | Titles and headings
        cellstyle.heading.themed | Kolory motywu | Theme colors
        cellstyle.heading.numbers | Format liczb | Number format
        cellstyle.normal | Normalny | Normal
        cellstyle.bad | Zły | Bad
        cellstyle.good | Dobry | Good
        cellstyle.neutral | Neutralny | Neutral
        cellstyle.calculation | Obliczenia | Calculation
        cellstyle.check | Sprawdzana | Check cell
        cellstyle.explanatory | Objaśnienie | Explanatory
        cellstyle.input | Dane wejściowe | Input
        cellstyle.linked | Połączona | Linked cell
        cellstyle.note | Uwaga | Note
        cellstyle.output | Dane wyjściowe | Output
        cellstyle.warning | Ostrzeżenie | Warning
        cellstyle.heading1 | Nagłówek 1 | Heading 1
        cellstyle.heading2 | Nagłówek 2 | Heading 2
        cellstyle.heading3 | Nagłówek 3 | Heading 3
        cellstyle.heading4 | Nagłówek 4 | Heading 4
        cellstyle.title | Tytuł | Title
        cellstyle.total | Suma | Total
        cellstyle.comma | Dziesiętny | Comma
        cellstyle.comma0 | Dziesiętny [0] | Comma [0]
        cellstyle.currency | Walutowy | Currency
        cellstyle.currency0 | Walutowy [0] | Currency [0]
        cellstyle.percent | Procentowy | Percent

        # insert
        sheet.group.tables | Tabele | Tables
        sheet.group.illustrations | Ilustracje | Illustrations
        sheet.group.charts | Wykresy | Charts
        sheet.group.links | Linki | Links
        sheet.group.comments | Komentarze | Comments
        sheet.group.symbols | Symbole | Symbols
        sheet.table | Tabela | Table
        sheet.table.tip | Zamienia zakres w tabelę z nagłówkiem, filtrami i stylem. | Turns the range into a table with a header, filters and a style.
        sheet.picture | Obraz | Picture
        sheet.picture.paste | Obraz ze schowka | Picture from the clipboard
        sheet.shape | Kształty | Shapes
        sheet.textbox | Pole tekstowe | Text box
        sheet.chart.column | Kolumnowy | Column
        sheet.chart.line | Liniowy | Line
        sheet.chart.pie | Kołowy | Pie
        sheet.chart.bar | Słupkowy | Bar
        sheet.chart.area | Warstwowy | Area
        sheet.chart.scatter | Punktowy | Scatter
        chart.column.clustered | Grupowany | Clustered
        chart.column.stacked | Skumulowany | Stacked
        chart.column.percent | Do 100% | 100% stacked
        chart.bar.clustered | Grupowany | Clustered
        chart.bar.stacked | Skumulowany | Stacked
        chart.bar.percent | Do 100% | 100% stacked
        chart.line.plain | Liniowy | Line
        chart.line.markers | Ze znacznikami | With markers
        chart.line.stacked | Skumulowany | Stacked
        chart.pie.plain | Kołowy | Pie
        chart.pie.doughnut | Pierścieniowy | Doughnut
        chart.area.plain | Warstwowy | Area
        chart.area.stacked | Skumulowany | Stacked
        chart.area.percent | Do 100% | 100% stacked
        chart.scatter.plain | Punkty | Points
        chart.scatter.lines | Z liniami | With lines
        chart.scatter.smooth | Wygładzony | Smooth
        sheet.link | Link | Link
        sheet.comment.new | Nowy komentarz | New comment
        sheet.symbol | Symbol | Symbol

        # page layout
        sheet.group.page | Ustawienia strony | Page setup
        sheet.group.scale | Dopasowanie do stron | Scale to fit
        sheet.group.options | Opcje arkusza | Sheet options
        sheet.group.arrange | Rozmieszczanie | Arrange
        sheet.margins | Marginesy | Margins
        sheet.margins.dialog | Własne marginesy… | Custom margins…
        sheet.orientation | Orientacja | Orientation
        sheet.paper | Rozmiar | Size
        sheet.paper.dialog | Inny rozmiar… | Other size…
        sheet.printarea | Obszar wydruku | Print area
        sheet.printarea.set | Ustaw z zaznaczenia | Set from the selection
        sheet.printarea.clear | Wyczyść obszar wydruku | Clear print area
        sheet.breaks | Podziały stron | Breaks
        sheet.break.insert | Wstaw podział strony | Insert page break
        sheet.break.remove | Usuń podział strony | Remove page break
        sheet.break.reset | Usuń wszystkie podziały | Remove all breaks
        sheet.printtitles | Tytuły wydruku | Print titles
        sheet.printtitles.tip | Wiersze i kolumny powtarzane na każdej drukowanej stronie. | Rows and columns repeated on every printed page.
        sheet.headerfooter | Nagłówek i stopka | Header and footer
        sheet.page.dialog | Ustawienia strony… | Page setup…
        sheet.scale.width | Szerokość | Width
        sheet.scale.height | Wysokość | Height
        sheet.scale | Skala | Scale
        scale.auto | Automatyczna | Automatic
        scale.1 | 1 strona | 1 page
        scale.2 | 2 strony | 2 pages
        scale.3 | 3 strony | 3 pages
        scale.4 | 4 strony | 4 pages
        scale.5 | 5 stron | 5 pages
        sheet.grid.show | Linie siatki | Gridlines
        sheet.grid.print | Drukuj siatkę | Print gridlines
        sheet.headings.show | Nagłówki | Headings
        sheet.headings.print | Drukuj nagłówki | Print headings

        # objects
        sheet.object.front | Przesuń do przodu | Bring forward
        sheet.object.front.all | Przesuń na wierzch | Bring to front
        sheet.object.back | Przesuń do tyłu | Send backward
        sheet.object.back.all | Przesuń na spód | Send to back
        sheet.object.rotate | Obróć | Rotate
        sheet.object.rotate.right | Obróć w prawo o 90° | Rotate right 90°
        sheet.object.rotate.left | Obróć w lewo o 90° | Rotate left 90°
        sheet.object.flip.v | Odbij w pionie | Flip vertically
        sheet.object.flip.h | Odbij w poziomie | Flip horizontally
        sheet.object.align | Wyrównaj | Align
        sheet.object.fill | Wypełnienie | Fill
        sheet.object.outline | Kontur | Outline
        sheet.object.height | Wysokość | Height
        sheet.object.width | Szerokość | Width
        sheet.object.text | Edytuj tekst | Edit text
        sheet.object.text.tip | Pisz w polu tekstowym lub kształcie. Wystarczy też kliknąć tekst, nacisnąć F2 albo zacząć pisać. | Write in the text box or shape. A click on the text, F2 or just typing does the same.
        sheet.object.lock | Zachowaj proporcje | Keep proportions
        sheet.object.alt | Tekst alternatywny | Alt text

        # formulas
        sheet.group.functions | Biblioteka funkcji | Function library
        sheet.group.names | Nazwy | Names
        sheet.group.audit | Sprawdzanie formuł | Formula checking
        sheet.group.calculation | Obliczanie | Calculation
        sheet.fn.insert | Wstaw funkcję | Insert function
        sheet.fn.recent | Ostatnio używane | Recently used
        sheet.fn.financial | Finansowe | Financial
        sheet.fn.logical | Logiczne | Logical
        sheet.fn.text | Tekstowe | Text
        sheet.fn.date | Data i godzina | Date and time
        sheet.fn.lookup | Wyszukiwania | Lookup
        sheet.fn.math | Matematyczne | Math
        sheet.fn.more | Więcej funkcji | More functions
        sheet.fn.statistical | Statystyczne | Statistical
        sheet.fn.engineering | Inżynierskie | Engineering
        sheet.fn.information | Informacyjne | Information
        sheet.fn.database | Bazy danych | Database
        sheet.names | Menedżer nazw | Name manager
        sheet.name.define | Definiuj nazwę | Define name
        sheet.name.use | Użyj w formule | Use in formula
        sheet.name.create | Utwórz z zaznaczenia | Create from selection
        sheet.formulas.show | Pokaż formuły | Show formulas
        sheet.formulas.show.tip | Pokazuje w komórkach formuły zamiast wyników. | Shows formulas in the cells instead of their results.
        sheet.errors.next | Następny błąd | Next error
        sheet.errors.explain | Wyjaśnij błąd | Explain error
        sheet.calc.mode | Opcje obliczania | Calculation options
        calc.auto | Automatycznie | Automatic
        calc.manual | Ręcznie | Manual
        sheet.calc.now | Oblicz teraz | Calculate now
        sheet.calc.sheet | Oblicz arkusz | Calculate sheet

        # data
        sheet.group.sort | Sortowanie i filtrowanie | Sort and filter
        sheet.group.tools | Narzędzia danych | Data tools
        sheet.group.outline | Konspekt | Outline
        sheet.numbers.convert | Zamień na liczby | Convert to numbers
        sheet.numbers.convert.tip | Liczby zapisane jako tekst (z kropką, przecinkiem, spacjami, walutą) stają się zwykłymi liczbami. | Numbers stored as text (with dots, commas, spaces, a currency) become ordinary numbers.
        sheet.textcolumns | Tekst jako kolumny | Text to columns
        sheet.textcolumns.tip | Rozdziela tekst z jednej kolumny na kilka. | Splits the text of one column into several.
        sheet.duplicates | Usuń duplikaty | Remove duplicates
        sheet.validation | Poprawność danych | Data validation
        sheet.validation.tip | Określa, co wolno wpisać do komórki, np. wybór z listy. | Decides what may be entered in a cell, such as a choice from a list.
        sheet.validation.circle | Zakreśl błędne dane | Circle invalid data
        sheet.validation.clear | Usuń zakreślenia | Clear circles
        sheet.whatif | Analiza warunkowa | What-if analysis
        sheet.whatif.tip | Sprawdza, co wyjdzie z formuł przy innych liczbach. | Tries what formulas give with other numbers.
        sheet.goalseek | Szukaj wyniku… | Goal seek…
        sheet.goalseek.tip | Znajduje liczbę, przy której formuła da potrzebny wynik. | Finds the number that makes a formula give the result you need.
        sheet.group.rows | Grupuj | Group
        sheet.group.auto | Autokonspekt | Auto outline
        sheet.ungroup.rows | Rozgrupuj | Ungroup
        sheet.ungroup.all | Wyczyść konspekt | Clear outline
        sheet.subtotal | Suma częściowa | Subtotal
        sheet.detail.show | Pokaż szczegóły | Show detail
        sheet.detail.hide | Ukryj szczegóły | Hide detail

        # review, view
        sheet.group.proofing | Sprawdzanie | Proofing
        sheet.spelling | Pisownia | Spelling
        sheet.stats | Statystyka skoroszytu | Workbook statistics
        sheet.comment.delete | Usuń | Delete
        sheet.comment.prev | Poprzedni | Previous
        sheet.comment.next | Następny | Next
        sheet.comment.show | Pokaż komentarze | Show comments
        sheet.group.protect | Ochrona | Protect
        sheet.protect.book | Chroń skoroszyt | Protect workbook
        sheet.protect.book.tip | Arkuszy nie da się wtedy dodawać, usuwać, przenosić, ukrywać ani zmieniać ich nazw. | Sheets cannot be added, deleted, moved, hidden or renamed then.
        sheet.protect | Chroń arkusz | Protect sheet
        sheet.protect.tip | Zablokowanych komórek nie da się wtedy zmienić. Które są zablokowane, mówi „Formatuj komórki”, Ochrona. | Locked cells cannot be changed then. Which are locked is set under Format cells, Protection.
        sheet.group.show | Pokazywanie | Show
        sheet.group.zoom | Powiększenie | Zoom
        sheet.group.window | Okno | Window
        sheet.group.paper | Arkusz | Sheet
        sheet.formulabar.show | Pasek formuły | Formula bar
        sheet.zoom | Powiększ | Zoom
        sheet.zoom.100 | 100% | 100%
        sheet.zoom.selection | Powiększ zaznaczenie | Zoom to selection
        sheet.freeze | Zablokuj okienka | Freeze panes
        sheet.freeze.tip | Wybrane wiersze i kolumny zostają widoczne przy przewijaniu. | Chosen rows and columns stay visible while scrolling.
        sheet.freeze.header | Zablokuj nagłówek | Freeze the header
        sheet.freeze.panes | Zablokuj do zaznaczonej komórki | Freeze up to the selected cell
        sheet.freeze.row | Zablokuj górny wiersz | Freeze top row
        sheet.freeze.column | Zablokuj pierwszą kolumnę | Freeze first column
        sheet.unfreeze | Odblokuj okienka | Unfreeze panes
        sheet.view.light | Jasny arkusz | Light sheet
        sheet.view.dark | Ciemny arkusz | Dark sheet
        sheet.view.dark.tip | Tylko na ekranie; plik i wydruk się nie zmieniają. | On screen only; the file and prints stay as they are.

        # table, chart, picture
        sheet.group.table.name | Właściwości | Properties
        sheet.group.table.tools | Narzędzia | Tools
        sheet.group.table.options | Opcje stylu | Style options
        sheet.group.table.styles | Style tabeli | Table styles
        sheet.table.name | Nazwa tabeli | Table name
        sheet.table.resize | Zmień zakres | Resize table
        sheet.table.convert | Zamień na zakres | Convert to range
        sheet.table.header | Wiersz nagłówka | Header row
        sheet.table.total | Wiersz sumy | Total row
        sheet.table.banded | Wiersze naprzemienne | Banded rows
        sheet.table.first | Pierwsza kolumna | First column
        sheet.table.last | Ostatnia kolumna | Last column
        sheet.table.bandedcols | Kolumny naprzemienne | Banded columns
        sheet.table.filter | Przyciski filtru | Filter buttons
        sheet.table.style | Style tabeli | Table styles
        sheet.table.style.clear | Wyczyść styl | Clear the style
        sheet.group.chart.type | Typ | Type
        sheet.group.chart.data | Dane | Data
        sheet.group.chart.parts | Elementy wykresu | Chart elements
        sheet.chart.type | Typ wykresu | Chart type
        sheet.chart.switch | Przełącz wiersz/kolumnę | Switch row/column
        sheet.chart.data | Zaznacz dane | Select data
        sheet.chart.title | Tytuł wykresu | Chart title
        chart.title.none | Brak | None
        chart.title.above | Nad wykresem | Above the chart
        chart.title.overlay | Na wykresie | Over the chart
        sheet.chart.legend | Legenda | Legend
        chart.legend.none | Brak | None
        sheet.chart.labels | Etykiety danych | Data labels
        sheet.chart.grid | Linie siatki | Gridlines
        sheet.chart.axes | Osie | Axes
        sheet.group.object.look | Wygląd | Look
        sheet.group.object.size | Rozmiar | Size
        sheet.group.picture.adjust | Dopasowywanie | Adjust
        sheet.picture.edit | Edytuj obraz | Edit picture
        sheet.picture.edit.tip | Otwiera edytor obrazów: strzałki, tekst, rozmycie, kadrowanie. | Opens the picture editor: arrows, text, blur, crop.
        sheet.picture.replace | Zamień obraz | Replace picture
        sheet.picture.reset | Przywróć oryginał | Reset picture
        sheet.picture.crop | Przytnij | Crop
        """;
}
