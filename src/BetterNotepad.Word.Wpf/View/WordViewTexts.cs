namespace BetterNotepad.Word.Wpf.View;

/// <summary>All texts of the page view in Polish and English; the app adds them to its resources under these keys.</summary>
public static class WordViewTexts
{
    public const string Prefix = "wordview.";

    private static Dictionary<string, (string Pl, string En)>? _all;

    /// <summary>Key with prefix → texts.</summary>
    public static IReadOnlyDictionary<string, (string Pl, string En)> All => _all ??= Make().ToDictionary(static t => Prefix + t.Key, static t => t.Value, StringComparer.Ordinal);

    private static Dictionary<string, (string Pl, string En)> Make() => new()
    {
        ["name"] = ("Dokument", "Document"), ["ok"] = ("OK", "OK"), ["cancel"] = ("Anuluj", "Cancel"), ["close"] = ("Zamknij", "Close"), ["readonly"] = ("Dokument jest zablokowany — odblokuj go, żeby edytować.", "The document is locked. Unlock it to edit."),
        ["error.empty"] = ("To pole nie może być puste.", "This field cannot be empty."),

        // the bar of a picture
        ["bar.inline"] = ("W tekście, jak litera", "In the text, like a letter"), ["bar.left"] = ("Z lewej, tekst obok", "On the left, text beside it"), ["bar.center"] = ("Na środku, w osobnym wierszu", "Centered on its own line"), ["bar.right"] = ("Z prawej, tekst obok", "On the right, text beside it"),
        ["bar.free"] = ("Swobodnie, przed tekstem", "Free, in front of the text"), ["bar.behind"] = ("Swobodnie, za tekstem", "Free, behind the text"), ["bar.size"] = ("Rozmiar", "Size"), ["bar.crop"] = ("Przytnij", "Crop"), ["bar.caption"] = ("Dodaj podpis", "Add a caption"),
        ["bar.replace"] = ("Zamień obraz (zostaje rozmiar i miejsce)", "Replace the picture (size and place stay)"), ["bar.edit"] = ("Edytuj obraz", "Edit the picture"), ["bar.data"] = ("Edytuj dane", "Edit data"), ["bar.more"] = ("Więcej", "More"),
        ["size.heading"] = ("Szerokość tekstu", "Width of the text"), ["size.25"] = ("25 %", "25%"), ["size.50"] = ("50 %", "50%"), ["size.75"] = ("75 %", "75%"), ["size.100"] = ("100 %", "100%"), ["size.own"] = ("Własny rozmiar…", "Own size…"), ["word.object.size.dialog"] = ("Rozmiar…", "Size…"),
        ["size.title"] = ("Rozmiar", "Size"), ["size.width"] = ("Szerokość", "Width"), ["size.height"] = ("Wysokość", "Height"), ["size.keep"] = ("Zachowaj proporcje", "Keep proportions"), ["word.object.order"] = ("Kolejność", "Order"),
        ["alt.title"] = ("Tekst alternatywny", "Alt text"), ["alt.text"] = ("Opis", "Description"), ["alt.note"] = ("Opisuje obraz osobom, które go nie widzą.", "Describes the picture to people who cannot see it."),
        ["textmargins.title"] = ("Marginesy tekstu w kształcie", "Text margins in the shape"), ["textmargins.left"] = ("Z lewej", "Left"), ["textmargins.right"] = ("Z prawej", "Right"), ["textmargins.top"] = ("U góry", "Top"), ["textmargins.bottom"] = ("U dołu", "Bottom"),
        ["picture.bad"] = ("Tego pliku nie da się wstawić jako obrazu.", "This file cannot be inserted as a picture."), ["picture.none"] = ("W schowku nie ma obrazu.", "There is no picture on the clipboard."), ["picture.noCrop"] = ("Tego rodzaju obrazu nie da się przyciąć.", "This kind of picture cannot be cropped."),
        ["caption.figure"] = ("Rysunek", "Figure"), ["caption.table"] = ("Tabela", "Table"), ["shape.name"] = ("Kształt", "Shape"), ["shape.box"] = ("Pole tekstowe", "Text box"),

        // clipboard
        ["paste.keep"] = ("Zachowaj wygląd", "Keep the look"), ["paste.match"] = ("Dopasuj do otoczenia", "Match the surroundings"), ["paste.text"] = ("Tylko tekst", "Text only"), ["paste.failed"] = ("Nie udało się wkleić zawartości schowka.", "The clipboard could not be pasted."),
        ["paste.missing.1"] = ("Pominięto {0} obraz, który jest tylko w internecie.", "{0} picture that is only on the web was left out."), ["paste.missing.2"] = ("Pominięto {0} obrazy, które są tylko w internecie.", "{0} pictures that are only on the web were left out."),
        ["paste.missing.5"] = ("Pominięto {0} obrazów, które są tylko w internecie.", "{0} pictures that are only on the web were left out."),

        // find, navigation
        ["find.placeholder"] = ("Znajdź", "Find"), ["find.with"] = ("Zamień na", "Replace with"), ["find.case"] = ("Uwzględniaj wielkość liter", "Match case"), ["find.word"] = ("Całe wyrazy", "Whole words"), ["find.regex"] = ("Wyrażenie regularne", "Regular expression"),
        ["find.next"] = ("Następny", "Next"), ["find.previous"] = ("Poprzedni", "Previous"), ["find.replace"] = ("Zamień", "Replace"), ["find.replaceAll"] = ("Zamień wszystko", "Replace all"), ["find.none"] = ("Brak wyników", "No results"), ["find.bad"] = ("Błąd wyrażenia", "Bad expression"),
        ["find.results.1"] = ("{0} wynik", "{0} result"), ["find.results.2"] = ("{0} wyniki", "{0} results"), ["find.results.5"] = ("{0} wyników", "{0} results"),
        ["find.replaced.1"] = ("Zamieniono {0} wystąpienie.", "Replaced {0} occurrence."), ["find.replaced.2"] = ("Zamieniono {0} wystąpienia.", "Replaced {0} occurrences."), ["find.replaced.5"] = ("Zamieniono {0} wystąpień.", "Replaced {0} occurrences."),
        ["navigation"] = ("Nagłówki", "Headings"), ["navigation.empty"] = ("Tu pojawią się nagłówki dokumentu. Nadaj akapitowi styl Nagłówek 1, żeby go zobaczyć.", "The headings of the document show here. Give a paragraph the style Heading 1 to see it."), ["page.tip"] = ("Strona {0} z {1}", "Page {0} of {1}"),
        ["goto.title"] = ("Przejdź do strony", "Go to page"), ["goto.page"] = ("Strona", "Page"), ["goto.note"] = ("Dokument ma stron: {0}.", "Pages in the document: {0}."), ["goto.go"] = ("Przejdź", "Go"),

        // comments
        ["comment.add"] = ("Dodaj", "Add"), ["comment.write"] = ("Napisz komentarz", "Write a comment"), ["comment.reply"] = ("Odpowiedz", "Reply"), ["comment.edit"] = ("Kliknij dwukrotnie, żeby zmienić", "Double-click to change"), ["comment.delete"] = ("Usuń komentarz", "Delete the comment"),
        ["comment.resolve"] = ("Oznacz jako rozwiązany", "Mark as resolved"), ["comment.reopen"] = ("Otwórz ponownie", "Open again"), ["comment.nobody"] = ("Autor nieznany", "Unknown author"), ["comment.today"] = ("Dzisiaj, {0}", "Today, {0}"), ["comment.yesterday"] = ("Wczoraj, {0}", "Yesterday, {0}"),
        ["comment.notHere"] = ("W nagłówkach i stopkach nie można dodawać komentarzy.", "Headers and footers cannot have comments."),
        ["comment.notInBox"] = ("W polach tekstowych i kształtach nie można dodawać komentarzy.", "Text boxes and shapes cannot have comments."),

        // ruler, marks, spelling
        ["ruler.first"] = ("Wcięcie pierwszego wiersza", "First line indent"), ["ruler.hanging"] = ("Wysunięcie", "Hanging indent"), ["ruler.left"] = ("Wcięcie z lewej", "Left indent"), ["ruler.right"] = ("Wcięcie z prawej", "Right indent"), ["ruler.tab"] = ("Tabulator — zsuń z linijki, żeby usunąć", "Tab stop. Drag it off the ruler to remove it"),
        ["marks.page"] = ("Podział strony", "Page break"), ["marks.column"] = ("Podział kolumny", "Column break"), ["marks.section"] = ("Podział sekcji", "Section break"), ["spelling.done"] = ("Nie ma więcej błędów pisowni.", "No more spelling mistakes."),
        ["word.spelling.add"] = ("Dodaj do słownika", "Add to dictionary"), ["word.spelling.ignore"] = ("Ignoruj wszędzie", "Ignore everywhere"),

        // links, bookmarks, references, notes
        ["link.title"] = ("Wstaw link", "Insert link"), ["link.edit"] = ("Edytuj link", "Edit link"), ["link.remove"] = ("Usuń link", "Remove link"), ["link.text"] = ("Tekst", "Text"), ["link.address"] = ("Adres", "Address"), ["link.note"] = ("Adres strony, e-mail albo nazwa zakładki.", "A web address, an e-mail or the name of a bookmark."),
        ["link.open"] = ("Otwórz (Ctrl + kliknięcie)", "Open (Ctrl + click)"), ["link.inside"] = ("Miejsce w tym dokumencie", "A place in this document"), ["link.lost"] = ("Miejsca, do którego prowadzi link, już nie ma.", "The place this link leads to is gone."), ["word.link.open"] = ("Otwórz link", "Open link"), ["word.link.remove"] = ("Usuń link", "Remove link"),
        ["bookmark.title"] = ("Zakładka", "Bookmark"), ["bookmark.name"] = ("Nazwa", "Name"), ["bookmark.existing"] = ("Przejdź do", "Go to"), ["bookmark.new"] = ("(nowa zakładka)", "(new bookmark)"), ["bookmark.bad"] = ("Nazwa: litery, cyfry i _, na początku litera.", "Name: letters, digits and _, beginning with a letter."),
        ["reference.title"] = ("Odsyłacz", "Cross-reference"), ["reference.target"] = ("Do czego", "To"), ["reference.show"] = ("Pokaż", "Show"), ["reference.label"] = ("Etykieta i numer (Rysunek 1)", "Label and number (Figure 1)"), ["reference.text"] = ("Tekst", "Text"), ["reference.number"] = ("Numer", "Number"),
        ["reference.page"] = ("Numer strony", "Page number"), ["reference.above"] = ("powyżej / poniżej", "above / below"), ["reference.none"] = ("Nie ma jeszcze nagłówków, podpisów ani zakładek, do których można się odwołać.", "There are no headings, captions or bookmarks to refer to yet."),
        ["reference.is.above"] = ("powyżej", "above"), ["reference.is.below"] = ("poniżej", "below"), ["note.notHere"] = ("Przypisy można wstawiać tylko w tekście dokumentu.", "Notes can only be put into the text of the document."),
        ["notes.title"] = ("Opcje przypisów", "Note options"), ["notes.foot"] = ("Przypisy dolne", "Footnotes"), ["notes.end"] = ("Przypisy końcowe", "Endnotes"),

        // contents
        ["toc.title"] = ("Spis treści", "Contents"), ["toc.form"] = ("Własny spis treści", "Custom table of contents"), ["toc.heading"] = ("Tytuł", "Title"), ["toc.levels"] = ("Poziomy", "Levels"), ["toc.leader"] = ("Znaki wiodące", "Leader"), ["toc.numbers"] = ("Numery stron", "Page numbers"), ["toc.links"] = ("Pozycje prowadzą do tekstu", "Entries lead to the text"),
        ["toc.none"] = ("Nie znaleziono nagłówków.", "No headings found."), ["leader.dot"] = ("Kropki", "Dots"), ["leader.hyphen"] = ("Kreski", "Hyphens"), ["leader.line"] = ("Linia", "Line"), ["leader.none"] = ("Brak", "None"),

        // forms
        ["font.title"] = ("Czcionka", "Font"), ["font.name"] = ("Czcionka", "Font"), ["font.size"] = ("Rozmiar", "Size"), ["font.bold"] = ("Pogrubienie", "Bold"), ["font.italic"] = ("Kursywa", "Italic"), ["font.strike"] = ("Przekreślenie", "Strikethrough"), ["font.small"] = ("Kapitaliki", "Small capitals"), ["font.caps"] = ("Wersaliki", "All capitals"),
        ["font.hidden"] = ("Ukryty", "Hidden"), ["font.spacing"] = ("Odstępy między znakami", "Character spacing"),
        ["paragraph.title"] = ("Akapit", "Paragraph"), ["paragraph.align"] = ("Wyrównanie", "Alignment"), ["paragraph.left"] = ("Wcięcie z lewej", "Left indent"), ["paragraph.right"] = ("Wcięcie z prawej", "Right indent"), ["paragraph.first"] = ("Pierwszy wiersz", "First line"), ["paragraph.before"] = ("Odstęp przed", "Space before"),
        ["paragraph.after"] = ("Odstęp po", "Space after"), ["paragraph.rule"] = ("Interlinia", "Line spacing"), ["paragraph.line"] = ("Wartość", "Value"), ["paragraph.next"] = ("Razem z następnym akapitem", "Keep with next"), ["paragraph.lines"] = ("Nie dziel akapitu między strony", "Keep lines together"), ["paragraph.page"] = ("Zacznij od nowej strony", "Page break before"),
        ["paragraph.widow"] = ("Bez pojedynczych wierszy na stronie", "Widow and orphan control"), ["paragraph.hyphens"] = ("Nie dziel wyrazów", "Do not hyphenate"), ["align.left"] = ("Do lewej", "Left"), ["align.center"] = ("Do środka", "Center"), ["align.right"] = ("Do prawej", "Right"), ["align.justify"] = ("Wyjustuj", "Justify"), ["rule.multiple"] = ("Wielokrotna", "Multiple"), ["rule.least"] = ("Co najmniej (pkt)", "At least (pt)"),
        ["rule.exact"] = ("Dokładnie (pkt)", "Exactly (pt)"), ["newstyle.title"] = ("Nowy styl", "New style"), ["newstyle.name"] = ("Nazwa", "Name"), ["newstyle.note"] = ("Styl przejmie wygląd zaznaczonego tekstu.", "The style takes over the look of the selected text."), ["newstyle.taken"] = ("Styl o tej nazwie już jest.", "There is a style with this name already."),
        ["list.title"] = ("Lista", "List"), ["list.kind"] = ("Rodzaj", "Kind"), ["list.mark"] = ("Znak lub wzór", "Character or pattern"), ["list.start"] = ("Zacznij od", "Start at"), ["list.note"] = ("We wzorze %1 oznacza numer, np. „Krok %1:”.", "In a pattern %1 stands for the number, as in “Step %1:”."), ["list.bullet"] = ("Punktor", "Bullet"),
        ["list.decimal"] = ("1, 2, 3", "1, 2, 3"), ["list.lower"] = ("a, b, c", "a, b, c"), ["list.upper"] = ("A, B, C", "A, B, C"), ["list.roman"] = ("i, ii, iii", "i, ii, iii"), ["list.bigroman"] = ("I, II, III", "I, II, III"),
        ["border.title"] = ("Obramowanie", "Borders"), ["border.sides"] = ("Krawędzie", "Sides"), ["border.style"] = ("Linia", "Line"), ["border.width"] = ("Grubość", "Width"), ["border.all"] = ("Wszystkie", "All"), ["border.outside"] = ("Zewnętrzne", "Outside"), ["border.inside"] = ("Wewnętrzne", "Inside"), ["border.bottom"] = ("Dolna", "Bottom"),
        ["border.top"] = ("Górna", "Top"), ["border.left"] = ("Lewa", "Left"), ["border.right"] = ("Prawa", "Right"), ["border.none"] = ("Brak", "None"), ["line.single"] = ("Ciągła", "Solid"), ["line.dotted"] = ("Kropkowana", "Dotted"), ["line.dashed"] = ("Kreskowana", "Dashed"), ["line.double"] = ("Podwójna", "Double"), ["line.thick"] = ("Gruba", "Thick"),
        ["line.wave"] = ("Falista", "Wavy"), ["columns.title"] = ("Kolumny", "Columns"), ["columns.count"] = ("Liczba", "Number"), ["columns.space"] = ("Odstęp", "Spacing"), ["columns.line"] = ("Linia między kolumnami", "Line between"),
        ["hyphenation.title"] = ("Dzielenie wyrazów", "Hyphenation"), ["hyphenation.auto"] = ("Dziel wyrazy automatycznie", "Hyphenate automatically"), ["hyphenation.caps"] = ("Dziel wyrazy pisane WIELKIMI literami", "Hyphenate words in CAPITALS"),
        ["hyphenation.limit"] = ("Łączniki w kolejnych wierszach najwyżej (0 = bez limitu)", "Hyphens in consecutive lines at most (0 = no limit)"), ["hyphenation.zone"] = ("Strefa dzielenia", "Hyphenation zone"),
        ["hyphenation.note"] = ("Dzielony jest tekst polski i angielski (język: Recenzja ▸ Język). Strefa liczy się tylko w plikach z Worda 2010 i starszych.", "English and Polish text is hyphenated (language: Review ▸ Language). The zone only matters in files of Word 2010 and before."),
        ["page.title"] = ("Ustawienia strony", "Page setup"), ["page.top"] = ("Margines górny", "Top margin"), ["page.bottom"] = ("Margines dolny", "Bottom margin"), ["page.left"] = ("Margines lewy", "Left margin"), ["page.right"] = ("Margines prawy", "Right margin"), ["page.width"] = ("Szerokość kartki", "Paper width"), ["page.height"] = ("Wysokość kartki", "Paper height"),
        ["page.header"] = ("Nagłówek od krawędzi", "Header from edge"), ["page.footer"] = ("Stopka od krawędzi", "Footer from edge"), ["page.all"] = ("W całym dokumencie", "Whole document"), ["number.title"] = ("Numery stron", "Page numbers"), ["number.format"] = ("Format", "Format"), ["number.own"] = ("Zacznij numerację od nowa", "Start numbering anew"), ["number.start"] = ("Od numeru", "Start at"),
        ["table.title"] = ("Wstaw tabelę", "Insert table"), ["table.columns"] = ("Kolumny", "Columns"), ["table.rows"] = ("Wiersze", "Rows"), ["table.header"] = ("Powtarzaj pierwszy wiersz na każdej stronie", "Repeat the first row on every page"), ["split.title"] = ("Podziel komórki", "Split cells"), ["cells.title"] = ("Usuń komórki", "Delete cells"),
        ["cells.what"] = ("Co usunąć", "What to delete"), ["cells.rows"] = ("Całe wiersze", "Whole rows"), ["cells.columns"] = ("Całe kolumny", "Whole columns"), ["cells.contents"] = ("Tylko zawartość", "Contents only"), ["word.table.insert.menu"] = ("Wstaw", "Insert"),
        ["count.title"] = ("Statystyka wyrazów", "Word count"), ["count.pages"] = ("Strony:", "Pages:"), ["count.words"] = ("Wyrazy:", "Words:"), ["count.characters"] = ("Znaki bez spacji:", "Characters without spaces:"), ["count.all"] = ("Znaki ze spacjami:", "Characters with spaces:"), ["count.paragraphs"] = ("Akapity:", "Paragraphs:"), ["count.selected"] = ("Zaznaczone wyrazy:", "Selected words:"),

        // chart, header, fields, equation
        ["chart.title"] = ("Dane wykresu", "Chart data"), ["chart.note"] = ("Można tu wkleić zakres skopiowany z Excela.", "A range copied in Excel can be pasted here."), ["chart.row"] = ("Dodaj wiersz", "Add row"), ["chart.column"] = ("Dodaj serię", "Add series"), ["chart.series"] = ("Seria {0}", "Series {0}"), ["chart.category"] = ("Kategoria {0}", "Category {0}"),
        ["chart.newtitle"] = ("Tytuł wykresu", "Chart title"), ["chart.name"] = ("Wykres", "Chart"), ["hf.text"] = ("[Tekst]", "[Text]"), ["hf.title"] = ("[Tytuł dokumentu]", "[Document title]"), ["word.equation.edit"] = ("Edytuj równanie", "Edit equation"),
        ["field.page"] = ("Numer strony", "Page number"), ["field.numpages"] = ("Liczba stron", "Number of pages"), ["field.section"] = ("Numer sekcji", "Section number"), ["field.title"] = ("Tytuł dokumentu", "Document title"), ["field.author"] = ("Autor", "Author"), ["field.filename"] = ("Nazwa pliku", "File name"), ["field.date"] = ("Dzisiejsza data", "Today's date"),

        // whole pages, references, corrections, short words
        ["numberfrom.title"] = ("Numeruj strony od…", "Number pages from…"), ["numberfrom.page"] = ("Zacznij na stronie", "Begin on page"), ["numberfrom.first"] = ("Pierwszy numer", "First number"), ["numberfrom.place"] = ("Miejsce", "Place"), ["numberfrom.title.off"] = ("Bez numeru na stronie tytułowej", "No number on the title page"),
        ["numberfrom.note"] = ("Wcześniejsze strony zostają bez numerów. Sekcje program tworzy sam.", "The pages before stay without numbers. The program makes the sections by itself."),
        ["place.bottom.center"] = ("Dół, na środku", "Bottom, center"), ["place.bottom.right"] = ("Dół, z prawej", "Bottom, right"), ["place.bottom.left"] = ("Dół, z lewej", "Bottom, left"), ["place.top.center"] = ("Góra, na środku", "Top, center"), ["place.top.right"] = ("Góra, z prawej", "Top, right"), ["place.top.left"] = ("Góra, z lewej", "Top, left"),
        ["blank.title"] = ("Pusta strona", "Empty page"), ["blank.break"] = ("Tworzy ją podział strony.", "A page break makes it."), ["blank.section"] = ("Tworzy ją podział sekcji.", "A section break makes it."), ["blank.before"] = ("Podział strony przed akapitem, który i tak zaczyna nową stronę.", "A page break in front of a paragraph that begins a new page anyway."),
        ["blank.table"] = ("Tworzy ją pusty akapit za tabelą.", "The empty paragraph behind the table makes it."), ["blank.paragraphs.1"] = ("Tworzy ją pusty akapit.", "An empty paragraph makes it."), ["blank.paragraphs.2"] = ("Tworzą ją puste akapity ({0}).", "Empty paragraphs make it ({0})."), ["blank.paragraphs.5"] = ("Tworzą ją puste akapity ({0}).", "Empty paragraphs make it ({0})."),
        ["blank.remove"] = ("Usuń", "Remove"), ["blank.none"] = ("W dokumencie nie ma pustych stron.", "The document has no empty pages."), ["reference.broken"] = ("Cel tego odsyłacza został usunięty. Wstaw odsyłacz jeszcze raz albo usuń go.", "What this reference points to was deleted. Insert the reference again or remove it."),
        ["correction.undo"] = ("Cofnij poprawkę", "Undo the correction"), ["correction.never"] = ("Nie rób tego więcej", "Stop doing this"), ["word.numbering.value"] = ("Ustaw numer…", "Set the number…"), ["numbervalue.title"] = ("Numer pozycji", "Item number"), ["numbervalue.start"] = ("Numer", "Number"),
        ["shortwords.done.1"] = ("Przeniesiono {0} krótkie słowo.", "Moved {0} short word."), ["shortwords.done.2"] = ("Przeniesiono {0} krótkie słowa.", "Moved {0} short words."), ["shortwords.done.5"] = ("Przeniesiono {0} krótkich słów.", "Moved {0} short words."), ["shortwords.none"] = ("Na końcach wierszy nie ma krótkich słów.", "There are no short words at the ends of lines."), ["undo"] = ("Cofnij", "Undo"),

        // names of the built-in styles
        ["style.normal"] = ("Normalny", "Normal"), ["style.nospacing"] = ("Bez odstępów", "No Spacing"), ["style.heading"] = ("Nagłówek {0}", "Heading {0}"), ["style.toc"] = ("Spis treści {0}", "TOC {0}"), ["style.title"] = ("Tytuł", "Title"), ["style.subtitle"] = ("Podtytuł", "Subtitle"), ["style.quote"] = ("Cytat", "Quote"),
        ["style.intensequote"] = ("Cytat intensywny", "Intense Quote"), ["style.strong"] = ("Pogrubienie", "Strong"), ["style.emphasis"] = ("Uwydatnienie", "Emphasis"), ["style.intenseemphasis"] = ("Wyróżnienie intensywne", "Intense Emphasis"), ["style.listparagraph"] = ("Akapit z listą", "List Paragraph"), ["style.caption"] = ("Legenda", "Caption"),
        ["style.header"] = ("Nagłówek strony", "Header"), ["style.footer"] = ("Stopka", "Footer"), ["style.footnotetext"] = ("Tekst przypisu", "Footnote Text"), ["style.hyperlink"] = ("Hiperłącze", "Hyperlink"), ["style.tocheading"] = ("Nagłówek spisu treści", "TOC Heading"), ["style.tablegrid"] = ("Tabela — siatka", "Table Grid"),
        ["style.gridtablelight"] = ("Jasna siatka tabeli", "Grid Table Light"), ["style.plaintable1"] = ("Zwykła tabela 1", "Plain Table 1"),
    };
}
