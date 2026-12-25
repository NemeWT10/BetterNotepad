namespace BetterNotepad.Slides.Wpf.View;

/// <summary>All texts of the view of a presentation in Polish and English; the app adds them to its resources under these keys.</summary>
public static partial class SlidesViewTexts
{
    public const string Prefix = "slidesview.";

    private static Dictionary<string, (string Pl, string En)>? _all;

    /// <summary>Key with prefix → texts.</summary>
    public static IReadOnlyDictionary<string, (string Pl, string En)> All => _all ??= Make().ToDictionary(static t => Prefix + t.Key, static t => t.Value, StringComparer.Ordinal);

    private static Dictionary<string, (string Pl, string En)> Make() => new()
    {
        ["name"] = ("Prezentacja", "Presentation"), ["ok"] = ("OK", "OK"), ["cancel"] = ("Anuluj", "Cancel"), ["close"] = ("Zamknij", "Close"), ["readonly"] = ("Prezentacja jest zablokowana — odblokuj ją, żeby edytować.", "The presentation is locked. Unlock it to edit."),
        ["page.damaged"] = ("Ten slajd jest uszkodzony. Zostaje w pliku bez zmian, ale nie da się go edytować.", "This slide is damaged. It stays in the file as it is, but it cannot be edited."), ["error.empty"] = ("To pole nie może być puste.", "This field cannot be empty."), ["name.label"] = ("Nazwa", "Name"),

        // panel, notes, deck
        ["panel.name"] = ("Slajdy", "Slides"), ["panel.slide"] = ("Slajd {0}: {1}", "Slide {0}: {1}"), ["deck.tip"] = ("Slajd {0} z {1}", "Slide {0} of {1}"), ["notes.name"] = ("Notatki", "Notes"), ["notes.prompt"] = ("Kliknij, aby dodać notatki", "Click to add notes"),
        ["section.new"] = ("Sekcja bez tytułu", "Untitled section"), ["section.add"] = ("Nowa sekcja", "New section"), ["section.rename"] = ("Zmień nazwę sekcji", "Rename section"), ["export.name"] = ("Slajd {0}", "Slide {0}"),

        // what cannot be done
        ["problem.pending"] = ("Tego jeszcze nie da się tu zrobić.", "This cannot be done here yet."), ["problem.unexpected"] = ("Coś poszło nie tak. Prezentacja jest taka jak przed tą operacją.", "Something went wrong. The presentation is as it was before."),
        ["problem.damagedPage"] = ("Ten slajd jest uszkodzony i nie da się go zmienić.", "This slide is damaged and cannot be changed."), ["problem.lastSlide"] = ("To jedyny slajd — prezentacja musi mieć co najmniej jeden.", "This is the only slide. A presentation needs at least one."),
        ["problem.layoutInUse"] = ("Tego układu używają slajdy, więc nie można go usunąć.", "Slides use this layout, so it cannot be deleted."), ["problem.nothingSelected"] = ("Najpierw coś zaznacz.", "Select something first."),
        ["problem.notInGroup"] = ("Zaznaczone obiekty nie leżą w jednej grupie.", "The selected objects are not in one group."), ["problem.animationsNotReadable"] = ("Animacje tego slajdu są zbudowane w nieznany sposób. Zostają w pliku, ale nie da się ich tu zmienić.", "The animations of this slide are built in an unknown way. They stay in the file but cannot be changed here."),
        ["problem.mergedCells"] = ("Na scalonych komórkach nie da się tego zrobić.", "This cannot be done with merged cells."), ["problem.noChartData"] = ("Ten wykres nie ma danych, które można zmienić.", "This chart has no data that can be changed."),
        ["problem.noNotesMaster"] = ("Nie udało się dodać notatek do tego pliku.", "Notes could not be added to this file."),

        // find
        ["find.placeholder"] = ("Znajdź", "Find"), ["find.with"] = ("Zamień na", "Replace with"), ["find.case"] = ("Uwzględniaj wielkość liter", "Match case"), ["find.word"] = ("Całe wyrazy", "Whole words"), ["find.regex"] = ("Wyrażenie regularne", "Regular expression"),
        ["find.next"] = ("Następny", "Next"), ["find.previous"] = ("Poprzedni", "Previous"), ["find.replace"] = ("Zamień", "Replace"), ["find.replaceAll"] = ("Zamień wszystko", "Replace all"), ["find.none"] = ("Brak wyników", "No results"), ["find.bad"] = ("Błąd wyrażenia", "Bad expression"),
        ["find.replaced.1"] = ("Zamieniono {0} wystąpienie.", "Replaced {0} occurrence."), ["find.replaced.2"] = ("Zamieniono {0} wystąpienia.", "Replaced {0} occurrences."), ["find.replaced.5"] = ("Zamieniono {0} wystąpień.", "Replaced {0} occurrences."),

        // text that does not fit, text that is too small
        ["fit.over"] = ("Tekst się nie mieści", "The text does not fit"), ["fit.button"] = ("Dopasuj", "Fit"), ["fit.none"] = ("Na wszystkich slajdach tekst się mieści.", "The text fits on all slides."),
        ["fit.done.1"] = ("Dopasowano tekst na {0} slajdzie.", "Text fitted on {0} slide."), ["fit.done.2"] = ("Dopasowano tekst na {0} slajdach.", "Text fitted on {0} slides."), ["fit.done.5"] = ("Dopasowano tekst na {0} slajdach.", "Text fitted on {0} slides."),
        ["small.note"] = ("Tekst ma {0} pkt. Poniżej {1} pkt mogą go nie odczytać osoby w ostatnich rzędach. Znak wyłączysz na karcie Widok.", "This text is {0} pt. Below {1} pt people in the last rows may not be able to read it. The sign can be switched off on the View tab."),

        // clipboard
        ["paste.nothing"] = ("W schowku nie ma nic, co można tu wkleić.", "There is nothing on the clipboard that can be pasted here."), ["paste.failed"] = ("Nie udało się wkleić zawartości schowka.", "The clipboard could not be pasted."),
        ["paste.theme"] = ("Wygląd tej prezentacji", "Look of this presentation"), ["paste.keep"] = ("Zachowaj wygląd źródła", "Keep the look of the source"), ["paste.picture"] = ("Jako obraz", "As a picture"), ["paste.text"] = ("Tylko tekst", "Text only"),

        ["paste.chart"] = ("Wklejono tylko wykres i liczby, które pokazuje. Reszta arkusza zostaje w Excelu.", "Only the chart and the numbers it shows were pasted. The rest of the workbook stays in Excel."),

        // pictures and media
        ["picture.bad"] = ("Tego pliku nie da się wstawić jako obrazu.", "This file cannot be inserted as a picture."), ["picture.none"] = ("W schowku nie ma obrazu.", "There is no picture on the clipboard."), ["picture.noCrop"] = ("Tego rodzaju obrazu nie da się przyciąć.", "This kind of picture cannot be cropped."),
        ["media.unusual"] = ("Pliki {0} odtwarzają się nie na każdym komputerze. Pewniejsze są MP4 i MP3.", "{0} files do not play on every computer. MP4 and MP3 are safer."),

        // tables, charts, a smaller file
        ["table.new"] = ("Wstaw tabelę", "Insert table"), ["table.columns"] = ("Liczba kolumn", "Columns"), ["table.rows"] = ("Liczba wierszy", "Rows"), ["table.split"] = ("Podziel komórki", "Split cells"),
        ["chart.title"] = ("Dane wykresu", "Chart data"), ["chart.row"] = ("Dodaj wiersz", "Add row"), ["chart.column"] = ("Dodaj serię", "Add series"), ["chart.newtitle"] = ("Tytuł wykresu", "Chart title"),
        ["chart.note"] = ("Możesz też wkleić komórki z Excela. Puste wiersze i serie znikną.", "You can also paste cells from Excel. Empty rows and series are left out."),
        ["compress.title"] = ("Zmniejsz obrazy", "Compress pictures"), ["compress.do"] = ("Zmniejsz", "Compress"), ["compress.none"] = ("Obrazy są już małe — nic by to nie dało.", "The pictures are small already. There is nothing to gain."),
        ["compress.note"] = ("Obrazy są zapisane dokładniej, niż widać na slajdzie. Zmniejszenie wszystkich skróci plik o {0}.", "The pictures are stored with more detail than a slide can show. Compressing all of them makes the file {0} smaller."),
        ["compress.which"] = ("Które obrazy", "Which pictures"), ["compress.this"] = ("Tylko ten (−{0})", "Only this one (−{0})"), ["compress.all"] = ("Wszystkie (−{0})", "All (−{0})"),

        // panel at the right: format
        ["format.shape"] = ("Formatuj kształt", "Format shape"), ["format.picture"] = ("Formatuj obraz", "Format picture"), ["format.line"] = ("Formatuj linię", "Format line"), ["format.table"] = ("Formatuj tabelę", "Format table"),
        ["format.group"] = ("Formatuj grupę", "Format group"), ["format.frame"] = ("Formatuj obiekt", "Format object"), ["format.background"] = ("Formatuj tło", "Format background"),
        ["pane.fill"] = ("Wypełnienie", "Fill"), ["pane.line"] = ("Linia", "Line"), ["pane.picture"] = ("Obraz", "Picture"), ["pane.shadow"] = ("Cień", "Shadow"), ["pane.effects"] = ("Inne efekty", "Other effects"), ["pane.cells"] = ("Komórki", "Cells"),
        ["pane.size"] = ("Rozmiar i położenie", "Size and position"), ["pane.textbox"] = ("Pole tekstowe", "Text box"), ["pane.alt"] = ("Tekst alternatywny", "Alt text"), ["pane.background"] = ("Tło slajdu", "Slide background"),
        ["pane.fill.none"] = ("Brak wypełnienia", "No fill"), ["pane.fill.solid"] = ("Wypełnienie pełne", "Solid fill"), ["pane.fill.gradient"] = ("Wypełnienie gradientowe", "Gradient fill"), ["pane.fill.pattern"] = ("Wypełnienie deseniem", "Pattern fill"),
        ["pane.fill.picture"] = ("Wypełnienie obrazem…", "Picture fill…"), ["pane.color"] = ("Kolor", "Color"), ["pane.transparency"] = ("Przezroczystość", "Transparency"), ["pane.stop1"] = ("Kolor 1", "Color 1"), ["pane.stop2"] = ("Kolor 2", "Color 2"),
        ["pane.stop3"] = ("Kolor 3", "Color 3"), ["pane.stop4"] = ("Kolor 4", "Color 4"), ["pane.angle"] = ("Kąt", "Angle"), ["pane.radial"] = ("Od środka na zewnątrz", "From the middle outwards"), ["pane.pattern"] = ("Deseń", "Pattern"),
        ["pane.width"] = ("Szerokość", "Width"), ["pane.dash"] = ("Styl linii", "Dash type"), ["pane.dash.solid"] = ("Ciągła", "Solid"), ["pane.dash.some"] = ("Przerywana", "Dashed"), ["pane.ends"] = ("Strzałki", "Arrows"), ["pane.ends.none"] = ("Bez strzałek", "None"),
        ["pane.ends.some"] = ("Ze strzałką", "With arrow"), ["pane.shadow.on"] = ("Cień", "Shadow"), ["pane.blur"] = ("Rozmycie", "Blur"), ["pane.distance"] = ("Odległość", "Distance"), ["pane.glow"] = ("Poświata", "Glow"), ["pane.softedge"] = ("Miękkie krawędzie", "Soft edges"),
        ["pane.reflection"] = ("Odbicie", "Reflection"), ["pane.height"] = ("Wysokość", "Height"), ["pane.width.size"] = ("Szerokość", "Width"), ["pane.rotation"] = ("Obrót", "Rotation"), ["pane.x"] = ("Położenie poziome", "Horizontal position"),
        ["pane.y"] = ("Położenie pionowe", "Vertical position"), ["pane.aspect"] = ("Zablokuj proporcje", "Lock aspect ratio"), ["pane.fit.none"] = ("Bez autodopasowania", "Do not autofit"), ["pane.fit.shrink"] = ("Zmniejsz tekst, gdy się nie mieści", "Shrink text on overflow"),
        ["pane.fit.grow"] = ("Dopasuj kształt do tekstu", "Resize shape to fit text"), ["pane.wrap"] = ("Zawijaj tekst w kształcie", "Wrap text in shape"), ["pane.left"] = ("Margines lewy", "Left margin"), ["pane.right"] = ("Margines prawy", "Right margin"),
        ["pane.top"] = ("Margines górny", "Top margin"), ["pane.bottom"] = ("Margines dolny", "Bottom margin"), ["pane.columns"] = ("Kolumny", "Columns"), ["pane.columngap"] = ("Odstęp kolumn", "Column spacing"), ["pane.brightness"] = ("Jasność", "Brightness"),
        ["pane.contrast"] = ("Kontrast", "Contrast"), ["pane.recolor"] = ("Kolorowanie", "Recolor"), ["pane.choose"] = ("Wybierz", "Choose"), ["pane.picture.reset"] = ("Resetuj obraz", "Reset picture"), ["pane.margins"] = ("Marginesy", "Margins"),
        ["pane.margins.normal"] = ("Normalne", "Normal"), ["pane.margins.none"] = ("Brak", "None"), ["pane.margins.narrow"] = ("Wąskie", "Narrow"), ["pane.margins.wide"] = ("Szerokie", "Wide"), ["pane.alt.text"] = ("Opisz obiekt osobie, która go nie widzi", "Describe the object to someone who cannot see it"),
        ["pane.alt.note"] = ("Ten opis odczytują programy dla osób niewidomych.", "Screen readers read this description aloud."), ["pane.background.hide"] = ("Ukryj grafikę wzorca", "Hide background graphics"), ["pane.background.all"] = ("Zastosuj do wszystkich slajdów", "Apply to all slides"),
        ["pane.background.reset"] = ("Przywróć tło układu", "Back to the layout's background"), ["pane.background.note"] = ("Kliknij obiekt, aby zobaczyć jego ustawienia.", "Click an object to see its settings."),

        // panel at the right: selection
        ["selection.title"] = ("Zaznaczenie", "Selection"), ["selection.showAll"] = ("Pokaż wszystko", "Show all"), ["selection.hideAll"] = ("Ukryj wszystko", "Hide all"), ["selection.front"] = ("Przesuń do przodu", "Bring forward"), ["selection.back"] = ("Przesuń do tyłu", "Send backward"),
        ["selection.none"] = ("Na tym slajdzie nie ma obiektów.", "There are no objects on this slide."), ["selection.lock"] = ("Zablokuj", "Lock"), ["selection.unlock"] = ("Odblokuj", "Unlock"), ["selection.show"] = ("Pokaż", "Show"), ["selection.hide"] = ("Ukryj", "Hide"),
        ["selection.open"] = ("Rozwiń grupę", "Expand group"), ["selection.close"] = ("Zwiń grupę", "Collapse group"), ["selection.noname"] = ("(bez nazwy)", "(no name)"),

        // spelling, links, comments
        ["spelling.done"] = ("Nie ma więcej błędów pisowni.", "There are no more spelling mistakes."), ["slides.spelling.add"] = ("Dodaj do słownika", "Add to dictionary"), ["slides.spelling.ignore"] = ("Ignoruj wszędzie", "Ignore everywhere"),
        ["link.title"] = ("Link", "Link"), ["link.web"] = ("Strona, e-mail lub plik", "Web page, e-mail or file"), ["link.inside"] = ("Miejsce w prezentacji", "Place in this presentation"), ["link.address"] = ("Adres", "Address"), ["link.text"] = ("Tekst", "Text"),
        ["link.place"] = ("Cel", "Target"), ["link.slide"] = ("Slajd nr", "Slide no."), ["link.next"] = ("Następny", "Next"), ["link.previous"] = ("Poprzedni", "Previous"), ["link.first"] = ("Pierwszy", "First"), ["link.last"] = ("Ostatni", "Last"),
        ["link.number"] = ("Numer slajdu", "Slide number"), ["link.empty"] = ("Podaj adres albo wybierz slajd.", "Enter an address or choose a slide."), ["slide.untitled"] = ("(bez tytułu)", "(no title)"),
        ["comments.title"] = ("Komentarze", "Comments"), ["comments.none"] = ("Na tym slajdzie nie ma komentarzy.", "There are no comments on this slide."), ["comments.someone"] = ("Nieznany autor", "Unknown author"),
        ["comment.reopen"] = ("Otwórz ponownie", "Reopen"), ["comment.resolve"] = ("Rozwiąż", "Resolve"), ["comment.delete"] = ("Usuń", "Delete"), ["comment.reply"] = ("Odpowiedz", "Reply"), ["comment.write"] = ("Napisz komentarz", "Write a comment"),
        ["chart.category"] = ("Kategoria {0}", "Category {0}"), ["chart.series"] = ("Seria {0}", "Series {0}"), ["comment.today"] = ("Dzisiaj, {0}", "Today, {0}"), ["comment.yesterday"] = ("Wczoraj, {0}", "Yesterday, {0}"),
        ["comment.add"] = ("Dodaj", "Add"), ["comment.edit"] = ("Edytuj", "Edit"), ["comment.nobody"] = ("Bez autora", "No author"),

        // animations
        ["anim.title"] = ("Animacje", "Animations"), ["anim.play"] = ("Odtwórz wszystko", "Play all"), ["anim.playFrom"] = ("Odtwórz stąd", "Play from here"), ["anim.remove"] = ("Usuń animację", "Remove animation"), ["anim.earlier"] = ("Wcześniej", "Earlier"), ["anim.later"] = ("Później", "Later"), ["anim.none"] = ("Na tym slajdzie nie ma animacji.", "There are no animations on this slide."),
        ["anim.unreadable"] = ("Część animacji tego slajdu zbudowano w nieznany sposób. Zostają w pliku i odtworzy je PowerPoint, ale tu nie widać ich wszystkich.", "Some animations of this slide are built in an unknown way. They stay in the file and PowerPoint plays them, but not all of them show here."),
        ["anim.gone"] = ("(brak obiektu)", "(object is missing)"), ["anim.entrance"] = ("Wejście", "Entrance"), ["anim.exit"] = ("Wyjście", "Exit"), ["anim.motion"] = ("Ścieżka ruchu", "Motion path"), ["anim.media"] = ("Film lub dźwięk", "Film or sound"),
        ["anim.emphasis"] = ("Wyróżnienie", "Emphasis"), ["anim.click"] = ("Po kliknięciu", "On click"), ["anim.with"] = ("Z poprzednią", "With previous"), ["anim.after"] = ("Po poprzedniej", "After previous"), ["anim.delay"] = ("opóźnienie {0} s", "delay {0} s"),

        // design: theme, size, date and number, language, grid, master
        ["theme.bad"] = ("W pliku „{0}” nie ma motywu, który da się odczytać.", "There is no theme in “{0}” that can be read."),
        ["theme.own"] = ("Wygląd tego pliku", "Look of this file"), ["theme.variant"] = ("Wariant {0}", "Variant {0}"), ["theme.office"] = ("Office", "Office"), ["theme.slate"] = ("Łupek", "Slate"), ["theme.forest"] = ("Las", "Forest"),
        ["theme.sunrise"] = ("Świt", "Sunrise"), ["theme.ocean"] = ("Ocean", "Ocean"), ["theme.paper"] = ("Papier", "Paper"), ["theme.night"] = ("Noc", "Night"), ["theme.contrast"] = ("Wysoki kontrast", "High contrast"),
        ["size.title"] = ("Rozmiar slajdu", "Slide size"), ["size.turn"] = ("Obróć", "Turn"), ["size.fit"] = ("Nowy rozmiar slajdu", "New slide size"), ["size.note"] = ("Nowy slajd jest mniejszy. Co zrobić z tym, co na nim leży?", "The new slide is smaller. What should happen to its content?"),
        ["size.how"] = ("Zawartość", "Content"), ["size.ensure"] = ("Dopasuj, żeby się zmieściła", "Make it fit"), ["size.maximize"] = ("Zostaw jak największą", "Keep it as large as possible"),
        ["footer.title"] = ("Data, numer i stopka", "Date, number and footer"), ["footer.date"] = ("Data", "Date"), ["footer.date.none"] = ("Brak", "None"), ["footer.date.auto"] = ("Zawsze dzisiejsza", "Always today"), ["footer.date.fixed"] = ("Stała", "Fixed"),
        ["footer.date.text"] = ("Data stała", "Fixed date"), ["footer.number"] = ("Numer slajdu", "Slide number"), ["footer.on"] = ("Stopka", "Footer"), ["footer.text"] = ("Tekst stopki", "Footer text"), ["footer.skipTitle"] = ("Nie na slajdzie tytułowym", "Not on the title slide"),
        ["footer.where"] = ("Zastosuj", "Apply"), ["footer.all"] = ("Do wszystkich", "To all"), ["footer.one"] = ("Do tego slajdu", "To this slide"), ["number.first"] = ("Numerowanie slajdów", "Slide numbers"), ["number.start"] = ("Zacznij od", "Start at"),
        ["language.pl-PL"] = ("polski", "Polish"), ["language.en-US"] = ("angielski (USA)", "English (US)"), ["language.en-GB"] = ("angielski (Wielka Brytania)", "English (UK)"), ["language.de-DE"] = ("niemiecki", "German"), ["language.fr-FR"] = ("francuski", "French"),
        ["language.es-ES"] = ("hiszpański", "Spanish"), ["language.it-IT"] = ("włoski", "Italian"), ["language.uk-UA"] = ("ukraiński", "Ukrainian"), ["language.cs-CZ"] = ("czeski", "Czech"), ["language.sk-SK"] = ("słowacki", "Slovak"),
        ["grid.title"] = ("Siatka i prowadnice", "Grid and guides"), ["grid.step"] = ("Odstęp siatki", "Spacing"), ["grid.show"] = ("Pokaż siatkę", "Show the grid"), ["grid.snap"] = ("Przyciągaj do siatki", "Snap to the grid"),
        ["grid.smart"] = ("Przyciągaj do innych obiektów", "Snap to other objects"), ["master.rename"] = ("Zmień nazwę", "Rename"),

        // font, paragraph, list, WordArt
        ["font.title"] = ("Czcionka", "Font"), ["font.name"] = ("Czcionka", "Font"), ["font.size"] = ("Rozmiar", "Size"), ["font.spacing"] = ("Odstępy między znakami", "Character spacing"), ["font.underline"] = ("Podkreślenie", "Underline"),
        ["underline.none"] = ("Brak", "None"), ["underline.sng"] = ("Zwykłe", "Single"), ["underline.dbl"] = ("Podwójne", "Double"), ["underline.heavy"] = ("Grube", "Heavy"), ["underline.dotted"] = ("Kropki", "Dotted"), ["underline.dash"] = ("Kreski", "Dashes"),
        ["underline.wavy"] = ("Fala", "Wave"), ["font.script"] = ("Położenie", "Position"), ["font.script.none"] = ("Zwykłe", "Normal"), ["font.script.up"] = ("Indeks górny", "Superscript"), ["font.script.down"] = ("Indeks dolny", "Subscript"),
        ["font.caps"] = ("Wielkie litery", "Capitals"), ["font.caps.none"] = ("Nie", "No"), ["font.caps.small"] = ("Kapitaliki", "Small capitals"), ["font.caps.all"] = ("Wszystkie", "All"), ["font.strike2"] = ("Podwójne przekreślenie", "Double strikethrough"),
        ["para.title"] = ("Akapit", "Paragraph"), ["para.align"] = ("Wyrównanie", "Alignment"), ["para.left"] = ("Do lewej", "Left"), ["para.center"] = ("Do środka", "Center"), ["para.right"] = ("Do prawej", "Right"), ["para.justify"] = ("Wyjustuj", "Justify"),
        ["para.indent"] = ("Wcięcie", "Indent"), ["para.first"] = ("Pierwszy wiersz", "First line"), ["para.before"] = ("Odstęp przed", "Space before"), ["para.after"] = ("Odstęp po", "Space after"), ["para.lines"] = ("Odstęp wierszy", "Line spacing"),
        ["list.title"] = ("Punktory i numeracja", "Bullets and numbering"), ["list.kind"] = ("Rodzaj", "Kind"), ["list.char"] = ("Punktor", "Bullet"), ["list.number"] = ("Numery", "Numbers"), ["list.own"] = ("Znak", "Character"), ["list.start"] = ("Zacznij od", "Start at"),
        ["list.size"] = ("Rozmiar względem tekstu", "Size, compared to the text"), ["wordart.text"] = ("Twój tekst", "Your text"),

        // fonts of the presentation, size of the file
        ["fonts.title"] = ("Czcionki prezentacji", "Fonts of the presentation"), ["fonts.fine"] = ("Wszystkie czcionki są na tym komputerze.", "All fonts are on this computer."), ["fonts.missing"] = ("brak na tym komputerze", "not on this computer"),
        ["fonts.missing.note"] = ("Niektórych czcionek nie ma na tym komputerze. Tekst wygląda więc inaczej niż u autora — możesz wybrać w ich miejsce inne.", "Some fonts are not on this computer, so the text looks different than it did for its author. You can choose others in their place."),
        ["fonts.theme"] = ("czcionka motywu", "font of the theme"), ["fonts.replace"] = ("Zamień", "Replace"), ["places.slides"] = ("slajdy: {0}", "slides: {0}"), ["places.master"] = ("wzorzec lub układ", "master or layout"),
        ["filesize.title"] = ("Rozmiar pliku", "File size"), ["filesize.saved"] = ("Ostatnio zapisany plik", "The file as saved last"), ["filesize.none"] = ("W prezentacji nie ma obrazów.", "There are no pictures in the presentation."),
        ["filesize.compress"] = ("Zmniejsz obrazy…", "Compress pictures…"), ["filesize.pictures"] = ("Obrazy: {0}, razem {1}", "Pictures: {0}, together {1}"),

        // rulers
        ["ruler.first"] = ("Wcięcie pierwszego wiersza", "First line indent"), ["ruler.hanging"] = ("Wysunięcie", "Hanging indent"), ["ruler.left"] = ("Wcięcie z lewej", "Left indent"), ["ruler.right"] = ("Wcięcie z prawej", "Right indent"),
        ["ruler.tab"] = ("Tabulator — zsuń z linijki, żeby usunąć", "Tab stop. Drag it off the ruler to remove it"),

        // films and sounds on the canvas
        ["media.play"] = ("Odtwórz", "Play"), ["media.pause"] = ("Wstrzymaj", "Pause"), ["media.failed"] = ("Nie da się odtworzyć: {0}", "Cannot be played: {0}"),

        // how the show runs
        ["show.title"] = ("Przygotuj pokaz slajdów", "Set up slide show"), ["show.mode"] = ("Rodzaj pokazu", "Show type"), ["show.present"] = ("Prelegent", "Speaker"), ["show.browse"] = ("W oknie", "In a window"), ["show.kiosk"] = ("Kiosk", "Kiosk"),
        ["show.slides"] = ("Slajdy", "Slides"), ["show.all"] = ("Wszystkie", "All"), ["show.some"] = ("Tylko zakres", "Only a range"), ["show.from"] = ("Od", "From"), ["show.to"] = ("Do", "To"), ["show.wrong"] = ("Pierwszy slajd leży za ostatnim.", "The first slide comes after the last one."),
        ["show.loop"] = ("W pętli do naciśnięcia Esc", "Loop until Esc"), ["show.timings"] = ("Użyj chronometrażu, jeśli istnieje", "Use timings, if present"), ["show.silent"] = ("Pokaz bez narracji", "Show without narration"),
        ["show.still"] = ("Pokaz bez animacji", "Show without animation"), ["show.pen"] = ("Kolor pióra", "Pen color"), ["pen.red"] = ("Czerwony", "Red"), ["pen.black"] = ("Czarny", "Black"), ["pen.white"] = ("Biały", "White"), ["pen.blue"] = ("Niebieski", "Blue"),
        ["pen.green"] = ("Zielony", "Green"), ["pen.orange"] = ("Pomarańczowy", "Orange"), ["pen.yellow"] = ("Żółty", "Yellow"), ["pen.purple"] = ("Fioletowy", "Purple"), ["pen.own"] = ("Kolor z pliku", "Color of the file"),

        // what a placeholder of a layout is for
        ["place.pic"] = ("Obraz", "Picture"), ["place.clipArt"] = ("Obraz", "Picture"), ["place.chart"] = ("Wykres", "Chart"), ["place.tbl"] = ("Tabela", "Table"), ["place.media"] = ("Film lub dźwięk", "Video or sound"), ["place.dgm"] = ("Diagram", "Diagram"),

        // usual layouts
        ["layout.title"] = ("Slajd tytułowy", "Title Slide"), ["layout.obj"] = ("Tytuł i zawartość", "Title and Content"), ["layout.secHead"] = ("Nagłówek sekcji", "Section Header"), ["layout.twoObj"] = ("Dwa elementy zawartości", "Two Content"),
        ["layout.twoTxTwoObj"] = ("Porównanie", "Comparison"), ["layout.titleOnly"] = ("Tylko tytuł", "Title Only"), ["layout.blank"] = ("Pusty", "Blank"), ["layout.objTx"] = ("Zawartość z podpisem", "Content with Caption"), ["layout.picTx"] = ("Obraz z podpisem", "Picture with Caption"),
        ["layout.vertTx"] = ("Tytuł i tekst pionowy", "Title and Vertical Text"), ["layout.vertTitleAndTx"] = ("Tytuł pionowy i tekst", "Vertical Title and Text"), ["layout.cust"] = ("Układ niestandardowy", "Custom Layout"),

        // entries only the menus of this view have
        ["slides.paste.menu"] = ("Wklej", "Paste"), ["slides.table.insert.menu"] = ("Wstaw", "Insert"), ["slides.table.delete.menu"] = ("Usuń", "Delete"), ["slides.object.order.menu"] = ("Kolejność", "Order"), ["slides.object.group.menu"] = ("Grupowanie", "Group"),
        ["slides.object.rotate.menu"] = ("Obróć", "Rotate"), ["slides.object.text"] = ("Edytuj tekst", "Edit text"), ["slides.object.save"] = ("Zapisz jako obraz…", "Save as picture…"), ["slides.layout.menu"] = ("Układ", "Layout"), ["slides.guides.menu"] = ("Prowadnice", "Guides"),
        ["slides.guide.vertical"] = ("Dodaj prowadnicę pionową", "Add vertical guide"), ["slides.guide.horizontal"] = ("Dodaj prowadnicę poziomą", "Add horizontal guide"), ["slides.guide.clear"] = ("Usuń prowadnice", "Remove guides"),
        ["slides.link.open"] = ("Otwórz link", "Open link"), ["slides.link.remove"] = ("Usuń link", "Remove link"), ["slides.slide.delete"] = ("Usuń slajd", "Delete slide"), ["slides.section.remove.slides"] = ("Usuń sekcję i slajdy", "Remove section and slides"),
        ["slides.section.up"] = ("Przenieś sekcję w górę", "Move section up"), ["slides.section.down"] = ("Przenieś sekcję w dół", "Move section down"),
    };
}
