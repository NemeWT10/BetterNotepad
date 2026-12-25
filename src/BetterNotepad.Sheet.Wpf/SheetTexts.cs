using System.Globalization;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>Texts of the sheet view. The app connects <see cref="Text"/> to its PL / EN resources (<see cref="SheetTexts.All"/>); English is the fallback.</summary>
public sealed class SheetLabels
{
    /// <summary>Key ("sheet.view.addSheet") → text; null = not known.</summary>
    public Func<string, string?> Text { get; init; } = static key => SheetTexts.All.TryGetValue(key, out var t) ? t.En : null;

    /// <summary>For counts and sizes in tips.</summary>
    public CultureInfo Culture { get; init; } = CultureInfo.CurrentCulture;

    /// <summary>Shortcut of a command as the user has it ("Ctrl+D"), shown in menus; null = none.</summary>
    public Func<string, string?>? Keys { get; init; }

    /// <summary>The built-in texts in one language (tests, samples).</summary>
    public static SheetLabels In(bool polish) => new() { Text = key => SheetTexts.All.TryGetValue(key, out var t) ? polish ? t.Pl : t.En : null,
        Culture = CultureInfo.GetCultureInfo(polish ? "pl-PL" : "en-US") };

    public string this[string id] => Text(SheetTexts.Prefix + id) ?? id;

    public string Format(string id, params object[] args) => string.Format(Culture, this[id], args);

    /// <summary>"1 row", "3 rows": keys id.one, id.few (Polish 2…4), id.many.</summary>
    public string Count(string id, long n)
    {
        var form = n == 1 ? "one" : n % 10 is >= 2 and <= 4 && n % 100 is < 12 or > 14 ? "few" : "many";
        return string.Format(Culture, this[id + "." + form], n.ToString("N0", Culture));
    }
}

/// <summary>Every text of the sheet view in Polish and English, for the app's localization.</summary>
public static partial class SheetTexts
{
    public const string Prefix = "sheet.view.";

    public static IReadOnlyDictionary<string, (string Pl, string En)> All { get; } = Build();

    private static Dictionary<string, (string, string)> Build()
    {
        var d = new Dictionary<string, (string, string)>(StringComparer.Ordinal);
        void T(string id, string pl, string en) => d.Add(Prefix + id, (pl, en));

        // formula bar
        T("namebox", "Pole nazwy: adres lub nazwa zakresu", "Name box: address or name of a range");
        T("namebox.list", "Nazwy w skoroszycie", "Names in the workbook");
        T("namebox.none", "Brak nazw", "No names yet");
        T("cancel", "Anuluj (Esc)", "Cancel (Esc)");
        T("accept", "Zatwierdź (Enter)", "Enter (Enter)");
        T("function", "Wstaw funkcję", "Insert function");
        T("formulabar", "Pasek formuły", "Formula bar");
        T("expand", "Rozwiń pasek formuły", "Expand the formula bar");
        T("collapse", "Zwiń pasek formuły", "Collapse the formula bar");
        T("size", "{0} w. × {1} k.", "{0} R × {1} C");

        // grid
        T("grid", "Arkusz {0}", "Sheet {0}");
        T("cell.empty", "pusta", "empty");
        T("tip.width", "Szerokość: {0} ({1} piks.)", "Width: {0} ({1} pixels)");
        T("tip.height", "Wysokość: {0} ({1} piks.)", "Height: {0} ({1} pixels)");
        T("tip.scrollRow", "Wiersz: {0}", "Row: {0}");
        T("tip.scrollColumn", "Kolumna: {0}", "Column: {0}");
        T("tip.link", "{0}\nCtrl + kliknięcie otwiera łącze", "{0}\nCtrl + click opens the link");
        T("tip.objects", "{0} × {1} cm", "{0} × {1} cm");
        T("loading", "Wczytywanie wierszy…", "Loading rows…");
        T("note.more", "Odpowiedzi: {0}", "Replies: {0}");

        // sheet tabs
        T("addSheet", "Nowy arkusz", "New sheet");
        T("sheetName", "Arkusz{0}", "Sheet{0}");
        T("allSheets", "Wszystkie arkusze", "All sheets");
        T("prevSheets", "Przewiń w lewo", "Scroll left");
        T("nextSheets", "Przewiń w prawo", "Scroll right");
        T("tab.insert", "Wstaw arkusz", "Insert sheet");
        T("tab.delete", "Usuń", "Delete");
        T("tab.rename", "Zmień nazwę", "Rename");
        T("tab.copy", "Utwórz kopię", "Make a copy");
        T("tab.left", "Przenieś w lewo", "Move left");
        T("tab.right", "Przenieś w prawo", "Move right");
        T("tab.color", "Kolor karty", "Tab color");
        T("tab.nocolor", "Brak koloru", "No color");
        T("tab.hide", "Ukryj", "Hide");
        T("tab.unhide", "Odkryj", "Unhide");
        T("tab.selectAll", "Zaznacz wszystkie arkusze", "Select all sheets");

        // context menus
        T("cut", "Wytnij", "Cut");
        T("copy", "Kopiuj", "Copy");
        T("paste", "Wklej", "Paste");
        T("paste.special", "Wklej specjalnie", "Paste special");
        T("paste.values", "Wartości", "Values");
        T("paste.formulas", "Formuły", "Formulas");
        T("paste.formats", "Formatowanie", "Formatting");
        T("paste.transpose", "Transpozycja", "Transpose");
        T("paste.text", "Sam tekst", "Text only");
        T("paste.links", "Łącza", "Links");
        T("paste.more", "Więcej…", "More…");
        T("insert", "Wstaw…", "Insert…");
        T("insert.rows", "Wstaw wiersze", "Insert rows");
        T("insert.columns", "Wstaw kolumny", "Insert columns");
        T("insert.right", "Przesuń komórki w prawo", "Shift cells right");
        T("insert.down", "Przesuń komórki w dół", "Shift cells down");
        T("insert.row", "Cały wiersz", "Entire row");
        T("insert.column", "Cała kolumna", "Entire column");
        T("insert.copied", "Wstaw skopiowane komórki", "Insert copied cells");
        T("delete", "Usuń…", "Delete…");
        T("delete.rows", "Usuń wiersze", "Delete rows");
        T("delete.columns", "Usuń kolumny", "Delete columns");
        T("delete.left", "Przesuń komórki w lewo", "Shift cells left");
        T("delete.up", "Przesuń komórki w górę", "Shift cells up");
        T("clear", "Wyczyść zawartość", "Clear contents");
        T("format", "Formatuj komórki…", "Format cells…");
        T("rowHeight", "Wysokość wiersza…", "Row height…");
        T("columnWidth", "Szerokość kolumny…", "Column width…");
        T("autofit", "Dopasuj do zawartości", "Fit to content");
        T("hide", "Ukryj", "Hide");
        T("unhide", "Odkryj", "Unhide");
        T("filter", "Filtruj", "Filter");
        T("filter.byValue", "Filtruj według wartości tej komórki", "Filter by this cell's value");
        T("filter.byColor", "Filtruj według koloru tej komórki", "Filter by this cell's color");
        T("sort", "Sortuj", "Sort");
        T("sort.asc", "Sortuj rosnąco", "Sort ascending");
        T("sort.desc", "Sortuj malejąco", "Sort descending");
        T("sort.az", "Sortuj od A do Z", "Sort A to Z");
        T("sort.za", "Sortuj od Z do A", "Sort Z to A");
        T("sort.small", "Sortuj od najmniejszych do największych", "Sort smallest to largest");
        T("sort.large", "Sortuj od największych do najmniejszych", "Sort largest to smallest");
        T("sort.old", "Sortuj od najstarszych do najnowszych", "Sort oldest to newest");
        T("sort.new", "Sortuj od najnowszych do najstarszych", "Sort newest to oldest");
        T("comment.new", "Nowa notatka", "New note");
        T("comment.edit", "Edytuj notatkę", "Edit note");
        T("comment.delete", "Usuń notatkę", "Delete note");
        T("link.new", "Łącze…", "Link…");
        T("link.open", "Otwórz łącze", "Open link");
        T("link.remove", "Usuń łącze", "Remove link");
        T("dropdown", "Wybierz z listy", "Pick from list");
        T("object.cut", "Wytnij", "Cut");
        T("object.copy", "Kopiuj", "Copy");
        T("object.delete", "Usuń", "Delete");
        T("object.front", "Przesuń na wierzch", "Bring to front");
        T("object.back", "Przesuń na spód", "Send to back");
        T("group", "Grupuj", "Group");
        T("ungroup", "Rozgrupuj", "Ungroup");

        // fill handle
        T("fill.copy", "Kopiuj komórki", "Copy cells");
        T("fill.series", "Wypełnij serią", "Fill series");
        T("fill.formats", "Tylko formatowanie", "Formatting only");
        T("fill.noformats", "Bez formatowania", "Without formatting");

        // filter popup
        T("filter.search", "Szukaj", "Search");
        T("filter.all", "(Zaznacz wszystko)", "(Select all)");
        T("filter.found", "(Zaznacz wszystkie wyniki)", "(Select all results)");
        T("filter.add", "Dodaj do bieżącego filtru", "Add to the current filter");
        T("filter.blanks", "(Puste)", "(Blanks)");
        T("filter.clear", "Wyczyść filtr z kolumny „{0}”", "Clear the filter from “{0}”");
        T("filter.color", "Według koloru", "By color");
        T("filter.color.cell", "Kolor komórki", "Cell color");
        T("filter.color.font", "Kolor czcionki", "Font color");
        T("filter.color.none", "Bez wypełnienia", "No fill");
        T("filter.color.auto", "Automatyczny", "Automatic");
        T("filter.text", "Filtry tekstu", "Text filters");
        T("filter.number", "Filtry liczb", "Number filters");
        T("filter.date", "Filtry dat", "Date filters");
        T("filter.more", "Pokazano pierwsze {0} wartości — zawęź wyszukiwaniem", "The first {0} values are shown — search to narrow down");
        T("filter.none", "Brak pasujących wartości", "No matching values");
        T("filter.counting", "Zbieranie wartości…", "Collecting values…");
        T("ok", "OK", "OK");
        T("cancelButton", "Anuluj", "Cancel");
        T("back", "Wróć", "Back");
        T("and", "i", "and");
        T("or", "lub", "or");
        T("op.none", "(brak)", "(none)");
        T("op.equal", "równa się", "equals");
        T("op.notEqual", "nie równa się", "does not equal");
        T("op.greater", "większe niż", "is greater than");
        T("op.greaterEqual", "większe lub równe", "is greater than or equal to");
        T("op.less", "mniejsze niż", "is less than");
        T("op.lessEqual", "mniejsze lub równe", "is less than or equal to");
        T("op.after", "po", "is after");
        T("op.before", "przed", "is before");
        T("op.begins", "zaczyna się od", "begins with");
        T("op.notBegins", "nie zaczyna się od", "does not begin with");
        T("op.ends", "kończy się na", "ends with");
        T("op.notEnds", "nie kończy się na", "does not end with");
        T("op.contains", "zawiera", "contains");
        T("op.notContains", "nie zawiera", "does not contain");
        T("op.between", "Pomiędzy…", "Between…");
        T("op.top10", "Pierwsze 10", "Top 10");
        T("op.above", "Powyżej średniej", "Above average");
        T("op.below", "Poniżej średniej", "Below average");
        T("op.today", "Dzisiaj", "Today");
        T("op.yesterday", "Wczoraj", "Yesterday");
        T("op.thisWeek", "Ten tydzień", "This week");
        T("op.thisMonth", "Ten miesiąc", "This month");
        T("op.lastMonth", "Zeszły miesiąc", "Last month");
        T("op.thisYear", "Ten rok", "This year");
        T("op.custom", "Własny filtr…", "Custom filter…");

        Forms(T);
        Comforts(T);
        Pivots(T);

        // names of new drawings
        T("newChart", "Wykres", "Chart");
        T("newShape", "Kształt", "Shape");
        T("newTextBox", "Pole tekstowe", "Text box");

        // galleries of the ribbon
        T("styles.light", "Jasne", "Light");
        T("styles.medium", "Średnie", "Medium");
        T("styles.dark", "Ciemne", "Dark");
        T("styles.own", "Niestandardowe", "Custom");

        // why something cannot be done
        T("error.formula", "W formule jest błąd: {0}", "There is a problem with the formula: {0}");
        T("error.formula.UnexpectedToken", "nieoczekiwane „{0}”", "unexpected “{0}”");
        T("error.formula.UnexpectedEnd", "formuła urywa się za wcześnie", "the formula ends too early");
        T("error.formula.MissingParenthesis", "brakuje nawiasu", "a bracket is missing");
        T("error.formula.MissingBrace", "brakuje klamry }", "a brace } is missing");
        T("error.formula.UnclosedText", "tekst w cudzysłowie nie jest zamknięty", "a text in quotes is not closed");
        T("error.formula.ExpectedOperand", "brakuje wartości lub adresu", "a value or an address is missing");
        T("error.formula.BadArray", "błędna tablica w klamrach", "the array in braces is not valid");
        T("error.formula.TooFewArguments", "za mało argumentów funkcji {0}", "too few arguments for {0}");
        T("error.formula.TooManyArguments", "za dużo argumentów funkcji {0}", "too many arguments for {0}");
        T("error.formula.TooLong", "formuła jest za długa", "the formula is too long");
        T("error.formula.BadStructuredReference", "błędne odwołanie do tabeli", "the table reference is not valid");
        T("error.formula.Empty", "brakuje treści", "it is empty");
        T("error.ArrayPart", "Nie można zmienić części tablicy", "Part of an array cannot be changed");
        T("error.MergedCells", "Tej operacji nie da się wykonać na części scalonych komórek", "This cannot be done to a part of merged cells");
        T("error.OutOfSheet", "Komórki z zawartością wypadłyby poza arkusz", "Cells with content would leave the sheet");
        T("error.Table", "Ta operacja przecięłaby tabelę", "This would cut through a table");
        T("error.InvalidName", "Ta nazwa jest nieprawidłowa", "This name is not valid");
        T("error.NameTaken", "Ta nazwa jest już zajęta", "This name is already taken");
        T("error.LastVisibleSheet", "Skoroszyt musi mieć co najmniej jeden widoczny arkusz", "A workbook needs at least one visible sheet");
        T("error.InvalidFormula", "Nie można odczytać tej formuły", "This formula cannot be read");
        T("error.NothingToDo", "Nie ma tu nic do zrobienia", "There is nothing to do here");
        T("error.NotLoaded", "Arkusz jeszcze się wczytuje", "The sheet is still loading");
        T("error.readOnly", "Plik jest zablokowany do edycji", "The file is locked for editing");
        T("error.Structure", "Struktura skoroszytu jest zablokowana: arkuszy nie można dodawać, usuwać ani zmieniać. Odblokujesz ją na karcie Recenzja, „Chroń skoroszyt”.", "The structure of this workbook is locked: sheets cannot be added, deleted or changed. Unlock it under Review, Protect workbook.");
        T("error.Protected", "Ten arkusz jest chroniony, a ta zmiana nie jest na nim dozwolona", "This sheet is protected, and this change is not allowed on it");
        T("error.protected", "Ten arkusz jest chroniony", "This sheet is protected");
        T("error.name", "Nie ma takiego zakresu ani nazwy", "There is no such range or name");
        T("error.flash", "Nie widać wzoru. Wpisz obok danych jeszcze jeden lub dwa przykłady.", "No pattern was found. Write one or two more examples beside your data.");
        T("error.paste", "Schowek nie zawiera niczego do wklejenia", "The clipboard holds nothing to paste");
        T("error.chart", "Zaznacz tabelę z liczbami, z których ma powstać wykres", "Select a table with the numbers the chart should show");
        T("error.multi", "Ta operacja nie działa na kilku zakresach naraz", "This does not work with several ranges at once");
        T("error.validation", "Ta wartość nie spełnia warunku ustawionego dla komórki", "This value does not meet the condition set for the cell");
        T("validation.title", "Niedozwolona wartość", "Value not allowed");
        T("validation.keep", "Zostaw mimo to", "Keep it anyway");
        T("validation.retry", "Popraw", "Correct it");
        T("replaceData", "Zastąpić zawartość komórek w miejscu docelowym?", "Replace the content of the cells there?");
        T("replaceData.yes", "Zastąp", "Replace");
        T("deleteSheet", "Usunąć arkusz „{0}”? Można to cofnąć (Ctrl+Z).", "Delete the sheet “{0}”? It can be undone (Ctrl+Z).");
        T("mergeLoses", "Zostanie tylko wartość z lewej górnej komórki.", "Only the value of the top left cell will stay.");
        T("goto", "Przejdź do", "Go to");
        T("goto.hint", "Adres, zakres lub nazwa", "Address, range or name");
        T("error.Pivot", "Nie można zmienić części tabeli przestawnej. Całą można przenieść lub usunąć na karcie „Analiza tabeli przestawnej”", "A part of a pivot table cannot be changed. The whole one can be moved or deleted on the tab “PivotTable Analyze”");
        return d;
    }
}
