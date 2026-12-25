namespace BetterNotepad.Sheet.Wpf;

/// <summary>Texts of the small notes over the sheet: conversions, numbers stored as text, pasted text, errors, merged cells.</summary>
public static partial class SheetTexts
{
    private static void Comforts(Action<string, string, string> T)
    {
        // objects
        T("picture.replace", "Zamień obraz…", "Replace picture…");
        T("picture.crop", "Przytnij", "Crop");
        T("picture.reset", "Przywróć oryginał", "Reset to the original");
        T("object.text", "Edytuj tekst", "Edit text");
        T("object.fit", "Dopasuj kształt do tekstu", "Resize shape to fit text");
        T("text.paste.match", "Dopasuj do otoczenia", "Match the surroundings");
        T("text.paste.keep", "Zachowaj wygląd", "Keep the look");
        T("text.selectAll", "Zaznacz cały tekst", "Select all text");
        T("error.textLink", "Ten tekst pochodzi z komórki {0}. Zmień go w tej komórce.", "This text comes from cell {0}. Change it in that cell.");
        T("object.right", "Obróć w prawo o 90°", "Rotate right 90°");
        T("object.left", "Obróć w lewo o 90°", "Rotate left 90°");
        T("object.flipH", "Odbij w poziomie", "Flip horizontally");
        T("object.flipV", "Odbij w pionie", "Flip vertically");
        T("object.lock", "Zachowaj proporcje", "Keep the proportions");
        T("object.alt", "Tekst alternatywny…", "Alternative text…");

        // reviewing
        T("talk", "Rozmowa — {0}", "Conversation — {0}");
        T("talk.answer", "Odpowiedź", "Answer");
        T("talk.done", "Sprawa załatwiona", "Resolved");
        T("talk.unsigned", "Bez podpisu w pliku znajdzie się słowo „Autor”. Ctrl+Enter zapisuje.", "Unsigned, the file will say “Author”. Ctrl+Enter saves.");
        T("talk.delete", "Usuń rozmowę", "Delete conversation");
        T("talk.deleteAnswer", "Usuń", "Delete");
        T("comment.answer", "Odpowiedz…", "Answer…");
        T("comment.keep", "Pokazuj notatkę na stałe", "Keep the note in view");
        T("circles.none", "Wszystkie wartości spełniają warunki", "All values meet their conditions");
        T("stats", "Statystyka skoroszytu", "Workbook statistics");
        T("stats.sheet", "Ten arkusz", "This sheet");
        T("stats.book", "Skoroszyt", "Workbook");
        T("stats.sheets", "Arkusze", "Sheets");
        T("stats.end", "Ostatnia komórka", "Last cell in use");
        T("stats.cells", "Wypełnione komórki", "Cells with content");
        T("stats.formulas", "Formuły", "Formulas");
        T("stats.tables", "Tabele", "Tables");
        T("stats.charts", "Wykresy", "Charts");
        T("stats.pictures", "Obrazy i kształty", "Pictures and shapes");
        T("stats.notes", "Notatki i rozmowy", "Notes and conversations");
        T("spell", "Pisownia — {0}", "Spelling — {0}");
        T("spell.unknown", "Nieznane słowo: {0}", "Unknown word: {0}");
        T("spell.suggestions", "Propozycje", "Suggestions");
        T("spell.with", "Zamień na", "Change to");
        T("spell.change", "Zmień", "Change");
        T("spell.skip", "Pomiń", "Skip");
        T("spell.all", "Pomijaj wszędzie", "Skip everywhere");
        T("spell.learn", "Dodaj do słownika", "Add to the dictionary");
        T("spell.fine", "Pisownia: nie znaleziono błędów", "Spelling: no mistakes found");
        T("spell.done", "Pisownia: sprawdzono wszystkie teksty", "Spelling: all texts checked");
        T("style.new", "Nowy styl komórki", "New cell style");
        T("style.name", "Styl {0}", "Style {0}");
        T("style.note", "Styl przejmie wygląd komórki {0}. Zaznacz, co ma ustawiać:", "The style takes the look of cell {0}. Choose what it sets:");
        T("error.HasNote", "Ta komórka ma już notatkę", "This cell has a note already");
        T("error.HasComment", "Ta komórka ma już rozmowę", "This cell has a conversation already");

        T("chip.close", "Zamknij", "Close");
        T("chip.restore", "Przywróć", "Restore");
        T("chip.changed.date", "Zamieniono na datę", "Changed to a date");
        T("chip.changed.time", "Zamieniono na godzinę", "Changed to a time");
        T("chip.changed.percent", "Zamieniono na procent", "Changed to a percentage");
        T("chip.changed.currency", "Zamieniono na kwotę", "Changed to an amount");
        T("chip.changed.fraction", "Zamieniono na ułamek", "Changed to a fraction");
        T("chip.changed.scientific", "Zamieniono na zapis naukowy", "Changed to scientific notation");
        T("chip.changed.logical", "Zamieniono na wartość logiczną", "Changed to a logical value");
        T("chip.changed.number", "Zamieniono na liczbę", "Changed to a number");
        T("chip.kept", "Zostawiono jak wpisano", "Kept as typed");
        T("chip.take.date", "Zamień na datę", "Change to a date");
        T("chip.take.time", "Zamień na godzinę", "Change to a time");
        T("chip.take.percent", "Zamień na procent", "Change to a percentage");
        T("chip.take.currency", "Zamień na kwotę", "Change to an amount");
        T("chip.take.fraction", "Zamień na ułamek", "Change to a fraction");
        T("chip.take.scientific", "Zamień na zapis naukowy", "Change to scientific notation");
        T("chip.take.logical", "Zamień na wartość logiczną", "Change to a logical value");
        T("chip.take.number", "Zamień na liczbę", "Change to a number");
        T("chip.changed.values.one", "Zamieniono {0} wartość", "{0} value changed");
        T("chip.changed.values.few", "Zamieniono {0} wartości", "{0} values changed");
        T("chip.changed.values.many", "Zamieniono {0} wartości", "{0} values changed");
        T("chip.restore.values", "Zostaw jak w źródle", "Keep as in the source");
        T("chip.separator", "Podzielono po: {0}", "Split at: {0}");
        T("chip.separator.none", "Nie podzielono na kolumny", "Not split into columns");
        T("chip.separator.change", "Zmień", "Change");
        T("separator.semicolon", "średnik", "semicolon");
        T("separator.comma", "przecinek", "comma");
        T("separator.tab", "tabulator", "tab");
        T("separator.space", "spacja", "space");
        T("separator.none", "Nie dziel", "Do not split");
        T("chip.text.one", "{0} liczba zapisana jako tekst", "{0} number stored as text");
        T("chip.text.few", "{0} liczby zapisane jako tekst", "{0} numbers stored as text");
        T("chip.text.many", "{0} liczb zapisanych jako tekst", "{0} numbers stored as text");
        T("chip.text.convert", "Zamień na liczby", "Convert to numbers");
        T("convert.done.one", "Zamieniono {0} komórkę", "{0} cell converted");
        T("convert.done.few", "Zamieniono {0} komórki", "{0} cells converted");
        T("convert.done.many", "Zamieniono {0} komórek", "{0} cells converted");
        T("convert.unclear.one", "{0} komórka może znaczyć dwie różne liczby i została zaznaczona", "{0} cell could mean two different numbers and is selected now");
        T("convert.unclear.few", "{0} komórki mogą znaczyć dwie różne liczby i zostały zaznaczone", "{0} cells could mean two different numbers and are selected now");
        T("convert.unclear.many", "{0} komórek może znaczyć dwie różne liczby i zostało zaznaczonych", "{0} cells could mean two different numbers and are selected now");
        T("chip.merged.sort", "Scalone komórki nie pozwalają sortować", "Merged cells are in the way of sorting");
        T("chip.merged.filter", "Scalone komórki: filtr pominie część wierszy", "Merged cells: the filter will miss some rows");
        T("unmergeFill", "Rozłącz i wypełnij", "Unmerge and fill");
        T("centerTitle", "Wyśrodkuj tytuł bez scalania", "Center the title without merging");
        T("error.source", "Pokaż źródło błędu", "Show where the error began");
        T("card.widen", "Poszerz kolumnę", "Widen the column");
    }
}
