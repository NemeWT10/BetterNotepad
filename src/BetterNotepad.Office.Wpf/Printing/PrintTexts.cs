using System.Globalization;

namespace BetterNotepad.Office.Wpf.Printing;

/// <summary>
/// All texts of the print view, Polish and English, for the app to register in its own table; keys start with <see cref="Prefix"/>. Texts
/// with a number have three forms: "key.1", "key.2" (Polish 2-4, 22-24…) and "key.5".
/// </summary>
public static class PrintTexts
{
    public const string Prefix = "print.";

    private static readonly Lazy<Dictionary<string, (string Pl, string En)>> Table = new(static () =>
    {
        var d = new Dictionary<string, (string Pl, string En)>(StringComparer.Ordinal);
        foreach (var line in Lines.AsSpan().EnumerateLines())
        {
            if (line.IsWhiteSpace() || line[0] == '#') continue;
            int a = line.IndexOf(" | "), b = line.LastIndexOf(" | ");
            d.Add(string.Concat(Prefix, line[..a]), (line[(a + 3)..b].ToString(), line[(b + 3)..].ToString()));
        }
        return d;
    });

    public static IReadOnlyDictionary<string, (string Pl, string En)> All => Table.Value;

    /// <summary>key | Polish | English</summary>
    private const string Lines = """
        # the panel
        title | Drukowanie | Print
        close | Wróć do dokumentu | Back to the document
        do | Drukuj | Print
        pdf | Zapisz PDF | Save as PDF
        cancel | Anuluj | Cancel
        sending | Drukowanie: strona {0} z {1} | Printing: page {0} of {1}
        saving | Zapisywanie PDF: strona {0} z {1} | Saving PDF: page {0} of {1}
        failed | Nie udało się wydrukować: {0} | Could not print: {0}
        failed.pdf | Nie udało się zapisać PDF: {0} | Could not save the PDF: {0}
        sent | Wysłano do drukarki | Sent to the printer
        page.of | {0} z {1} | {0} of {1}
        page.next | Następna strona | Next page
        page.previous | Poprzednia strona | Previous page
        preview | Podgląd strony | Page preview
        working | Układam strony… | Laying out pages…
        nothing | Nie ma nic do wydrukowania | There is nothing to print
        nothing.why | W tym zakresie nie ma żadnych danych. | There is no data in this range.

        # the job
        printer | Drukarka | Printer
        printer.usual | Domyślna drukarka | Default printer
        printer.none | Brak drukarek | No printers
        printer.more | Więcej ustawień drukarki… | More printer settings…
        copies | Kopie | Copies
        copies.fewer | Mniej kopii | Fewer copies
        copies.more | Więcej kopii | More copies
        range | Strony | Pages
        range.all | Wszystkie | All
        range.hint | np. 1-3, 5 | e.g. 1-3, 5
        gray | Czarno-biało | Black and white

        # what
        what | Co drukować | What to print
        what.sheet | Cały arkusz | The whole sheet
        what.sheet.area | Obszar wydruku {0} | Print area {0}
        what.selection | Zaznaczenie | The selection
        what.table | Tabela {0} | Table {0}
        what.book | Wszystkie arkusze | All sheets
        what.document | Cały dokument | The whole document
        what.page | Bieżąca strona | The current page

        # size
        size | Rozmiar | Size
        size.width | Zmieść szerokość | Fit the width
        size.width.tip | Wszystkie kolumny na jednej stronie, wierszy tyle, ile się zmieści. | All columns on one page, as many pages down as needed.
        size.page | Wszystko na jednej | All on one page
        size.page.tip | Cały zakres na jednej kartce. | The whole range on one sheet of paper.
        size.full | 100% | 100%
        size.full.tip | Bez zmniejszania: tak duże, jak w pliku. | Not made smaller: as large as in the file.
        size.own | Własna skala | Own scale
        size.fixed | {0}×{1} str. | {0}×{1} pages
        two | Dwie strony na kartce | Two pages on a sheet

        # page
        orientation | Orientacja | Orientation
        portrait | Pionowo | Portrait
        landscape | Poziomo | Landscape
        paper | Papier | Paper
        paper.asis | Jak w dokumencie | As in the document
        paper.other | Inny ({0} × {1} cm) | Other ({0} × {1} cm)
        margins | Marginesy | Margins
        margins.normal | Normalne | Normal
        margins.narrow | Wąskie | Narrow
        margins.wide | Szerokie | Wide
        margins.own | Własne | Custom
        margins.tip | Możesz też przeciągnąć linie na podglądzie. | You can also drag the lines on the preview.
        titles | Powtarzaj nagłówek na każdej stronie | Repeat the header on every page
        titles.rows | Powtarzane wiersze: {0} | Repeated rows: {0}
        gridlines | Linie siatki | Gridlines
        headings | Litery kolumn i numery wierszy | Column letters and row numbers
        center | Na środku strony | Centered on the page
        hidden | Drukuj też ukryte | Print hidden ones too
        reset | Przywróć ustawienia | Reset settings

        # the sentence
        pages.1 | {0} strona | {0} page
        pages.2 | {0} strony | {0} pages
        pages.5 | {0} stron | {0} pages
        sheets.1 | {0} arkusz | {0} sheet
        sheets.2 | {0} arkusze | {0} sheets
        sheets.5 | {0} arkuszy | {0} sheets
        copies.1 | {0} kopia | {0} copy
        copies.2 | {0} kopie | {0} copies
        copies.5 | {0} kopii | {0} copies
        rows.1 | {0} wiersz | {0} row
        rows.2 | {0} wiersze | {0} rows
        rows.5 | {0} wierszy | {0} rows
        columns.1 | {0} kolumna | {0} column
        columns.2 | {0} kolumny | {0} columns
        columns.5 | {0} kolumn | {0} columns
        summary.portrait | {0} pionowo | {0} portrait
        summary.landscape | {0} poziomo | {0} landscape
        summary.scale | skala {0}% | scale {0}%
        summary.ranges | {0} i {1} więcej | {0} and {1} more
        leftout.columns.1 | bez {0} kolumny | without {0} column
        leftout.columns.2 | bez {0} kolumn | without {0} columns
        leftout.columns.5 | bez {0} kolumn | without {0} columns
        leftout.rows.1 | bez {0} wiersza | without {0} row
        leftout.rows.2 | bez {0} wierszy | without {0} rows
        leftout.rows.5 | bez {0} wierszy | without {0} rows
        and | {0} i {1} | {0} and {1}

        # findings
        lonely.column | Kolumna {0} trafia na osobną kartkę | Column {0} ends up on a page of its own
        lonely.columns | Kolumny {0} trafiają na osobną kartkę | Columns {0} end up on a page of their own
        lonely.text | Tekst wychodzi na osobną kartkę | Text runs over onto another page
        lonely.text.why | Nic tam nie ma poza końcówką długiego tekstu. | Nothing is there but the end of a long text.
        lonely.fix | Zmieść szerokość | Fit the width
        lonely.why | Po zmieszczeniu szerokości: {0}, litery {1} pkt. | With the width fitted: {0}, letters of {1} pt.
        lonely.row | Ostatni wiersz trafia na osobną stronę | The last row ends up on a page of its own
        lonely.rows.2 | Ostatnie {0} wiersze trafiają na osobną stronę | The last {0} rows end up on a page of their own
        lonely.rows.5 | Ostatnie {0} wierszy trafia na osobną stronę | The last {0} rows end up on a page of their own
        lonely.rows.why | Wystarczy lekko zmniejszyć wydruk: {0}. | Printing slightly smaller is enough: {0}.
        lonely.rows.fix | Zmieść | Make it fit
        empty.1 | {0} strona będzie pusta | {0} page will be empty
        empty.2 | {0} strony będą puste | {0} pages will be empty
        empty.5 | {0} stron będzie pustych | {0} pages will be empty
        empty.value | Daleko od danych coś stoi w komórce {0}. | Something stands far from the data, in cell {0}.
        empty.spaces | W komórce {0} są same spacje. | Cell {0} holds nothing but spaces.
        empty.drawing | Daleko od danych leży obiekt „{0}”. | The object “{0}” lies far from the data.
        empty.drawing.plain | Daleko od danych leży obraz lub kształt. | A picture or shape lies far from the data.
        empty.format | W {0} jest tylko obramowanie lub kolor, bez danych. | {0} has only borders or colors, no data.
        empty.fix | Pomiń puste strony | Leave out empty pages
        small | Tekst będzie bardzo mały: {0} pkt | The text will be very small: {0} pt
        small.turn | Poziomo będzie miał {0} pkt, {1}. | Turned sideways it is {0} pt, {1}.
        small.turn.fix | Obróć poziomo | Turn sideways
        small.spread | Na większej liczbie stron będzie miał {0} pkt, {1}. | Over more pages it is {0} pt, {1}.
        small.spread.fix | Powiększ | Make it larger
        small.columns | Pomoże też pominięcie kolumn: kliknij ich litery. | Leaving out columns helps too: click their letters.
        header | Nagłówek będzie tylko na pierwszej stronie | The header is only on the first page
        header.table | Nagłówek tabeli {0} będzie tylko na pierwszej stronie | The header of table {0} is only on the first page
        header.why | Dane zajmują {0}. | The data takes {0}.
        header.fix | Powtarzaj nagłówek | Repeat the header
        cut.table | Obszar wydruku przecina tabelę {0} | The print area cuts through table {0}
        cut.data | Część danych nie zostanie wydrukowana | Some of the data will not be printed
        cut.why | Poza obszarem wydruku: {0}. | Outside of the print area: {0}.
        cut.fix | Rozszerz obszar | Extend the area
        hidden.why | Ukryte na arkuszu: {0}. | Hidden on the sheet: {0}.
        hidden.title | Ukryte nie zostaną wydrukowane | Hidden ones are not printed
        hidden.fix | Drukuj też ukryte | Print them too

        notes.more.1 | Jeszcze {0} uwaga | {0} more remark
        notes.more.2 | Jeszcze {0} uwagi | {0} more remarks
        notes.more.5 | Jeszcze {0} uwag | {0} more remarks

        # on the sheet
        sheet.break | Podział strony. Przeciągnij, aby zmienić. | Page break. Drag to move it.
        sheet.break.hand | Własny podział strony. Przeciągnij, dwuklik usuwa. | Your page break. Drag to move, double-click to remove.
        sheet.area | Krawędź wydruku. Przeciągnij, aby zmienić. | Edge of the print. Drag to change it.
        sheet.skip.column | Pomiń kolumnę {0} w druku | Leave column {0} out of the print
        sheet.take.column | Drukuj kolumnę {0} | Print column {0}
        sheet.skip.row | Pomiń wiersz {0} w druku | Leave row {0} out of the print
        sheet.take.row | Drukuj wiersz {0} | Print row {0}
        """;
}

/// <summary>The texts of the print view. The app connects <see cref="Text"/> to its PL / EN resources (<see cref="PrintTexts.All"/>); English is the fallback.</summary>
public sealed class PrintLabels
{
    public static PrintLabels English { get; } = new();

    public static PrintLabels Polish { get; } = new() { Text = static key => PrintTexts.All.TryGetValue(key, out var t) ? t.Pl : null, Culture = CultureInfo.GetCultureInfo("pl-PL") };

    /// <summary>Key ("print.do") → text; null = not known.</summary>
    public Func<string, string?> Text { get; init; } = static key => PrintTexts.All.TryGetValue(key, out var t) ? t.En : null;

    /// <summary>For numbers.</summary>
    public CultureInfo Culture { get; init; } = CultureInfo.GetCultureInfo("en-US");

    public string this[string id] => Text(PrintTexts.Prefix + id) ?? id;

    public string Format(string id, params object[] values) => string.Format(Culture, this[id], values);

    /// <summary>The form for a number: 1, 2-4 (but not 12-14), or the rest.</summary>
    public string Count(string id, int n) => Format(id + (n == 1 ? ".1" : n % 10 is >= 2 and <= 4 && n % 100 is < 12 or > 14 ? ".2" : ".5"), n);

    /// <summary>A size of letters: whole or half points.</summary>
    public string Points(double v) => (Math.Round(v * 2) / 2).ToString("0.#", Culture);
}
