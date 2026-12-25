namespace BetterNotepad.Sheet.Formulas;

public sealed partial class ErrorExplainer
{
    private string Describe(Node part, CellError error, CellAddress at, bool pl)
    {
        string T(string english, string polish) => pl ? polish : english;
        string Print(Node n) => FormulaText.Print(n, Locale(pl), at.Row, at.Column);
        var call = part as CallNode;
        var name = call?.Function is { } f ? pl ? f.PolishName : f.Name : call?.Name ?? "";
        var a = call?.Arguments ?? [];

        if (part is ErrorNode)
            return error == CellError.Ref
                ? T("The formula refers to cells that no longer exist (their row, column or sheet was deleted).", "Formuła odwołuje się do komórek, których już nie ma (usunięto ich wiersz, kolumnę albo arkusz).")
                : T($"The error {Error(error, pl)} stands in the formula itself.", $"Błąd {Error(error, pl)} jest wpisany w samej formule.");

        if (call?.Function is { Outside: not Outside.No and var outside })
            return outside switch
            {
                Outside.Internet => T($"{name} needs the internet. This program makes no connections, so it keeps the result Excel stored, if there is one.", $"{name} potrzebuje internetu. Ten program nie nawiązuje połączeń, więc zostawia wynik zapisany przez Excela, jeśli jakiś był."),
                Outside.Language => T($"{name} works only in the Thai or Japanese version of Office.", $"{name} działa tylko w tajskiej albo japońskiej wersji Office."),
                Outside.Cube => T($"{name} asks a data cube on a server. This program makes no connections, so it keeps the result Excel stored, if there is one.", $"{name} pyta moduł danych na serwerze. Ten program nie nawiązuje połączeń, więc zostawia wynik zapisany przez Excela, jeśli jakiś był."),
                _ => T($"{name} takes its data from a file or another program. It is not computed here; the result Excel stored stays, if there is one.", $"{name} bierze dane z pliku albo innego programu. Tutaj nie jest liczona; wynik zapisany przez Excela zostaje, jeśli jakiś był."),
            };

        switch (error)
        {
            case CellError.Div0: return DivisionByZero();
            case CellError.NA: return NotFound();
            case CellError.Name: return UnknownName();
            case CellError.Ref: return NoSuchCells();
            case CellError.Value: return WrongKind();
            case CellError.Num: return ImpossibleNumber();
            case CellError.Null:
                return part is BinaryNode { Code: ' ' } b
                    ? T($"The ranges {Print(b.Left)} and {Print(b.Right)} have no cell in common; did you mean to put a separator between them instead of a space?",
                        $"Zakresy {Print(b.Left)} i {Print(b.Right)} nie mają wspólnych komórek; może zamiast spacji miał być między nimi średnik?")
                    : T("The ranges in the formula have no cell in common.", "Zakresy w formule nie mają wspólnych komórek.");
            case CellError.Spill: return NoRoom();
            case CellError.Calc:
                if (name.Length > 0 && call!.Name == "FILTER") return T("FILTER found no row that meets the condition; a third argument can say what to show then.", $"{name}: żaden wiersz nie spełnia warunku; trzeci argument może określić, co wtedy pokazać.");
                if (call?.Name == "LAMBDA") return T("LAMBDA only defines a function; put the values for it in parentheses behind it.", "LAMBDA tylko definiuje funkcję; wartości dla niej podaj za nią w nawiasach.");
                return T("The result would be an empty table, which a cell cannot show.", "Wynikiem byłaby pusta tabela, a tego komórka nie pokaże.");
            default: return T("The data for this cell is still being fetched.", "Dane dla tej komórki są jeszcze pobierane.");
        }

        string DivisionByZero()
        {
            Node? divisor = part is BinaryNode { Code: '/' } b ? b.Right : call?.Name is "MOD" or "QUOTIENT" && a.Length > 1 ? a[1] : null;
            if (divisor is not null)
            {
                if (One(divisor) is { } cell)
                    return _source.Value(cell.Sheet, cell.Row, cell.Column).IsEmpty ? T($"Division by zero: cell {Cell(cell)} is empty.", $"Dzielenie przez zero: komórka {Cell(cell)} jest pusta.")
                        : T($"Division by zero: cell {Cell(cell)} is 0.", $"Dzielenie przez zero: w komórce {Cell(cell)} jest 0.");
                return divisor is NumberNode ? T("Division by zero.", "Dzielenie przez zero.") : T($"Division by zero: {Print(divisor)} gives 0.", $"Dzielenie przez zero: {Print(divisor)} daje 0.");
            }
            if (call?.Name is "AVERAGEIF" or "AVERAGEIFS") return T($"{name} has nothing to average: no cell with a number meets the condition.", $"{name} nie ma z czego policzyć średniej: żadna komórka z liczbą nie spełnia warunku.");
            if (call?.Name is "AVERAGE" or "AVERAGEA" or "DAVERAGE" or "SUBTOTAL" or "AGGREGATE" && Ranges() is { Length: > 0 } where)
                return T($"{name} has nothing to average: there are no numbers in {where}.", $"{name} nie ma z czego policzyć średniej: w {where} nie ma liczb.");
            if (a.Length is 1 or 2 && Given() is { Length: > 0 } given) return T($"{name} has no result for {given}: it would have to divide by zero.", $"{name} nie ma wyniku dla {given}: trzeba by dzielić przez zero.");
            if (name.Length > 0) return T($"{name} has too few numbers to work with, or they are all the same.", $"{name} ma za mało liczb do obliczeń albo wszystkie są takie same.");
            return T("The formula divides by zero.", "Formuła dzieli przez zero.");
        }

        string NotFound()
        {
            switch (call?.Name)
            {
                case "NA": return T("The formula says on purpose that there is no value (function NA).", $"Formuła celowo zgłasza brak wartości (funkcja {name}).");
                case "VLOOKUP" or "HLOOKUP" or "MATCH" or "XMATCH" or "XLOOKUP" or "LOOKUP" when a.Length > 1:
                {
                    var sought = Value(a[0]);
                    if (sought.Kind == ValueKind.Array) sought = sought.Array[0, 0];
                    var range = Where(a[1]);
                    var (en, po) = call.Name switch { "VLOOKUP" => ("the first column of ", "pierwszej kolumnie zakresu "), "HLOOKUP" => ("the first row of ", "pierwszym wierszu zakresu "), _ => ("", "zakresie ") };
                    if (sought.IsEmpty) return T($"{name} has nothing to look for: {Print(a[0])} is empty.", $"{name} nie wie, czego szukać: {Print(a[0])} jest puste.");
                    var head = T($"{name} did not find {Quoted(sought, pl)} in {en}{range}", $"{name} nie znalazło wartości {Quoted(sought, pl)} w {po}{range}");
                    if (Almost(sought, a[1], call.Name) is { } near)
                        return head + (near.Spaces ? T($"; cell {Cell(near.At)} is the same but for spaces.", $"; komórka {Cell(near.At)} różni się tylko spacjami.")
                            : sought.Kind == ValueKind.Number ? T($"; in cell {Cell(near.At)} the number is stored as text.", $"; w komórce {Cell(near.At)} ta liczba jest zapisana jako tekst.")
                            : T($"; in cell {Cell(near.At)} it is a number, here it is text.", $"; w komórce {Cell(near.At)} jest to liczba, a szukany jest tekst."));
                    var closest = call.Name switch { "VLOOKUP" or "HLOOKUP" => a.Length < 4 || IsTrue(Value(a[3])), "MATCH" => a.Length < 3 || Value(a[2]).Number != 0, "LOOKUP" => true, _ => false };
                    return head + (closest ? T(": without an exact match every value there is larger, or the list is not sorted.", ": bez dokładnego dopasowania wszystkie wartości są tam większe albo lista nie jest posortowana.") : ".");
                }
                case "TEXTBEFORE" or "TEXTAFTER" when a.Length > 1:
                    return T($"{name} did not find {Quoted(Value(a[1]), pl)} in {Quoted(Value(a[0]), pl)}{(a.Length > 2 ? " often enough" : "")}.", $"{name} nie znalazło {Quoted(Value(a[1]), pl)} w {Quoted(Value(a[0]), pl)}{(a.Length > 2 ? " tyle razy, ile trzeba" : "")}.");
                case "IFS" or "SWITCH": return T($"{name}: none of the cases fits, and there is no value for the rest.", $"{name}: żaden z przypadków nie pasuje, a nie podano wartości na pozostałe.");
                case "FORMULATEXT" when a.Length > 0: return T($"There is no formula in {Where(a[0])}.", $"W {Where(a[0])} nie ma formuły.");
                default:
                    if (name.Length > 0) return T($"{name} finds no value to give: the lists have different lengths or nothing fits.", $"{name} nie ma wartości do podania: listy mają różną długość albo nic nie pasuje.");
                    return T("The ranges in the formula have different sizes, so some values have no counterpart.", "Zakresy w formule mają różną wielkość, więc części wartości brakuje pary.");
            }
        }

        string UnknownName()
        {
            if (call is { Function: null })
            {
                var similar = Similar(call.Name, pl);
                return similar is null ? T($"There is no function {call.Name}.", $"Nie ma funkcji {call.Name}.") : T($"There is no function {call.Name}; did you mean {similar}?", $"Nie ma funkcji {call.Name}; czy chodziło o {similar}?");
            }
            if (part is NameNode n)
            {
                if (FunctionLibrary.Find(n.Name) is not null) return T($"{n.Name} is a function and needs parentheses: {n.Name}(…).", $"{n.Name} to funkcja i wymaga nawiasów: {n.Name}(…).");
                return T($"The name {n.Name} is not known; text has to stand in quotation marks: \"{n.Name}\".", $"Nazwa {n.Name} nie jest znana; tekst musi być w cudzysłowie: \"{n.Name}\".");
            }
            return T("The formula uses a name that is not known.", "Formuła używa nazwy, która nie jest znana.");
        }

        string NoSuchCells()
        {
            switch (part)
            {
                case RefNode { Ref.Book: not null }: return T("The formula reads another workbook, which is not open here.", "Formuła czyta inny skoroszyt, który nie jest tu otwarty.");
                case RefNode { Ref: { Kind: not RefKind.Invalid, Sheet: { } sheet } } when _source.SheetIndex(sheet) < 0: return T($"There is no sheet {sheet}.", $"Nie ma arkusza {sheet}.");
                case RefNode: return T("The formula refers to cells that no longer exist (their row, column or sheet was deleted).", "Formuła odwołuje się do komórek, których już nie ma (usunięto ich wiersz, kolumnę albo arkusz).");
                case StructuredNode s:
                    var table = s.Table is null ? _source.TableAt(at.Sheet, at.Row, at.Column) : _source.TableByName(s.Table);
                    if (table is null) return T($"There is no table {s.Table}.", $"Nie ma tabeli {s.Table}.");
                    var missing = new[] { s.FirstColumn, s.LastColumn }.FirstOrDefault(c => c is not null && !table.Columns.Contains(c, StringComparer.OrdinalIgnoreCase));
                    return missing is null ? T($"The table {table.Name} does not have the part {Print(s)}.", $"Tabela {table.Name} nie ma części {Print(s)}.") : T($"The table {table.Name} has no column {missing}.", $"Tabela {table.Name} nie ma kolumny {missing}.");
            }
            if (call?.Name is "VLOOKUP" or "HLOOKUP" && a.Length > 2 && Eval(a[1]).Ref is { Areas: [var area] })
            {
                var (wanted, size) = (Shown(Value(a[2]), pl), call.Name == "VLOOKUP" ? area.Range.Columns : area.Range.Rows);
                return call.Name == "VLOOKUP" ? T($"{name} should give column {wanted}, but {Range(area)} has only {size}.", $"{name} ma podać kolumnę nr {wanted}, a zakres {Range(area)} ma ich tylko {size}.")
                    : T($"{name} should give row {wanted}, but {Range(area)} has only {size}.", $"{name} ma podać wiersz nr {wanted}, a zakres {Range(area)} ma ich tylko {size}.");
            }
            if (call?.Name == "INDEX" && Eval(a[0]).Ref is { Areas: [var block, ..] })
                return T($"{name} asks for a place outside {Range(block)}, which has {block.Range.Rows} × {block.Range.Columns} cells (rows × columns).", $"{name} wskazuje miejsce poza zakresem {Range(block)}, który ma {block.Range.Rows} × {block.Range.Columns} komórek (wiersze × kolumny).");
            if (call?.Name == "OFFSET") return T($"{name} leads beyond the edge of the sheet.", $"{name} wychodzi poza krawędź arkusza.");
            if (call?.Name == "INDIRECT") return T($"{name}: {Quoted(Value(a[0]), pl)} is no address of a cell.", $"{name}: {Quoted(Value(a[0]), pl)} nie jest adresem komórki.");
            return T("The formula refers to cells that do not exist.", "Formuła odwołuje się do komórek, które nie istnieją.");
        }

        string WrongKind()
        {
            if (part is BinaryNode b)
                foreach (var side in new[] { b.Left, b.Right })
                {
                    if (IsRange(side, out var wide)) return TooMany(wide);
                    if (Value(side) is { Kind: ValueKind.Text } v && !_evaluator.TryNumber(v.Text, out _) && b.Code is '+' or '-' or '*' or '/' or '^') return NoNumber(side, v);
                }
            if (part is UnaryNode u && Value(u.Operand) is { Kind: ValueKind.Text } t) return NoNumber(u.Operand, t);
            if (part is not CallNode && IsRange(part, out var range)) return TooMany(range);
            if (call?.Name is "FIND" or "SEARCH" or "FINDB" or "SEARCHB" && a.Length > 1)
                return T($"{name} did not find {Quoted(Value(a[0]), pl)} in {Quoted(Value(a[1]), pl)}.", $"{name} nie znalazło {Quoted(Value(a[0]), pl)} w {Quoted(Value(a[1]), pl)}.");
            if (call?.Name is "DATEVALUE" or "TIMEVALUE") return T($"{name} cannot read {Quoted(Value(a[0]), pl)} as a date or time.", $"{name} nie potrafi odczytać {Quoted(Value(a[0]), pl)} jako daty ani godziny.");
            if (call?.Name == "VALUE") return T($"{name} cannot read {Quoted(Value(a[0]), pl)} as a number.", $"{name} nie potrafi odczytać {Quoted(Value(a[0]), pl)} jako liczby.");
            if (call?.Name == "CHOOSE" && Value(a[0]) is { Kind: ValueKind.Number } choice) return T($"{name} should give item {Shown(choice, pl)}, but there are only {a.Length - 1}.", $"{name} ma podać pozycję nr {Shown(choice, pl)}, a jest ich tylko {a.Length - 1}.");
            if (call?.Name is "SUMIFS" or "COUNTIFS" or "AVERAGEIFS" or "MINIFS" or "MAXIFS" or "SUMPRODUCT")
            {
                var sizes = a.Select(Eval).Where(o => o.Ref is { Areas.Length: 1 }).Select(o => o.Ref!.Areas[0]).ToList();
                if (sizes.FindIndex(x => (x.Range.Rows, x.Range.Columns) != (sizes[0].Range.Rows, sizes[0].Range.Columns)) is > 0 and var odd)
                    return T($"{name} needs ranges of the same size, but {Range(sizes[0])} and {Range(sizes[odd])} differ.", $"{name} wymaga zakresów tej samej wielkości, a {Range(sizes[0])} i {Range(sizes[odd])} się różnią.");
            }
            if (call?.Function is { } def)
                for (var i = 0; i < a.Length; i++)
                    if (def.Spec[Math.Min(i, def.Spec.Length - 1)] is 'S' or 'C' or 'W')
                    {
                        if (IsRange(a[i], out var many)) return TooMany(many);
                        // A text where the catalog's functions of numbers and dates expect none.
                        if (Value(a[i]) is { Kind: ValueKind.Text } v && !_evaluator.TryNumber(v.Text, out _) && FunctionCatalog.Find(def.Name)?.Category is not (FunctionCategory.Text or FunctionCategory.Lookup or FunctionCategory.Information or FunctionCategory.Database))
                            return NoNumber(a[i], v);
                    }
            if (Given() is { Length: > 0 } given) return T($"{name} cannot work with {given}: something of another kind is needed.", $"{name} nie umie użyć tego, co dostało ({given}); potrzebne jest coś innego rodzaju.");
            return name.Length > 0 ? T($"{name} got something it cannot use, for example text instead of a number.", $"{name} dostało coś, czego nie umie użyć, na przykład tekst zamiast liczby.")
                : T("The formula calculates with something that is no number.", "Formuła liczy na czymś, co nie jest liczbą.");
        }

        string NoNumber(Node source, in CellValue v) => source is TextNode ? T($"A number is needed here, but {Quoted(v, pl)} is text.", $"Potrzebna jest tu liczba, a {Quoted(v, pl)} to tekst.") : One(source) is { } cell
            ? T($"A number is needed here, but cell {Cell(cell)} holds the text {Quoted(v, pl)}.", $"Potrzebna jest tu liczba, a komórka {Cell(cell)} zawiera tekst {Quoted(v, pl)}.")
            : T($"A number is needed here, but {Print(source)} is the text {Quoted(v, pl)}.", $"Potrzebna jest tu liczba, a {Print(source)} to tekst {Quoted(v, pl)}.");

        string TooMany(in Area range) => T($"One cell is needed here, but {Range(range)} is a whole range.", $"Potrzebna jest tu jedna komórka, a {Range(range)} to cały zakres.");

        string ImpossibleNumber()
        {
            switch (call?.Name)
            {
                case "SQRT" or "SQRTPI": return T($"There is no square root of a negative number ({Shown(Value(a[0]), pl)}).", $"Nie ma pierwiastka z liczby ujemnej ({Shown(Value(a[0]), pl)}).");
                case "LN" or "LOG" or "LOG10": return T($"A logarithm exists only for numbers above 0, not for {Shown(Value(a[0]), pl)}.", $"Logarytm istnieje tylko dla liczb większych od 0, a nie dla {Shown(Value(a[0]), pl)}.");
                case "IRR" or "XIRR" or "RATE" or "YIELD" or "ODDFYIELD": return T($"{name} found no rate that fits; there have to be both payments in and out, or another first guess helps.", $"{name} nie znalazło pasującej stopy; potrzebne są i wpłaty, i wypłaty, albo pomoże inna wartość początkowa.");
                case "LARGE" or "SMALL": return T($"{name} asks for place {Shown(Value(a[1]), pl)}, but there are fewer numbers.", $"{name} pyta o miejsce {Shown(Value(a[1]), pl)}, a liczb jest mniej.");
                case "DATEDIF": return T($"{name}: the first date is later than the second.", $"{name}: pierwsza data jest późniejsza niż druga.");
            }
            if (part is BinaryNode { Code: '^' } or CallNode { Name: "POWER" }) return T("This power does not exist or is too large a number.", "Taka potęga nie istnieje albo jest zbyt dużą liczbą.");
            if (Given() is { Length: > 0 } given) return T($"{name} has no result for {given}: a number is outside of what it can work with, or the result is too large.", $"{name} nie ma wyniku dla {given}: któraś liczba jest spoza dozwolonego zakresu albo wynik byłby zbyt duży.");
            return name.Length > 0 ? T($"{name} got a number outside of what it can work with, or the result is too large.", $"{name} dostało liczbę spoza dozwolonego zakresu albo wynik jest zbyt duży.")
                : T("The result is too large a number.", "Wynik jest zbyt dużą liczbą.");
        }

        string NoRoom()
        {
            if (_engine?.WantedCells(at.Sheet, at.Row, at.Column) is { } wanted)
            {
                CellAddress? blocking = null;
                _source.ForEach(at.Sheet, wanted, (int r, int c, in CellValue _) =>
                {
                    if (blocking is null && (r != at.Row || c != at.Column)) blocking = new CellAddress(at.Sheet, r, c);
                });
                if (blocking is { } cell) return T($"The result needs the cells {Range(new Area(at.Sheet, wanted))}, but {Cell(cell)} is not empty.", $"Wynik potrzebuje komórek {Range(new Area(at.Sheet, wanted))}, a {Cell(cell)} nie jest pusta.");
            }
            return T("The result needs several cells, and they are not empty or lie beyond the edge of the sheet.", "Wynik potrzebuje kilku komórek, a one nie są puste albo leżą poza krawędzią arkusza.");
        }

        // ---- words for parts of the formula ----

        CellAddress? One(Node n)
        {
            while (n is ParenNode p) n = p.Inner;
            return n is RefNode or NameNode or StructuredNode && Eval(n).Ref is { IsSingleCell: true } r ? new CellAddress(r.Areas[0].Sheet, r.Areas[0].Range.Top, r.Areas[0].Range.Left) : null;
        }

        bool IsRange(Node n, out Area area)
        {
            area = default;
            while (n is ParenNode p) n = p.Inner;
            if (_evaluator.ArrayMode || n is not (RefNode or NameNode or StructuredNode) || Eval(n).Ref is not { Areas: [var one] } || one.Range.IsSingle) return false;
            area = one;
            return Value(n) is { Kind: ValueKind.Error, Error: CellError.Value };
        }

        // The single values a function got: "2; -1".
        string Given()
        {
            if (name.Length == 0) return "";
            var values = a.Where(n => n is not MissingNode).Select(n => IsRange(n, out _) || Eval(n) is { Ref.IsSingleCell: false } ? CellValue.Empty : Value(n)).Where(v => v.Kind is ValueKind.Number or ValueKind.Text or ValueKind.Bool).Take(4).ToList();
            return string.Join("; ", values.Take(3).Select(v => Quoted(v, pl))) + (values.Count > 3 ? "…" : "");
        }

        string Ranges() => string.Join(", ", a.Select(Eval).Where(o => o.Ref is not null).SelectMany(o => o.Ref!.Areas).Take(3).Select(Range));

        string Where(Node n) => Eval(n).Ref is { Areas: [var one] } ? Range(one) : Print(n);
    }

    private string Cell(CellAddress a) => Prefix(a.Sheet) + new CellRef(a.Row, a.Column);

    private string Range(Area a)
    {
        var r = a.Range;
        if (r.Top == 0 && r.Bottom == CellRef.MaxRows - 1) return Prefix(a.Sheet) + CellRef.ColumnName(r.Left) + ":" + CellRef.ColumnName(r.Right);
        return Prefix(a.Sheet) + (r.Left == 0 && r.Right == CellRef.MaxColumns - 1 ? $"{r.Top + 1}:{r.Bottom + 1}" : r.ToString());
    }

    private string Prefix(int sheet) => sheet == _home ? "" : ReferenceText.Prefix(null, _source.SheetName(sheet), null);

    private static string Error(CellError e, bool pl) => CellValue.ErrorText(e, pl);

    private string Shown(in CellValue v, bool pl) => v.Kind switch
    {
        ValueKind.Number => Values.NumberText(v.Number, _options.DecimalSeparator), ValueKind.Bool => v.Bool ? pl ? "PRAWDA" : "TRUE" : pl ? "FAŁSZ" : "FALSE", ValueKind.Error => Error(v.Error, pl),
        ValueKind.Array => Shown(v.Array[0, 0], pl), _ => v.Kind == ValueKind.Text ? v.Text.Length > 40 ? v.Text[..40].TrimEnd() + "…" : v.Text : "",
    };

    private string Quoted(in CellValue v, bool pl) => v.Kind is ValueKind.Text or ValueKind.Empty ? pl ? $"„{Shown(v, true)}”" : $"“{Shown(v, false)}”" : Shown(v, pl);

    /// <summary>A cell that would have matched but for spaces around it or because one is a number and the other a text.</summary>
    private (CellAddress At, bool Spaces)? Almost(CellValue sought, Node where, string function)
    {
        if (Eval(where).Ref is not { Areas: [var area] }) return null;
        var line = function switch { "VLOOKUP" => area.Range with { Right = area.Range.Left }, "HLOOKUP" => area.Range with { Bottom = area.Range.Top }, _ => area.Range };
        var text = sought.Kind == ValueKind.Text ? Bare(sought.Text) : null;
        double number = 0;
        var numeric = sought.Kind == ValueKind.Number || text is not null && _evaluator.TryNumber(text, out number);
        if (sought.Kind == ValueKind.Number) number = sought.Number;
        (CellAddress, bool)? found = null;
        var left = MaxCells;
        _source.ForEach(area.Sheet, line, (int r, int c, in CellValue v) =>
        {
            if (found is not null || left-- <= 0) return;
            if (text is not null && v.Kind == ValueKind.Text && Bare(v.Text).Equals(text, StringComparison.OrdinalIgnoreCase)) found = (new CellAddress(area.Sheet, r, c), true);
            else if (numeric && v.Kind != sought.Kind && (v.Kind == ValueKind.Number ? v.Number == number : v.Kind == ValueKind.Text && _evaluator.TryNumber(v.Text, out var d) && d == number)) found = (new CellAddress(area.Sheet, r, c), false);
        });
        return found;

        static string Bare(string s) => string.Join(' ', s.Split((char[])[' ', '\u00A0', '\t'], StringSplitOptions.RemoveEmptyEntries));
    }

    /// <summary>The function whose name comes closest to a mistyped one, in the language asked for.</summary>
    private static string? Similar(string typed, bool pl)
    {
        typed = typed.ToUpperInvariant();
        FunctionDef? best = null;
        var least = Math.Max(1, typed.Length / 3) + 1;
        foreach (var f in FunctionLibrary.All)
            foreach (var name in (string[])[f.Name, f.PolishName])
            {
                var d = Distance(typed, name, least);
                // Of equally close ones the more usual, which is the shorter.
                if (d < least || d == least && best is not null && name.Length < (pl ? best.PolishName : best.Name).Length) (best, least) = (f, d);
            }
        return best is null ? null : pl ? best.PolishName : best.Name;
    }

    /// <summary>Letters to change, add or leave out to get from one word to the other; Polish letters are taken for their plain ones.</summary>
    private static int Distance(string a, string b, int limit)
    {
        if (Math.Abs(a.Length - b.Length) > limit) return limit + 1;
        a = Plain(a);
        b = Plain(b);
        var row = new int[b.Length + 1];
        for (var j = 0; j <= b.Length; j++) row[j] = j;
        for (var i = 1; i <= a.Length; i++)
        {
            var corner = row[0];
            row[0] = i;
            for (var j = 1; j <= b.Length; j++)
            {
                var above = row[j];
                row[j] = Math.Min(Math.Min(above, row[j - 1]) + 1, corner + (a[i - 1] == b[j - 1] ? 0 : 1));
                corner = above;
            }
        }
        return row[b.Length];

        static string Plain(string s) => s.Replace('Ą', 'A').Replace('Ć', 'C').Replace('Ę', 'E').Replace('Ł', 'L').Replace('Ń', 'N').Replace('Ó', 'O').Replace('Ś', 'S').Replace('Ź', 'Z').Replace('Ż', 'Z');
    }
}
