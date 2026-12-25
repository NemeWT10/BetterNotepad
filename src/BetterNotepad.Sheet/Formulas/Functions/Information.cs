namespace BetterNotepad.Sheet.Formulas;

internal static partial class FunctionLibrary
{
    /// <summary>What CELL says of a number format: "F2", "C2-", "D1"…; whether it colors negative numbers or puts numbers in parentheses.</summary>
    private static (string Code, bool Color, bool Parentheses) LookOfFormat(Evaluator ev, string format)
    {
        // Text in quotes, escaped characters and padding do not count, only the first section names the kind.
        var plain = new System.Text.StringBuilder();
        for (var i = 0; i < format.Length; i++)
            if (format[i] == '"') i = format.IndexOf('"', i + 1) is >= 0 and var end ? end : format.Length;
            else if (format[i] is '\\' or '_' or '*') i++;
            else plain.Append(format[i]);
        var sections = format.Split(';');
        var color = sections.Length > 1 && System.Text.RegularExpressions.Regex.IsMatch(sections[1], @"\[(?!\$|[<>=hms])[^\]]+\]", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        var parentheses = sections[0].Contains('(');
        var first = System.Text.RegularExpressions.Regex.Replace(plain.ToString().Split(';')[0], @"\[(?!\$|h+\]|m+\]|s+\])[^\]]*\]", "", System.Text.RegularExpressions.RegexOptions.IgnoreCase).ToLowerInvariant();
        var money = format.Split(';')[0] is var f && f.Contains(ev.Options.Polish ? "zł" : "$");
        var letters = string.Concat(first.Where(char.IsLetter));
        string code;
        if (first is "general" or "@" or "" || first.Contains('/') && first.IndexOfAny(['d', 'm', 'y']) < 0) code = "G";
        else if (first.IndexOfAny(['h', 's']) >= 0 && first.IndexOfAny(['d', 'y']) < 0)
            code = first.Contains("am/pm") ? first.Contains('s') ? "D6" : "D7" : first.Contains('s') ? "D8" : "D9";
        else if (first.IndexOfAny(['d', 'y']) >= 0 || letters.StartsWith('m'))
        {
            bool day = first.Contains('d'), month = first.Contains('m'), year = first.Contains('y'), named = first.Contains("mmm");
            code = day && month && year ? letters.StartsWith('y') ? "G" : named || first.Contains('h') ? "D1" : "D4" : day && month ? named ? "D2" : "D5" : month && year ? "D3" : "G";
        }
        else
        {
            var point = first.IndexOf('.');
            var decimals = point < 0 ? 0 : first.Skip(point + 1).TakeWhile(c => c is '0' or '#' or '?').Count();
            code = (first.Contains('%') ? "P" : first.Contains("e+") || first.Contains("e-") ? "S" : money ? "C" : first.Contains(',') ? "," : "F") + decimals;
        }
        return (code + (color ? "-" : "") + (parentheses ? "()" : ""), color, parentheses);
    }

    private static void Is(string name, Func<CellValue, bool> test) => Scalar(name, 1, 1, (_, a) => test(a[0].Value), errors: true);

    static partial void RegisterInformation()
    {
        Is("ISBLANK", v => v.IsEmpty);
        Is("ISERR", v => v.IsError && v.Error != CellError.NA);
        Scalar("ISERROR", 1, 1, (_, a) => a[0].Lambda is null && a[0].Value.IsError, errors: true);
        Is("ISLOGICAL", v => v.Kind == ValueKind.Bool);
        Is("ISNA", v => v.IsError && v.Error == CellError.NA);
        Is("ISNONTEXT", v => v.Kind != ValueKind.Text);
        Is("ISNUMBER", v => v.Kind == ValueKind.Number);
        Is("ISTEXT", v => v.Kind == ValueKind.Text);
        Scalar("ISEVEN", 1, 1, (ev, a) => a[0].Value.Kind == ValueKind.Bool ? CellError.Value : Math.Truncate(ev.Number(a[0].Value)) % 2 == 0);
        Scalar("ISODD", 1, 1, (ev, a) => a[0].Value.Kind == ValueKind.Bool ? CellError.Value : Math.Truncate(ev.Number(a[0].Value)) % 2 != 0);
        Fn("ISREF", 1, 1, "R", (_, a) => a[0].Ref is not null);
        Fn("ISFORMULA", 1, 1, "R", (ev, a) =>
        {
            if (a[0].Ref is not { } r) return CellError.Value;
            var area = r.Areas[0];
            if (!area.Range.IsSingle && ev.ArrayMode)
            {
                var each = ev.NewArray(area.Range.Rows, area.Range.Columns);
                for (var i = 0; i < area.Range.Rows; i++)
                    for (var j = 0; j < area.Range.Columns; j++) each[i, j] = CellValue.Of(ev.Source.Formula(area.Sheet, area.Range.Top + i, area.Range.Left + j) is not null);
                return each;
            }
            return ev.Source.Formula(area.Sheet, area.Range.Top, area.Range.Left) is not null;
        });
        Fn("NA", 0, 0, "S", (_, _) => CellError.NA);
        Fn("N", 1, 1, "R", (ev, a) =>
        {
            var v = a[0].Ref is { } r ? ev.Cell(r.Areas[0].Sheet, r.Areas[0].Range.Top, r.Areas[0].Range.Left) : a[0].Value;
            return ev.Map(v, x => x.Kind switch { ValueKind.Number or ValueKind.Bool => CellValue.Of(x.Number), ValueKind.Error => x, _ => CellValue.Of(0.0) });
        });
        Scalar("ERROR.TYPE", 1, 1, (_, a) =>
        {
            var v = a[0].Value;
            if (a[0].Lambda is not null || !v.IsError) return CellError.NA;
            return v.Error switch
            {
                CellError.Null => 1, CellError.Div0 => 2, CellError.Value => 3, CellError.Ref => 4, CellError.Name => 5, CellError.Num => 6, CellError.NA => 7,
                CellError.GettingData => 8, CellError.Spill => 9, _ => 14,
            };
        }, errors: true);
        Fn("TYPE", 1, 1, "R", (ev, a) =>
        {
            if (a[0].Lambda is not null) return 128;
            if (a[0].Ref is { IsSingleCell: false }) return 64;
            var v = ev.Value(a[0]);
            return v.Kind switch { ValueKind.Text => 2, ValueKind.Bool => 4, ValueKind.Error => 16, ValueKind.Array => 64, _ => 1 };
        });
        Fn("SHEET", 0, 1, "R", (ev, a) =>
        {
            if (a.Length == 0) return ev.Sheet + 1;
            if (a[0].Ref is { } r) return r.Areas[0].Sheet + 1;
            if (ev.Source.TableByName(ev.Str(a, 0)) is { } t) return t.Sheet + 1;
            var i = ev.Source.SheetIndex(ev.Str(a, 0));
            return i < 0 ? CellError.NA : i + 1;
        });
        Fn("SHEETS", 0, 1, "R", (ev, a) => a.Length == 0 ? ev.Source.SheetCount : a[0].Ref is { } r ? r.Areas.Length : CellError.NA);
        Fn("CELL", 1, 2, "SR", (ev, a) =>
        {
            var what = ev.Str(a, 0).ToLowerInvariant();
            // Excel takes the words of its own language as well.
            if (ev.Options.Polish)
                what = what switch
                {
                    "wiersz" => "row", "kolumna" => "col", "adres" => "address", "zawartość" => "contents", "typ" => "type", "nazwa_pliku" => "filename", "format" => "format", "kolor" => "color", "nawiasy" => "parentheses", "szerokość" => "width",
                    "ochrona" => "protect", "prefiks" => "prefix", _ => what,
                };
            var area = a.Length > 1 ? a[1].Ref?.Areas[0] ?? throw new EvalError(a[1].Value.IsError ? a[1].Value.Error : CellError.Value) : new Area(ev.Sheet, new CellRange(new CellRef(ev.Row, ev.Column)));
            int row = area.Range.Top, column = area.Range.Left;
            switch (what)
            {
                case "row": return row + 1;
                case "col": return column + 1;
                case "address": return (area.Sheet == ev.Sheet ? "" : Prefix(ev.Source.SheetName(area.Sheet))) + "$" + CellRef.ColumnName(column) + "$" + (row + 1);
                case "contents": return ev.Cell(area.Sheet, row, column) is { IsEmpty: false } v ? v : CellValue.Of(0.0);
                case "type": return ev.Cell(area.Sheet, row, column).Kind switch { ValueKind.Empty => "b", ValueKind.Text => "l", _ => "v" };
                case "filename": return ev.Options.FileName.Length == 0 ? "" : $"[{ev.Options.FileName}]{ev.Source.SheetName(area.Sheet)}";
                case "format": return LookOfFormat(ev, Look().NumberFormat).Code;
                case "color": return LookOfFormat(ev, Look().NumberFormat).Color ? 1 : 0;
                case "parentheses": return LookOfFormat(ev, Look().NumberFormat).Parentheses ? 1 : 0;
                case "width": return new[,] { { CellValue.Of(Math.Round(Look().ColumnWidth)), CellValue.Of(Look().ColumnWidth == CellAppearance.Default.ColumnWidth) } };
                case "protect": return Look().Locked ? 1 : 0;
                case "prefix": return ev.Cell(area.Sheet, row, column).Kind != ValueKind.Text ? "" : Look().Alignment switch { "right" => "\"", "center" => "^", "fill" => "\\", _ => "'" };
                default: return CellError.Value;
            }

            string Prefix(string sheet)
            {
                var file = ev.Options.FileName;
                if (file.Length == 0) return ReferenceText.Prefix(null, sheet, null);
                var quoted = ReferenceText.NeedsQuotes(sheet) || ReferenceText.NeedsQuotes("_" + file);
                return quoted ? "'[" + file.Replace("'", "''") + "]" + sheet.Replace("'", "''") + "'!" : $"[{file}]{sheet}!";
            }

            CellAppearance Look() => ev.Source.Look(area.Sheet, row, column);
        }, isVolatile: true);
        Fn("INFO", 1, 1, "S", (ev, a) => ev.Str(a, 0).ToLowerInvariant() switch
        {
            "numfile" => ev.Source.SheetCount,
            "osversion" => "Windows (64-bit) NT 10.00",
            "recalc" => ev.Options.Polish ? "Automatycznie" : "Automatic",
            "release" => "16.0",
            "system" => "pcdos",
            "origin" => "$A:$A$1",
            _ => CellError.Value,
        }, isVolatile: true);

        // Kept as functions because files store "@" and "#" this way.
        Fn("SINGLE", 1, 1, "R", (ev, a) =>
        {
            if (a[0].Ref is not { } r) return ev.Single(a[0]);
            var mode = ev.ArrayMode;
            ev.ArrayMode = false;
            var v = ev.Value(a[0]);
            ev.ArrayMode = mode;
            return v;
        });
        Fn("ANCHORARRAY", 1, 1, "R", (ev, a) => a[0].Ref is { IsSingleCell: true } r ? ev.Spill(r.Areas[0]) : CellError.Ref);
    }
}
