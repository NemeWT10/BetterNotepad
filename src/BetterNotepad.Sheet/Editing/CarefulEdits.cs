using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Storage;
using BetterNotepad.Tabular;

namespace BetterNotepad.Sheet;

/// <summary>What became of typed or pasted text.</summary>
public readonly record struct InputResult(Worksheet Sheet, CellRef Cell, string Original, InputKind Kind)
{
    /// <summary>The cell shows something else than what was typed (a date in another form, 12 % for 0,12…): worth offering to take back.</summary>
    public bool Changed { get; init; }

    /// <summary>Kept as text although Excel would have made this of it (<see cref="InputKind.Text"/> = no).</summary>
    public InputKind KeptFrom { get; init; }

    internal int StyleBefore { get; init; }
}

/// <summary>How sure it is what number a text means.</summary>
public enum NumberCertainty : byte
{
    /// <summary>It can only mean this.</summary>
    Certain,
    /// <summary>"1,234" in a column whose other numbers tell what the comma is.</summary>
    ByColumn,
    /// <summary>Nothing else in the column tells: read as the region writes numbers.</summary>
    ByRegion,
    /// <summary>The column has both kinds: not to be decided by a program.</summary>
    Unclear,
}

/// <summary>A cell whose text is a number (or a date) by all appearances.</summary>
public sealed record TextNumber(CellRef Cell, string Text, CellValue Value, InputKind Kind, NumberCertainty Certainty)
{
    internal int? BuiltIn { get; init; }
    internal string? Format { get; init; }
}

/// <summary>What <see cref="WorkbookEditor.ConvertToNumbers"/> did, and what it left alone because it could mean two things.</summary>
public sealed record ConvertResult(IReadOnlyList<TextNumber> Converted, IReadOnlyList<TextNumber> Unclear);

/// <summary>Pasted text: where it went, how it was cut, and what was changed in it.</summary>
public sealed record PasteResult(CellRange Range, char? Separator, IReadOnlyList<InputResult> Inputs);

/// <summary>Better manners than Excel's: nothing typed changes silently, numbers stored as text are found, pasted text is cut by itself.</summary>
public sealed partial class WorkbookEditor
{
    /// <summary>Takes back what a typed text was converted to: the cell holds it exactly as typed.</summary>
    public void KeepAsTyped(InputResult input) => Edit("Edit.KeepAsTyped", input.Sheet, () => PutTyped(input.Sheet, input.Cell, input.Original, _book.Styles[input.StyleBefore]));

    /// <summary>The same for a cell whose typed text the caller knows.</summary>
    public void KeepAsTyped(Worksheet s, CellRef cell, string original) => Edit("Edit.KeepAsTyped", s, () =>
        PutTyped(s, cell, original, _book.Styles[CellAt(s, cell.Row, cell.Column).Style] with { NumberFormat = "General", BuiltInFormat = 0 }));

    private void PutTyped(Worksheet s, CellRef at, string text, CellStyle style)
    {
        LeaveArray(s, new CellRange(at));
        // the mark Excel needs so as not to convert it when the cell is edited there
        var marked = InputParser.Parse(text, NumberFormats.Get("General"), _book.Culture, _book.Date1904) is { Kind: not InputKind.Text } or { IsFormula: true };
        Put(s, at.Row, CellOf(s, at.Column, _book.Styles.Add(style with { QuotePrefix = marked }), CellValue.Of(text)));
    }

    /// <summary>The other way: makes of a text that was kept what Excel would have made of it ("1-2" → a date).</summary>
    public InputResult TakeLikeExcel(InputResult input)
    {
        var result = input;
        Edit("Edit.TakeLikeExcel", input.Sheet, () =>
        {
            Restyle(input.Sheet, input.Cell.Row, input.Cell.Column, _ => _book.Styles[input.StyleBefore]);
            result = Input(input.Sheet, input.Cell.Row, input.Cell.Column, input.Original, excelLike: true) with { StyleBefore = input.StyleBefore };
        });
        return result;
    }

    // ───────────── pasted text ─────────────

    /// <summary>Text from another program from a cell on: cut into cells at tabs, or at the separator found by looking at it (CSV), with its quotes.</summary>
    public PasteResult PasteText(Worksheet s, CellRef at, string text)
    {
        var (rows, separator) = Cut(text);
        var texts = new string?[rows.Count, rows.Count == 0 ? 0 : rows.Max(r => r.Length)];
        for (var r = 0; r < rows.Count; r++)
            for (var c = 0; c < texts.GetLength(1); c++) texts[r, c] = c < rows[r].Length ? rows[r][c] : "";
        var range = new CellRange(at.Row, at.Column, Math.Min(CellRef.MaxRows, at.Row + Math.Max(1, rows.Count)) - 1, Math.Min(CellRef.MaxColumns, at.Column + Math.Max(1, texts.GetLength(1))) - 1);
        return new PasteResult(range, separator, rows.Count == 0 ? [] : SetInputs(s, at, texts));
    }

    private static (List<string[]> Rows, char? Separator) Cut(string text)
    {
        var dialect = text.Contains('\t') ? CsvDialect.Default with { Delimiter = '\t' } : CsvDialect.Detect(text);
        var rows = new List<string[]>();
        // one line with a comma is a sentence, not a table
        var single = text.AsSpan().TrimEnd("\r\n").IndexOfAny('\r', '\n') < 0;
        if (dialect.Delimiter != '\t' && (single || !dialect.LooksTabular))
        {
            var lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            foreach (var l in lines.Length > 1 && lines[^1].Length == 0 ? lines[..^1] : lines) rows.Add([l]);
            return (rows, null);
        }
        var t = new CsvTokenizer(text, dialect);
        while (t.MoveNextRecord())
        {
            var row = new string[t.Fields.Length];
            for (var i = 0; i < row.Length; i++) row[i] = t.Value(i).Replace("\r\n", "\n");
            rows.Add(row);
        }
        // the line break at the end is not one more row
        if (rows.Count > 1 && rows[^1] is [""]) rows.RemoveAt(rows.Count - 1);
        return (rows, dialect.Delimiter);
    }

    // ───────────── numbers stored as text ─────────────

    /// <summary>
    /// Finds texts that are numbers: with comma or point, spaces, currency, percent, a minus in front or behind, brackets, and full dates.
    /// What "1,234" means is taken from the other cells of its column. Codes (00123, account numbers) are none.
    /// </summary>
    public IReadOnlyList<TextNumber> NumbersInText(Worksheet s, CellRange range)
    {
        s.WaitLoaded();
        range = Limit(s, range);
        var result = new List<TextNumber>();
        for (var column = range.Left; column <= range.Right; column++)
        {
            var found = new List<(CellRef Cell, string Text, NumberText Number)>();
            var dates = new List<(CellRef Cell, string Text, DateText Date)>();
            for (var row = s.Store.NextRow(range.Top); row >= 0 && row <= range.Bottom; row = s.Store.NextRow(row + 1))
            {
                if (!s.Store.TryGet(row, column, out var c) || c.Kind != CellKind.Text || (c.Extra != 0 && (s.Extras[c.Extra].HasFormula || s.ArrayAt(row, column) is not null))) continue;
                var text = s.TextOf(c);
                if (NumberText.Read(text, _book.Culture) is { } n) found.Add((new CellRef(row, column), text, n));
                else if (DateText.Read(text, _book.Culture) is { } d) dates.Add((new CellRef(row, column), text, d));
            }
            bool comma = found.Exists(f => f.Number is { Comma: not null, Point: null }), point = found.Exists(f => f.Number is { Comma: null, Point: not null });
            foreach (var (cell, text, n) in found)
            {
                var sure = n.Comma is null || n.Point is null || n.Comma == n.Point;
                var certainty = sure ? NumberCertainty.Certain : comma && point ? NumberCertainty.Unclear : comma || point ? NumberCertainty.ByColumn : NumberCertainty.ByRegion;
                var value = (sure ? n.Comma ?? n.Point : (certainty == NumberCertainty.ByRegion ? _book.Culture.DecimalSeparator == "," : comma) ? n.Comma : n.Point)!.Value;
                result.Add(new TextNumber(cell, text, CellValue.Of(value), n.Kind, certainty) { BuiltIn = n.BuiltIn(value, _book.Culture), Format = n.Format(value, _book.Culture) });
            }
            bool dayFirst = dates.Exists(d => d.Date is { DayFirst: not null, MonthFirst: null }), monthFirst = dates.Exists(d => d.Date is { DayFirst: null, MonthFirst: not null });
            foreach (var (cell, text, d) in dates)
            {
                var sure = d.DayFirst is null || d.MonthFirst is null || d.DayFirst == d.MonthFirst;
                var certainty = sure ? NumberCertainty.Certain : dayFirst && monthFirst ? NumberCertainty.Unclear : dayFirst || monthFirst ? NumberCertainty.ByColumn : NumberCertainty.ByRegion;
                var day = (sure ? d.DayFirst ?? d.MonthFirst : (certainty == NumberCertainty.ByRegion ? _book.Culture.Order != DateOrder.MonthDayYear : dayFirst) ? d.DayFirst : d.MonthFirst)!.Value;
                result.Add(new TextNumber(cell, text, CellValue.Of(SheetDates.ToSerial(day, _book.Date1904)), InputKind.Date, certainty) { BuiltIn = 14 });
            }
        }
        return result;
    }

    /// <summary>Makes numbers of the texts <see cref="NumbersInText"/> finds, with a fitting format where the cell has none; unclear ones stay and are reported.</summary>
    public ConvertResult ConvertToNumbers(Worksheet s, CellRange range)
    {
        var all = NumbersInText(s, range);
        var clear = all.Where(n => n.Certainty != NumberCertainty.Unclear).ToArray();
        Edit("Edit.ConvertToNumbers", s, () =>
        {
            foreach (var n in clear)
            {
                LeaveArray(s, new CellRange(n.Cell));
                var style = _book.Styles[CellAt(s, n.Cell.Row, n.Cell.Column).Style] with { QuotePrefix = false };
                if (NumberFormats.Get(style.NumberFormat) is { IsGeneral: true } or { IsText: true })
                    style = n.BuiltIn is { } id ? WithBuiltIn(style, id) : n.Format is { } code ? style.WithFormat(code) : style with { NumberFormat = "General", BuiltInFormat = 0 };
                Put(s, n.Cell.Row, CellOf(s, n.Cell.Column, _book.Styles.Add(style), n.Value));
            }
        });
        return new ConvertResult(clear, [.. all.Where(n => n.Certainty == NumberCertainty.Unclear)]);
    }
}
