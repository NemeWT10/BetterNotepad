using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

public enum SheetKind : byte { Worksheet, Chart, Other }

/// <summary>What a cell holds, for going through many cells at once.</summary>
public readonly record struct SheetCell(int Row, int Column, int StyleId, CellValue Value, bool HasFormula);

public delegate void SheetCellVisitor(in SheetCell cell);

/// <summary>
/// A sheet of a <see cref="Workbook"/>. Reading is cheap everywhere; all changes go through <see cref="Workbook.Editor"/>. Sheets
/// load on demand: <see cref="Workbook.LoadAsync"/>, or by themselves (blocking) when somebody asks a sheet that is not loaded yet.
/// </summary>
public sealed partial class Worksheet
{
    internal readonly CellStore Store = new();
    internal readonly ExtraTable Extras = new();

    internal Worksheet(Workbook workbook, string name, string? part)
    {
        Workbook = workbook;
        Name = name;
        Part = part;
        if (part is null) State = LoadState.Ready;
    }

    public Workbook Workbook { get; }

    public string Name { get; internal set; }

    public SheetKind Kind { get; internal init; }

    /// <summary>Place among the tabs, -1 when it was deleted.</summary>
    public int Index => Workbook.IndexOf(this);

    /// <summary>The part in the file, null for a sheet made here.</summary>
    internal string? Part { get; set; }
    /// <summary>sheetId and relationship of the file.</summary>
    internal int FileId { get; set; }
    internal string? RelId { get; set; }

    public LoadState State { get; internal set; }

    internal Task? Loading;

    /// <summary>What differs from the file apart from rows (they know it themselves): only these pieces are written anew.</summary>
    internal ChangeKind Dirty;

    /// <summary>
    /// The link to the shapes of the notes (legacyDrawing). A sheet with a picture in its header has a second part of the same kind for
    /// that, so the kind alone does not tell which is which.
    /// </summary>
    internal string? NotesShapes { get; set; }

    /// <summary>Made here and not yet written.</summary>
    internal bool IsNew;

    /// <summary>Counts savings: places in the file remembered before the last one are void.</summary>
    internal int Generation;

    /// <summary>Anything to write.</summary>
    internal bool IsDirty { get; set; }

    // ───────────── sheet properties ─────────────

    public SheetVisibility Visibility { get; internal set; }
    public SheetColor TabColor { get; internal set; }
    public SheetView View { get; internal set; } = new();
    public SheetDefaults Defaults { get; internal set; } = new();
    public Seq<ColumnInfo> Columns { get; internal set; }
    public Seq<CellRange> Merges { get; internal set; }
    public Seq<Hyperlink> Hyperlinks { get; internal set; }
    public Seq<DataValidation> Validations { get; internal set; }
    public Seq<ConditionalFormat> Rules { get; internal set; }
    public Seq<SheetTable> Tables { get; internal set; }
    public Seq<PivotArea> Pivots { get; internal set; }
    public AutoFilter? Filter { get; internal set; }
    public Seq<CellNote> Notes { get; internal set; }
    public Seq<ThreadedComment> Comments { get; internal set; }
    public Seq<SheetDrawing> Drawings { get; internal set; }
    public Seq<SparklineGroup> Sparklines { get; internal set; }
    public PageSetup Page { get; internal set; } = new();
    public SheetProtection? Protection { get; internal set; }
    /// <summary>Totals stand below / right of the grouped rows and columns.</summary>
    public bool SummaryBelow { get; internal set; } = true;
    public bool SummaryRight { get; internal set; } = true;

    /// <summary>Ranges of array formulas and of formulas that spill, those with more than one cell; the formula is in the first.</summary>
    public Seq<CellRange> Arrays { get; internal set; }

    /// <summary>There may be array formulas although the list is empty (they were deleted and may come back).</summary>
    internal bool HadArrays;

    // ───────────── cells ─────────────

    public CellValue Value(int row, int column)
    {
        EnsureLoaded();
        return Store.TryGet(row, column, out var c) ? ValueOf(c) : default;
    }

    internal CellValue ValueOf(in Cell c) => c.Kind switch
    {
        CellKind.Number => CellValue.Of(c.Number),
        CellKind.Text => CellValue.Of(TextOf(c)),
        CellKind.Bool => CellValue.Of(c.Number != 0),
        CellKind.Error => CellValue.Of((CellError)(byte)c.Number),
        _ => default,
    };

    internal string TextOf(in Cell c) => c.Extra != 0 && Extras[c.Extra].Text is { } t ? t : Workbook.Strings[(int)c.Number];

    /// <summary>The formula without "=", in the file's (English) form; null when the cell holds none.</summary>
    public string? Formula(int row, int column)
    {
        EnsureLoaded();
        return Store.TryGet(row, column, out var c) && c.Extra != 0 ? FormulaOf(c, row, column) : null;
    }

    internal string? FormulaOf(in Cell c, int row, int column)
    {
        ref var e = ref Extras[c.Extra];
        return e.Formula ?? (e.Info as FormulaTemplate)?.At(row, column);
    }

    public bool HasFormula(int row, int column)
    {
        EnsureLoaded();
        return Store.TryGet(row, column, out var c) && c.Extra != 0 && Extras[c.Extra].HasFormula;
    }

    /// <summary>The array formula or spilled formula whose result covers the cell: its range, the formula is in the first cell.</summary>
    public CellRange? ArrayAt(int row, int column)
    {
        foreach (var a in Arrays)
            if (a.Contains(row, column)) return a;
        return null;
    }

    /// <summary>The fonts inside a text; null when it has only one look.</summary>
    public RichText? RichText(int row, int column)
    {
        EnsureLoaded();
        return Store.TryGet(row, column, out var c) && c.Kind == CellKind.Text && (c.Extra == 0 || Extras[c.Extra].Text is null) ? Workbook.Strings.Rich((int)c.Number) : null;
    }

    /// <summary>The number of the cell's format in <see cref="Workbook.Styles"/>: its own, else the row's, else the column's.</summary>
    public int StyleId(int row, int column)
    {
        EnsureLoaded();
        if (Store.TryGet(row, column, out var c)) return c.Style;
        return Store.Properties(row).StyleId is > 0 and var s ? s - 1 : ColumnStyle(column);
    }

    public CellStyle Style(int row, int column) => Workbook.Styles[StyleId(row, column)];

    /// <summary>What the cell shows. <paramref name="generalWidth"/>: characters there is room for when the format is General (11 = enough).</summary>
    public FormattedText Text(int row, int column, int generalWidth = 11)
    {
        EnsureLoaded();
        return Store.TryGet(row, column, out var c) && c.Kind != CellKind.Blank ? Workbook.Styles.FormatOf(c.Style).Format(ValueOf(c), Workbook.Culture, Workbook.Date1904, generalWidth) : new FormattedText("");
    }

    /// <summary>
    /// What the cell shows in the room it has: General numbers lose decimals until they fit, other numbers and dates that do not fit
    /// become ####. Texts and accounting fills come back as they are. <paramref name="measure"/> gives a text's width.
    /// </summary>
    public FormattedText TextInside(int row, int column, double width, Func<string, double> measure)
    {
        EnsureLoaded();
        if (!Store.TryGet(row, column, out var c) || c.Kind == CellKind.Blank) return new FormattedText("");
        var format = Workbook.Styles.FormatOf(c.Style);
        var value = ValueOf(c);
        if (Rules.Count > 0)
        {
            var look = Look(row, column);
            if (look.HideValue) return new FormattedText("");
            if (look.NumberFormat is { } code) format = NumberFormats.Get(code);
        }
        if (!View.Zeros && value.Kind == ValueKind.Number && value.Number == 0) return new FormattedText("");
        var t = format.Format(value, Workbook.Culture, Workbook.Date1904);
        if (value.Kind is not ValueKind.Number || (!t.Overflow && measure(t.Text) <= width)) return t;
        if (!t.Overflow && Workbook.Styles[c.Style].Alignment.ShrinkToFit) return t;
        if (!t.Overflow && format.HasGeneral)
            for (var n = 10; n > 0; n--)
            {
                var s = format.Format(value.Number, Workbook.Culture, Workbook.Date1904, n);
                if (s.Overflow) break;
                if (measure(s.Text) <= width) return s;
            }
        return new FormattedText(new string('#', Math.Max(0, (int)(width / Math.Max(0.1, measure("#")))))) { Overflow = true, Color = t.Color };
    }

    /// <summary>
    /// The text for the formula bar and for editing: the formula as the user writes it, dates and percents in their usual form, other
    /// numbers with all digits, a leading ' where the text needs it.
    /// </summary>
    public string EditText(int row, int column)
    {
        EnsureLoaded();
        if (!Store.TryGet(row, column, out var c)) return "";
        if (c.Extra != 0 && FormulaOf(c, row, column) is { } f) return "=" + Workbook.FormulaForUser(f, Tables.Count > 0 ? TableAt(row, column)?.Name : null);
        var style = Workbook.Styles[c.Style];
        return Formats.InputText.For(ValueOf(c), Workbook.Styles.FormatOf(c.Style), style.QuotePrefix, Workbook.Culture, Workbook.Date1904);
    }

    /// <summary>Goes through the cells that exist (with a value, formula or format) inside a range, row by row.</summary>
    public void ForEachCell(CellRange range, SheetCellVisitor visit)
    {
        EnsureLoaded();
        for (var row = Store.NextRow(range.Top); row >= 0 && row <= range.Bottom; row = Store.NextRow(row + 1))
        {
            var cells = Store.Row(row);
            for (var i = CellStore.LowerBound(cells, range.Left); i < cells.Length && cells[i].Column <= range.Right; i++)
                visit(new SheetCell(row, cells[i].Column, cells[i].Style, ValueOf(cells[i]), cells[i].Extra != 0 && Extras[cells[i].Extra].HasFormula));
        }
    }

    /// <summary>The area with values and formulas; null for an empty sheet.</summary>
    public CellRange? UsedRange
    {
        get
        {
            EnsureLoaded();
            return Store.Used(Extras);
        }
    }

    /// <summary>Like Ctrl+End: the used area together with formatted cells.</summary>
    public CellRange? FormattedRange
    {
        get
        {
            EnsureLoaded();
            return Store.Used(Extras, formats: true);
        }
    }

    /// <summary>What is printed; empty = everything used. Change it with <see cref="WorkbookEditor.SetPrintArea"/>.</summary>
    public Seq<CellRange> PrintArea => NamedRanges(DefinedName.PrintArea);

    /// <summary>Rows and columns repeated on every page (<see cref="WorkbookEditor.SetPrintTitles"/>).</summary>
    public (int First, int Last)? PrintTitleRows
    {
        get
        {
            foreach (var r in NamedRanges(DefinedName.PrintTitles))
                if (r.Left == 0 && r.Right == CellRef.MaxColumns - 1) return (r.Top, r.Bottom);
            return null;
        }
    }

    public (int First, int Last)? PrintTitleColumns
    {
        get
        {
            foreach (var r in NamedRanges(DefinedName.PrintTitles))
                if (r.Top == 0 && r.Bottom == CellRef.MaxRows - 1) return (r.Left, r.Right);
            return null;
        }
    }

    private Seq<CellRange> NamedRanges(string name)
    {
        foreach (var n in Workbook.Names)
        {
            if (n.Sheet != this || !n.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) continue;
            var list = new List<CellRange>();
            foreach (var t in Formulas.Tokenizer.Tokenize(n.Formula))
                if (t is { Kind: Formulas.TokenKind.Reference, Ref: { Book: null, Kind: not Formulas.RefKind.Invalid } r })
                    list.Add(r.Kind switch
                    {
                        Formulas.RefKind.Columns => new CellRange(0, r.A.Column, CellRef.MaxRows - 1, r.B.Column), Formulas.RefKind.Rows => new CellRange(r.A.Row, 0, r.B.Row, CellRef.MaxColumns - 1),
                        Formulas.RefKind.Range => new CellRange(r.A.Row, r.A.Column, r.B.Row, r.B.Column), _ => new CellRange(r.A.Row, r.A.Column, r.A.Row, r.A.Column),
                    });
            return Seq<CellRange>.Of(list);
        }
        return default;
    }

    /// <summary>The merged range over a cell.</summary>
    public CellRange? MergeAt(int row, int column)
    {
        if (Merges.Count == 0) return null;
        // sorted by first row; a merge is rarely tall, but one tall one must still be found
        return MergeIndex.Find(row, column);
    }

    private RangeIndex MergeIndex => _merges is { } m && m.Ranges == Merges ? m : _merges = new RangeIndex(Merges);
    private RangeIndex? _merges;

    public SheetTable? TableAt(int row, int column)
    {
        foreach (var t in Tables)
            if (t.Range.Contains(row, column)) return t;
        return null;
    }

    public Hyperlink? HyperlinkAt(int row, int column)
    {
        foreach (var h in Hyperlinks)
            if (h.Range.Contains(row, column)) return h;
        return null;
    }

    /// <summary>The conversation at a cell: the first comment, then its answers. Empty when there is none.</summary>
    public IReadOnlyList<ThreadedComment> ThreadAt(int row, int column)
    {
        List<ThreadedComment>? first = null, answers = null;
        foreach (var c in Comments)
            if (c.Cell.Row == row && c.Cell.Column == column) (c.ParentId is null ? first ??= [] : answers ??= []).Add(c);
        return first is null ? answers ?? [] : answers is null ? first : [.. first, .. answers];
    }

    public CellNote? NoteAt(int row, int column)
    {
        foreach (var n in Notes)
            if (n.Cell.Row == row && n.Cell.Column == column) return n;
        return null;
    }

    public DataValidation? ValidationAt(int row, int column)
    {
        foreach (var v in Validations)
            if (v.Contains(row, column)) return v;
        return null;
    }

    /// <summary>Reads the sheet now when nobody did before (waits for a reading that is under way).</summary>
    public void EnsureLoaded()
    {
        if (State != LoadState.NotLoaded) return; // while it loads, the finished rows can be read
        Workbook.LoadNow(this);
    }

    /// <summary>Waits until everything is there (edits and formulas need all cells).</summary>
    internal void WaitLoaded()
    {
        if (State != LoadState.Ready) Workbook.LoadNow(this);
    }

    /// <summary>The used cells as they look, one line per row; fields with separators, quotes or line breaks stand in quotes.</summary>
    public string ToCsv(char separator)
    {
        EnsureLoaded();
        if (UsedRange is not { } used) return "";
        var sb = new System.Text.StringBuilder();
        for (var row = 0; row <= used.Bottom; row++)
        {
            for (var column = 0; column <= used.Right; column++)
            {
                if (column > 0) sb.Append(separator);
                var t = Text(row, column).Text;
                if (t.Length == 0) continue;
                if (Value(row, column).Kind == ValueKind.Number) t = t.Trim(); // gaps of accounting formats
                if (t.Contains(separator) || t.AsSpan().IndexOfAny('"', '\r', '\n') >= 0) sb.Append('"').Append(t.Replace("\"", "\"\"")).Append('"');
                else sb.Append(t);
            }
            sb.Append("\r\n");
        }
        return sb.ToString();
    }

    public override string ToString() => Name;
}

/// <summary>Finds the range over a cell among many (merged cells) without looking at all of them.</summary>
internal sealed class RangeIndex
{
    private readonly CellRange[] _sorted;
    private readonly int[] _maxBottom;

    public Seq<CellRange> Ranges { get; }

    public RangeIndex(Seq<CellRange> ranges)
    {
        Ranges = ranges;
        _sorted = ranges.Span.ToArray();
        Array.Sort(_sorted, (a, b) => a.Top.CompareTo(b.Top));
        _maxBottom = new int[_sorted.Length]; // of this and all earlier ones
        var max = -1;
        for (var i = 0; i < _sorted.Length; i++) _maxBottom[i] = max = Math.Max(max, _sorted[i].Bottom);
    }

    public CellRange? Find(int row, int column)
    {
        int lo = 0, hi = _sorted.Length;
        while (lo < hi)
        {
            var mid = (lo + hi) >> 1;
            if (_sorted[mid].Top <= row) lo = mid + 1;
            else hi = mid;
        }
        for (var i = lo - 1; i >= 0 && _maxBottom[i] >= row; i--)
            if (_sorted[i].Contains(row, column)) return _sorted[i];
        return null;
    }
}
