using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Storage;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Geometry;
using BetterNotepad.Sheet.Wpf.Selecting;

namespace BetterNotepad.Sheet.Wpf.View;

/// <summary>
/// A worksheet as the view needs it: where rows and columns lie, how each cell looks with table styles and conditional formats
/// applied, which cells hold something. Reads the workbook directly and keeps only what is costly to find again.
/// </summary>
internal sealed class SheetContent : ICellLooks, ICellProbe
{
    private HashSet<(int, int)>? _notes, _comments;
    private Dictionary<(int, int), SparklineGroup>? _sparks;
    private Dictionary<(int, int), string?>? _sparkSources;

    public SheetContent(Worksheet sheet, double scale)
    {
        Sheet = sheet;
        Rows = MakeRows(scale);
        Columns = MakeColumns(scale);
    }

    public Worksheet Sheet { get; }

    public Workbook Book => Sheet.Workbook;

    public AxisMap Rows { get; private set; }

    public AxisMap Columns { get; private set; }

    /// <summary>A sheet that is only a chart: it fills the view, there are no cells.</summary>
    public bool IsChart => Sheet.Kind == SheetKind.Chart;

    public bool GridLines => Sheet.View.GridLines && !IsChart;

    public bool Headings => Sheet.View.Headings && !IsChart;

    public Rgba? GridColor => Palette.Resolve(Sheet.View.GridColor);

    public bool RightToLeft => Sheet.View.RightToLeft;

    public Palette Palette => Book.Palette;

    public CellFont NormalFont => Book.Styles.NormalFont;

    public PaneSpec Panes => Sheet.View.Pane switch
    {
        { State: PaneState.Frozen } p => new PaneSpec(Sheet.View.TopLeft.Row, Sheet.View.TopLeft.Column, p.FrozenRows, p.FrozenColumns, 0, 0),
        { State: PaneState.Split } p => new PaneSpec(0, 0, 0, 0, p.SplitX / 20 * 96 / 72, p.SplitY / 20 * 96 / 72),
        _ => default,
    };

    // ───────────── sizes ─────────────

    /// <summary>Reads row heights and column widths again (rows were sized, hidden, inserted; more rows were loaded).</summary>
    public void ReadSizes(double scale)
    {
        Rows = MakeRows(scale);
        Columns = MakeColumns(scale);
    }

    /// <summary>A row or column being resized with the mouse.</summary>
    public (bool Column, int Index, double Size)? Preview { get; set; }

    private AxisMap MakeRows(double scale) => new(CellRef.MaxRows, Sheet.DefaultRowPixels, Preview is { Column: false } p ? With(RowRuns(), p.Index, p.Size) : RowRuns(), scale);

    private static IEnumerable<AxisRun> With(IEnumerable<AxisRun> runs, int index, double size)
    {
        var done = false;
        foreach (var r in runs)
        {
            if (!done && r.Last >= index)
            {
                done = true;
                if (r.First < index) yield return r with { Last = index - 1 };
                yield return new AxisRun(index, index, size);
                if (r.First > index) yield return r;
                else if (r.Last > index) yield return r with { First = index + 1 };
                continue;
            }
            yield return r;
        }
        if (!done) yield return new AxisRun(index, index, size);
    }

    private IEnumerable<AxisRun> RowRuns()
    {
        double normal = Sheet.DefaultRowPixels;
        int first = -1, last = -1;
        double size = 0;
        for (var i = 0; i < Sheet.Store.ChunkCount; i++)
        {
            var c = Sheet.Store.Chunks[i];
            for (var k = 0; k < c.RowCount; k++)
            {
                var row = c.Start + k;
                double h = Sheet.RowPixels(row);
                if (h == size && row == last + 1 && first >= 0)
                {
                    last = row;
                    continue;
                }
                if (first >= 0 && size != normal) yield return new AxisRun(first, last, size);
                (first, last, size) = (row, row, h);
            }
        }
        if (first >= 0 && size != normal) yield return new AxisRun(first, last, size);
    }

    private AxisMap MakeColumns(double scale)
    {
        var runs = new List<AxisRun>();
        foreach (var c in Sheet.Columns) runs.Add(new AxisRun(c.First, c.Last, Sheet.ColumnPixels(c.First)));
        return new AxisMap(CellRef.MaxColumns, Sheet.DefaultColumnPixels, Preview is { Column: true } p ? With(runs, p.Index, p.Size) : runs, scale);
    }

    public int MaxRowOutline { get; private set; }
    public int MaxColumnOutline { get; private set; }

    /// <summary>Looks for the deepest grouping (its buttons take room beside the headings).</summary>
    public void ReadOutlines()
    {
        MaxRowOutline = MaxColumnOutline = 0;
        if (!Sheet.View.OutlineSymbols) return;
        foreach (var c in Sheet.Columns) MaxColumnOutline = Math.Max(MaxColumnOutline, c.Outline);
        for (var i = 0; i < Sheet.Store.ChunkCount; i++)
        {
            var c = Sheet.Store.Chunks[i];
            foreach (ref readonly var r in c.Rows.AsSpan(0, c.RowCount)) MaxRowOutline = Math.Max(MaxRowOutline, r.Outline);
        }
    }

    // ───────────── looks ─────────────

    /// <summary>Forgets looks computed from tables, notes and rules (something about them changed).</summary>
    public void Forget()
    {
        _notes = _comments = null;
        _sparks = null;
        _sparkSources = null;
        _stylesSeen = 0;
        _turned = false;
    }

    private int _stylesSeen;
    private bool _turned;

    public bool HasTurned
    {
        get
        {
            // formats are only added: each is looked at once
            for (var styles = Book.Styles; !_turned && _stylesSeen < styles.Count; _stylesSeen++) _turned = styles[_stylesSeen].Alignment.Rotation is not (0 or 90 or -90 or CellAlignment.Stacked);
            return _turned;
        }
    }

    public void Row(int row, ReadOnlySpan<int> columns, CellPaint?[] looks)
    {
        var cells = Sheet.Store.Row(row);
        var rowStyle = Sheet.Store.Properties(row).StyleId;
        var at = CellStore.LowerBound(cells, columns[0]);
        for (var i = 0; i < columns.Length; i++)
        {
            var column = columns[i];
            while (at < cells.Length && cells[at].Column < column) at++;
            if (at < cells.Length && cells[at].Column == column) looks[i] = Make(row, column, cells[at].Style, cells[at]);
            else looks[i] = Make(row, column, rowStyle > 0 ? rowStyle - 1 : Sheet.ColumnStyle(column), null);
        }
    }

    public CellPaint? Look(int row, int column)
    {
        var looks = new CellPaint?[1];
        Row(row, [column], looks);
        return looks[0];
    }

    private CellPaint? Make(int row, int column, int styleId, Cell? cell)
    {
        var style = Book.Styles[styleId];
        var table = Sheet.Tables.Count > 0 ? Sheet.TableAt(row, column) : null;
        CellLook over = default;
        if (table is not null || Sheet.Pivots.Count > 0 || Sheet.Rules.Count > 0)
        {
            over = Sheet.Look(row, column);
            style = over.Style;
        }
        var button = ButtonOf(row, column, table);
        byte fold = 0;
        if (Sheet.Pivots.Count > 0) (button, fold) = PivotButtons(row, column, button);
        if (fold > 0) style = CellMarks.WithFoldRoom(style, Book.Styles[styleId]);
        var note = Has(ref _notes, Sheet.Notes, n => (n.Cell.Row, n.Cell.Column), row, column);
        var comment = Has(ref _comments, Sheet.Comments, n => (n.Cell.Row, n.Cell.Column), row, column);
        var spark = SparkAt(row, column);
        // a formula giving "" shows nothing, but the text beside it stops there
        var silent = cell is { Kind: CellKind.Blank } b && Holds(b);
        if (cell is null or { Kind: CellKind.Blank } && !silent && button == 0 && fold == 0 && !note && !comment && spark is null && over is { Scale: null, Bar: null, Icon: null }
            && style is { Fill.IsNone: true, Border.IsNone: true, Alignment.Horizontal: not HorizontalAlign.CenterContinuous }) return null;

        var look = new CellPaint { Style = style, FilterButton = button, FoldButton = fold, HasNote = note, HasComment = comment, ScaleColor = over.Scale, Icon = over.Icon, HideText = over.HideValue };
        if (over.Bar is { } bar) look.Bar = new BarPaint(bar.From, bar.To, bar.Axis ?? 0, bar.Color, bar.Border, bar.Gradient, bar.Negative != Sheet.View.RightToLeft, bar.Axis is null ? null
            : bar.AxisColor ?? Rgba.Black);
        if (spark is not null)
        {
            look.Sparkline = spark;
            look.SparkValues = SparkValues(_sparkSources![(row, column)]);
        }
        if (cell is not { } c || c.Kind == CellKind.Blank && !silent) return look;
        if (Sheet.View.Formulas && c.Extra != 0 && Sheet.FormulaOf(c, row, column) is { } f)
        {
            look.Text = "=" + Book.FormulaForUser(f);
            look.Kind = LookKind.Text;
            return look;
        }
        if (silent)
        {
            look.Kind = LookKind.Text;
            return look;
        }
        var value = Sheet.ValueOf(c);
        if (value.Kind == ValueKind.Number && value.Number == 0 && !Sheet.View.Zeros) return look;
        var format = over.NumberFormat is { } other ? NumberFormats.Get(other) : Book.Styles.FormatOf(styleId);
        var shown = format.Format(value, Book.Culture, Book.Date1904);
        look.Text = shown.Text;
        look.Color = shown.Color.IsSet ? shown.Color.Resolve(Palette) : null;
        look.FillAt = shown.FillAt;
        look.FillChar = shown.FillChar;
        look.Gaps = shown.Gaps;
        look.Hashes = shown.Overflow;
        look.Kind = value.Kind switch
        {
            ValueKind.Number => format.IsText ? LookKind.Text : LookKind.Number,
            ValueKind.Bool or ValueKind.Error => LookKind.Logical,
            _ => LookKind.Text,
        };
        if (look.Hashes && look.Text.Length == 0) look.Text = "#";
        if (value.Kind == ValueKind.Number && format.IsGeneral) look.General = value.Number;
        if (c.Kind == CellKind.Text && (c.Extra == 0 || Sheet.Extras[c.Extra].Text is null) && Book.Strings.Rich((int)c.Number) is { } rich && rich.Text == look.Text) look.Rich = rich;
        return look;
    }

    private static bool Has<T>(ref HashSet<(int, int)>? set, Seq<T> items, Func<T, (int, int)> place, int row, int column)
    {
        if (items.Count == 0) return false;
        set ??= [.. ((IEnumerable<T>)items).Select(place)];
        return set.Contains((row, column));
    }

    /// <summary>As in <see cref="CellPaint.FilterButton"/>.</summary>
    private byte ButtonOf(int row, int column, SheetTable? table)
    {
        var filter = table is { HasHeader: true, Filter: { } own } && row == table.Range.Top ? own : Sheet.Filter is { } f && row == f.Range.Top && column >= f.Range.Left
            && column <= f.Range.Right ? f : null;
        if (filter is null) return 0;
        column -= filter.Range.Left;
        var filtered = false;
        foreach (var c in filter.Columns)
            if (c.Column == column)
            {
                if (c.HideButton) return 0;
                filtered = c.Criteria is not null;
            }
        foreach (var s in filter.Sorted)
            if (s.Column == column) return (byte)((s.Descending ? 4 : 3) + (filtered ? 2 : 0));
        return filtered ? (byte)2 : (byte)1;
    }

    /// <summary>The arrow of a field and the "+" or "-" of an item, when the cell is in a pivot table.</summary>
    private (byte Filter, byte Fold) PivotButtons(int row, int column, byte plain)
    {
        var inside = false;
        foreach (var p in Sheet.Pivots) inside |= p.Range.Contains(row, column);
        if (!inside || Sheet.PivotCellAt(row, column) is not { } c) return (plain, 0);
        var fold = c.Expanded switch { null => 0, false => 1, _ => 2 };
        if (!c.HasFilterButton) return (plain, (byte)fold);
        var sorted = c.Sorted switch { PivotSortOrder.Ascending => 3, PivotSortOrder.Descending => 4, _ => 0 };
        return ((byte)(sorted > 0 ? sorted + (c.IsFiltered ? 2 : 0) : c.IsFiltered ? 2 : 1), (byte)fold);
    }

    /// <summary>A value or a formula.</summary>
    private bool Holds(in Cell c) => c.Kind != CellKind.Blank || (c.Extra != 0 && Sheet.Extras[c.Extra].HasFormula);

    public int Filled(int row, int column, int step)
    {
        var cells = Sheet.Store.Row(row);
        var at = CellStore.LowerBound(cells, column);
        if (step > 0)
        {
            if (at < cells.Length && cells[at].Column == column) at++;
            for (; at < cells.Length; at++)
                if (Holds(cells[at])) return cells[at].Column;
            return -1;
        }
        for (at--; at >= 0; at--)
            if (Holds(cells[at])) return cells[at].Column;
        return -1;
    }

    public IEnumerable<CellRange> MergesIn(CellRange range)
    {
        if (Sheet.Merges.Count == 0) return [];
        if (range.IsSingle) return Sheet.MergeAt(range.Top, range.Left) is { } one ? [one] : [];
        return ((IEnumerable<CellRange>)Sheet.Merges).Where(m => m.Intersects(range));
    }

    public string? FitGeneral(double value, int characters) => Formats.GeneralFormat.Format(value, characters, Book.Culture.DecimalSeparator);

    // ───────────── sparklines ─────────────

    private SparklineGroup? SparkAt(int row, int column)
    {
        if (Sheet.Sparklines.Count == 0) return null;
        if (_sparks is null)
        {
            _sparks = [];
            _sparkSources = [];
            foreach (var g in Sheet.Sparklines)
                foreach (var s in g.Items)
                {
                    _sparks[(s.Cell.Row, s.Cell.Column)] = g;
                    _sparkSources[(s.Cell.Row, s.Cell.Column)] = s.Source;
                }
        }
        return _sparks.GetValueOrDefault((row, column));
    }

    private double?[] SparkValues(string? source)
    {
        if (source is null || !Formulas.Tokenizer.TryReference(source, 0, out _, out var r) || r is null || r.Kind == Formulas.RefKind.Invalid) return [];
        var sheet = r.Sheet is null ? Sheet : Book.Sheet(r.Sheet);
        if (sheet is null) return [];
        var area = CellRange.Between(new CellRef(r.A.Row, r.A.Column), new CellRef(r.B.Row, r.B.Column));
        if ((long)area.Rows * area.Columns > 10_000) return [];
        List<double?> values = [];
        for (var row = area.Top; row <= area.Bottom; row++)
            for (var column = area.Left; column <= area.Right; column++) values.Add(sheet.Value(row, column) is { Kind: ValueKind.Number } v ? v.Number : null);
        return [.. values];
    }

    // ───────────── for the selection ─────────────

    public bool HasContent(int row, int column) => Sheet.Store.TryGet(row, column, out var c) && Holds(c);

    public int NextInColumn(int row, int column, int step)
    {
        var store = Sheet.Store;
        if (step > 0)
        {
            for (var r = store.NextRow(row + 1); r >= 0; r = store.NextRow(r + 1))
                if (HasContent(r, column)) return r;
            return -1;
        }
        // backwards over the chunks: empty stretches between them cost nothing
        for (var i = store.ChunkCount - 1; i >= 0; i--)
        {
            var c = store.Chunks[i];
            if (c.Start >= row) continue;
            for (var r = Math.Min(row, c.End) - 1; r >= c.Start; r--)
                if (HasContent(r, column)) return r;
        }
        return -1;
    }

    public int NextInRow(int row, int column, int step) => Filled(row, column, step);

    public CellRange? MergeAt(int row, int column) => Sheet.MergeAt(row, column);

    public CellRange? Used => Sheet.UsedRange;

    /// <summary>Grows a cell to the block of filled cells around it, side by side with Excel: until its border row and column are empty.</summary>
    public CellRange Region(int row, int column)
    {
        if (Sheet.TableAt(row, column) is { } table) return table.Range;
        var used = Used;
        var r = Sheet.MergeAt(row, column) ?? new CellRange(row, column, row, column);
        if (used is not { } u) return r;
        for (var grown = true; grown;)
        {
            grown = false;
            if (r.Top > 0 && AnyInRow(r.Top - 1, Math.Max(0, r.Left - 1), r.Right + 1)) (r, grown) = (r with { Top = r.Top - 1 }, true);
            if (r.Bottom < u.Bottom && AnyInRow(r.Bottom + 1, Math.Max(0, r.Left - 1), r.Right + 1)) (r, grown) = (r with { Bottom = r.Bottom + 1 }, true);
            if (r.Left > 0 && AnyInColumn(r.Left - 1, Math.Max(0, r.Top - 1), r.Bottom + 1)) (r, grown) = (r with { Left = r.Left - 1 }, true);
            if (r.Right < u.Right && AnyInColumn(r.Right + 1, Math.Max(0, r.Top - 1), r.Bottom + 1)) (r, grown) = (r with { Right = r.Right + 1 }, true);
        }
        // an empty cell beside data is not part of it
        while (r.Top < r.Bottom && !AnyInRow(r.Top, r.Left, r.Right)) r = r with { Top = r.Top + 1 };
        while (r.Bottom > r.Top && !AnyInRow(r.Bottom, r.Left, r.Right)) r = r with { Bottom = r.Bottom - 1 };
        while (r.Left < r.Right && !AnyInColumn(r.Left, r.Top, r.Bottom)) r = r with { Left = r.Left + 1 };
        while (r.Right > r.Left && !AnyInColumn(r.Right, r.Top, r.Bottom)) r = r with { Right = r.Right - 1 };
        return r;
    }

    private bool AnyInRow(int row, int left, int right)
    {
        var cells = Sheet.Store.Row(row);
        for (var i = CellStore.LowerBound(cells, left); i < cells.Length && cells[i].Column <= right; i++)
            if (Holds(cells[i])) return true;
        return false;
    }

    private bool AnyInColumn(int column, int top, int bottom) => HasContent(top, column) || (NextInColumn(top, column, 1) is var n && n >= 0 && n <= bottom);
}
