using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Sheet.Wpf.Exchange;

/// <summary>A copied cell with its place in the sheet it comes from; its colors no longer need the theme of that workbook.</summary>
internal readonly record struct CopiedCell(int Row, int Column, CellStyle Style, CellValue Value, string? Formula);

/// <summary>
/// Cells as they were when they were copied, for another workbook, or for their own one when the view they were copied in is closed. They hold nothing of the workbook they come from: it may be changed or
/// closed before they are pasted.
/// </summary>
internal sealed record CopiedCells(CellRange Range, IReadOnlyList<CopiedCell> Cells, IReadOnlyList<CellRange> Merges)
{
    /// <summary>The part of a range that has something in it.</summary>
    public static CellRange Used(Worksheet sheet, CellRange range)
    {
        var used = sheet.FormattedRange ?? new CellRange(range.TopLeft);
        return new CellRange(range.Top, range.Left, Math.Min(range.Bottom, Math.Max(range.Top, used.Bottom)), Math.Min(range.Right, Math.Max(range.Left, used.Right)));
    }

    public static CopiedCells Of(Worksheet sheet, CellRange range)
    {
        range = Used(sheet, range);
        var (styles, palette) = (sheet.Workbook.Styles, sheet.Workbook.Palette);
        var looks = new Dictionary<int, CellStyle>();
        var cells = new List<CopiedCell>();
        sheet.ForEachCell(range, (in SheetCell x) =>
        {
            if (!looks.TryGetValue(x.StyleId, out var look)) looks[x.StyleId] = look = Fixed(styles[x.StyleId], palette);
            // what other sheets are called there means nothing here
            cells.Add(new CopiedCell(x.Row, x.Column, look, x.Value, x.HasFormula && sheet.Formula(x.Row, x.Column) is { } f && !f.Contains('!') ? f : null));
        });
        return new CopiedCells(range, cells, [.. ((IEnumerable<CellRange>)sheet.Merges).Where(m => range.Contains(m.Top, m.Left) && range.Contains(m.Bottom, m.Right))]);
    }

    /// <summary>Colors of another theme become fixed colors.</summary>
    private static CellStyle Fixed(CellStyle s, Palette p)
    {
        SheetColor C(SheetColor c) => c.Kind is ColorKind.Theme or ColorKind.Indexed && p.Resolve(c) is { } rgb ? SheetColor.Rgb(rgb) : c;
        BorderLine L(BorderLine l) => l.IsSet ? l with { Color = C(l.Color) } : l;
        var b = s.Border;
        return s with
        {
            Named = 0, Font = s.Font with { Color = s.Font.Color == SheetColor.Theme(1) ? s.Font.Color : C(s.Font.Color), Scheme = FontScheme.None },
            Fill = s.Fill.IsNone || s.Fill.Gradient is not null ? s.Fill : s.Fill with { Foreground = C(s.Fill.Foreground), Background = C(s.Fill.Background) },
            Border = b.IsNone ? b : b with { Left = L(b.Left), Right = L(b.Right), Top = L(b.Top), Bottom = L(b.Bottom), Diagonal = L(b.Diagonal) },
        };
    }
}

/// <summary>
/// The cells copied last in this program, until something else is copied. One for all views; the token on the clipboard tells whether they
/// are still what is on it.
/// </summary>
internal sealed class SheetClips
{
    /// <summary>More cells are not kept twice: they can be pasted elsewhere only while the workbook they come from is open.</summary>
    public const int MostCells = 200_000;

    private string? _token;
    private CopiedCells? _cells;
    private WeakReference<Worksheet>? _sheet;
    private CellRange _range;
    private WeakReference<WorkbookView>? _view;

    public static SheetClips Shared { get; } = new();

    public void Put(string token, WorkbookView view, Worksheet sheet, CellRange range)
    {
        (_token, _view, _sheet, _range) = (token, new WeakReference<WorkbookView>(view), new WeakReference<Worksheet>(sheet), range);
        var used = CopiedCells.Used(sheet, range);
        _cells = (long)used.Rows * used.Columns <= MostCells ? CopiedCells.Of(sheet, range) : null;
    }

    /// <summary>The view the cells were copied in; null when it is gone or the token means others.</summary>
    public WorkbookView? ViewOf(string token) => token == _token && _view?.TryGetTarget(out var view) == true ? view : null;

    /// <summary>The cells as they were when they were copied; null when the token means others.</summary>
    public CopiedCells? For(string token)
    {
        if (token != _token) return null;
        return _cells ?? (_sheet?.TryGetTarget(out var sheet) == true && sheet.Index >= 0 ? CopiedCells.Of(sheet, _range) : null);
    }

    /// <summary>Something else is on the clipboard now: they are not needed any more.</summary>
    public void Forget(string? unless)
    {
        if (_token == unless) return;
        (_token, _view, _sheet, _cells) = (null, null, null, null);
    }
}
