using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Geometry;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>A stretch of rows or columns on one page, in dots from the first row / column of the sheet. <see cref="Titled"/>: the repeated ones stand before it.</summary>
internal readonly record struct Stretch(long From, long To, bool Titled);

/// <summary>
/// A range of a sheet divided into pages the way Excel does it. Excel lays a printed sheet out again with the fonts of the printer: a
/// row is as high and a digit as wide as they are in whole dots of the printer, so rows get a little lower and columns a little wider
/// than on the screen. All lengths here are dots of a 600 dpi printer.
/// </summary>
internal sealed class PrintGrid
{
    public const int Dpi = 600;

    /// <summary>A thin line: the grid, and what the borders are multiples of.</summary>
    public const int Line = 8;

    /// <summary>Dots per pixel of Excel at 100 %.</summary>
    public const double Pixel = Dpi / 96.0;

    private readonly SheetContent _content;
    private readonly AxisMap _rows, _columns;
    private readonly PageSetup _page;
    private readonly CellRange _range;
    private readonly double _rowRatio, _columnRatio;
    private readonly int _normalRow, _digit;

    public PrintGrid(PrintSource source, PrintSetup setup, CellRange range)
    {
        var content = source.Content;
        _content = content;
        _page = setup.Page;
        _rows = content.Rows.With(source.Own(setup, false));
        _columns = content.Columns.With(source.Own(setup, true));
        _range = range;
        var font = content.NormalFont;
        var face = CellMetrics.Face(font);
        var em = Math.Round(CellMetrics.Px(font.Size) * Pixel);
        var (up, down, air) = CellMetrics.PrintedLineParts(face, em, Pixel);
        _normalRow = up + down + air;
        _digit = (int)Math.Round(face.MaxDigitWidth * em);
        _rowRatio = _normalRow / CellMetrics.LineHeight(font);
        _columnRatio = ColumnRatio(content);

        var (w, h) = PaperSize.Of(_page.IsDefaultPaper ? content.Book.UsualPaper : _page.Paper);
        var landscape = _page.Landscape || content.IsChart && _page.IsDefaultPaper; // a chart sheet lies on its side unless it says otherwise
        if (landscape) (w, h) = (h, w);
        PaperWidth = Dots(w);
        PaperHeight = Dots(h);
        RoomWidth = Math.Max(Dots(0.25), PaperWidth - Dots(_page.Left) - Dots(_page.Right));
        RoomHeight = Math.Max(Dots(0.25), PaperHeight - Dots(_page.Top) - Dots(_page.Bottom));
        (TitleRows, TitleColumns) = (setup.TitleRows, setup.TitleColumns);

        if (_page.FitToPage && !content.IsChart)
        {
            int low = 10, high = 100;
            while (low < high)
            {
                var middle = (low + high + 1) / 2;
                Lay(middle);
                if ((_page.FitWidth <= 0 || Across.Count <= _page.FitWidth) && (_page.FitHeight <= 0 || Down.Count <= _page.FitHeight)) low = middle;
                else high = middle - 1;
            }
            Lay(low);
        }
        else Lay(content.IsChart ? 100 : Math.Clamp(_page.Scale, 10, 400));
    }

    /// <summary>From pixels of the screen to dots: a column holds as many digits as on the screen, each in whole dots.</summary>
    public static double ColumnRatio(SheetContent content)
    {
        var font = content.NormalFont;
        return Math.Round(CellMetrics.Face(font).MaxDigitWidth * Math.Round(CellMetrics.Px(font.Size) * Pixel)) / Math.Max(1, content.Book.DigitWidth);
    }

    /// <summary>The cells on a page, without the repeated ones.</summary>
    public CellRange CellsOf(int page)
    {
        var (across, down) = this[page];
        return new CellRange(Rows.IndexAt(down.From), Columns.IndexAt(across.From), Rows.IndexAt(down.To - 1), Columns.IndexAt(across.To - 1));
    }

    public static int Dots(double inches) => (int)Math.Round(inches * Dpi);

    public int PaperWidth { get; }
    public int PaperHeight { get; }

    /// <summary>Between the margins.</summary>
    public int RoomWidth { get; }
    public int RoomHeight { get; }

    public Band? TitleRows { get; }
    public Band? TitleColumns { get; }

    public CellRange Range => _range;

    public PageSetup Page => _page;

    public int Percent { get; private set; }

    public AxisMap Rows { get; private set; } = null!;
    public AxisMap Columns { get; private set; } = null!;

    /// <summary>The pages side by side and below each other.</summary>
    public List<Stretch> Across { get; private set; } = [];
    public List<Stretch> Down { get; private set; } = [];

    public int Count { get; private set; }

    /// <summary>Leaves out blank pages at the end, as Excel does when nobody said what to print.</summary>
    public void DropBlankEnd()
    {
        while (Count > 1)
        {
            if (!PrintedRange.IsBlank(_content, CellsOf(Count - 1))) return;
            Count--;
        }
    }

    /// <summary>Room of the row numbers and column letters, 0 when they are not printed.</summary>
    public int HeadingWidth { get; private set; }
    public int HeadingHeight { get; private set; }

    public (Stretch Across, Stretch Down) this[int page] => _page.OverThenDown ? (Across[page % Across.Count], Down[page / Across.Count]) : (Across[page / Down.Count], Down[page % Down.Count]);

    /// <summary>The page showing a cell, -1 when it is outside of the range.</summary>
    public int PageOf(int row, int column)
    {
        if (!_range.Contains(row, column)) return -1;
        int x = Find(Across, Columns.Offset(column)), y = Find(Down, Rows.Offset(row));
        if (x < 0 || y < 0) return -1;
        var page = _page.OverThenDown ? y * Across.Count + x : x * Down.Count + y;
        return page < Count ? page : -1;

        static int Find(List<Stretch> all, long at)
        {
            int low = 0, high = all.Count - 1;
            while (low < high)
            {
                var middle = (low + high) / 2;
                if (all[middle].To <= at) low = middle + 1;
                else high = middle;
            }
            return low < all.Count && at >= all[low].From && at < all[low].To ? low : -1;
        }
    }

    private void Lay(int percent)
    {
        Percent = percent;
        double part = percent / 100.0, scale = Pixel * part;
        // the sizes at 100 % are whole dots already, and are rounded again when the sheet is scaled
        Rows = _rows.Resized(px => Math.Max(1, Math.Round(Math.Floor(px * _rowRatio + 1e-6) * part)) / scale, scale);
        Columns = _columns.Resized(px => Math.Max(1, Math.Round(Math.Round(px * _columnRatio) * part)) / scale, scale);
        if (_page.Headings && !_content.IsChart)
        {
            var digits = Math.Max(4, (_range.Bottom + 1).ToString(System.Globalization.CultureInfo.InvariantCulture).Length + 1);
            HeadingWidth = (int)Math.Round(digits * _digit * part);
            HeadingHeight = (int)Math.Round(_normalRow * part) + Line / 2;
        }
        Across = Divide(Columns, _range.Left, _range.Right, RoomWidth - HeadingWidth, TitleColumns, _page.ColumnBreaks);
        Down = Divide(Rows, _range.Top, _range.Bottom, RoomHeight - HeadingHeight, TitleRows, _page.RowBreaks);
        Count = Across.Count * Down.Count;
    }

    private List<Stretch> Divide(AxisMap axis, int first, int last, int room, Band? titles, Seq<int> breaks)
    {
        var pages = new List<Stretch>();
        long at = axis.Offset(first), end = axis.Offset(last + 1);
        var next = 0; // the break set by hand that comes next
        var byHand = _page.FitToPage ? [] : ((IEnumerable<int>)breaks).Where(b => b > first && b <= last).Order().ToArray();
        while (at < end)
        {
            var titled = titles is { } t && axis.IndexAt(at) > t.Last;
            long most = Math.Max(Dots(0.1), room - (titled ? axis.Span(titles!.Value.First, titles.Value.Last) : 0)), to = Math.Min(end, at + most);
            if (to < end)
            {
                // whole rows, unless one is larger than the page: then it goes on on the next one
                var edge = axis.Offset(axis.IndexAt(to));
                if (edge > at) to = edge;
            }
            while (next < byHand.Length && axis.Offset(byHand[next]) <= at) next++;
            if (next < byHand.Length) to = Math.Min(to, axis.Offset(byHand[next]));
            pages.Add(new Stretch(at, to, titled));
            at = to;
        }
        return pages;
    }
}
