using System.Windows;
using System.Windows.Media;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf.Pivoting;

/// <summary>
/// What a recommended layout would look like with the real data: the report is made in a small workbook of its own, which nobody else
/// sees, from the first rows of the source, and painted like cells are.
/// </summary>
internal sealed class PivotPreview : FrameworkElement, IDisposable
{
    /// <summary>Enough to recognize the report, few enough to be there at once.</summary>
    private const int MaxRows = 3000;

    private readonly Workbook _book;
    private readonly PivotSource? _source;
    private SheetContent? _shown;
    private Worksheet? _made;

    public PivotPreview(Worksheet from, CellRange data)
    {
        _book = Workbook.New(from.Workbook.Culture);
        _book.Measurer = new SheetMeasurer();
        _book.DigitWidth = CellMetrics.DigitWidth(_book.Styles.NormalFont);
        data = data with { Bottom = Math.Min(data.Bottom, data.Top + MaxRows) };
        var values = new CellValue[data.Rows, data.Columns];
        from.ForEachCell(data, (in SheetCell c) => values[c.Row - data.Top, c.Column - data.Left] = c.Value);
        var sheet = _book.Sheets[0];
        _book.Editor.SetValues(sheet, new CellRef(0, 0), values);
        var last = new CellRange(1, 0, Math.Max(1, data.Rows - 1), 0);
        // a date is only a date by its format
        for (var c = 0; c < data.Columns; c++)
            if (from.Style(Math.Min(data.Top + 1, data.Bottom), data.Left + c).NumberFormat is var code && code != "General") _book.Editor.SetNumberFormat(sheet, new[] { last with { Left = c, Right = c } }, code);
        _source = _book.Editor.PivotSourceFor(sheet, new CellRange(0, 0, data.Rows - 1, data.Columns - 1));
        SnapsToDevicePixels = true;
        ClipToBounds = true;
        IsHitTestVisible = false;
    }

    public void Show(PivotSuggestion idea)
    {
        var editor = _book.Editor;
        if (_made is { Index: >= 0 }) editor.DeleteSheet(_made);
        (_made, _shown) = (null, null);
        try
        {
            var t = editor.CreatePivotOnNewSheet(_source!, _book.Sheets[0], idea.Arrange);
            _made = _book.Pivot(t.Key)?.Sheet;
        }
        catch (PivotException)
        {
            // what cannot be made from the first rows is shown empty; the real one says why
        }
        InvalidateVisual();
    }

    protected override void OnRender(DrawingContext dc)
    {
        dc.PushClip(new RectangleGeometry(new Rect(RenderSize), 7, 7)); // the corners of the frame around it
        dc.DrawRectangle(Brushes.White, null, new Rect(RenderSize));
        if (_made is null || _book.PivotTables.FirstOrDefault(p => ReferenceEquals(p.Sheet, _made)) is not { } place) return;
        var dpi = VisualTreeHelper.GetDpi(this).PixelsPerDip;
        var scale = dpi * 0.9;
        if (_shown is null || _shown.Rows.Scale != scale) _shown = new SheetContent(_made, scale);
        var (rows, columns) = (_shown.Rows, _shown.Columns);
        var r = place.Range;
        int bottom = Math.Min(r.Bottom, r.Top + 24), right = Math.Min(r.Right, r.Left + 12);
        dc.PushTransform(new MatrixTransform(1 / dpi, 0, 0, 1 / dpi, 6, 6));
        // the painter counts from the corner of the band
        new BandPainter(_shown, rows, columns, SheetInk.Light) { GridLines = false }.Paint(dc, r.Top, bottom, r.Left, right);
        dc.Pop();
    }

    public void Dispose()
    {
        (_made, _shown) = (null, null);
        _book.Dispose();
    }
}
