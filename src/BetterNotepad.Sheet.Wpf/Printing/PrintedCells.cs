using BetterNotepad.Office.Drawing;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>The cells as they go on paper: like on the screen, without the marks that help working (corners, filter arrows) and with the page setup's own wishes.</summary>
internal sealed class PrintedCells(SheetContent content, PageSetup page) : ICellLooks
{
    private readonly PageSetup _page = page;

    public Palette Palette => content.Palette;

    public CellFont NormalFont => content.NormalFont;

    public bool HasTurned => content.HasTurned;

    public void Row(int row, ReadOnlySpan<int> columns, CellPaint?[] looks)
    {
        content.Row(row, columns, looks);
        for (var i = 0; i < columns.Length; i++) Change(row, columns[i], looks[i]);
    }

    public CellPaint? Look(int row, int column)
    {
        var look = content.Look(row, column);
        Change(row, column, look);
        return look;
    }

    public int Filled(int row, int column, int step) => content.Filled(row, column, step);

    public IEnumerable<CellRange> MergesIn(CellRange range) => content.MergesIn(range);

    public string? FitGeneral(double value, int characters) => content.FitGeneral(value, characters);

    private void Change(int row, int column, CellPaint? look)
    {
        if (look is null) return;
        look.HasNote = look.HasComment = look.Suspicious = false;
        look.FilterButton = 0;
        if (look.FoldButton > 0 && content.Sheet.PivotAt(row, column) is not { Options.PrintButtons: true }) look.FoldButton = 0;
        if (_page.Errors != PrintedErrors.Displayed && look.Kind == LookKind.Logical && content.Sheet.Value(row, column).IsError)
            look.Text = _page.Errors switch { PrintedErrors.Blank => "", PrintedErrors.Dash => "--", _ => CellValue.ErrorText(CellError.NA, content.Book.Culture.PolishTerms) };
        if (_page.Draft) look.Icon = null;
        if (!_page.BlackAndWhite) return;
        look.Color = null;
        look.ScaleColor = null;
        look.Bar = null;
        var s = look.Style;
        look.Style = s with
        {
            Fill = CellFill.None, Font = s.Font with { Color = SheetColor.None },
            Border = s.Border.IsNone ? s.Border : s.Border with { Left = Black(s.Border.Left), Right = Black(s.Border.Right), Top = Black(s.Border.Top), Bottom = Black(s.Border.Bottom), Diagonal = Black(s.Border.Diagonal) },
        };
        if (look.Rich is { } rich) look.Rich = new RichText(Seq<TextRun>.Of(((IEnumerable<TextRun>)rich.Runs).Select(r => r with { Font = r.Font is { } f ? f with { Color = SheetColor.None } : null })));

        static BorderLine Black(BorderLine l) => l with { Color = SheetColor.None };
    }
}
