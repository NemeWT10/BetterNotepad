using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Sheet.Wpf.Geometry;

namespace BetterNotepad.Sheet.Wpf;

using Track = BetterNotepad.Sheet.Wpf.Geometry.Track; // WPF has a control of this name

public enum OverlayPlace { Outside, Cells, ColumnHeading, RowHeading, Corner }

/// <summary>Where the mouse is: device pixels of the sheet, what lies there, and the row and column (-1 where there is none).</summary>
public readonly record struct OverlayPoint(Point Position, OverlayPlace Place, int Row, int Column);

/// <summary>
/// Something drawn over the sheet that gets mouse and keyboard first, such as the print view. While it is set on
/// <see cref="WorkbookView.Overlay"/> cells are neither selected nor edited; scrolling, zoom and changing sheets go on.
/// Everything is measured in device pixels of the sheet.
/// </summary>
public abstract class SheetOverlay
{
    /// <summary>It looks different now: draw it again.</summary>
    public event Action? Changed;

    protected void Redraw() => Changed?.Invoke();

    /// <summary>Over cells and drawings, once for every visible pane and clipped to it.</summary>
    public virtual void DrawCells(DrawingContext dc, OverlayPane pane) { }

    /// <summary>Over the column letters and row numbers that belong to a pane; clipped to the headings.</summary>
    public virtual void DrawHeadings(DrawingContext dc, OverlayPane pane) { }

    /// <summary>null = the plain arrow.</summary>
    public virtual Cursor? CursorAt(OverlayPoint at) => null;

    /// <summary>A button went down; true = the mouse belongs to the overlay until it comes up.</summary>
    public virtual bool Down(OverlayPoint at, MouseButton button, ModifierKeys keys) => false;

    /// <summary>The mouse moved, with a button held or without.</summary>
    public virtual void Move(OverlayPoint at) { }

    public virtual void Up(OverlayPoint at) { }

    /// <summary>The mouse was taken away while the button was held (another window, Esc): nothing of the dragging counts.</summary>
    public virtual void Cancel() { }

    /// <summary>The mouse left the sheet.</summary>
    public virtual void Leave() { }

    /// <summary>A key, before the view scrolls with it; false = not wanted.</summary>
    public virtual bool Key(Key key, ModifierKeys keys) => false;
}

/// <summary>One of up to four parts of the view (frozen or split panes) and where its rows and columns are on the screen.</summary>
public sealed class OverlayPane
{
    private readonly Track _rows, _columns;
    private readonly double _mirror;

    internal OverlayPane(Track rows, Track columns, PaneLayout layout, double scale, double pixelsPerDip, bool mirrored)
    {
        (_rows, _columns, Scale, PixelsPerDip, IsMirrored, _mirror) = (rows, columns, scale, pixelsPerDip, mirrored, layout.Width);
        Bounds = Turned(new Rect(columns.Start, rows.Start, Math.Max(0, columns.Length), Math.Max(0, rows.Length)));
        ColumnHeading = Turned(new Rect(columns.Start, 0, Math.Max(0, columns.Length), layout.HeadingHeight));
        RowHeading = Turned(new Rect(0, rows.Start, layout.HeadingWidth, Math.Max(0, rows.Length)));
    }

    /// <summary>The place of its cells.</summary>
    public Rect Bounds { get; }

    /// <summary>The letters above its columns; empty when headings are off.</summary>
    public Rect ColumnHeading { get; }

    /// <summary>The numbers beside its rows.</summary>
    public Rect RowHeading { get; }

    /// <summary>Device pixels per pixel of the sheet at 100 %.</summary>
    public double Scale { get; }

    /// <summary>For sizes of texts and handles that do not grow with the zoom.</summary>
    public double PixelsPerDip { get; }

    /// <summary>A sheet from right to left: <see cref="X"/> gets smaller with the columns.</summary>
    public bool IsMirrored { get; }

    /// <summary>The cells stand on dark paper.</summary>
    public bool IsDark { get; init; }

    public int FirstRow => _rows.FirstVisible;
    public int LastRow => _rows.LastVisible;
    public int FirstColumn => _columns.FirstVisible;
    public int LastColumn => _columns.LastVisible;

    /// <summary>The edge a column begins at; also for columns out of view, and for the one behind the last.</summary>
    public double X(int column) => _columns.ScreenOf(Math.Clamp(column, 0, CellRef.MaxColumns)) is var x && IsMirrored ? _mirror - x : x;

    /// <summary>The upper edge of a row; also for rows out of view, and for the one behind the last.</summary>
    public double Y(int row) => _rows.ScreenOf(Math.Clamp(row, 0, CellRef.MaxRows));

    /// <summary>The place of a block of cells, cut to a little more than the view so that lines along its edges stay outside.</summary>
    public Rect Area(CellRange cells)
    {
        const double beyond = 200;
        double x0 = X(cells.Left), x1 = X(cells.Right + 1), y0 = Y(cells.Top), y1 = Y(cells.Bottom + 1);
        if (x0 > x1) (x0, x1) = (x1, x0);
        x0 = Math.Max(x0, Bounds.Left - beyond);
        y0 = Math.Max(y0, Bounds.Top - beyond);
        return new Rect(x0, y0, Math.Max(0, Math.Min(x1, Bounds.Right + beyond) - x0), Math.Max(0, Math.Min(y1, Bounds.Bottom + beyond) - y0));
    }

    private Rect Turned(Rect r) => IsMirrored ? r with { X = _mirror - r.Right } : r;
}
