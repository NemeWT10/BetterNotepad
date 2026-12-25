using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Printing;

namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>
/// The marks of the print view on the sheet: what is not printed is dimmed, pages have a border and a large quiet number, page lines
/// and the edges of the print can be dragged, a click on a heading leaves the column or row out.
/// </summary>
internal sealed class PrintOverlay(SheetPrintModel model, FrameworkElement look) : SheetOverlay
{
    private enum Grip : byte { None, ColumnBreak, RowBreak, Left, Top, Right, Bottom, ColumnHeading, RowHeading }

    /// <summary>A thing under the mouse: <paramref name="Index"/> is the row or column the line stands before.</summary>
    private readonly record struct Target(Grip Grip, int Index = 0, int Area = 0, bool ByHand = false)
    {
        public bool IsColumn => Grip is Grip.ColumnBreak or Grip.Left or Grip.Right or Grip.ColumnHeading;
    }

    private readonly List<OverlayPane> _panes = [];
    private Target _over, _held;
    private int _to;
    private Point _mouse;
    private PrintSetup? _before;
    private (Target Target, long Time) _lastDown;
    private int _page = -1;

    /// <summary>The panes as they were drawn last.</summary>
    internal IReadOnlyList<OverlayPane> Panes => _panes;

    /// <summary>A page was clicked: show it in the preview.</summary>
    public event Action<int>? PageWanted;

    /// <summary>The page shown in the preview: its number is stronger.</summary>
    public int Page
    {
        get => _page;
        set
        {
            if (_page == value) return;
            _page = value;
            Redraw();
        }
    }

    public void Refresh()
    {
        if (_held.Grip == Grip.None) _over = default; // the lines are elsewhere now
        Redraw();
    }

    // ───────────── drawing ─────────────

    /// <summary>Blue as page lines have always been, whatever the theme calls "info"; deep enough for white paper, light enough for a dark sheet.</summary>
    internal static Color Blue(Skin skin, bool darkSheet)
    {
        var c = Skin.ColorOf(skin.Info);
        if (c.B < c.R + 40 || c.B < c.G) c = Color.FromRgb(0x4A, 0x9E, 0xF0);
        var luma = 0.299 * c.R + 0.587 * c.G + 0.114 * c.B;
        if (darkSheet)
        {
            var t = luma < 150 ? (150 - luma) / (255 - luma) : 0;
            return Color.FromRgb((byte)(c.R + (255 - c.R) * t), (byte)(c.G + (255 - c.G) * t), (byte)(c.B + (255 - c.B) * t));
        }
        var k = luma > 110 ? 110 / luma : 1;
        return Color.FromRgb((byte)(c.R * k), (byte)(c.G * k), (byte)Math.Min(255, c.B * (k + 1) / 2));
    }

    private static Pen PenOf(Color c, double width, bool dashed)
    {
        var p = new Pen(Skin.Solid(c), width);
        if (dashed) p.DashStyle = new DashStyle([5, 4], 0);
        p.Freeze();
        return p;
    }

    private static Brush Veil(Skin skin, double strength)
    {
        var c = Skin.ColorOf(skin.Desk);
        c.A = (byte)(255 * strength);
        return Skin.Solid(c);
    }

    public override void DrawCells(DrawingContext dc, OverlayPane pane)
    {
        Remember(pane);
        var skin = Skin.Of(look);
        var d = pane.PixelsPerDip;
        if (model.Plan is not { } plan)
        {
            dc.DrawRectangle(Veil(skin, 0.5), null, pane.Bounds);
            return;
        }
        var areas = Areas(plan);
        // everything but the printed ranges
        var outside = new StreamGeometry { FillRule = FillRule.EvenOdd };
        using (var g = outside.Open())
        {
            Box(g, pane.Bounds);
            foreach (var a in areas) Box(g, Rect.Intersect(pane.Area(a), pane.Bounds));
        }
        outside.Freeze();
        var veil = Veil(skin, skin.IsDark ? 0.74 : 0.7);
        dc.DrawGeometry(veil, null, outside);

        var blue = Blue(skin, pane.IsDark);
        for (var i = 0; i < areas.Count; i++)
        {
            var box = pane.Area(areas[i]);
            if (!box.IntersectsWith(pane.Bounds)) continue;
            LeftOut(dc, pane, skin, plan.Setup.SkippedColumns, true, box);
            LeftOut(dc, pane, skin, plan.Setup.SkippedRows, false, box);
            if (i >= plan.Areas.Count) continue;
            var area = plan.Areas[i];
            Numbers(dc, pane, skin, area, blue);
            Lines(dc, pane, area, box, blue, i);
            // the frame of the print
            var pen = PenOf(blue, Math.Round(2 * d), false);
            dc.DrawRectangle(null, pen, box);
            Handles(dc, pane, skin, box, blue, i);
        }
        if (_held.Grip is >= Grip.ColumnBreak and <= Grip.Bottom)
        {
            // where the line would go
            var pen = PenOf(blue, Math.Round(3 * d), false);
            if (_held.IsColumn) dc.DrawLine(pen, new Point(pane.X(_to), pane.Bounds.Top), new Point(pane.X(_to), pane.Bounds.Bottom));
            else dc.DrawLine(pen, new Point(pane.Bounds.Left, pane.Y(_to)), new Point(pane.Bounds.Right, pane.Y(_to)));
        }
        Hint(dc, pane, skin);

        static void Box(StreamGeometryContext g, Rect r)
        {
            if (r.IsEmpty || r.Width <= 0 || r.Height <= 0) return;
            g.BeginFigure(r.TopLeft, true, true);
            g.PolyLineTo([r.TopRight, r.BottomRight, r.BottomLeft], false, false);
        }
    }

    /// <summary>The ranges as they are shown: while an edge is dragged, with the new edge.</summary>
    private List<CellRange> Areas(PrintPlan plan)
    {
        var all = plan.Areas.Select(a => a.Range).ToList();
        if (_held.Grip is >= Grip.Left and <= Grip.Bottom && _held.Area < all.Count) all[_held.Area] = Dragged(all[_held.Area]);
        return all;
    }

    private CellRange Dragged(CellRange r) => _held.Grip switch
    {
        Grip.Left => r with { Left = Math.Clamp(_to, 0, r.Right) }, Grip.Right => r with { Right = Math.Clamp(_to - 1, r.Left, CellRef.MaxColumns - 1) },
        Grip.Top => r with { Top = Math.Clamp(_to, 0, r.Bottom) }, Grip.Bottom => r with { Bottom = Math.Clamp(_to - 1, r.Top, CellRef.MaxRows - 1) }, _ => r,
    };

    /// <summary>Columns or rows left out on paper: dimmed and hatched, so that they do not look forgotten.</summary>
    private static void LeftOut(DrawingContext dc, OverlayPane pane, Skin skin, Seq<Band> bands, bool columns, Rect area)
    {
        foreach (var b in bands)
        {
            Rect r;
            if (columns)
            {
                double x0 = pane.X(b.First), x1 = pane.X(b.Last + 1);
                r = new Rect(Math.Min(x0, x1), area.Y, Math.Abs(x1 - x0), area.Height);
            }
            else r = new Rect(area.X, pane.Y(b.First), area.Width, Math.Max(0, pane.Y(b.Last + 1) - pane.Y(b.First)));
            r.Intersect(pane.Bounds);
            r.Intersect(area);
            if (r.IsEmpty || r.Width < 1 || r.Height < 1) continue;
            dc.DrawRectangle(Veil(skin, 0.7), null, r);
            var clip = new RectangleGeometry(r);
            clip.Freeze();
            dc.PushClip(clip);
            dc.PushOpacity(0.35);
            var pen = skin.Pen(skin.Faint, pane.PixelsPerDip);
            var step = 9 * pane.PixelsPerDip;
            for (var x = Math.Floor((r.X - r.Height) / step) * step; x < r.Right; x += step) dc.DrawLine(pen, new Point(x, r.Bottom), new Point(x + r.Height, r.Top));
            dc.Pop();
            dc.Pop();
        }
    }

    private void Numbers(DrawingContext dc, OverlayPane pane, Skin skin, PlanArea area, Color blue)
    {
        var d = pane.PixelsPerDip;
        int x0 = Math.Max(0, Part(area.Columns, pane.FirstColumn)), x1 = Part(area.Columns, pane.LastColumn), y0 = Math.Max(0, Part(area.Rows, pane.FirstRow)), y1 = Part(area.Rows, pane.LastRow);
        for (var y = y0; y <= y1; y++)
        for (var x = x0; x <= x1; x++)
        {
            if ((uint)x >= (uint)area.Columns.Count || (uint)y >= (uint)area.Rows.Count) continue;
            var cells = new CellRange(area.Rows[y].First, area.Columns[x].First, area.Rows[y].Last, area.Columns[x].Last);
            var box = Rect.Intersect(pane.Area(cells), pane.Bounds);
            var page = area.PageAt(x, y);
            if (box.IsEmpty) continue;
            if (page < 0)
            {
                dc.DrawRectangle(Veil(skin, 0.6), null, box); // blank at the end: not printed
                continue;
            }
            // in the middle of what can be seen of the page
            var size = Math.Min(Math.Min(box.Width / 3.2, box.Height * 0.55), 92 * d);
            if (size < 13 * d) continue;
            var ink = blue;
            ink.A = (byte)(page == _page ? 0x42 : 0x24);
            var t = Txt.Make((page + 1).ToString(model.Labels.Culture), size / d, Skin.Solid(ink), new TextScale(1, TextFormattingMode.Ideal), semi: true);
            dc.PushTransform(new MatrixTransform(d, 0, 0, d, box.X + (box.Width - t.Width * d) / 2, box.Y + (box.Height - t.Height * d) / 2));
            dc.DrawText(t, default);
            dc.Pop();
        }

        // the part an index lies in, or the one after it
        static int Part(IReadOnlyList<PlanPart> parts, int index)
        {
            int low = 0, high = parts.Count - 1;
            while (low < high)
            {
                var middle = (low + high) / 2;
                if (parts[middle].Last < index) low = middle + 1;
                else high = middle;
            }
            return low;
        }
    }

    private void Lines(DrawingContext dc, OverlayPane pane, PlanArea area, Rect box, Color blue, int index)
    {
        var d = pane.PixelsPerDip;
        for (var i = 1; i < area.Columns.Count; i++)
        {
            var part = area.Columns[i];
            if (_held is { Grip: Grip.ColumnBreak } h && h.Area == index && h.Index == part.First) continue;
            double x = pane.X(part.First);
            if (x < pane.Bounds.Left - 4 || x > pane.Bounds.Right + 4) continue;
            var strong = _over.Grip == Grip.ColumnBreak && _over.Area == index && _over.Index == part.First;
            dc.DrawLine(PenOf(blue, Math.Round((strong ? 3 : part.ByHand ? 2 : 1.4) * d), !part.ByHand && !strong), new Point(x, Math.Max(box.Top, pane.Bounds.Top)), new Point(x, Math.Min(box.Bottom, pane.Bounds.Bottom)));
        }
        for (var i = 1; i < area.Rows.Count; i++)
        {
            var part = area.Rows[i];
            if (part.First < pane.FirstRow - 1 || _held is { Grip: Grip.RowBreak } h && h.Area == index && h.Index == part.First) continue;
            if (part.First > pane.LastRow + 1) break;
            var y = pane.Y(part.First);
            var strong = _over.Grip == Grip.RowBreak && _over.Area == index && _over.Index == part.First;
            dc.DrawLine(PenOf(blue, Math.Round((strong ? 3 : part.ByHand ? 2 : 1.4) * d), !part.ByHand && !strong), new Point(Math.Max(box.Left, pane.Bounds.Left), y), new Point(Math.Min(box.Right, pane.Bounds.Right), y));
        }
    }

    /// <summary>Small bars in the middle of the edges that say: this can be moved.</summary>
    private void Handles(DrawingContext dc, OverlayPane pane, Skin skin, Rect box, Color blue, int index)
    {
        var d = pane.PixelsPerDip;
        var seen = Rect.Intersect(box, pane.Bounds);
        if (seen.IsEmpty) return;
        double cx = seen.X + seen.Width / 2, cy = seen.Y + seen.Height / 2;
        foreach (var (grip, at, wide) in new[] { (Grip.Left, new Point(box.Left, cy), false), (Grip.Right, new Point(box.Right, cy), false), (Grip.Top, new Point(cx, box.Top), true), (Grip.Bottom, new Point(cx, box.Bottom), true) })
        {
            var strong = _over.Grip == grip && _over.Area == index || _held.Grip == grip && _held.Area == index;
            double length = (strong ? 34 : 26) * d, thick = (strong ? 9 : 7) * d;
            var r = wide ? new Rect(at.X - length / 2, at.Y - thick / 2, length, thick) : new Rect(at.X - thick / 2, at.Y - length / 2, thick, length);
            dc.DrawRoundedRectangle(Skin.Solid(blue), PenOf(pane.IsDark ? Skin.ColorOf(skin.Desk) : Colors.White, 1.5 * d, false), r, thick / 2, thick / 2);
        }
    }

    /// <summary>One line beside the mouse that says what a click or a drag does.</summary>
    private void Hint(DrawingContext dc, OverlayPane pane, Skin skin)
    {
        if (_held.Grip != Grip.None || HintText() is not { } text) return;
        // for a heading the words stand in the cells next to it
        var heading = _over.Grip is Grip.ColumnHeading or Grip.RowHeading;
        if (heading ? !(_over.IsColumn ? pane.ColumnHeading : pane.RowHeading).Contains(_mouse) : !pane.Bounds.Contains(_mouse)) return;
        var d = pane.PixelsPerDip;
        var t = Txt.Make(text, Txt.Small, skin.Text, new TextScale(1, TextFormattingMode.Ideal));
        double w = (t.Width + 20) * d, h = 26 * d, x = _mouse.X + 14 * d, y = _mouse.Y + 20 * d;
        if (heading) (x, y) = _over.IsColumn ? (x, pane.Bounds.Top + 8 * d) : (pane.Bounds.Left + 8 * d, _mouse.Y - h / 2);
        x = Math.Min(x, pane.Bounds.Right - w - 6 * d);
        if (y + h > pane.Bounds.Bottom - 4) y = _mouse.Y - h - 10 * d;
        Pill(dc, skin, new Rect(x, y, w, h), t, d);
    }

    private static void Pill(DrawingContext dc, Skin skin, Rect r, System.Windows.Media.FormattedText t, double d)
    {
        dc.DrawRoundedRectangle(skin.Surface, skin.Pen(skin.BorderStrong, d), r, 8 * d, 8 * d);
        dc.PushTransform(new MatrixTransform(d, 0, 0, d, r.X + 10 * d, r.Y + (r.Height - t.Height * d) / 2));
        dc.DrawText(t, default);
        dc.Pop();
    }

    private string? HintText() => _over.Grip switch
    {
        Grip.ColumnBreak or Grip.RowBreak => model.Labels[_over.ByHand ? "sheet.break.hand" : "sheet.break"],
        >= Grip.Left and <= Grip.Bottom => model.Labels["sheet.area"],
        Grip.ColumnHeading => model.Labels.Format(PrintSetup.Contains(model.Setup.SkippedColumns, _over.Index) ? "sheet.take.column" : "sheet.skip.column", PrintWords.Column(_over.Index)),
        Grip.RowHeading => model.Labels.Format(PrintSetup.Contains(model.Setup.SkippedRows, _over.Index) ? "sheet.take.row" : "sheet.skip.row", _over.Index + 1),
        _ => null,
    };

    public override void DrawHeadings(DrawingContext dc, OverlayPane pane)
    {
        Remember(pane);
        if (model.Plan is not { } plan) return;
        var skin = Skin.Of(look);
        var d = pane.PixelsPerDip;
        var areas = Areas(plan);
        Heading(true, pane.ColumnHeading, pane.FirstColumn, pane.LastColumn, plan.Setup.SkippedColumns);
        Heading(false, pane.RowHeading, pane.FirstRow, pane.LastRow, plan.Setup.SkippedRows);

        void Heading(bool columns, Rect strip, int first, int last, Seq<Band> skipped)
        {
            if (strip.IsEmpty || strip.Width <= 0 || strip.Height <= 0) return;
            var blue = Skin.Solid(Blue(skin, skin.IsDark)); // headings follow the theme, not the paper
            for (var i = first; i <= last && i >= 0; i++)
            {
                double a = columns ? pane.X(i) : pane.Y(i), b = columns ? pane.X(i + 1) : pane.Y(i + 1);
                if (a > b) (a, b) = (b, a);
                if (b - a < 1) continue; // hidden on the sheet
                var r = Rect.Intersect(columns ? new Rect(a, strip.Y, b - a, strip.Height) : new Rect(strip.X, a, strip.Width, b - a), strip);
                if (r.IsEmpty) continue;
                var inside = areas.Exists(x => columns ? i >= x.Left && i <= x.Right : i >= x.Top && i <= x.Bottom);
                var hover = _over.Grip == (columns ? Grip.ColumnHeading : Grip.RowHeading) && _over.Index == i;
                if (!inside)
                {
                    dc.DrawRectangle(Veil(skin, 0.6), null, r);
                    continue;
                }
                var off = PrintSetup.Contains(skipped, i);
                if (off) dc.DrawRectangle(Veil(skin, 0.55), null, r);
                else dc.DrawRectangle(blue, null, columns ? new Rect(r.X, r.Bottom - 2 * d, r.Width, 2 * d) : new Rect(r.Right - 2 * d, r.Y, 2 * d, r.Height)); // printed
                if (hover) dc.DrawRectangle(skin.AccentSoft, null, r);
                if (!off && !hover) continue;
                // a crossed letter = left out; under the mouse a sign of what a click does
                double cx = r.X + r.Width / 2, cy = r.Y + r.Height / 2;
                if (hover)
                {
                    var round = 8 * d;
                    dc.DrawEllipse(off ? skin.AccentFill : skin.Surface, skin.Pen(off ? skin.AccentFill : skin.BorderStrong, d), new Point(cx, cy), round, round);
                    var sign = skin.Pen(off ? skin.OnAccent : skin.Text, 1.5 * d);
                    dc.DrawLine(sign, new Point(cx - 3.5 * d, cy), new Point(cx + 3.5 * d, cy));
                    if (off) dc.DrawLine(sign, new Point(cx, cy - 3.5 * d), new Point(cx, cy + 3.5 * d));
                }
                else dc.DrawLine(skin.Pen(skin.Dim, 1.4 * d), new Point(cx - 7 * d, cy + 5 * d), new Point(cx + 7 * d, cy - 5 * d));
            }
        }
    }

    // ───────────── mouse ─────────────

    /// <summary>The panes as they were drawn last: places of lines are looked up in them.</summary>
    private void Remember(OverlayPane pane)
    {
        _panes.RemoveAll(p => p.Bounds.IntersectsWith(Rect.Inflate(pane.Bounds, -1, -1)) || p.Bounds == pane.Bounds);
        _panes.Add(pane);
    }

    private OverlayPane? PaneAt(Point p, bool nearest)
    {
        foreach (var x in _panes)
            if (x.Bounds.Contains(p)) return x;
        return nearest ? _panes.MinBy(x => Math.Abs(p.X - Math.Clamp(p.X, x.Bounds.Left, x.Bounds.Right)) + Math.Abs(p.Y - Math.Clamp(p.Y, x.Bounds.Top, x.Bounds.Bottom))) : null;
    }

    private Target Find(OverlayPoint at)
    {
        if (model.Plan is not { } plan || plan.Sheet.Kind == SheetKind.Chart) return default;
        if (at.Place is OverlayPlace.ColumnHeading or OverlayPlace.RowHeading)
        {
            var column = at.Place == OverlayPlace.ColumnHeading;
            var i = column ? at.Column : at.Row;
            return plan.Areas.Any(a => column ? i >= a.Range.Left && i <= a.Range.Right : i >= a.Range.Top && i <= a.Range.Bottom) ? new Target(column ? Grip.ColumnHeading : Grip.RowHeading, i) : default;
        }
        if (at.Place != OverlayPlace.Cells || PaneAt(at.Position, false) is not { } pane) return default;
        var reach = 5 * pane.PixelsPerDip;
        var p = at.Position;
        for (var n = 0; n < plan.Areas.Count; n++)
        {
            var area = plan.Areas[n];
            var box = pane.Area(area.Range);
            var near = Rect.Inflate(box, reach, reach);
            if (!near.Contains(p)) continue;
            // breaks first: the last one may lie close to the edge
            foreach (var part in Around(area.Columns, at.Column))
                if (Math.Abs(p.X - pane.X(part.First)) <= reach) return new Target(Grip.ColumnBreak, part.First, n, part.ByHand);
            foreach (var part in Around(area.Rows, at.Row))
                if (Math.Abs(p.Y - pane.Y(part.First)) <= reach) return new Target(Grip.RowBreak, part.First, n, part.ByHand);
            var (left, right) = pane.IsMirrored ? (Grip.Right, Grip.Left) : (Grip.Left, Grip.Right);
            if (Math.Abs(p.X - box.Right) <= reach) return Edge(right);
            if (Math.Abs(p.Y - box.Bottom) <= reach) return Edge(Grip.Bottom);
            if (Math.Abs(p.X - box.Left) <= reach) return Edge(left);
            if (Math.Abs(p.Y - box.Top) <= reach) return Edge(Grip.Top);

            Target Edge(Grip g) => new(g, g switch { Grip.Left => area.Range.Left, Grip.Top => area.Range.Top, Grip.Right => area.Range.Right + 1, _ => area.Range.Bottom + 1 }, n);
        }
        return default;

        // the parts beginning at, just before or just after an index
        static IEnumerable<PlanPart> Around(IReadOnlyList<PlanPart> parts, int index)
        {
            var i = PlanArea.PartOf(parts, index);
            for (var k = Math.Max(1, i); k <= i + 1 && k < parts.Count && i >= 0; k++) yield return parts[k];
        }
    }

    public override Cursor? CursorAt(OverlayPoint at) => (_held.Grip != Grip.None ? _held : Find(at)) switch
    {
        { Grip: Grip.ColumnHeading or Grip.RowHeading } => Cursors.Hand,
        { Grip: Grip.None } => null,
        { IsColumn: true } => Cursors.SizeWE,
        _ => Cursors.SizeNS,
    };

    public override bool Down(OverlayPoint at, MouseButton button, ModifierKeys keys)
    {
        if (button != MouseButton.Left || model.Plan is not { } plan) return false;
        var t = Find(at);
        _mouse = at.Position;
        if (t.Grip == Grip.None)
        {
            if (at.Place == OverlayPlace.Cells && PageAt(plan, at.Row, at.Column) is >= 0 and var page) PageWanted?.Invoke(page);
            return true; // a click on the sheet does nothing else here
        }
        var again = _lastDown.Target == t && Environment.TickCount64 - _lastDown.Time < 450;
        _lastDown = (t, Environment.TickCount64);
        if (again && t is { ByHand: true, Grip: Grip.ColumnBreak or Grip.RowBreak })
        {
            _over = default;
            model.Setup = plan.Setup.MoveBreak(t.IsColumn, t.Index, null);
            return true;
        }
        (_held, _to, _before) = (t, t.Index, plan.Setup);
        if (t.Grip is Grip.ColumnHeading or Grip.RowHeading) Skip(t.Index);
        Redraw();
        return true;
    }

    private static int PageAt(PrintPlan plan, int row, int column)
    {
        foreach (var a in plan.Areas)
            if (a.Range.Contains(row, column)) return a.PageAt(PlanArea.PartOf(a.Columns, column) is >= 0 and var x ? x : 0, PlanArea.PartOf(a.Rows, row) is >= 0 and var y ? y : 0);
        return -1;
    }

    /// <summary>Leaves out (or takes back) everything from the heading pressed first to this one.</summary>
    private void Skip(int to)
    {
        var column = _held.Grip == Grip.ColumnHeading;
        var skip = !PrintSetup.Contains(column ? _before!.SkippedColumns : _before!.SkippedRows, _held.Index);
        _to = to;
        model.Setup = _before.Skip(column, new Band(Math.Min(_held.Index, to), Math.Max(_held.Index, to)), skip);
    }

    public override void Move(OverlayPoint at)
    {
        _mouse = at.Position;
        if (_held.Grip == Grip.None)
        {
            var t = Find(at);
            if (t == _over && HintText() is null) return;
            _over = t;
            Redraw();
            return;
        }
        if (_held.Grip is Grip.ColumnHeading or Grip.RowHeading)
        {
            var i = _held.Grip == Grip.ColumnHeading ? at.Column : at.Row;
            if (i >= 0 && i != _to) Skip(i);
            return;
        }
        // to the nearest edge between two rows or columns
        if (PaneAt(at.Position, true) is not { } pane) return;
        var index = _held.IsColumn ? at.Column : at.Row;
        if (index < 0) return;
        double a = _held.IsColumn ? pane.X(index) : pane.Y(index), b = _held.IsColumn ? pane.X(index + 1) : pane.Y(index + 1), m = _held.IsColumn ? at.Position.X : at.Position.Y;
        var to = Math.Abs(m - b) < Math.Abs(m - a) ? index + 1 : index;
        if (to == _to) return;
        _to = to;
        Redraw();
    }

    public override void Up(OverlayPoint at)
    {
        var (held, to, before) = (_held, _to, _before);
        (_held, _over, _before) = (default, default, null);
        if (before is null || model.Plan is not { } plan) return;
        if (held.Grip is Grip.ColumnBreak or Grip.RowBreak)
        {
            if (to != held.Index) MoveBreak(plan, held, to);
        }
        else if (held.Grip is >= Grip.Left and <= Grip.Bottom && to != held.Index && held.Area < plan.Areas.Count)
        {
            // the first change of an edge makes a print area of what was "everything"
            var areas = plan.Areas.Select(a => a.Range).ToArray();
            (_held, _to) = (held, to);
            areas[held.Area] = Dragged(areas[held.Area]);
            _held = default;
            model.Use(plan.Setup with { Areas = areas });
        }
        Redraw();
    }

    /// <summary>
    /// A break dragged inwards is one set by hand. Dragged outwards more has to go on the page than fits: the print gets smaller until it
    /// does, as in Excel.
    /// </summary>
    private void MoveBreak(PrintPlan plan, Target held, int to)
    {
        var column = held.IsColumn;
        var area = plan.Areas[held.Area];
        var parts = column ? area.Columns : area.Rows;
        var i = PlanArea.PartOf(parts, held.Index);
        if (i < 1) return;
        var before = parts[i - 1];
        if (to <= before.First)
        {
            // pushed over the page before it: the break goes away, a page line by itself comes back
            if (held.ByHand) model.Setup = plan.Setup.MoveBreak(column, held.Index, null);
            return;
        }
        var setup = plan.Setup;
        if (setup.Page.FitToPage) setup = setup.Scaled(plan.Percent); // breaks do not count while pages are fitted
        setup = setup.MoveBreak(column, held.ByHand ? held.Index : null, null);
        var end = column ? area.Range.Right + 1 : area.Range.Bottom + 1;
        var moved = to >= end ? setup : setup.MoveBreak(column, null, to);
        int low = 10, high = setup.Page.Scale;
        if (Reaches(high)) low = high;
        while (low < high)
        {
            var middle = (low + high + 1) / 2;
            if (Reaches(middle)) low = middle;
            else high = middle - 1;
        }
        model.Setup = moved.Scaled(low);

        bool Reaches(int percent)
        {
            var p = model.Try(moved.Scaled(percent));
            if (held.Area >= p.Areas.Count) return false;
            var now = column ? p.Areas[held.Area].Columns : p.Areas[held.Area].Rows;
            var at = PlanArea.PartOf(now, before.First);
            return at >= 0 && now[at].Last >= Math.Min(to, end) - 1;
        }
    }

    public override void Cancel()
    {
        if (_held.Grip is Grip.ColumnHeading or Grip.RowHeading && _before is { } before) model.Setup = before;
        (_held, _over, _before) = (default, default, null);
        Redraw();
    }

    public override void Leave()
    {
        if (_held.Grip != Grip.None) return;
        _over = default;
        _mouse = new Point(-1, -1);
        Redraw();
    }
}
