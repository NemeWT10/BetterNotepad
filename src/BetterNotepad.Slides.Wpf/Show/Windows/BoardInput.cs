using System.Windows;
using System.Windows.Input;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.Show.Windows;

/// <summary>
/// Mouse and fingers on the slide of a running show: a click goes on, follows a link or starts a film; the pen draws; the wheel turns
/// the slides, with Ctrl it enlarges; a finger swipes. The same on the audience's screen and in the presenter view.
/// </summary>
internal sealed class BoardInput
{
    private const double SwipeAway = 70, DragAway = 5;

    private readonly Board _board;
    private readonly SlideShow _show;
    private readonly Action<Point>? _menu;
    private InkStroke? _stroke;
    private Point? _down, _pan;
    private bool _moved, _erasing;
    private double _wheel;

    /// <param name="menu">Opens the menu of the right button at a point of the board.</param>
    public BoardInput(Board board, SlideShow show, Action<Point>? menu)
    {
        (_board, _show, _menu) = (board, show, menu);
        board.MouseMove += (_, e) => Move(e.GetPosition(board));
        board.MouseLeave += (_, _) => Leave();
        board.MouseLeftButtonDown += (_, e) =>
        {
            e.Handled = true;
            board.CaptureMouse();
            Down(e.GetPosition(board));
        };
        board.MouseLeftButtonUp += (_, e) =>
        {
            e.Handled = true;
            Up(e.GetPosition(board));
            board.ReleaseMouseCapture();
        };
        board.LostMouseCapture += (_, _) => Drop();
        board.MouseRightButtonUp += (_, e) =>
        {
            e.Handled = true;
            _menu?.Invoke(e.GetPosition(board));
        };
        board.MouseWheel += (_, e) =>
        {
            e.Handled = true;
            Wheel(e.Delta, e.GetPosition(board), Keyboard.Modifiers.HasFlag(ModifierKeys.Control));
        };
        // handled here from the beginning: a tap must not come a second time as a click of the mouse
        board.TouchDown += (_, e) =>
        {
            e.Handled = true;
            board.CaptureTouch(e.TouchDevice);
            Down(e.GetTouchPoint(board).Position);
        };
        board.TouchMove += (_, e) =>
        {
            e.Handled = true;
            Move(e.GetTouchPoint(board).Position);
        };
        board.TouchUp += (_, e) =>
        {
            e.Handled = true;
            Up(e.GetTouchPoint(board).Position, finger: true);
            board.ReleaseTouchCapture(e.TouchDevice);
            Leave();
        };
    }

    private ShowSession? Session => _show.Session;

    /// <summary>The pointer over something that can be clicked, or a tool.</summary>
    public Cursor CursorAt(Point p)
    {
        if (Session is not { } s) return Cursors.Arrow;
        return s.Tool switch
        {
            ShowTool.Laser => Cursors.None, ShowTool.Pen or ShowTool.Highlighter => Cursors.Pen, ShowTool.Eraser => Cursors.Cross,
            _ => LinkAt(_board.ToSlide(p)).Link.Kind != LinkKind.None ? Cursors.Hand : Cursors.Arrow,
        };
    }

    // ───────────── moving ─────────────

    public void Down(Point p)
    {
        if (Session is not { } s) return;
        (_down, _moved) = (p, false);
        var at = _board.ToSlide(p);
        switch (s.Tool)
        {
            case ShowTool.Pen or ShowTool.Highlighter when s.Curtain == ShowCurtain.None && !s.Run.IsOver:
            {
                var marker = s.Tool == ShowTool.Highlighter;
                var width = _board.Stage is { } stage ? stage.Slide.Size.Width / 960 : 1;
                _stroke = s.Ink.Begin(s.Run.Slide.Part, marker, marker ? s.MarkerColor : s.PenColor, (marker ? 16 : 3) * width / Math.Sqrt(s.Zoom.Scale), at);
                break;
            }
            case ShowTool.Eraser:
                _erasing = true;
                Erase(at);
                break;
            case ShowTool.Arrow when s.Zoom.Scale > 1: _pan = p; break;
        }
    }

    public void Move(Point p)
    {
        if (Session is not { } s) return;
        if (_down is { } from && (p - from).Length > DragAway) _moved = true;
        var at = _board.ToSlide(p);
        if (_stroke is { } stroke) s.Ink.Continue(stroke, at);
        else if (_erasing) Erase(at);
        else if (_pan is { } before && _moved)
        {
            var (scale, middle) = s.Zoom;
            var box = _board.SlideBox;
            s.SetZoom(scale, new Point(middle.X - (p.X - before.X) / (box.Width * scale), middle.Y - (p.Y - before.Y) / (box.Height * scale)));
            _pan = p;
        }
        if (s.Tool == ShowTool.Laser) s.Laser = at;
        _board.Cursor = CursorAt(p);
    }

    public void Up(Point p, bool finger = false)
    {
        if (Session is not { } s || _down is not { } from) return;
        var draws = _stroke is not null || _erasing;
        var panned = _pan is not null && _moved;
        Drop();
        if (draws || panned) return;
        var away = p - from;
        if (finger && Math.Abs(away.X) > SwipeAway && Math.Abs(away.X) > 2 * Math.Abs(away.Y))
        {
            if (away.X < 0) s.Forward();
            else s.Backward();
        }
        else if (away.Length <= 3 * DragAway) Click(_board.ToSlide(p));
    }

    private void Drop()
    {
        _stroke = null;
        _down = _pan = null;
        _erasing = false;
    }

    private void Leave()
    {
        if (Session is { Tool: ShowTool.Laser } s) s.Laser = null;
    }

    private void Erase(Point at)
    {
        if (Session is { } s) s.Ink.Erase(s.Run.Slide.Part, at, 6 / s.Zoom.Scale);
    }

    public void Wheel(int delta, Point p, bool zoom)
    {
        if (Session is not { } s) return;
        if (zoom)
        {
            var at = _board.ToSlide(p);
            if (_board.Stage?.Slide.Size is { } size) s.ZoomBy(Math.Pow(1.25, delta / 120.0), new Point(at.X / size.Width, at.Y / size.Height));
            return;
        }
        // fine wheels and touch pads send many small turns
        _wheel += delta;
        if (Math.Abs(_wheel) < 120) return;
        if (_wheel < 0) s.Forward();
        else s.Backward();
        _wheel = 0;
    }

    // ───────────── clicking ─────────────

    /// <summary>What a click at a point of the slide would do besides going on.</summary>
    public (IShapePiece? Piece, ShowLink Link) LinkAt(Point at)
    {
        if (Session is not { } s || s.Curtain != ShowCurtain.None || s.Run.IsOver || _board.Stage is not { } stage) return default;
        ShowLink found = default;
        var piece = stage.Find(at, (p, own) =>
        {
            found = Of(p, own);
            return found.Kind != LinkKind.None;
        });
        return piece is null ? default : (piece, found);

        ShowLink Of(IShapePiece p, Point own)
        {
            if (s.Run.Run.HasTrigger(p.Shape.Id)) return new ShowLink(LinkKind.Trigger);
            var link = ShowLink.Of(_show.Package, s.Run.Slide.Part, ShowLink.OfText(p, own));
            if (link.Kind == LinkKind.None) link = ShowLink.Of(_show.Package, s.Run.Slide.Part, p.Shape.Click);
            return link.Kind == LinkKind.None && p.Shape is PictureShape { Media: not null } ? new ShowLink(LinkKind.Media) : link;
        }
    }

    public void Click(Point at)
    {
        if (Session is not { } s) return;
        var (piece, link) = LinkAt(at);
        if (piece is not null) _show.Follow(link, piece.Shape.Id);
        else s.Forward(byClick: true);
    }
}
