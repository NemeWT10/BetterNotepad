using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Threading;
using BetterNotepad.Sheet.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Sheet.Wpf.Geometry;
using BetterNotepad.Sheet.Wpf.Selecting;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf;

using Track = BetterNotepad.Sheet.Wpf.Geometry.Track; // WPF has a control of this name

/// <summary>The mouse on the sheet: selecting, sizing rows and columns, the fill handle, dragging cells and drawings, outline and filter buttons.</summary>
public sealed partial class WorkbookView
{
    private enum Drag { None, Cells, Rows, Columns, ColumnSize, RowSize, Fill, Move, Point, Object, Text, SplitX, SplitY, Overlay, PivotItem, Slicer }

    private Drag _drag;
    private Point _dragFrom, _dragAt;
    private int _dragIndex;
    private double _dragSize;
    private CellRef _dragCell;
    private CellRange _dragRange;
    private ObjectGrip _grip;
    private ObjectFrame _objectFrame;
    private bool _dragMoved;
    private DispatcherTimer? _edgeTimer;
    private Popup? _sizeTip;
    private TextBlock? _sizeText;

    private void SetUpMouse()
    {
        _surface.MouseLeftButtonDown += OnDown;
        _surface.MouseRightButtonDown += OnRightDown;
        _surface.MouseMove += OnMove;
        _surface.MouseLeftButtonUp += OnUp;
        _surface.MouseRightButtonUp += (s, e) =>
        {
            if (_drag == Drag.Overlay) OnUp(s, e);
        };
        _surface.MouseLeave += (_, _) =>
        {
            if (_drag == Drag.None) _surface.HoverHeading = (-1, -1);
            if (_drag != Drag.Overlay) _surface.Overlay?.Leave();
            QueueHover(null);
        };
        _surface.LostMouseCapture += (_, _) => EndDrag(commit: false);
        _surface.MouseWheel += OnWheel;
        _overlay.MouseWheel += OnWheel;
        _surface.ContextMenu = new ContextMenu();
        _surface.ContextMenuOpening += OnContextMenu;
    }

    /// <summary>Shift, Ctrl, Alt at this moment (tests press their own).</summary>
    private Func<ModifierKeys> _modifiers = static () => Keyboard.Modifiers;

    private void OnDown(object sender, MouseButtonEventArgs e)
    {
        if (_state is null || _book is null) return;
        e.Handled = true;
        if (_surface.Overlay is not null) PressOverlay(e.GetPosition(_surface), MouseButton.Left);
        else Press(e.GetPosition(_surface), e.ClickCount);
    }

    private void PressOverlay(Point at, MouseButton button)
    {
        StopScrolling();
        if (!IsKeyboardFocused) Focus();
        _dragFrom = _dragAt = _surface.ToPixels(at);
        if (_surface.Overlay!.Down(_surface.PointAt(_dragAt), button, _modifiers())) Begin(Drag.Overlay);
    }

    /// <summary>The left button goes down at a point of the surface (DIPs).</summary>
    private void Press(Point at, int clicks)
    {
        var s = _state!;
        StopScrolling();
        CloseHover();
        var p = _surface.ToPixels(at);
        var mods = _modifiers();
        bool shift = mods.HasFlag(ModifierKeys.Shift), ctrl = mods.HasFlag(ModifierKeys.Control);
        var hit = _surface.Layout.Hit(p.X, p.Y, 4 * _surface.PixelsPerDip);
        _dragFrom = _dragAt = p;
        _dragMoved = false;

        if (_text is not null)
        {
            if (hit.Zone == Zone.Cell && PressInText(p, clicks, shift))
            {
                Begin(Drag.Text);
                return;
            }
            LeaveText(); // at the edge of the box: the box is selected again
        }
        if (s.Content.IsChart)
        {
            if (IsEditing) CommitEdit();
            Focus();
            return;
        }

        if (_goal is { TakesCells: true } && hit.Zone == Zone.Cell && !IsEditing)
        {
            TakeGoalCell(new CellRef(hit.Row, hit.Column));
            return;
        }
        // a formula takes what is clicked as a reference
        if (IsEditing && hit.Zone is Zone.Cell or Zone.ColumnHeading or Zone.RowHeading && PointAt(hit, shift, ctrl))
        {
            Begin(Drag.Point);
            return;
        }
        if (IsEditing && !CommitEdit()) return;
        if (!IsKeyboardFocused) Focus();

        if (hit.Zone == Zone.Cell)
        {
            var (item, grip) = _surface.ObjectAt(p);
            if (_surface.Crop is not null)
            {
                if (item is null)
                {
                    EndCrop(apply: true); // a click beside the picture: done
                    return;
                }
                _grip = grip;
                _cropFrom = _surface.Crop.Cut;
                Begin(Drag.Object);
                return;
            }
            if (item is not null)
            {
                SelectObject(item);
                if (grip == ObjectGrip.Body && (PressSlicer(item, p, shift, ctrl) || PressChartButton(item, p))) return;
                if (grip == ObjectGrip.Body && !shift && !ctrl && BeginTextAt(item, p, clicks))
                {
                    Begin(Drag.Text);
                    return;
                }
                if (clicks == 2 && HoldsText(item)) return;
                if (clicks == 2 && !Pivoting.SlicerArt.Is(item))
                {
                    RequestDialog(item.Kind == DrawingKind.Chart ? "editChart" : "editObject");
                    return;
                }
                _grip = grip;
                _objectFrame = _surface.FrameOf(item);
                if (!_readOnly) Begin(Drag.Object);
                return;
            }
        }
        _surface.SelectedObject = null;
        switch (hit.Zone)
        {
            case Zone.Corner: s.Selection.SelectAll(); return;
            case Zone.ColumnOutline or Zone.RowOutline: ClickOutline(at); return;
            case Zone.SplitX or Zone.SplitBoth: Begin(Drag.SplitX); return;
            case Zone.SplitY: Begin(Drag.SplitY); return;
            case Zone.ColumnEdge when !_readOnly:
                if (clicks == 2)
                {
                    FitColumn(hit.Column);
                    return;
                }
                _dragIndex = hit.Column;
                _dragSize = s.Content.Columns.BaseSize(hit.Column);
                Begin(Drag.ColumnSize);
                ShowSizeTip();
                return;
            case Zone.RowEdge when !_readOnly:
                if (clicks == 2)
                {
                    FitRow(hit.Row);
                    return;
                }
                _dragIndex = hit.Row;
                _dragSize = s.Content.Rows.BaseSize(hit.Row);
                Begin(Drag.RowSize);
                ShowSizeTip();
                return;
            case Zone.ColumnHeading or Zone.ColumnEdge:
                SelectLine(new CellRange(0, hit.Column, CellRef.MaxRows - 1, hit.Column), new CellRef(_surface.Layout.MainRows.FirstVisible, hit.Column), shift, ctrl, columns: true);
                Begin(Drag.Columns);
                return;
            case Zone.RowHeading or Zone.RowEdge:
                SelectLine(new CellRange(hit.Row, 0, hit.Row, CellRef.MaxColumns - 1), new CellRef(hit.Row, _surface.Layout.MainColumns.FirstVisible), shift, ctrl, columns: false);
                Begin(Drag.Rows);
                return;
            case Zone.Cell: break;
            default: return;
        }

        var cell = new CellRef(hit.Row, hit.Column);
        if (!_readOnly && _surface.HandleRect is { IsEmpty: false } h && Rect.Inflate(h, 2, 2).Contains(p))
        {
            if (clicks == 2)
            {
                FillDownToNeighbours();
                return;
            }
            _dragRange = s.Selection.Current;
            Begin(Drag.Fill);
            return;
        }
        if (FilterButtonAt(cell, p) is { } button)
        {
            OpenFilter(button.Sheet, button.Table, button.Column, button.Place);
            return;
        }
        if (s.Content.Sheet.Pivots.Count > 0 && _picking is null && PressPivot(cell, p, clicks, shift || ctrl)) return;
        if (clicks == 2 && !shift && !ctrl)
        {
            if (_surface.IsOnFrame(p))
            {
                JumpAlong(p);
                return;
            }
            BeginEdit(null, inBar: false);
            return;
        }
        if (!_readOnly && !shift && _surface.IsOnFrame(p))
        {
            _dragRange = s.Selection.Current;
            _dragCell = Clamp(cell, _dragRange);
            if (BeginPivotDrag()) return;
            Begin(Drag.Move);
            return;
        }
        if (ctrl && !shift && LinkAt(cell) is { } link && !s.Selection.Contains(cell.Row, cell.Column))
        {
            FollowLink(link);
            return;
        }
        if (_painter is not null)
        {
            _dragCell = cell;
            s.Selection.Select(cell);
            Begin(Drag.Cells);
            return;
        }
        if (shift) s.Selection.ExtendTo(cell);
        else if (ctrl) s.Selection.Add(new CellRange(cell), toggle: true);
        else s.Selection.Select(cell);
        _dragCell = cell;
        Begin(Drag.Cells);
    }

    private static CellRef Clamp(CellRef c, CellRange r) => new(Math.Clamp(c.Row, r.Top, r.Bottom), Math.Clamp(c.Column, r.Left, r.Right));

    private void SelectLine(CellRange line, CellRef active, bool shift, bool ctrl, bool columns)
    {
        var s = Selection!;
        _dragCell = columns ? new CellRef(0, line.Left) : new CellRef(line.Top, 0);
        if (shift) s.ExtendTo(columns ? active with { Row = CellRef.MaxRows - 1 } : active with { Column = CellRef.MaxColumns - 1 }, wholeRows: !columns, wholeColumns: columns);
        else if (ctrl) s.Add(line, toggle: true);
        else s.Select(line, columns ? active with { Row = Math.Max(0, _surface.Layout.RowTracks[0].FirstVisible) }
            : active with { Column = Math.Max(0, _surface.Layout.ColumnTracks[0].FirstVisible) });
    }

    private void Begin(Drag what)
    {
        _drag = what;
        _surface.CaptureMouse();
    }

    private void OnMove(object sender, MouseEventArgs e)
    {
        if (_state is null) return;
        if (_surface.Overlay is { } over && _drag == Drag.None)
        {
            var p = _surface.PointAt(_surface.ToPixels(e.GetPosition(_surface)));
            over.Move(p);
            _surface.Cursor = over.CursorAt(p) ?? Cursors.Arrow;
        }
        else if (_drag == Drag.Overlay) DragOn(e.GetPosition(_surface));
        else if (_drag == Drag.None) Hover(_surface.ToPixels(e.GetPosition(_surface)));
        else if (e.LeftButton == MouseButtonState.Pressed) DragOn(e.GetPosition(_surface));
    }

    /// <summary>The mouse moved to a point with the button held.</summary>
    private void DragOn(Point at)
    {
        var p = _surface.ToPixels(at);
        if (_drag != Drag.Overlay && !_dragMoved && (p - _dragFrom).Length < 3 * _surface.PixelsPerDip) return;
        _dragMoved = true;
        _dragAt = p;
        DragTo(p);
        // held outside the cells the sheet goes on scrolling
        var l = _surface.Layout;
        var outside = _drag is Drag.Cells or Drag.Rows or Drag.Columns or Drag.Fill or Drag.Move or Drag.Point or Drag.Overlay
            && (p.X < l.HeadingWidth || p.Y < l.HeadingHeight || p.X >= l.Width || p.Y >= l.Height);
        if (!outside)
        {
            _edgeTimer?.Stop();
            return;
        }
        if (_edgeTimer is null)
        {
            _edgeTimer = new DispatcherTimer(DispatcherPriority.Input) { Interval = TimeSpan.FromMilliseconds(30) };
            _edgeTimer.Tick += (_, _) => ScrollAtEdge();
        }
        _edgeTimer.Start();
    }

    private void ScrollAtEdge()
    {
        if (_drag == Drag.None || _state is null)
        {
            _edgeTimer?.Stop();
            return;
        }
        var l = _surface.Layout;
        Track r = l.MainRows, c = l.MainColumns;
        // the farther out, the faster
        double Speed(double over) => Math.Sign(over) * Math.Min(60, 4 + Math.Abs(over) * 0.25) * _surface.PixelsPerDip;
        var moved = false;
        if (_drag != Drag.Columns)
        {
            if (_dragAt.Y < l.HeadingHeight) moved |= r.ScrollTo(r.Scroll + (long)Speed(_dragAt.Y - l.HeadingHeight));
            else if (_dragAt.Y >= l.Height) moved |= r.ScrollTo(r.Scroll + (long)Speed(_dragAt.Y - l.Height + 1));
        }
        if (_drag != Drag.Rows)
        {
            if (_dragAt.X < l.HeadingWidth) moved |= c.ScrollTo(c.Scroll + (long)Speed(_dragAt.X - l.HeadingWidth));
            else if (_dragAt.X >= l.Width) moved |= c.ScrollTo(c.Scroll + (long)Speed(_dragAt.X - l.Width + 1));
        }
        if (!moved) return;
        _surface.ScrollMoved();
        DragTo(_dragAt);
    }

    /// <summary>The cell under a point, or the nearest one inside the view.</summary>
    private CellRef CellNear(Point p)
    {
        var l = _surface.Layout;
        double x = Math.Clamp(p.X, l.HeadingWidth, Math.Max(l.HeadingWidth, l.Width - 1)), y = Math.Clamp(p.Y, l.HeadingHeight, Math.Max(l.HeadingHeight, l.Height - 1));
        return new CellRef(l.RowTrackAt(y).IndexAt(y), l.ColumnTrackAt(x).IndexAt(x));
    }

    private void DragTo(Point p)
    {
        var s = _state!;
        var cell = CellNear(p);
        switch (_drag)
        {
            case Drag.Cells: s.Selection.ExtendTo(cell); break;
            case Drag.Columns: s.Selection.ExtendTo(new CellRef(CellRef.MaxRows - 1, cell.Column), wholeColumns: true); break;
            case Drag.Rows: s.Selection.ExtendTo(new CellRef(cell.Row, CellRef.MaxColumns - 1), wholeRows: true); break;
            case Drag.Point: ExtendPoint(cell); break;
            case Drag.Overlay: _surface.Overlay?.Move(_surface.PointAt(p)); break;
            case Drag.ColumnSize or Drag.RowSize: ResizeTo(p); break;
            case Drag.Fill: _surface.FillTo = FillTarget(_dragRange, cell); break;
            case Drag.Move:
                int dr = cell.Row - _dragCell.Row, dc = cell.Column - _dragCell.Column;
                var r = _dragRange;
                dr = Math.Clamp(dr, -r.Top, CellRef.MaxRows - 1 - r.Bottom);
                dc = Math.Clamp(dc, -r.Left, CellRef.MaxColumns - 1 - r.Right);
                _surface.DropAt = new CellRange(r.Top + dr, r.Left + dc, r.Bottom + dr, r.Right + dc);
                _surface.Cursor = _modifiers().HasFlag(ModifierKeys.Control) ? Cursors.Cross : Cursors.SizeAll;
                break;
            case Drag.Object when _surface.Crop is { } crop:
                crop.Cut = CropTo(crop, p);
                _surface.InvalidateOver();
                break;
            case Drag.Object when _surface.SelectedObject is { } fixedOne && ObjectsAreFixed && fixedOne.Locked:
                if (!_dragMoved) break; // only selected so far
                EndDrag(commit: false);
                Refuses(fixedOne);
                break;
            case Drag.PivotItem: DragPivotItem(p, cell); break;
            case Drag.Slicer: DragSlicer(p); break;
            case Drag.Object: _surface.ObjectPreview = ObjectPlace(p); break;
            case Drag.Text: SelectTextTo(p); break;
        }
    }

    private void OnUp(object sender, MouseButtonEventArgs e)
    {
        if (_drag == Drag.Overlay) _dragAt = _surface.ToPixels(e.GetPosition(_surface));
        EndDrag(commit: true);
    }

    private void EndDrag(bool commit)
    {
        if (_drag == Drag.None) return;
        var what = _drag;
        _drag = Drag.None;
        _edgeTimer?.Stop();
        var (fill, drop, place) = (_surface.FillTo, _surface.DropAt, _surface.ObjectPreview);
        _surface.FillTo = null;
        _surface.DropAt = null;
        _surface.ObjectPreview = null;
        if (_sizeTip is not null) _sizeTip.IsOpen = false;
        if (_surface.IsMouseCaptured) _surface.ReleaseMouseCapture();
        if (what == Drag.Overlay)
        {
            if (commit) _surface.Overlay?.Up(_surface.PointAt(_dragAt));
            else _surface.Overlay?.Cancel();
            return;
        }
        if (_state is not { } s) return;
        if (what == Drag.Slicer)
        {
            EndSlicerDrag(commit);
            return;
        }
        if (what == Drag.PivotItem)
        {
            EndPivotDrag(commit);
            return;
        }
        if (!commit)
        {
            if (what is Drag.ColumnSize or Drag.RowSize) _surface.PreviewSize(what == Drag.ColumnSize, -1, 0);
            if (what == Drag.Object && _surface.Crop is { } crop) crop.Cut = _cropFrom;
            return;
        }
        var sheet = s.Content.Sheet;
        switch (what)
        {
            case Drag.ColumnSize or Drag.RowSize when _dragMoved: FinishResize(what == Drag.ColumnSize); break;
            case Drag.Fill when fill is { } to && to != _dragRange: FillRange(_dragRange, to, _modifiers().HasFlag(ModifierKeys.Control)); break;
            case Drag.Move when _dragMoved && drop is { } at && at != _dragRange: _ = DropCells(sheet, _dragRange, at, _modifiers().HasFlag(ModifierKeys.Control)); break;
            case Drag.Move when !_dragMoved: s.Selection.Select(_dragCell); break;
            case Drag.Object when place is { } r && _surface.SelectedObject is { } item: MoveObject(item, r); break;
            case Drag.Cells or Drag.Rows or Drag.Columns when _painter is not null: PaintFormat(); break;
            case Drag.Point: FocusEditor(); break;
            case Drag.SplitX or Drag.SplitY when _dragMoved: MoveSplit(what == Drag.SplitX); break;
        }
    }

    // ───────────── hovering ─────────────

    private void Hover(Point p)
    {
        if (_state!.Content.IsChart)
        {
            _surface.Cursor = Cursors.Arrow;
            return;
        }
        var l = _surface.Layout;
        var hit = l.Hit(p.X, p.Y, 4 * _surface.PixelsPerDip);
        _surface.HoverHeading = hit.Zone switch
        {
            Zone.ColumnHeading => (-1, hit.Column),
            Zone.RowHeading => (hit.Row, -1),
            Zone.Corner => (-2, -2),
            _ => (-1, -1),
        };
        Cursor cursor = hit.Zone switch
        {
            Zone.ColumnEdge or Zone.SplitX => _readOnly && hit.Zone == Zone.ColumnEdge ? Cursors.Arrow : Cursors.SizeWE,
            Zone.RowEdge or Zone.SplitY => _readOnly && hit.Zone == Zone.RowEdge ? Cursors.Arrow : Cursors.SizeNS,
            Zone.SplitBoth => Cursors.SizeAll,
            _ => Cursors.Arrow,
        };
        CellRef? cell = null;
        if (hit.Zone == Zone.Cell)
        {
            cell = new CellRef(hit.Row, hit.Column);
            var (item, grip) = _surface.ObjectAt(p);
            var inSlicer = _slicers.Count > 0 ? HoverSlicer(grip == ObjectGrip.Body ? item : null, p) : null;
            if (item is not null)
            {
                cell = null;
                cursor = inSlicer ?? grip switch
                {
                    ObjectGrip.Rotate => Cursors.Hand,
                    ObjectGrip.Body when TextUnder(item, p) => Cursors.IBeam,
                    not ObjectGrip.Body when _surface.Seen(_surface.FrameOf(item)).Angle is var turned && turned != 0 => CursorOf(grip, turned),
                    ObjectGrip.TopLeft or ObjectGrip.BottomRight => _surface.Mirrored ? Cursors.SizeNESW : Cursors.SizeNWSE, ObjectGrip.TopRight or ObjectGrip.BottomLeft => _surface.Mirrored
                        ? Cursors.SizeNWSE : Cursors.SizeNESW,
                    ObjectGrip.Left or ObjectGrip.Right => Cursors.SizeWE, ObjectGrip.Top or ObjectGrip.Bottom => Cursors.SizeNS, _ => Cursors.SizeAll,
                };
            }
            else if (!_readOnly && _surface.HandleRect is { IsEmpty: false } h && Rect.Inflate(h, 2, 2).Contains(p)) cursor = Cursors.Cross;
            else if (FilterButtonAt(cell.Value, p) is not null || PivotButtonAt(cell.Value, p) != PivotButton.None) cursor = Cursors.Hand;
            else if (!_readOnly && !IsEditing && _surface.IsOnFrame(p)) cursor = Cursors.SizeAll;
            else if (_modifiers().HasFlag(ModifierKeys.Control) && LinkAt(cell.Value) is not null) cursor = Cursors.Hand;
            else if (_painter is not null) cursor = Cursors.Pen;
        }
        if (_surface.Cursor != cursor) _surface.Cursor = cursor;
        QueueHover(cell);
    }

    // ───────────── sizes ─────────────

    private void ShowSizeTip()
    {
        if (_sizeTip is null)
        {
            _sizeText = Kit.Label("");
            _sizeTip = Kit.Popup(new Border { Padding = new Thickness(6, 2, 6, 2), Child = _sizeText }, _surface, staysOpen: true);
            _sizeTip.IsHitTestVisible = false;
        }
        TellSize(_dragSize);
        var at = _surface.ToDips(new Rect(_dragFrom, new Size(0, 0)));
        _sizeTip.Placement = PlacementMode.Relative;
        _sizeTip.HorizontalOffset = at.X + 4;
        _sizeTip.VerticalOffset = _drag == Drag.ColumnSize ? 26 : at.Y + 6;
        _sizeTip.IsOpen = true;
    }

    private void TellSize(double px)
    {
        var column = _drag == Drag.ColumnSize;
        var digit = _book!.DigitWidth;
        var shown = column ? ColumnWidths.ToCharacters((int)px, digit) : px * 72 / 96;
        _sizeText!.Text = _l.Format(column ? "tip.width" : "tip.height", shown.ToString("0.00", _l.Culture), (int)px);
    }

    private void ResizeTo(Point p)
    {
        var column = _drag == Drag.ColumnSize;
        var by = (column ? p.X - _dragFrom.X : p.Y - _dragFrom.Y) / _surface.Scale;
        var size = Math.Round(Math.Clamp(_dragSize + by, 0, column ? 255 * _book!.DigitWidth + 5 : 546));
        _surface.PreviewSize(column, _dragIndex, size);
        TellSize(size);
        PlaceEditor();
    }

    private void FinishResize(bool column)
    {
        var size = _surface.PreviewedSize;
        _surface.PreviewSize(column, -1, 0);
        var s = _state!.Selection;
        var sheet = Sheet!;
        // all selected columns get the size when the one dragged is among them
        List<(int First, int Last)> lines = [];
        foreach (var r in s.Ranges)
            if (column ? SelectionModel.IsWholeColumns(r) : SelectionModel.IsWholeRows(r)) lines.Add(column ? (r.Left, r.Right) : (r.Top, r.Bottom));
        if (!lines.Exists(x => _dragIndex >= x.First && _dragIndex <= x.Last)) lines = [(_dragIndex, _dragIndex)];
        Try(() =>
        {
            using var _ = _book!.Editor.Group(column ? "Edit.ColumnWidth" : "Edit.RowHeight");
            foreach (var (first, last) in lines)
                if (column) _book.Editor.SetColumnPixels(sheet, first, last, (int)size);
                else _book.Editor.SetRowHeight(sheet, first, last, size * 72 / 96);
        });
    }

    private void FitColumn(int column)
    {
        var r = Selection!.Ranges.Where(x => SelectionModel.IsWholeColumns(x) && column >= x.Left && column <= x.Right).Select(x => (x.Left, x.Right)).FirstOrDefault((column, column));
        Try(() => _book!.Editor.FitColumns(Sheet!, r.Item1, r.Item2));
    }

    private void FitRow(int row)
    {
        var r = Selection!.Ranges.Where(x => SelectionModel.IsWholeRows(x) && row >= x.Top && row <= x.Bottom).Select(x => (x.Top, x.Bottom)).FirstOrDefault((row, row));
        Try(() => _book!.Editor.FitRows(Sheet!, r.Item1, r.Item2));
    }

    /// <summary>A double click on the edge of the selection jumps to the end of the data on that side.</summary>
    private void JumpAlong(Point p)
    {
        var r = _surface.CellRect(Selection!.Current);
        double left = Math.Abs(p.X - r.Left), right = Math.Abs(p.X - r.Right), top = Math.Abs(p.Y - r.Top), bottom = Math.Abs(p.Y - r.Bottom),
            least = Math.Min(Math.Min(left, right), Math.Min(top, bottom));
        Selection.Move(least == top ? -1 : least == bottom ? 1 : 0, least == top || least == bottom ? 0 : least == left ? -1 : 1, _modifiers().HasFlag(ModifierKeys.Shift), toEdge: true);
        Reveal(Selection.Active);
    }

    // ───────────── groups ─────────────

    private void ClickOutline(Point dips)
    {
        var p = new Point(dips.X * _surface.PixelsPerDip, dips.Y * _surface.PixelsPerDip);
        foreach (var b in _surface.OutlineButtons)
        {
            if (!Rect.Inflate(b.Area, 2, 2).Contains(p)) continue;
            var sheet = Sheet!;
            if (b.Index < 0) Try(() => ShowLevel(sheet, b.Rows, b.Level));
            else
            {
                var behind = b.Rows ? sheet.SummaryBelow : sheet.SummaryRight;
                int Level(int i) => i < 0 ? 0 : b.Rows ? sheet.RowOutline(i) : sheet.Column(i)?.Outline ?? 0;
                int first, last;
                if (behind) for (first = last = b.Index - 1; Level(first - 1) >= b.Level; first--) { }
                else for (first = last = b.Index + 1; Level(last + 1) >= b.Level; last++) { }
                Try(() =>
                {
                    if (b.Rows) _book!.Editor.SetRowsCollapsed(sheet, first, last, !b.Collapsed);
                    else _book!.Editor.SetColumnsCollapsed(sheet, first, last, !b.Collapsed);
                });
            }
            return;
        }
    }

    /// <summary>The buttons 1, 2, 3: groups down to that level are open, deeper ones closed.</summary>
    private void ShowLevel(Worksheet sheet, bool rows, int level)
    {
        using var _ = _book!.Editor.Group("Edit.Expand");
        List<(int First, int Last, bool Hide)> runs = [];
        void Add(int i, int depth)
        {
            if (depth == 0) return;
            var hide = depth >= level;
            if (runs.Count > 0 && runs[^1].Last == i - 1 && runs[^1].Hide == hide) runs[^1] = runs[^1] with { Last = i };
            else runs.Add((i, i, hide));
        }
        if (rows) for (var r = sheet.Store.NextRow(0); r >= 0; r = sheet.Store.NextRow(r + 1)) Add(r, sheet.RowOutline(r));
        else foreach (var c in sheet.Columns) for (var i = c.First; i <= c.Last; i++) Add(i, c.Outline);
        foreach (var (first, last, hide) in runs)
            if (rows) _book.Editor.SetRowsHidden(sheet, first, last, hide);
            else _book.Editor.SetColumnsHidden(sheet, first, last, hide);
    }

    // ───────────── drawings ─────────────

    private void SelectObject(SheetDrawing d)
    {
        _surface.SelectedObject = d;
        _bar.Show(d.Name, "");
        UpdateDropDown();
        UpdatePane();
        SelectionChanged?.Invoke();
    }

    private void DrawingsChanged()
    {
        // an edit made a new object of the same drawing: keep it selected
        if (_surface.SelectedObject is { } old) _surface.SelectedObject = ((IEnumerable<SheetDrawing>)Sheet!.Drawings).FirstOrDefault(d => d.Id == old.Id && d.Name == old.Name);
        _surface.InvalidateObjects();
    }
}
