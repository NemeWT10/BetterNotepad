using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Icons;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View.Panels;

/// <summary>
/// All objects of the slide, the front one on top: select, show and hide, lock, rename with a double click, change the order by
/// dragging or with the arrows. Reaches what lies under other things.
/// </summary>
internal sealed class SelectionPane : SidePart
{
    private const double RowHeight = 32;

    private readonly SlidesView _view;
    private readonly StackPanel _rows = new() { Margin = new Thickness(8, 0, 8, 10) };
    private readonly ScrollViewer _scroll;
    private readonly DockPanel _tools = new() { Margin = new Thickness(12, 0, 12, 8), LastChildFill = false };
    private readonly Border _mark = new() { Height = 2, CornerRadius = new CornerRadius(1), HorizontalAlignment = HorizontalAlignment.Stretch, VerticalAlignment = VerticalAlignment.Top, Visibility = Visibility.Collapsed, IsHitTestVisible = false };
    private readonly HashSet<int> _closed = [];
    private readonly List<(Shape Shape, int Depth, FrameworkElement Row)> _items = [];
    private SlidePage? _page;
    private int? _renaming;
    private (int Shape, Point At, bool Moves)? _drag;
    private int _target;

    public SelectionPane(SlidesView view)
    {
        _view = view;
        RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        RowDefinitions.Add(new RowDefinition());
        // four small buttons: with words the last ones would be cut off in a narrow panel
        var show = Look.Tool("show", view.Labels["selection.showAll"], () => ShowAll(true), 28);
        var hide = Look.Tool("hide", view.Labels["selection.hideAll"], () => ShowAll(false), 28);
        _tools.Children.Add(show);
        _tools.Children.Add(hide);
        foreach (var (icon, name, front) in new[] { ("back", "selection.back", false), ("front", "selection.front", true) })
        {
            var b = Look.Tool(icon, view.Labels[name], () => view.RunCommand(front ? "slides.object.front" : "slides.object.back"), 28);
            DockPanel.SetDock(b, Dock.Right);
            _tools.Children.Add(b);
        }
        Children.Add(_tools);
        _mark.SetResourceReference(Border.BackgroundProperty, "Brush.Accent");
        var stack = new Grid();
        stack.Children.Add(_rows);
        stack.Children.Add(_mark);
        _scroll = new ScrollViewer { Content = stack, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Focusable = false };
        SetRow(_scroll, 1);
        Children.Add(_scroll);
        _rows.Background = Brushes.Transparent;
        _rows.MouseMove += OnMove;
        _rows.MouseLeftButtonUp += OnUp;
        _rows.LostMouseCapture += (_, _) => EndDrag();
    }

    public override string Title => _view.Labels["selection.title"];

    public override bool ScrollsItself => true;

    internal IReadOnlyList<(Shape Shape, int Depth, FrameworkElement Row)> Items => _items;

    public override void Refresh()
    {
        _tools.IsEnabled = _view.IsEditable;
        if (ReferenceEquals(_page, _view.Front) && _items.Count > 0)
        {
            Mark();
            Reveal();
            return;
        }
        _page = _view.Front;
        Rebuild();
        Reveal();
    }

    private int _shown;

    /// <summary>The row of the object that was selected on the slide comes into sight.</summary>
    private void Reveal()
    {
        var id = _view.SelectedIds.FirstOrDefault();
        if (id == _shown) return;
        _shown = id;
        if (_items.FirstOrDefault(i => i.Shape.Id == id).Row is { } row) Dispatcher.BeginInvoke(() => row.BringIntoView(), System.Windows.Threading.DispatcherPriority.Loaded);
    }

    private void Rebuild()
    {
        _rows.Children.Clear();
        _items.Clear();
        if (_page is null || _page.Shapes.IsEmpty)
        {
            var none = Look.Text(_view.Labels["selection.none"], Txt.Label, "Brush.TextDim");
            none.Margin = new Thickness(8, 10, 8, 0);
            none.TextWrapping = TextWrapping.Wrap;
            _rows.Children.Add(none);
            return;
        }
        Level(_page.Shapes, 0);
        Mark();

        void Level(IReadOnlyList<Shape> shapes, int depth)
        {
            for (var i = shapes.Count - 1; i >= 0; i--)
            {
                var row = Row(shapes[i], depth);
                _items.Add((shapes[i], depth, row));
                _rows.Children.Add(row);
                if (shapes[i] is GroupShape g && !_closed.Contains(g.Id)) Level(g.Children, depth + 1);
            }
        }
    }

    private Border Row(Shape s, int depth)
    {
        var line = new DockPanel { Margin = new Thickness(depth * 16, 0, 0, 0) };
        if (_view.IsEditable)
        {
            var locked = s.Locks.HasFlag(ShapeLocks.Move);
            Right(Look.Tool("lock", _view.Labels[locked ? "selection.unlock" : "selection.lock"], () => OnOne(s.Id, () => _view.Editor.SetLocked(!locked)), 26), locked);
            Right(Look.Tool(s.Hidden ? "hide" : "show", _view.Labels[s.Hidden ? "selection.show" : "selection.hide"], () => _view.Edit(() => _view.Editor.SetHidden(s.Id, !s.Hidden)), 26), s.Hidden);
        }
        if (s is GroupShape)
        {
            var closed = _closed.Contains(s.Id);
            var fold = Look.Tool(closed ? "detail.show" : "detail.hide", _view.Labels[closed ? "selection.open" : "selection.close"], () =>
            {
                if (!_closed.Remove(s.Id)) _closed.Add(s.Id);
                Rebuild();
            }, 22);
            DockPanel.SetDock(fold, Dock.Left);
            line.Children.Add(fold);
        }
        if (_renaming == s.Id)
        {
            var box = Look.Field(s.Name);
            box.MinHeight = 26;
            box.Padding = new Thickness(5, 2, 5, 2);
            void Done(bool keep)
            {
                if (_renaming != s.Id) return;
                _renaming = null;
                if (keep && box.Text.Trim() is { Length: > 0 } name && name != s.Name) _view.Edit(() => _view.Editor.SetName(s.Id, name));
                if (ReferenceEquals(_page, _view.Front)) Rebuild();
            }
            box.LostKeyboardFocus += (_, _) => Done(true);
            box.PreviewKeyDown += (_, e) =>
            {
                if (e.Key is not (Key.Enter or Key.Escape)) return;
                e.Handled = true;
                Done(e.Key == Key.Enter);
            };
            box.Loaded += (_, _) =>
            {
                box.Focus();
                box.SelectAll();
            };
            line.Children.Add(box);
        }
        else
        {
            var name = Look.Text(s.Name.Length > 0 ? s.Name : _view.Labels["selection.noname"], Txt.Label, s.Hidden ? "Brush.TextFaint" : "Brush.Text");
            name.TextTrimming = TextTrimming.CharacterEllipsis;
            name.Margin = new Thickness(6, 0, 4, 0);
            line.Children.Add(name);
        }
        var row = new Border { Child = line, Height = RowHeight, CornerRadius = new CornerRadius(7), Padding = new Thickness(4, 0, 2, 0), Background = Brushes.Transparent, Tag = s.Id };
        AutomationProperties.SetName(row, s.Name);
        row.MouseLeftButtonDown += (_, e) => OnDown(s, e);
        row.MouseRightButtonUp += (_, e) =>
        {
            e.Handled = true;
            if (!_view.SelectedIds.Contains(s.Id)) _view.Choose(s.Id, false);
            _view.OpenTextMenu(row, e.GetPosition(row));
        };
        row.MouseEnter += (_, _) => Paint(row, s.Id, true);
        row.MouseLeave += (_, _) => Paint(row, s.Id, false);
        return row;

        void Right(ToolButton b, bool strong)
        {
            b.Opacity = strong ? 1 : 0.45;
            DockPanel.SetDock(b, Dock.Right);
            line.Children.Add(b);
        }
    }

    /// <summary>An operation that works on the selection, for one object only.</summary>
    private void OnOne(int shape, Action run) => _view.Edit(() =>
    {
        _view.Editor.SelectShapes([shape]);
        run();
    });

    private void Mark()
    {
        foreach (var (s, _, row) in _items) Paint((Border)row, s.Id, row.IsMouseOver);
    }

    private void Paint(Border row, int id, bool over)
    {
        if (_view.SelectedIds.Contains(id)) row.SetResourceReference(Border.BackgroundProperty, "Brush.AccentSoft");
        else if (over) row.SetResourceReference(Border.BackgroundProperty, "Brush.PanelHover");
        else row.Background = Brushes.Transparent;
    }

    private void ShowAll(bool shown) => _view.Edit(() => _view.Editor.Group(Editing.SlideEditKind.Arrange, () =>
    {
        foreach (var s in _view.Front?.Shapes ?? [])
            if (s.Hidden == shown) _view.Editor.SetHidden(s.Id, !shown);
    }));

    // ───────────── choosing and dragging ─────────────

    private void OnDown(Shape s, MouseButtonEventArgs e)
    {
        e.Handled = true;
        if (e.ClickCount == 2 && _view.IsEditable)
        {
            StartRename(s.Id);
            return;
        }
        var add = (Keyboard.Modifiers & (ModifierKeys.Control | ModifierKeys.Shift)) != 0;
        _view.Choose(s.Id, add);
        if (!_view.IsEditable || add) return;
        _drag = (s.Id, e.GetPosition(_rows), false);
        _rows.CaptureMouse();
    }

    internal void StartRename(int shape)
    {
        _renaming = shape;
        Rebuild();
    }

    private void OnMove(object sender, MouseEventArgs e)
    {
        if (_drag is not { } d) return;
        var p = e.GetPosition(_rows);
        if (!d.Moves && Math.Abs(p.Y - d.At.Y) < 5) return;
        _drag = d with { Moves = true };
        MarkTarget(d.Shape, p.Y);
    }

    /// <summary>Only between its neighbors: an object keeps its group.</summary>
    internal void MarkTarget(int shape, double y)
    {
        var siblings = Siblings(shape);
        // from top (front) to bottom (back): the line in front of the first row whose middle is below the pointer
        _target = siblings.Count;
        for (var i = siblings.Count - 1; i >= 0; i--)
            if (y < Top(siblings[i]) + RowHeight / 2) _target = i;
        var at = _target < siblings.Count ? Top(siblings[_target]) : Top(siblings[^1]) + RowHeight;
        _mark.Margin = new Thickness(12 + 16 * _items.First(x => x.Shape.Id == shape).Depth, Math.Max(0, at - 1), 12, 0);
        _mark.Visibility = Visibility.Visible;

        double Top(int id) => _items.FindIndex(x => x.Shape.Id == id) * RowHeight;
    }

    private List<int> Siblings(int shape)
    {
        if (_page is null) return [];
        var all = _page.Shapes.Any(s => s.Id == shape) ? _page.Shapes : _page.AllShapes().OfType<GroupShape>().First(g => g.Children.Any(c => c.Id == shape)).Children;
        return [.. all.Reverse().Select(static s => s.Id)];
    }

    private void OnUp(object sender, MouseButtonEventArgs e)
    {
        if (_drag is { Moves: true } d) Drop(d.Shape);
        _rows.ReleaseMouseCapture();
    }

    internal void Drop(int shape)
    {
        var siblings = Siblings(shape);
        var from = siblings.IndexOf(shape);
        var to = _target > from ? _target - 1 : _target;
        if (to != from) _view.Edit(() => _view.Editor.OrderShape(shape, siblings.Count - 1 - to));
    }

    private void EndDrag()
    {
        _drag = null;
        _mark.Visibility = Visibility.Collapsed;
    }
}
