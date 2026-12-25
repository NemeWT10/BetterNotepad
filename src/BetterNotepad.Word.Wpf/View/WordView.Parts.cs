using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.View.Objects;
using BetterNotepad.Word.Wpf.Layout;
using Grid = System.Windows.Controls.Grid;
using BetterNotepad.Word.Wpf.View.Parts;

namespace BetterNotepad.Word.Wpf.View;

// What stands around and over the pages: rulers, navigation pane, bars, dialogs, tips. Made when first needed.
public sealed partial class WordView
{
    private Ruler? _ruler, _sideRuler;
    private NavigationPane? _navigation;
    private ObjectBar? _bar;
    private Border? _pageTip;
    private TextBlock? _pageTipText;

    private void BuildParts() => ApplyParts();

    private void ApplyParts()
    {
        Toggle(ref _ruler, _options is { Ruler: true, Compact: false }, () =>
        {
            var r = new Ruler(false, Labels);
            r.Indented += (left, first, right) => RunParagraphs(p => p with
            {
                IndentStart = Twips(left), IndentFirst = Twips(first), IndentEnd = Twips(right), IndentStartChars = null, IndentFirstChars = null, IndentEndChars = null,
            });
            r.TabsChanged += tabs => RunParagraphs(p => p with { Tabs = tabs.Length == 0 ? null : new TabStops([.. tabs.Select(static t => new TabStop(Twips(t.Position), t.Kind, t.Leader))]) });
            r.Guide += x =>
            {
                _rulerGuide = x;
                Guides.Clear();
                if (x is { } v && _page < _host.Pages.Count)
                {
                    GuidePage = _page;
                    Guides.Add(new Guide(true, v, 0, _host.Pages[_page].Height));
                }
                _surface.RedrawTop();
            };
            r.DoubleClicked += () => RunCommand("word.paragraph.dialog");
            Put(r, 0, 2);
            return r;
        });
        Toggle(ref _sideRuler, _options is { Ruler: true, VerticalRuler: true, Compact: false }, () =>
        {
            var r = new Ruler(true, Labels);
            Put(r, 1, 1);
            return r;
        });
        Toggle(ref _navigation, _options is { Navigation: true, Compact: false }, () =>
        {
            var n = new NavigationPane(Labels, () => Change(_options with { Navigation = false }));
            n.Chosen += row =>
            {
                GoTo(row.Match is null ? new DocRange(row.Target.Start) : row.Target);
                if (row.Match is null) RevealTop(row.Target.Start);
                FocusDocument();
            };
            Put(n, 0, 0);
            SetRowSpan(n, 3);
            return n;
        });
        UpdateNavigation();
        PlaceParts();

        void Toggle<T>(ref T? part, bool on, Func<T> make) where T : FrameworkElement
        {
            if (on == part is not null) return;
            if (on) part = make();
            else
            {
                Children.Remove(part);
                part = null;
            }
        }

        static int Twips(double points) => (int)Math.Round(points * 20);
    }

    private double? _rulerGuide;

    private void RunParagraphs(Func<ParaProps, ParaProps> change)
    {
        if (Writable()) Edit(() => Editor.FormatParagraphs(change));
    }

    private void RevealTop(DocPosition at)
    {
        if (Layout?.CaretAt(at) is { } c && c.Page < _surface.Stack.Count) GlideOrJump(_surface.Stack[c.Page].Top + c.OnPage.Top * _surface.Scale - 34);
    }

    /// <summary>Everything that belongs to a place of the document follows it.</summary>
    private void PlaceParts()
    {
        PlaceRulers();
        PlaceBar();
        PlaceComments();
        UpdateBlankCards(rebuild: false);
        PlacePasteChip();
        PlaceForms();
        PlaceMath();
        if (_linkCard is not null) HideLinkCard();
    }

    // ───────────── rulers ─────────────

    private void PlaceRulers()
    {
        if (_ruler is null && _sideRuler is null || _preview is not null) return;
        if (_surface.Stack.Count == 0 || _host.Pages.Count == 0)
        {
            _ruler?.Show(null, 0, 1);
            _sideRuler?.Show(null, 0, 1);
            return;
        }
        var i = Math.Clamp(CurrentPage, 0, Math.Min(_surface.Stack.Count, _host.Pages.Count) - 1);
        var page = _host.Pages[i];
        var at = _surface.RectOf(i);
        _sideRuler?.Show(new RulerState(page.Height, page.Body.Top, page.Body.Bottom, 0, 0, 0, 0, 0, [], false), at.Y, _surface.Scale);
        if (_ruler is null) return;
        double start = page.Body.Left, end = page.Body.Right, from = start, to = end;
        ParaFormat? f = null;
        if (Layout is { } l && l.Document == Document && l.Find(Editor.Caret, _lineEnd, _page) is { Line.Paragraph.Map: null } line) // turned text does not lie along the ruler
        {
            f = line.Line.Paragraph.Format;
            from = line.Line.Paragraph.ColumnLeft;
            to = from + line.Line.Paragraph.ColumnWidth;
            at = _surface.RectOf(line.Page);
        }
        _ruler.Show(new RulerState(page.Width, start, end, from, to, f?.IndentStart ?? 0, f?.IndentFirst ?? 0, f?.IndentEnd ?? 0, f?.Props.Tabs?.Items.Where(static t => t.Kind != "clear").Select(static t => new RulerTab(t.Position / 20.0, t.Kind, t.Leader)).ToArray() ?? [], CanEdit && f is not null), at.X, _surface.Scale);
    }

    // ───────────── the bar of a picture ─────────────

    private void UpdateObjectParts()
    {
        _surface.RedrawTop();
        var o = SelectedObject;
        var kind = o is { Object: DrawingObject } x ? ObjectKinds.Of(x.Object) : (ObjectKind?)null;
        if (kind is null || !CanEdit || _drag is not null || _crop is not null || _options.Compact)
        {
            if (_bar is null) return;
            _overlay.Children.Remove(_bar);
            _bar = null;
            return;
        }
        if (_bar is null || _bar.Kind != kind)
        {
            if (_bar is not null) _overlay.Children.Remove(_bar);
            _bar = new ObjectBar(kind.Value, Labels, PlaceObject, id => RunCommand(id), OpenSizeMenu, OpenObjectMenu);
            _overlay.Children.Add(_bar);
            PlaceBar();
            ViewMotion.Appear(_bar, rise: 6, ms: 190);
        }
        _bar.Show(SpotOf(o!.Value.At));
        PlaceBar();
    }

    private void PlaceBar()
    {
        if (_bar is null) return;
        if (SelectedPlace is not { } o || o.Page >= _surface.Stack.Count)
        {
            _bar.Visibility = Visibility.Hidden;
            return;
        }
        var frame = _surface.ToSurface(o.Page, o.Bounds);
        var angle = AngleOf(o);
        if (angle != 0) frame = new RotateTransform(angle, frame.X + frame.Width / 2, frame.Y + frame.Height / 2).TransformBounds(frame);
        _bar.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        var size = _bar.DesiredSize;
        // above, past the round handle; below when there is no room; at the edge when the picture fills the window
        double x = frame.X + frame.Width / 2 - size.Width / 2, y = frame.Top - size.Height - 38;
        if (y < 8) y = frame.Bottom + 14 + size.Height < _surface.ActualHeight ? frame.Bottom + 14 : 8;
        _bar.Visibility = frame.Bottom < -20 || frame.Top > _surface.ActualHeight + 20 ? Visibility.Hidden : Visibility.Visible;
        Canvas.SetLeft(_bar, Math.Round(Math.Clamp(x, 8, Math.Max(8, _surface.ActualWidth - size.Width - 8))));
        Canvas.SetTop(_bar, Math.Round(y));
    }

    // ───────────── dialogs ─────────────

    /// <summary>The form opened last; tests fill it in without a window.</summary>
    internal FormSpec? LastForm { get; private set; }

    /// <summary>A small form at the caret (or the selected object).</summary>
    private void OpenForm(FormSpec form)
    {
        // the other half of a split tab may have changed the document meanwhile: what the form was made from is gone then
        var made = Document;
        var done = form.Done;
        LastForm = form = form with { Done = v => { if (ReferenceEquals(made, Document)) done(v); } };
        // without a window (tests) there is nothing to open it in
        if (!HasWindow) return;
        var at = SelectedPlace is { } o && o.Page < _surface.Stack.Count ? _surface.ToSurface(o.Page, o.Bounds)
            : CaretPlace is { } c && c.Page < _surface.Stack.Count ? _surface.ToSurface(c.Page, c.OnPage) : new Rect(_surface.ActualWidth / 2, 40, 0, 0);
        // what lies outside of the window cannot carry a form
        if (at.Top < 0 || at.Bottom > _surface.ActualHeight || at.Left < 0 || at.Left > _surface.ActualWidth) at = new Rect(_surface.ActualWidth / 2 - 150, 24, 0, 0);
        _menu.OpenForm(form, _surface, at);
    }

    /// <summary>Is there a window menus could open in? A popup without one would stand alone on the desktop.</summary>
    private bool HasWindow => PresentationSource.FromVisual(this) is not null;

    private void OpenPopup(RibbonPopup popup, FrameworkElement anchor, Rect? area = null)
    {
        if (HasWindow) _menu.Open(popup, anchor, area);
    }

    private void OpenPopupAt(RibbonPopup popup, Point at)
    {
        if (HasWindow) _menu.OpenAt(popup, _surface, at);
    }

    private void PlaceForms()
    {
        if (_find is null) return;
        _find.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        Canvas.SetLeft(_find, Math.Round(Math.Max(8, _surface.ActualWidth - _find.DesiredSize.Width - 14)));
        Canvas.SetTop(_find, 12);
    }

    // ───────────── page number while scrolling ─────────────

    private void ShowPageTip()
    {
        if (_surface.Stack.Count == 0) return;
        if (_pageTip is null)
        {
            _pageTipText = Look.Text("", 12.5, semi: true);
            _pageTipText.Margin = new Thickness(12, 6, 12, 7);
            _pageTip = Look.Panel(_pageTipText, 0, 9);
            _pageTip.IsHitTestVisible = false;
            _overlay.Children.Add(_pageTip);
        }
        var page = Math.Max(0, _surface.Stack.Closest(new Point(_surface.OffsetX + _surface.ActualWidth / 2, _surface.OffsetY + _surface.ActualHeight / 3)));
        var text = Labels.Format("page.tip", page + 1, _host.Pages.Count);
        if (HeadingAt(page) is { } h) text += "\n" + (h.Length > 46 ? h[..45] + "…" : h);
        _pageTipText!.Text = text;
        _pageTip.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
        // level with the thumb
        var part = _surface.MaxY > 0 ? _surface.OffsetY / _surface.MaxY : 0;
        var thumb = Math.Max(28, _surface.ActualHeight * _surface.ActualHeight / Math.Max(1, _surface.Stack.Height));
        Canvas.SetLeft(_pageTip, Math.Round(_surface.ActualWidth - _pageTip.DesiredSize.Width - 10));
        Canvas.SetTop(_pageTip, Math.Round(Math.Clamp(part * (_surface.ActualHeight - thumb) + thumb / 2 - _pageTip.DesiredSize.Height / 2, 4, Math.Max(4, _surface.ActualHeight - _pageTip.DesiredSize.Height - 4))));
    }

    private void HidePageTip()
    {
        if (_pageTip is null) return;
        _overlay.Children.Remove(_pageTip);
        _pageTip = null;
    }

    // ───────────── closing ─────────────

    /// <summary>Esc: the top one of what is open. True = something was closed.</summary>
    private bool CloseTopPart()
    {
        if (_crop is not null)
        {
            EndCrop(false);
            return true;
        }
        if (_menu.Popups.IsOpen)
        {
            _menu.Popups.CloseAll();
            return true;
        }
        if (_chartData is not null)
        {
            CloseChartData();
            return true;
        }
        if (_math is not null)
        {
            CloseMath(true, focus: true);
            return true;
        }
        if (_draft is not null)
        {
            ((CommentCard.ICommentActions)this).FinishDraft(null);
            return true;
        }
        if (_pasteChip is not null)
        {
            ForgetPaste();
            return true;
        }
        if (_find is null) return false;
        CloseFind();
        return true;
    }

    /// <summary>A click into the page closes what only belongs to the moment.</summary>
    private void CloseFloating()
    {
        HideCorrectionCard();
        HideLinkCard();
        if (_menu.Popups.IsOpen) _menu.Popups.CloseAll();
    }

    private void CloseParts()
    {
        _menu.Popups.CloseAll();
        CloseFind();
        ClearCards();
        _overlay.Children.Clear();
        _input.Dispose();
    }

    /// <summary>Is the element (or something around it) a list or field that uses the wheel itself?</summary>
    private bool ScrollsItself(DependencyObject d)
    {
        for (DependencyObject? x = d; x is not null && !ReferenceEquals(x, this); x = x is Visual ? VisualTreeHelper.GetParent(x) : LogicalTreeHelper.GetParent(x))
            if (x is NavigationPane || x is ScrollViewer { ScrollableHeight: > 0 }) return true;
        return false;
    }
}
