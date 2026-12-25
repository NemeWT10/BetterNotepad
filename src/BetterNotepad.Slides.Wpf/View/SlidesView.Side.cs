using System.Windows;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf.View.Panels;

namespace BetterNotepad.Slides.Wpf.View;

// The panel at the right side: one at a time, made when it is opened and gone when it is closed.
public sealed partial class SlidesView
{
    private const double LeastSide = 236, UsualSide = 292;

    private SidePane _side;
    private SidePanel? _sidePanel;
    private Divider? _sideDivider;
    private Action<RibbonColor>? _pickColor;
    private string? _replacedFont;
    private readonly Dictionary<string, RibbonPopup> _popups = [];

    /// <summary>The panel that is open at the right.</summary>
    public SidePane Side
    {
        get => _side;
        set => ShowSide(value);
    }

    internal SidePart? SideContent => _sidePanel?.Part;

    private void ShowSide(SidePane pane)
    {
        if (_side == pane) return;
        CloseSide();
        _side = pane;
        SidePart? part = pane switch
        {
            SidePane.Format => new FormatPane(this), SidePane.Selection => new SelectionPane(this), SidePane.Comments => new CommentsPane(this), SidePane.Animation => new AnimationPane(this), SidePane.Fonts => new FontsPane(this), SidePane.Size => new SizePane(this), _ => null,
        };
        if (part is not null)
        {
            _sidePanel = new SidePanel(part, Labels["close"], () =>
            {
                ShowSide(SidePane.None);
                FocusDocument();
            });
            Put(_sidePanel, 2);
            _sideDivider = new Divider(true)
            {
                Size = () => _sideColumn.ActualWidth, Direction = -1, Resize = w => _sideColumn.Width = new GridLength(Math.Clamp(w, LeastSide, Math.Max(LeastSide, ActualWidth * 0.45))),
                Done = () => Change(_options with { SideWidth = _sideColumn.Width.Value }), Reset = () => _sideColumn.Width = new GridLength(UsualSide), HorizontalAlignment = HorizontalAlignment.Left,
            };
            Put(_sideDivider, 2);
        }
        else _side = SidePane.None;
        ApplySide();
        RaiseState();
    }

    private void ToggleSide(SidePane pane) => ShowSide(_side == pane ? SidePane.None : pane);

    private void CloseSide()
    {
        if (_sidePanel is null) return;
        _sidePanel.Part.Closed();
        Children.Remove(_sidePanel);
        Children.Remove(_sideDivider);
        (_sidePanel, _sideDivider) = (null, null);
        _side = SidePane.None;
    }

    private void ApplySide() => _sideColumn.Width = new GridLength(_sidePanel is null || _options.Compact ? 0 : Math.Max(LeastSide, _options.SideWidth));

    private void UpdateSide() => _sidePanel?.Refresh();

    // ───────────── what the panels ask for ─────────────

    internal bool IsEditable => CanEdit;

    internal PageShapeLook? FirstLook => LookHere;

    /// <summary>The first selected object in points of the slide.</summary>
    internal (double X, double Y, double Width, double Height, double Rotation)? FirstBox => SelectedIds.Count == 0 || Front?.Find(SelectedIds[0]) is null ? null
        : Editor.BoxOnPage(SelectedIds[0]) is var b ? (b.X / 12700.0, b.Y / 12700.0, b.Width / 12700.0, b.Height / 12700.0, b.Rotation) : null;

    internal Rgba? CellFill => CellLookHere?.Fill is SolidFill s ? s.Color : null;

    /// <summary>A color under its name in the theme when it has one there: it follows the theme then.</summary>
    internal ObjectColor Named(Rgba c)
    {
        var slot = new[] { "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "tx1", "bg1", "tx2", "bg2" }.FirstOrDefault(s => ThemeHere.Color(s switch { "tx1" => "dk1", "bg1" => "lt1", "tx2" => "dk2", "bg2" => "lt2", _ => s }) == c);
        return new ObjectColor(c, slot);
    }

    internal void OpenPopup(RibbonPopup popup, FrameworkElement at)
    {
        _menu.Theme = ThemeHere;
        if (PresentationSource.FromVisual(this) is not null) _menu.Open(popup, at);
    }

    /// <summary>Opens the palette for a color no command of the ribbon stands for.</summary>
    internal void PickColor(FrameworkElement at, Action<RibbonColor> set, string empty)
    {
        _pickColor = set;
        OpenPopup(new RibbonPopup(new ColorsPart("slides.pane.color", empty)), at);
    }

    internal void PickFillPicture(Action<FillSpec> set)
    {
        if (_services.PickPictures() is not [var f, ..]) return;
        WhenDrawn([f], () =>
        {
            if (Prepare(f.Bytes, f.Name) is { } image) set(new PictureFillSpec(image));
            else _services.Notify(Labels["picture.bad"], true);
        });
    }

    /// <summary>The list the ribbon opens for a command that takes a value.</summary>
    internal RibbonPopup PopupOf(string command)
    {
        if (_popups.TryGetValue(command, out var known)) return known;
        return _popups[command] = SlidesRibbon.Definition.Tabs.SelectMany(static t => SlidesRibbon.Definition.Items(t)).Select(static i => i.Popup).OfType<RibbonPopup>().Select(p => Find(p, command)).FirstOrDefault(static p => p is not null) ?? new RibbonPopup();
    }

    private static RibbonPopup? Find(RibbonPopup popup, string command)
    {
        if (popup.Parts.Any(p => p is ChoicesPart c && c.Command == command || p is EntriesPart e && e.Entries.Any(x => x.Command == command) || p is CellsPart l && l.Entries.Any(x => x.Command == command)))
            return new RibbonPopup([.. popup.Parts.Where(p => p is ChoicesPart c && c.Command == command || p is EntriesPart e && e.Entries.Any(x => x.Command == command) || p is CellsPart l && l.Entries.Any(x => x.Command == command))
                .Select(p => p is EntriesPart e ? new EntriesPart([.. e.Entries.Where(x => x.Command == command)]) : p)]);
        return popup.Parts.SelectMany(static p => p switch { EntriesPart e => e.Entries, CellsPart c => c.Entries, _ => (IEnumerable<RibbonEntry>)[] }).Select(static e => e.Popup).OfType<RibbonPopup>().Select(p => Find(p, command)).FirstOrDefault(static p => p is not null);
    }

    /// <summary>The size of the file as it was saved last.</summary>
    internal long? SavedSize => _services.FileSize();

    /// <summary>To an object of any page, notes and layouts too.</summary>
    internal void ShowShape(string page, int shape)
    {
        if (Document.Page(page) is not { } there) return;
        if (there is SlideLayout or SlideMaster) Mode = SlidesViewMode.Master;
        else if (_mode is SlidesViewMode.Sorter or SlidesViewMode.Master) Mode = SlidesViewMode.Normal;
        var slide = there is NotesPage ? Document.OwnerOfNotes(page)?.Part : page;
        if (slide is null) return;
        Editor.SelectPage(slide);
        if (there is not NotesPage && there.Find(shape) is not null) SelectShapes([shape]);
        FocusDocument();
    }

    /// <summary>Opens the list of fonts; the chosen one takes the place of another in the whole presentation.</summary>
    internal void PickFont(FrameworkElement at, string font)
    {
        _replacedFont = font;
        OpenPopup(new RibbonPopup(new FontsPart("slides.fonts.with")), at);
    }

    private void ConnectSide(RibbonCommands c)
    {
        c.Toggle("slides.fonts", () => ToggleSide(SidePane.Fonts), () => _side == SidePane.Fonts).Toggle("slides.filesize", () => ToggleSide(SidePane.Size), () => _side == SidePane.Size);
        Set<string>("slides.fonts.with", f => { if (_replacedFont is { } old) Editor.ReplaceFont(old, f); });
        Set<string>("slides.background.set", v => { if (_galleries?.Of("slides.background.set")?.FirstOrDefault(x => (string)x.Value == v)?.Look is Office.Wpf.Controls.FillLook look && SpecOf(look.Fill) is { } f) Editor.SetBackground(f); }, can: () => Front is not null);
        c.Add<RibbonColor>("slides.pane.color", v => _pickColor?.Invoke(v), () => new RibbonState(CanEdit));
        c.Toggle("slides.object.format", () => ToggleSide(SidePane.Format), () => _side == SidePane.Format && HasShapes);
        c.Add("slides.textbox.format", () => ShowSide(SidePane.Format), () => HasShapes);
        c.Add("slides.object.alt", () => ShowSide(SidePane.Format), () => HasShapes);
        c.Toggle("slides.selection", () => ToggleSide(SidePane.Selection), () => _side == SidePane.Selection);
        c.Add("slides.background.dialog", () =>
        {
            SelectShapes([]);
            ShowSide(SidePane.Format);
        }, () => Front is not null);
        Act("slides.background.reset", () => Editor.SetBackground(null), () => Front is Slide or SlideLayout);
        Act("slides.background.all", () => { if (Front is { } page && SpecOf(Editor.Resolver(page).BackgroundOf(page).Fill) is { } f) Editor.SetBackgroundForAll(f); }, () => Front is Slide);
        Mark("slides.background.hide", v => Editor.ShowMasterShapes(!v), () => Front switch { Slide s => !s.ShowsMasterShapes, SlideLayout l => !l.ShowsMasterShapes, _ => false }, () => Front is Slide or SlideLayout);
    }

    /// <summary>A fill there is as an order to make it: for giving it to others.</summary>
    internal FillSpec? SpecOf(Fill fill)
    {
        Rgba Solid(Rgba c) => c with { Value = c.Value | 0xFF000000 };
        return fill switch
        {
            SolidFill s => FillSpec.Of(Named(Solid(s.Color)), 1 - s.Color.A / 255.0), NoFill => FillSpec.None, PatternFill p => new PatternFillSpec(p.Name, Named(p.Foreground), Named(p.Background)),
            GradientFill g => new GradientFillSpec([.. g.Stops.Select(s => new GradientStop(s.Position, Named(Solid(s.Color)), 1 - s.Color.A / 255.0))], g.Angle, g.Kind switch { GradientKind.Circle => "circle", GradientKind.Rectangle => "rect", _ => null }),
            _ => null,
        };
    }
}
