using System.Globalization;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View;

// Commands for the presentation as a whole: theme, colors, fonts, size, date and number, language, the master.
public sealed partial class SlidesView
{
    private static readonly string[] SpellingLanguages = ["pl-PL", "en-US", "en-GB", "de-DE", "fr-FR", "es-ES", "it-IT", "uk-UA", "cs-CZ", "sk-SK"];

    private static readonly string[] DateTypes = ["datetime1", "datetime2", "datetime3", "datetime4", "datetime5", "datetime6", "datetime7"];

    private IReadOnlyList<RibbonChoice>? _themeChoices, _languageChoices;
    private (string? Design, IReadOnlyList<RibbonChoice> List)? _variantChoices;
    private string? _ownTheme;

    private void ConnectDesign(RibbonCommands c)
    {
        bool Any() => Front is not null && Document.Masters.Length > 0;
        c.Choices("slides.theme", ThemeChoices).Choices("slides.variant", VariantChoices);
        Set<string>("slides.theme", v =>
        {
            // the first choice is the look the file came with
            if (v == "own" && _ownTheme is { } own) Editor.SetTheme(own);
            else if (ThemeGallery.All.FirstOrDefault(d => d.Id == v) is { } design) Editor.SetTheme(design.ToXml());
        }, () => DesignHere?.Design.Id ?? (_ownTheme is null || MasterTheme?.Fragment.Xml == _ownTheme ? "own" : null), Any);
        Open("slides.theme.file", ThemeFromFile, Any);
        Set<string>("slides.variant", v => { if (DesignHere is { } d && int.TryParse(v, CultureInfo.InvariantCulture, out var n)) Editor.SetTheme(d.Design.ToXml(n)); }, () => DesignHere?.Variant.ToString(CultureInfo.InvariantCulture) ?? "own", Any);
        Set<ColorSet>("slides.colors.set", s => Editor.SetColors(new ColorScheme(s.Id, [Rgba.Black, Rgba.White, Hex(s.Dark2), Hex(s.Light2), Hex(s.Accent1), Hex(s.Accent2), Hex(s.Accent3), Hex(s.Accent4), Hex(s.Accent5), Hex(s.Accent6), Hex(s.Link), Hex(s.VisitedLink)])), can: Any);
        Set<FontSet>("slides.themefonts.set", s => Editor.SetFonts(new FontScheme(s.Heading, s.Heading, s.Body)), can: Any);

        Set<string>("slides.size.set", v => ChangeSize(v == "4:3" ? (720, 540) : (960, 540)), () => (Document.SlideSize.Width / 12700.0, Document.SlideSize.Height / 12700.0) switch { (720, 540) => "4:3", (960, 540) => "16:9", _ => null });
        Open("slides.size.dialog", AskSize);

        Open("slides.headerfooter", AskHeaderFooter, () => OnSlides);
        Mark("slides.number.show", v => Editor.SetHeaderFooter(Editor.GetHeaderFooter() with { Number = v }, true, false), () => OnSlides && Editor.GetHeaderFooter().Number, () => OnSlides);
        Mark("slides.number.skiptitle", Editor.SetNumbersStartAfterTitle, () => Editor.NumbersStartAfterTitle, () => OnSlides);
        Open("slides.number.first", () => OpenForm(new FormSpec(Labels["number.first"], [new FormNumber("n", Labels["number.start"], Document.FirstNumber, RibbonUnit.None, 0, 9999)], Labels["ok"], v => Edit(() => Editor.SetFirstNumber((int)Math.Round((double)v["n"]))))));
        c.Choices("slides.date.insert", () => [.. DateTypes.Select(t => new RibbonChoice(t, DateText(t)))]);
        c.Add<string>("slides.date.insert", v =>
        {
            if (!Writable()) return;
            if (Editor.Selection.Text is null) AskHeaderFooter();
            else Edit(() => Editor.InsertField(v));
        }, () => new RibbonState(CanEdit && OnSlides));

        c.Choices("slides.language.all", LanguageChoices).Choices("slides.language.set", LanguageChoices);
        Set<string>("slides.language.all", v =>
        {
            // what is pasted later gets it too
            Editor.Language = v;
            Editor.SetLanguageEverywhere(v);
            _errors.Clear();
            StartSpelling();
        }, () => Editor.Language);
        Set<string>("slides.language.set", v => Editor.Format(new TextFormat { Language = v }), () => LanguageHere, () => HasText);

        c.Toggle("slides.painter", TogglePainter, () => _painter is not null, () => CanEdit && (_painter is not null || Editor.Selection.Text is not null || OnlyShape is not null));
        Open("slides.grid.dialog", AskGrid);
        ConnectMaster();
    }

    private static Rgba Hex(string hex) => Rgba.Parse(hex) ?? Rgba.Black;

    // ───────────── theme ─────────────

    /// <summary>The design of the gallery the front page has now, told by its colors and fonts.</summary>
    private (ThemeDesign Design, int Variant)? DesignHere
    {
        get
        {
            var now = ThemeHere;
            foreach (var d in ThemeGallery.All)
                for (var i = 0; i < d.Variants.Length; i++)
                    if (d.Fonts.Major == now.MajorLatin && d.Fonts.Minor == now.MinorLatin && Slots.Select((s, n) => now.Color(s) == d.Variants[i].Colors[n]).All(static x => x)) return (d, i);
            return null;
        }
    }

    private static readonly string[] Slots = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"];

    private ThemePart? MasterTheme => (Front is { } page ? Document.MasterOf(page) : Document.Masters.FirstOrDefault())?.Theme;

    /// <summary>The look of another file: a theme (.thmx), a template or a presentation.</summary>
    private void ThemeFromFile()
    {
        if (_services.PickTheme() is not { } file || !Writable()) return;
        // the first choice of the gallery stays the look this file came with
        ThemeChoices();
        if (ThemeFile.Open(file.Bytes) is not { } found)
        {
            _services.Notify(Labels.Format("theme.bad", file.Name), true);
            return;
        }
        using (found.Package) Edit(() => Editor.SetTheme(found.Package, found.Part));
    }

    private IReadOnlyList<RibbonChoice> ThemeChoices()
    {
        if (_themeChoices is not null) return _themeChoices;
        var own = MasterTheme;
        _ownTheme = own?.Fragment.Xml;
        var list = new List<RibbonChoice>();
        if (own is not null) list.Add(new RibbonChoice("own", Labels["theme.own"], OwnLook()));
        list.AddRange(ThemeGallery.All.Select(d => new RibbonChoice(d.Id, Labels["theme." + d.Id], LookOf(d, 0))));
        return _themeChoices = list;
    }

    private IReadOnlyList<RibbonChoice> VariantChoices()
    {
        var d = DesignHere?.Design;
        // a look that is not from the gallery has one variant: itself
        var key = d?.Id ?? "own " + MasterTheme?.Fragment.Xml;
        if (_variantChoices is { } known && known.Design == key) return known.List;
        IReadOnlyList<RibbonChoice> list = d is null
            ? [new RibbonChoice("own", Labels.Format("theme.variant", 1), OwnLook())]
            : [.. d.Variants.Select((_, i) => new RibbonChoice(i.ToString(CultureInfo.InvariantCulture), Labels.Format("theme.variant", i + 1), LookOf(d, i)))];
        _variantChoices = (key, list);
        return list;
    }

    private SlideThemeLook OwnLook() => LookOf(ThemeHere.Color("lt1") ?? Rgba.White, ThemeHere.Color("dk1") ?? Rgba.Black, ThemeHere.MajorLatin, [.. Slots[4..].Select(s => ThemeHere.Color(s) ?? Rgba.Black)]);

    private static SlideThemeLook LookOf(ThemeDesign d, int variant) => LookOf(d.Variants[variant].Colors[1], d.Variants[variant].Colors[0], d.Fonts.Major, [.. d.Variants[variant].Colors.Skip(4).Take(6)]);

    private static SlideThemeLook LookOf(Rgba ground, Rgba ink, string font, IReadOnlyList<Rgba> accents) => new(new SolidFill(ground), ink, font, accents);

    // ───────────── size ─────────────

    private void AskSize()
    {
        var (w, h) = (Document.SlideSize.Width / 12700.0, Document.SlideSize.Height / 12700.0);
        OpenForm(new FormSpec(Labels["size.title"], [new FormNumber("w", Labels["pane.width.size"], w, RibbonUnit.Centimeters, 2.54, 142.24), new FormNumber("h", Labels["pane.height"], h, RibbonUnit.Centimeters, 2.54, 142.24)], Labels["ok"],
            v => ChangeSize(((double)v["w"], (double)v["h"])))
        {
            Other = (Labels["size.turn"], () => ChangeSize((h, w))),
        });
    }

    /// <summary>A smaller slide asks what to do with what does not fit; a larger one takes everything along.</summary>
    private void ChangeSize((double Width, double Height) size)
    {
        long w = Objects.ShapeFrame.Emu(size.Width), h = Objects.ShapeFrame.Emu(size.Height);
        var now = Document.SlideSize;
        if (w == now.Width && h == now.Height || !Writable()) return;
        if (w >= now.Width && h >= now.Height || Document.Slides.All(static s => s.Shapes.IsEmpty))
        {
            Edit(() => Editor.SetSlideSize(w, h, SizeScaling.EnsureFit));
            return;
        }
        // the form that asked is still closing
        Dispatcher.BeginInvoke(() => OpenForm(new FormSpec(Labels["size.fit"], [new FormNote(Labels["size.note"]), new FormChoice("how", Labels["size.how"], [Labels["size.ensure"], Labels["size.maximize"]], 0)], Labels["ok"],
            v => Edit(() => Editor.SetSlideSize(w, h, (int)v["how"] == 1 ? SizeScaling.Maximize : SizeScaling.EnsureFit)))));
    }

    // ───────────── date, footer, number ─────────────

    /// <summary>How a kind of date looks today in the language of the program.</summary>
    internal string DateText(string type)
    {
        var (d, c) = (_services.Now(), Labels.Culture);
        return type switch
        {
            "datetime2" => d.ToString("D", c), "datetime3" => d.ToString("d MMMM yyyy", c), "datetime4" => d.ToString("MMMM d, yyyy", c), "datetime5" => d.ToString("dd-MMM-yy", c), "datetime6" => d.ToString("MMMM yy", c), "datetime7" => d.ToString("MMM-yy", c), _ => d.ToString("d", c),
        };
    }

    private void AskHeaderFooter()
    {
        var now = Editor.GetHeaderFooter();
        var kind = !now.Date ? 0 : now.DateType is null ? 2 : 1;
        OpenForm(new FormSpec(Labels["footer.title"],
        [
            new FormChoice("date", Labels["footer.date"], [Labels["footer.date.none"], Labels["footer.date.auto"], Labels["footer.date.fixed"]], kind), new FormText("text", Labels["footer.date.text"], now.DateText.Length > 0 ? now.DateText : DateText("datetime1")),
            new FormCheck("number", Labels["footer.number"], now.Number), new FormCheck("footer", Labels["footer.on"], now.Footer), new FormText("footerText", Labels["footer.text"], now.FooterText), new FormCheck("title", Labels["footer.skipTitle"], false), new FormChoice("where", Labels["footer.where"], [Labels["footer.all"], Labels["footer.one"]], 0),
        ], Labels["ok"], Apply));

        void Apply(IReadOnlyDictionary<string, object> v)
        {
            var date = (int)v["date"];
            var text = ((string)v["footerText"]).Trim();
            Edit(() => Editor.SetHeaderFooter(now with
            {
                Date = date > 0, DateType = date == 1 ? now.DateType ?? "datetime1" : null, DateText = (string)v["text"], Number = (bool)v["number"],
                // typing a text is enough to want it
                Footer = (bool)v["footer"] || text.Length > 0 && text != now.FooterText, FooterText = text,
            }, (int)v["where"] == 0, (bool)v["title"]));
        }
    }

    // ───────────── language, painter, grid ─────────────

    private IReadOnlyList<RibbonChoice> LanguageChoices() => _languageChoices ??= [.. SpellingLanguages.Where(l => _services.Spelling?.Supports(l) != false).Select(l => new RibbonChoice(l, Labels["language." + l]))];

    private bool _painterStays, _effectPainterStays;
    private long _painterAt;

    /// <summary>The second press right after the first: a double click on the button. The painter stays until Esc then.</summary>
    private bool IsSecondPress => Environment.TickCount64 - _painterAt < SecondPressMs;

    /// <summary>How soon a second press has to follow (tests).</summary>
    internal int SecondPressMs { get; set; } = 600;

    /// <summary>Takes the format of what is selected; the next click or dragging over text puts it on. Again or Esc gives it up.</summary>
    private void TogglePainter()
    {
        if (_painter is not null)
        {
            if (!_painterStays && IsSecondPress) _painterStays = true;
            else StopPainter();
        }
        else if (Do(() => _painter = Editor.CopyFormat()))
        {
            (_painterStays, _painterAt) = (false, Environment.TickCount64);
            _surface.Cursor = System.Windows.Input.Cursors.Pen;
        }
        RaiseState();
    }

    private void StopPainter()
    {
        (_painter, _painterStays) = (null, false);
        _surface.Cursor = null;
        RaiseState();
    }

    /// <summary>A press with the painter: on letters a selection begins that gets the format when it ends, else the object gets it at once. Beside everything the painter is given up.</summary>
    private bool PaintFormatAt(System.Windows.Point at)
    {
        if (_painter is not { } painter || _scene is not { } scene) return false;
        var page = _surface.Geometry.ToPage(at);
        if (Objects.ShapeHits.At(scene, page, 4 / _surface.Geometry.Scale) is not [var hit, ..])
        {
            StopPainter();
            return false;
        }
        var text = hit.Piece.Shape is TableShape t && CellAt(t.Id, page) is { } cell ? new TextRef(scene.Page.Part, t.Id, cell.Row, cell.Column) : new TextRef(scene.Page.Part, hit.Piece.Shape.Id);
        if (painter.Run is not null && painter.Shape is null && IsOnText(hit) && TextAt(text, page) is not null)
        {
            Begin(new Input.SelectTextDrag(this, at, text, Input.TextUnit.Character, false));
            return true;
        }
        if (!SelectedIds.Contains(hit.Id)) SelectShapes([hit.Id]);
        PutFormat(painter);
        return true;
    }

    /// <summary>Text was selected with the painter in hand; a mere click means the word.</summary>
    private bool PaintSelected()
    {
        if (_painter is not { } painter) return false;
        if (Editor.Selection.Text is { IsEmpty: true } t && Editor.TextOf(t.Text) is { } body) Select(Input.TextWalk.WordAt(body, t.Focus));
        PutFormat(painter);
        return true;
    }

    private void PutFormat(FormatPainter painter)
    {
        Edit(() => Editor.PasteFormat(painter));
        if (!_painterStays) StopPainter();
    }

    private void AskGrid() => OpenForm(new FormSpec(Labels["grid.title"],
        [new FormNumber("step", Labels["grid.step"], _options.GridSpacing, RibbonUnit.Centimeters, 0.1, 5), new FormCheck("show", Labels["grid.show"], _options.Gridlines), new FormCheck("snap", Labels["grid.snap"], _options.SnapToGrid), new FormCheck("smart", Labels["grid.smart"], _options.SmartGuides)],
        Labels["ok"], v => Change(_options with { GridSpacing = (double)v["step"], Gridlines = (bool)v["show"], SnapToGrid = (bool)v["snap"], SmartGuides = (bool)v["smart"] })));

    // ───────────── master ─────────────

    private void ConnectMaster()
    {
        // a new one with title and footers, behind the layout in front
        Act("slides.master.layout.add", () => { if (Front is { } page and (SlideLayout or SlideMaster)) Editor.SelectPage(Editor.AddLayout(page.Part)); }, () => _mode == SlidesViewMode.Master);
        // drawn with the mouse; a click gives a third of the slide
        Set<string>("slides.master.placeholder.insert", v => StartTool(new Input.DrawTool(SlidesShapes.Of("rect"), v switch { "text" => "body", "picture" => "pic", "chart" => "chart", "table" => "tbl", "media" => "media", _ => "obj" })), can: () => Front is SlideLayout);
        Mark("slides.master.title", Editor.SetLayoutTitle, () => Editor.LayoutHasTitle, () => Front is SlideLayout);
        Mark("slides.master.footers", Editor.SetLayoutFooters, () => Editor.LayoutHasFooters, () => Front is SlideLayout);
        Act("slides.master.delete", () => { if (Front is SlideLayout l) Editor.DeleteLayout(l.Part); }, () => Front is SlideLayout l && Document.Slides.All(s => s.LayoutPart != l.Part));
        Open("slides.master.rename", () => { if (Front is { } page and (SlideLayout or SlideMaster)) AskName("master.rename", page is SlideLayout l ? l.Name : ((SlideMaster)page).Theme.Name, name => Editor.RenamePage(page.Part, name)); }, () => Front is SlideLayout or SlideMaster);
    }
}
