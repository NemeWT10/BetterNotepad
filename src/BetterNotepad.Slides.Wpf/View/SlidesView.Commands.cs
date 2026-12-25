using System.Windows.Input;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Wpf.View;

// Every command of the ribbon ("slides.*"), its state, and the keys that run them. This part: how they are connected, and text.
public sealed partial class SlidesView
{
    private RibbonCommands? _commands;
    private FormatPainter? _painter;
    private readonly MenuHost _menu;
    private SelectionFormat? _format;
    private (Presentation Document, SlideSelection Selection, RunProps? Pending) _formatOf;

    /// <summary>What the ribbon (or the app) runs and asks; which context tabs show comes from <see cref="Contexts"/>.</summary>
    public IRibbonCommands Commands => Connected;

    internal RibbonCommands Connected => _commands ??= Connect();

    /// <summary>Runs a command by its id, as a ribbon button does.</summary>
    public void RunCommand(string id, object? value = null) => Commands.Execute(id, value);

    /// <summary>Opens the menus and forms of the view.</summary>
    public MenuHost Menu => _menu;

    /// <summary>The ribbon tabs that belong to the selection.</summary>
    public SlidesContexts Contexts
    {
        get
        {
            var c = _mode == SlidesViewMode.Master ? SlidesContexts.Master : SlidesContexts.None;
            if (_math is not null || EquationInBox is not null) c |= SlidesContexts.Equation;
            foreach (var s in SelectedShapes)
                c |= s switch
                {
                    PictureShape { Media: not null } => SlidesContexts.Media | SlidesContexts.Picture, PictureShape => SlidesContexts.Picture, TableShape => SlidesContexts.Table, ChartShape => SlidesContexts.Chart, _ => SlidesContexts.Shape,
                };
            return c;
        }
    }

    /// <summary>The same as the names of the ribbon's context tabs.</summary>
    public IReadOnlyList<string> ContextNames
    {
        get
        {
            var now = Contexts;
            return [.. Enum.GetValues<SlidesContexts>().Where(c => c != SlidesContexts.None && now.HasFlag(c)).Select(static c => c.ToString().ToLowerInvariant())];
        }
    }

    /// <summary>The formatting at the selection, worked out once per state.</summary>
    private SelectionFormat Format
    {
        get
        {
            if (_format is not null && ReferenceEquals(Document, _formatOf.Document) && Editor.Selection.Equals(_formatOf.Selection) && Editor.PendingFormat == _formatOf.Pending) return _format;
            _formatOf = (Document, Editor.Selection, Editor.PendingFormat);
            return _format = Editor.GetFormat();
        }
    }

    /// <summary>There is text to be formatted: a caret, cells, or shapes that can hold text.</summary>
    private bool HasText => Editor.Selection.Text is not null || Editor.Selection.Cells is not null || SelectedShapes.Any(static s => s is AutoShape or TableShape or GroupShape);

    // ───────────── keys ─────────────

    private const ModifierKeys Ctrl = ModifierKeys.Control, Shift = ModifierKeys.Shift, Alt = ModifierKeys.Alt, None = ModifierKeys.None;

    private static readonly Dictionary<(Key, ModifierKeys), (string Id, object? Value)> Shortcuts = new()
    {
        [(Key.Z, Ctrl)] = ("slides.undo", null), [(Key.Y, Ctrl)] = ("slides.redo", null), [(Key.Z, Ctrl | Shift)] = ("slides.redo", null), [(Key.X, Ctrl)] = ("slides.cut", null), [(Key.C, Ctrl)] = ("slides.copy", null), [(Key.V, Ctrl)] = ("slides.paste", null),
        [(Key.V, Ctrl | Shift)] = ("slides.paste.text", null), [(Key.Insert, Shift)] = ("slides.paste", null), [(Key.Insert, Ctrl)] = ("slides.copy", null), [(Key.Delete, Shift)] = ("slides.cut", null), [(Key.D, Ctrl)] = ("slides.duplicate", null),
        [(Key.D, Ctrl | Shift)] = ("slides.slide.duplicate", null), [(Key.M, Ctrl)] = ("slides.new", null), [(Key.A, Ctrl)] = ("slides.select.all", null), [(Key.C, Ctrl | Shift)] = ("slides.painter", null),
        [(Key.B, Ctrl)] = ("slides.bold", null), [(Key.I, Ctrl)] = ("slides.italic", null), [(Key.U, Ctrl)] = ("slides.underline", null), [(Key.T, Ctrl)] = ("slides.font.dialog", null), [(Key.F, Ctrl | Shift)] = ("slides.font.dialog", null),
        [(Key.OemPeriod, Ctrl | Shift)] = ("slides.font.grow", null), [(Key.OemComma, Ctrl | Shift)] = ("slides.font.shrink", null), [(Key.OemPlus, Ctrl)] = ("slides.subscript", null), [(Key.OemPlus, Ctrl | Shift)] = ("slides.superscript", null),
        [(Key.Space, Ctrl)] = ("slides.format.clear", null), [(Key.F3, Shift)] = ("slides.case.next", null), [(Key.L, Ctrl)] = ("slides.align.left", null), [(Key.E, Ctrl)] = ("slides.align.center", null), [(Key.R, Ctrl)] = ("slides.align.right", null),
        [(Key.J, Ctrl)] = ("slides.align.justify", null), [(Key.Left, Alt | Shift)] = ("slides.outdent", null), [(Key.Right, Alt | Shift)] = ("slides.indent", null), [(Key.Up, Alt | Shift)] = ("slides.paragraph.up", null), [(Key.Down, Alt | Shift)] = ("slides.paragraph.down", null),
        [(Key.G, Ctrl)] = ("slides.object.group.make", null), [(Key.G, Ctrl | Shift)] = ("slides.object.group.split", null), [(Key.J, Ctrl | Shift)] = ("slides.object.group.again", null), [(Key.OemCloseBrackets, Ctrl | Shift)] = ("slides.object.front.all", null),
        [(Key.OemOpenBrackets, Ctrl | Shift)] = ("slides.object.back.all", null), [(Key.K, Ctrl)] = ("slides.link", null), [(Key.OemPlus, Alt)] = ("slides.equation", null), [(Key.F, Ctrl)] = ("slides.find", null), [(Key.H, Ctrl)] = ("slides.replace", null),
        [(Key.F4, Shift)] = ("slides.find.next", null), [(Key.F3, None)] = ("slides.find.next", null), [(Key.F7, None)] = ("slides.spelling.next", null), [(Key.F2, Shift)] = ("slides.comment.new", null), [(Key.F5, None)] = ("slides.show.start", null),
        [(Key.F5, Shift)] = ("slides.show.current", null), [(Key.F9, Alt)] = ("slides.view.guides", null), [(Key.F9, Shift)] = ("slides.view.grid", null), [(Key.F9, Alt | Shift)] = ("slides.view.ruler", null), [(Key.F10, Alt)] = ("slides.selection", null), [(Key.D0, Ctrl)] = ("slides.zoom.fit", null),
        [(Key.C, Alt | Shift)] = ("slides.anim.painter", null), [(Key.P, Alt)] = ("slides.media.play", null),
    };

    private (string Id, object? Value)? ShortcutOf(Key key, ModifierKeys mods)
    {
        // in text the brackets change the size, on objects their order
        if (mods == Ctrl && key is Key.OemCloseBrackets or Key.OemOpenBrackets && mods == Ctrl)
        {
            var up = key == Key.OemCloseBrackets;
            return Editor.Selection.Text is not null ? (up ? "slides.font.grow" : "slides.font.shrink", null) : (up ? "slides.object.front" : "slides.object.back", null);
        }
        return Shortcuts.TryGetValue((key, mods), out var c) ? c : null;
    }

    // ───────────── connecting ─────────────

    /// <summary>An editing command: a locked presentation says so instead of doing nothing.</summary>
    private void Act(string id, Action run, Func<bool>? can = null) => _commands!.Add(id, () => Edit(run), () => CanEdit && (can?.Invoke() ?? true));

    private void Switch(string id, Action run, Func<bool?> on, Func<bool>? can = null) => _commands!.Toggle(id, () => Edit(run), on, () => CanEdit && (can?.Invoke() ?? true));

    private void Set<T>(string id, Action<T> run, Func<object?>? value = null, Func<bool>? can = null) => _commands!.Add<T>(id, v => Edit(() => run(v)), () =>
    {
        var able = CanEdit && (can?.Invoke() ?? true);
        return new RibbonState(able, false, able ? value?.Invoke() : null);
    });

    /// <summary>Opens something or looks after its own changes.</summary>
    private void Open<T>(string id, Action<T> run, Func<bool>? can = null) => _commands!.Add<T>(id, v => { if (Writable()) run(v); }, () => new RibbonState(CanEdit && (can?.Invoke() ?? true)));

    private void Open(string id, Action run, Func<bool>? can = null) => _commands!.Add(id, () => { if (Writable()) run(); }, () => CanEdit && (can?.Invoke() ?? true));

    /// <summary>A check box of an editing command.</summary>
    private void Mark(string id, Action<bool> set, Func<bool?> get, Func<bool>? can = null) => _commands!.Switch(id, v => Edit(() => set(v)), get, () => CanEdit && (can?.Invoke() ?? true));

    /// <summary>A check box of the view itself: works in a locked presentation too.</summary>
    private void Check(string id, Action<bool> set, Func<bool?> get) => _commands!.Switch(id, set, get);

    private RibbonCommands Connect()
    {
        var c = _commands = new RibbonCommands { OnPreview = (id, value) => Do(() => PreviewChoice(id, value)), Blocked = PendingCommands.Has, Around = run => Do(run) };
        ConnectText(c);
        ConnectObjects(c);
        ConnectSlides(c);
        ConnectView(c);
        ConnectClipboard(c);
        ConnectLooks(c);
        ConnectTables(c);
        ConnectPictures(c);
        ConnectCharts(c);
        ConnectSide(c);
        ConnectSpelling(c);
        ConnectLinks(c);
        ConnectComments(c);
        ConnectPlaying(c);
        ConnectEffects(c);
        ConnectGuides(c);
        ConnectEquations(c);
        ConnectMedia(c);
        ConnectRulers(c);
        ConnectFilms(c);
        ConnectDesign(c);
        ConnectTextForms();
        return c;
    }

    private static TextAlign AlignOf(string v) => v switch { "center" => TextAlign.Center, "right" => TextAlign.Right, "justify" => TextAlign.Justify, _ => TextAlign.Left };

    private void ConnectText(RibbonCommands c)
    {
        Open("slides.undo", () => { ForgetPaste(); Editor.Undo(); FollowCaret(); }, () => Editor.CanUndo);
        Open("slides.redo", () => { ForgetPaste(); Editor.Redo(); FollowCaret(); }, () => Editor.CanRedo);
        c.Add("slides.find", () => OpenFind(false)).Add("slides.find.next", () => StepFind(1)).Add("slides.find.previous", () => StepFind(-1));
        Open("slides.replace", () => OpenFind(true));
        c.Add("slides.select.all", SelectAll).Add("slides.select.objects", () => { if (IsWriting) SelectShapes([.. SelectedIds]); });

        Set<string>("slides.font", f => Editor.Format(new TextFormat { Font = f }), () => Format.Font, () => HasText);
        Set<double>("slides.font.size", s => Editor.Format(new TextFormat { Size = Math.Round(Math.Clamp(s, 1, 4000) * 2) / 2 }), () => Format.Size, () => HasText);
        Act("slides.font.grow", Editor.GrowFont, () => HasText);
        Act("slides.font.shrink", Editor.ShrinkFont, () => HasText);
        Act("slides.format.clear", Editor.ClearFormatting, () => HasText);
        Switch("slides.bold", Editor.ToggleBold, () => Format.Bold, () => HasText);
        Switch("slides.italic", Editor.ToggleItalic, () => Format.Italic, () => HasText);
        Switch("slides.underline", Editor.ToggleUnderline, () => Format.Underline is { } u ? u != "none" : null, () => HasText);
        Switch("slides.strike", Editor.ToggleStrike, () => Format.Strike is { } s ? s != "noStrike" : null, () => HasText);
        Switch("slides.subscript", Editor.ToggleSubscript, () => Format.Baseline < 0, () => HasText);
        Switch("slides.superscript", Editor.ToggleSuperscript, () => Format.Baseline > 0, () => HasText);
        Set<double>("slides.spacing.chars.set", v => Editor.Format(new TextFormat { Spacing = v }), () => Format.Spacing, () => HasText);
        Set<string>("slides.case.set", v => Editor.ChangeCase(v switch { "sentence" => CaseChange.Sentence, "lower" => CaseChange.Lower, "upper" => CaseChange.Upper, "title" => CaseChange.Title, _ => CaseChange.Toggle }), can: () => HasText);
        Act("slides.case.next", NextCase, () => HasText);
        Set<string>("slides.highlight", h => Editor.Format(new TextFormat { Highlight = h == "none" ? default(ObjectColor) : new ObjectColor(SlidesLooks.HighlightColor(h)) }), can: () => HasText);
        Set<RibbonColor>("slides.font.color", v => Editor.Format(new TextFormat { Fill = FillSpec.Of(ToObject(v, "tx1")) }), () => Format.Color is { } x ? new RibbonColor(x) : null, () => HasText);

        Switch("slides.bullets", () => Editor.ToggleBullets(), () => Format.Bullet is { } b ? b is CharBullet or PictureBullet : null, () => HasText);
        Switch("slides.numbering", () => Editor.ToggleNumbering(), () => Format.Bullet is { } b ? b is NumberBullet : null, () => HasText);
        Set<string>("slides.bullets.set", v => Editor.FormatParagraphs(new ParagraphFormat { Bullet = BulletOf(v) }), () => Format.Bullet switch { NoBullet => "none", CharBullet { Char: var x } => BulletNames.FirstOrDefault(b => b.Value.Char == x).Key, _ => null }, () => HasText);
        Set<string>("slides.numbering.set", v => Editor.FormatParagraphs(new ParagraphFormat { Bullet = v == "none" ? new BulletFormat(Bullet.None) : new BulletFormat(new NumberBullet(NumberNames.GetValueOrDefault(v, "arabicPeriod"))) { Font = "+mj-lt" } }),
            () => Format.Bullet switch { NoBullet => "none", NumberBullet n => NumberNames.FirstOrDefault(x => x.Value == n.Scheme).Key, _ => null }, () => HasText);
        Act("slides.outdent", () => Editor.ChangeLevel(-1), () => HasText);
        Act("slides.indent", () => Editor.ChangeLevel(1), () => HasText);
        Set<double>("slides.spacing.set", v => Editor.FormatParagraphs(new ParagraphFormat { LineSpacing = TextSpacing.Share(v) }), () => Format.LineSpacing is { IsShare: true } s ? Math.Round(s.Value, 2) : null, () => HasText);
        foreach (var a in new[] { "left", "center", "right", "justify" }) Switch("slides.align." + a, () => Editor.FormatParagraphs(new ParagraphFormat { Align = AlignOf(a) }), () => Format.Align is { } now ? now == AlignOf(a) : null, () => HasText);
        foreach (var (id, anchor) in new[] { ("top", "t"), ("middle", "ctr"), ("bottom", "b") }) Switch("slides.valign." + id, () => Editor.FormatBody(new BodyFormat { Anchor = anchor }), () => Format.Anchor is { } now ? now == anchor : null, () => HasText);
        Set<double>("slides.columns.set", v => Editor.FormatBody(new BodyFormat { Columns = (int)v, ColumnGap = v > 1 && Format.Columns is null or 1 ? 14.4 : null }), () => Format.Columns is { } n ? (double)n : null, () => HasText);
        Set<string>("slides.direction.set", v => Editor.FormatBody(new BodyFormat { Direction = v }), () => Format.Direction, () => HasText);
        Set<string>("slides.autofit.set", v => Editor.FormatBody(new BodyFormat { Autofit = v switch { "shrink" => AutofitKind.Shrink, "resize" => AutofitKind.Grow, _ => AutofitKind.None } }),
            () => Format.Autofit switch { AutofitKind.Shrink => "shrink", AutofitKind.Grow => "resize", AutofitKind.None => "none", _ => null }, () => HasText);
        Open("slides.fit", () => FitTexts(SelectedIds.Count > 0 ? Overflowing.Where(SelectedIds.Contains) : Overflowing), () => Overflowing.Any(id => SelectedIds.Count == 0 || SelectedIds.Contains(id)));
        Open("slides.fit.all", FitEverywhere);
        Act("slides.paragraph.up", () => MoveParagraphs(-1), () => Editor.Selection.Text is not null);
        Act("slides.paragraph.down", () => MoveParagraphs(1), () => Editor.Selection.Text is not null);
        Set<string>("slides.symbol.insert", s => Editor.TypeText(s), can: () => HasText);
        Act("slides.number.insert", () => Editor.InsertField("slidenum"), () => Editor.Selection.Text is not null);
    }

    private static readonly Dictionary<string, (string Char, string Font)> BulletNames = new()
    {
        ["disc"] = ("•", "Arial"), ["circle"] = ("o", "Courier New"), ["square"] = ("§", "Wingdings"), ["box"] = ("q", "Wingdings"), ["diamonds"] = ("v", "Wingdings"), ["arrow"] = ("Ø", "Wingdings"), ["check"] = ("ü", "Wingdings"), ["dash"] = ("–", "Arial"),
        ["star"] = ("«", "Wingdings"),
    };

    private static readonly Dictionary<string, string> NumberNames = new()
    {
        ["decimal.dot"] = "arabicPeriod", ["decimal.paren"] = "arabicParenR", ["roman.upper"] = "romanUcPeriod", ["letter.upper"] = "alphaUcPeriod", ["letter.paren"] = "alphaLcParenR", ["letter.dot"] = "alphaLcPeriod", ["roman.lower"] = "romanLcPeriod",
    };

    private static BulletFormat BulletOf(string name) => BulletNames.TryGetValue(name, out var b) ? new BulletFormat(new CharBullet(b.Char)) { Font = b.Font } : new BulletFormat(Bullet.None);

    /// <summary>A color of the palette for the file: theme colors keep following the theme.</summary>
    /// <param name="automatic">What "automatic" is here.</param>
    internal static ObjectColor ToObject(RibbonColor c, string? automatic = null) => c.Color is not null || c.ThemeSlot is not null ? new ObjectColor(c.Color, c.ThemeSlot, c.Tint) : new ObjectColor(automatic is null ? null : Rgba.Black, automatic);

    internal static bool IsNone(RibbonColor c) => c.Color is null && c.ThemeSlot is null;

    private void NextCase()
    {
        if (Editor.Selection.Text is not { } t || Editor.TextOf(t.Text) is not { } body) return;
        if (t.IsEmpty) t = Input.TextWalk.WordAt(body, t.Focus);
        if (t.IsEmpty) return;
        if (t != Editor.Selection.Text) Editor.Select(t);
        var letters = body.Paragraphs.Skip(t.Start.Paragraph).Take(t.End.Paragraph - t.Start.Paragraph + 1).SelectMany((p, i) => p.Text[(i == 0 ? t.Start.Offset : 0)..(i + t.Start.Paragraph == t.End.Paragraph ? t.End.Offset : p.Length)]).Where(char.IsLetter).ToList();
        if (letters.Count == 0) return;
        // lower → Capitalized → UPPER → lower
        Editor.ChangeCase(letters.TrueForAll(char.IsLower) ? letters.Count > 1 ? CaseChange.Title : CaseChange.Upper : letters.TrueForAll(char.IsUpper) ? CaseChange.Lower : CaseChange.Upper);
    }

    /// <summary>The selected paragraphs change places with the one above or below.</summary>
    private void MoveParagraphs(int by)
    {
        if (Editor.Selection.Text is not { } t || Editor.TextOf(t.Text) is not { } body) return;
        int first = t.Start.Paragraph, last = t.End.Paragraph;
        if (last > first && t.End.Offset == 0) last--;
        if (by < 0 ? first == 0 : last == body.Paragraphs.Length - 1) return;
        Editor.MoveParagraphs(first, last, by);
    }

    /// <summary>All of what has the keyboard: the text, the objects of the slide, the slides.</summary>
    private void SelectAll()
    {
        if (SlidesHaveFocus) Editor.SelectSlides([.. Document.Slides.Select(static s => s.Part)]);
        else if (Editor.Selection.Text is { } t && Editor.TextOf(t.Text) is { } body)
        {
            Editor.Select(new TextRange(Input.TextWalk.Start(t.Text), Input.TextWalk.End(body, t.Text)));
            UpdateCaret();
        }
        else if (Editor.Selection.Cells is not null && OnlyShape is TableShape { Table: var table } s) SelectCells(s.Id, new CellRange(0, 0, table.Rows.Length - 1, table.Columns.Length - 1));
        else if (_scene is { } scene) SelectShapes([.. scene.Shapes.Where(static p => !p.Shape.Locks.HasFlag(ShapeLocks.Select)).Select(static p => p.Shape.Id)]);
    }

    // ───────────── trying out ─────────────

    /// <summary>The pointer rests on a font, color or style: the slide shows it without being changed.</summary>
    private void PreviewChoice(string id, object? value)
    {
        if (!CanEdit || _drag is not null || _math is not null) return;
        if (value is null)
        {
            EndTrying();
            return;
        }
        Action<PresentationEditor>? run = (id, value) switch
        {
            ("slides.font", string f) => e => e.Format(new TextFormat { Font = f }),
            ("slides.font.size", double s) => e => e.Format(new TextFormat { Size = s }),
            ("slides.font.color", RibbonColor v) => e => e.Format(new TextFormat { Fill = FillSpec.Of(ToObject(v, "tx1")) }),
            ("slides.object.fill", RibbonColor v) => e => e.SetFill(IsNone(v) ? FillSpec.None : FillSpec.Of(ToObject(v))),
            ("slides.object.outline", RibbonColor v) => e => e.SetLine(IsNone(v) ? LineSpec.None : new LineSpec { Fill = FillSpec.Of(ToObject(v)) }),
            ("slides.shape.style", string s) when StyleOf(s) is { } style => e => e.SetShapeStyle(style),
            ("slides.shape.change", string p) => e => e.SetGeometry(p),
            _ => null,
        };
        if (run is null) return;
        try
        {
            Try(run);
        }
        catch (SlideEditException)
        {
            // it cannot be done here: nothing is shown
        }
    }

    /// <summary>"2.accent1" of the gallery: row 1 … 7 and color.</summary>
    private static ShapeStyleSpec? StyleOf(string value) => value.Length > 2 && value[1] == '.' && value[0] is >= '1' and <= '7' ? new ShapeStyleSpec(value[2..], value[0] - '1') : null;
}
