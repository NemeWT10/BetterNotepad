using System.Globalization;
using System.Windows.Input;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.View.Objects;

namespace BetterNotepad.Word.Wpf.View;

// Every command of the ribbon ("word.*"), its state, and the keys that run them.
public sealed partial class WordView
{
    private RibbonCommands? _commands;
    private MenuHost _menu = null!;
    private FormatPainter? _painter;
    private bool _painterStays, _keepRatio = true;
    private DateTime _painterAt;
    private SelectionFormat? _format;
    private (WordDocument Document, DocRange Selection, RunProps? Pending) _formatOf;
    private WBorder _borderLine = new("single", WColor.Automatic, 4, 0);

    /// <summary>What the ribbon (or the app) runs and asks; which context tabs show comes from <see cref="Contexts"/>.</summary>
    public IRibbonCommands Commands => Connected;

    internal RibbonCommands Connected => _commands ??= Connect();

    /// <summary>Runs a command by its id, as a ribbon button does.</summary>
    public void RunCommand(string id, object? value = null) => Commands.Execute(id, value);

    /// <summary>Opens the menus and forms of the view.</summary>
    public MenuHost Menu => _menu;

    /// <summary>The ribbon tabs that belong to the selection.</summary>
    public WordContexts Contexts
    {
        get
        {
            var c = WordContexts.None;
            if (InHeader) c |= WordContexts.HeaderFooter;
            if (InTable) c |= WordContexts.Table;
            if (_math is not null) c |= WordContexts.Equation;
            else if (SelectedObject is { } o) c |= ObjectKinds.Of(o.Object) switch { ObjectKind.Picture => WordContexts.Picture, ObjectKind.Chart => WordContexts.Chart, ObjectKind.Equation => WordContexts.Equation, _ => WordContexts.Shape };
            // while its text is written the box still has its tab, as in Word
            if (InBox) c |= WordContexts.Shape;
            return c;
        }
    }

    /// <summary>The same as the names of the ribbon's context tabs.</summary>
    public IReadOnlyList<string> ContextNames
    {
        get
        {
            var now = Contexts;
            return [.. Enum.GetValues<WordContexts>().Where(c => c != WordContexts.None && now.HasFlag(c)).Select(static c => c.ToString().ToLowerInvariant())];
        }
    }

    private bool InTable => Editor.Selection.Start.Path.InTable;

    /// <summary>The formatting at the selection, worked out once per state.</summary>
    private SelectionFormat Format
    {
        get
        {
            if (_format is not null && ReferenceEquals(Document, _formatOf.Document) && Editor.Selection == _formatOf.Selection && Editor.PendingFormat == _formatOf.Pending) return _format;
            _formatOf = (Document, Editor.Selection, Editor.PendingFormat);
            return _format = Editor.GetFormat();
        }
    }

    private const ModifierKeys Ctrl = ModifierKeys.Control, Shift = ModifierKeys.Shift, Alt = ModifierKeys.Alt;

    private static readonly Dictionary<(Key, ModifierKeys), (string Id, object? Value)> Shortcuts = new()
    {
        [(Key.B, Ctrl)] = ("word.bold", null), [(Key.I, Ctrl)] = ("word.italic", null), [(Key.U, Ctrl)] = ("word.underline", null), [(Key.D, Ctrl)] = ("word.font.dialog", null),
        [(Key.OemPeriod, Ctrl | Shift)] = ("word.font.grow", null), [(Key.OemComma, Ctrl | Shift)] = ("word.font.shrink", null), [(Key.OemCloseBrackets, Ctrl)] = ("word.font.grow", null), [(Key.OemOpenBrackets, Ctrl)] = ("word.font.shrink", null),
        [(Key.OemPlus, Ctrl)] = ("word.subscript", null), [(Key.OemPlus, Ctrl | Shift)] = ("word.superscript", null), [(Key.Space, Ctrl)] = ("word.format.clear", null), [(Key.F3, Shift)] = ("word.case.next", null),
        [(Key.C, Ctrl | Shift)] = ("word.painter", null), [(Key.L, Ctrl)] = ("word.align.left", null), [(Key.E, Ctrl)] = ("word.align.center", null), [(Key.R, Ctrl)] = ("word.align.right", null), [(Key.J, Ctrl)] = ("word.align.justify", null),
        [(Key.D1, Ctrl)] = ("word.spacing.set", 1.0), [(Key.D2, Ctrl)] = ("word.spacing.set", 2.0), [(Key.D5, Ctrl)] = ("word.spacing.set", 1.5), [(Key.M, Ctrl)] = ("word.indent", null), [(Key.M, Ctrl | Shift)] = ("word.outdent", null),
        [(Key.L, Ctrl | Shift)] = ("word.bullets", null), [(Key.D8, Ctrl | Shift)] = ("word.marks", null), [(Key.Q, Ctrl)] = ("word.paragraph.clear", null), [(Key.N, Ctrl | Shift)] = ("word.style.normal", null), [(Key.K, Ctrl)] = ("word.link", null),
        [(Key.F, Ctrl)] = ("word.find", null), [(Key.H, Ctrl)] = ("word.replace", null), [(Key.G, Ctrl)] = ("word.goto", null), [(Key.F3, ModifierKeys.None)] = ("word.find.next", null), [(Key.Z, Ctrl)] = ("word.undo", null), [(Key.Y, Ctrl)] = ("word.redo", null),
        [(Key.Z, Ctrl | Shift)] = ("word.redo", null), [(Key.A, Ctrl)] = ("word.select.all", null), [(Key.X, Ctrl)] = ("word.cut", null), [(Key.C, Ctrl)] = ("word.copy", null), [(Key.V, Ctrl)] = ("word.paste", null), [(Key.V, Ctrl | Shift)] = ("word.paste.text", null),
        [(Key.Insert, Shift)] = ("word.paste", null), [(Key.Insert, Ctrl)] = ("word.copy", null), [(Key.Delete, Shift)] = ("word.cut", null), [(Key.Enter, Ctrl)] = ("word.break.page", null), [(Key.Enter, Ctrl | Shift)] = ("word.break.column", null),
        [(Key.F7, ModifierKeys.None)] = ("word.spelling.next", null), [(Key.F9, ModifierKeys.None)] = ("word.toc.update", null), [(Key.OemPlus, Alt)] = ("word.equation", null), [(Key.F2, Shift)] = ("word.comment.new", null),
        [(Key.Up, Alt | Shift)] = ("word.paragraph.up", null), [(Key.Down, Alt | Shift)] = ("word.paragraph.down", null), [(Key.Left, Alt | Shift)] = ("word.level.up", null), [(Key.Right, Alt | Shift)] = ("word.level.down", null),
        [(Key.G, Ctrl | Shift)] = ("word.count", null), [(Key.D0, Ctrl)] = ("word.zoom.100", null),
    };

    // ───────────── connecting ─────────────

    /// <summary>An editing command: a locked document says so instead of doing nothing. One that is switched off does nothing, whoever runs it (keys do not ask first).</summary>
    private void Do(string id, Action run, Func<bool>? can = null) => _commands!.Add(id, () => { if (can?.Invoke() != false && Writable()) Edit(run); }, () => CanEdit && (can?.Invoke() ?? true));

    private void Switch(string id, Action run, Func<bool?> on, Func<bool>? can = null) => _commands!.Toggle(id, () => { if (Writable()) Edit(run); }, on, () => CanEdit && (can?.Invoke() ?? true));

    private void Set<T>(string id, Action<T> run, Func<object?>? value = null, Func<bool>? can = null) =>
        _commands!.Add<T>(id, v => { if (can?.Invoke() != false && Writable()) Edit(() => run(v)); }, () => new RibbonState(CanEdit && (can?.Invoke() ?? true), false, value?.Invoke()));

    /// <summary>Opens something or looks after its own changes.</summary>
    private void Open(string id, Action run, Func<bool>? can = null) => _commands!.Add(id, () => { if (can?.Invoke() != false && Writable()) run(); }, () => CanEdit && (can?.Invoke() ?? true));

    private void Check(string id, Action<bool> set, Func<bool?> get, Func<bool>? can = null) => _commands!.Add<object>(id, v => set(v as bool? ?? get() != true), () => new RibbonState(can?.Invoke() ?? true, get()));

    /// <summary>For what Word does not allow in a text box: breaks, columns, notes, contents, comments, charts.</summary>
    private bool NoBox() => !InBox;

    private RibbonCommands Connect()
    {
        var c = _commands = new RibbonCommands { OnPreview = PreviewChoice };
        ConnectHome(c);
        ConnectInsert(c);
        ConnectLayout();
        ConnectReferences();
        ConnectReview(c);
        ConnectTable(c);
        ConnectObjects(c);
        ConnectBoxes(c);
        ConnectEquation(c);
        ConnectHeader(c);
        ConnectMenus(c);
        ConnectComfort();
        return c;
    }

    private void ConnectHome(RibbonCommands c)
    {
        Open("word.undo", () => { ForgetPaste(); Editor.Undo(); FollowCaret(); }, () => Editor.CanUndo);
        Open("word.redo", () => { ForgetPaste(); Editor.Redo(); FollowCaret(); }, () => Editor.CanRedo);
        Open("word.paste", () => Paste());
        Open("word.paste.keep", () => Paste(PasteLook.Keep));
        Open("word.paste.merge", () => Paste(PasteLook.Match));
        Open("word.paste.text", () => Paste(PasteLook.TextOnly));
        c.Add("word.cut", Cut, () => CanEdit && !Editor.Selection.IsEmpty).Add("word.copy", Copy, () => !Editor.Selection.IsEmpty);
        c.Toggle("word.painter", StartPainter, () => _painter is not null, () => CanEdit);
        Set<string>("word.font", f => Editor.Format(new TextFormat { Font = f }), () => Format.Font);
        Set<double>("word.font.size", s => Editor.Format(new TextFormat { Size = Math.Round(Math.Clamp(s, 1, 1638) * 2) / 2 }), () => Format.Size);
        Do("word.font.grow", Editor.GrowFont);
        Do("word.font.shrink", Editor.ShrinkFont);
        Set<string>("word.case.set", v => Editor.ChangeCase(v switch { "sentence" => CaseChange.Sentence, "lower" => CaseChange.Lower, "upper" => CaseChange.Upper, "title" => CaseChange.Title, _ => CaseChange.Toggle }));
        Do("word.case.next", NextCase);
        Do("word.format.clear", Editor.ClearFormatting);
        Do("word.paragraph.clear", () => Editor.FormatParagraphs(static p => new ParaProps { Style = p.Style, NumId = p.NumId, NumLevel = p.NumLevel }));
        Switch("word.bold", Editor.ToggleBold, () => Format.Bold);
        Switch("word.italic", Editor.ToggleItalic, () => Format.Italic);
        Switch("word.underline", () => Editor.ToggleUnderline(), () => Format.Underline is { } u ? u != "none" : null);
        Set<string>("word.underline.style", s => Editor.Format(new TextFormat { Underline = s }), () => Format.Underline);
        Set<RibbonColor>("word.underline.color", v => Editor.Format(new TextFormat { UnderlineColor = ToWord(v) }));
        Switch("word.strike", Editor.ToggleStrike, () => Format.Strike);
        Switch("word.subscript", Editor.ToggleSubscript, () => Format.Subscript);
        Switch("word.superscript", Editor.ToggleSuperscript, () => Format.Superscript);
        Set<string>("word.highlight", h => Editor.Format(new TextFormat { Highlight = h }), () => Format.Highlight);
        Set<RibbonColor>("word.font.color", v => Editor.Format(new TextFormat { Color = ToWord(v) }), () => Format.Color is { } w ? ToRibbon(w) : null);

        Switch("word.bullets", () => Editor.ToggleBullets(), () => Format.List is { Format: "bullet" });
        Set<string>("word.bullets.set", v => { if (v == "none") Editor.RemoveList(); else Editor.SetList(ListTemplates.Bullet(BulletOf(v))); }, () => Format.List is null ? "none" : null);
        Switch("word.numbering", () => Editor.ToggleNumbering(), () => Format.List is { Format: not "bullet" });
        Set<string>("word.numbering.set", v => { if (v == "none") Editor.RemoveList(); else if (ListTemplates.ByName(NumberOf(v)) is { } t) Editor.SetList(t); }, () => Format.List is null ? "none" : null);
        Do("word.numbering.restart", () => Editor.RestartNumbering(), () => Format.List is not null);
        Do("word.numbering.continue", Editor.ContinueNumbering, () => Format.List is not null);
        Set<string>("word.multilevel.set", SetMultilevel, () => Format.List is null ? "none" : null);
        Open("word.list.dialog", OpenListForm);
        Do("word.outdent", () => Editor.ChangeIndent(false));
        Do("word.indent", () => Editor.ChangeIndent(true));
        Do("word.sort", SortParagraphs);
        c.Toggle("word.marks", () => Change(_options with { Marks = !_options.Marks }), () => _options.Marks);
        foreach (var (id, a) in new[] { ("left", ParaAlign.Left), ("center", ParaAlign.Center), ("right", ParaAlign.Right), ("justify", ParaAlign.Justify) }) Switch("word.align." + id, () => Editor.SetAlign(a), () => Format.Align == a);
        Set<double>("word.spacing.set", v => Editor.FormatParagraphs(p => p with { Line = (int)Math.Round(v * 240), LineRule = LineRule.Auto }), () => Format.Paragraph is { LineRule: LineRule.Auto } p ? Math.Round(p.Line, 2) : null);
        Do("word.space.before.toggle", () => Editor.FormatParagraphs(p => p with { SpaceBefore = Format.Paragraph.SpaceBefore > 0 ? 0 : 240, SpaceBeforeLines = null, SpaceBeforeAuto = null }));
        Do("word.space.after.toggle", () => Editor.FormatParagraphs(p => p with { SpaceAfter = Format.Paragraph.SpaceAfter > 0 ? 0 : 160, SpaceAfterLines = null, SpaceAfterAuto = null }));
        Set<RibbonColor>("word.shading", v => Editor.FormatParagraphs(p => p with { Shading = v.Color is null ? null : new WShading("clear", WColor.Automatic, ToWord(v)) }));
        Do("word.borders", () => Editor.SetParagraphBorders(BorderSides.Bottom, _borderLine));
        Set<string>("word.borders.set", v => Editor.SetParagraphBorders(SidesOf(v), v == "none" ? null : _borderLine));
        c.Add<RibbonColor>("word.borders.color", v => _borderLine = _borderLine with { Color = ToWord(v) });
        Open("word.borders.dialog", () => OpenBorderForm(false));
        Set<string>("word.rule", _ => InsertRule());

        Set<string>("word.style", s => Editor.ApplyStyle(StyleIdOf(s)), () => Format.ParagraphStyle);
        c.Choices("word.style", StyleChoices);
        Do("word.style.normal", () => { if (Document.Styles.DefaultParagraphStyle is { } s) Editor.ApplyStyle(s); });
        Set<string>("word.style.heading", v => Editor.ApplyStyle(Editor.EnsureStyle("heading " + v)));
        Open("word.style.new", OpenNewStyleForm);
        Open("word.styles.pane", OpenStylesMenu);
        Open("word.font.dialog", OpenFontForm);
        Open("word.paragraph.dialog", OpenParagraphForm);
        c.Add("word.find", () => OpenFind(false)).Add("word.find.next", () => StepFind(1)).Add("word.find.previous", () => StepFind(-1)).Add("word.goto", OpenGoToForm);
        Open("word.replace", () => OpenFind(true));
        c.Add("word.select.all", SelectAll).Add("word.select.similar", SelectSimilar);

        // keys of the view itself
        Do("word.paragraph.up", () => MoveParagraph(-1));
        Do("word.paragraph.down", () => MoveParagraph(1));
        Do("word.level.up", () => ChangeLevel(-1));
        Do("word.level.down", () => ChangeLevel(1));
    }

    private void ConnectInsert(RibbonCommands c)
    {
        Do("word.page.blank", () => Editor.Group(EditKind.Break, () =>
        {
            Editor.InsertPageBreak();
            Editor.InsertPageBreak();
        }), NoBox);
        Do("word.page.break", Editor.InsertPageBreak, NoBox);
        Set<TableSize>("word.table.insert", s => Editor.InsertTable(s.Rows, s.Columns));
        Open("word.table.dialog", OpenTableForm);
        Do("word.table.fromtext", TableFromText, () => !Editor.Selection.IsEmpty);
        Open("word.picture", PickPicture);
        Open("word.picture.paste", () =>
        {
            if (_services.GetClipboard() is not { } d) return;
            var files = Files(d);
            if (files.Count == 0 && FirstPicture(d) is { } p) files.Add((p, ""));
            if (files.Count > 0) InsertPictures(files);
            else _services.Notify(Labels["picture.none"], false);
        });
        Set<string>("word.shape.insert", InsertShape);
        Set<string>("word.chart.insert", InsertChart, null, NoBox);
        Open("word.link", OpenLinkForm);
        Open("word.bookmark", OpenBookmarkForm);
        Open("word.crossref", OpenReferenceForm);
        Open("word.comment.new", StartComment, NoBox);
        foreach (var footer in new[] { false, true })
        {
            var id = footer ? "word.footer" : "word.header";
            Set<string>(id + ".insert", v => InsertHeader(footer, v));
            Open(id + ".edit", () => OpenHeader(CurrentPage, footer));
            Do(id + ".remove", () =>
            {
                LeaveHeader();
                Editor.RemoveHeader(footer);
            });
        }
        Set<string>("word.pagenumber.insert", InsertPageNumber);
        Open("word.pagenumber.dialog", OpenNumberForm);
        Do("word.pagenumber.remove", RemovePageNumbers);
        Do("word.textbox", () => InsertShape("textBox"));
        Set<string>("word.date.insert", f => Editor.InsertDate(f, DateTime.Now.ToString(f, Labels.Culture), updating: false));
        c.Choices("word.date.insert", () => [.. DateFormats.Select(f => new RibbonChoice(f, DateTime.Now.ToString(f, Labels.Culture)))]);
        Open("word.equation", () => InsertEquation());
        c.Add<object>("word.equation.insert", v => { if (v is int i && Writable()) InsertReadyEquation(i); }, () => new RibbonState(CanEdit));
        c.Choices("word.equation.insert", () => [.. ReadyEquations.Select((e, i) => new RibbonChoice(i, Labels.Polish ? e.Pl : e.En, EquationPicture(e.Linear)))]);
        Set<string>("word.symbol.insert", s => Editor.TypeText(s));
    }

    private void ConnectLayout()
    {
        Set<string>("word.margins.set", SetMargins, () => MarginsName(Section));
        Set<string>("word.orientation.set", SetOrientation, () => Section.PageWidth > Section.PageHeight ? "landscape" : "portrait");
        Set<string>("word.paper.set", SetPaper, () => PaperName(Section));
        Set<string>("word.columns.set", SetColumns, () => ColumnsName(Section), NoBox);
        Open("word.margins.dialog", OpenPageForm);
        Open("word.paper.dialog", OpenPageForm);
        Open("word.page.dialog", OpenPageForm);
        Open("word.columns.dialog", OpenColumnsForm, NoBox);
        Set<string>("word.hyphenation.set", v => Editor.ChangeSettings(s => s with { AutoHyphenation = v == "auto" }), () => Document.Settings.AutoHyphenation ? "auto" : "none");
        Switch("word.hyphenation.paragraph", () => SuppressHyphens(Format.Paragraph.Props.SuppressHyphens != true), () => Format.Paragraph.Props.SuppressHyphens == true);
        Open("word.hyphenation.dialog", OpenHyphenationForm);
        Do("word.break.page", Editor.InsertPageBreak, NoBox);
        Do("word.break.column", Editor.InsertColumnBreak, NoBox);
        foreach (var (id, start) in new[] { ("next", SectionStart.NextPage), ("continuous", SectionStart.Continuous), ("even", SectionStart.EvenPage), ("odd", SectionStart.OddPage) }) Do("word.break.section." + id, () => Editor.InsertSectionBreak(start), NoBox);
        Set<double>("word.indent.left", v => Editor.FormatParagraphs(p => p with { IndentStart = Twips(v), IndentStartChars = null }), () => Format.Paragraph.IndentStart);
        Set<double>("word.indent.right", v => Editor.FormatParagraphs(p => p with { IndentEnd = Twips(v), IndentEndChars = null }), () => Format.Paragraph.IndentEnd);
        Set<double>("word.space.before", v => Editor.FormatParagraphs(p => p with { SpaceBefore = Twips(v), SpaceBeforeLines = null, SpaceBeforeAuto = null }), () => Format.Paragraph.SpaceBefore);
        Set<double>("word.space.after", v => Editor.FormatParagraphs(p => p with { SpaceAfter = Twips(v), SpaceAfterLines = null, SpaceAfterAuto = null }), () => Format.Paragraph.SpaceAfter);
    }

    private void ConnectReferences()
    {
        Set<string>("word.toc.insert", v => InsertContents(v == "auto2"), null, NoBox);
        Open("word.toc.dialog", OpenContentsForm, NoBox);
        Do("word.toc.remove", RemoveContents);
        Set<string>("word.toc.level.set", SetHeadingLevel, () => Format.Paragraph.OutlineLevel is var l and < 3 ? (l + 1).ToString(CultureInfo.InvariantCulture) : "0");
        Do("word.toc.update", UpdateFields);
        Open("word.footnote", () => InsertNote(false), NoBox);
        Open("word.endnote", () => InsertNote(true), NoBox);
        _commands!.Add("word.footnote.next", StepNote).Add("word.footnote.show", ShowNotes);
        Open("word.footnote.dialog", OpenNoteForm);
        Open("word.caption", () => AddCaption());
        Do("word.tof", InsertFigureList, NoBox);
    }

    private void ConnectReview(RibbonCommands c)
    {
        c.Toggle("word.spelling", () => Change(_options with { Spelling = !_options.Spelling }), () => _options.Spelling, () => _services.Spelling is not null).Add("word.spelling.next", NextMisspelled, () => _services.Spelling is not null);
        Set<string>("word.language.set", l => Editor.Format(new TextFormat { Language = l }), () => Format.Language);
        c.Choices("word.language.set", () => [.. Proofing.Select(l => new RibbonChoice(l.Code, Labels.Polish ? l.Pl : l.En))]);
        c.Add("word.count", OpenCountForm);
        c.Add("word.comment.delete", () => { if (_chosenComment >= 0) ((CommentCard.ICommentActions)this).Delete(_chosenComment); }, () => CanEdit && _chosenComment >= 0);
        Open("word.comment.delete.all", DeleteAllComments, () => Document.Comments.Count > 0);
        c.Add("word.comment.prev", () => StepComment(-1), () => Document.Comments.Count > 0).Add("word.comment.next", () => StepComment(1), () => Document.Comments.Count > 0);
        c.Toggle("word.comment.show", () => Change(_options with { Comments = !_options.Comments }), () => _options.Comments);
        Check("word.view.ruler", v => Change(_options with { Ruler = v }), () => _options.Ruler);
        Check("word.view.marks", v => Change(_options with { Marks = v }), () => _options.Marks);
        Check("word.view.navigation", v => Change(_options with { Navigation = v }), () => _options.Navigation);
        c.Add<double>("word.zoom.set", v => Zoom = v / 100, () => RibbonState.Of(Math.Round(_surface.Zoom * 100))).Add("word.zoom.100", () => Zoom = 1).Add("word.zoom.width", () => ZoomMode = WordZoomMode.PageWidth);
        c.Add("word.zoom.page", () =>
        {
            _manyPages = false;
            ZoomMode = WordZoomMode.WholePage;
        }).Add("word.zoom.pages", () => ManyPages = !ManyPages);
        c.Toggle("word.view.light", () => Change(_options with { DarkPaper = false }), () => !_options.DarkPaper).Toggle("word.view.dark", () => Change(_options with { DarkPaper = true }), () => _options.DarkPaper);
    }

    private static readonly (string Code, string Pl, string En)[] Proofing =
    [
        ("pl-PL", "Polski", "Polish"), ("en-US", "Angielski (USA)", "English (United States)"), ("en-GB", "Angielski (Wielka Brytania)", "English (United Kingdom)"), ("de-DE", "Niemiecki", "German"), ("fr-FR", "Francuski", "French"),
        ("es-ES", "Hiszpański", "Spanish"), ("it-IT", "Włoski", "Italian"), ("cs-CZ", "Czeski", "Czech"), ("uk-UA", "Ukraiński", "Ukrainian"),
    ];

    // ───────────── colors ─────────────

    /// <summary>A color of the palette as Word writes it: theme colors keep following the theme.</summary>
    internal static WColor ToWord(RibbonColor c)
    {
        if (c.Color is not { } rgb) return WColor.Automatic;
        if (c.ThemeSlot is not { } slot) return WColor.Of(rgb);
        var name = slot switch { "lt1" => "background1", "dk1" => "text1", "lt2" => "background2", "dk2" => "text2", _ => slot };
        // Word stores the part that is left of the color, in 255ths
        return new WColor(false, rgb, name, c.Tint > 0 ? Part(1 - c.Tint) : null, c.Tint < 0 ? Part(1 + c.Tint) : null);

        static string Part(double v) => ((int)Math.Round(v * 255)).ToString("X2", CultureInfo.InvariantCulture);
    }

    internal RibbonColor ToRibbon(WColor c)
    {
        var shown = c.Resolve(Document.Theme);
        if (c.Theme is not { } name || shown is not { } rgb) return new RibbonColor(shown);
        var slot = name switch { "background1" or "light1" => "lt1", "text1" or "dark1" => "dk1", "background2" or "light2" => "lt2", "text2" or "dark2" => "dk2", _ => name };
        return new RibbonColor(rgb, slot, c.Tint is { } t ? Math.Round(1 - Part(t), 2) : c.Shade is { } s ? Math.Round(Part(s) - 1, 2) : 0);

        static double Part(string hex) => int.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var v) ? v / 255.0 : 1;
    }

    private static int Twips(double points) => (int)Math.Round(points * 20);

    // ───────────── trying out ─────────────

    /// <summary>The pointer rests on a style, font or color: the document shows it without being changed.</summary>
    private void PreviewChoice(string id, object? value)
    {
        if (!CanEdit || _drag is not null || _math is not null) return;
        if (value is null)
        {
            EndPreview();
            return;
        }
        var e = new DocumentEditor(Document, Editor.Package);
        e.Select(Editor.Selection);
        switch (id)
        {
            case "word.style" when value is string s && Document.Styles.Get(s) is not null: e.ApplyStyle(s); break;
            case "word.font" when value is string f: e.Format(new TextFormat { Font = f }); break;
            case "word.font.size" when value is double p: e.Format(new TextFormat { Size = p }); break;
            case "word.font.color" when value is RibbonColor c: e.Format(new TextFormat { Color = ToWord(c) }); break;
            case "word.highlight" when value is string h: e.Format(new TextFormat { Highlight = h }); break;
            case "word.table.style" when value is string t && InTable && Document.Styles.Get(t) is not null: e.SetTableStyle(t); break;
            default: return;
        }
        if (ReferenceEquals(e.Document, Document)) return;
        _preview = (e.Document, e.Caret);
        _trying = true;
        ShowDocument(e.Document);
    }

    private bool _trying;

    /// <summary>A list closed with Esc does not say that nothing is tried out any more: the page notices when the keyboard comes back.</summary>
    private void StopTrying()
    {
        if (!_trying) return;
        _trying = false;
        if (_drag is null && _math is null) EndPreview();
    }

    // ───────────── format painter ─────────────

    private void StartPainter()
    {
        if (_painter is not null)
        {
            // a second click right after the first keeps it on
            if (!_painterStays && (DateTime.UtcNow - _painterAt).TotalMilliseconds < 600) _painterStays = true;
            else StopPainter();
            return;
        }
        if (!Writable()) return;
        _painter = Editor.CopyFormat();
        _painterAt = DateTime.UtcNow;
        _painterStays = false;
        RaiseState();
    }

    private void PaintFormat()
    {
        if (_painter is not { } p) return;
        // a click without dragging means the word
        if (Editor.Selection.IsEmpty) Select(WordAt(Editor.Caret));
        Edit(() => Editor.PasteFormat(p));
        if (!_painterStays) StopPainter();
    }

    private void StopPainter()
    {
        _painter = null;
        _painterStays = false;
        RaiseState();
    }

    private DocRange WordAt(DocPosition at)
    {
        var (a, b) = TextNavigator.WordAt(Document.ParagraphAt(at).Text, at.Offset);
        return new DocRange(at.At(a), at.At(b));
    }

    // ───────────── paragraphs ─────────────

    private void NextCase()
    {
        if (Editor.Selection.IsEmpty)
        {
            var word = WordAt(Editor.Caret);
            if (word.IsEmpty) return;
            Editor.Select(word);
        }
        var letters = string.Concat(Document.PartsOf(Editor.Selection).Select(static p => p.Paragraph.Text[p.From..p.To])).Where(char.IsLetter).ToList();
        if (letters.Count == 0) return;
        // lower → Capitalized → UPPER → lower
        Editor.ChangeCase(letters.TrueForAll(char.IsLower) ? letters.Count > 1 ? CaseChange.Title : CaseChange.Upper : letters.TrueForAll(char.IsUpper) ? CaseChange.Lower : CaseChange.Upper);
    }

    /// <summary>The selected paragraphs change places with the one above or below.</summary>
    private void MoveParagraph(int by)
    {
        var r = Editor.Selection;
        if (r.Start.Path.Container != r.End.Path.Container) return;
        int first = r.Start.Path.Last, last = r.End.Path.Last;
        if (last > first && r.End.Offset == 0) last--;
        var blocks = Document.Container(r.Story, r.Start.Path.Container);
        var to = by < 0 ? first - 1 : last + 1;
        if (to < 0 || to >= blocks.Count || blocks[to] is not Paragraph other) return;
        for (var i = first; i <= last; i++)
            if (blocks[i] is not Paragraph) return;
        // the neighbor goes to the other side: that is the same, and the selection stays one piece
        Editor.Group(EditKind.Move, () =>
        {
            var fragment = Editor.Copy(new DocRange(At(to, 0), At(to, other.Text.Length)));
            if (by < 0)
            {
                Editor.Select(At(last, ((Paragraph)blocks[last]).Text.Length));
                Editor.InsertParagraph();
                Fill(fragment);
                Editor.Delete(new DocRange(At(to, 0), At(to + 1, 0)), EditKind.Move);
            }
            else
            {
                Editor.Delete(new DocRange(At(last, ((Paragraph)blocks[last]).Text.Length), At(to, other.Text.Length)), EditKind.Move);
                Editor.Select(At(first, 0));
                Editor.InsertParagraph();
                Editor.Select(At(first, 0));
                Fill(fragment);
            }
            Editor.Select(new DocRange(Moved(r.Anchor), Moved(r.Focus)));
        });

        DocPosition At(int block, int offset) => new(r.Story, r.Start.Path.WithLast(block), offset);

        DocPosition Moved(DocPosition p) => p with { Path = p.Path.WithLast(p.Path.Last + by) };

        void Fill(WordFragment f)
        {
            Editor.FormatParagraphs(_ => other.Props);
            if (other.Text.Length > 0) Editor.Paste(f);
        }
    }

    /// <summary>Alt+Shift+Left / Right: heading level or list level, plain text gets an indent.</summary>
    private void ChangeLevel(int by)
    {
        var f = Format.Paragraph;
        if (f.OutlineLevel < 9 && Document.Styles.Get(f.StyleId)?.Name.StartsWith("heading ", StringComparison.OrdinalIgnoreCase) == true) Editor.ApplyStyle(Editor.EnsureStyle("heading " + Math.Clamp(f.OutlineLevel + 1 + by, 1, 9)));
        else if (f.NumId > 0) Editor.ChangeListLevel(by);
        else Editor.ChangeIndent(by > 0);
    }

    private void SortParagraphs()
    {
        if (InTable)
        {
            SortRows();
            return;
        }
        var parts = Document.PartsOf(Editor.Selection);
        if (parts.Count < 2) return;
        var container = parts[0].Path.Container;
        for (var i = 0; i < parts.Count; i++)
            if (parts[i].Path.Container != container || parts[i].Path.Last != parts[0].Path.Last + i) return;
        var order = parts.OrderBy(static p => p.Paragraph.Text, NaturalOrder(Labels.Culture)).ToList();
        // sorted already: the other way round
        if (order.SequenceEqual(parts)) order.Reverse();
        var story = Editor.Selection.Story;
        Editor.Group(EditKind.Move, () =>
        {
            var copies = order.ConvertAll(p => Editor.Copy(new DocRange(new DocPosition(story, p.Path, 0), new DocPosition(story, p.Path, p.Paragraph.Text.Length))));
            for (var i = parts.Count - 1; i >= 0; i--)
            {
                var at = new DocPosition(story, parts[i].Path, 0);
                Editor.Select(new DocRange(at, at.At(parts[i].Paragraph.Text.Length)));
                Editor.FormatParagraphs(_ => order[i].Paragraph.Props);
                if (order[i].Paragraph.Text.Length == 0) Editor.DeleteSelection();
                else Editor.Paste(copies[i]);
            }
            Editor.Select(new DocRange(new DocPosition(story, parts[0].Path, 0), new DocPosition(story, parts[^1].Path, order[^1].Paragraph.Text.Length)));
        });
    }

    /// <summary>Numbers by value, words in the order of the language.</summary>
    internal static IComparer<string> NaturalOrder(CultureInfo culture) => Comparer<string>.Create((a, b) =>
    {
        bool x = double.TryParse(a.Trim(), NumberStyles.Any, culture, out var p), y = double.TryParse(b.Trim(), NumberStyles.Any, culture, out var q);
        return x && y ? p.CompareTo(q) : x != y ? x ? -1 : 1 : culture.CompareInfo.Compare(a.Trim(), b.Trim(), CompareOptions.IgnoreCase);
    });

    /// <summary>Text with the formatting of the selection: marked like search results, to step through with F3.</summary>
    private void SelectSimilar()
    {
        var at = Editor.Selection.Start;
        var p = Document.ParagraphAt(at);
        var want = p.PropsAt(at.Offset);
        var found = new List<DocRange>();
        foreach (var (path, q) in Document.Paragraphs(at.Story))
        {
            var from = 0;
            foreach (var run in q.Runs)
            {
                if (run.Props == want && q.Props.Style == p.Props.Style) found.Add(new DocRange(new DocPosition(at.Story, path, from), new DocPosition(at.Story, path, run.End)));
                from = run.End;
            }
        }
        _found = found;
        _foundIn = Document;
        _at = found.FindIndex(r => at >= r.Start && at < r.End);
        _surface.RedrawOver();
        _services.Notify(Labels.Count("find.results", found.Count), false);
    }
}
