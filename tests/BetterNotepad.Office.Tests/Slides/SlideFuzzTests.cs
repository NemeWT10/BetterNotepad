using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>Random edits: whatever is done in whatever order, the file stays whole, is read back as it was, and undo leads to the start.</summary>
public sealed class SlideFuzzTests(Xunit.Abstractions.ITestOutputHelper output)
{
    private static readonly string[] Words = ["Zażółć gęślą jaźń", "a", " ", "Two\nlines", "<&>\"'", "😀 smile", "tab\there", "break\vhere", "The quick brown fox"];
    private static readonly string[] Presets = ["rect", "ellipse", "roundRect", "rightArrow", "star5", "flowChartDecision", "wedgeRectCallout", "cube"];

    /// <summary>BN_SLIDES_FUZZ: so many times as many sequences, for a thorough run.</summary>
    private static int More => int.TryParse(Environment.GetEnvironmentVariable("BN_SLIDES_FUZZ"), out var n) ? n : 1;

    public static TheoryData<string, int> Cases()
    {
        var data = new TheoryData<string, int>();
        for (var seed = 1; seed <= 6 * More; seed++) data.Add("", seed);
        foreach (var f in SlideSamples.CorpusFiles())
            for (var seed = 1; seed <= 2 * More; seed++) data.Add(f, seed);
        return data;
    }

    [Theory, MemberData(nameof(Cases))]
    public void AnythingCanBeUndoneAndSaved(string path, int seed)
    {
        using var package = path.Length == 0 ? NewPresentation.Create(seed % 2 == 0 ? "pl-PL" : "en-US") : OfficePackage.Open(File.ReadAllBytes(path));
        var editor = new PresentationEditor(PresentationReader.Read(package), package);
        var start = SlideDump.Of(editor.Presentation);
        var random = new Random(seed);
        var done = new List<string>();
        try
        {
            for (var i = 0; i < 100; i++)
            {
                done.Add(Step(editor, random));
                if (i % 20 == 19) SlideDump.RoundTrip(editor);
            }
            var end = SlideDump.Of(editor.Presentation);
            Handout.Give($"fuzz-{(path.Length == 0 ? "new" : Path.GetFileNameWithoutExtension(path))}-{seed}", SlideDump.RoundTrip(editor));
            var steps = 0;
            while (editor.Undo()) steps++;
            Assert.Equal(start, SlideDump.Of(editor.Presentation));
            Assert.False(editor.IsModified);
            while (editor.Redo()) steps--;
            Assert.Equal(0, steps);
            Assert.Equal(end, SlideDump.Of(editor.Presentation));
        }
        catch
        {
            output.WriteLine(string.Join('\n', done.TakeLast(25)));
            throw;
        }
    }

    private SlideFragment? _copied;
    private PresentationEditor? _other;

    /// <summary>A second presentation to paste from; it is only read.</summary>
    private PresentationEditor Other
    {
        get
        {
            if (_other is not null) return _other;
            var package = SlideSamples.CorpusFiles().FirstOrDefault(static f => f.Contains("09-themes", StringComparison.Ordinal)) is { } f ? OfficePackage.Open(File.ReadAllBytes(f)) : NewPresentation.Create("pl-PL");
            return _other = new PresentationEditor(PresentationReader.Read(package), package);
        }
    }

    private string Step(PresentationEditor e, Random r)
    {
        var steps = Steps(e, r);
        var (name, act) = steps[r.Next(steps.Count)];
        try
        {
            act();
            return $"{name} → {e.Selection.Page[(e.Selection.Page.LastIndexOf('/') + 1)..]} [{string.Join(',', e.Selection.Shapes)}] {e.Selection.Text}";
        }
        catch (SlideEditException x)
        {
            return $"{name}: {x.Problem}";
        }
    }

    private static T Any<T>(Random r, IReadOnlyList<T> list) => list[r.Next(list.Count)];

    private static ShapeBox Box(PresentationEditor e, Random r)
    {
        var (w, h) = e.Presentation.SlideSize;
        return new ShapeBox(r.NextInt64(-w / 10, w), r.NextInt64(-h / 10, h), r.NextInt64(1, w / 2), r.NextInt64(1, h / 2));
    }

    private List<(string, Action)> Steps(PresentationEditor e, Random r)
    {
        var page = e.Page!;
        var shapes = page.AllShapes().ToList();
        var texts = PresentationEditor.TextsOf(page).ToList();
        var steps = new List<(string, Action)>
        {
            ("page", () => e.SelectPage(Any(r, e.Presentation.Slides).Part)),
            ("shape", () => e.AddShape(Any(r, Presets), Box(e, r))),
            ("text box", () => { e.AddTextBox(Box(e, r) with { Height = 0 }); e.TypeText(Any(r, Words)); }),
        };
        var layouts = e.Presentation.Masters.SelectMany(static m => m.Layouts).ToList();
        steps.Add(("new slide", () => e.AddSlide(r.Next(e.Presentation.Slides.Length + 1), Any(r, layouts).Part)));
        steps.Add(("select slides", () => e.SelectSlides([.. e.Presentation.Slides.OrderBy(_ => r.Next()).Take(r.Next(1, 4)).Select(static s => s.Part)])));
        steps.Add(("duplicate slides", () => { if (e.Presentation.Slides.Length < 40) e.DuplicateSlides(); }));
        steps.Add(("move slides", () => e.MoveSlides(r.Next(e.Presentation.Slides.Length + 1))));
        steps.Add(("delete slides", e.DeleteSlides));
        steps.Add(("hide slides", () => e.HideSlides(r.Next(2) == 0)));
        steps.Add(("layout", () => e.SetLayout(Any(r, layouts).Part)));
        steps.Add(("reset", e.ResetSlides));
        steps.Add(("section", () => e.AddSection(r.Next(e.Presentation.Slides.Length + 1), Any(r, Words).Replace('\n', ' ').Replace('\v', ' '))));
        if (!e.Presentation.Sections.IsEmpty)
        {
            steps.Add(("remove section", () => e.RemoveSection(Any(r, e.Presentation.Sections).Id, r.Next(3) == 0)));
            steps.Add(("move section", () => e.MoveSection(Any(r, e.Presentation.Sections).Id, r.Next(5))));
        }
        if (shapes.Count > 0)
        {
            steps.Add(("select", () => e.SelectShapes(Any(r, shapes).Id)));
            steps.Add(("select more", () => e.SelectShapes([.. shapes.OrderBy(_ => r.Next()).Take(r.Next(2, 5)).Select(static s => s.Id)])));
            steps.Add(("group", () => { e.SelectShapes([.. shapes.OrderBy(_ => r.Next()).Take(r.Next(2, 5)).Select(static s => s.Id)]); e.GroupShapes(); }));
            steps.Add(("move a member", () => { if (shapes.Where(s => page.GroupsAround(s.Id).Count > 0).ToList() is { Count: > 0 } members) { e.SelectShapes(Any(r, members).Id); e.MoveShapes(r.Next(-300000, 300000), 100000); } }));
            steps.Add(("connector", () => e.AddConnector(Any(r, new[] { "line", "bentConnector3", "curvedConnector3" }), (0, 0), (1000000, 1000000), new Glue(Any(r, shapes).Id, r.Next(4)), r.Next(2) == 0 ? new Glue(Any(r, shapes).Id, r.Next(4)) : null)));
        }
        if (r.Next(3) == 0) WholeDeck();
        steps.Add(("transition", () => e.SetTransition(r.Next(4) == 0 ? null : new BetterNotepad.Slides.Timing.Transition { Kind = (BetterNotepad.Slides.Timing.TransitionKind)r.Next(20), Duration = r.Next(1, 8) * 250, OnClick = r.Next(2) == 0, After = r.Next(2) == 0 ? 3000 : null }, r.Next(6) == 0)));
        if (e.Page is Slide { Timing.IsReadable: true } moving)
        {
            var gallery = BetterNotepad.Slides.Timing.EffectGallery.All;
            var start = (BetterNotepad.Slides.Timing.EffectStart)r.Next(3);
            if (!e.Selection.Shapes.IsEmpty) steps.Add(("animate", () => e.AddEffect(Any(r, gallery), start: start, byParagraph: r.Next(2) == 0)));
            if (moving.Timing.Effects.Length is var n and > 0)
            {
                steps.Add(("change effect", () => e.ChangeEffect(r.Next(n), new EffectChange { Start = start, Duration = r.Next(1, 9) * 300, Delay = r.Next(3) * 100, Repeat = r.Next(1, 4) })));
                steps.Add(("other effect", () => e.ReplaceEffect(r.Next(n), Any(r, gallery))));
                steps.Add(("move effect", () => e.MoveEffect(r.Next(n), r.Next(n))));
                steps.Add(("no effect", () => e.RemoveEffects([r.Next(n), r.Next(n)])));
            }
        }
        steps.Add(("copy", () => { if (e.Copy() is { } c) _copied = c; }));
        steps.Add(("cut", () => { if (e.Cut() is { } c) _copied = c; }));
        steps.Add(("paste", () => { if (_copied is { } c && e.Presentation.Slides.Length < 40) e.Paste(c, new PasteOptions { Language = r.Next(3) == 0 ? "pl-PL" : null }); }));
        steps.Add(("link", () => e.SetLink(r.Next(3) == 0 ? null : r.Next(2) == 0 ? new LinkSpec { Address = "https://example.org/?q=" + r.Next(9), Tip = "\"tip\"" } : new LinkSpec { Slide = Any(r, e.Presentation.Slides).Part })));
        steps.Add(("painter", () => { var p = e.CopyFormat(); if (shapes.Count > 0) e.SelectShapes(Any(r, shapes).Id); e.PasteFormat(p); }));
        steps.Add(("notes", () => { if (e.Page is Slide s) { e.EnsureNotes(s.Part); e.TypeText(Any(r, Words)); } }));
        steps.Add(("comment", () => { if (e.Page is Slide s) e.AddComment(s.Part, Any(r, Words), "Autor Testowy", "AT", shape: shapes.Count > 0 && r.Next(2) == 0 ? Any(r, shapes).Id : null); }));
        if (e.Page is Slide { Comments.IsEmpty: false } commented)
        {
            var c = Any(r, commented.Comments);
            steps.Add(("reply", () => e.ReplyToComment(commented.Part, c.Id, Any(r, Words), "Second Person", "SP")));
            steps.Add(("resolve", () => e.ResolveComment(commented.Part, c.Id, r.Next(2) == 0)));
            steps.Add(("no comment", () => e.DeleteComment(commented.Part, c.Id)));
        }
        steps.Add(("table", () => e.AddTable(r.Next(1, 5), r.Next(1, 5))));
        steps.Add(("picture", () => e.AddPicture(TestPicture.Png(r.Next(1, 300), r.Next(1, 300)), r.Next(2) == 0 ? Box(e, r) : null)));
        steps.Add(("film", () => e.AddMedia(new MediaData([1, 2, 3], ".mp4", true, TestPicture.Png(32, 18)) { PlaysAtOnce = r.Next(2) == 0, Length = 2000 })));
        if (shapes.OfType<PictureShape>().FirstOrDefault(static s => s.Media is not null) is { } media)
            steps.Add(("media", () => e.ChangeMedia(media.Id, new MediaChange { Start = (MediaStart)r.Next(3), Volume = r.Next(5) / 4.0, Loops = r.Next(2) == 0, Hidden = r.Next(2) == 0, AcrossSlides = r.Next(2) == 0, FullScreen = r.Next(2) == 0, Muted = r.Next(2) == 0 })));
        steps.Add(("chart", () => e.AddChart(new BetterNotepad.Office.Charts.ChartSpec { Kind = (BetterNotepad.Office.Charts.ChartKind)r.Next(9) })));
        foreach (var t in shapes.OfType<TableShape>())
        {
            CellRange Some() => CellRange.Between(r.Next(t.Table.Rows.Length), r.Next(t.Table.Columns.Length), r.Next(t.Table.Rows.Length), r.Next(t.Table.Columns.Length));
            void In(Action act)
            {
                e.SelectCells(t.Id, Some());
                act();
            }
            steps.Add(("rows", () => In(() => e.InsertRows(r.Next(2) == 0, r.Next(1, 3)))));
            steps.Add(("columns", () => In(() => e.InsertColumns(r.Next(2) == 0))));
            steps.Add(("no rows", () => In(e.DeleteRows)));
            steps.Add(("no columns", () => In(e.DeleteColumns)));
            steps.Add(("merge", () => In(e.MergeCells)));
            steps.Add(("split", () => In(() => e.SplitCells(r.Next(1, 4), r.Next(1, 4)))));
            steps.Add(("borders", () => In(() => e.SetCellBorders((CellBorders)r.Next(256), new LineSpec { Width = r.Next(1, 5) }))));
            steps.Add(("cell fill", () => In(() => e.SetCellFill(FillSpec.Of(new ObjectColor(null, "accent3"))))));
            steps.Add(("cell text", () => In(() => e.Format(new TextFormat { Size = 11 }))));
            steps.Add(("clear cells", () => In(() => e.DeleteSelection())));
            steps.Add(("table style", () => In(() => e.SetTableStyle(Any(r, BetterNotepad.Slides.Resolve.TableStyles.All).Id))));
        }
        if (shapes.OfType<PictureShape>().Select(static x => x.Id).ToList() is { Count: > 0 } pictures)
        {
            steps.Add(("other picture", () => e.ReplacePicture(Any(r, pictures), TestPicture.Png(50, 90, (byte)r.Next(256)), r.Next(2) == 0)));
            steps.Add(("crop", () => e.CropPicture(Any(r, pictures), 0.1, 0.2, 0, 0.3)));
            steps.Add(("adjust", () => e.AdjustPicture(Any(r, pictures), 0.2, null, Any(r, new[] { "none", "sepia", "washout", "accent2" }), r.Next(2) * 0.5)));
            steps.Add(("reset picture", () => e.ResetPicture(Any(r, pictures), r.Next(2) == 0)));
        }
        if (shapes.OfType<ChartShape>().Where(c => e.ChartPart(c.Id) is not null).Select(static x => x.Id).ToList() is { Count: > 0 } charts)
        {
            steps.Add(("chart title", () => e.ChangeChart(Any(r, charts), c => c.SetTitle(Any(r, Words).Replace('\v', ' ')))));
            steps.Add(("chart data", () => { var id = Any(r, charts); var cells = e.ChartCells(id); if (cells.Length > 3) { cells[1, 1] = r.Next(100) / 4.0; e.SetChartCells(id, cells); } }));
        }
        if (!e.Selection.Shapes.IsEmpty)
        {
            steps.Add(("move", () => e.MoveShapes(r.Next(-900000, 900000), r.Next(-900000, 900000))));
            steps.Add(("boxes", () => e.SetBoxes(e.Selection.Shapes.ToDictionary(static i => i, i => Box(e, r) with { Rotation = r.Next(0, 360) }))));
            steps.Add(("rotate", () => e.RotateShapes(r.Next(-180, 180))));
            steps.Add(("flip", () => e.FlipShapes(r.Next(2) == 0)));
            steps.Add(("align", () => e.AlignShapes((AlignKind)r.Next(6), r.Next(2) == 0)));
            steps.Add(("distribute", () => e.DistributeShapes(r.Next(2) == 0, r.Next(2) == 0)));
            steps.Add(("order", () => e.OrderShapes((OrderMove)r.Next(4))));
            steps.Add(("order at", () => e.OrderShape(e.Selection.Shapes[0], r.Next(8))));
            steps.Add(("ungroup", e.UngroupShapes));
            steps.Add(("duplicate", () => e.DuplicateShapes(200000, 200000)));
            steps.Add(("delete", () => e.DeleteSelection()));
            steps.Add(("fill", () => e.SetFill(FillSpec.Of(new ObjectColor(null, "accent" + r.Next(1, 7), r.Next(-5, 6) / 10.0), r.Next(2) * 0.4))));
            steps.Add(("line", () => e.SetLine(new LineSpec { Width = r.Next(1, 9), Dash = Any(r, new[] { "solid", "dash", "sysDot" }), End = new ArrowHead(ArrowKind.Triangle, 1, 2) })));
            steps.Add(("effects", () => e.SetEffects(r.Next(3) == 0 ? EffectSpec.None : new EffectSpec { Shadow = new ShadowSpec(new ObjectColor(Rgba.Black), 0.5, 4, 3, 45), SoftEdge = r.Next(5) })));
            steps.Add(("style", () => e.SetShapeStyle(new ShapeStyleSpec("accent" + r.Next(1, 7), r.Next(7)))));
            steps.Add(("geometry", () => e.SetGeometry(Any(r, Presets))));
            steps.Add(("name", () => e.SetName(e.Selection.Shapes[0], Any(r, Words).Replace('\n', ' ').Replace('\v', ' '))));
            steps.Add(("hide", () => e.SetHidden(e.Selection.Shapes[0], r.Next(2) == 0)));
            steps.Add(("body", () => e.FormatBody(new BodyFormat { Anchor = Any(r, new[] { "t", "ctr", "b" }), Left = r.Next(20), Autofit = (AutofitKind)r.Next(3), Columns = r.Next(1, 4) })));
        }
        if (texts.Count > 0)
        {
            steps.Add(("caret", Caret));
            steps.Add(("select text", Text));
            steps.Add(("type", () => { Text(); e.TypeText(Any(r, Words)); }));
            steps.Add(("enter", () => { Caret(); e.InsertParagraph(); }));
            steps.Add(("back", () => { Caret(); e.Backspace(r.Next(2) == 0); }));
            steps.Add(("forward", () => { Caret(); e.DeleteForward(r.Next(2) == 0); }));
            steps.Add(("delete text", () => { Text(); e.DeleteSelection(); }));
            steps.Add(("format", () => { Text(); e.Format(new TextFormat { Bold = r.Next(2) == 0, Size = r.Next(8, 60), Fill = FillSpec.Of(new ObjectColor(Rgba.Parse("336699"))), Font = Any(r, new[] { "Arial", "+mj-lt" }) }); }));
            steps.Add(("bold", () => { Text(); e.ToggleBold(); }));
            steps.Add(("grow", () => { Text(); e.GrowFont(); }));
            steps.Add(("clear", () => { Text(); e.ClearFormatting(); }));
            steps.Add(("case", () => { Text(); e.ChangeCase((CaseChange)r.Next(5)); }));
            steps.Add(("bullets", () => { Text(); e.ToggleBullets(); }));
            steps.Add(("numbers", () => { Text(); e.ToggleNumbering(); }));
            steps.Add(("level", () => { Text(); e.ChangeLevel(r.Next(-1, 2)); }));
            steps.Add(("paragraphs", () => { Text(); e.FormatParagraphs(new ParagraphFormat { Align = (TextAlign)r.Next(4), Before = TextSpacing.Points(r.Next(12)), LineSpacing = TextSpacing.Share(1.2) }); }));
            steps.Add(("field", () => { Caret(); e.InsertField(Any(r, new[] { "slidenum", "datetime1" })); }));
            steps.Add(("equation", () => { Caret(); e.InsertEquation("<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>", r.Next(2) == 0); }));
        }
        return steps;

        // what changes everything is rarer
        void WholeDeck()
        {
            steps.Add(("replace", () => e.ReplaceAll(new FindOptions(Any(r, new[] { "a", "The", "ę" })), Any(r, Words).Replace('\n', ' '))));
            steps.Add(("language", () => e.SetLanguageEverywhere(Any(r, new[] { "pl-PL", "en-GB" }))));
            steps.Add(("font", () => e.ReplaceFont(Any(r, new[] { "Arial", "Calibri", "Aptos" }), Any(r, new[] { "Verdana", "Georgia" }))));
            steps.Add(("background", () => e.SetBackground(r.Next(3) switch { 0 => null, 1 => FillSpec.Of(new ObjectColor(null, "accent" + r.Next(1, 7))), _ => new PictureFillSpec(TestPicture.Png(30, 20)) })));
            steps.Add(("background for all", () => e.SetBackgroundForAll(FillSpec.Of(new ObjectColor(null, "bg2")))));
            steps.Add(("master shapes", () => e.ShowMasterShapes(r.Next(2) == 0)));
            steps.Add(("theme", () => { var t = Any(r, ThemeGallery.All); e.SetTheme(t.ToXml(r.Next(t.Variants.Length))); }));
            steps.Add(("size", () => e.SetSlideSize(Any(r, new long[] { 9144000, 12192000 }), 6858000, (SizeScaling)r.Next(3))));
            steps.Add(("footers", () => e.SetHeaderFooter(new HeaderFooter { Number = r.Next(2) == 0, Footer = r.Next(2) == 0, FooterText = Any(r, Words), Date = r.Next(2) == 0, DateType = r.Next(2) == 0 ? "datetime1" : null, DateText = "Today" }, r.Next(2) == 0, r.Next(2) == 0)));
            steps.Add(("numbers", () => e.SetNumbersStartAfterTitle(r.Next(2) == 0)));
            steps.Add(("copy layout", () => { var front = e.Selection.Page; e.DuplicateLayout(Any(r, layouts).Part); e.SelectPage(front); }));
            steps.Add(("show", () => e.SetShow(e.Presentation.Show with { Loop = r.Next(2) == 0, UseTimings = r.Next(2) == 0, WithoutAnimation = r.Next(2) == 0, Mode = Any(r, new[] { "present", "browse", "kiosk" }), Range = r.Next(2) == 0 ? (r.Next(1, 9), r.Next(1, 9)) : null })));
            steps.Add(("work on a layout", () =>
            {
                var front = e.Selection.Page;
                if (r.Next(2) == 0) e.AddLayout(Any(r, layouts).Part);
                else e.SelectPage(Any(r, layouts).Part);
                e.SetLayoutTitle(r.Next(2) == 0);
                e.SetLayoutFooters(r.Next(2) == 0);
                e.AddPlaceholder(Any(r, new[] { "obj", "body", "pic", "chart", "tbl", "media" }), Box(e, r), r.Next(3) == 0);
                e.SelectPage(front);
            }));
            steps.Add(("delete layout", () => e.DeleteLayout(Any(r, layouts).Part)));
            steps.Add(("from another deck", () =>
            {
                if (e.Presentation.Slides.Length > 40) return;
                var source = Other;
                source.SelectSlides([Any(r, source.Presentation.Slides).Part]);
                if (r.Next(2) == 0) source.SelectShapes([.. source.Page!.Shapes.Select(static s => s.Id)]);
                if (source.Copy() is { } c) e.Paste(c, new PasteOptions { Look = (PasteLook)r.Next(2) });
            }));
        }

        TextPosition Place(TextRef t, TextBody b)
        {
            var p = r.Next(b.Paragraphs.Length);
            return new TextPosition(t, p, r.Next(b.Paragraphs[p].Length + 1));
        }

        void Caret()
        {
            var (t, b) = Any(r, texts);
            e.Select(Place(t, b));
        }

        void Text()
        {
            var (t, b) = Any(r, texts);
            e.Select(new TextRange(Place(t, b), Place(t, b)));
        }
    }

    /// <summary>
    /// Compares what we wrote (BN_SLIDES_OUT) with the copies PowerPoint made of it (BN_SLIDES_COPY): a silent repair loses shapes or text.
    /// </summary>
    [Fact]
    public void PowerPointsCopiesHoldTheSame()
    {
        if (Environment.GetEnvironmentVariable("BN_SLIDES_OUT") is not { } ours || Environment.GetEnvironmentVariable("BN_SLIDES_COPY") is not { } copies || !Directory.Exists(copies)) return;
        var bad = new List<string>();
        var files = Directory.GetFiles(copies, "*.p*");
        foreach (var copy in files)
        {
            using OfficePackage a = OfficePackage.Open(File.ReadAllBytes(Directory.GetFiles(ours, Path.GetFileNameWithoutExtension(copy) + ".*")[0])), b = OfficePackage.Open(File.ReadAllBytes(copy));
            Presentation x = PresentationReader.Read(a), y = PresentationReader.Read(b);
            if (x.Slides.Length != y.Slides.Length) bad.Add($"{Path.GetFileName(copy)}: {x.Slides.Length} slides, PowerPoint has {y.Slides.Length}");
            for (var i = 0; i < Math.Min(x.Slides.Length, y.Slides.Length); i++)
            {
                string p = Describe(x.Slides[i]), q = Describe(y.Slides[i]);
                if (p != q) bad.Add($"{Path.GetFileName(copy)} slide {i + 1}:\n  ours  {p}\n  theirs {q}");
            }
        }
        output.WriteLine($"{files.Length} files compared");
        Assert.True(bad.Count == 0, string.Join('\n', bad.Take(10)));

        static string Describe(Slide s) => string.Join(" | ", s.AllShapes().Select(static x => $"{x.Id} {x.GetType().Name} {(x is AutoShape { Text: { } text } ? Words(text) : "")}{(x is TableShape { Table: var t } ? string.Join('/', t.Rows.SelectMany(static r => r.Cells).Select(static c => Words(c.Text))) : "")}"));

        // PowerPoint brings fields up to date and makes one equation of two that touch
        static string Words(TextBody body) => System.Text.RegularExpressions.Regex.Replace(string.Join('¶', body.Paragraphs.Select(static p => string.Concat(p.Text.Select((c, i) => c == TextParagraph.Object ? $"[{(p.ObjectAt(i) as FieldObject)?.Type ?? p.ObjectAt(i)?.GetType().Name}]" : c == '\n' ? "↵" : c.ToString())))), @"(\[EquationObject\])+", "$1");
    }
}
