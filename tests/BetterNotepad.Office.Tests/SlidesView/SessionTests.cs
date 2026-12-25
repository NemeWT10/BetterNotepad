using System.Globalization;
using System.Text;
using System.Windows;
using System.Windows.Input;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;
using BetterNotepad.Slides.Wpf.View;
using Xunit.Abstractions;

namespace BetterNotepad.Office.Tests.SlidesViews;

/// <summary>
/// Whole sessions: many mixed steps through the view, chosen by chance but the same every time, then the deck is saved, opened again and
/// compared. BN_SLIDES_SESSIONS = a folder: the files stay in its "pptx" for PowerPoint, and what PowerPoint made of them (its own copies
/// in "copies") is compared by <see cref="PowerPoint_read_the_same"/>.
/// </summary>
public sealed class SessionTests(ITestOutputHelper output)
{
    private const int Steps = 48;

    private static string? Out => Environment.GetEnvironmentVariable("BN_SLIDES_SESSIONS") is { Length: > 0 } d ? d : null;

    private static readonly string[] Words = ["zażółć", "gęślą", "jaźń", "raport", "plan", "wynik", "zespół", "kwartał", "budżet", "łódź", "pomiar", "wniosek"];

    /// <summary>One user with a view and a die.</summary>
    private sealed class User(SlidesHarness h, int seed)
    {
        private readonly Random _r = new(seed);

        public int Next(int n) => _r.Next(n);

        public T Any<T>(IReadOnlyList<T> of) => of[_r.Next(of.Count)];

        public string Say(int words) => string.Join(' ', Enumerable.Range(0, words).Select(_ => Any(Words)));

        private void Run(string id, object? value = null) => h.View.RunCommand(id, value);

        private void Choice(string id) => Run(id, Any(h.View.Commands.Choices(id)).Value);

        private void Free()
        {
            h.View.SelectShapes([]);
            h.View.FocusDocument();
        }

        private List<Shape> Shapes(Func<Shape, bool>? which = null) => [.. h.View.Front!.Shapes.Where(s => s.Placeholder is not { IsFooter: true } && (which?.Invoke(s) ?? true))];

        /// <summary>Goes to a slide that has enough of them, when the one in front has not.</summary>
        private bool Find(Func<Shape, bool> which, int count = 1)
        {
            if (Shapes(which).Count >= count) return true;
            var slides = Enumerable.Range(0, h.Document.Slides.Length).Where(i => h.Document.Slides[i].Shapes.Count(s => s.Placeholder is not { IsFooter: true } && which(s)) >= count).ToList();
            if (slides.Count == 0) return false;
            Free();
            h.View.GoToSlide(Any(slides));
            return true;
        }

        private bool Pick(Func<Shape, bool> which)
        {
            if (!Find(which) || Shapes(which) is not { Count: > 0 } list) return false;
            h.View.Choose(Any(list).Id, false);
            return h.Selected.Length == 1;
        }

        private static bool HasText(Shape s) => s is AutoShape { Text.IsEmpty: false };

        private bool Write()
        {
            if (!Find(HasText) || Shapes(HasText) is not { Count: > 0 } list) return false;
            h.View.WriteIn(Any(list).Id);
            return h.Editor.Selection.Text is not null;
        }

        /// <summary>The form that was opened, with some values changed.</summary>
        private void Accept(params (string Key, object Value)[] changes)
        {
            var form = h.View.LastForm!;
            var v = form.AllFields.Where(static f => f.Key.Length > 0).ToDictionary(static f => f.Key, static f => f switch { FormText t => t.Value, FormNumber n => n.Value, FormChoice c => c.Value, FormCheck c => c.Value, FormCustom c => c.Read(), _ => (object)"" });
            foreach (var (key, value) in changes) v[key] = value;
            if (form.Check?.Invoke(v) is null) form.Done(v);
        }

        private void DragShape(Vector by, Func<ShapeBox, Point> from)
        {
            var b = h.Editor.BoxOnPage(h.Selected[0]);
            var p = from(b);
            h.DragMouse(p, p + by, ModifierKeys.Alt);
        }

        private static Point At(ShapeBox b, double x, double y) => new((b.X + b.Width * x) / 12700.0, (b.Y + b.Height * y) / 12700.0);

        public IReadOnlyList<(string Name, Func<bool> Do)> All =>
        [
            ("go to a slide", () => { h.View.GoToSlide(Next(h.Document.Slides.Length)); return true; }),
            ("new slide with title", () => { Run("slides.new"); Free(); if (Shapes(static s => s.Placeholder is { IsTitle: true }) is not [var t, ..]) return true; h.View.WriteIn(t.Id); h.Type(Say(3)); return true; }),
            ("duplicate the slide", () => { Free(); Run("slides.slide.duplicate"); return true; }),
            ("hide the slide", () => { Run("slides.slide.hide"); return true; }),
            ("move the slide", () => { h.Editor.MoveSlides(Next(h.Document.Slides.Length + 1)); return true; }),
            ("delete a slide", () => { if (h.Document.Slides.Length < 6) return false; Free(); Run("slides.slide.delete"); return true; }),
            ("other layout", () => { Choice("slides.layout.set"); return true; }),
            ("add a section", () => { Run("slides.section.add"); Accept(("name", Say(1))); return true; }),
            ("drag an object", () => { if (!Pick(static s => s is not ConnectorShape && s.OwnBox is { Width: > 250000, Height: > 250000 })) return false; Run("slides.object.format"); h.View.Side = SidePane.None; h.Editor.MoveShapes((Next(80) - 40) * 12700L, (Next(60) - 30) * 12700L); return true; }),
            ("drag its corner", () => { if (!Pick(static s => s is AutoShape or PictureShape && s.OwnBox is { Rotation: 0, Width: > 250000, Height: > 250000 })) return false; DragShape(new Vector(Next(50) - 10, Next(40) - 10), static b => At(b, 1, 1)); return true; }),
            ("turn an object", () => { if (!Pick(static s => s is AutoShape { Placeholder: null } or PictureShape)) return false; Run("slides.object.rotate.right"); return true; }),
            ("write at the end", () => { if (!Write()) return false; h.Key(Key.End, ModifierKeys.Control); h.Type(" " + Say(3)); return true; }),
            ("write a paragraph", () => { if (!Write()) return false; h.Key(Key.End, ModifierKeys.Control); h.Key(Key.Enter); h.Type(Say(4)); return true; }),
            ("format text", () => { if (!Write()) return false; Run("slides.select.all"); Run(Any(new[] { "slides.bold", "slides.italic", "slides.underline", "slides.strike", "slides.shadow", "slides.superscript" })); return true; }),
            ("size of text", () => { if (!Write()) return false; Run("slides.select.all"); Run("slides.font.size", 10.0 + Next(20)); return true; }),
            ("color of text", () => { if (!Write()) return false; Run("slides.select.all"); Run("slides.font.color", new RibbonColor(null, "accent" + (1 + Next(6)))); return true; }),
            ("bullets", () => { if (!Write()) return false; Run("slides.bullets.set", Any(new[] { "disc", "square", "check", "none" })); return true; }),
            ("numbers", () => { if (!Write()) return false; Run("slides.numbering.set", Any(new[] { "decimal.dot", "roman.upper", "letter.paren" })); return true; }),
            ("paragraph", () => { if (!Write()) return false; Run("slides.paragraph.dialog"); Accept(("align", Next(4)), ("before", (double)Next(12)), ("lines", 90.0 + Next(40))); return true; }),
            ("link", () => { if (!Write()) return false; Run("slides.select.all"); Run("slides.link"); Accept(("address", "example.com/" + Next(9))); return true; }),
            ("equation", () => { if (!Write()) return false; h.Key(Key.End, ModifierKeys.Control); h.Key(Key.Enter); Run("slides.equation.insert", Any(MathGallery.Equations)); return true; }),
            ("WordArt", () => { Free(); Choice("slides.wordart.insert"); return true; }),
            ("draw a shape", () => { Free(); Run("slides.shape.insert", Any(new[] { "ellipse", "roundRect", "rightArrow", "star5", "hexagon", "cloud", "heart" })); var p = new Point(100 + Next(400), 100 + Next(200)); h.DragMouse(p, p + new Vector(80 + Next(120), 60 + Next(80)), ModifierKeys.Alt); h.Type(Say(1)); return true; }),
            ("text box", () => { Free(); Run("slides.textbox"); h.Click(100 + Next(400), 100 + Next(250)); h.Type(Say(3)); return true; }),
            ("connector", () => { if (!Find(static s => s is AutoShape { Placeholder: null }, 2) || Shapes(static s => s is AutoShape { Placeholder: null }) is not [var a, .., var b]) return false; Free(); Run("slides.shape.insert", "elbowArrow"); var (x, y) = (h.Editor.BoxOnPage(a.Id), h.Editor.BoxOnPage(b.Id)); h.DragMouse(At(x, 1, 0.5), At(y, 0, 0.5)); return true; }),
            ("fill and outline", () => { if (!Pick(static s => s is AutoShape { Placeholder: null })) return false; Run("slides.object.fill", new RibbonColor(null, "accent" + (1 + Next(6)))); Run("slides.object.outline", new RibbonColor(null, "dk2")); Run("slides.object.outline.width", 1.0 + Next(4)); return true; }),
            ("gradient", () => { if (!Pick(static s => s is AutoShape { Placeholder: null })) return false; Choice("slides.object.fill.gradient"); return true; }),
            ("ready style", () => { if (!Pick(static s => s is AutoShape { Placeholder: null })) return false; Choice("slides.shape.style"); return true; }),
            ("shadow and reflection", () => { if (!Pick(static s => s is AutoShape { Placeholder: null } or PictureShape)) return false; Run("slides.object.shadow", Any(new[] { "bottomRight", "center", "top" })); Run("slides.object.reflection", Any(new[] { "tight", "none" })); return true; }),
            ("table", () => { Free(); Run("slides.table.insert", new TableSize(2 + Next(3), 2 + Next(3))); for (var i = 0; i < 4; i++) { h.Editor.NextCell(); h.Type(Say(1)); } return true; }),
            ("change a table", () => { if (!Pick(static s => s is TableShape)) return false; Run(Any(new[] { "slides.table.row.below", "slides.table.col.right", "slides.table.total", "slides.table.distribute.cols" })); Choice("slides.table.style"); return true; }),
            ("merge cells", () => { if (!Pick(static s => s is TableShape { Table: { Rows.Length: > 1, Columns.Length: > 1 } })) return false; h.View.SelectCells(h.Selected[0], new CellRange(0, 0, 0, 1)); Run("slides.table.merge"); return true; }),
            ("picture", () => { Free(); h.Picked = [new PickedFile("Zdjęcie.png", InsertTests.Png(120 + Next(80), 90))]; Run("slides.picture"); return true; }),
            ("change a picture", () => { if (!Pick(static s => s is PictureShape { Media: null })) return false; Run("slides.picture.crop.ratio", Any(new[] { "1:1", "4:3" })); Choice("slides.picture.style"); Run("slides.picture.brightness", (double)(10 * Next(4))); return true; }),
            ("chart", () => { Free(); Run("slides.chart.insert", Any(new[] { "column", "bar", "line", "pie", "area" })); return true; }),
            ("change a chart", () => { if (!Pick(static s => s is ChartShape { IsExtended: false }) || h.Editor.ChartPart(h.Selected[0]) is null) return false; var c = h.Editor.ChartCells(h.Selected[0]); if (c.GetLength(0) < 2 || c.GetLength(1) < 2) return false; c[1, 1] = 10.0 + Next(50); h.Editor.SetChartCells(h.Selected[0], c); Run("slides.chart.legend.set", "right"); return true; }),
            ("sound", () => { Free(); h.Media = new PickedFile("Dźwięk.wav", ObjectTests.Wave(1)); Run("slides.audio"); return true; }),
            ("group and ungroup", () => { if (!Find(static s => s is AutoShape { Placeholder: null }, 2) || Shapes(static s => s is AutoShape { Placeholder: null } or PictureShape { Placeholder: null, Media: null }) is not { Count: > 1 } list) return false; h.View.SelectShapes([list[0].Id, list[^1].Id]); Run("slides.object.group.make"); if (Next(3) == 0) Run("slides.object.group.split"); return true; }),
            ("align", () => { if (!Find(static s => s.Placeholder is null, 2) || Shapes(static s => s.Placeholder is null) is not { Count: > 1 } list) return false; h.View.SelectShapes([.. list.Select(static s => s.Id)]); Run("slides.object.align.set", Any(new[] { "left", "middle", "top" })); return true; }),
            ("order", () => { if (!Pick(static _ => true)) return false; Run(Any(new[] { "slides.object.front.all", "slides.object.back.all" })); return true; }),
            ("copy to another slide", () => { if (!Pick(static s => s.Placeholder is null)) return false; Run("slides.copy"); h.View.GoToSlide(Next(h.Document.Slides.Length)); Free(); Run("slides.paste"); return true; }),
            ("paste from a web page", () => { if (!Write()) return false; h.Key(Key.End, ModifierKeys.Control); h.Clipboard = new DataObject(DataFormats.Html, $"<html><body><!--StartFragment--><p>{Say(2)} <b>{Say(1)}</b></p><ul><li>{Say(1)}</li><li>{Say(2)}</li></ul><!--EndFragment--></body></html>"); Run("slides.paste"); return true; }),
            ("replace a word", () => { h.View.OpenFind(true); h.View.Finder!.Pattern = Any(Words); h.View.Finder.With = Say(1); h.View.ReplaceFound(true); h.Key(Key.Escape); return true; }),
            ("comment", () => { Free(); h.View.AddComment(h.View.FrontSlide!.Part, Say(4)); return true; }),
            ("notes", () => { h.View.NotesPane!.Press(new Point(40, 20), 1, false); h.Type(Say(3) + ". "); h.View.FocusDocument(); return true; }),
            ("transition", () => { Choice("slides.transition"); return true; }),
            ("animation", () => { if (!Pick(static s => s is AutoShape or PictureShape { Media: null })) return false; Run("slides.anim.add", Any(new[] { "in.fade", "in.fly", "emph.spin", "out.wipe" })); return true; }),
            ("colors of the theme", () => { Run("slides.colors.set", Any(SlidesLooks.ColorSets)); return true; }),
            ("background", () => { Run("slides.background.set", Any(h.View.Commands.Choices("slides.background.set")).Value); return true; }),
            ("footer", () => { if (h.View.FrontSlide is null) return false; Run("slides.headerfooter"); Accept(("number", true), ("footerText", Say(2)), ("where", Next(2))); return true; }),
            ("painter", () => { if (!Pick(static s => s is AutoShape { Placeholder: null })) return false; Run("slides.painter"); var other = Any(Shapes()); h.Click(At(h.Editor.BoxOnPage(other.Id), 0.5, 0.5).X, At(h.Editor.BoxOnPage(other.Id), 0.5, 0.5).Y); h.Key(Key.Escape); return true; }),
            ("duplicate an object", () => { if (!Pick(static s => s.Placeholder is null)) return false; Run("slides.duplicate"); return true; }),
            ("delete an object", () => { if (!Pick(static s => s.Placeholder is null)) return false; h.Key(Key.Delete); return true; }),
            ("fit texts", () => { Run("slides.fit.all"); return true; }),
            ("undo some, redo some", () => { for (var i = Next(4); i >= 0; i--) h.Editor.Undo(); for (var i = Next(3); i > 0; i--) h.Editor.Redo(); return true; }),
        ];
    }

    /// <summary>What a deck holds, one line for each thing: for comparing two of them.</summary>
    /// <param name="exact">Also what PowerPoint changes in every file it saves: the names of charts in placeholders.</param>
    /// <param name="unsaved">
    /// A deck in memory: its number fields may still say what they said before slides were moved. Saving has to put that right, so each
    /// counts with the number its slide really has.
    /// </param>
    internal static List<string> Facts(Presentation p, OfficePackage package, bool exact = true, bool unsaved = false)
    {
        var all = new List<string> { $"slides {p.Slides.Length}, size {p.SlideSize.Width} x {p.SlideSize.Height}, sections {string.Join('|', p.Sections.Select(static s => s.Name + ":" + s.Slides.Length))}" };
        for (var i = 0; i < p.Slides.Length; i++)
        {
            var s = p.Slides[i];
            var n = $"slide {i + 1}";
            all.Add($"{n}: layout {p.LayoutOf(s)?.Name}, hidden {s.Hidden}, transition {s.Transition?.Element}, animations {string.Join(' ', s.Timing.Effects.Select(static e => $"{e.Class}{e.Preset}.{e.Subtype}>{e.Target.Shape}"))}, comments {string.Join('|', s.Comments.Select(static c => c.Text))}");
            var look = BetterNotepad.Slides.Resolve.PageResolver.Of(p, s);
            foreach (var x in s.AllShapes())
            {
                var b = look.BoxOf(x);
                string D(long emu) => Math.Round(emu / 12700.0).ToString(CultureInfo.InvariantCulture);
                all.Add($"{n}: {x.GetType().Name} {x.Id} \"{(exact || x is not ChartShape { Placeholder: not null } ? x.Name : "")}\" {x.Placeholder?.Type} at {D(b.X)} {D(b.Y)} {D(b.Width)} {D(b.Height)} turn {Math.Round(b.Rotation, 1)}");
                if (x is ChartShape { RelId: { } r } && package.RelById(s.Part, r) is { External: false } rel && package.Exists(rel.Target))
                    all.Add($"{n}: chart {x.Id} " + string.Join(' ', new Office.Charts.ChartEditor(package.ReadText(rel.Target)).Read().Groups.SelectMany(static g => g.Series, static (g, y) => $"{g.Kind}[{string.Join(' ', y.Values.Numbers.Select(static v => v?.ToString("0.###", CultureInfo.InvariantCulture)))}]")));
            }
            foreach (var (text, body) in PresentationEditor.TextsOf(s)) all.Add($"{n}: text {text.Shape}.{text.Row}.{text.Column} \"{Text(body, p.NumberOf(i))}\"");
            if (s.Notes is { } notes)
                foreach (var (text, body) in PresentationEditor.TextsOf(notes)) all.Add($"{n}: notes {text.Shape}.{text.Row}.{text.Column} \"{Text(body, p.NumberOf(i))}\"");
        }
        return all;

        string Text(TextBody body, int number) => !unsaved ? body.PlainText : string.Join('\n', body.Paragraphs.Select(q =>
        {
            var sb = new StringBuilder();
            var from = 0;
            foreach (var (at, o) in q.Objects)
            {
                sb.Append(q.Text, from, at - from).Append(o switch { FieldObject { IsSlideNumber: true } => number.ToString(CultureInfo.InvariantCulture), FieldObject f => f.Shown, _ => "" });
                from = at + 1;
            }
            return sb.Append(q.Text, from, q.Text.Length - from).ToString();
        }));
    }

    private static string Name(string deck, int seed) => $"session-{deck}-{seed}";

    [Theory, InlineData("01", 11), InlineData("02", 22), InlineData("05", 33), InlineData("09", 44), InlineData("09", 55), InlineData("21", 66), InlineData("21", 77)]
    public void A_long_session_is_saved_as_it_was(string deck, int seed) => SlidesHarness.Run(() =>
    {
        if (SlidesHarness.Corpus(deck) is not { } file) return;
        using var h = SlidesHarness.Open(file, options: new SlidesViewOptions { AutoPreview = false });
        var user = new User(h, seed);
        var log = new StringBuilder();
        // every kind of step once in a random order, then more of them
        var kinds = user.All;
        var order = Enumerable.Range(0, kinds.Count).OrderBy(_ => user.Next(1000)).ToList();
        int done = 0, tried = 0;
        while (done < Math.Max(Steps, kinds.Count) && tried < 4 * kinds.Count)
        {
            var (name, step) = kinds[tried < order.Count ? order[tried] : user.Next(kinds.Count)];
            tried++;
            try
            {
                var before = h.Document;
                var did = step();
                SlidesHarness.Pump();
                var idle = did && ReferenceEquals(before, h.Document);
                log.AppendLine(CultureInfo.InvariantCulture, $"{tried} {name}{(!did ? " (not possible)" : idle ? " (WITHOUT EFFECT)" : "")} on slide {h.View.FrontIndex + 1} of {h.Document.Slides.Length}{(h.Notices.Count > 0 ? ": " + string.Join(" / ", h.Notices) : "")}");
                h.Notices.Clear();
                if (did && !idle) done++;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Step {tried}, {name}: {ex.Message}\nBefore it:\n{log}", ex);
            }
            Assert.True(h.Broken is null, $"Step {tried}, {name}: the slide could not be drawn: {h.Broken}\n{log}");
        }
        output.WriteLine(log.ToString());
        Assert.True(done >= 30, "too few steps:\n" + log);

        var saved = PresentationWriter.Save(h.Document, h.Package);
        using var again = OfficePackage.Open(saved);
        var (mine, read) = (Facts(h.Document, h.Package, unsaved: true), Facts(PresentationReader.Read(again), again));
        if (Out is { } folder)
        {
            Directory.CreateDirectory(Path.Combine(folder, "pptx"));
            File.WriteAllBytes(Path.Combine(folder, "pptx", Name(deck, seed) + ".pptx"), saved);
            File.WriteAllText(Path.Combine(folder, Name(deck, seed) + ".log"), log.ToString());
        }
        Same(mine, read);
        // nothing on any slide that cannot be drawn
        for (var i = 0; i < h.Document.Slides.Length; i++)
        {
            h.View.GoToSlide(i);
            h.Settle();
        }
    });

    private static void Same(List<string> a, List<string> b)
    {
        var (gone, added) = (a.Except(b).ToList(), b.Except(a).ToList());
        Assert.True(gone.Count + added.Count == 0, $"{gone.Count} gone, {added.Count} instead:\n- {string.Join("\n- ", gone.Take(25))}\n+ {string.Join("\n+ ", added.Take(25))}");
    }

    /// <summary>PowerPoint's own copies of the sessions against ours; does nothing without them.</summary>
    [Theory, InlineData("01", 11), InlineData("02", 22), InlineData("05", 33), InlineData("09", 44), InlineData("09", 55), InlineData("21", 66), InlineData("21", 77)]
    public void PowerPoint_read_the_same(string deck, int seed)
    {
        if (Out is not { } folder || Path.Combine(folder, "copies", Name(deck, seed) + ".pptx") is var copy && !File.Exists(copy)) return;
        using var ours = OfficePackage.Open(File.ReadAllBytes(Path.Combine(folder, "pptx", Name(deck, seed) + ".pptx")));
        using var theirs = OfficePackage.Open(File.ReadAllBytes(Path.Combine(folder, "copies", Name(deck, seed) + ".pptx")));
        Same(Facts(PresentationReader.Read(ours), ours, false), Facts(PresentationReader.Read(theirs), theirs, false));
    }
}
