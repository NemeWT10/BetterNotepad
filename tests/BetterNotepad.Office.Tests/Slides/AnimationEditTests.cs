using System.Text.Json;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Timing;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>What we write for animations and transitions next to what PowerPoint wrote for the same (ref\effects of the corpus).</summary>
public sealed class AnimationEditTests : IDisposable
{
    private readonly OfficePackage _package = NewPresentation.Create();
    private readonly PresentationEditor _editor;

    public AnimationEditTests()
    {
        _editor = new PresentationEditor(PresentationReader.Read(_package), _package);
        _editor.AddSlide(1, _editor.Presentation.Masters[0].Layouts.First(static l => l.LayoutType == "blank").Part);
    }

    public void Dispose() => _package.Dispose();

    private Slide Page => (Slide)_editor.Page!;

    private static string? Effects => Path.GetDirectoryName(SlideSamples.CorpusFiles().FirstOrDefault()) is { } pptx && Path.Combine(pptx, "..", "ref", "effects") is var f && Directory.Exists(f) ? f : null;

    private static string Reference(string name) => File.ReadAllText(Path.Combine(Effects!, "animations", name + ".xml")).Trim();

    /// <summary>The same shapes as in the references: numbers 2 to 4, the first with three paragraphs, the last of them a level deeper.</summary>
    private void Shapes(int count)
    {
        for (var i = 0; i < count; i++)
        {
            _editor.AddShape("rect", new ShapeBox(1000000 + i * 3000000, 1000000, 2000000, 1500000));
            _editor.TypeText(i == 0 ? "One\rTwo\rThree" : "Text");
            if (i == 0) _editor.ChangeLevel(1);
        }
        _editor.SelectShapes(2);
        Assert.NotNull(Page.Find(2));
    }

    private string Timing => Page.Timing.Element is { } t ? Page.Content.Frame.Slice(t) : "";

    /// <summary>Attributes in one order, so that only what they say is compared.</summary>
    internal static string Plain(string xml)
    {
        return Write(XmlParser.ParseFragment(xml));

        static string Write(XElem e) => $"<{e.Name} {string.Join(' ', e.Attrs.Where(static a => !a.Name.StartsWith("xmlns", StringComparison.Ordinal)).OrderBy(static a => a.Name, StringComparer.Ordinal).Select(static a => a.Name + "=" + a.Value))}>{(e.Children.Count == 0 ? e.Text : string.Concat(e.Children.Select(Write)))}</>";
    }

    private static EffectClass ClassOf(string s) => s switch { "emph" => EffectClass.Emphasis, "exit" => EffectClass.Exit, "path" => EffectClass.Motion, _ => EffectClass.Entrance };

    /// <summary>Every file read and its main sequence written anew from the list of effects: nothing may get lost.</summary>
    [Fact]
    public void WhatWasReadIsWrittenTheSame()
    {
        if (Effects is not { } folder) return;
        var texts = Directory.GetFiles(Path.Combine(folder, "animations")).Select(static f => (Path.GetFileName(f), File.ReadAllText(f).Trim())).ToList();
        foreach (var path in SlideSamples.CorpusFiles())
        {
            var (package, p) = SlideSamples.Open(path);
            using (package)
                foreach (var s in p.Slides)
                    if (s.Problem is null && s.Timing is { Element: { } t, IsReadable: true }) texts.Add(($"{Path.GetFileName(path)} {s.Part}", s.Content.Frame.Slice(t)));
        }
        var different = new List<string>();
        foreach (var (name, text) in texts)
        {
            var page = Fragment.Parse($"<p:sld>{text}</p:sld>");
            var timing = SlideTiming.Read(page);
            if (!timing.IsReadable) different.Add(name + " is not readable");
            else if (TimingWriter.Write(page, timing, timing.Effects, []) is var made && made != text) different.Add($"{name}\n  {text[Common(made ?? "", text)..].Cut(160)}\n  {(made ?? "")[Common(made ?? "", text)..].Cut(160)}");
        }
        Assert.True(texts.Count > 500);
        Assert.True(different.Count == 0, $"{different.Count} of {texts.Count}\n" + string.Join('\n', different.Take(12)));

        static int Common(string a, string b)
        {
            var i = 0;
            while (i < a.Length && i < b.Length && a[i] == b[i]) i++;
            return Math.Max(i - 60, 0);
        }
    }

    [Fact]
    public void EveryEffectIsMadeAsPowerPointMakesIt()
    {
        if (Effects is not { } folder) return;
        Shapes(1);
        var different = new List<string>();
        var count = 0;
        using var list = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "animations.json")));
        foreach (var x in list.RootElement.EnumerateArray())
        {
            if (!x.TryGetProperty("effect", out _) || !x.TryGetProperty("xml", out _)) continue;
            var info = EffectGallery.Find(ClassOf(x.GetProperty("presetClass").GetString()!), x.GetProperty("presetID").GetInt32())!;
            Assert.Equal([0], _editor.AddEffect(info, x.GetProperty("presetSubtype").GetInt32()));
            var name = x.GetProperty("name").GetString()!;
            if (Plain(Timing) is var ours && Plain(Reference(name)) is var theirs && ours != theirs) different.Add($"{name}\n  {theirs.Cut(1500)}\n  {ours.Cut(1500)}");
            Assert.Single(Page.Timing.Effects);
            count++;
            _editor.Undo();
        }
        Assert.True(count > 500);
        Assert.True(different.Count == 0, $"{different.Count} of {count}\n" + string.Join('\n', different.Take(4)));
    }

    private void Same(string reference) => Assert.Equal(Plain(Reference(reference)), Plain(Timing));

    private static EffectInfo Fade => EffectGallery.Find(EffectClass.Entrance, 10)!;

    private static EffectInfo Fly => EffectGallery.Find(EffectClass.Entrance, 2)!;

    [Fact]
    public void StartsAndTimesAreNestedAsInPowerPoint()
    {
        if (Effects is null) return;
        Shapes(3);
        _editor.AddEffect(Fade);
        _editor.SelectShapes(3);
        _editor.AddEffect(Fade, start: EffectStart.WithPrevious);
        _editor.SelectShapes(4);
        _editor.AddEffect(Fade, start: EffectStart.AfterPrevious);
        _editor.SelectShapes(3);
        _editor.AddEffect(EffectGallery.Find(EffectClass.Emphasis, 6)!);
        Same("option.start.click-with-after");
        SlideDump.RoundTrip(_editor);
        // back and forth is the same again
        var before = Timing;
        _editor.MoveEffect(3, 0);
        _editor.MoveEffect(0, 3);
        Assert.Equal(before, Timing);
        _editor.RemoveEffects([0, 1, 2, 3]);
        Assert.Equal("", Timing);
        _editor.SelectShapes(2);
        _editor.AddEffect(Fade, start: EffectStart.AfterPrevious);
        _editor.SelectShapes(3);
        _editor.AddEffect(Fly, 4, EffectStart.AfterPrevious);
        Same("option.start.first-after");
        _editor.RemoveEffects([1]);
        _editor.ChangeEffect(0, new EffectChange { Start = EffectStart.WithPrevious });
        Same("option.start.first-with");
        _editor.ReplaceEffect(0, Fly, 4);
        _editor.ChangeEffect(0, new EffectChange { Start = EffectStart.OnClick, Duration = 2000, Delay = 1000 });
        Same("option.time.duration2-delay1");
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void AmountsRepeatsAndDirections()
    {
        if (Effects is null) return;
        Shapes(1);
        _editor.AddEffect(EffectGallery.Find(EffectClass.Emphasis, 6)!);
        foreach (var size in new[] { 25, 50, 150, 400 })
        {
            _editor.ChangeEffect(0, new EffectChange { Amount = size });
            // (the references have an additional p:to: they were set by a program, not in the window)
            Assert.Equal((size / 100.0, size / 100.0), Assert.IsType<ScaleBehavior>(Page.Timing.Effects[0].Behaviors[0]).By);
        }
        _editor.ReplaceEffect(0, EffectGallery.Find(EffectClass.Emphasis, 8)!);
        foreach (var turn in new[] { 90, 180, 360, 720, -90 })
        {
            _editor.ChangeEffect(0, new EffectChange { Amount = turn });
            Same($"option.emph.spin{turn}");
        }
        _editor.ReplaceEffect(0, EffectGallery.Find(EffectClass.Emphasis, 9)!);
        foreach (var share in new[] { 25, 50, 75, 100 })
        {
            _editor.ChangeEffect(0, new EffectChange { Amount = share });
            Same($"option.emph.transparency{share}");
        }
        foreach (var preset in new[] { 1, 3, 7 })
        {
            _editor.ReplaceEffect(0, EffectGallery.Find(EffectClass.Emphasis, preset)!);
            _editor.ChangeEffect(0, new EffectChange { Color = new ObjectColor(Rgba.Parse("12AB34")) });
            Assert.Equal("12AB34", Page.Timing.Effects[0].Behaviors.OfType<ColorBehavior>().Single().To!["val"]);
        }
        foreach (var effect in new[] { EffectClass.Entrance, EffectClass.Exit })
        {
            Assert.Equal("1 2 3 4 8", string.Join(' ', EffectGallery.Find(effect, 21)!.Subtypes));
            _editor.ReplaceEffect(0, EffectGallery.Find(effect, 21)!, 4);
            _editor.ChangeEffect(0, new EffectChange { Subtype = 8 });
            Assert.Equal((8, "wheel(8)"), (Page.Timing.Effects[0].Subtype, Page.Timing.Effects[0].Behaviors.OfType<FilterBehavior>().Single().Filter));
        }
        Handout.Give("wheel", SlideDump.RoundTrip(_editor));
        // another direction keeps times and repeats
        _editor.ReplaceEffect(0, Fly, 4);
        _editor.ChangeEffect(0, new EffectChange { Duration = 1500, Delay = 250, Repeat = 3, Start = EffectStart.AfterPrevious });
        _editor.ChangeEffect(0, new EffectChange { Subtype = 8 });
        var e = Page.Timing.Effects[0];
        Assert.Equal((8, 1500d, 250d, 3d, EffectStart.AfterPrevious), (e.Subtype, e.Duration, e.Delay, e.Repeat, e.Start));
        _editor.ChangeEffect(0, new EffectChange { Repeat = double.PositiveInfinity });
        Assert.Equal(double.PositiveInfinity, Page.Timing.Effects[0].Repeat);
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void ParagraphsComeOneAfterTheOther()
    {
        if (Effects is null) return;
        Shapes(1);
        _editor.AddEffect(Fade, byParagraph: true);
        Same("option.text.level2");
        _editor.Undo();
        _editor.AddEffect(EffectGallery.Find(EffectClass.Exit, 22)!, 4, byParagraph: true);
        Same("option.text.paragraph-exit");
        _editor.Undo();
        // only what is selected
        var text = new TextRef(Page.Part, 2);
        _editor.Select(new TextRange(new TextPosition(text, 1, 0), new TextPosition(text, 2, 2)));
        Assert.Equal([0, 1], _editor.AddEffect(Fade));
        Assert.Equal([new EffectTarget(2, 1, 1), new EffectTarget(2, 2, 2)], Page.Timing.Effects.Select(static e => e.Target));
        SlideDump.RoundTrip(_editor);
    }

    /// <summary>Pictures, lines, tables and groups have no place in the build list; charts have one of their own.</summary>
    [Fact]
    public void EveryKindOfShapeCanBeAnimated()
    {
        Shapes(1);
        List<int> ids = [2, _editor.AddPicture(TestPicture.Png(40, 20)), _editor.AddConnector("straightConnector1", (0, 0), (1000000, 1000000)), _editor.AddTable(2, 2), _editor.AddChart(new BetterNotepad.Office.Charts.ChartSpec())];
        _editor.SelectShapes([.. ids]);
        Assert.Equal([0, 1, 2, 3, 4], _editor.AddEffect(Fade));
        Assert.Equal(ids, Page.Timing.Effects.Select(static e => e.Target.Shape));
        Assert.Equal([EffectStart.OnClick, .. Enumerable.Repeat(EffectStart.WithPrevious, 4)], Page.Timing.Effects.Select(static e => e.Start));
        Assert.Equal(["p:bldP", "p:bldGraphic"], Page.Timing.Element!.Child("p:bldLst")!.Children.Select(static c => c.Name));
        Handout.Give("animated-kinds", SlideDump.RoundTrip(_editor));
        // a shape that goes takes its effects along
        _editor.SelectShapes(ids[1], ids[4]);
        _editor.DeleteSelection();
        Assert.Equal(3, Page.Timing.Effects.Length);
        SlideDump.RoundTrip(_editor);
    }

    /// <summary>Films and sounds are timed as in the file PowerPoint made.</summary>
    [Fact]
    public void FilmsAndSoundsPlayInTheShow()
    {
        if (SlideSamples.CorpusFiles().FirstOrDefault(static f => f.Contains("16-sound-film", StringComparison.Ordinal)) is not { } path) return;
        var (package, p) = SlideSamples.Open(path);
        using (package)
        {
            var blank = Page.Part;
            foreach (var (slide, video, atOnce, length) in new[] { (1, false, false, 1500d), (3, true, true, 3000d) })
            {
                _editor.SelectPage(blank);
                var id = _editor.AddMedia(new MediaData([1, 2, 3, 4], video ? ".mp4" : ".wav", video, TestPicture.Png(160, 90)) { PlaysAtOnce = atOnce, Length = length });
                var theirs = p.Slides[slide].Content.Frame.Slice(p.Slides[slide].Timing.Element!);
                Assert.Equal(Plain(Regex.Replace(theirs, "spid=\"\\d+\"", $"spid=\"{id}\"")), Plain(Timing));
                Assert.Equal((id, video), (Page.Timing.Media[0].Shape, Page.Timing.Media[0].IsVideo));
                Handout.Give($"media-{slide}", SlideDump.RoundTrip(_editor));
                // an effect more, and the film gone again
                _editor.SelectShapes(_editor.AddShape("rect", new ShapeBox(0, 0, 1000000, 1000000)));
                _editor.AddEffect(Fade, start: EffectStart.AfterPrevious);
                _editor.SelectShapes(id);
                _editor.DeleteSelection();
                Assert.Empty(Page.Timing.Media);
                Assert.Single(Page.Timing.Effects);
                SlideDump.RoundTrip(_editor);
                while (_editor.Page!.Shapes.Length > 0) _editor.Undo();
            }
        }
    }

    /// <summary>Every setting of the films and sounds PowerPoint put into its deck, there and back.</summary>
    [Fact]
    public void SettingsOfFilmsAndSoundsChange()
    {
        if (SlideSamples.CorpusFiles().FirstOrDefault(static f => f.Contains("16-sound-film", StringComparison.Ordinal)) is not { } path) return;
        var (package, p) = SlideSamples.Open(path);
        using (package)
        {
            var editor = new PresentationEditor(p, package);
            string Now() => editor.Page!.Content.Frame.Slice(editor.Page.Timing.Element!);
            foreach (var slide in new[] { 1, 2, 3 })
            {
                editor.SelectPage(p.Slides[slide].Part);
                var film = editor.Page!.AllShapes().OfType<PictureShape>().Single(static s => s.Media is not null);
                var (before, was) = (Now(), editor.GetMedia(film.Id)!);
                Assert.Equal(new MediaSettings(slide == 3 ? MediaStart.AtOnce : MediaStart.InSequence, 0.8, false, false, false, false, false), was);
                foreach (var change in new[] { new MediaChange { Volume = 0.25 }, new MediaChange { Muted = true }, new MediaChange { Loops = true }, new MediaChange { FullScreen = true }, new MediaChange { AcrossSlides = true }, new MediaChange { Hidden = true } })
                {
                    editor.ChangeMedia(film.Id, change);
                    Assert.Equal(was with
                    {
                        Volume = change.Volume ?? 0.8, Muted = change.Muted == true, Loops = change.Loops == true, FullScreen = change.FullScreen == true && film.Media!.IsVideo, AcrossSlides = change.AcrossSlides == true, Hidden = change.Hidden == true,
                    }, editor.GetMedia(film.Id));
                    // taken back by hand it says what PowerPoint wrote, and undone too
                    editor.ChangeMedia(film.Id, new MediaChange { Volume = 0.8, Muted = false, Loops = false, FullScreen = false, AcrossSlides = false, Hidden = false });
                    Assert.Equal(Plain(before), Plain(Now()));
                    while (editor.Undo()) ;
                    Assert.Equal(before, Now());
                }
                foreach (var start in new[] { MediaStart.OnClick, MediaStart.AtOnce, MediaStart.InSequence, MediaStart.OnClick })
                {
                    editor.ChangeMedia(film.Id, new MediaChange { Start = start, Length = 3000 });
                    Assert.Equal(was with { Start = start }, editor.GetMedia(film.Id));
                    SlideDump.RoundTrip(editor);
                }
                Assert.Single(editor.Page.Timing.Triggered);
                while (editor.Undo()) ;
            }
            // the film that waits for a click made like the one PowerPoint let start by itself
            string Of(int slide) => Regex.Replace(p.Slides[slide].Content.Frame.Slice(p.Slides[slide].Timing.Element!), "spid=\"\\d+\"", "spid=\"0\"");
            editor.SelectPage(p.Slides[2].Part);
            var id = editor.Page!.AllShapes().OfType<PictureShape>().Single(static s => s.Media is not null).Id;
            editor.ChangeMedia(id, new MediaChange { Start = MediaStart.AtOnce });
            Assert.Equal(Plain(Of(3)), Plain(Regex.Replace(Now(), "spid=\"\\d+\"", "spid=\"0\"")));
            // all together for PowerPoint
            editor.ChangeMedia(id, new MediaChange { Volume = 0.5, Loops = true, FullScreen = true, Hidden = true });
            editor.SelectPage(p.Slides[1].Part);
            id = editor.Page!.AllShapes().OfType<PictureShape>().Single(static s => s.Media is not null).Id;
            editor.ChangeMedia(id, new MediaChange { Start = MediaStart.OnClick, AcrossSlides = true, Muted = true });
            Handout.Give("media-settings", SlideDump.RoundTrip(editor));
        }
    }

    /// <summary>A film and a sound of PowerPoint's own deck put into another one: every byte arrives, and nothing is stored twice.</summary>
    [Fact]
    public void RealFilmsAreStoredWhole()
    {
        if (SlideSamples.CorpusFiles().FirstOrDefault(static f => f.Contains("16-sound-film", StringComparison.Ordinal)) is not { } path) return;
        var (package, p) = SlideSamples.Open(path);
        using (package)
        {
            foreach (var use in PresentationEditor.Media(p, package).GroupBy(static m => m.IsVideo).Select(static g => g.First()))
            {
                var bytes = package.ReadBytes(use.Target);
                var film = new MediaData(bytes, Path.GetExtension(use.Target), use.IsVideo, TestPicture.Png(640, 360)) { Name = use.IsVideo ? "film.mp4" : "sound.wav", PlaysAtOnce = use.IsVideo, Length = 3000 };
                Assert.True(bytes.Length > 1000);
                _editor.AddMedia(film);
                _editor.AddMedia(film, new ShapeBox(0, 0, 1600000, 900000));
                using var saved = OfficePackage.Open(SlideDump.RoundTrip(_editor));
                Assert.Equal(bytes, saved.ReadBytes(Assert.Single(saved.PartNames, n => n.StartsWith("ppt/media/", StringComparison.Ordinal) && n.EndsWith(film.Extension, StringComparison.Ordinal))));
            }
            Assert.All(PresentationEditor.Media(_editor.Presentation, _package), static m => Assert.False(m.IsLinked));
            Handout.Give("real-films", SlideDump.RoundTrip(_editor));
        }
    }

    /// <summary>The sound of a transition goes along to every slide, and is in the file once.</summary>
    [Fact]
    public void TheSoundOfATransitionForAllSlides()
    {
        if (SlideSamples.CorpusFiles().FirstOrDefault(static f => f.Contains("14-transitions", StringComparison.Ordinal)) is not { } path) return;
        var (package, p) = SlideSamples.Open(path);
        using (package)
        {
            var from = p.Slides.First(static s => s.Transition?.SoundRelId is not null);
            var sound = package.RelById(from.Part, from.Transition!.SoundRelId)!.Target;
            var editor = new PresentationEditor(p, package);
            editor.SelectSlides([from.Part]);
            editor.SetTransition(from.Transition with { Duration = 900 }, all: true);
            var file = SlideDump.RoundTrip(editor);
            using var saved = OfficePackage.Open(file);
            var again = PresentationReader.Read(saved);
            Assert.All(again.Slides, s =>
            {
                var r = saved.RelById(s.Part, s.Transition!.SoundRelId);
                Assert.Equal((sound, "audio", from.Transition.SoundName, 900.0), (r!.Target, r.Kind, s.Transition.SoundName, s.Transition.Duration));
            });
            Handout.Give("transition-sound", file);
        }
    }

    /// <summary>What starts with the slide stands in front of the first click.</summary>
    [Fact]
    public void AFilmThatStartsAtOnceDoesNotWaitForClicks()
    {
        Shapes(1);
        _editor.AddEffect(Fade, start: EffectStart.WithPrevious);
        _editor.AddEffect(Fade);
        var id = _editor.AddMedia(new MediaData([1, 2, 3], ".mp4", true, TestPicture.Png(160, 90)) { PlaysAtOnce = true, Length = 3000 });
        Assert.Equal([2, id, 2], Page.Timing.Effects.Select(static e => e.Target.Shape));
        Assert.Equal(MediaStart.AtOnce, _editor.GetMedia(id)!.Start);
        SlideDump.RoundTrip(_editor);
    }

    /// <summary>A slide for each effect, for PowerPoint to open.</summary>
    [Fact]
    public void AllEffectsInOneFile()
    {
        var blank = _editor.Presentation.Masters[0].Layouts.First(static l => l.LayoutType == "blank").Part;
        foreach (var part in EffectGallery.All.Chunk(12))
        {
            _editor.AddSlide(_editor.Presentation.Slides.Length, blank);
            Shapes(3);
            for (var i = 0; i < part.Length; i++)
            {
                _editor.SelectShapes(2 + i % 3);
                Assert.Equal([i], _editor.AddEffect(part[i], start: (EffectStart)(i % 3)));
                if (i % 4 == 1) _editor.ChangeEffect(i, new EffectChange { Duration = 1700, Delay = 300, Repeat = 2 });
            }
        }
        Handout.Give("effects-all", SlideDump.RoundTrip(_editor));
    }

    // ───────────── transitions ─────────────

    [Fact]
    public void TransitionsAreWrittenAsPowerPointWritesThem()
    {
        if (Effects is not { } folder) return;
        using var list = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "transitions.json")));
        var different = new List<string>();
        var count = 0;
        foreach (var x in list.RootElement.EnumerateArray())
        {
            var xml = x.TryGetProperty("xml", out var v) ? v.GetString() : null;
            if (string.IsNullOrEmpty(xml)) continue;
            count++;
            var read = Transition.Read(Fragment.Parse($"<p:sld>{xml}</p:sld>"))!;
            _editor.SetTransition(read);
            Check(read.ToXml());
            Assert.Equal(read, Page.Transition);
            // also without the element that was read, for the kinds we know
            if (read.Kind != TransitionKind.Other) Check((read with { Source = null }).ToXml());

            void Check(string made)
            {
                if (Plain(made) != Plain(xml)) different.Add($"{xml}\n  {made}");
            }
        }
        Assert.True(count > 150);
        Assert.True(different.Count == 0, $"{different.Count} of {count}\n" + string.Join('\n', different.Take(8)));
    }

    [Fact]
    public void ATransitionForAllSlides()
    {
        _editor.AddSlide(2, _editor.Presentation.Masters[0].Layouts[0].Part);
        _editor.SetTransition(new Transition { Kind = TransitionKind.Push, Direction = "u", Duration = 1300, OnClick = false, After = 2500 }, all: true);
        Assert.All(_editor.Presentation.Slides, static s => Assert.Equal((TransitionKind.Push, "u", 1300d, false, 2500d), (s.Transition!.Kind, s.Transition.Direction, s.Transition.Duration, s.Transition.OnClick, s.Transition.After)));
        Shapes(1);
        _editor.AddEffect(Fade);
        _editor.SetTransition(Page.Transition! with { Direction = "r", Duration = 750 });
        Assert.Equal("r", Page.Transition!.Direction);
        Handout.Give("transitions", SlideDump.RoundTrip(_editor));
        _editor.SetTransition(null, all: true);
        Assert.All(_editor.Presentation.Slides, static s => Assert.Null(s.Transition));
        SlideDump.RoundTrip(_editor);
    }
}

file static class Texts
{
    public static string Cut(this string s, int length) => s.Length <= length ? s : s[..length];
}
