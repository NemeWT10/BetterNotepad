using System.Windows.Media.Imaging;
using BetterNotepad.Office.Tests.Slides;

namespace BetterNotepad.Office.Tests.SlidesShow;

/// <summary>Sheets with moments of transitions and animations, to look at (BN_SHOW_PICTURES=1).</summary>
public sealed class ShowPictures
{
    private static readonly double[] Shares = [0, 0.25, 0.5, 0.75, 1];

    private static string? Deck(string name) => SlideSamples.CorpusFiles().FirstOrDefault(f => Path.GetFileName(f) == name);

    [Fact]
    public void Transitions()
    {
        if (ShowHarness.PictureFolder is null || Deck("14-transitions.pptx") is not { } file) return;
        ShowHarness.Run(() =>
        {
            using var h = new ShowHarness(SlideSamples.Open(file), width: 200);
            var rows = new List<(string, IReadOnlyList<BitmapSource>)>();
            h.Wait(5000);
            while (h.Session.Run.Following is not null)
            {
                var from = h.Now;
                h.Session.Do(static (r, now) => r.NextSlide(now));
                var length = h.Session.Run.Change is { } c ? c.End - from : 0;
                var shots = new List<BitmapSource>();
                foreach (var s in Shares)
                {
                    h.Wait(from + length * s - h.Now + (s == 1 ? 1 : 0));
                    shots.Add(h.Picture());
                }
                rows.Add(((h.Session.Run.Index + 1) + " " + h.Session.Run.Slide.TitleText, shots));
                h.Wait(10);
            }
            for (var i = 0; i < rows.Count; i += 24) ShowHarness.Save(ShowHarness.Sheet([.. rows.Skip(i).Take(24)], 2), "transitions-" + (i / 24 + 1));
        });
    }

    [Fact]
    public void AnimationDeck()
    {
        if (ShowHarness.PictureFolder is null || Deck("15-animations.pptx") is not { } file) return;
        ShowHarness.Run(() =>
        {
            using var h = new ShowHarness(SlideSamples.Open(file), width: 240);
            var rows = new List<(string, IReadOnlyList<BitmapSource>)>();
            h.Wait(2000);
            var clicks = 0;
            while (!h.Session.Run.IsOver && clicks++ < 100)
            {
                h.Session.Forward();
                if (h.Session.Run.IsOver) break;
                var from = h.Now;
                var length = h.Session.Run.Change is { } c ? c.End - from : Math.Max(h.Session.Run.Run.EndsAt - from, 1);
                var shots = new List<BitmapSource>();
                foreach (var s in Shares)
                {
                    h.Wait(from + length * s - h.Now + (s == 1 ? 1 : 0));
                    shots.Add(h.Picture());
                }
                rows.Add(($"slide {h.Session.Run.Index + 1} step {h.Session.Run.Run.Done}", shots));
            }
            for (var i = 0; i < rows.Count; i += 20) ShowHarness.Save(ShowHarness.Sheet([.. rows.Skip(i).Take(20)], 2), "animations-" + (i / 20 + 1));
        });
    }

    /// <summary>The deck for a film by PowerPoint (SlidesShowCheck clip) at the very moments its list names: our half of the comparison.</summary>
    [Fact]
    public void ClipMoments()
    {
        if (ShowHarness.PictureFolder is not { } folder || !File.Exists(Path.Combine(folder, "clip", "show-moments.pptx"))) return;
        using var list = System.Text.Json.JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "clip", "show-moments.json")));
        ShowHarness.Run(() =>
        {
            using var h = new ShowHarness(SlideSamples.Open(Path.Combine(folder, "clip", "show-moments.pptx")), width: 240);
            var rows = new List<(string Name, List<BitmapSource> Shots)>();
            foreach (var m in list.RootElement.GetProperty("moments").EnumerateArray())
            {
                // in small steps: slides go on by themselves
                var until = m.GetProperty("Seconds").GetDouble() * 1000;
                while (h.Now < until - 1e-6) h.Wait(Math.Min(10, until - h.Now));
                Assert.Equal(m.GetProperty("Slide").GetInt32(), h.Session.Run.Index + 1);
                var what = m.GetProperty("What").GetString()!;
                if (rows.Count == 0 || rows[^1].Name != what || rows[^1].Shots.Count == 8) rows.Add((what, []));
                rows[^1].Shots.Add(h.Picture());
            }
            ShowHarness.Save(ShowHarness.Sheet([.. rows.Select(static r => (r.Name, (IReadOnlyList<BitmapSource>)r.Shots))]), Path.Combine("clip", "ours"));
            var end = list.RootElement.GetProperty("seconds").GetDouble() * 1000;
            while (!h.Session.Run.IsOver && h.Now < 60000) h.Wait(10);
            Assert.InRange(h.Now, end - 60, end + 300);
        });
    }

    /// <summary>The decks for PowerPoint's films as our own film, a picture for every thirtieth of a second (clip\ours\0000.png …), to lay beside the ones PowerPoint makes.</summary>
    [Theory]
    [InlineData("clip")]
    [InlineData("clip2")]
    public void ClipFilm(string deck)
    {
        if (ShowHarness.PictureFolder is not { } folder || !File.Exists(Path.Combine(folder, deck, "show-moments.pptx"))) return;
        ShowHarness.Run(() =>
        {
            var to = Directory.CreateDirectory(Path.Combine(folder, deck, "ours")).FullName;
            foreach (var old in Directory.GetFiles(to, "*.png")) File.Delete(old);
            using var h = new ShowHarness(SlideSamples.Open(Path.Combine(folder, deck, "show-moments.pptx")), width: 640);
            // when each slide began: PowerPoint and this show wait differently long between them
            var starts = new List<string>();
            for (var i = 0; !h.Session.Run.IsOver && i < 3600; i++)
            {
                while (h.Now < i * 1000 / 30.0 - 1e-6)
                {
                    h.Wait(Math.Min(10, i * 1000 / 30.0 - h.Now));
                    if (h.Session.Run.Index >= starts.Count) starts.Add(h.Now.ToString("0.0", System.Globalization.CultureInfo.InvariantCulture));
                }
                ShowHarness.Save(h.Picture(), Path.Combine(deck, "ours", i.ToString("0000")));
            }
            File.WriteAllLines(Path.Combine(to, "starts.txt"), starts);
        });
    }

    /// <summary>Every effect of the references, played on the slide they were made with.</summary>
    [Fact]
    public void Effects()
    {
        if (ShowHarness.PictureFolder is null || EffectFiles.Folder is null) return;
        var micro = Path.Combine(Path.GetDirectoryName(Path.GetDirectoryName(EffectFiles.Folder))!, "micro", "effects-base.pptx");
        if (!File.Exists(micro)) return;
        // the directions the corners are asked for by numbers nobody uses look like others
        var names = ((IEnumerable<object[]>)EffectFiles.Animations()).Select(static x => (string)x[0]).Where(static n => !(n.Contains(".dir") && (n.Contains("box") || n.Contains("circle") || n.Contains("diamond") || n.Contains("plus")) && !n.EndsWith("dir16") && !n.EndsWith("dir17")) && !n.StartsWith("anim.path1") && !n.Contains("level")).ToList();
        ShowHarness.Run(() =>
        {
            var rows = new List<(string, IReadOnlyList<BitmapSource>)>();
            foreach (var name in names)
            {
                var xml = File.ReadAllText(Path.Combine(EffectFiles.Folder, "animations", name + ".xml"));
                var bytes = EffectFiles.WithTiming(File.ReadAllBytes(micro), xml[xml.IndexOf("<p:timing", StringComparison.Ordinal)..]);
                using var h = new ShowHarness(SlideSamples.Open(bytes), width: 160);
                h.Wait(100);
                var run = h.Session.Run.Run;
                if (run.Done == 0 && !run.AtEnd) h.Session.Forward();
                else if (run.Steps == 0) h.Session.Do(static (r, now) => r.Run.Trigger(3, now));
                var from = h.Now;
                var length = Math.Max(run.EndsAt - from, 1);
                var shots = new List<BitmapSource>();
                foreach (var s in new[] { 0.02, 0.2, 0.4, 0.6, 0.8, 1 })
                {
                    h.Wait(from + length * s - h.Now + (s == 1 ? 1 : 0));
                    shots.Add(h.Picture());
                }
                rows.Add((name.Replace("anim.", "").Replace("option.", ""), shots));
            }
            for (var i = 0; i < rows.Count; i += 36) ShowHarness.Save(ShowHarness.Sheet([.. rows.Skip(i).Take(36)], 2), "effects-" + (i / 36 + 1));
        });
    }
}
