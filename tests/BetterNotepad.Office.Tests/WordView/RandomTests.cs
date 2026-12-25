using System.Windows;
using System.Windows.Input;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Wpf.View;

namespace BetterNotepad.Office.Tests.WordViews;

/// <summary>Keys, clicks, drags and commands in any order: the view must take all of it, and undo must lead back to the beginning.</summary>
public class RandomTests
{
    private static readonly Key[] Keys = [Key.Left, Key.Right, Key.Up, Key.Down, Key.Home, Key.End, Key.PageDown, Key.PageUp, Key.Enter, Key.Back, Key.Delete, Key.Tab, Key.Escape];

    [Theory]
    [InlineData("03-thesis", 1)]
    [InlineData("04-report-tables", 2)]
    [InlineData("06-images", 3)]
    [InlineData("08-sections-headers", 4)]
    [InlineData("09-equations", 5)]
    [InlineData("10-comments", 6)]
    [InlineData("12-shapes", 7)]
    [InlineData("07-columns", 8)]
    [InlineData("11-tracked-changes", 9)]
    [InlineData("02-cv-table", 10)]
    [InlineData("15-tabs-borders-dropcap", 11)]
    [InlineData("boxes", 12), InlineData("boxes", 13), InlineData("boxes", 14)]
    public void Anything_goes(string name, int seed)
    {
        if (ViewHarness.Corpus() is not { } corpus) return;
        // BN_ROUNDS: more rounds for a long run by hand
        for (var round = 0; round < (int.TryParse(Environment.GetEnvironmentVariable("BN_ROUNDS"), out var n) ? n : 1); round++) Round(corpus, name, seed + round * 100);
    }

    private static void Round(string corpus, string name, int seed)
    {
        ViewHarness.Run(() =>
        {
            using var h = name == "boxes" ? ViewHarness.Of(BoxSamples.All) : ViewHarness.Open(Path.Combine(corpus, name + ".docx"));
            var random = new Random(seed * 7919);
            var log = new List<string>();
            var commands = Wpf.Ribbon.WordRibbon.Definition.Commands().Where(c => c.Value.Length == 0 && !c.Id.StartsWith("word.zoom", StringComparison.Ordinal)).Select(c => c.Id).ToArray();
            Point Any() => new(random.Next(40, 1060), random.Next(5, 860));
            try
            {
                for (var i = 0; i < 260; i++)
                {
                    var mods = (random.Next(4) == 0 ? ModifierKeys.Shift : 0) | (random.Next(5) == 0 ? ModifierKeys.Control : 0);
                    switch (random.Next(10))
                    {
                        case 0 or 1:
                            Say("type");
                            h.Type("ab ");
                            break;
                        case 2 or 3:
                            var k = Keys[random.Next(Keys.Length)];
                            Say(mods + "+" + k);
                            h.Key(k, mods);
                            break;
                        case 4:
                            Point p = Any();
                            var clicks = random.Next(1, 4);
                            Say($"click {p} ×{clicks} {mods}");
                            h.Click(p, clicks, mods);
                            break;
                        case 5:
                            Point a = Any(), b = Any();
                            Say($"drag {a} → {b}");
                            h.DragMouse(a, b, mods, steps: 3);
                            break;
                        case 6:
                            var c = commands[random.Next(commands.Length)];
                            Say(c);
                            h.View.RunCommand(c);
                            break;
                        case 9:
                            Say("form");
                            if (h.View.LastForm is { } form)
                            {
                                var values = form.Fields.Where(f => f.Key.Length > 0).ToDictionary(f => f.Key, f => (object)(f switch { Wpf.Controls.FormText t => t.Value.Length > 0 ? t.Value : "Abc", Wpf.Controls.FormNumber v => v.Value, Wpf.Controls.FormCheck q => random.Next(2) == 0, Wpf.Controls.FormChoice o => random.Next(o.Options.Count), _ => "" }));
                                if (form.Check?.Invoke(values) is null) form.Done(values);
                            }
                            break;
                        case 7:
                            Say("scroll");
                            h.View.ScrollToPage(random.Next(Math.Max(1, h.View.Status.Pages)));
                            h.View.Hover(Any());
                            break;
                        case 8:
                            Say("undo");
                            h.Key(random.Next(3) == 0 ? Key.Y : Key.Z, ModifierKeys.Control);
                            break;
                    }
                    if (random.Next(3) == 0) h.Settle();
                    Assert.True(h.Document.IsValid(h.Editor.Caret));
                    Assert.True(!h.View.IsPreviewing || h.View.MathBox is not null, "A preview is left over: " + string.Join(", ", log.TakeLast(12)));
                }
                h.Key(Key.Escape);
                h.Key(Key.Escape);
                h.Settle();
                Assert.True(ReferenceEquals(h.Document, h.View.Shown!.Document), $"The pages are not those of the document (preview {h.View.IsPreviewing}, all pages {h.View.CompleteLayout is not null}, text box {h.View.InBox}, equation {h.View.MathBox is not null}); before: {string.Join(", ", log.TakeLast(30))}");
                var saved = global::BetterNotepad.Word.Writing.WordWriter.Save(h.Document, h.Editor.Package);
                _ = global::BetterNotepad.Word.Reading.WordReader.Read(global::BetterNotepad.Office.Package.OfficePackage.Open(saved));
                for (var i = 0; i < 2000 && h.Editor.Undo(); i++) { }
                Assert.False(h.Editor.IsModified);
            }
            catch (Exception ex) when (ex is not Xunit.Sdk.XunitException || log.Count > 0)
            {
                throw new InvalidOperationException($"seed {seed}, after {log.Count} steps, the last: {string.Join(", ", log.TakeLast(6))}: {ex.GetType().Name} {ex.Message}\n{ex.StackTrace}", ex);
            }

            void Say(string s) => log.Add(s);
        });
    }
}
