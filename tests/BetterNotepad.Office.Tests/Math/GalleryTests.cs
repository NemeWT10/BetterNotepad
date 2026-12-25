using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using System.Windows.Media;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Wpf.Equations;

namespace BetterNotepad.Office.Tests.Equations;

/// <summary>What the equation tab offers: complete, insertable, named in both languages.</summary>
public class GalleryTests
{
    private static IEnumerable<MathGalleryItem> Items => MathGallery.Structures.SelectMany(c => c.Groups).SelectMany(g => g.Items).Concat(MathGallery.Equations);

    private static string AppTexts([CallerFilePath] string file = "") => File.ReadAllText(Path.Combine(Path.GetDirectoryName(file)!, "..", "..", "..", "src", "BetterNotepad", "Core", "Localization", "Strings.Math.cs"));

    [Fact]
    public void The_app_has_every_name_in_both_languages()
    {
        var app = Regex.Matches(AppTexts(), "\\[\"(?<key>math\\.[^\"]+)\"\\] = \\(\"(?<pl>[^\"]+)\", \"(?<en>[^\"]+)\"\\)").ToDictionary(m => m.Groups["key"].Value, m => m.Groups["en"].Value);
        var gallery = MathGallery.Texts().ToList();
        Assert.Equal(gallery.Count, gallery.Select(t => t.Key).Distinct().Count());
        Assert.All(gallery, t => Assert.Equal(t.English, app.GetValueOrDefault(t.Key)));
        Assert.Empty(app.Keys.Except(gallery.Select(t => t.Key)));
    }

    [Fact]
    public void Structures_are_built_and_can_be_inserted()
    {
        foreach (var item in Items)
        {
            Assert.False(item.Content.IsEmpty, item.Key);
            // what is left of the linear format was not understood
            Assert.DoesNotMatch("[√∛■█▒〖〗├┤│┬┴⒞¦\u2061_^@/]", string.Concat(Runs(item.Content).Where(r => !r.Style.Normal).Select(r => r.Text)).Replace("|", ""));
            var e = new MathEditor(new MathEquation { Display = true });
            e.Insert(item.Content);
            var omml = OmmlWriter.Write(e.Equation);
            Assert.Equal(omml, OmmlWriter.Write(OmmlReader.Read(omml)));
            if (e.EmptySlots() is { Count: > 0 } slots) Assert.Equal(slots[0], e.Caret);
            Assert.Contains("m:oMath", item.Omml);
        }
    }

    private static IEnumerable<MathRun> Runs(MathRow row) => row.Items.SelectMany(n => n switch { MathRun r => [r], MathStructure s => s.Slots.SelectMany(Runs), _ => [] });

    [Fact]
    public void Symbols_have_glyphs_and_most_a_name()
    {
        var font = MathFont.Get("Cambria Math");
        foreach (var g in MathGallery.Symbols)
        {
            Assert.Equal(g.Symbols.Count, g.Symbols.Distinct().Count());
            foreach (var s in g.Symbols)
            {
                var c = char.ConvertToUtf32(s, 0);
                Assert.True(Office.Wpf.Fonts.FontLibrary.For(font.Face, c).GlyphOf(c) != 0, $"{g.Key} U+{c:X}");
            }
        }
        Assert.Equal("\\alpha", MathSymbolGroup.Command("α"));
        Assert.All(MathGallery.Symbols.Single(g => g.Key == "math.sym.greek").Symbols, s => Assert.NotNull(MathSymbolGroup.Command(s)));
    }

    [Fact]
    public void Every_name_after_a_backslash_can_be_typed()
    {
        foreach (var (name, symbol) in MathSymbols.AllNames)
        {
            if (name is "begin" or "end" or "over" || MathSymbols.IsFunction(name)) continue;
            var e = new MathEditor(new MathEquation { Display = true });
            e.Type("\\" + name + " ");
            Assert.False(e.Equation.Lines[0].PlainText().Contains('\\') && symbol != "\\", name);
        }
    }

    [Fact]
    public void Previews_draw()
    {
        var factory = new MathFactory();
        var pieces = Items.Select(i => factory.Create(new MathEquation(i.Content), 14, Colors.Black, true, double.PositiveInfinity)).ToList();
        Assert.All(pieces, p => Assert.True(p.Width > 1 && p.Height > 1));
        const int Columns = 10;
        const double W = 150, H = 62;
        Pictures.Save("gallery", Columns * W, (pieces.Count + Columns - 1) / Columns * H, 1.2, dc =>
        {
            for (var i = 0; i < pieces.Count; i++)
            {
                var k = Math.Min(1, Math.Min((W - 8) / pieces[i].Width, (H - 6) / pieces[i].Height));
                dc.PushTransform(new MatrixTransform(k, 0, 0, k, i % Columns * W + 4, i / Columns * H + 3));
                pieces[i].Draw(dc);
                dc.Pop();
            }
        });
    }
}
