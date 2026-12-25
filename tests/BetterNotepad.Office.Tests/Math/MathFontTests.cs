using BetterNotepad.Office.Wpf.Equations;

namespace BetterNotepad.Office.Tests.Equations;

/// <summary>The MATH table of Cambria Math, read by hand.</summary>
public class MathFontTests
{
    private static readonly MathFont Font = MathFont.Get("Cambria Math");

    private static ushort Glyph(string s) => Font.Face.GlyphOf(char.ConvertToUtf32(s, 0));

    [Fact]
    public void Constants()
    {
        Assert.True(Font.HasMath);
        Assert.Equal(0.73, Font.ScriptScale, 3);
        Assert.Equal(585 / 2048.0, Font.AxisHeight, 4);
        Assert.Equal(133 / 2048.0, Font.FractionRuleThickness, 4);
        Assert.Equal(-640 / 2048.0, Font.RadicalKernAfterDegree, 4);
        Assert.Equal(0.65, Font.RadicalDegreeBottomRaise, 3);
    }

    [Fact]
    public void Brackets_have_bigger_forms_and_pieces()
    {
        var s = Font.Vertical(Glyph("("))!;
        Assert.Equal(s.Variants.Select(v => v.Size).Order(), s.Variants.Select(v => v.Size));
        Assert.Contains(s.Parts, p => p.Extender);
        Assert.NotNull(Font.Horizontal(Glyph("⏞")));
        Assert.Null(Font.Vertical(Glyph("a")));
    }

    [Fact]
    public void Corrections_and_forms_for_small_sizes()
    {
        var f = Glyph("\U0001D453");
        Assert.InRange(Font.Italic(f), 0.01, 0.1);
        Assert.InRange(Font.AccentAt(f), 0.3, 0.6);
        Assert.True(Font.CutIn(f, MathFont.Corner.BottomRight, 0) < -0.1);
        Assert.NotEqual(Glyph("2"), Font.ForScript(Glyph("2"), 1));
        Assert.NotEqual(Glyph("\U0001D456"), Font.Dotless(Glyph("\U0001D456")));
        Assert.InRange(Font.Ink(Glyph("x")).Top, 0.4, 0.55);
    }

    [Fact]
    public void A_font_without_the_table_gives_the_standard_one() => Assert.Same(Font, MathFont.Get("Calibri"));
}
