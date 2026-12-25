using BetterNotepad.Office.Wpf.Fonts;

namespace BetterNotepad.Office.Tests.Layout;

/// <summary>What fonts give the layout, measured in Word: pairs of glyphs, height of lines.</summary>
public class FontTests
{
    /// <summary>Pairs from GPOS count between letters and spaces too, those of the old table never.</summary>
    [Theory]
    [InlineData("Constantia", true)]
    [InlineData("Times New Roman", true)]
    [InlineData("Garamond", false)]
    public void Spaces_are_kerned(string name, bool kerned)
    {
        if (!FontLibrary.Has(name)) return;
        double Width(string more) => Pages.Of(Pages.P("w A", rpr: Pages.Font(name, 40).Replace("<w:sz ", more + "<w:sz ", StringComparison.Ordinal))).Pages[0].Lines[0] is var l ? l.Right - l.Left : 0;
        Assert.Equal(kerned, Width("<w:kern w:val=\"2\"/>") < Width("") - 0.2);
    }

    /// <summary>Lines in East Asian fonts are 1.3 times as high as the font says, also for Latin letters in them.</summary>
    [Theory]
    [InlineData("SimSun", 1.3)]
    [InlineData("MS Gothic", 1.3)]
    [InlineData("Malgun Gothic", 1.729)]
    public void Lines_in_East_Asian_fonts(string name, double height)
    {
        if (!FontLibrary.Has(name)) return;
        Assert.Equal(height * 20, Pages.Of(Pages.P("Latin", rpr: Pages.Font(name, 20))).Pages[0].Lines[0].Height, 0.05);
    }

    /// <summary>Segoe UI has other pairs in GPOS than in its old table, Tahoma has only the old one, which text with ligatures does not use.</summary>
    [Theory]
    [InlineData("Segoe UI", 'P', '.', false, false)]
    [InlineData("Segoe UI", 'W', 'e', false, true)]
    [InlineData("Segoe UI", 'W', 'e', true, true)]
    [InlineData("Tahoma", 'T', 'e', false, true)]
    [InlineData("Tahoma", 'T', 'e', true, false)]
    [InlineData("Calibri", 'T', 'o', false, true)]
    [InlineData("Calibri", 'n', 'n', false, false)]
    public void Pairs_come_from_the_table_Word_uses(string name, char left, char right, bool openType, bool closer)
    {
        if (!FontLibrary.Has(name)) return;
        var face = FontLibrary.Get(name);
        Assert.Equal(closer, face.Kern(face.GlyphOf(left), face.GlyphOf(right), openType) < -0.005);
    }

    /// <summary>Families WPF files as weights and widths of others; text in them must not come out in Times New Roman.</summary>
    [Theory]
    [InlineData("Eras Light ITC", "ERASLGHT.TTF", 0.7007)]
    [InlineData("Eras Bold ITC", "ERASBD.TTF", null)]
    [InlineData("Franklin Gothic Medium Cond", "FRAMDCN.TTF", null)]
    [InlineData("Franklin Gothic Demi Cond", "FRADMCN.TTF", null)]
    public void Families_under_another_name_are_found(string family, string file, double? wide)
    {
        if (!File.Exists(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Fonts), file))) return;
        var face = FontLibrary.Get(family);
        Assert.False(face.IsSubstitute);
        Assert.Equal(file, face.Glyphs.FontUri.Segments[^1], ignoreCase: true);
        if (wide is { } w) Assert.Equal(w, face.Advance(face.GlyphOf('H')), 0.0005);
        Assert.True(FontLibrary.Get("Nobody has this one").IsSubstitute);
    }
}
