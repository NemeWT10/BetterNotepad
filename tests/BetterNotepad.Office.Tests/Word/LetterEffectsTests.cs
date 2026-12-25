using BetterNotepad.Word.Reading;

namespace BetterNotepad.Office.Tests.Word;

/// <summary>Effects of letters are elements of drawings under another prefix; what shines through is counted the other way round.</summary>
public class LetterEffectsTests
{
    /// <summary>Written by Word for a fill set to 20 and 70 % transparency; its PDF shows them 80 and 30 % red.</summary>
    [Theory]
    [InlineData(20000, 80000)]
    [InlineData(70000, 30000)]
    [InlineData(0, 100000)]
    public void Alpha_is_what_shines_through(int word, int drawing)
    {
        var root = LetterEffects.Parse($"<w14:textFill><w14:solidFill><w14:srgbClr w14:val=\"FF0000\"><w14:alpha w14:val=\"{word}\"/></w14:srgbClr></w14:solidFill></w14:textFill>");
        var color = root!.Path("a:textFill", "a:solidFill", "a:srgbClr")!;
        Assert.Equal("FF0000", color["val"]);
        Assert.Equal(drawing, color.Child("a:alpha")!.Int("val"));
    }

    [Fact]
    public void Damaged_effects_are_none() => Assert.Null(LetterEffects.Parse("<w14:textFill><w14:solidFill>"));
}
