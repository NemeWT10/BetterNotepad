using System.Windows.Media;
using BetterNotepad.Word.Wpf.Rendering;
using static BetterNotepad.Office.Tests.Layout.Pages;

namespace BetterNotepad.Office.Tests.Layout;

/// <summary>A page recorded for dark paper: what letters stand on decides whether they turn light.</summary>
public class DarkPageTests
{
    private static readonly Color Light = Color.FromRgb(0xE8, 0xE8, 0xE8);

    private static readonly PageRenderOptions Dark = new() { Recolor = static c => c == Colors.Black ? Light : c, Paper = Color.FromRgb(0x1C, 0x1E, 0x26) };

    /// <summary>The colors of the letters of the first page, each once, in the order they are drawn.</summary>
    private static string Letters(string body, PageRenderOptions? options = null)
    {
        var found = new List<string>();
        Walk(PageRenderer.Record(Of(body).Pages[0], options ?? Dark));
        return string.Join(' ', found.Distinct());

        void Walk(DrawingGroup g)
        {
            foreach (var d in g.Children)
                if (d is DrawingGroup inner) Walk(inner);
                else if (d is GlyphRunDrawing { ForegroundBrush: SolidColorBrush { Color: var c } }) found.Add(c == Light ? "light" : c == Colors.Black ? "black" : c.ToString());
        }
    }

    /// <summary>A shape behind the text, over the first lines.</summary>
    private static string Behind(string fill) => Raw(Anchor(400, 200, 0, 0, "<wp:wrapNone/>").Replace("behindDoc=\"0\"", "behindDoc=\"1\"", StringComparison.Ordinal)
        .Replace("</a:prstGeom>", "</a:prstGeom>" + fill, StringComparison.Ordinal));

    private const string White = "<a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill>";
    private const string Equation = "<w:p><m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x=1</m:t></m:r></m:oMath></w:p>";

    [Fact]
    public void Text_and_equations_turn_light()
    {
        Assert.Equal("light", Letters(P("text") + Equation));
        Assert.Equal("black", Letters(P("text") + Equation, PageRenderOptions.Default));
    }

    [Fact]
    public void Text_over_a_white_shape_behind_it_stays_black() => Assert.Equal("black light", Letters(Behind(White) + P("over the shape") + Lines(30)));

    [Fact]
    public void A_shape_without_a_fill_is_no_ground() => Assert.Equal("light", Letters(Behind("<a:noFill/>") + P("over the shape") + Lines(30)));
}
