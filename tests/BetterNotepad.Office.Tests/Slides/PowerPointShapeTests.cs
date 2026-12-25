using System.Text.Json;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>What we write next to what PowerPoint writes for the same thing (ref\effects of the slides corpus; without it there is nothing to compare).</summary>
public sealed class PowerPointShapeTests
{
    internal static string? Folder => SlideSamples.CorpusFiles().Select(static f => Path.Combine(Path.GetDirectoryName(Path.GetDirectoryName(f)!)!, "ref", "effects")).FirstOrDefault(Directory.Exists);

    [Fact]
    public void All77ShapeStylesAreTheSame()
    {
        if (Folder is not { } folder) return;
        using var json = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "styles.json")));
        var list = json.RootElement.GetProperty("shape-styles").EnumerateArray().ToList();
        Assert.Equal(77, list.Count);
        string[] colors = ["dk1", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"];
        foreach (var s in list)
        {
            var i = s.GetProperty("number").GetInt32() - 1;
            var ours = new ShapeStyleSpec(colors[i % 7], i / 7);
            Assert.Equal((i + 1, s.GetProperty("style").GetString()), (i + 1, ShapeStyles.Of(ours, false)));
            Assert.Equal((i + 1, s.GetProperty("spPr").GetString()), (i + 1, "<p:spPr>" + string.Concat(ShapeStyles.OwnLook(ours)) + "</p:spPr>"));
        }
    }

    [Fact]
    public void TheThemeOfNewPresentationsHasTheValuesOfTheOfficeTheme()
    {
        if (Folder is not { } folder) return;
        XElem theirs = XmlParser.Parse(File.ReadAllText(Path.Combine(folder, "new-theme1.xml"))), ours = XmlParser.Parse(ThemeXml.Current());
        Assert.Equal(Values(theirs.Child("a:themeElements")!), Values(ours.Child("a:themeElements")!));
        Assert.Equal(Values(theirs.Child("a:objectDefaults")!), Values(ours.Child("a:objectDefaults")!));

        // the names of the schemes are in the language of the program
        static string Values(XElem e) => $"<{e.Name}{string.Concat(e.Attrs.Where(static a => a.Name != "name").Select(static a => $" {a.Name}={a.Value}"))}>\n{string.Concat(e.Children.Select(Values))}";
    }

    [Theory, InlineData("rectangle"), InlineData("ellipse"), InlineData("line"), InlineData("connector-elbow"), InlineData("connector-curve")]
    public void NewShapesLookLikePowerPoints(string name)
    {
        if (Folder is not { } folder) return;
        using var package = NewPresentation.Create("pl-PL");
        var editor = new PresentationEditor(PresentationReader.Read(package), package);
        var box = new ShapeBox(0, 0, 1000000, 500000);
        var id = name switch
        {
            "rectangle" => editor.AddShape("rect", box), "ellipse" => editor.AddShape("ellipse", box), "line" => editor.AddShape("line", box),
            "connector-elbow" => editor.AddConnector("bentConnector3", (0, 0), (1000000, 500000)), _ => editor.AddConnector("curvedConnector3", (0, 0), (1000000, 500000)),
        };
        var file = File.ReadAllText(Path.Combine(folder, "inserted", name + ".xml"));
        Assert.Equal(Structure(file), Structure(editor.Page!.Find(id)!.Xml));

        // ids, names and places are the shape's own; the line style is the theme's, which is another one in the file PowerPoint used
        static string Structure(string xml) => Regex.Replace(Regex.Replace(Regex.Replace(xml.Trim(), " (id|name|x|y|cx|cy)=\"[^\"]*\"", " $1=\"\""), "<a:lnRef idx=\"[12]\"><a:schemeClr val=\"accent1\"/>", "<a:lnRef>"), "<a:effectRef idx=\"[01]\"><a:schemeClr val=\"accent1\"/>", "<a:effectRef>");
    }
}
