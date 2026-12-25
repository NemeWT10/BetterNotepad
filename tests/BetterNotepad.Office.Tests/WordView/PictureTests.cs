using System.Windows;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Office.Tests.WordViews;

/// <summary>Draws the view with documents of the corpus into PNG files to look at (not run where the corpus is missing).</summary>
public class PictureTests
{
    [Theory]
    [InlineData("01-letter", false, 1.0)]
    [InlineData("03-thesis", false, 0.9)]
    [InlineData("04-report-tables", true, 0.8)]
    [InlineData("06-images", true, 1.0)]
    public void Pages(string name, bool dark, double zoom)
    {
        if (ViewHarness.Corpus() is not { } corpus) return;
        ViewHarness.Run(() =>
        {
            using var h = ViewHarness.Open(Path.Combine(corpus, name + ".docx"), dark, 1300, 950);
            h.View.Zoom = zoom;
            h.Settle();
            h.Save("page-" + name + (dark ? "-dark" : ""));
            Assert.True(h.View.Status.Pages > 0);
        });
    }

    /// <summary>The view while something is going on: selections, bars, drags, panels.</summary>
    [Theory]
    [InlineData("picture", false)]
    [InlineData("picture", true)]
    [InlineData("drag", false)]
    [InlineData("crop", true)]
    [InlineData("comments", false)]
    [InlineData("comments", true)]
    [InlineData("table", false)]
    [InlineData("table", true)]
    [InlineData("cells", false)]
    [InlineData("find", false)]
    [InlineData("find", true)]
    [InlineData("marks", false)]
    [InlineData("paper", true)]
    [InlineData("paper2", true)]
    [InlineData("header", false)]
    [InlineData("equation", false)]
    [InlineData("link", true)]
    [InlineData("many", true)]
    [InlineData("chart", true)]
    [InlineData("textbox", false)]
    [InlineData("blank", false)]
    [InlineData("blank", true)]
    [InlineData("correction", false)]
    [InlineData("correction", true)]
    [InlineData("number", false)]
    [InlineData("turn", false)]
    [InlineData("paste", true)]
    [InlineData("dropblock", false)]
    public void Scenes(string scene, bool dark)
    {
        if (ViewHarness.Corpus() is not { } corpus) return;
        ViewHarness.Run(() =>
        {
            var name = scene switch
            {
                "picture" or "drag" or "crop" or "paper" => "06-images", "comments" => "10-comments", "table" or "cells" or "paper2" => "04-report-tables", "find" or "marks" or "link" or "many" => "03-thesis", "header" => "08-sections-headers", "equation" => "09-equations", "chart" => "13-charts", "blank" or "correction" or "turn" or "paste" or "dropblock" => "03-thesis", "number" => "05-lists", _ => "12-shapes",
            };
            using var h = ViewHarness.Open(Path.Combine(corpus, name + ".docx"), dark, 1300, 900);
            h.View.ShowsCaretAlways = true;
            Act(h, scene);
            h.Save("scene-" + scene + (dark ? "-dark" : ""));
        });
    }

    private static void Act(ViewHarness h, string scene)
    {
        DocPosition Find(string text) => h.Editor.Find(new FindOptions(text))[0].Start;
        DocPosition Float(int n) => h.View.Shown!.Pages.SelectMany(p => p.Floats).ElementAt(n).Anchor;
        void SelectObject(DocPosition at)
        {
            h.View.GoTo(new DocRange(at, at.At(at.Offset + 1)));
            h.Settle();
        }
        switch (scene)
        {
            case "picture": SelectObject(Float(0)); break;
            case "drag":
                SelectObject(Float(0));
                var o = h.View.PlaceOf(Float(0))!.Value;
                var f = h.View.Surface.ToSurface(o.Page, o.Bounds);
                var body = h.View.Surface.ToSurface(o.Page, h.View.Shown!.Pages[o.Page].Body);
                h.DragMouse(new Point(f.X + 60, f.Y + 60), new Point(f.X + 60 + body.Right - f.Right - 3, f.Y + 110), release: false);
                h.Settle();
                break;
            case "crop":
                SelectObject(Float(0));
                h.View.StartCrop();
                var c = h.View.PlaceOf(Float(0))!.Value;
                var g = h.View.Surface.ToSurface(c.Page, c.Bounds);
                h.DragMouse(g.BottomRight, g.BottomRight - new Vector(70, 50));
                break;
            case "comments":
                h.View.RunCommand("word.comment.next");
                h.Settle();
                break;
            case "table":
                var page = h.View.Shown!.Pages.First(p => p.Tables.Count > 0);
                h.View.GoTo(h.Document.FirstIn(StoryId.Body, page.Tables[0].Path.CellOf(1, 1)));
                h.Settle();
                h.View.Hover(h.View.Surface.ToSurface(page.Index, new Point(page.Tables[0].Bounds.Left, page.Tables[0].Rows[2].Bottom)) - new Vector(12, 0));
                break;
            case "cells":
                var t = h.View.Shown!.Pages.First(p => p.Tables.Count > 0).Tables[0];
                h.View.GoTo(new DocRange(h.Document.FirstIn(StoryId.Body, t.Path.CellOf(1, 1)), h.Document.LastIn(StoryId.Body, t.Path.CellOf(3, 2))));
                h.Settle();
                break;
            case "find":
                h.View.Options = h.View.Options with { Navigation = true };
                h.Resize(1300, 900);
                h.View.OpenFind(true);
                h.View.Finder!.Pattern = "energii";
                Thread.Sleep(220);
                ViewHarness.Pump();
                h.Settle();
                break;
            case "marks":
                h.View.Options = h.View.Options with { Marks = true, Navigation = true };
                h.View.GoTo(h.Editor.Headings()[2].Position);
                h.Settle();
                break;
            case "paper" or "paper2":
                h.View.Options = h.View.Options with { DarkPaper = true };
                h.View.SelectAll();
                h.View.Editor.Select(new DocRange(ViewHarness.At(1, 3), ViewHarness.At(1, 60)));
                h.Settle();
                break;
            case "header":
                h.View.RunCommand("word.header.edit");
                h.Settle();
                break;
            case "equation":
                var m = h.Document.Paragraphs(StoryId.Body).First(p => p.Paragraph.Objects.Any(x => x.Object is MathObject));
                var at = new DocPosition(StoryId.Body, m.Path, m.Paragraph.Objects.First(x => x.Object is MathObject).Offset);
                h.View.GoTo(at);
                h.Settle();
                h.View.EditEquation(at);
                h.View.MathBox!.Editor.Type("+a/b ");
                h.Settle();
                break;
            case "link":
                h.Editor.Select(new DocRange(Find("Praca magisterska"), Find("Praca magisterska").At(5)));
                h.Editor.SetLink("https://www.example.com/raport/2026");
                h.Settle();
                h.View.ShowLinkCard(h.Editor.LinkAt(Find("Praca magisterska").At(2))!, 0);
                break;
            case "blank":
                h.Editor.Select(new DocPosition(StoryId.Body, h.View.Shown!.Pages[1].Paragraphs[2].Path, 0));
                h.Editor.InsertPageBreak();
                h.Editor.InsertPageBreak();
                h.View.GoTo(ViewHarness.At(0, 0));
                h.Settle();
                h.View.ScrollToPage(h.View.Shown!.Pages.ToList().FindIndex(x => x.Lines.All(l => l.Paragraph.Story.Kind != StoryKind.Body || l.ToString().Trim().Length == 0)));
                break;
            case "correction":
                h.View.GoTo(Find("Praca magisterska"));
                h.Type("Trzy \"słowa ");
                h.Settle();
                var typed = h.PointOf(h.Editor.Caret.At(h.Editor.Caret.Offset - 7));
                h.View.Hover(typed + new Vector(2, 2));
                break;
            case "number":
                var label = h.View.Shown!.Pages[0].Paragraphs.First(x => x.Label is { Length: > 1 } && !x.LabelBounds.IsEmpty);
                h.Click(h.View.Surface.ToSurface(0, new Point(label.LabelBounds.X + 2, label.LabelBounds.Y + 5)));
                break;
            case "turn":
                h.View.GoTo(new DocPosition(StoryId.Body, h.View.Shown!.Pages[2].Paragraphs[2].Path, 0));
                h.View.RunCommand("word.page.turn");
                h.Settle();
                h.View.Zoom = 0.45;
                h.Settle();
                h.View.ScrollToPage(1);
                break;
            case "paste":
                h.View.GoTo(h.Editor.Headings()[1].Position);
                h.Clipboard = new DataObject(DataFormats.Html, "<html><body><!--StartFragment--><h2 style='color:red'>Dane z sieci</h2><p style='font:20px Comic Sans MS'>Tekst z <b>pogrubieniem</b> i <a href='https://example.com'>linkiem</a>.</p><ul><li>jeden</li><li>dwa</li></ul><table border=1 width=1400><tr><td>A</td><td>B</td><td>C</td></tr><tr><td>1</td><td>2</td><td>3</td></tr></table><!--EndFragment--></body></html>");
                h.View.RunCommand("word.paste");
                h.Settle();
                break;
            case "dropblock":
                h.View.GoTo(Find("Praca magisterska"));
                h.View.InsertPictures([(ObjectTests.Picture(260, 150), "a")]);
                h.Settle();
                var block = h.View.PlaceOf(h.View.SelectedObject!.Value.At)!.Value;
                var from = h.View.Surface.ToSurface(block.Page, block.Bounds);
                h.DragMouse(new Point(from.X + 60, from.Y + 60), new Point(from.X + 160, from.Y + 460), release: false);
                h.SettlePreview();
                break;
            case "many":
                h.View.Zoom = 0.4;
                h.Settle();
                break;
            case "chart":
                var d = h.Document.Paragraphs(StoryId.Body).First(p => p.Paragraph.Objects.Any(x => x.Object is DrawingObject));
                SelectObject(new DocPosition(StoryId.Body, d.Path, d.Paragraph.Objects[0].Offset));
                h.View.RunCommand("word.chart.data");
                break;
            case "textbox":
                h.Editor.Select(h.Document.Start(StoryId.Body));
                h.View.RunCommand("word.textbox");
                h.Settle();
                h.Type("Nowe pole tekstowe z dłuższym tekstem, który zajmuje kilka wierszy.");
                h.Settle();
                break;
        }
        h.Resize(1300, 900);
        h.Settle();
    }
}
