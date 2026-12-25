using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Office.Tests.Word;

/// <summary>One document made with every kind of insertion, from an empty one. BN_KEEP keeps it, to look at it in Word.</summary>
public class ShowcaseTests
{
    [Fact]
    public void Everything_in_one_document()
    {
        using var p = NewDocument.Create("en-US", "Somebody");
        var e = new DocumentEditor(WordReader.Read(p), p);

        void Line(string text, string? style = null)
        {
            e.Select(e.Document.End(StoryId.Body));
            if (e.Document.ParagraphAt(e.Caret).Text.Length > 0) e.InsertParagraph();
            e.ClearFormatting();
            e.TypeText(text);
            if (style is not null) e.ApplyStyle(e.EnsureStyle(style));
        }

        Line("Everything in one document", "Title");
        Line("Made from an empty file", "Subtitle");
        Line("First chapter", "heading 1");
        Line("Bold, italic, underlined, colored, marked, raised and lowered; a link; a note; a comment.");
        foreach (var (word, format) in new (string, TextFormat)[]
                 {
                     ("Bold", new() { Bold = true }), ("italic", new() { Italic = true }), ("underlined", new() { Underline = "double" }), ("colored",
                         new() { Color = WColor.Of(new Rgba(0xFFC00000)), Font = "Georgia", Size = 14 }),
                     ("marked", new() { Highlight = "yellow" }), ("raised", new() { Superscript = true }), ("lowered", new() { Subscript = true }),
                 })
        {
            e.Select(e.Find(new FindOptions(word) { MatchCase = true })[^1]);
            e.Format(format);
        }
        e.Select(e.Find(new FindOptions("a link"))[^1]);
        e.SetLink("https://example.org/");
        e.Select(e.Find(new FindOptions("a comment"))[^1]);
        var comment = e.AddComment("Is this right?", "Ann", "A");
        e.ReplyToComment(comment, "It is.", "Bob", "B");
        e.Select(new DocRange(e.Find(new FindOptions("a note"))[^1].End));
        e.InsertNote(false, "The text of the footnote.");
        foreach (var t in new[] { "First item", "Second item", "Below the second", "Third item" })
        {
            Line(t);
            e.SetList(ListTemplates.MultiLevel[1]);
            if (t.StartsWith("Below", StringComparison.Ordinal)) e.ChangeListLevel(1);
            else if (t.StartsWith("Third", StringComparison.Ordinal)) e.ChangeListLevel(-1);
        }
        foreach (var t in new[] { "A bullet", "Another bullet" })
        {
            Line(t);
            e.SetList(ListTemplates.Bullet("✓"));
        }
        Line("Tables and pictures", "heading 1");
        Line("");
        e.InsertTable(4, 3);
        for (var r = 0; r < 4; r++)
            for (var c = 0; c < 3; c++)
            {
                e.TypeText(r == 0 ? $"Column {c + 1}" : $"{r}.{c + 1}");
                if (r < 3 || c < 2) e.NextCell();
            }
        var table = e.TableAtSelection()!.Value.Table;
        e.SetTableStyle("Grid Table 4 Accent 1");
        e.Select(new DocRange(new DocPosition(StoryId.Body, table.InCell(1, 0), 0), new DocPosition(StoryId.Body, table.InCell(2, 0), 0)));
        e.MergeCells();
        e.SetCellAlign(CellAlign.Center, ParaAlign.Center);
        e.Select(new DocPosition(StoryId.Body, table.InCell(3, 2), 0));
        e.SplitCells(1, 2);
        e.InsertCaption("Table", ". Merged and split cells");
        Line("A picture stands to the right of this paragraph, and its text flows around it. " + string.Concat(Enumerable.Repeat("Words to fill the lines beside the picture. ", 8)));
        e.Select(e.Caret.At(0));
        e.InsertImage(new ImageData(Samples.Png) { Description = "two dots" }, new DrawingLayout { Wrap = WrapKind.Square, Width = 120, Height = 60, XFrom = "margin", XAlign = "right" });
        Line("");
        e.InsertImage(new ImageData(Samples.Png) { Size = (150, 40) });
        e.SetAlign(ParaAlign.Center);
        e.InsertCaption("Figure", ". A picture in the line");
        Line("An equation in the line: ");
        const string root = "<m:oMath><m:rad><m:radPr><m:degHide m:val=\"1\"/></m:radPr><m:deg/><m:e><m:r><m:t>x+1</m:t></m:r></m:e></m:rad></m:oMath>";
        e.InsertEquation(root);
        Line("See ");
        e.InsertReference(e.ReferenceTargets(ReferenceKind.Caption, "Figure")[0], ReferenceShow.LabelAndNumber);
        e.TypeText(" and ");
        e.InsertReference(e.ReferenceTargets(ReferenceKind.Heading)[0], ReferenceShow.Text);
        e.TypeText(".");
        e.InsertSectionBreak(SectionStart.NextPage);
        e.ChangeSection(s => s with { Landscape = true, PageWidth = 16838, PageHeight = 11906, Columns = 2 });
        Line("A wide page", "heading 2");
        Line(string.Concat(Enumerable.Repeat("Text in two columns. ", 60)));
        e.EditHeader(HeaderKind.Default, footer: false);
        e.TypeText("The header");
        e.EditHeader(HeaderKind.Default, footer: true);
        e.TypeText("Page ");
        e.InsertPageNumber();
        e.SetAlign(ParaAlign.Center);
        e.Select(new DocPosition(StoryId.Body, BlockPath.Root.Block(2), 0));
        e.InsertContents(new ContentsOptions { Title = "Contents" }, _ => "1");
        e.UpdateFields(_ => "1");

        Invariants.Check(e.Document);
        var bytes = Invariants.SavesAndReads(e.Document, p);
        if (Environment.GetEnvironmentVariable("BN_KEEP") is { Length: > 0 } folder) File.WriteAllBytes(Path.Combine(folder, "showcase.docx"), bytes);
    }
}
