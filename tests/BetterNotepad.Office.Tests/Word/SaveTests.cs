using BetterNotepad.Office.Package;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Office.Tests.Word;

/// <summary>Saving changes only what was edited.</summary>
public class SaveTests
{
    public static IEnumerable<object[]> Documents => Samples.Names;

    [Theory, MemberData(nameof(Documents))]
    public void Without_an_edit_every_part_stays_byte_for_byte(string name)
    {
        using var p = Samples.Open(name);
        using var saved = OfficePackage.Open(WordWriter.Save(WordReader.Read(p), p));
        Assert.Equal(p.PartNames.Order(), saved.PartNames.Order());
        foreach (var part in p.PartNames) Assert.True(p.ReadBytes(part).AsSpan().SequenceEqual(saved.ReadBytes(part)), part + " changed");
    }

    [Theory, MemberData(nameof(Documents))]
    public void Reading_is_sound(string name)
    {
        using var p = Samples.Open(name);
        var d = WordReader.Read(p);
        Invariants.Check(d, Invariants.Loose(d));
    }

    /// <summary>Typing into a paragraph changes the characters between its tags and nothing else, in tables too.</summary>
    [Theory, MemberData(nameof(Documents))]
    public void An_edit_changes_only_its_paragraph(string name)
    {
        using var p = Samples.Open(name);
        var d = WordReader.Read(p);
        var text = p.ReadText(d.Part);
        var body = text.IndexOf("body", StringComparison.Ordinal);
        var paragraphs = d.Paragraphs(StoryId.Body).Where(x => x.Paragraph.Source.Exists).ToList();
        foreach (var (path, para) in paragraphs.Where((_, i) => i % Math.Max(1, paragraphs.Count / 25) == 0))
        {
            var e = new DocumentEditor(d, p);
            e.Select(new DocPosition(StoryId.Body, path, para.Text.Length / 2));
            e.TypeText("Ω");
            using var saved = OfficePackage.Open(Invariants.SavesAndReads(e.Document, p));
            var now = saved.ReadText(d.Part);
            var shift = now.IndexOf("body", StringComparison.Ordinal) - body; // the root may have got a declaration
            Assert.Equal(text[body..para.Source.Start], now[(body + shift)..(para.Source.Start + shift)]);
            Assert.EndsWith(text[para.Source.End..], now, StringComparison.Ordinal);
            Assert.Contains("Ω", now[(para.Source.Start + shift)..^(text.Length - para.Source.End)], StringComparison.Ordinal);
            foreach (var part in p.PartNames)
                if (part != d.Part && part != "docProps/core.xml") Assert.True(p.ReadBytes(part).AsSpan().SequenceEqual(saved.ReadBytes(part)), part + " changed");
        }
    }

    [Theory, MemberData(nameof(Documents))]
    public void Every_paragraph_written_anew_reads_back_equal(string name)
    {
        using var p = Samples.Open(name);
        var d = WordReader.Read(p);
        var all = d;
        foreach (var s in d.AllStories())
            foreach (var (path, para) in BlockTree.Paragraphs(s.Blocks, BlockPath.Root))
                if (!para.Implied) all = all.WithBlock(s.Id, path, para.Fresh().WithSection(para.Section).WithAttributes(para.Attributes));
        Invariants.SavesAndReads(all, p);
    }

    /// <summary>A page field without a result gets a place for its number, one that has a result keeps exactly that.</summary>
    [Theory, InlineData("<w:r><w:t>12</w:t></w:r>", "p. 12"), InlineData("", "p. 1")]
    public void A_simple_page_field_keeps_its_number(string result, string text)
    {
        using var p = NewDocument.Create("en-US");
        var xml = p.ReadText("word/document.xml");
        p.SetText("word/document.xml", xml.Replace("<w:p/>", "<w:p><w:r><w:t xml:space=\"preserve\">p. </w:t></w:r><w:fldSimple w:instr=\" PAGE \">" + result + "</w:fldSimple></w:p>", StringComparison.Ordinal));
        var d = WordReader.Read(p);
        var (path, para) = d.Paragraphs(StoryId.Body).First();
        Assert.Equal(text, para.Text);
        using var saved = OfficePackage.Open(WordWriter.Save(d.WithBlock(StoryId.Body, path, para.Fresh()), p));
        Assert.Equal(text, WordReader.Read(saved).Paragraphs(StoryId.Body).First().Paragraph.Text);
    }

    [Fact]
    public void A_new_document_is_read_and_typed_into()
    {
        using var p = NewDocument.Create("pl-PL");
        var d = WordReader.Read(p);
        Assert.Equal(11906, d.LastSection.PageWidth);
        var f = d.Styles.Resolve(RunProps.Empty, d.Styles.DefaultParagraphStyle);
        Assert.Equal(("Calibri", 11.0), (f.Ascii, f.Size));
        var h = d.Styles.Resolve(new ParaProps { Style = d.Styles.ByName("heading 1")!.Id });
        Assert.Equal((0, 12.0), (h.OutlineLevel, h.SpaceBefore));
        var e = new DocumentEditor(d, p);
        e.TypeText("Zażółć");
        e.InsertParagraph();
        e.TypeText("gęślą  jaźń");
        using var saved = OfficePackage.Open(Invariants.SavesAndReads(e.Document, p));
        Assert.Equal(["Zażółć", "gęślą  jaźń"], WordReader.Read(saved).Body.Blocks.Cast<Paragraph>().Select(x => x.Text));
    }
}
