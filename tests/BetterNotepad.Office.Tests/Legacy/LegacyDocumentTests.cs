using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Legacy;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Protection;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;

namespace BetterNotepad.Office.Tests.Legacy;

/// <summary>Old Word documents become docx files our own reader understands.</summary>
public class LegacyDocumentTests
{
    private static byte[] Docx(byte[] doc, string? password = null) => LegacyConverter.ConvertHere(ForeignFormat.Word, doc, password);

    [Fact]
    public void A_document_keeps_text_looks_lists_tables_notes_and_pages()
    {
        using var package = OfficePackage.Open(Docx(MicroDoc.Build()));
        var document = package.ReadText("word/document.xml");
        Assert.Contains("<w:pStyle w:val=\"Heading1\"/>", document);
        Assert.Contains("<w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\">gruby</w:t>", document);
        Assert.Contains("<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>", document);
        Assert.Contains("<w:footnoteReference w:id=\"1\"/>", document);
        Assert.Contains("<w:commentReference w:id=\"0\"/>", document);
        Assert.Contains("<w:pgSz w:w=\"8391\" w:h=\"11906\"/>", document);
        Assert.Contains("<w:fldChar w:fldCharType=\"begin\"/><w:instrText xml:space=\"preserve\"> PAGE </w:instrText><w:fldChar w:fldCharType=\"separate\"/>", document);
        Assert.Contains("w:val=\"heading 1\"", package.ReadText("word/styles.xml"));
        Assert.Contains("<w:lvlText w:val=\"%1.\"/>", package.ReadText("word/numbering.xml"));
        Assert.Contains("Treść przypisu", package.ReadText("word/footnotes.xml"));
        Assert.Contains("w:author=\"Autor\"", package.ReadText("word/comments.xml"));

        var read = WordReader.Read(package);
        Assert.Equal(["Tytuł", "Zwykły i gruby tekst"], read.Body.Blocks.OfType<Paragraph>().Take(2).Select(p => p.Text.Split('\uFFFC')[0]));
        var table = Assert.Single(read.Body.Blocks.OfType<Table>());
        Assert.Equal(2, Assert.Single(table.Rows).Cells.Length);
        Assert.Contains(read.Stories.Values, s => s.Blocks.OfType<Paragraph>().Any(p => p.Text == "Nagłówek strony"));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(40)]
    [InlineData(128)]
    public void Protected_documents_open_with_their_password(int bits)
    {
        var file = MicroDoc.Build(_ => MicroDoc.Protected(bits == 0 ? OldProtection.Old("zażółć") : OldProtection.New("zażółć", bits)));
        using var package = OfficePackage.Open(Docx(file, "zażółć"));
        Assert.Contains(">gruby</w:t>", package.ReadText("word/document.xml"));
        Assert.Equal(ForeignProblem.Encrypted, Assert.Throws<ForeignException>(() => Docx(file)).Problem);
        Assert.Equal(ForeignProblem.WrongPassword, Assert.Throws<ForeignException>(() => Docx(file, "zazolc")).Problem);
    }

    [Fact]
    public void Macros_and_fields_that_reach_outside_are_left_behind()
    {
        void Macros(CompoundWriter w)
        {
            w.Add("Macros/VBA/dir", "EVILMACRO"u8.ToArray());
            w.Add("Macros/PROJECT", "EVILMACRO"u8.ToArray());
            w.Add("ObjectPool/_1/\u0003OCXNAME", "EVILCONTROL"u8.ToArray());
        }
        var file = MicroDoc.Build(streams =>
        {
            // the page number becomes a link to another program, of the same length
            var main = streams["WordDocument"];
            var at = main.AsSpan().IndexOf(System.Text.Encoding.Unicode.GetBytes(" PAGE "));
            System.Text.Encoding.Unicode.GetBytes("DDE xy").CopyTo(main, at);
            return streams;
        }, Macros);
        using var package = OfficePackage.Open(Docx(file));
        Assert.DoesNotContain(package.PartNames, p => p.Contains("vba", StringComparison.OrdinalIgnoreCase) || p.Contains("activeX", StringComparison.OrdinalIgnoreCase) || p.Contains("embeddings", StringComparison.OrdinalIgnoreCase));
        foreach (var part in package.PartNames) Assert.DoesNotContain("EVIL", System.Text.Encoding.Latin1.GetString(package.ReadBytes(part)));
        var document = package.ReadText("word/document.xml");
        Assert.DoesNotContain("DDE", document);
        Assert.DoesNotContain("fldChar", document);
        Assert.Contains("oraz 1", string.Concat(WordReader.Read(package).Body.Blocks.OfType<Paragraph>().Select(p => p.Text)).Replace("  ", " "));
    }

    [Fact]
    public void Damaged_documents_end_in_a_legacy_exception()
    {
        var good = MicroDoc.Build();
        var random = new Random(12);
        for (var run = 0; run < 3000; run++)
        {
            var bytes = run % 7 == 0 ? good[..random.Next(good.Length)] : (byte[])good.Clone();
            for (var i = 0; i < 1 + run % 6 && bytes.Length > 512; i++) bytes[random.Next(512, bytes.Length)] = (byte)(random.Next(3) == 0 ? 0xFF : random.Next(256));
            try
            {
                Docx(bytes);
            }
            catch (ForeignException)
            {
            }
        }
    }
}
