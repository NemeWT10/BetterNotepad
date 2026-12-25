using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Tests.Drawing;

/// <summary>The text of shapes as something to edit: only what was touched is written anew.</summary>
public sealed class DrawingTextTests
{
    private const string First = "<a:p><a:pPr marL=\"285750\" indent=\"-285750\"><a:buFont typeface=\"Arial\"/><a:buChar char=\"•\"/></a:pPr><a:r><a:rPr lang=\"pl-PL\" sz=\"1400\" b=\"1\" err=\"1\"/><a:t>raz &amp; dwa</a:t></a:r>"
        + "<a:r><a:rPr lang=\"pl-PL\" sz=\"1400\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:rPr><a:t> trzy</a:t></a:r></a:p>";
    private const string Second = "\n  <a:p><a:fld id=\"{1}\" type=\"datetime1\"><a:rPr lang=\"pl-PL\"/><a:t>2026-12-23</a:t></a:fld><a:br><a:rPr/></a:br><a:r><a:t>koniec</a:t></a:r><a:endParaRPr lang=\"pl-PL\" sz=\"1100\"/></a:p>";

    private static ObjectEditor Shape(string text = First + Second, string prefix = "a") => new(
        ("<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
        + "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"x\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/>" + (text.Length == 0 ? "" : $"<xdr:txBody><a:bodyPr/><a:lstStyle/>{text}</xdr:txBody>") + "</xdr:sp></xdr:wsDr>")
        .Replace("<a:", $"<{prefix}:").Replace("</a:", $"</{prefix}:").Replace("xmlns:a=", $"xmlns:{prefix}="));

    private static string After(ObjectEditor e, Func<DrawingText, DrawingText> change) => e.SetText([], change(e.TextOf([]))).Xml;

    [Fact]
    public void WhatNobodyTouchesStaysToTheLetter()
    {
        var e = Shape();
        Assert.Same(e, e.SetText([], e.TextOf([])));
        // a letter in the first run: the second run and the second paragraph stay
        var xml = After(e, t => t.Replace(new TextSpot(0, 3), new TextSpot(0, 3), "!").Text);
        Assert.Equal(e.Xml.Replace("b=\"1\" err=\"1\"/><a:t>raz &amp; dwa", "b=\"1\"/><a:t>raz! &amp; dwa"), xml);
        // typed at the end of a run it belongs to it
        Assert.Equal(e.Xml.Replace(" trzy", " trzy4"), After(e, t => t.Replace(new TextSpot(0, 14), new TextSpot(0, 14), "4").Text));
        // everything gone: the look stays for what comes next
        var empty = e.SetText([], e.TextOf([]).Replace(default, e.TextOf([]).End, "").Text);
        Assert.Contains("<a:lstStyle/><a:p><a:pPr marL=\"285750\" indent=\"-285750\"><a:buFont typeface=\"Arial\"/><a:buChar char=\"•\"/></a:pPr><a:endParaRPr lang=\"pl-PL\" sz=\"1400\" b=\"1\"/></a:p></xdr:txBody>", empty.Xml);
        Assert.Contains("<a:r><a:rPr lang=\"pl-PL\" sz=\"1400\" b=\"1\"/><a:t>nowe</a:t></a:r>", After(empty, t => t.Replace(default, default, "nowe").Text));
    }

    [Fact]
    public void ParagraphsAreCutAndJoined()
    {
        var e = Shape();
        var (cut, behind) = e.TextOf([]).Replace(new TextSpot(0, 3), new TextSpot(0, 4), "\n");
        Assert.Equal(new TextSpot(1, 0), behind);
        Assert.Equal(["raz", "& dwa trzy", "2026-12-23\nkoniec"], cut.Paragraphs.Select(p => p.Text));
        Assert.True(cut.HasBullet(1));
        Assert.False(cut.WithoutBullet(1).HasBullet(1));
        var (joined, at) = cut.Replace(new TextSpot(1, 0), new TextSpot(0, 3), "");
        Assert.Equal((new TextSpot(0, 3), "raz& dwa trzy"), (at, joined.Paragraphs[0].Text));
        // a field goes as a whole
        Assert.Equal("\nkoniec", e.TextOf([]).Replace(new TextSpot(1, 4), new TextSpot(1, 6), "").Text.Paragraphs[1].Text);
        Assert.Equal("raz & dwa trzy\r\n2026-12-23\r\nkoniec", e.TextOf([]).Plain(default, e.TextOf([]).End));
    }

    [Fact]
    public void LooksChangeOnlyWhereAsked()
    {
        var e = Shape();
        var xml = After(e, t => t.Format(new TextSpot(0, 9), new TextSpot(0, 12), new LetterChange { Bold = true, Font = "Arial", Underline = "sng" }));
        Assert.Contains("<a:rPr lang=\"pl-PL\" sz=\"1400\" b=\"1\" u=\"sng\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill><a:latin typeface=\"Arial\"/><a:cs typeface=\"Arial\"/></a:rPr><a:t> tr</a:t></a:r>"
            + "<a:r><a:rPr lang=\"pl-PL\" sz=\"1400\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:rPr><a:t>zy</a:t></a:r>", xml);
        Assert.Contains("err=\"1\"", xml); // the first run was not touched
        xml = After(e, t => t.Format(default, t.End, new LetterChange { Color = new ObjectColor(null), Size = 10.5 }).Align(1, 1, "ctr"));
        Assert.DoesNotContain("srgbClr", xml);
        Assert.Equal(6, System.Text.RegularExpressions.Regex.Count(xml, "sz=\"1050\""));
        Assert.Contains("<a:p><a:pPr algn=\"ctr\"/><a:fld", xml);
        Assert.Contains("<a:bodyPr anchor=\"b\"><a:spAutoFit/></a:bodyPr>", e.SetTextAnchor([], "b").SetAutoFit([], true).Xml);
        Assert.Contains("<a:bodyPr><a:noAutofit/></a:bodyPr>", e.SetAutoFit([], true).SetAutoFit([], false).Xml);
    }

    [Fact]
    public void PiecesStandForThemselves()
    {
        var text = Shape(First.Replace("<a:t> trzy", "<a:t> trzy").Replace("sz=\"1400\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>", "sz=\"1400\"><a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill><a:latin typeface=\"+mn-lt\"/><a:hlinkClick xmlns:r=\"r\" r:id=\"rId1\"/>") + Second, "d").TextOf([]);
        var piece = text.Piece(new TextSpot(0, 6), text.End);
        var xml = DrawingText.WritePiece(piece);
        Assert.StartsWith("<a:txBody xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:p><a:pPr marL=\"285750\" indent=\"-285750\"><a:buFont typeface=\"Arial\"/><a:buChar char=\"•\"/></a:pPr><a:r><a:rPr lang=\"pl-PL\" sz=\"1400\" b=\"1\"/><a:t>dwa</a:t></a:r>", xml);
        Assert.DoesNotContain("hlink", xml);
        Assert.DoesNotContain("a:fld", xml);
        Assert.Equal(xml, DrawingText.WritePiece(DrawingText.ReadPiece(xml)!));
        Assert.Null(DrawingText.ReadPiece("nothing"));
        // leaving the file: what its theme gave is fixed
        var theme = Theme.Default;
        var other = DrawingText.WritePiece(text.Piece(new TextSpot(0, 6), text.End, theme));
        Assert.DoesNotContain("schemeClr", other);
        Assert.DoesNotContain("+mn-lt", other);
        Assert.Contains($"<a:srgbClr val=\"{theme.Color("accent1")!.Value.Hex}\"/>", other);
        // into a file with another prefix, in the middle of a paragraph that keeps its properties
        var target = Shape("<a:p><a:r><a:rPr/><a:t>ab</a:t></a:r></a:p>", "q");
        var (all, behind) = target.TextOf([]).Replace(new TextSpot(0, 1), new TextSpot(0, 1), piece);
        Assert.Equal(["adwa trzy", "2026-12-23\nkoniecb"], all.Paragraphs.Select(p => p.Text));
        Assert.Equal(new TextSpot(1, 17), behind);
        Assert.False(all.HasBullet(0));
        var written = target.SetText([], all).Xml;
        Assert.DoesNotContain("<a:", written);
        Assert.Contains("<q:schemeClr val=\"accent1\"/>", written);
        // an empty paragraph becomes the one that was copied
        Assert.True(Shape("<a:p/>").TextOf([]).Replace(default, default, piece).Text.HasBullet(0));
    }

    [Fact]
    public void AShapeWithoutTextGetsAPlaceForIt()
    {
        var xml = After(Shape(""), t => t.Replace(default, default, "a\vb").Text);
        Assert.Contains("<xdr:spPr/><xdr:txBody><a:bodyPr", xml);
        Assert.Contains("<a:t>a</a:t></a:r><a:br><a:rPr", xml);
        Assert.Equal("a\nb", new ObjectEditor(xml).TextOf([]).Paragraphs[0].Text);
    }

    [Fact]
    public void FilesMayCallTheNamespaceSomethingElse()
    {
        var e = Shape(prefix: "d");
        var xml = After(e, t => t.Replace(new TextSpot(0, 0), new TextSpot(0, 0), "\n").Text.Format(new TextSpot(1, 0), new TextSpot(1, 3), new LetterChange { Font = "Arial" }));
        var again = new ObjectEditor(xml);
        Assert.Equal(["", "raz & dwa trzy", "2026-12-23\nkoniec"], again.TextOf([]).Paragraphs.Select(p => p.Text));
        Assert.Contains("typeface=\"Arial\"", xml);
        Assert.Contains("<d:t>koniec</d:t>", xml);
    }
}
