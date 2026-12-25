using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Tests.Equations;

/// <summary>Reading and writing OMML.</summary>
public class OmmlTests
{
    private const string R = "<m:r><w:rPr><w:rFonts w:ascii=\"Cambria Math\" w:hAnsi=\"Cambria Math\"/></w:rPr><m:t>x</m:t></m:r>";
    private const string C = "<m:ctrlPr><w:rPr><w:rFonts w:ascii=\"Cambria Math\" w:hAnsi=\"Cambria Math\"/><w:i/></w:rPr></m:ctrlPr>";

    /// <summary>Every construct with every property, written the way Word writes it (schema order, defaults left out).</summary>
    public static TheoryData<string> Constructs =>
    [
        R,
        "<m:r><m:rPr><m:sty m:val=\"p\"/></m:rPr><m:t>sin</m:t></m:r>",
        "<m:r><m:rPr><m:scr m:val=\"fraktur\"/><m:sty m:val=\"b\"/></m:rPr><m:t>A</m:t></m:r>",
        "<m:r><m:rPr><m:scr m:val=\"double-struck\"/></m:rPr><m:t>A</m:t></m:r>",
        "<m:r><m:rPr><m:lit m:val=\"1\"/><m:nor m:val=\"1\"/></m:rPr><m:t xml:space=\"preserve\"> text </m:t></m:r>",
        "<m:r><m:rPr><m:brk m:alnAt=\"2\"/><m:aln m:val=\"1\"/></m:rPr><m:t>=</m:t></m:r>",
        "<m:r><m:t>a</m:t><w:br/><m:t>b</m:t><w:tab/></m:r>",
        $"<m:f><m:fPr>{C}</m:fPr><m:num>{R}</m:num><m:den>{R}</m:den></m:f>",
        $"<m:f><m:fPr><m:type m:val=\"skw\"/>{C}</m:fPr><m:num>{R}</m:num><m:den/></m:f>",
        $"<m:f><m:fPr><m:type m:val=\"lin\"/></m:fPr><m:num>{R}</m:num><m:den>{R}</m:den></m:f>",
        $"<m:f><m:fPr><m:type m:val=\"noBar\"/></m:fPr><m:num>{R}</m:num><m:den>{R}</m:den></m:f>",
        $"<m:sSub><m:sSubPr>{C}</m:sSubPr><m:e>{R}</m:e><m:sub>{R}</m:sub></m:sSub>",
        $"<m:sSup><m:e>{R}</m:e><m:sup>{R}</m:sup></m:sSup>",
        $"<m:sSubSup><m:sSubSupPr><m:alnScr m:val=\"1\"/>{C}</m:sSubSupPr><m:e>{R}</m:e><m:sub>{R}</m:sub><m:sup>{R}</m:sup></m:sSubSup>",
        $"<m:sPre><m:sub>{R}</m:sub><m:sup>{R}</m:sup><m:e>{R}</m:e></m:sPre>",
        $"<m:rad><m:radPr><m:degHide m:val=\"1\"/>{C}</m:radPr><m:deg/><m:e>{R}</m:e></m:rad>",
        $"<m:rad><m:deg>{R}</m:deg><m:e>{R}</m:e></m:rad>",
        $"<m:nary><m:naryPr><m:chr m:val=\"∑\"/><m:limLoc m:val=\"undOvr\"/><m:grow m:val=\"1\"/><m:subHide m:val=\"1\"/><m:supHide m:val=\"1\"/>{C}</m:naryPr><m:sub/><m:sup/><m:e>{R}</m:e></m:nary>",
        $"<m:nary><m:naryPr><m:limLoc m:val=\"subSup\"/></m:naryPr><m:sub>{R}</m:sub><m:sup>{R}</m:sup><m:e>{R}</m:e></m:nary>",
        $"<m:d><m:e>{R}</m:e></m:d>",
        $"<m:d><m:dPr><m:begChr m:val=\"[\"/><m:sepChr m:val=\"‖\"/><m:endChr m:val=\"\"/><m:grow m:val=\"0\"/><m:shp m:val=\"match\"/>{C}</m:dPr><m:e>{R}</m:e><m:e>{R}</m:e></m:d>",
        $"<m:func><m:funcPr>{C}</m:funcPr><m:fName>{R}</m:fName><m:e>{R}</m:e></m:func>",
        $"<m:limLow><m:e>{R}</m:e><m:lim>{R}</m:lim></m:limLow>",
        $"<m:limUpp><m:limUppPr>{C}</m:limUppPr><m:e>{R}</m:e><m:lim>{R}</m:lim></m:limUpp>",
        $"<m:acc><m:accPr>{C}</m:accPr><m:e>{R}</m:e></m:acc>",
        $"<m:acc><m:accPr><m:chr m:val=\"\u20D7\"/></m:accPr><m:e>{R}</m:e></m:acc>",
        $"<m:bar><m:barPr><m:pos m:val=\"top\"/></m:barPr><m:e>{R}</m:e></m:bar>",
        $"<m:bar><m:e>{R}</m:e></m:bar>",
        $"<m:groupChr><m:e>{R}</m:e></m:groupChr>",
        $"<m:groupChr><m:groupChrPr><m:chr m:val=\"⏞\"/><m:pos m:val=\"top\"/><m:vertJc m:val=\"bot\"/>{C}</m:groupChrPr><m:e>{R}</m:e></m:groupChr>",
        $"<m:box><m:boxPr><m:opEmu m:val=\"1\"/><m:noBreak m:val=\"1\"/><m:diff m:val=\"1\"/><m:brk m:alnAt=\"1\"/><m:aln m:val=\"1\"/>{C}</m:boxPr><m:e>{R}</m:e></m:box>",
        $"<m:borderBox><m:borderBoxPr><m:hideTop m:val=\"1\"/><m:hideBot m:val=\"1\"/><m:hideLeft m:val=\"1\"/><m:hideRight m:val=\"1\"/><m:strikeH m:val=\"1\"/><m:strikeV m:val=\"1\"/><m:strikeBLTR m:val=\"1\"/><m:strikeTLBR m:val=\"1\"/></m:borderBoxPr><m:e>{R}</m:e></m:borderBox>",
        $"<m:phant><m:phantPr><m:show m:val=\"0\"/><m:zeroWid m:val=\"1\"/><m:zeroAsc m:val=\"1\"/><m:zeroDesc m:val=\"1\"/><m:transp m:val=\"1\"/></m:phantPr><m:e>{R}</m:e></m:phant>",
        $"<m:m><m:mPr><m:baseJc m:val=\"top\"/><m:plcHide m:val=\"1\"/><m:rSpRule m:val=\"3\"/><m:cGpRule m:val=\"4\"/><m:rSp m:val=\"240\"/><m:cSp m:val=\"100\"/><m:cGp m:val=\"3\"/><m:mcs><m:mc><m:mcPr><m:count m:val=\"2\"/><m:mcJc m:val=\"left\"/></m:mcPr></m:mc><m:mc><m:mcPr><m:count m:val=\"1\"/><m:mcJc m:val=\"center\"/></m:mcPr></m:mc></m:mcs>{C}</m:mPr><m:mr><m:e>{R}</m:e><m:e/><m:e>{R}</m:e></m:mr><m:mr><m:e/><m:e/><m:e/></m:mr></m:m>",
        $"<m:eqArr><m:eqArrPr><m:baseJc m:val=\"bot\"/><m:maxDist m:val=\"1\"/><m:objDist m:val=\"1\"/><m:rSpRule m:val=\"3\"/><m:rSp m:val=\"100\"/></m:eqArrPr><m:e>{R}</m:e><m:e>{R}</m:e></m:eqArr>",
        $"<m:sSup><m:e><m:argPr><m:argSz m:val=\"-1\"/></m:argPr>{R}{C}</m:e><m:sup/></m:sSup>",
        // not math, kept as it is
        $"<w:bookmarkStart w:id=\"1\" w:name=\"a\"/>{R}<w:bookmarkEnd w:id=\"1\"/>",
        $"<w:ins w:id=\"2\" w:author=\"AT\">{R}</w:ins>",
        "<m:r><m:t>x</m:t><w:footnoteReference w:id=\"3\"/></m:r>",
        $"<m:f><m:fPr><m:future m:val=\"1\"/></m:fPr><m:num>{R}</m:num><m:den>{R}</m:den></m:f>",
    ];

    [Theory]
    [MemberData(nameof(Constructs))]
    public void Written_as_read(string content)
    {
        // properties Word puts before the control properties, unknown ones included
        var omml = $"<m:oMath>{content}</m:oMath>";
        Assert.Equal(omml, OmmlWriter.Write(OmmlReader.Read(omml)));
    }

    [Fact]
    public void Paragraph_with_lines_and_justification()
    {
        const string Break = "<m:r><m:rPr><m:sty m:val=\"p\"/></m:rPr><w:rPr><w:rFonts w:ascii=\"Cambria Math\" w:hAnsi=\"Cambria Math\"/></w:rPr><w:br/></m:r>";
        var omml = $"<m:oMathPara><m:oMathParaPr><m:jc m:val=\"left\"/></m:oMathParaPr><m:oMath>{R}{Break}</m:oMath><m:oMath>{R}</m:oMath></m:oMathPara>";
        var e = OmmlReader.Read(omml);
        Assert.True(e.Display);
        Assert.Equal(MathJustification.Left, e.Justification);
        Assert.Equal(["x", "x"], e.Lines.Select(l => l.PlainText()));
        Assert.Equal(omml, OmmlWriter.Write(e));
    }

    [Fact]
    public void Standalone_text_declares_its_namespaces()
    {
        var text = OmmlWriter.Write(OmmlReader.Read($"<m:oMath>{R}</m:oMath>"), true);
        var e = XmlParser.Parse(text);
        Assert.Equal("m:oMath", e.Name);
        Assert.Equal("w:rPr", e.Children[0].Children[0].Name);
    }

    [Fact]
    public void Other_prefixes_and_strict_files_read_the_same()
    {
        var a = OmmlReader.Read(XmlParser.Parse("<q:oMath xmlns:q=\"http://purl.oclc.org/ooxml/officeDocument/math\"><q:f><q:num><q:r><q:t>a</q:t></q:r></q:num><q:den><q:r><q:t>b</q:t></q:r></q:den></q:f></q:oMath>"));
        Assert.Equal("{a|b}", Shape.Of(a.Lines[0]));
    }

    [Theory]
    [InlineData("on", true)]
    [InlineData("1", true)]
    [InlineData("true", true)]
    [InlineData("off", false)]
    [InlineData("0", false)]
    public void Switches(string value, bool hidden)
    {
        var e = OmmlReader.Read($"<m:oMath><m:rad><m:radPr><m:degHide m:val=\"{value}\"/></m:radPr><m:deg/><m:e/></m:rad></m:oMath>");
        Assert.Equal(hidden, ((MathRadical)e.Lines[0].Items[0]).HideDegree);
    }

    [Fact]
    public void Odd_content_does_not_throw()
    {
        foreach (var x in new[] { "<m:f/>", "<m:m/>", "<m:m><m:mr/></m:m>", "<m:d/>", "<m:eqArr/>", "<m:nary/>", "<m:sPre/>", "<m:func/>", "<m:acc><m:accPr><m:chr/></m:accPr></m:acc>", "<m:r/>", "<m:r><m:t/></m:r>", "<m:groupChr><m:groupChrPr><m:chr/></m:groupChrPr></m:groupChr>", "<z/>" })
        {
            var e = OmmlReader.Read($"<m:oMath>{x}</m:oMath>");
            new Office.Wpf.Equations.MathFactory().Create(e, 11, System.Windows.Media.Colors.Black, true, 300);
            OmmlReader.Read(OmmlWriter.Write(e));
        }
    }

    [Fact]
    public void Letters_map_to_their_drawn_forms_and_back()
    {
        foreach (var alphabet in Enum.GetValues<MathAlphabet>())
        {
            foreach (var face in Enum.GetValues<MathFace>())
            {
                var style = new MathRunStyle { Alphabet = alphabet, Face = face };
                foreach (var c in "ABCHIRZaeghz019αωΓΩ∇∂ϵ")
                {
                    var drawn = MathLetters.Map(c, style);
                    if (drawn == c) continue;
                    Assert.True(MathLetters.TryUnmap(drawn, out var plain, out var back));
                    Assert.Equal(c, plain);
                    Assert.Equal(drawn, MathLetters.Map(plain, back));
                }
            }
        }
        Assert.Equal(0x210E, MathLetters.Map('h', MathRunStyle.Default));
        Assert.Equal(0x211D, MathLetters.Map('R', new MathRunStyle { Alphabet = MathAlphabet.DoubleStruck }));
        Assert.Equal('x', MathLetters.Map('x', MathRunStyle.Upright));
        Assert.Equal('5', MathLetters.Map('5', MathRunStyle.Default));
    }

    [Fact]
    public void Size_and_color_of_a_whole_equation()
    {
        var e = OmmlReader.Read($"<m:oMath><m:f><m:fPr>{C}</m:fPr><m:num>{R}</m:num><m:den><m:r><w:rPr><w:sz w:val=\"20\"/><w:highlight w:val=\"yellow\"/></w:rPr><m:t>y</m:t></m:r></m:den></m:f></m:oMath>").With(14, "FF0000");
        Assert.Equal(14, e.FontSize);
        var omml = OmmlWriter.Write(e);
        Assert.Contains("<w:rFonts w:ascii=\"Cambria Math\" w:hAnsi=\"Cambria Math\"/><w:i/><w:color w:val=\"FF0000\"/><w:sz w:val=\"28\"/><w:szCs w:val=\"28\"/></w:rPr></m:ctrlPr>", omml);
        Assert.Contains("<w:rPr><w:color w:val=\"FF0000\"/><w:sz w:val=\"28\"/><w:szCs w:val=\"28\"/><w:highlight w:val=\"yellow\"/></w:rPr>", omml);
        Assert.Same(e, e.With(null, null));
    }

    [Fact]
    public void Settings_of_a_document()
    {
        var s = OmmlReader.ReadSettings(XmlParser.Parse($"<m:mathPr xmlns:m=\"{Namespaces.M}\"><m:mathFont m:val=\"Cambria Math\"/><m:brkBin m:val=\"after\"/><m:smallFrac/><m:defJc m:val=\"left\"/><m:wrapIndent m:val=\"720\"/><m:intLim m:val=\"undOvr\"/><m:naryLim m:val=\"subSup\"/></m:mathPr>"));
        Assert.True(s is { BreakAfterOperator: true, SmallFractions: true, Justification: MathJustification.Left, WrapIndent: 36, IntegralLimitsUnderOver: true, NaryLimitsUnderOver: false });
        Assert.Equal(MathSettings.Default, OmmlReader.ReadSettings(null));
    }
}
