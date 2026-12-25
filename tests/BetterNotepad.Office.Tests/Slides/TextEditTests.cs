using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

public sealed class TextEditTests : IDisposable
{
    private readonly OfficePackage _package = NewPresentation.Create();
    private readonly PresentationEditor _editor;

    public TextEditTests() => _editor = new PresentationEditor(PresentationReader.Read(_package), _package);

    public void Dispose() => _package.Dispose();

    private string Part => _editor.Presentation.Slides[0].Part;

    /// <summary>A text box with paragraphs; the caret is at its end.</summary>
    private TextRef Box(string text = "")
    {
        var id = _editor.AddTextBox(new ShapeBox(1000000, 1000000, 4000000, 0));
        if (text.Length > 0) _editor.TypeText(text);
        return new TextRef(Part, id);
    }

    private void Select(TextRef t, int p1, int o1, int p2, int o2) => _editor.Select(new TextRange(new TextPosition(t, p1, o1), new TextPosition(t, p2, o2)));

    private string[] Lines(TextRef t) => [.. _editor.TextOf(t)!.Paragraphs.Select(static p => p.Text)];

    [Fact]
    public void TypingGoesIntoOneStepAndUndoTakesItBack()
    {
        var title = new TextRef(Part, 2);
        _editor.Select(new TextPosition(title, 0, 0));
        foreach (var c in "Zażółć") _editor.TypeText(c.ToString());
        Assert.Equal(["Zażółć"], Lines(title));
        Assert.Equal("<a:p><a:r><a:rPr lang=\"en-US\"/><a:t>Zażółć</a:t></a:r><a:endParaRPr lang=\"en-US\"/></a:p>", _editor.TextOf(title)!.Paragraphs[0].Xml);
        Assert.Equal(6, _editor.Selection.Caret!.Value.Offset);
        Assert.True(_editor.Undo());
        Assert.Equal([""], Lines(title));
        Assert.False(_editor.CanUndo);
        Assert.False(_editor.IsModified);
        _editor.Redo();
        Assert.Equal(["Zażółć"], Lines(title));
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void OnlyTheEditedShapeIsNewInTheFile()
    {
        _editor.Select(new TextPosition(new TextRef(Part, 2), 0, 0));
        _editor.TypeText("x");
        var change = new List<PresentationChange>();
        _editor.Changed += change.Add;
        _editor.TypeText("y");
        var page = Assert.Single(Assert.Single(change).Pages);
        Assert.Equal((Part, PageChangeKind.Changed, false), (page.Page, page.Kind, page.Frame));
        Assert.Equal([2], page.Shapes);
        using var saved = OfficePackage.Open(SlideDump.RoundTrip(_editor));
        foreach (var n in _package.PartNames.Where(n => n != Part && !n.StartsWith("docProps/", StringComparison.Ordinal))) Assert.True(_package.ReadBytes(n).AsSpan().SequenceEqual(saved.ReadBytes(n)), n);
        var second = _editor.Presentation.Slides[0].Shapes[1].Xml;
        Assert.Contains(second, saved.ReadText(Part));
    }

    [Fact]
    public void ParagraphsAreSplitAndJoined()
    {
        var t = Box("One two");
        _editor.Select(new TextPosition(t, 0, 3));
        _editor.InsertParagraph();
        Assert.Equal(["One", " two"], Lines(t));
        _editor.DeleteForward();
        Assert.Equal(["One", "two"], Lines(t));
        _editor.Backspace();
        Assert.Equal(["Onetwo"], Lines(t));
        _editor.InsertLineBreak();
        Assert.Equal(["One\ntwo"], Lines(t));
        Assert.Contains("<a:br><a:rPr lang=\"en-US\"/></a:br>", _editor.TextOf(t)!.Xml);
        _editor.TypeText("a\r\nb\nc");
        Assert.Equal(["One\na", "b", "ctwo"], Lines(t));
        Select(t, 0, 1, 2, 1);
        _editor.DeleteSelection();
        Assert.Equal(["Otwo"], Lines(t));
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void WordsAndSurrogatesAreDeletedWhole()
    {
        var t = Box("Ala ma 😀");
        _editor.Backspace();
        Assert.Equal(["Ala ma "], Lines(t));
        _editor.Backspace(word: true);
        Assert.Equal(["Ala "], Lines(t));
    }

    [Fact]
    public void FormattingChangesOnlyTheSelection()
    {
        var t = Box("One two three");
        Select(t, 0, 4, 0, 7);
        _editor.ToggleBold();
        _editor.Format(new TextFormat { Size = 24, Font = "Arial", Fill = FillSpec.Of(new ObjectColor(null, "accent2", 0.4)) });
        var p = _editor.TextOf(t)!.Paragraphs[0];
        Assert.Equal([4, 7, 13], p.Spans.Select(static s => s.End));
        Assert.Equal("<a:rPr lang=\"en-US\" b=\"1\" sz=\"2400\"><a:solidFill><a:schemeClr val=\"accent2\"><a:lumMod val=\"60000\"/><a:lumOff val=\"40000\"/></a:schemeClr></a:solidFill><a:latin typeface=\"Arial\"/><a:cs typeface=\"Arial\"/></a:rPr>", p.Spans[1].Props.Xml);
        var f = _editor.GetFormat();
        Assert.Equal((true, 24d, "Arial", TextAlign.Left), (f.Bold, f.Size, f.Font, f.Align));
        Select(t, 0, 0, 0, 13);
        f = _editor.GetFormat();
        Assert.Null(f.Bold);
        Assert.Null(f.Size);
        _editor.ToggleBold();
        Assert.True(_editor.GetFormat().Bold);
        _editor.ClearFormatting();
        Assert.Single(_editor.TextOf(t)!.Paragraphs[0].Spans);
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void FormattingWithoutASelectionWaitsForTheNextLetters()
    {
        var t = Box("ab");
        _editor.ToggleItalic();
        Assert.NotNull(_editor.PendingFormat);
        _editor.TypeText("c");
        _editor.TypeText("d");
        var p = _editor.TextOf(t)!.Paragraphs[0];
        Assert.Equal([2, 4], p.Spans.Select(static s => s.End));
        Assert.True(p.Spans[1].Props.Values.Italic);
    }

    [Fact]
    public void ASavedFontScaleStaysUntilFit()
    {
        var t = Box("text");
        _editor.FitText(t.Shape, 0.9, 0.1);
        Assert.Contains("<a:normAutofit fontScale=\"90000\" lnSpcReduction=\"10000\"/>", _editor.TextOf(t)!.Xml);
        Select(t, 0, 0, 0, 4);
        Assert.Equal(16.2, _editor.GetFormat().Size);
        _editor.Format(new TextFormat { Size = 18 });
        Assert.Contains("sz=\"2000\"", _editor.TextOf(t)!.Xml);
        _editor.TypeText("a much longer text");
        Assert.Contains("<a:normAutofit fontScale=\"90000\" lnSpcReduction=\"10000\"/>", _editor.TextOf(t)!.Xml);
        _editor.FitText(t.Shape, 1, 0);
        Assert.Contains("<a:normAutofit/>", _editor.TextOf(t)!.Xml);
    }

    [Fact]
    public void BulletsInATextBoxGetRoomAndGoAgain()
    {
        var t = Box("a\nb");
        Select(t, 0, 0, 1, 1);
        _editor.ToggleBullets();
        Assert.All(_editor.TextOf(t)!.Paragraphs, static p => Assert.Equal("<a:pPr marL=\"285750\" indent=\"-285750\"><a:buFont typeface=\"Arial\"/><a:buChar char=\"•\"/></a:pPr>", p.Props.Xml));
        _editor.ChangeLevel(1);
        Assert.All(_editor.TextOf(t)!.Paragraphs, static p => Assert.StartsWith("<a:pPr marL=\"742950\" indent=\"-285750\" lvl=\"1\">", p.Props.Xml));
        _editor.ChangeLevel(-1);
        _editor.ToggleNumbering();
        Assert.All(_editor.TextOf(t)!.Paragraphs, static p => Assert.Contains("<a:buAutoNum type=\"arabicPeriod\"/>", p.Props.Xml));
        _editor.ToggleNumbering();
        Assert.All(_editor.TextOf(t)!.Paragraphs, static p => Assert.Equal("", p.Props.Xml));
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void AnEquationIsWrittenWithAStandIn()
    {
        var t = Box("x: ");
        _editor.InsertEquation("<m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath>", display: false);
        var shape = _editor.Presentation.Slides[0].Find(t.Shape)!;
        Assert.StartsWith("<mc:AlternateContent", shape.Xml);
        var standIn = shape.Xml[shape.Xml.IndexOf("<mc:Fallback>", StringComparison.Ordinal)..];
        Assert.True(standIn.Contains("<a:t>x: a/b</a:t>", StringComparison.Ordinal), standIn);
        SlideDump.RoundTrip(_editor);
        _editor.Backspace();
        Assert.StartsWith("<p:sp>", _editor.Presentation.Slides[0].Find(t.Shape)!.Xml);
        SlideDump.RoundTrip(_editor);
    }

    [Fact]
    public void ACorrectionIsUndoneBeforeTheTyping()
    {
        var t = Box("teh");
        _editor.AutoCorrect(new TextRange(new TextPosition(t, 0, 0), new TextPosition(t, 0, 3)), "the");
        Assert.Equal(["the"], Lines(t));
        Assert.Equal(3, _editor.Selection.Caret!.Value.Offset);
        _editor.Undo();
        Assert.Equal(["teh"], Lines(t));
    }
}
