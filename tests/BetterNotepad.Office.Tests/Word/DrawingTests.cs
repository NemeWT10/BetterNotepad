using BetterNotepad.Office.Package;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Office.Tests.Word;

/// <summary>Ready drawings put in and replaced, and corrections that join the step before them.</summary>
public class DrawingTests
{
    private static DocumentEditor New(params string[] lines)
    {
        var p = NewDocument.Create();
        var e = new DocumentEditor(WordReader.Read(p), p);
        if (lines.Length > 0) e.TypeText(string.Join('\n', lines));
        e.Seal();
        return e;
    }

    private static DocPosition At(int block, int offset) => new(StoryId.Body, BlockPath.Root.Block(block), offset);

    private static string RawAt(DocumentEditor e, DocPosition at) => Assert.IsType<DrawingObject>(e.Document.ParagraphAt(at).ObjectAtOffset(at.Offset)).Raw;

    [Fact]
    public void A_ready_drawing_gets_its_own_number_and_place()
    {
        var e = New("text");
        var first = e.InsertImage(new ImageData(Samples.Png));
        var raw = RawAt(e, first);
        e.Select(At(0, 1));
        var at = e.InsertDrawing(raw, new DrawingLayout { Wrap = WrapKind.Square, Width = 50, Height = 40, X = 12 });
        Assert.Equal(At(0, 1), at);
        Assert.Equal(At(0, 2), e.Caret);
        Assert.Equal(EditKind.Insert, e.UndoKind);
        var layout = e.GetDrawing(at)!;
        Assert.Equal((WrapKind.Square, 50.0, 40.0, 12.0), (layout.Wrap, layout.Width, layout.Height, layout.X));
        Assert.Contains("docPr id=\"1\"", raw, StringComparison.Ordinal);
        Assert.Contains("docPr id=\"2\"", RawAt(e, at), StringComparison.Ordinal);
        Assert.Throws<ArgumentException>(() => e.InsertDrawing("<w:p/>"));
        Invariants.SavesAndReads(e.Document, e.Package);
    }

    [Fact]
    public void A_replaced_drawing_is_exactly_what_was_given()
    {
        var e = New("text");
        var at = e.InsertImage(new ImageData(Samples.Png));
        var other = RawAt(e, at).Replace("prst=\"rect\"", "prst=\"ellipse\"", StringComparison.Ordinal);
        e.ReplaceDrawing(at, other);
        Assert.Equal(other, RawAt(e, at));
        Assert.True(e.Undo());
        Assert.Contains("prst=\"rect\"", RawAt(e, at), StringComparison.Ordinal);
    }

    [Fact]
    public void An_amendment_is_undone_with_the_step_before_it()
    {
        var e = New("one", "two", "three");
        e.Select(At(0, 0));
        e.InsertImage(new ImageData(Samples.Png), new DrawingLayout { Wrap = WrapKind.Square, Width = 50, Height = 40 });
        var before = e.Document;
        e.Select(At(1, 3));
        e.TypeText("a");
        var changes = 0;
        e.Changed += _ => changes++;
        Assert.True(e.Amend(() => e.MoveDrawing(At(0, 0), At(1, 1), keepSelection: true)));
        Assert.Equal(1, changes);
        Assert.Equal("t\uFFFCwoa", e.Document.ParagraphAt(At(1, 0)).Text);
        Assert.Equal(At(1, 5), e.Caret);
        // typing goes on in the same step
        e.TypeText("b");
        Assert.Equal("t\uFFFCwoab", e.Document.ParagraphAt(At(1, 0)).Text);
        Assert.True(e.Undo());
        Assert.Same(before, e.Document);
    }

    [Fact]
    public void An_amendment_after_undo_keeps_what_can_be_redone()
    {
        var e = New("one", "two");
        e.Select(At(0, 0));
        e.InsertImage(new ImageData(Samples.Png));
        e.Select(At(1, 3));
        e.TypeText("a");
        var last = e.Document;
        e.Undo();
        Assert.True(e.Amend(() => e.MoveDrawing(At(0, 0), At(1, 0), keepSelection: true)));
        var amended = e.Document;
        Assert.True(e.CanRedo);
        e.Redo();
        Assert.Same(last, e.Document);
        e.Undo();
        Assert.Same(amended, e.Document);
    }

    [Fact]
    public void A_document_only_opened_is_not_amended()
    {
        using var p = NewDocument.Create();
        var e = new DocumentEditor(WordReader.Read(p), p);
        Assert.False(e.Amend(() => e.TypeText("x")));
        Assert.False(e.IsModified);
    }
}
