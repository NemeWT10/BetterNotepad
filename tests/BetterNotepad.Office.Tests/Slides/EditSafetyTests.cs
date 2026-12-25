using BetterNotepad.Office.Package;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Office.Tests.Slides;

public sealed class EditSafetyTests : IDisposable
{
    private readonly OfficePackage _package = NewPresentation.Create();
    private readonly PresentationEditor _editor;

    public EditSafetyTests() => _editor = new PresentationEditor(PresentationReader.Read(_package), _package);

    public void Dispose() => _package.Dispose();

    private int Rect() => _editor.AddShape("rect", new ShapeBox(1000000, 1000000, 1000000, 500000));

    [Theory]
    [InlineData(nameof(PresentationEditor.AddShape))]
    [InlineData(nameof(PresentationEditor.Undo))]
    [InlineData(nameof(PresentationEditor.Presentation))]
    [InlineData(nameof(PresentationEditor.SetBoxes))]
    public void WrittenOperationsAreThere(string operation) => Assert.True(PresentationEditor.Has(operation));

    [Fact]
    public void AnUnknownOperationIsNotThere() => Assert.False(PresentationEditor.Has("NoSuchThing"));

    [Fact]
    public void GoingBackLeavesNoStepAndNothingToRedo()
    {
        Rect();
        var version = _editor.Presentation;
        Rect();
        Rect();
        _editor.GoBackTo(version);
        Assert.Same(version, _editor.Presentation);
        Assert.False(_editor.CanRedo);
        Assert.True(_editor.CanUndo);
        _editor.Undo();
        Assert.False(_editor.CanUndo);
    }

    [Fact]
    public void GoingBackToAnUnknownVersionChangesNothing()
    {
        var other = _editor.Presentation with { };
        Rect();
        var now = _editor.Presentation;
        _editor.GoBackTo(other);
        Assert.Same(now, _editor.Presentation);
    }
}
