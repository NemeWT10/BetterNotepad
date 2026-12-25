using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using BetterNotepad.Slides.Editing;

namespace BetterNotepad.Slides.Wpf.View;

/// <summary>What screen readers get: a document whose value is the text of the slide in front; the caret's paragraph or the selected object as help.</summary>
internal sealed class SlidesViewPeer(SlidesView view) : FrameworkElementAutomationPeer(view), IValueProvider
{
    protected override AutomationControlType GetAutomationControlTypeCore() => AutomationControlType.Document;

    protected override string GetClassNameCore() => nameof(SlidesView);

    protected override string GetNameCore() => base.GetNameCore() is { Length: > 0 } n ? n : view.AccessibleName;

    protected override string GetHelpTextCore() => view.Editor.Selection.Text is { } t && view.Editor.TextOf(t.Text) is { } body && t.Focus.Paragraph < body.Paragraphs.Length
        ? body.Paragraphs[t.Focus.Paragraph].PlainText : string.Join(", ", view.Editor.SelectedShapes.Select(static s => s.Description.Length > 0 ? s.Description : s.Name));

    protected override bool IsKeyboardFocusableCore() => true;

    public override object? GetPattern(PatternInterface pattern) => pattern == PatternInterface.Value ? this : base.GetPattern(pattern);

    public bool IsReadOnly => true;

    public string Value => view.Front is { } page ? string.Join('\n', PresentationEditor.TextsOf(page).Select(static t => t.Body.PlainText).Where(static t => t.Length > 0)) : "";

    public void SetValue(string value) => throw new InvalidOperationException();
}
