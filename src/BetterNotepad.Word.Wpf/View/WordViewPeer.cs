using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using BetterNotepad.Word.Editing;

namespace BetterNotepad.Word.Wpf.View;

/// <summary>What screen readers get: a document whose value is its text; the caret's paragraph is announced as it changes.</summary>
internal sealed class WordViewPeer(WordView view) : FrameworkElementAutomationPeer(view), IValueProvider
{
    protected override AutomationControlType GetAutomationControlTypeCore() => AutomationControlType.Document;

    protected override string GetClassNameCore() => nameof(WordView);

    protected override string GetNameCore() => base.GetNameCore() is { Length: > 0 } n ? n : view.AccessibleName;

    protected override string GetHelpTextCore() => view.Editor.Document.IsValid(view.Editor.Caret) ? view.Editor.Document.ParagraphAt(view.Editor.Caret).Text : "";

    protected override bool IsKeyboardFocusableCore() => true;

    public override object? GetPattern(PatternInterface pattern) => pattern == PatternInterface.Value ? this : base.GetPattern(pattern);

    public bool IsReadOnly => view.Options.ReadOnly;

    public string Value => view.Editor.ToPlainText(new DocRange(view.Editor.Document.Start(Model.StoryId.Body), view.Editor.Document.End(Model.StoryId.Body)));

    public void SetValue(string value)
    {
        if (IsReadOnly) throw new ElementNotEnabledException();
        view.Editor.Select(new DocRange(view.Editor.Document.Start(Model.StoryId.Body), view.Editor.Document.End(Model.StoryId.Body)));
        view.Editor.InsertPlainText(value);
    }
}
