using BetterNotepad.Slides.Editing;

namespace BetterNotepad.Slides.Wpf.View;

/// <summary>
/// Which operations of the editor the commands need. A command whose operation is not written yet is off everywhere (ribbon, menus, keys,
/// palette) and comes alive by itself with it: nothing has to be changed here then.
/// </summary>
internal static class PendingCommands
{
    /// <summary>A command or everything below it ("slides.comment" = "slides.comment.new" too); the longest one that fits counts.</summary>
    private static readonly Dictionary<string, string[]> Needs = new(StringComparer.Ordinal)
    {
        ["slides.copy"] = [nameof(PresentationEditor.Copy)], ["slides.cut"] = [nameof(PresentationEditor.Copy), nameof(PresentationEditor.Cut)],
        // plain text, tables and pictures can be pasted without it
        ["slides.paste.theme"] = [nameof(PresentationEditor.Paste)], ["slides.paste.keep"] = [nameof(PresentationEditor.Paste)],
        ["slides.painter"] = [nameof(PresentationEditor.CopyFormat), nameof(PresentationEditor.PasteFormat)],
        ["slides.find"] = [nameof(PresentationEditor.Find)], ["slides.replace"] = [nameof(PresentationEditor.Find), nameof(PresentationEditor.Replace), nameof(PresentationEditor.ReplaceAll)],
        ["slides.fonts"] = [nameof(PresentationEditor.Fonts), nameof(PresentationEditor.ReplaceFont)], ["slides.language"] = [nameof(PresentationEditor.SetLanguageEverywhere)],
        ["slides.link"] = [nameof(PresentationEditor.SetLink), nameof(PresentationEditor.LinkOf)],
        ["slides.size"] = [nameof(PresentationEditor.SetSlideSize)],
        ["slides.background"] = [nameof(PresentationEditor.SetBackground)], ["slides.background.all"] = [nameof(PresentationEditor.SetBackgroundForAll)], ["slides.background.hide"] = [nameof(PresentationEditor.ShowMasterShapes)],
        ["slides.colors"] = [nameof(PresentationEditor.SetColors)], ["slides.themefonts"] = [nameof(PresentationEditor.SetFonts)], ["slides.theme"] = [nameof(PresentationEditor.SetTheme)], ["slides.variant"] = [nameof(PresentationEditor.SetColors)],
        ["slides.headerfooter"] = [nameof(PresentationEditor.GetHeaderFooter), nameof(PresentationEditor.SetHeaderFooter)], ["slides.number.show"] = [nameof(PresentationEditor.GetHeaderFooter), nameof(PresentationEditor.SetHeaderFooter)],
        ["slides.number.first"] = [nameof(PresentationEditor.SetFirstNumber)], ["slides.number.skiptitle"] = [nameof(PresentationEditor.NumbersStartAfterTitle), nameof(PresentationEditor.SetNumbersStartAfterTitle)],
        ["slides.view.notespage"] = [nameof(PresentationEditor.EnsureNotes)],
        ["slides.comment"] = [nameof(PresentationEditor.AddComment)], ["slides.comment.delete"] = [nameof(PresentationEditor.DeleteComment)],
        ["slides.transition"] = [nameof(PresentationEditor.SetTransition)], ["slides.advance"] = [nameof(PresentationEditor.SetTransition)], ["slides.anim"] = [nameof(PresentationEditor.AddEffect), nameof(PresentationEditor.ChangeEffect)],
        ["slides.master.layout.add"] = [nameof(PresentationEditor.DuplicateLayout)], ["slides.master.delete"] = [nameof(PresentationEditor.DeleteLayout)], ["slides.master.rename"] = [nameof(PresentationEditor.RenamePage)],
        ["slides.master.placeholder"] = [nameof(PresentationEditor.AddPlaceholder)],
    };

    public static bool Has(string command)
    {
        for (var id = command; id.Length > 0; id = id.LastIndexOf('.') is > 0 and var dot ? id[..dot] : "")
            if (Needs.TryGetValue(id, out var operations)) return !Array.TrueForAll(operations, PresentationEditor.Has);
        return false;
    }
}
