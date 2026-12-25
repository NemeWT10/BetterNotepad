using System.Globalization;
using BetterNotepad.Core.Localization;
using BetterNotepad.Documents.Views;

namespace BetterNotepad.Modules.Office;

/// <summary>The status bar of Office tabs in words: "Page 2 of 14 · 3,218 words · Polish", "Slide 3 of 12", "Sheet 1 of 3", "Average … Count … Sum …".</summary>
internal static class OfficeStatusTexts
{
    public static IReadOnlyList<StatusSlot> Left(WordStatus s, Action? goTo, Action? count, Action? language)
    {
        var list = new List<StatusSlot>(3);
        if (s.Page > 0) list.Add(new StatusSlot(Loc.T("office.status.page", s.Page, s.Pages), goTo is null ? null : Loc.T("office.status.pageTip"), goTo));
        if (s.Words >= 0)
        {
            var text = s.SelectedWords > 0 ? Loc.T("office.status.wordsOf", Number(s.SelectedWords), Loc.Plural("office.status.words", s.Words)) : Loc.Plural("office.status.words", s.Words);
            list.Add(new StatusSlot(text, count is null ? null : Loc.T("office.status.wordsTip"), count));
        }
        if (LanguageName(s.Language) is { } name) list.Add(new StatusSlot(name, Loc.T("office.status.languageTip"), language));
        return list;
    }

    public static IReadOnlyList<StatusSlot> Left(SheetStatus s) => s.Sheets > 0 ? [new StatusSlot(Loc.T("office.status.sheet", s.Sheet, s.Sheets))] : [];

    public static IReadOnlyList<StatusSlot> Left(SlidesStatus s, Action? language, Action? smallTexts)
    {
        var list = new List<StatusSlot>(4);
        if (s.Slides > 0) list.Add(new StatusSlot(s.Slide > 0 ? Loc.T("office.status.slide", s.Slide, s.Slides) : Loc.Plural("office.status.slides", s.Slides)));
        if (s.Hidden) list.Add(new StatusSlot(Loc.T("office.status.hidden"), Loc.T("office.status.hiddenTip")));
        if (s.SelectedSlides > 1) list.Add(new StatusSlot(Loc.T("office.status.selected", s.SelectedSlides)));
        if (LanguageName(s.Language) is { } name) list.Add(new StatusSlot(name, Loc.T("office.status.languageTip"), language));
        if (s.SmallTexts > 0) list.Add(new StatusSlot(Loc.Plural("office.status.small", s.SmallTexts), Loc.T("office.status.smallTip"), smallTexts));
        return list;
    }

    public static IReadOnlyList<StatusSlot> Right(SheetStatus s)
    {
        if (s.Count <= 0) return [];
        var list = new List<StatusSlot>(3);
        if (s.Average is not null) list.Add(new StatusSlot(Loc.T("office.status.average", s.Average)));
        list.Add(new StatusSlot(Loc.T("office.status.count", Number(s.Count))));
        if (s.Sum is not null) list.Add(new StatusSlot(Loc.T("office.status.sum", s.Sum)));
        return list;
    }

    private static string Number(long n) => n.ToString("N0", Loc.I.Culture);

    /// <summary>"pl-PL" → "polski" / "Polish": the two languages of the app in its own words, others in theirs.</summary>
    internal static string? LanguageName(string? tag)
    {
        if (string.IsNullOrEmpty(tag)) return null;
        if (tag.StartsWith("pl", StringComparison.OrdinalIgnoreCase)) return Loc.T("office.lang.pl");
        if (tag.StartsWith("en", StringComparison.OrdinalIgnoreCase)) return Loc.T("office.lang.en");
        try
        {
            var c = CultureInfo.GetCultureInfo(tag);
            return (c.IsNeutralCulture ? c : c.Parent).NativeName;
        }
        catch (CultureNotFoundException)
        {
            return tag;
        }
    }
}
