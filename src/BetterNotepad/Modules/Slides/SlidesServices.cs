using System.IO;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Modules.Office;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Viewing;
using BetterNotepad.Slides.Wpf.Rendering;
using BetterNotepad.Slides.Wpf.Show;
using BetterNotepad.Slides.Wpf.View;

namespace BetterNotepad.Modules.Slides;

/// <summary>Connects the view of a presentation to the app: texts, settings, clipboard, file dialogs, spelling.</summary>
internal static class SlidesServices
{
    private static readonly Lazy<WindowsSpelling?> Windows = new(WindowsSpelling.Create);

    /// <summary>What slides show by themselves, in the interface language.</summary>
    public static SceneLabels SceneLabels()
    {
        static string T(string key) => Loc.T("office.slides." + key);
        return new SceneLabels
        {
            Drawing = OfficeDrawings.Labels(), AddTitle = T("addTitle"), AddSubtitle = T("addSubtitle"), AddText = T("addText"), AddPicture = T("addPicture"), AddChart = T("addChart"), AddTable = T("addTable"),
            AddMedia = T("addMedia"), AddDiagram = T("addDiagram"), AddNotes = T("addNotes"), Date = T("date"), Footer = T("footer"), Header = T("header"),
        };
    }

    public static SlidesViewServices For(SlidesSession session, IOfficeHost host, RibbonMemory memory, Func<string, string?> keys, Action<bool> startShow)
    {
        LibraryTexts.Add(SlidesViewTexts.All);
        PickedFile? Read(string? path)
        {
            if (path is null) return null;
            try
            {
                return new PickedFile(Path.GetFileName(path), File.ReadAllBytes(path));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                Log.Warn($"slides: {ex.Message}");
                host.Notify(Loc.T("office.picture.failed", Path.GetFileName(path)), warning: true);
                return null;
            }
        }
        return new SlidesViewServices
        {
            Labels = new SlidesViewLabels { Text = LibraryTexts.Of, Culture = Loc.I.Culture, Polish = Loc.I.IsPolish, Keys = keys }, RibbonText = LibraryTexts.Of, Memory = memory,
            Renderer = session.Renderer, Layouter = session.Layouter, Spelling = Windows.Value is { } s ? new Spelling(s) : null,
            GetClipboard = host.GetClipboard, SetClipboard = host.SetClipboard, OpenLink = address => _ = host.FollowLinkAsync(address), Player = new PreviewPlayer(session.Renderer), Notify = host.Notify, Offer = host.Offer, AppKey = host.IsFreed,
            PickPictures = () => [.. host.PickPictures().Select(Read).OfType<PickedFile>()], PickMedia = video => Read(host.PickMedia(video).FirstOrDefault()), PickTheme = () => Read(host.PickTheme()),
            DrawSvg = Html.HtmlModule.DrawSvgAsync,
            // (a folder apart from that of shows: one that ends empties its own)
            MediaFolder = OfficeBackup.FilmDir, Folder = () => host.Folder, SilentMedia = AppEnv.TestMode,
            SavePicture = host.SavePicture, EditPicture = host.EditPictureAsync, StartShow = startShow, Author = () => host.Author, Sign = host.SignAsync, FileSize = () => host.FileSize,
        };
    }

    /// <summary>The settings as the view takes them.</summary>
    public static SlidesViewOptions Options(OfficeViewOptions o)
    {
        var (s, typing) = (SettingsService.I.Get<SlidesSettings>(), SettingsService.I.Get<OfficeSettings>());
        return new SlidesViewOptions
        {
            ReadOnly = o.ReadOnly, Compact = o.Compact, Comments = o.ShowComments, Panel = s.Panel, PanelWidth = s.PanelWidth, Notes = s.Notes, NotesHeight = s.NotesHeight, SideWidth = s.SideWidth,
            Ruler = s.Ruler, Gridlines = s.Grid, Guides = s.Guides, SmartGuides = s.SmartGuides, SnapToGrid = s.SnapToGrid, GridSpacing = s.GridSpacing, Spelling = s.Spelling,
            SmallTextMark = s.MarkSmallText, SmallTextSize = s.SmallText, AutoPreview = s.AutoPreview,
            SmartLists = typing.SmartLists, SmartQuotes = typing.SmartQuotes, SmartDashes = typing.SmartDashes, SmartLinks = typing.SmartLinks, CapitalizeSentences = typing.CapitalizeSentences, ShrinkPictures = typing.ShrinkPictures,
        };
    }

    /// <summary>What the user switched in the ribbon or dragged stays that way in every presentation and after a restart.</summary>
    public static void Keep(SlidesViewOptions o)
    {
        var (s, typing) = (SettingsService.I.Get<SlidesSettings>(), SettingsService.I.Get<OfficeSettings>());
        (s.Ruler, s.Grid, s.Guides, s.SmartGuides, s.SnapToGrid, s.GridSpacing) = (o.Ruler, o.Gridlines, o.Guides, o.SmartGuides, o.SnapToGrid, o.GridSpacing);
        (s.Spelling, s.MarkSmallText, s.SmallText, s.AutoPreview) = (o.Spelling, o.SmallTextMark, o.SmallTextSize, o.AutoPreview);
        (typing.SmartLists, typing.SmartQuotes, typing.SmartDashes, typing.SmartLinks, typing.CapitalizeSentences) = (o.SmartLists, o.SmartQuotes, o.SmartDashes, o.SmartLinks, o.CapitalizeSentences);
        if (o.Compact) return; // a pinned window has none of these
        (s.Panel, s.PanelWidth, s.Notes, s.NotesHeight, s.SideWidth) = (o.Panel, o.PanelWidth, o.Notes, o.NotesHeight, o.SideWidth);
        typing.ShowComments = o.Comments;
    }

    /// <summary>Every piece of text knows its language.</summary>
    private sealed class Spelling(WindowsSpelling windows) : IDocumentSpelling
    {
        public bool Supports(string language) => windows.Supports(language);

        public IReadOnlyList<Misspelling> Check(string text, string language) => [.. SpellingRules.Check(text, language, windows.Check, windows.Supports).Select(static e => new Misspelling(e.Start, e.Length))];

        public string LanguageOf(string sentence, string language) => SpellingRules.LanguageOf(sentence, language, windows.Check, windows.Supports);

        public IReadOnlyList<string> Suggest(string word, string language) => windows.Suggest(word, language);

        public void AddToDictionary(string word, string language) => windows.AddToDictionary(word, language);

        public void Ignore(string word, string language) => windows.Ignore(word, language);
    }
}
