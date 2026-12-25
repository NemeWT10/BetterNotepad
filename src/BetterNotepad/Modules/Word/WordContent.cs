using System.Windows;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;
using BetterNotepad.Modules.Office;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Equations;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Word.Wpf.Layout;
using BetterNotepad.Word.Wpf.Printing;
using BetterNotepad.Word.Wpf.View;

namespace BetterNotepad.Modules.Word;

/// <summary>A Word tab: the ribbon and the pages.</summary>
internal sealed class WordContent : RibbonedContent
{
    /// <summary>The app's commands in the words of the ribbon.</summary>
    private static readonly RibbonKindInfo Kind = new(DocumentKind.Word, () => WordRibbon.Definition, new Dictionary<string, (string Id, object? Value)>(StringComparer.Ordinal)
    {
        [OfficeCommandIds.Undo] = ("word.undo", null), [OfficeCommandIds.Redo] = ("word.redo", null), [OfficeCommandIds.Cut] = ("word.cut", null), [OfficeCommandIds.Copy] = ("word.copy", null),
        [OfficeCommandIds.Paste] = ("word.paste", null), [OfficeCommandIds.PasteText] = ("word.paste.text", null), [OfficeCommandIds.SelectAll] = ("word.select.all", null),
        [OfficeCommandIds.Find] = ("word.find", null), [OfficeCommandIds.Replace] = ("word.replace", null), [OfficeCommandIds.FindNext] = ("word.find.next", null),
        [OfficeCommandIds.FindPrevious] = ("word.find.previous", null), [OfficeCommandIds.GoTo] = ("word.goto", null),
        [OfficeCommandIds.Bold] = ("word.bold", null), [OfficeCommandIds.Italic] = ("word.italic", null), [OfficeCommandIds.Underline] = ("word.underline", null), [OfficeCommandIds.Strikethrough] = ("word.strike", null),
        [OfficeCommandIds.FontGrow] = ("word.font.grow", null), [OfficeCommandIds.FontShrink] = ("word.font.shrink", null), [OfficeCommandIds.CopyFormat] = ("word.painter", null),
        [OfficeCommandIds.ClearFormat] = ("word.format.clear", null), [OfficeCommandIds.ClearParagraph] = ("word.paragraph.clear", null), [OfficeCommandIds.ChangeCase] = ("word.case.next", null),
        [OfficeCommandIds.Superscript] = ("word.superscript", null), [OfficeCommandIds.Subscript] = ("word.subscript", null), [OfficeCommandIds.FontDialog] = ("word.font.dialog", null),
        [OfficeCommandIds.ParagraphDialog] = ("word.paragraph.dialog", null), [OfficeCommandIds.AlignLeft] = ("word.align.left", null), [OfficeCommandIds.AlignCenter] = ("word.align.center", null),
        [OfficeCommandIds.AlignRight] = ("word.align.right", null), [OfficeCommandIds.Justify] = ("word.align.justify", null), [OfficeCommandIds.LineSingle] = ("word.spacing.set", 1.0),
        [OfficeCommandIds.LineOneHalf] = ("word.spacing.set", 1.5), [OfficeCommandIds.LineDouble] = ("word.spacing.set", 2.0), [OfficeCommandIds.Indent] = ("word.indent", null), [OfficeCommandIds.Outdent] = ("word.outdent", null),
        [OfficeCommandIds.Bullets] = ("word.bullets", null), [OfficeCommandIds.Numbering] = ("word.numbering", null), [OfficeCommandIds.StyleNormal] = ("word.style.normal", null),
        [OfficeCommandIds.Heading1] = ("word.style.heading", "1"), [OfficeCommandIds.Heading2] = ("word.style.heading", "2"), [OfficeCommandIds.Heading3] = ("word.style.heading", "3"),
        [OfficeCommandIds.Link] = ("word.link", null), [OfficeCommandIds.Comment] = ("word.comment.new", null), [OfficeCommandIds.Spelling] = ("word.spelling.next", null), [OfficeCommandIds.Picture] = ("word.picture", null),
        [OfficeCommandIds.PageBreak] = ("word.break.page", null), [OfficeCommandIds.Table] = ("word.table.dialog", null), [OfficeCommandIds.Equation] = ("word.equation", null), [OfficeCommandIds.Footnote] = ("word.footnote", null),
        [OfficeCommandIds.Caption] = ("word.caption", null), [OfficeCommandIds.Contents] = ("word.toc.insert", "auto2"), [OfficeCommandIds.UpdateFields] = ("word.toc.update", null), [OfficeCommandIds.ShowMarks] = ("word.marks", null),
        [OfficeCommandIds.WordCount] = ("word.count", null), [OfficeCommandIds.PageNumbersFrom] = ("word.pagenumber.from", null), [OfficeCommandIds.TurnPage] = ("word.page.turn", null),
        [OfficeCommandIds.ShortWords] = ("word.shortwords", null), [OfficeCommandIds.Hyphenation] = ("word.hyphenation.dialog", null), [OfficeCommandIds.RemoveBlankPage] = ("word.blankpage.remove", null), [OfficeCommandIds.EditShapeText] = ("word.object.text", null),
    });

    private readonly WordSession _session;
    private readonly WordView _view;

    public WordContent(WordSession session, OfficeViewOptions options, IOfficeHost host, Lazy<WindowsSpelling?> spelling) : base(Kind, options, host)
    {
        _session = session;
        LibraryTexts.Add(WordViewTexts.All);
        _view = new WordView(session.Editor, new WordViewServices
        {
            Labels = new WordViewLabels { Text = LibraryTexts.Of, Culture = Loc.I.Culture, Polish = Loc.I.IsPolish, Keys = KeysOf }, RibbonText = LibraryTexts.Of, Memory = Memory,
            Drawings = new DrawingFactory(OfficeDrawings.Labels()), Spelling = spelling.Value is { } s ? new TextSpelling(s) : null, GetClipboard = host.GetClipboard, SetClipboard = host.SetClipboard, OpenLink = host.OpenLink,
            Notify = (text, warning) => host.Notify(text, warning), Offer = host.Offer, PickPictures = host.PickPictures, EditPicture = host.EditPictureAsync, Author = () => host.Author, Sign = host.SignAsync, AppKey = host.IsFreed,
        }, ViewOptions());
        _view.StateChanged += () => RefreshRibbon(_view.ContextNames);
        _view.StatusChanged += RaiseStatus;
        _view.OptionsChanged += Keep;
        _view.Failed += ex =>
        {
            Log.Error("word: layout", ex);
            host.Notify(Loc.T("office.layoutFailed"), warning: true);
        };
        Build(_view, session.Editor.Document.Theme);
    }

    internal WordView View => _view;

    /// <summary>Every piece of text knows its language.</summary>
    private sealed class TextSpelling(WindowsSpelling windows) : IWordSpelling
    {
        public bool Supports(string language) => windows.Supports(language);

        public IReadOnlyList<SpellingError> Check(string text, string language) =>
            [.. SpellingRules.Check(text, language, windows.Check, windows.Supports).Select(static e => new SpellingError(e.Start, e.Length))];

        public string LanguageOf(string sentence, string language) => SpellingRules.LanguageOf(sentence, language, windows.Check, windows.Supports);

        public IReadOnlyList<string> Suggest(string word, string language) => windows.Suggest(word, language);

        public void AddToDictionary(string word, string language) => windows.AddToDictionary(word, language);

        public void Ignore(string word, string language) => windows.Ignore(word, language);
    }

    protected override IRibbonCommands Commands => _view.Commands;

    private WordViewOptions ViewOptions()
    {
        var s = SettingsService.I.Get<OfficeSettings>();
        return new WordViewOptions
        {
            ReadOnly = Options.ReadOnly, Compact = Options.Compact, DarkPaper = !Options.WhitePage, Comments = Options.ShowComments,
            Ruler = s.WordRuler, Marks = s.WordMarks, Navigation = s.WordNavigation, Spelling = s.WordSpelling,
            SmartQuotes = s.SmartQuotes, SmartDashes = s.SmartDashes, SmartLists = s.SmartLists, SmartLinks = s.SmartLinks, CapitalizeSentences = s.CapitalizeSentences, ShrinkPictures = s.ShrinkPictures,
        };
    }

    /// <summary>What the user switched in the ribbon stays that way in every Word tab and after a restart.</summary>
    private void Keep(WordViewOptions o)
    {
        var s = SettingsService.I.Get<OfficeSettings>();
        // (every assignment tells the open views; they get the last word with the last one)
        (s.WordRuler, s.WordMarks, s.WordNavigation, s.WordSpelling) = (o.Ruler, o.Marks, o.Navigation, o.Spelling);
        (s.SmartQuotes, s.SmartDashes, s.SmartLists, s.SmartLinks, s.CapitalizeSentences) = (o.SmartQuotes, o.SmartDashes, o.SmartLists, o.SmartLinks, o.CapitalizeSentences);
        if (!o.Compact) (s.WhitePage, s.ShowComments) = (!o.DarkPaper, o.Comments);
    }

    protected override void OnApply() => _view.Options = ViewOptions();

    public override void FocusContent() => _view.FocusDocument();

    public override string? CaptureState() => _view.CaptureState();

    public override void RestoreState(string state) => _view.RestoreState(state);

    public override double Zoom { get => _view.Zoom; set => _view.Zoom = value; }

    public override void ZoomStep(int direction) => _view.ZoomStep(direction);

    public override OfficeStatus? Status => _view.Status is { } s ? new WordStatus(s.Page, s.Pages, s.Words, s.SelectedWords, s.Language) : null;

    public override Task BeforeWriteAsync() => _view.RefreshFieldsAsync();

    protected override (IDisposable Session, PrintPanel Panel, FrameworkElement? Cover) BeginPrint(PrintLabels labels, string title, string? path)
    {
        var engine = new LayoutEngine(_session.Editor.Package, new DrawingFactory(OfficeDrawings.Labels()), new MathFactory());
        var session = new WordPrintSession(_session.Editor, engine, _view.CompleteLayout, Printers, labels, Math.Max(0, _view.Status.Page - 1), title, path);
        return (session, session.Panel, session.Pages);
    }

    public override void ReleaseRendering() => _view.ReleaseHeavyContent();

    protected override void OnDispose() => _view.Dispose();
}
