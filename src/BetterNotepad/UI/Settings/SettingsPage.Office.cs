using System.Windows.Controls;
using BetterNotepad.Core.Localization;
using BetterNotepad.Modules.Office;
using BetterNotepad.Modules.Slides;
using BetterNotepad.UI.Controls;

namespace BetterNotepad.UI;

/// <summary>"Word, Excel, PowerPoint" page: font of new documents, white page, comments, language of function names, slides and shows.</summary>
public sealed partial class SettingsPage
{
    private void BuildOffice(StackPanel panel)
    {
        var s = Section<OfficeSettings>();

        var fresh = Group(panel, Loc.T("settings.office.newGroup"));
        var picker = new FontPicker("office.font", () => s.DefaultFont, v => s.DefaultFont = v, monospace: false);
        var font = fresh.Add(new SettingRow(Glyphs.Text, Loc.T("settings.office.font"), Loc.T("settings.office.fontDesc"), picker));
        picker.InstalledChanged += ok => font.SetNotice(ok ? null : "missing", () => SettingsUi.Notice("warning", Loc.T("settings.office.fontMissing")));
        _refresh.Add(picker.Refresh);
        fresh.Add(new SettingRow("\uE8E9", Loc.T("settings.office.fontSize"), Loc.T("settings.office.fontSizeDesc"),
            Number("office.fontSize", 6, 72, Stepper.Linear(1), () => s.DefaultFontSize, v => s.DefaultFontSize = v, v => Loc.T("settings.unit.pt", v))));

        var view = Group(panel, Loc.T("settings.office.viewGroup"));
        view.Add(new SettingRow(Glyphs.Word, Loc.T("settings.office.whitePage"), Loc.T("settings.office.whitePageDesc"),
            Switch("office.whitePage", () => s.WhitePage, v => s.WhitePage = v)));
        view.Add(new SettingRow(Glyphs.Comment, Loc.T("settings.office.comments"), Loc.T("settings.office.commentsDesc"),
            Switch("office.comments", () => s.ShowComments, v => s.ShowComments = v)));

        var typing = Group(panel, Loc.T("settings.office.typingGroup"));
        void Smart(string id, Func<bool> get, Action<bool> set) => typing.Add(new SettingRow(null, Loc.T("settings.office." + id), Loc.T($"settings.office.{id}Desc"), Switch("office." + id, get, set)));
        Smart("smartQuotes", () => s.SmartQuotes, v => s.SmartQuotes = v);
        Smart("smartDashes", () => s.SmartDashes, v => s.SmartDashes = v);
        Smart("smartLists", () => s.SmartLists, v => s.SmartLists = v);
        Smart("smartLinks", () => s.SmartLinks, v => s.SmartLinks = v);
        Smart("capitals", () => s.CapitalizeSentences, v => s.CapitalizeSentences = v);
        Smart("shrink", () => s.ShrinkPictures, v => s.ShrinkPictures = v);
        var author = new TextBox { Text = s.Author, Width = 200, Height = 34, Padding = new System.Windows.Thickness(10, 0, 10, 0), VerticalContentAlignment = System.Windows.VerticalAlignment.Center, Uid = "office.author" };
        author.TextChanged += (_, _) => (s.Author, s.AuthorKnown) = (author.Text, true);
        fresh.Add(new SettingRow(Glyphs.Comment, Loc.T("settings.office.author"), Loc.T("settings.office.authorDesc"), author));

        BuildSlides(panel);

        var formulas = Group(panel, Loc.T("settings.office.formulaGroup"));
        formulas.Add(new SettingRow(null, Loc.T("settings.office.likeExcel"), Loc.T("settings.office.likeExcelDesc"), Switch("office.likeExcel", () => s.InputLikeExcel, v => s.InputLikeExcel = v)));
        formulas.Add(new SettingRow(null, Loc.T("settings.office.pivotFormulas"), Loc.T("settings.office.pivotFormulasDesc"), Switch("office.pivotFormulas", () => s.PivotFormulas, v => s.PivotFormulas = v)));
        formulas.Add(new SettingRow(Glyphs.Sheet, Loc.T("settings.office.functions"), Loc.T("settings.office.functionsDesc"),
            Segment("office.functions", [("auto", Loc.T("settings.office.functionsAuto")), ("pl", Loc.T("settings.office.functionsPl")), ("en", Loc.T("settings.office.functionsEn"))],
                () => s.FunctionLanguage, v => s.FunctionLanguage = v)));
    }

    private void BuildSlides(StackPanel panel)
    {
        var s = Section<SlidesSettings>();
        var slides = Group(panel, Loc.T("settings.slides.group"));
        slides.Add(new SettingRow(Glyphs.Slides, Loc.T("settings.slides.size"), Loc.T("settings.slides.sizeDesc"),
            Segment("slides.size", [("wide", Loc.T("settings.slides.wide")), ("classic", Loc.T("settings.slides.classic"))], () => s.WideSlides ? "wide" : "classic", v => s.WideSlides = v == "wide")));
        slides.Add(new SettingRow(null, Loc.T("settings.slides.smallText"), Loc.T("settings.slides.smallTextDesc"), Switch("slides.smallText", () => s.MarkSmallText, v => s.MarkSmallText = v)));
        slides.Add(new SettingRow(null, Loc.T("settings.slides.smallTextSize"), Loc.T("settings.slides.smallTextSizeDesc"),
            Number("slides.smallTextSize", 8, 28, Stepper.Linear(1), () => s.SmallText, v => s.SmallText = v, v => Loc.T("settings.unit.pt", v))));
        slides.Add(new SettingRow(null, Loc.T("settings.slides.presenter"), Loc.T("settings.slides.presenterDesc"), Switch("slides.presenter", () => s.PresenterView, v => s.PresenterView = v)));
        var known = s.AudienceScreen.Length > 0;
        var forget = SettingsUi.Button(Loc.T("settings.slides.audienceForget"), (_, _) =>
        {
            (s.AudienceScreen, s.AudienceScreenName) = ("", "");
            ShowPage(SettingsPageIds.Office, animate: false);
        }, id: "slides.audienceForget");
        forget.IsEnabled = known;
        slides.Add(new SettingRow(null, Loc.T("settings.slides.audience"), known ? Loc.T("settings.slides.audienceKnown", s.AudienceScreenName) : Loc.T("settings.slides.audienceAsk"), forget));
        slides.Add(new SettingRow(Glyphs.Image, Loc.T("settings.slides.pictureWidth"), Loc.T("settings.slides.pictureWidthDesc"),
            Segment("slides.pictureWidth", [("1280", "1280"), ("1920", "1920"), ("3840", "3840")], () => s.PictureWidth.ToString(System.Globalization.CultureInfo.InvariantCulture), v => s.PictureWidth = int.Parse(v, System.Globalization.CultureInfo.InvariantCulture))));
    }
}
