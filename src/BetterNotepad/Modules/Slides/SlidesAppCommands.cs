using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Modules.Office;
using BetterNotepad.Office.Wpf.Ribbon;

namespace BetterNotepad.Modules.Slides;

/// <summary>The commands of the ribbon that are the app's business and not the view's: the show with its monitors, printing, PDF and pictures. "slides.app.*" have no button.</summary>
internal static class SlidesAppCommands
{
    /// <summary>The ones the ribbon has buttons for (tests).</summary>
    public static readonly string[] OnRibbon = ["slides.show.start", "slides.show.current", "slides.show.presenter", "slides.show.screen", "slides.show.check", "slides.print", "slides.export.pdf", "slides.export.png", "slides.export.png.all"];

    /// <param name="start">Starts the show: true = with the first slide; with or without presenter view, null = as the settings say.</param>
    /// <param name="print">Opens the print view: "slides", "handout6", "notes", "outline".</param>
    public static void Connect(RibbonCommands to, IOfficeHost host, ShowHost show, Action<bool, bool?> start, Action<string> print, Action check, Func<bool> canShow)
    {
        var s = SettingsService.I.Get<SlidesSettings>();
        to.Add("slides.show.start", () => start(true, null), canShow).Add("slides.show.current", () => start(false, null), canShow).Add("slides.app.presenter", () => start(false, true), canShow);
        to.Add<bool>("slides.show.presenter", on => s.PresenterView = on, () => RibbonState.Toggle(s.PresenterView));
        to.Add("slides.app.screen", () => _ = show.PlanAsync(ask: true), () => show.Screens.Count > 1);
        to.Add<string>("slides.show.screen", id =>
        {
            if (show.Screens.FirstOrDefault(x => x.Id == id) is { } screen) show.Remember(new(screen, null));
            else (s.AudienceScreen, s.AudienceScreenName) = ("", "");
        }, () => new RibbonState(true, false, s.AudienceScreen, s.AudienceScreen.Length > 0 ? s.AudienceScreenName : Loc.T("office.show.ask")));
        to.Choices("slides.show.screen", () => [new RibbonChoice("", Loc.T("office.show.ask")), .. show.Screens.Select(static x => new RibbonChoice(x.Id, x.Name) { Detail = $"{x.Pixels.Width} × {x.Pixels.Height}" + (x.HasApp ? " · " + Loc.T("office.show.screenApp") : "") })]);
        to.Add("slides.show.check", check);
        to.Add("slides.print", print).Add("slides.export.pdf", () => host.RunCommand("office.exportPdf"));
        to.Add("slides.export.png", () => host.ExportPictures(all: false)).Add("slides.export.png.all", () => host.ExportPictures(all: true));
    }
}
