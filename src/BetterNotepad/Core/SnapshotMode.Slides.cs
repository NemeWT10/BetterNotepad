using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;
using BetterNotepad.Modules.Office;
using BetterNotepad.Modules.Slides;
using BetterNotepad.UI;
using BetterNotepad.UI.Windows;

namespace BetterNotepad.Core;

internal static partial class SnapshotMode
{
    /// <summary>
    /// 28. PowerPoint tabs: a presentation in all themes with its tab icon and status bar, one made from a template, a show that offers to
    /// start, "which pictures", the question for the audience's screen, both windows of a show, the settings, pinned on top.
    /// BETTERNOTEPAD_SNAPSHOT_SLIDES = files from outside, apart by ";": "file|tab of the ribbon|slide|steps|name", or
    /// "@list.txt" with one on each line. Steps, apart by "+": print, or what <see cref="SlidesProbe.Step"/> knows. Each in Polish and light, in English and dark.
    /// </summary>
    private static async Task SlidesShots(MainWindow w)
    {
        var appearance = SettingsService.I.Get<AppearanceSettings>();
        var dir = Path.Combine(AppEnv.LocalDir, "snapshot-fixtures", "slides");
        Directory.CreateDirectory(dir);
        string F(string name) => Path.Combine(dir, name);
        SlidesFixtures.Write(F("quarterly-review.pptx"), hidden: 1);
        SlidesFixtures.Write(F("company.potx"), main: "template");
        SlidesFixtures.Write(F("talk.ppsx"), main: "slideshow");
        (w.Width, w.Height) = (1180, 740);
        var group = w.Model.ActiveGroup;
        var before = group.Active;

        async Task<OfficeDocumentView> Show(string path, bool itself = true)
        {
            w.OpenFile(path, itself: itself);
            var v = await WaitFor(() => w.ActiveView is OfficeDocumentView { Content: not null } o && (FileUtil.PathEquals(o.Document.FilePath, path) || FileUtil.PathEquals(o.Document.MadeFrom, path)) ? o : null, 15000);
            await Settle(w, 250);
            return v ?? throw new InvalidOperationException("presentation did not open: " + path);
        }

        if (Environment.GetEnvironmentVariable("BETTERNOTEPAD_SNAPSHOT_SLIDES") is { Length: > 0 } given)
        {
            (w.Width, w.Height) = (1360, 860);
            // Windows keeps menus on the screen, so the window has to be there; only where nobody sees it
            var place = (w.Left, w.Top);
            if (Monitors.OnHiddenDesktop) (w.Left, w.Top) = (0, 0);
            var scenes = given.StartsWith('@') ? File.ReadAllLines(given[1..]).Where(static l => l.Length > 0 && l[0] != '#').ToArray() : given.Split(';', StringSplitOptions.RemoveEmptyEntries);
            foreach (var one in scenes.Select(static x => x.Split('|')))
                foreach (var (theme, lang) in new[] { ("daylight", "pl"), ("aurora", "en") })
                {
                    appearance.Language = lang;
                    await UseTheme(w, theme);
                    var copy = F(Path.GetFileName(one[0]));
                    File.Copy(one[0], copy, overwrite: true);
                    var v = await Show(copy);
                    if (((OfficeDocument)v.Document).Session is { } session) await session.FullyLoaded;
                    OfficeProbe.Show(v.Content!, one.ElementAtOrDefault(1), one.ElementAtOrDefault(2));
                    await Settle(w, 500);
                    var picture = $"28_{one.ElementAtOrDefault(4) ?? $"file_{Path.GetFileNameWithoutExtension(copy)}_{(one.ElementAtOrDefault(1) ?? "").Split('.')[^1]}_{one.ElementAtOrDefault(2)}"}_{theme}_{lang}";
                    var steps = (one.ElementAtOrDefault(3) ?? "").Split('+', StringSplitOptions.RemoveEmptyEntries);
                    try
                    {
                        foreach (var step in steps.Where(static x => x != "print"))
                        {
                            SlidesProbe.Step(v.Content!, step);
                            await Settle(w, 250);
                        }
                        await Settle(w, 400);
                        if (steps.Contains("print"))
                        {
                            await v.Content!.ShowPrintAsync(v.Document.Title, v.Document.FilePath);
                            await WaitFor(() => OfficeProbe.PrintPanel(v.Content) is { Model: { IsWorking: false, Pages.Count: > 0 } } ? v : null);
                            await Settle(w, 1200);
                        }
                        SaveWithAllPopups(w, picture);
                        if (steps.Contains("print")) OfficeProbe.EndPrint(v.Content!);
                    }
                    catch (Exception ex)
                    {
                        Failures.Add($"{picture}: {ex.GetBaseException().Message}");
                    }
                    OfficeProbe.ClosePopups(v.Content!);
                    // panes are a setting: the next picture begins without
                    foreach (var step in steps.Where(static x => x.StartsWith("switch=", StringComparison.Ordinal))) SlidesProbe.Step(v.Content!, step);
                    await Settle(w, 60);
                    foreach (var g in Workspace.I.AllGroups.Where(g => g.Tabs.Contains(v.Document)).ToList()) g.Remove(v.Document);
                    DocumentManager.I.Close(v.Document);
                    w.Toasts.Clear();
                }
            appearance.Language = "en";
            (w.Left, w.Top) = place;
            (w.Width, w.Height) = (1180, 740);
            if (Environment.GetEnvironmentVariable("BETTERNOTEPAD_SNAPSHOT_SLIDES_ONLY") == "1") return;
        }

        var deck = await Show(F("quarterly-review.pptx"));
        SlidesProbe.Go(deck.Content!, 1);
        foreach (var (theme, lang) in new[] { ("aurora", "en"), ("daylight", "pl"), ("graphite", "en"), ("neon", "en"), ("sunset", "en") })
        {
            appearance.Language = lang;
            await UseTheme(w, theme);
            await WaitFor(() => deck.Content);
            await Settle(w, 200);
            await Save(w, $"28_slides_{theme}_{lang}");
        }

        foreach (var (theme, lang) in new[] { ("aurora", "en"), ("daylight", "pl") })
        {
            appearance.Language = lang;
            await UseTheme(w, theme);
            var made = await Show(F("company.potx"), itself: false);
            await Save(w, $"28_from_template_{theme}_{lang}");
            await w.CloseTabAsync(group, made.Document);
            w.Toasts.Clear();
            var talk = await Show(F("talk.ppsx"));
            await Save(w, $"28_show_offer_{theme}_{lang}");
            await w.CloseTabAsync(group, talk.Document);
            w.Toasts.Clear();
            group.Active = deck.Document;
            await WaitFor(() => deck.Content);
            await Settle(w, 200);

            // which slides become pictures
            MainWindow.SaveDialogForTest = (_, _) => (F("review.png"), 1);
            var saving = w.SaveAsync(deck.Document, saveAs: true);
            await WaitFor(() => w.Dialogs.IsOpen ? w : null);
            await Settle(w, 250);
            await Save(w, $"28_pictures_{theme}_{lang}");
            PressDialogButton(w, Loc.T("common.cancel"));
            await saving;
            MainWindow.SaveDialogForTest = null;
            await Settle(w, 400);

            // which screen the audience sees, then the two windows
            ShowHost.TestScreens = ShowHost.TwoScreens;
            deck.Run(OfficeCommandIds.ShowFromHere);
            await WaitFor(() => w.Dialogs.IsOpen ? w : null);
            await Settle(w, 250);
            await Save(w, $"28_audience_{theme}_{lang}");
            PressDialogButton(w, Loc.T("office.show.go"));
            if (await WaitFor(() => deck.IsPresenting && Application.Current.Windows.OfType<Window>().Count(x => x is not MainWindow && x.IsVisible) >= 2 ? deck : null) is null) Failures.Add("slides: the show did not open");
            await Settle(w, 300);
            var i = 0;
            foreach (var window in Application.Current.Windows.OfType<Window>().Where(static x => x is not MainWindow && x.IsVisible).ToList())
            {
                if (window.Content is FrameworkElement stage) SaveElement(stage, $"28_show_{(i++ == 0 ? "presenter" : "audience")}_{theme}_{lang}");
                if (i == 2) window.Close();
            }
            await Settle(w, 300);
            (SettingsService.I.Get<SlidesSettings>().AudienceScreen, SettingsService.I.Get<SlidesSettings>().AudienceScreenName) = ("", "");
            ShowHost.TestScreens = ShowHost.OneScreen;

            w.ShowSettings("powerpoint");
            await Settle(w, 500);
            if (SettingsPage.For(w) is { } page)
            {
                page.FindById<FrameworkElement>("slides.presenter")?.BringIntoView();
                await Settle(w, 300);
                await Save(w, $"28_settings_{theme}_{lang}");
                page.Close();
            }
            await Settle(w, 300);
        }

        appearance.Language = "en";
        await UseTheme(w, "aurora");
        w.PinOnTop(group, deck.Document);
        if (Workspace.I.Windows.FirstOrDefault(m => m.Pinned && m.AllDocuments.Contains(deck.Document)) is { } model && App.Current.WindowFor(model) is { } pin)
        {
            (pin.Left, pin.Top) = (-32000, -32000);
            await Settle(pin, 300);
            pin.Toasts.Children.Clear();
            await Save(pin, "28_pinned_aurora_en");
            pin.UnpinFromTop();
            await Settle(w, 200);
        }
        else Failures.Add("slides: pinning did not open a window");

        foreach (var d in DocumentManager.I.Documents.OfType<OfficeDocument>().ToList())
        {
            foreach (var g in Workspace.I.AllGroups.Where(g => g.Tabs.Contains(d)).ToList()) g.Remove(d);
            DocumentManager.I.Close(d);
        }
        w.Toasts.Children.Clear();
        if (before is not null && w.Model.AllDocuments.Contains(before)) group.Active = before;
        await Settle(w);
    }

    /// <summary>The window and every menu, form and tip that is open now, each where it stands.</summary>
    private static void SaveWithAllPopups(MainWindow w, string name)
    {
        w.UpdateLayout();
        RenderTargetBitmap Picture(FrameworkElement e)
        {
            var b = new RenderTargetBitmap((int)Math.Ceiling(Math.Max(1, e.ActualWidth) * Scale), (int)Math.Ceiling(Math.Max(1, e.ActualHeight) * Scale), 96 * Scale, 96 * Scale, PixelFormats.Pbgra32);
            b.Render(e);
            return b;
        }
        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            dc.DrawImage(Picture(w), new Rect(0, 0, w.ActualWidth, w.ActualHeight));
            foreach (var root in PresentationSource.CurrentSources.OfType<System.Windows.Interop.HwndSource>().Select(static x => x.RootVisual).OfType<FrameworkElement>().Where(static r => r is not Window && r.IsVisible && r.ActualWidth > 0))
                dc.DrawImage(Picture(root), new Rect(w.PointFromScreen(root.PointToScreen(new Point(0, 0))), new Size(root.ActualWidth, root.ActualHeight)));
        }
        var all = new RenderTargetBitmap((int)Math.Ceiling(w.ActualWidth * Scale), (int)Math.Ceiling(w.ActualHeight * Scale), 96 * Scale, 96 * Scale, PixelFormats.Pbgra32);
        all.Render(visual);
        WritePng(all, name);
    }
}
