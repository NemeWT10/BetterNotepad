using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;
using BetterNotepad.Modules.Office;
using BetterNotepad.UI;
using BetterNotepad.UI.Windows;

namespace BetterNotepad.Core;

internal static partial class SnapshotMode
{
    /// <summary>27. Writing in a text box and in a filled shape of a sheet, in all themes, on white and on dark paper; the tab for shapes.</summary>
    private static async Task TextBoxShots(MainWindow w)
    {
        var appearance = SettingsService.I.Get<AppearanceSettings>();
        var dir = Path.Combine(AppEnv.LocalDir, "snapshot-fixtures", "office");
        Directory.CreateDirectory(dir);
        var path = Path.Combine(dir, "text-boxes.xlsx");
        OfficeFixtures.WriteXlsx(path);
        (w.Width, w.Height) = (1360, 760);
        appearance.Language = "pl";
        w.OpenFile(path);
        var v = await WaitFor(() => w.ActiveView is OfficeDocumentView { Content: not null } o && FileUtil.PathEquals(o.Document.FilePath, path) ? o : null) ?? throw new InvalidOperationException("no workbook");
        await Settle(w, 400);
        var content = v.Content!;
        void Do(string id, object? value = null) => OfficeProbe.Execute(content, id, value);
        Do("sheet.shape.insert", "roundRect");
        OfficeProbe.Write(content, "Kształt\nz tekstem");
        Do("sheet.object.align", "right");
        Do("sheet.textbox");
        OfficeProbe.Write(content, "Pole tekstowe: zażółć gęślą jaźń, a tu zaznaczenie");
        OfficeProbe.SelectWritten(content, 38, 50);
        Do("sheet.bold");
        foreach (var theme in new[] { "graphite", "daylight", "aurora", "neon", "sunset" })
        {
            await UseTheme(w, theme);
            foreach (var white in theme is "graphite" or "aurora" ? new[] { true, false } : [true])
            {
                SettingsService.I.Get<OfficeSettings>().WhitePage = white;
                await Settle(w, 250);
                await Save(w, $"27_text_box_{theme}{(white ? "" : "_dark")}_pl");
            }
        }
        SettingsService.I.Get<OfficeSettings>().WhitePage = false;
        await UseTheme(w, "graphite");
        Do("sheet.object.fill", BetterNotepad.Office.Wpf.Ribbon.RibbonColor.None);
        OfficeProbe.SelectWritten(content, 5, 5);
        await Settle(w, 250);
        await Save(w, "27_text_box_unfilled_graphite_dark_pl");
        SettingsService.I.Get<OfficeSettings>().WhitePage = true;
        await UseTheme(w, "daylight");
        OfficeProbe.Show(content, "sheet.tab.shape", null);
        await Settle(w, 400);
        await Save(w, "27_text_box_tab_daylight_pl");
        appearance.Language = "en";
        await w.SaveAsync((OfficeDocument)v.Document);
        await w.CloseTabAsync(w.Model.ActiveGroup, v.Document);
    }

    /// <summary>
    /// 26. Word and Excel tabs: a document and a workbook with their tab icons and status bar (white and themed page), unsaved,
    /// the menu next to "+", the File and tab menus, file info, "loading", the password question and the locked state, files that cannot be shown,
    /// the dialog about a file held by another program, the settings page, pinned on top.
    /// </summary>
    private static async Task OfficeShots(MainWindow w)
    {
        var appearance = SettingsService.I.Get<AppearanceSettings>();
        var dir = Path.Combine(AppEnv.LocalDir, "snapshot-fixtures", "office");
        Directory.CreateDirectory(dir);
        string F(string name) => Path.Combine(dir, name);
        OfficeFixtures.WriteDocx(F("quarterly-report.docx"));
        OfficeFixtures.WriteXlsx(F("budget.xlsx"));
        OfficeFixtures.WriteDamaged(F("damaged.docx"));
        OfficeFixtures.WriteDocx(F("contract.docx"));
        w.Width = 1100;
        w.Height = 700;
        var group = w.Model.ActiveGroup;
        var before = group.Active;

        async Task<OfficeDocumentView> Show(string path, OfficeState until = OfficeState.Ready)
        {
            w.OpenFile(path);
            var v = await WaitFor(() => w.ActiveView is OfficeDocumentView o && FileUtil.PathEquals(o.Document.FilePath, path) && ((OfficeDocument)o.Document).State == until && (until != OfficeState.Ready || o.Content is not null) ? o : null, 15000);
            await Settle(w, 150);
            return v ?? throw new InvalidOperationException("Office file did not open: " + path);
        }

        // ── documents given from outside (a folder of samples), apart by ";": "file|tab of the ribbon|page or cells|print|theme|dark" (dark = no white page) ──
        if (Environment.GetEnvironmentVariable("BETTERNOTEPAD_SNAPSHOT_OFFICE") is { Length: > 0 } given)
        {
            (w.Width, w.Height) = (1360, 860);
            foreach (var theme in new[] { "daylight", "aurora" })
            {
                appearance.Language = "pl";
                await UseTheme(w, theme);
                foreach (var one in given.Split(';', StringSplitOptions.RemoveEmptyEntries).Select(x => x.Split('|')))
                {
                    var own = one.ElementAtOrDefault(4) is { Length: > 0 } t ? t : null;
                    if (own is not null && theme != "daylight") continue; // once is enough
                    var dark = one.ElementAtOrDefault(5) == "dark";
                    await UseTheme(w, own ?? theme);
                    SettingsService.I.Get<OfficeSettings>().WhitePage = !dark;
                    var copy = F(Path.GetFileName(one[0]));
                    File.Copy(one[0], copy, overwrite: true);
                    var v = await Show(copy);
                    if (((OfficeDocument)v.Document).Session is { } session) await session.FullyLoaded;
                    OfficeProbe.Show(v.Content!, one.ElementAtOrDefault(1), one.ElementAtOrDefault(2));
                    await Settle(w, 900);
                    var picture = $"26_file_{Path.GetFileNameWithoutExtension(copy)}_{(one.ElementAtOrDefault(1) ?? "").Split('.')[^1]}_{own ?? theme}{(dark ? "_dark" : "")}_pl";
                    await Save(w, picture);
                    if (one.ElementAtOrDefault(3) == "print")
                    {
                        await v.Content!.ShowPrintAsync(v.Document.Title, v.Document.FilePath);
                        await WaitFor(() => OfficeProbe.PrintPanel(v.Content) is { Model: { IsWorking: false, Pages.Count: > 0 } } ? v : null);
                        await Settle(w, 1200);
                        await Save(w, picture + "_print");
                        OfficeProbe.EndPrint(v.Content);
                    }
                    await w.CloseTabAsync(group, v.Document);
                }
            }
            appearance.Language = "en";
            SettingsService.I.Get<OfficeSettings>().WhitePage = true;
            (w.Width, w.Height) = (1100, 700);
        }

        // ── a document and a workbook side by side in the strip, both kinds of page ──
        var word = await Show(F("quarterly-report.docx"));
        var sheet = await Show(F("budget.xlsx"));
        OfficeProbe.Append(((OfficeDocument)sheet.Document).Session!, "Total\t126\t525");
        OfficeProbe.Select(sheet.Content!, "B2:C6");
        foreach (var (theme, lang) in new[] { ("aurora", "en"), ("daylight", "pl"), ("graphite", "en"), ("neon", "en"), ("sunset", "en") })
        {
            appearance.Language = lang;
            await UseTheme(w, theme);
            group.Active = word.Document;
            await Settle(w, 120);
            await Save(w, $"26_word_{theme}_{lang}");
            group.Active = sheet.Document;
            await Settle(w, 120);
            await Save(w, $"26_sheet_{theme}_{lang}");
        }
        appearance.Language = "en";
        await UseTheme(w, "aurora");
        SettingsService.I.Get<OfficeSettings>().WhitePage = false;
        group.Active = word.Document;
        await Settle(w, 120);
        await Save(w, "26_word_themed_page_aurora_en");
        SettingsService.I.Get<OfficeSettings>().WhitePage = true;

        // ── menus: next to "+", File and the tab's own ──
        foreach (var (theme, lang) in new[] { ("aurora", "en"), ("daylight", "pl") })
        {
            appearance.Language = lang;
            await UseTheme(w, theme);
            var fresh = w.BuildNewTabMenu(group);
            var chip = w.ActiveGroupView!.ChipFor(sheet.Document)!;
            fresh.PlacementTarget = chip;
            fresh.Placement = PlacementMode.Bottom;
            fresh.IsOpen = true;
            await Settle(w, 200);
            await SaveWithPopup(w, fresh, chip.TranslatePoint(new Point(chip.ActualWidth + 2, chip.ActualHeight - 2), w), $"26_new_menu_{theme}_{lang}");
            fresh.IsOpen = false;
            var tab = w.BuildTabMenu(group, word.Document);
            tab.PlacementTarget = chip;
            tab.IsOpen = true;
            await Settle(w, 200);
            SaveElement(tab, $"26_tab_menu_{theme}_{lang}");
            tab.IsOpen = false;
            var file = w.TopMenu.Items.OfType<MenuItem>().First();
            file.RaiseEvent(new RoutedEventArgs(MenuItem.SubmenuOpenedEvent, file));
            var items = file.Items.Cast<object>().ToList();
            file.Items.Clear();
            var cm = new ContextMenu { PlacementTarget = w.ActiveGroupView, Placement = PlacementMode.Center };
            foreach (var item in items) cm.Items.Add(item);
            cm.IsOpen = true;
            await Settle(w, 200);
            SaveElement(cm, $"26_file_menu_{theme}_{lang}");
            cm.IsOpen = false;
            cm.Items.Clear();
            foreach (var item in items) file.Items.Add(item);
            await Settle(w);

            // ── file info panel, settings page ──
            word.ToggleInfo();
            await WaitFor(() => word.InfoPanel.View?.MetadataReady == true ? word : null);
            await Settle(w, 300);
            await Save(w, $"26_info_{theme}_{lang}");
            word.ToggleInfo();
            w.ShowSettings(SettingsPageIds.Office);
            await Settle(w, 500);
            await Save(w, $"26_settings_{theme}_{lang}");
            SettingsPage.For(w)?.Close();
            await Settle(w, 300);
        }

        // ── loading (the engine is asked for a moment more than it needs) ──
        appearance.Language = "en";
        await UseTheme(w, "aurora");
        word.ShowLoadingForTest();
        await Settle(w, 60);
        await Save(w, "26_loading_aurora_en");
        word.HideLoadingForTest();

        // ── password: the question, a wrong one, cancelled ──
        var plain = File.ReadAllBytes(F("contract.docx"));
        await Task.Run(() => File.WriteAllBytes(F("contract.docx"), OfficeEngines.Converter!.Protect(plain, "secret")));
        foreach (var (theme, lang) in new[] { ("aurora", "en"), ("daylight", "pl") })
        {
            appearance.Language = lang;
            await UseTheme(w, theme);
            w.OpenFile(F("contract.docx"));
            var asking = await WaitFor(() => w.ActiveView is OfficeDocumentView { Prompt: not null } o && w.Dialogs.IsOpen ? o : null) ?? throw new InvalidOperationException("no password question");
            asking.Prompt!.SetPassword("guess");
            PressDialogButton(w, Loc.T("pdf.pw.open"));
            if (await WaitFor(() => asking.Prompt?.ErrorShown == true ? asking : null) is null) Failures.Add("office: wrong password: no inline error");
            await Settle(w, 200);
            await Save(w, $"26_password_{theme}_{lang}");
            PressDialogButton(w, Loc.T("common.cancel"));
            if (await WaitFor(() => asking.ShowsLocked && !w.Dialogs.IsOpen ? asking : null) is null) Failures.Add("office: cancelled password: not locked");
            await Settle(w, 300);
            await Save(w, $"26_locked_{theme}_{lang}");
            await w.CloseTabAsync(group, asking.Document);

            // ── a file that cannot be shown ──
            var broken = await Show(F("damaged.docx"), OfficeState.Failed);
            await WaitFor(() => broken.FailureCard?.MetadataReady == true ? broken : null);
            await Settle(w, 150);
            await Save(w, $"26_failed_{theme}_{lang}");
            await w.CloseTabAsync(group, broken.Document);

            // ── held by another program ──
            var doc = (OfficeDocument)word.Document;
            group.Active = doc;
            OfficeProbe.Append(doc.Session!, "One more line");
            using (new FileStream(doc.FilePath!, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                var saving = w.SaveAsync(doc);
                await WaitFor(() => w.Dialogs.IsOpen ? w : null);
                await Settle(w, 250);
                await Save(w, $"26_in_use_{theme}_{lang}");
                PressDialogButton(w, Loc.T("common.cancel"));
                await saving;
                await Settle(w, 200);
            }
        }

        // ── pinned on top ──
        appearance.Language = "en";
        await UseTheme(w, "aurora");
        w.PinOnTop(group, word.Document);
        if (Workspace.I.Windows.FirstOrDefault(m => m.Pinned && m.AllDocuments.Contains(word.Document)) is { } model && App.Current.WindowFor(model) is { } pin)
        {
            (pin.Left, pin.Top, pin.Width, pin.Height) = (-32000, -32000, 460, 560);
            await Settle(pin, 300);
            pin.Toasts.Children.Clear();
            await Save(pin, "26_pinned_aurora_en");
            pin.UnpinFromTop();
            await Settle(w, 200);
        }
        else Failures.Add("office: pinning did not open a window");

        foreach (var d in DocumentManager.I.Documents.OfType<OfficeDocument>().ToList())
        {
            foreach (var g in Workspace.I.AllGroups.Where(g => g.Tabs.Contains(d)).ToList()) g.Remove(d);
            DocumentManager.I.Close(d);
        }
        w.Toasts.Children.Clear();
        if (before is not null && w.Model.AllDocuments.Contains(before)) group.Active = before;
        await Settle(w);
    }
}
