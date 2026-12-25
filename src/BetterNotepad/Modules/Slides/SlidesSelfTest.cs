#if DEBUG
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media.Imaging;
using BetterNotepad.Core;
using BetterNotepad.Core.Commands;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;
using BetterNotepad.Documents.Session;
using BetterNotepad.Modules.Info;
using BetterNotepad.Modules.Office;
using BetterNotepad.Modules.Pdf;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.UI;
using BetterNotepad.UI.Windows;
using static BetterNotepad.Modules.Office.OfficeSelfTest;

namespace BetterNotepad.Modules.Slides;

/// <summary>
/// Debug self-test of the PowerPoint tabs, with the tools of <see cref="OfficeSelfTest"/>: what they have in common with Word and Excel once
/// more for this kind (loading, working copy, restart, saving, passwords, files in use, changes on disk, tray…), and what only they have:
/// templates, shows, export as pictures, windows and monitors of the slide show.
/// With BETTERNOTEPAD_SLIDES_CORPUS=&lt;folder&gt; every presentation under it is opened, edited, saved, opened again and brought back as after a restart.
/// </summary>
internal static class SlidesSelfTest
{
    public static Task Run(MainWindow w, List<string> failures) => RunSteps(w, failures, "slides",
    [
        ("nothing is loaded before the first presentation", LazyLoading), ("edit, working copy, restart, save", EditAndSave), ("save as", SaveAs), ("PDF and pictures", Export), ("templates and shows", TemplatesAndShows),
        ("in use, read-only, changed on disk", OtherPrograms), ("password", Password), ("files that cannot be shown", CannotShow), ("new presentations", NewPresentations), ("commands and shortcuts", Commands), ("keyboard and mouse", Interaction), ("every command once", EveryCommand),
        ("split, pinned, tray", ViewsAndTray), ("slide show", SlideShow), ("films and links in a show", FilmsAndLinks), ("drawings and themes from files", FromFiles), ("print view", Printing), ("themes, settings, file info", Around), ("everything goes", LettingGo), ("corpus", Corpus),
    ]);

    private static List<string> LoadedForSlides() => [.. LoadedAssemblies().Where(static n => n.StartsWith("BetterNotepad.Slides", StringComparison.Ordinal))];

    private static async Task LazyLoading()
    {
        Check(LoadedForSlides().Count == 0, "loaded before any presentation: " + string.Join(", ", LoadedForSlides()));
        SlidesFixtures.Write(F("lazy.pptx"));
        SlidesFixtures.Write(F("waiting.pptx"));
        var group = _w.Model.ActiveGroup;
        var waiting = DocumentManager.I.Open(F("waiting.pptx"));
        group.Add(waiting, activate: false);
        group.Add(DocumentManager.I.NewUntitled(DocumentKind.Slides)!, activate: false);
        await Idle(100);
        SessionService.I.Flush();
        Check(LoadedForSlides().Count == 0, "loaded by tabs in the background: " + string.Join(", ", LoadedForSlides()));
        var v = await Open(F("lazy.pptx"));
        Check(v.Content is not null && LoadedForSlides().Count == 2, "the assemblies come with the first presentation: " + string.Join(", ", LoadedForSlides()));
        Check(((OfficeDocument)waiting).State == OfficeState.NotLoaded, "background tabs are not read");
    }

    private static async Task EditAndSave()
    {
        SlidesFixtures.Write(F("review.pptx"));
        var original = File.ReadAllBytes(F("review.pptx"));
        var parts = OfficeFixtures.Parts(F("review.pptx"));
        var v = await Open(F("review.pptx"));
        var doc = (OfficeDocument)v.Document;
        Check(doc is { Kind: DocumentKind.Slides, IsDirty: false, CanSave: true, MustSaveAs: false }, $"opened: {doc.State}, dirty {doc.IsDirty}");
        Check(Lines(doc).SequenceEqual(SlidesFixtures.Lines), "the text: " + string.Join(" | ", Lines(doc)));
        SlidesProbe.Go(v.Content!, 2);
        v.Content!.Zoom = 0.7;
        Append(doc, "Added in the app: ąćę <&>");
        Check(doc.IsDirty && Chip(doc)?.Document.IsDirty == true, "an edit makes the tab unsaved");
        await Backup(doc);
        Check(File.Exists(doc.Backup.DataFile) && File.ReadAllBytes(F("review.pptx")).AsSpan().SequenceEqual(original), "working copy on disk, the file untouched");
        Append(doc, "And one more");
        Check(await Until(() => OfficeFixtures.Parts(doc.Backup.DataFile)["ppt/slides/slide3.xml"].AsSpan().IndexOf("And one more"u8) > 0, 9000), "the working copy follows by itself");

        _w.CaptureViewState();
        var entry = SessionService.I.Capture().Documents.First(d => d.Id == doc.Id);
        var again = (OfficeDocument)SessionService.RestoreDocument(entry)!;
        Check(again is { IsDirty: true, State: OfficeState.NotLoaded } && again.SessionState is { Length: > 0 } && again.SessionState == entry.State, "after a restart: unsaved, not read yet, with its view");
        await again.LoadAsync();
        Check(again.State == OfficeState.Ready && Lines(again).SequenceEqual(Lines(doc)), $"after a restart: both edits are back: {again.State} {again.Error}: {string.Join(" | ", Lines(again))}");
        await Interrupted(doc);

        Check(await _w.SaveAsync(doc) && !doc.IsDirty && !File.Exists(doc.Backup.DataFile), "saved: clean, working copy gone");
        var now = OfficeFixtures.Parts(F("review.pptx"));
        Check(now.Keys.Order().SequenceEqual(parts.Keys.Order()), "the same parts: " + string.Join(", ", now.Keys));
        foreach (var (name, data) in parts)
            Check(data.AsSpan().SequenceEqual(now[name]) == name is not ("ppt/slides/slide3.xml" or "docProps/core.xml"), $"part {name}: only the edited slide and the date of the last change are new");
        Check(Encoding(F("review.pptx"), "docProps/core.xml").Contains("Jan Kowalski"), "the author stays");
        await Idle(600);
        Check(doc is { External: ExternalChange.None, IsDirty: false }, "our own save is no change by somebody else");
        RunEdit("edit.undo");
        Check(doc.IsDirty && Lines(doc).Count == SlidesFixtures.Lines.Count + 1, "undo after saving: unsaved again");
        RunEdit("edit.redo");
        Check(!doc.IsDirty, "redo: as saved");

        // quitting writes what is not on disk yet
        Append(doc, "typed right before quitting");
        OfficeModule.FlushBackups();
        Check(OfficeFixtures.Parts(doc.Backup.DataFile)["ppt/slides/slide3.xml"].AsSpan().IndexOf("typed right before quitting"u8) > 0, "quitting writes the working copy at once");
        var closing = _w.CloseTabAsync(_w.Model.ActiveGroup, doc);
        Check(await Press(Loc.T("close.discard")) && await closing && !File.Exists(doc.Backup.DataFile), "closing asks; “Don't save” leaves nothing behind");
    }

    private static async Task SaveAs()
    {
        SlidesFixtures.Write(F("plan.pptx"));
        var doc = (OfficeDocument)(await Open(F("plan.pptx"))).Document;
        var (name, filter, index) = doc.SaveAsDialog();
        Check(name == "plan.pptx" && index == 1 && filter.StartsWith("PowerPoint presentation (*.pptx)|*.pptx|", StringComparison.Ordinal) && filter.Contains("*.potx") && filter.Contains("*.ppsx") && filter.Contains("*.pdf") && filter.Contains("*.png") && !filter.Contains("pptm"), "the dialog's filter: " + filter);
        Append(doc, "copy");
        foreach (var (file, type) in new[] { ("template.potx", "presentationml.template.main+xml"), ("show.ppsx", "presentationml.slideshow.main+xml"), ("copy.pptx", "presentationml.presentation.main+xml") })
        {
            Answer(F(file), 1);
            Check(await _w.SaveAsync(doc, saveAs: true) && FileUtil.PathEquals(doc.FilePath, F(file)) && Encoding(F(file), "[Content_Types].xml").Contains(type), $"saved as {file}: {Encoding(F(file), "[Content_Types].xml")}");
            Append(doc, "more");
            Check(await _w.SaveAsync(doc) && Encoding(F(file), "[Content_Types].xml").Contains(type), $"Ctrl+S keeps {file} what it is");
        }
        Check(!Encoding(F("plan.pptx"), "ppt/slides/slide3.xml").Contains("copy"), "the first file stays as it was");

        SlidesFixtures.Write(F("macros.pptm"), macros: true);
        var macros = (OfficeDocument)(await Open(F("macros.pptm"))).Document;
        Append(macros, "more");
        Check(await _w.SaveAsync(macros) && OfficeFixtures.Parts(F("macros.pptm")).ContainsKey("ppt/vbaProject.bin") && Encoding(F("macros.pptm"), "[Content_Types].xml").Contains("presentation.macroEnabled"), "a .pptm keeps its macros");
        Answer(F("clean.pptx"), 2);
        Check(await _w.SaveAsync(macros, saveAs: true) && !OfficeFixtures.Parts(F("clean.pptx")).Keys.Any(static k => k.Contains("vba", StringComparison.OrdinalIgnoreCase)) && !Encoding(F("clean.pptx"), "[Content_Types].xml").Contains("macroEnabled"), "as .pptx it has none");
    }

    private static async Task Export()
    {
        SlidesFixtures.Write(F("deck.pptx"), hidden: 1);
        var v = await Open(F("deck.pptx"));
        var doc = (OfficeDocument)v.Document;
        Append(doc, "unsaved");
        Answer(F("deck.pdf"), 1);
        Check(!await _w.SaveAsync(doc, saveAs: true) && doc.IsDirty && FileUtil.PathEquals(doc.FilePath, F("deck.pptx")), "PDF is an export: the tab stays what it was");
        Check(File.Exists(F("deck.pdf")) && File.ReadAllBytes(F("deck.pdf")).AsSpan().StartsWith("%PDF"u8), "PDF written");
        _w.OpenFile(F("deck.pdf"));
        Check(await Until(() => _w.ActiveView is PdfDocumentView { PageCountOrZero: 2 }), "a page for every slide of the show: " + (_w.ActiveView as PdfDocumentView)?.PageCountOrZero);
        await _w.CloseTabAsync(_w.Model.ActiveGroup, _w.ActiveDocument!);
        _w.Model.ActiveGroup.Active = doc;
        await Until(() => _w.ActiveView == v);

        static (int Width, int Height) Size(string path)
        {
            using var fs = File.OpenRead(path);
            var f = BitmapDecoder.Create(fs, BitmapCreateOptions.None, BitmapCacheOption.OnLoad).Frames[0];
            return (f.PixelWidth, f.PixelHeight);
        }
        SlidesProbe.Go(v.Content!, 1);
        Answer(F("one.png"), 1);
        var saving = _w.SaveAsync(doc, saveAs: true);
        Check(await Press(Loc.T("office.pictures.one")) && !await saving && File.Exists(F("one.png")) && Size(F("one.png")) == (1920, 1080), "the slide in front as PNG");
        OfficeProbe.Execute(v.Content!, "slides.export.png.all", null);
        Check(await Until(() => Directory.Exists(F("one")) && Directory.GetFiles(F("one"), "*.png").Length == 3), "all slides in a folder of their own");
        Check(Directory.Exists(F("one")) && Directory.GetFiles(F("one")).Select(Path.GetFileName).Order().SequenceEqual(["Slide 01.png", "Slide 02.png", "Slide 03.png"]), "their names: " + (Directory.Exists(F("one")) ? string.Join(", ", Directory.GetFiles(F("one")).Select(Path.GetFileName)) : ""));
        await Until(() => ToastTexts().Any(static t => t.Contains("3 slides")));
        saving = _w.SaveAsync(doc, saveAs: true);
        Check(await Press(Loc.T("office.pictures.all", 3)) && !await saving && Directory.Exists(F("one (2)")), "a folder that is there already is left alone");
        saving = _w.SaveAsync(doc, saveAs: true);
        Check(await Press(Loc.T("common.cancel")) && !await saving && !Directory.Exists(F("one (3)")), "cancelled: nothing written");

        // the form: into a folder as JPEG, one and several onto the clipboard
        Directory.CreateDirectory(F("chosen"));
        OfficeDocumentView.PickFolderForTest = static () => F("chosen");
        void Fill(int what, int format, int to)
        {
            _w.RunCommand("office.exportPictures");
            SlidesPictureForm.Last!.Done(new Dictionary<string, object> { ["what"] = what, ["format"] = format, ["width"] = 640.0, ["to"] = to });
            OfficeProbe.ClosePopups(v.Content!);
        }
        Fill(1, 1, 0);
        Check(await Until(static () => Directory.Exists(F(@"chosen\deck")) && Directory.GetFiles(F(@"chosen\deck"), "*.jpg").Length == 3) && Size(Directory.GetFiles(F(@"chosen\deck"))[0]) == (640, 360), "the form: all slides as JPEG of the wished width");
        OfficeDocumentView.TestClipboard = null;
        Fill(0, 0, 1);
        Check(await Until(static () => OfficeDocumentView.TestClipboard?.GetDataPresent("PNG") == true), "one slide on the clipboard as a picture");
        Fill(1, 0, 1);
        Check(await Until(static () => OfficeDocumentView.TestClipboard?.GetData(DataFormats.FileDrop) is string[] { Length: 3 } files && files.All(File.Exists)), "several slides on the clipboard as files");
        OfficeBackup.DeleteOrphans();
        Check(!Directory.Exists(OfficeBackup.ClipboardDir), "…which go with the next start");
        (OfficeDocumentView.TestClipboard, OfficeDocumentView.PickFolderForTest) = (null, null);
        Check(doc.IsDirty && Lines(doc).Contains("unsaved"), "the presentation is as unsaved as before");
    }

    private static async Task TemplatesAndShows()
    {
        SlidesFixtures.Write(F("company.potx"), main: "template");
        var bytes = File.ReadAllBytes(F("company.potx"));
        _w.OpenFile(F("company.potx"));
        Check(await Until(() => _w.ActiveView is OfficeDocumentView { Content: not null } a && a.Document is { IsUntitled: true, Kind: DocumentKind.Slides }), "a template gives a new presentation");
        if (_w.ActiveDocument is not OfficeDocument made) return;
        Check(made is { Title: "new presentation 1.pptx", IsDirty: false } && Lines(made).SequenceEqual(SlidesFixtures.Lines), $"with the template's slides, untouched: {made.Title}, dirty {made.IsDirty}");
        _w.OpenFile(F("company.potx"));
        await Idle(100);
        Check(_w.ActiveDocument == made && DocumentManager.I.Documents.OfType<OfficeDocument>().Count() == 1, "opened again while nothing was done with it: the same tab");
        var entry = SessionService.I.Capture().Documents.First(d => d.Id == made.Id);
        var again = (OfficeDocument)SessionService.RestoreDocument(entry)!;
        await again.LoadAsync();
        Check(again is { IsDirty: false, IsUntitled: true } && Lines(again).SequenceEqual(SlidesFixtures.Lines), $"after a restart it still has them: {again.State} {again.Error}");
        Check(!made.TryRelease() || made.State == OfficeState.Ready, "its content is not let go of: the template may change");
        Append(made, "mine");
        await Backup(made);
        again = (OfficeDocument)SessionService.RestoreDocument(entry)!;
        await again.LoadAsync();
        Check(again is { IsDirty: true } && Lines(again).Contains("mine"), "edited: after a restart with the edit");
        Answer(F("made.pptx"), 1);
        Check(await _w.SaveAsync(made) && made is { MadeFrom: null, IsUntitled: false } && Encoding(F("made.pptx"), "[Content_Types].xml").Contains("presentation.main+xml"), "saved as an ordinary presentation");
        Check(File.ReadAllBytes(F("company.potx")).AsSpan().SequenceEqual(bytes), "the template is untouched");

        await CloseAll();
        _w.OpenFile(F("company.potx"));
        await Until(() => _w.ActiveView is OfficeDocumentView { Content: not null });
        Check(Descendants<Button>(_w.Toasts).FirstOrDefault(static b => b.Content as string == Loc.T("office.fromTemplate.edit")) is { } edit, "“Edit the template” is offered");
        Descendants<Button>(_w.Toasts).FirstOrDefault(static b => b.Content as string == Loc.T("office.fromTemplate.edit"))?.RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent));
        Check(await Until(() => FileUtil.PathEquals(_w.ActiveDocument?.FilePath, F("company.potx"))) && DocumentManager.I.Documents.OfType<OfficeDocument>().Count() == 1, "…and takes the place of the new one");
        _w.OpenFile(F("company.potx"));
        await Idle(60);
        Check(FileUtil.PathEquals(_w.ActiveDocument?.FilePath, F("company.potx")), "while the template itself is open, its tab is what opens");

        // a show opens for editing and offers to start
        ShowHost.TestScreens = ShowHost.OneScreen;
        SlidesFixtures.Write(F("talk.ppsx"), main: "slideshow");
        var v = await Open(F("talk.ppsx"));
        Check(v.Content is not null && !v.IsPresenting && ToastTexts().Any(static t => t.Contains("ready slide show")), "a .ppsx opens for editing and offers the show: " + string.Join(" | ", ToastTexts()));
        Descendants<Button>(_w.Toasts).FirstOrDefault(static b => b.Content as string == Loc.T("office.show.start"))?.RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent));
        Check(await Until(() => v.IsPresenting), "“Start the show” starts it");
        ((SlidesContent)v.Content!).Show?.End();
        Check(await Until(() => !v.IsPresenting), "…and it ends");
    }

    private static async Task OtherPrograms()
    {
        SlidesFixtures.Write(F("shared.pptx"));
        using (new FileStream(F("shared.pptx"), FileMode.Open, FileAccess.ReadWrite, FileShare.Read))
        {
            File.WriteAllText(F("~$shared.pptx"), "owner");
            var held = (OfficeDocument)(await Open(F("shared.pptx"))).Document;
            Check(held is { State: OfficeState.Ready, HeldBy: "PowerPoint" } && ToastTexts().Any(static t => t.Contains("is also open in PowerPoint")), $"open in PowerPoint: held by {held.HeldBy}");
            Append(held, "mine");
            var saving = _w.SaveAsync(held);
            Check(await Until(() => DialogTexts().Any(static t => t.Contains("while PowerPoint is using it"))) && await Press(Loc.T("common.cancel")) && !await saving && held.IsDirty, "saving explains the lock, nothing is lost");
        }
        File.Delete(F("~$shared.pptx"));

        SlidesFixtures.Write(F("locked.pptx"));
        File.SetAttributes(F("locked.pptx"), FileAttributes.ReadOnly);
        var v = await Open(F("locked.pptx"));
        Check(v.Document.IsLocked && OfficeProbe.Options(v.Content!).ReadOnly, "a read-only file opens locked");
        File.SetAttributes(F("locked.pptx"), FileAttributes.Normal);

        SlidesFixtures.Write(F("team.pptx"));
        v = await Open(F("team.pptx"));
        var doc = (OfficeDocument)v.Document;
        SlidesProbe.Go(v.Content!, 2);
        void Other(string title)
        {
            SlidesFixtures.Write(F("team.pptx"), [(title, "a"), ("b", "c"), ("d", "e")]);
            File.SetLastWriteTimeUtc(F("team.pptx"), DateTime.UtcNow.AddMinutes(++_clock));
        }
        Other("theirs");
        Check(await Until(() => Lines(doc)[0] == "theirs") && !doc.IsDirty, "changed by somebody else, nothing unsaved: the new version shows");
        Check(await Until(() => v.Content?.Status is SlidesStatus { Slide: 3 }), "…at the same slide: " + v.Content?.Status);
        Append(doc, "mine");
        Other("theirs again");
        _w.CheckExternalChanges([doc]);
        Check(doc.External == ExternalChange.Modified && Lines(doc).Contains("mine"), "unsaved: noticed, nothing lost");
        if (!_w.IsActive) _w.QueueExternalPrompt(doc);
        Check(await Press(Loc.T("external.reload")) && await Until(() => Lines(doc)[0] == "theirs again") && !doc.IsDirty, "reload: theirs");
        await AnswerLeftovers();

        // while a show runs the slides do not change under the audience
        ShowHost.TestScreens = ShowHost.OneScreen;
        v.Run(OfficeCommandIds.ShowFromStart);
        await Until(() => v.IsPresenting);
        Other("during the show");
        _w.CheckExternalChanges([doc]);
        await Idle(700);
        Check(v.IsPresenting && Lines(doc)[0] == "theirs again", "changed during a show: the show goes on");
        ((SlidesContent)v.Content!).Show!.End();
        Check(await Until(() => Lines(doc)[0] == "during the show") && !doc.IsDirty, "…and the new version comes after it: " + Lines(doc)[0]);
    }

    private static async Task Password()
    {
        SlidesFixtures.Write(F("plain.pptx"));
        var plain = File.ReadAllBytes(F("plain.pptx"));
        await Task.Run(() => File.WriteAllBytes(F("secret.pptx"), OfficeEngines.Converter!.Protect(plain, "tajne 1")));
        _w.OpenFile(F("secret.pptx"));
        Check(await Until(static () => _w.ActiveView is OfficeDocumentView { Prompt: not null }), "a protected presentation asks for its password");
        if (_w.ActiveView is not OfficeDocumentView v) return;
        v.Prompt!.SetPassword("tajne 1");
        var doc = (OfficeDocument)v.Document;
        Check(await Press(Loc.T("pdf.pw.open")) && await Until(() => v.Content is not null) && Lines(doc).SequenceEqual(SlidesFixtures.Lines), "the right one opens it");
        Append(doc, "secret line");
        await Backup(doc);
        Check(OfficeSniffer.IsCompound(File.ReadAllBytes(doc.Backup.DataFile)), "the working copy is encrypted too");
        Check(await _w.SaveAsync(doc) && OfficeSniffer.IsCompound(File.ReadAllBytes(F("secret.pptx"))), "saving keeps the protection");
        OfficeDocument.ForgetPasswords();
    }

    private static async Task CannotShow()
    {
        SlidesFixtures.WriteDamaged(F("damaged.pptx"));
        var v = await Open(F("damaged.pptx"), static s => s == OfficeState.Failed);
        Check(v.Document is OfficeDocument { Error: OfficeOpenError.Damaged, CanSave: false } && v.FailureCard is not null, "damaged: said on the Info card");
        await Until(() => v.FailureCard?.MetadataReady == true);
        Check(Texts(v).Contains(Loc.T("office.fail.damaged")), "…in plain words");
        SlidesFixtures.Write(F("damaged.pptx"));
        Click(v, Loc.T("office.fail.retry"));
        Check(await Until(() => v.Content is not null), "repaired: “Try again” opens it");
        OfficeFixtures.WriteDocx(F("letter.pptx"));
        SlidesFixtures.Write(F("deck.docx"));
        File.WriteAllBytes(F("empty.pptx"), []);
        Check((await Open(F("letter.pptx"), static s => s == OfficeState.Failed)).Document is OfficeDocument { Error: OfficeOpenError.WrongContent }, "a Word document called .pptx");
        Check((await Open(F("deck.docx"), static s => s == OfficeState.Failed)).Document is OfficeDocument { Error: OfficeOpenError.WrongContent }, "a presentation called .docx");
        await Task.Run(static () =>
        {
            var old = new BetterNotepad.Office.Protection.CompoundWriter();
            old.Add("PowerPoint Document", new byte[5000]);
            File.WriteAllBytes(F("old.ppt"), old.ToArray());
        });
        Check((await Open(F("old.ppt"), static s => s == OfficeState.Failed)).Document is OfficeDocument { Error: OfficeOpenError.OldFormat or OfficeOpenError.Damaged }, "an old presentation goes to the converter, which says no to a broken one: " + (_w.ActiveDocument as OfficeDocument)?.Error);
        Check((await Open(F("empty.pptx"))).Document is OfficeDocument { State: OfficeState.Ready, IsDirty: false }, "an empty file is a new presentation");
    }

    private static async Task NewPresentations()
    {
        _w.RunCommand("office.newSlides");
        Check(await Until(static () => _w.ActiveView is OfficeDocumentView { Content: not null } a && a.Document.Kind == DocumentKind.Slides), "the command opens a tab");
        if (_w.ActiveDocument is not OfficeDocument doc) return;
        Check(doc is { Title: "new presentation 1.pptx", IsUntitled: true, IsDirty: false }, $"“{doc.Title}”, dirty {doc.IsDirty}");
        SettingsService.I.Get<AppearanceSettings>().Language = "pl";
        Check(doc.Title == "nowa prezentacja 1.pptx", "in Polish: " + doc.Title);
        SettingsService.I.Get<AppearanceSettings>().Language = "en";
        await Until(static () => _w.ActiveView is OfficeDocumentView { Content: not null });
        Append(doc, "first line");
        await Backup(doc);
        var again = (OfficeDocument)SessionService.RestoreDocument(SessionService.I.Capture().Documents.First(d => d.Id == doc.Id))!;
        await again.LoadAsync();
        Check(again is { IsDirty: true, IsUntitled: true } && Lines(again).Contains("first line"), $"survives a restart: {again.State} {again.Error}");
        string? suggested = null;
        MainWindow.SaveDialogForTest = (n, _) =>
        {
            suggested = n;
            return (F("fresh.pptx"), 1);
        };
        Check(await _w.SaveAsync(doc) && suggested == "new presentation 1.pptx" && doc is { IsUntitled: false, IsDirty: false }, "saving asks for a place: " + suggested);
        var about = OfficeFixtures.Parts(F("fresh.pptx")).Where(static p => p.Key.StartsWith("docProps", StringComparison.Ordinal)).Select(static p => System.Text.Encoding.UTF8.GetString(p.Value));
        Check(!about.Any(static x => x.Contains(Environment.UserName, StringComparison.OrdinalIgnoreCase) || x.Contains(Environment.MachineName, StringComparison.OrdinalIgnoreCase)), "no personal data in a new file");
        await CloseAll();
        var menu = _w.BuildNewTabMenu(_w.Model.ActiveGroup);
        ((MenuItem)menu.Items[3]!).RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
        Check(await Until(static () => _w.ActiveDocument is OfficeDocument { Kind: DocumentKind.Slides, IsUntitled: true }), "the menu next to “+” makes one");
        Check(await _w.CloseTabAsync(_w.Model.ActiveGroup, _w.ActiveDocument!) && !_w.DialogLayer.IsOpen, "an untouched one closes without a question");
    }

    private static async Task Commands()
    {
        SlidesFixtures.Write(F("keys.pptx"));
        var v = await Open(F("keys.pptx"));
        AppCommand? Match(string keys, bool content = true)
        {
            var c = _w.Context();
            return Keymap.Match(KeyChord.Parse(keys)!.Value, new CommandContext { Window = c.Window, Document = c.Document, Group = c.Group, Editor = c.Editor, ContentFocused = content });
        }
        Check(Match("F5")?.Id == "slides.showFromStart" && Match("Shift+F5")?.Id == "slides.showFromHere" && Match("Alt+F5")?.Id == "slides.presenterView", "F5, Shift+F5, Alt+F5");
        Check(Match("F5", content: false)?.Id == "slides.showFromStart", "F5 wherever the keyboard is");
        Check(Match("Ctrl+G")?.Id is null or "slides.group" && Match("Ctrl+D")?.Id is null or "slides.duplicate" && Match("Ctrl+=")?.Id is null or "slides.subscript", "keys of the slide never fall through to the app: " + Match("Ctrl+G")?.Id);
        Check(Match("Ctrl+P")?.Id == "office.print" && PillKeys() == "Ctrl+Shift+P", "Ctrl+P prints, the search box names another key: " + PillKeys());
        // parts of the view that are still to come leave buttons grey: they are listed, the app's own must work
        Log.Info("selftest: slides: buttons without a function: " + string.Join(", ", OfficeProbe.DeadButtons(v.Content!)));
        Check(!OfficeProbe.DeadButtons(v.Content!).Intersect(SlidesAppCommands.OnRibbon).Any(), "buttons of the app without a function");
        var unknown = OfficeCommands.All.Where(c => c.Kinds.Contains(DocumentKind.Slides) && c.Command != OfficeCommandIds.ToggleRibbon && !OfficeProbe.Knows(v.Content!, c.Command)).Select(static c => c.Id).ToList();
        Check(unknown.Count == 0, "commands of the palette that lead nowhere: " + string.Join(", ", unknown));
        // every one that has a button is the button's, so its shortcut shows in the tip
        var ribbon = BetterNotepad.Office.Wpf.Ribbon.SlidesRibbon.Definition.Commands().Select(static c => c.Id).ToHashSet();
        Check(SlidesAppCommands.OnRibbon.All(ribbon.Contains), "the app's own commands are on the ribbon: " + string.Join(", ", SlidesAppCommands.OnRibbon.Where(c => !ribbon.Contains(c))));
        SlidesProbe.Go(v.Content!, 1);
        Check(await Until(static () => _w.Status.SlotTexts is ["Slide 2 of 3", ..]), "status bar: " + string.Join("|", _w.Status.SlotTexts));
        SettingsService.I.Get<AppearanceSettings>().Language = "pl";
        Check(await Until(static () => _w.Status.SlotTexts is ["Slajd 2 z 3", ..]), "in Polish, at the same slide: " + string.Join("|", _w.Status.SlotTexts));
        SettingsService.I.Get<AppearanceSettings>().Language = "en";
        await Idle(100);
        v.Content!.Zoom = 2;
        Check(v.StatusZoom == "200%", "zoom " + v.StatusZoom);
        v.StatusZoomClicked();
        Check(v.Content.Zoom < 1.9, "a click on it fits the slide to the window: " + v.StatusZoom);
        var file = _w.TopMenu.Items.OfType<MenuItem>().First();
        file.RaiseEvent(new RoutedEventArgs(MenuItem.SubmenuOpenedEvent, file));
        Check(file.Items.OfType<MenuItem>().Count(static i => i.Visibility == Visibility.Visible && i.Header as string is "File info and metadata" or "Print…" or "Export to PDF…" or "Save slides as pictures…") == 4, "File menu of a presentation");
    }

    /// <summary>
    /// Every button of the ribbon that can be pressed, with nothing, an object, a caret and a whole slide selected: none ends in an error, and
    /// what has no operation in the editor yet cannot be pressed at all.
    /// </summary>
    private static async Task EveryCommand()
    {
        SlidesFixtures.Write(F("all.pptx"));
        var v = await Open(F("all.pptx"));
        var view = ((SlidesContent)v.Content!).View;
        var editor = view.Editor;
        var errors = new List<string>();
        var now = "";
        view.OperationFailed += ex => errors.Add($"{now}: {ex.GetType().Name}: {ex.Message} {ex.StackTrace?.Split('\n').FirstOrDefault()?.Trim()}");
        // what leaves the slides: windows, dialogs, files
        string[] others = ["slides.show.", "slides.print", "slides.export", "slides.object.save", "slides.master.close"];
        var commands = BetterNotepad.Office.Wpf.Ribbon.SlidesRibbon.Definition.Commands().Where(c => !others.Any(o => c.Id.StartsWith(o, StringComparison.Ordinal))).ToList();
        var ran = new HashSet<string>();
        BetterNotepad.Office.Wpf.Ribbon.IRibbonCommands run = view.Commands;
        foreach (var state in new[] { "nothing", "object", "caret", "slide" })
            foreach (var c in commands)
            {
                editor.SelectPage(editor.Presentation.Slides[0].Part);
                var title = editor.Page!.FindPlaceholder("title")?.Id;
                if (state == "object" && title is { } id) editor.SelectShapes(id);
                if (state == "caret" && title is { } text) editor.Select(new BetterNotepad.Slides.Editing.TextPosition(new BetterNotepad.Slides.Editing.TextRef(editor.Selection.Page, text), 0, 3));
                view.FocusPanelForTest(state == "slide");
                now = c.Id + " with " + state;
                if (!run.State(c.Id).Enabled) continue;
                ran.Add(c.Id);
                object? value = c.Value switch { "double" => 14.0, "bool" => true, "RibbonColor" => new BetterNotepad.Office.Wpf.Ribbon.RibbonColor(new BetterNotepad.Office.Drawing.Rgba(0xFF336699)), "" => null, _ => run.Choices(c.Id).FirstOrDefault()?.Value };
                if (c.Value.Length > 0 && value is null) continue;
                run.Execute(c.Id, value);
                OfficeProbe.ClosePopups(v.Content!);
                for (var i = 0; i < 20 && editor.CanUndo; i++) editor.Undo();
                view.Mode = BetterNotepad.Slides.Wpf.View.SlidesViewMode.Normal;
            }
        await Idle(200);
        view.FocusPanelForTest(false);
        Log.Info($"selftest: slides: {ran.Count} of {commands.Count} commands ran");
        var dead = OfficeProbe.DeadButtons(v.Content!).ToHashSet();
        Log.Info("selftest: slides: connected, but off with a text, an object and a slide: " + string.Join(", ", commands.Select(static c => c.Id).Where(id => !ran.Contains(id) && !dead.Contains(id)).Distinct()));
        Check(errors.Count == 0, "commands that end in an error: " + string.Join(" || ", errors.Distinct().Take(12)));
        Check(!v.Document.IsDirty, "all of it was undone");

        // without a button: a key for something that is not there yet, an address typed, a click into empty notes
        foreach (var id in new[] { "slides.copy", "slides.link", "slides.comment.new", "slides.find" })
            Check(run.State(id).Enabled == false || !BetterNotepad.Slides.Wpf.View.PendingCommands.Has(id), id + " is off until the editor can do it");
        editor.Select(new BetterNotepad.Slides.Editing.TextPosition(new BetterNotepad.Slides.Editing.TextRef(editor.Selection.Page, editor.Page!.FindPlaceholder("title")!.Id), 0, 0));
        view.Type("www.example.org");
        view.Type(" ");
        Check(errors.Count == 0 && Lines((OfficeDocument)v.Document)[0].StartsWith("www.example.org ", StringComparison.Ordinal), "a typed address stays text or becomes a link: " + string.Join(" || ", errors));
        OfficeDocumentView.TestClipboard = new DataObject(DataFormats.UnicodeText, "plain");
        run.Execute("slides.paste", null);
        Check(errors.Count == 0 && Lines((OfficeDocument)v.Document)[0].StartsWith("www.example.org plain", StringComparison.Ordinal), "plain text is pasted: " + Lines((OfficeDocument)v.Document)[0] + string.Join(" || ", errors));
        OfficeDocumentView.TestClipboard = null;
    }

    /// <summary>As the user does it: text typed into a title, a shape moved with the arrows and the mouse, a slide made, moved away again; saved and opened again.</summary>
    private static async Task Interaction()
    {
        SlidesFixtures.Write(F("input.pptx"));
        OwnWindowInput.Focus(_w);
        await Idle(100);
        var v = await Open(F("input.pptx"));
        var doc = (OfficeDocument)v.Document;
        var view = ((SlidesContent)v.Content!).View;
        var editor = view.Editor;
        Check(await Until(() => v.IsKeyboardFocusWithin, 2000), "an opened presentation has the keyboard: " + Keyboard.FocusedElement?.GetType().Name);
        var title = editor.Page!.FindPlaceholder("title")!.Id;
        editor.SelectShapes(title);
        await OwnWindowInput.KeyAsync(v, 0x71); // F2: into the text
        await OwnWindowInput.KeyAsync(v, 0x23); // End
        var letters = OwnWindowInput.UseLayout(0x0415);
        await OwnWindowInput.KeyAsync(v, 'X');
        if (letters) await OwnWindowInput.KeyAsync(v, 'A', ctrl: true, alt: true);
        var typed = letters ? "Quarterly reviewxą" : "Quarterly reviewx";
        Check(await Until(() => Lines(doc)[0] == typed, 2000), "typed at the end of the title, with AltGr: " + Lines(doc)[0]);
        await OwnWindowInput.KeyAsync(v, 'B', ctrl: true);
        await OwnWindowInput.KeyAsync(v, 'Y');
        Check(await Until(() => Lines(doc)[0] == typed + "y", 2000) && editor.GetFormat().Bold == true, "Ctrl+B through the window, the next letter is bold");

        await OwnWindowInput.KeyAsync(v, 0x1B); // Esc: the object
        Check(await Until(() => editor.Selection is { Text: null, Shapes: [var id] } && id == title, 2000), "Esc selects the object");
        var before = editor.BoxOnPage(title);
        await OwnWindowInput.KeyAsync(v, 0x27);
        Check(await Until(() => editor.BoxOnPage(title).X > before.X, 2000), "an arrow key moves it");
        await OwnWindowInput.KeyAsync(v, 'D', ctrl: true);
        Check(await Until(() => editor.Page!.Shapes.Length == 3, 2000), "Ctrl+D duplicates it: " + editor.Page!.Shapes.Length);
        await OwnWindowInput.KeyAsync(v, 'M', ctrl: true);
        Check(await Until(() => editor.Presentation.Slides.Length == 4, 2000), "Ctrl+M makes a slide: " + editor.Presentation.Slides.Length);
        var lines = Lines(doc);
        Check(await _w.SaveAsync(doc), "saved");
        await CloseAll();
        v = await Open(F("input.pptx"));
        doc = (OfficeDocument)v.Document;
        view = ((SlidesContent)v.Content!).View;
        Check(Lines(doc).SequenceEqual(lines) && view.Editor.Presentation.Slides.Length == 4 && view.Editor.BoxOnPage(title).X > before.X, "all of it is there after opening again: " + string.Join(" | ", Lines(doc)));

        // copied in one presentation, pasted in another, both through the window's keys
        view.Editor.SelectShapes(title);
        await OwnWindowInput.KeyAsync(v, 'C', ctrl: true);
        SlidesFixtures.Write(F("target.pptx"));
        var target = await Open(F("target.pptx"));
        var there = ((SlidesContent)target.Content!).View.Editor;
        await Until(() => target.IsKeyboardFocusWithin, 2000);
        var shapes = there.Page!.Shapes.Length;
        await OwnWindowInput.KeyAsync(target, 'V', ctrl: true);
        Check(await Until(() => there.Page!.Shapes.Length == shapes + 1, 3000) && there.Page!.Shapes[^1] is BetterNotepad.Slides.Model.AutoShape { Text.PlainText: var pasted } && pasted == lines[0], "Ctrl+C here, Ctrl+V in another presentation: " + there.Page!.Shapes.Length);
        Check(await _w.SaveAsync(target.Document), "…and saved there");
        _w.Model.ActiveGroup.Active = v.Document;
        await Until(() => v.IsVisible && v.Content is not null);

        // the ribbon with the mouse
        await Idle(300);
        await OwnWindowInput.ClickAsync(OfficeProbe.RibbonPart(v.Content!, "slides.tab.insert")!);
        Check(await Until(() => OfficeProbe.RibbonTab(v.Content!) == "slides.tab.insert", 2000), "a click chooses a tab of the ribbon");
        v.Document.IsLocked = true;
        Check(!v.CanRun(OfficeCommandIds.NewSlide), "a locked presentation cannot be changed");
        v.Document.IsLocked = false;
        Check(await Until(() => v.CanRun(OfficeCommandIds.NewSlide)), "unlocked: it can");
    }

    private static async Task ViewsAndTray()
    {
        SlidesFixtures.Write(F("views.pptx"), [.. Enumerable.Range(1, 40).Select(static i => ($"Slide {i}", $"Text {i}"))]);
        var v = await Open(F("views.pptx"));
        var doc = (OfficeDocument)v.Document;
        _w.Split(Orientation.Horizontal);
        Check(await Until(() => _w.ActiveView is OfficeDocumentView { Content: not null } b && b != v), "split: a second view");
        var second = (OfficeDocumentView)_w.ActiveView!;
        SlidesProbe.Go(second.Content!, 7);
        second.Content!.Zoom = 2;
        Check(await Until(() => second.Content!.Status is SlidesStatus { Slide: 8 }) && Math.Abs(v.Content!.Zoom - 2) > 0.1, "each view has its own zoom");
        Append(doc, "seen in both");
        second.Content!.Run(OfficeCommandIds.Undo);
        Check(!doc.IsDirty && !v.Content!.CanRun(OfficeCommandIds.Undo), "undo from one view counts for both");
        _w.Unsplit();
        await Idle(100);

        _w.PinOnTop(_w.Model.Groups.First(g => g.Tabs.Contains(doc)), doc);
        var model = Workspace.I.Windows.FirstOrDefault(m => m.Pinned && m.AllDocuments.Contains(doc));
        Check(model is not null, "pinned in a window of its own");
        if (model is not null && App.Current.WindowFor(model) is { } pin)
        {
            Check(await Until(() => pin.ActiveView is OfficeDocumentView { Content: { } small } && OfficeProbe.Options(small) is { Compact: true, ReadOnly: true }), "pinned: slides alone, read-only");
            pin.Toasts.Children.Clear();
            pin.UnpinFromTop();
            await Idle(200);
        }

        await CloseAll();
        v = await Open(F("views.pptx"));
        doc = (OfficeDocument)v.Document;
        SlidesProbe.Go(v.Content!, 12);
        await doc.Session!.FullyLoaded;
        SlidesFixtures.Write(F("edited.pptx"));
        var edited = (OfficeDocument)(await Open(F("edited.pptx"))).Document;
        Append(edited, "unsaved");
        _w.HideToTray();
        Check(doc.State == OfficeState.NotLoaded && doc.Session is null, $"tray: a presentation without changes is let go of ({doc.State})");
        Check(edited.State == OfficeState.Ready && Lines(edited).Contains("unsaved"), "tray: an unsaved one stays");
        await Idle(300);
        _w.BringToFront();
        _w.Model.ActiveGroup.Active = doc;
        Check(await Until(static () => _w.ActiveView is OfficeDocumentView { Content.Status: SlidesStatus { Slide: 13 } }), "shown again: back at its slide");

        // hidden behind another tab for some minutes
        _w.Model.ActiveGroup.Active = edited;
        await Idle(100);
        await doc.Session!.FullyLoaded;
        Check(doc.TryRelease() && doc.State == OfficeState.NotLoaded, "a hidden tab lets go of its presentation");
        _w.Model.ActiveGroup.Active = doc;
        Check(await Until(() => doc.State == OfficeState.Ready) && Lines(doc).Count == 80, "…and reads it again");

        // the app goes to the tray during a show: the audience sees no difference
        ShowHost.TestScreens = ShowHost.OneScreen;
        v = (OfficeDocumentView)_w.ActiveView!;
        await Until(() => v.Content is not null);
        v.Run(OfficeCommandIds.ShowFromHere);
        await Until(() => v.IsPresenting);
        _w.HideToTray();
        await Idle(200);
        Check(v.IsPresenting && doc.State == OfficeState.Ready, "tray during a show: it goes on");
        _w.BringToFront();
        ((SlidesContent)v.Content!).Show?.End();
        await Idle(100);
    }

    private static async Task SlideShow()
    {
        var s = SettingsService.I.Get<SlidesSettings>();
        Check(Monitors.All() is { Count: > 0 } real && real.All(static m => m.Pixels.Width > 0 && m.Pixels.Height > 0 && m.Scale >= 1 && m.Id.Length > 0) && real.Count(static m => m.IsPrimary) == 1, "Windows names its monitors");
        Check(Monitors.OnHiddenDesktop, "the test runs on a desktop of its own");
        SlidesFixtures.Write(F("talk.pptx"));
        var v = await Open(F("talk.pptx"));
        var content = (SlidesContent)v.Content!;
        try
        {
            ShowHost.TestScreens = ShowHost.OneScreen;
            Check(!v.CanRun(OfficeCommandIds.ShowScreen), "one monitor: nothing to choose");
            // F5 as the keyboard sends it, from the second slide on with Shift
            OwnWindowInput.Focus(_w);
            v.FocusContent();
            SlidesProbe.Go(content, 1);
            await Idle(100);
            await OwnWindowInput.KeyAsync(v, 0x74, shift: true);
            Check(await Until(() => content.Show is { Runs: true, Index: 1 }), "Shift+F5 begins with the slide in front: " + content.Show?.Index);
            content.Show?.Press(Key.Escape);
            await Until(() => !v.IsPresenting);
            OwnWindowInput.Focus(_w); // (a test never activates its window)
            Check(await Until(() => v.ContentHasFocus, 3000), "Esc: over, the keyboard is back at the slide: " + Keyboard.FocusedElement?.GetType().Name);
            await OwnWindowInput.KeyAsync(v, 0x74);
            Check(await Until(() => content.Windows.Windows.Count == 1) && content.Show?.Index == 0 && content.Windows.IsAwake && !_w.DialogLayer.IsOpen, "one monitor: the show without a question, the screen stays on");
            if (content.Windows.Windows is not [var stage]) return;
            Check(await Until(() => stage is { IsVisible: true, ActualWidth: > 0 }) && stage is { WindowStyle: WindowStyle.None, Topmost: true }, "it covers the monitor");
            Check(!v.CanRun(OfficeCommandIds.ShowFromStart), "no second show at the same time");
            content.Show!.Press(Key.Right);
            content.Show.Press(Key.Escape);
            Check(await Until(() => !v.IsPresenting) && content.Windows is { Windows.Count: 0, IsAwake: false } && content.Status is SlidesStatus { Slide: 2 }, "Esc: over, everything given back, the view at the slide shown last: " + content.Status);

            ShowHost.TestScreens = ShowHost.TwoScreens;
            v.Run(OfficeCommandIds.ShowFromStart);
            Check(await Until(static () => DialogTexts().Contains(Loc.T("office.show.screenTitle"))), "two monitors: asks which one the audience sees");
            Check(await Press(Loc.T("common.cancel")) && await Until(() => !v.IsPresenting) && s.AudienceScreen.Length == 0, "cancelled: no show, nothing remembered");
            await Idle(300);
            v.Run(OfficeCommandIds.ShowFromStart);
            Check(await Until(static () => Descendants<RadioButton>(_w.DialogLayer).FirstOrDefault(static r => r.IsChecked == true)?.Uid == "show.screen.test-2"), "the projector is suggested, not the monitor with the app");
            Check(await Press(Loc.T("office.show.go")) && await Until(() => content.Windows.Windows.Count == 2), "audience and presenter view");
            Check(s is { AudienceScreen: "test-2", AudienceScreenName: "Projector" }, $"remembered: {s.AudienceScreenName}");
            Check(content.Windows.Windows.Count == 2 && ((ShowScreen)content.Windows.Windows[1].Tag).Id == "test-2" && ((ShowScreen)content.Windows.Windows[0].Tag).Id == "test-1", "each on its monitor");
            content.Show!.Press(Key.X);
            Check(((ShowScreen)content.Windows.Windows[1].Tag).Id == "test-1" && s.AudienceScreen == "test-1", "one key swaps them, for the next time too");
            ShowHost.TestScreens = ShowHost.OneScreen;
            content.Windows.RaiseScreensChanged();
            Check(v.IsPresenting, "a monitor unplugged: the show goes on");
            content.Windows.Windows[0].Close();
            Check(await Until(() => !v.IsPresenting) && content.Windows.Windows.Count == 0, "one window closed: both are");

            // the ribbon's choice of the screen
            ShowHost.TestScreens = ShowHost.TwoScreens;
            OfficeProbe.Execute(content, "slides.show.screen", "");
            Check(s.AudienceScreen.Length == 0, "the ribbon can forget the choice");
            OfficeProbe.Execute(content, "slides.show.screen", "test-2");
            Check(s is { AudienceScreen: "test-2", AudienceScreenName: "Projector" }, "…and make it: " + s.AudienceScreenName);

            await Idle(300);
            v.Run(OfficeCommandIds.ShowFromStart);
            Check(await Until(() => content.Windows.Windows.Count == 2) && !_w.DialogLayer.IsOpen, "the next show does not ask");
            var closing = _w.CloseTabAsync(_w.Model.ActiveGroup, v.Document);
            Check(await closing && content.Windows is { Windows.Count: 0, IsAwake: false }, "closing the tab ends its show");
        }
        finally
        {
            ShowHost.TestScreens = ShowHost.OneScreen;
            (s.AudienceScreen, s.AudienceScreenName, s.PresenterView) = ("", "", true);
        }
    }

    /// <summary>A second of silence.</summary>
    private static byte[] Silence()
    {
        using var ms = new MemoryStream();
        using (var w = new BinaryWriter(ms, System.Text.Encoding.ASCII, leaveOpen: true))
        {
            w.Write("RIFF"u8);
            w.Write(36 + 16000);
            w.Write("WAVEfmt "u8);
            w.Write(16);
            w.Write((short)1);
            w.Write((short)1);
            w.Write(8000);
            w.Write(16000);
            w.Write((short)2);
            w.Write((short)16);
            w.Write("data"u8);
            w.Write(16000);
            w.Write(new byte[16000]);
        }
        return ms.ToArray();
    }

    /// <summary>A sound plays from a file that is gone after the show; what will not play is said before; links lead where they may and nowhere else.</summary>
    private static async Task FilmsAndLinks()
    {
        ShowHost.TestScreens = ShowHost.OneScreen;
        SlidesFixtures.Write(F("films.pptx"));
        SlidesFixtures.Write(F("other.pptx"));
        File.WriteAllText(F("run.bat"), "exit");
        var v = await Open(F("films.pptx"));
        var content = (SlidesContent)v.Content!;
        var editor = content.View.Editor;
        var bitmap = BitmapSource.Create(8, 8, 96, 96, System.Windows.Media.PixelFormats.Bgr24, null, new byte[8 * 24], 24);
        var png = new PngBitmapEncoder { Frames = { BitmapFrame.Create(bitmap) } };
        using var poster = new MemoryStream();
        png.Save(poster);
        editor.AddMedia(new BetterNotepad.Slides.Editing.MediaData(Silence(), ".wav", false, new BetterNotepad.Slides.Editing.ImageData(poster.ToArray(), ".png")) { PlaysAtOnce = true });
        v.Run(OfficeCommandIds.ShowFromStart);
        Check(await Until(() => v.IsPresenting) && !_w.DialogLayer.IsOpen, "a sound in the file: nothing to warn about");
        Check(await Until(static () => Directory.Exists(OfficeBackup.ShowDir) && Directory.GetFiles(OfficeBackup.ShowDir).Length > 0), "it lies in the app's folder while the show runs");
        Check(OfficeBackup.ShowDir.StartsWith(AppEnv.LocalDir, StringComparison.OrdinalIgnoreCase), "…inside the data folder: " + OfficeBackup.ShowDir);
        content.Show!.End();
        Check(await Until(static () => !Directory.Exists(OfficeBackup.ShowDir), 12_000), "…and is gone after it");

        // the tab closed in the middle of a show
        v.Run(OfficeCommandIds.ShowFromStart);
        await Until(static () => Directory.Exists(OfficeBackup.ShowDir) && Directory.GetFiles(OfficeBackup.ShowDir).Length > 0);
        var closing = _w.CloseTabAsync(_w.Model.ActiveGroup, v.Document);
        Check(await Press(Loc.T("close.discard")) && await closing && await Until(static () => !Directory.Exists(OfficeBackup.ShowDir), 12_000), "closed during the show: nothing stays on the disk");

        v = await Open(F("films.pptx"));
        content = (SlidesContent)v.Content!;
        content.View.Editor.AddMedia(new BetterNotepad.Slides.Editing.MediaData([1, 2, 3, 4], ".xyz", true, new BetterNotepad.Slides.Editing.ImageData(poster.ToArray(), ".png")) { Name = "film.xyz" });
        v.Run(OfficeCommandIds.ShowFromStart);
        Check(await Until(static () => DialogTexts().Contains(Loc.T("office.show.media")), 3000), "a film Windows has no player for: said before the show: " + string.Join(" | ", DialogTexts()));
        Check(await Press(Loc.T("common.cancel")) && !v.IsPresenting, "cancelled: no show");
        await Until(static () => !_w.DialogLayer.IsOpen); // a dialog that fades out still has its buttons
        v.Run(OfficeCommandIds.ShowFromStart);
        Check(await Press(Loc.T("office.show.anyway")) && await Until(() => v.IsPresenting), "“Start anyway” starts it: " + string.Join(" | ", DialogTexts()) + $"; presenting {v.IsPresenting}");
        content.Show?.End();
        await Until(() => !v.IsPresenting);
        OfficeProbe.Execute(content, "slides.show.check", null);
        Check(await Until(static () => DialogTexts().Contains(Loc.T("office.show.mediaCheck"))) && await Press(Loc.T("office.ok")), "“Check media” lists it: " + string.Join(" | ", DialogTexts()));
        await Until(static () => !_w.DialogLayer.IsOpen); // a dialog that fades out still has its buttons

        IOfficeHost host = v;
        Check(await host.FollowLinkAsync("https://example.org/x") && OfficeDocumentView.LastLink == "https://example.org/x", "a web address goes to the system");
        Check(!await host.FollowLinkAsync("run.bat") && ToastTexts().Any(static t => t.Contains("does not open this link")) && _w.ActiveDocument == v.Document, "a script goes nowhere");
        var asking = host.FollowLinkAsync(@"\\nowhere.invalid\share\a.pptx");
        Check(await Until(static () => DialogTexts().Any(static t => t.Contains("on another computer"))) && await Press(Loc.T("common.cancel")) && !await asking, "another computer: only after a question: " + string.Join(" | ", DialogTexts()));
        Check(await host.FollowLinkAsync("other.pptx") && await Until(static () => FileUtil.PathEquals(_w.ActiveDocument?.FilePath, F("other.pptx"))), "a presentation beside this one opens in a tab");
    }

    /// <summary>An SVG drawn by the browser of the app, a theme out of another presentation; both saved and there after opening again.</summary>
    private static async Task FromFiles()
    {
        SlidesFixtures.Write(F("deck.pptx"));
        await Task.Run(static () =>
        {
            File.WriteAllText(F("logo.svg"), "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"200\" height=\"100\"><rect width=\"200\" height=\"100\" fill=\"#336699\"/></svg>");
            using var p = BetterNotepad.Slides.Writing.NewPresentation.Create();
            p.SetText("ppt/theme/theme1.xml", BetterNotepad.Slides.Editing.ThemeGallery.All[2].ToXml());
            File.WriteAllBytes(F("look.potx"), p.ToBytes());
            File.WriteAllText(F("nothing.thmx"), "no theme");
        });
        try
        {
            var v = await Open(F("deck.pptx"));
            var editor = ((SlidesContent)v.Content!).View.Editor;
            var shapes = editor.Page!.Shapes.Length;
            OfficeDocumentView.PickPicturesForTest = static () => [F("logo.svg")];
            OfficeProbe.Execute(v.Content!, "slides.picture", null);
            Check(await Until(() => editor.Page!.Shapes.Length == shapes + 1, 20_000), "an SVG is drawn and put in: " + string.Join(" | ", ToastTexts()));
            OfficeDocumentView.PickThemeForTest = static () => F("nothing.thmx");
            OfficeProbe.Execute(v.Content!, "slides.theme.file", null);
            Check(await Until(static () => ToastTexts().Any(static t => t.Contains("nothing.thmx"))), "a file without a theme: said, with its name");
            OfficeDocumentView.PickThemeForTest = static () => F("look.potx");
            OfficeProbe.Execute(v.Content!, "slides.theme.file", null);
            var font = BetterNotepad.Slides.Editing.ThemeGallery.All[2].Fonts.Major;
            Check(editor.Resolver(editor.Page!).Theme.MajorLatin == font, "the theme of another file: " + editor.Resolver(editor.Page!).Theme.MajorLatin);
            Check(await _w.SaveAsync(v.Document), "saved");
            await CloseAll();
            v = await Open(F("deck.pptx"));
            editor = ((SlidesContent)v.Content!).View.Editor;
            Check(editor.Resolver(editor.Page!).Theme.MajorLatin == font && editor.Page!.Shapes.Length == shapes + 1, "both are there after opening again");
            Check(OfficeFixtures.Parts(F("deck.pptx")).Keys is var parts && parts.Any(static n => n.EndsWith(".svg", StringComparison.Ordinal)) && parts.Any(static n => n.EndsWith(".png", StringComparison.Ordinal)), "the drawing and its picture are in the file");
            Check(await Until(static () => !BetterNotepad.Html.WebViewRuntime.IsBrowserRunning, 30_000), "the browser that drew it is gone");
        }
        finally
        {
            (OfficeDocumentView.PickPicturesForTest, OfficeDocumentView.PickThemeForTest) = (null, null);
        }
    }

    private static async Task Printing()
    {
        SlidesFixtures.Write(F("print.pptx"));
        var v = await Open(F("print.pptx"));
        _w.RunCommand("office.print");
        Check(await Until(() => OfficeProbe.PrintPanel(v.Content!) is { Model.Pages.Count: 3 }), "Ctrl+P shows the pages: " + OfficeProbe.PrintPanel(v.Content!)?.Model.Pages.Count);
        if (OfficeProbe.PrintPanel(v.Content!) is not { } panel) return;
        Check(!v.CanRun(OfficeCommandIds.ShowFromStart) && !v.Content!.CanPrint, "nothing else meanwhile");
        await panel.SavePdfAsync(F("print.pdf"));
        Check(File.Exists(F("print.pdf")), "PDF from the print view");
        OfficeProbe.EndPrint(v.Content!);
        OfficeProbe.Execute(v.Content!, "slides.print", "handout3");
        Check(await Until(() => OfficeProbe.PrintPanel(v.Content!) is { Model: { IsWorking: false, Pages.Count: 1 } }), "handouts from the ribbon: three slides on one page: " + OfficeProbe.PrintPanel(v.Content!)?.Model.Pages.Count);
        OfficeProbe.EndPrint(v.Content!);
        Check(v.CanRun(OfficeCommandIds.ShowFromStart) && !v.Document.IsDirty, "back at the slides, nothing changed");
    }

    private static async Task Around()
    {
        SlidesFixtures.Write(F("info.pptx"));
        var v = await Open(F("info.pptx"));
        var appearance = SettingsService.I.Get<AppearanceSettings>();
        var before = appearance.Theme;
        foreach (var theme in new[] { "daylight", "sunset", before })
        {
            appearance.Theme = theme;
            await Idle(80);
            Check(OfficeProbe.InkOf(v.Content!) == ((System.Windows.Media.SolidColorBrush)_w.FindResource("Brush.Text")).Color, "the view follows the theme " + theme);
        }
        _w.RunCommand("office.info");
        Check(v.InfoPanel.IsOpen && await Until(() => v.InfoPanel.View?.MetadataReady == true) && Texts(v.InfoPanel).Any(static t => t.Contains("Jan Kowalski")), "file info shows the author");
        v.ToggleInfo();

        var s = SettingsService.I.Get<SlidesSettings>();
        (s.AudienceScreen, s.AudienceScreenName) = ("x", "Projector");
        _w.ShowSettings("powerpoint");
        await Idle(500);
        var page = SettingsPage.For(_w);
        Check(page?.CurrentPage == SettingsPageIds.Office && Texts(page).Any(static t => t.Contains("Remembered: Projector")), "the settings page names the remembered screen");
        if (page is not null)
        {
            page.FindById<CheckBox>("slides.smallText")!.IsChecked = false;
            page.FindById<Stepper>("slides.smallTextSize")!.Step(+1);
            page.FindById<RadioButton>("slides.size.classic")!.IsChecked = true;
            page.FindById<RadioButton>("slides.pictureWidth.1280")!.IsChecked = true;
            Check(s is { MarkSmallText: false, SmallText: 15, WideSlides: false, PictureWidth: 1280 }, "settings of presentations");
            Click(page, Loc.T("settings.slides.audienceForget"));
            await Idle(100);
            Check(s.AudienceScreen.Length == 0 && Texts(page).Contains(Loc.T("settings.slides.audienceAsk")), "“Ask again” forgets the screen");
            page.Close();
        }
        (s.MarkSmallText, s.SmallText, s.WideSlides, s.PictureWidth) = (true, 14, true, 1920);
        // the view's switches go into the settings and come back
        var options = SlidesServices.Options(OfficeProbe.Options(v.Content!)) with { Ruler = true, Guides = true, PanelWidth = 260, SmallTextSize = 12, SmartLists = false };
        SlidesServices.Keep(options);
        Check(SlidesServices.Options(OfficeProbe.Options(v.Content!)) == options, "what is switched in the view is kept: " + SlidesServices.Options(OfficeProbe.Options(v.Content!)));
        SlidesServices.Keep(new BetterNotepad.Slides.Wpf.View.SlidesViewOptions());

        var doc = v.Document;
        _w.Rename(doc, "info2.pptx");
        Check(File.Exists(F("info2.pptx")) && doc is { Title: "info2.pptx", IsDirty: false }, "renamed");
        _w.Rename(doc, "info2.zip");
        await Idle(60);
        Check(_w.ActiveView is InfoView, "another kind of name: the tab becomes what the name says");
    }

    private static async Task LettingGo()
    {
        var weak = await OpenAndClose();
        await Idle(3600);
        for (var i = 0; i < 10 && weak.Any(static r => r.IsAlive); i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            await Idle(50);
        }
        Check(weak.All(static r => !r.IsAlive), "still held after the last tab closed: " + string.Join(", ", weak.Where(static r => r.IsAlive).Select(static r => r.Target?.GetType().Name)));
        Check(!Directory.EnumerateFiles(AppEnv.BackupDir, "*.office.*").Any(), "no working copies left");

        [MethodImpl(MethodImplOptions.NoInlining)]
        static async Task<List<WeakReference>> OpenAndClose()
        {
            SlidesFixtures.Write(F("gone.pptx"));
            var v = await Open(F("gone.pptx"));
            var doc = (OfficeDocument)v.Document;
            ShowHost.TestScreens = ShowHost.OneScreen;
            v.Run(OfficeCommandIds.ShowFromStart);
            await Until(() => v.IsPresenting);
            ((SlidesContent)v.Content!).Show?.End();
            await Idle(100);
            List<WeakReference> weak = [new(doc.Session), new(v.Content), new(v), new(doc), .. SlidesProbe.Parts(v.Content!, doc.Session!).Select(static p => p.Item2)];
            await _w.CloseTabAsync(_w.Model.ActiveGroup, doc);
            _w.NewTab();
            return weak;
        }
    }

    /// <summary>
    /// Every presentation of a folder: written back unchanged it is the same byte for byte; edited it is saved, opened again and the same but
    /// for the added line; an unsaved edit comes back after a restart; hidden and in the tray it lets go and returns.
    /// </summary>
    private static async Task Corpus()
    {
        if (Environment.GetEnvironmentVariable("BETTERNOTEPAD_SLIDES_CORPUS") is not { Length: > 0 } root) return;
        foreach (var from in Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories).Where(static f => FileTypes.KindFor(f) == DocumentKind.Slides && !Path.GetFileName(f).StartsWith('~')).Order())
        {
            var path = F("corpus-" + Path.GetFileName(from));
            File.Copy(from, path, overwrite: true);
            File.SetAttributes(path, FileAttributes.Normal);
            _w.OpenFile(path, itself: true);
            await Until(static () => _w.ActiveDocument is OfficeDocument { State: not (OfficeState.Loading or OfficeState.NotLoaded) }, 30_000);
            var doc = (OfficeDocument)_w.ActiveDocument!;
            Log.Info($"selftest: slides: corpus {Path.GetFileName(path)}: {doc.State} {doc.Error}, {Lines(doc).Count} lines");
            if (doc.State == OfficeState.NeedsPassword)
            {
                await CloseAll();
                continue;
            }
            Check(doc.State == OfficeState.Ready, $"corpus: {Path.GetFileName(path)} does not open: {doc.Error}");
            if (doc.State != OfficeState.Ready) continue;
            if (!doc.MustSaveAs)
            {
                var foreign = doc.Type.IsForeign(); // written anew
                var before = foreign ? [] : OfficeFixtures.Parts(path);
                KeepUnsaved(doc);
                Check(await SaveAndAccept(doc, path), "corpus: save " + path);
                var after = foreign ? before : OfficeFixtures.Parts(path);
                Check(before.Count == after.Count && before.All(p => after.TryGetValue(p.Key, out var b) && b.AsSpan().SequenceEqual(p.Value)), "corpus: parts changed by an unchanged save: " + path);
            }
            // dates, footers and numbers stay what they are, also out of an old file: as plain boxes they would count as text too small to read
            var plain = ((SlidesSession)doc.Session!).Editor.Presentation.Slides.SelectMany(static x => x.Shapes).OfType<BetterNotepad.Slides.Model.AutoShape>()
                .Where(static x => (x.Name.StartsWith("Date Placeholder", StringComparison.Ordinal) || x.Name.StartsWith("Footer Placeholder", StringComparison.Ordinal) || x.Name.StartsWith("Slide Number Placeholder", StringComparison.Ordinal)) && x.Placeholder is not { IsFooter: true }).ToList();
            // (files named "plain-", and "old-plain-" when brought back to .pptx, are without what newer versions add: nothing in them tells a footer from a box)
            Check(plain.Count == 0 || doc.Type.IsOpenDocument() /* no footers there, only boxes named like them */ || Path.GetFileName(from) is { } name && (name.StartsWith("plain-", StringComparison.Ordinal) || name.StartsWith("old-plain-", StringComparison.Ordinal)), $"corpus: {Path.GetFileName(path)}: footers that are ordinary boxes: {plain.Count}");

            // an unsaved edit after a restart
            var lines = Lines(doc);
            Append(doc, "Kept over a restart");
            await Backup(doc);
            var again = (OfficeDocument)SessionService.RestoreDocument(SessionService.I.Capture().Documents.First(d => d.Id == doc.Id))!;
            await again.LoadAsync();
            Check(again is { IsDirty: true, State: OfficeState.Ready } && Lines(again).Count == lines.Count + 1 && Lines(again).Contains("Kept over a restart"), $"corpus: {Path.GetFileName(path)}: after a restart {again.State} {again.Error}");
            RunEdit("edit.undo");
            if (!doc.MustSaveAs) Check(!doc.IsDirty && Lines(doc).SequenceEqual(lines), $"corpus: {Path.GetFileName(path)}: undo");
            await EditInTab(path);
            _w.OpenFile(path, itself: true);
            await Until(static () => _w.ActiveView is OfficeDocumentView { Content: not null }, 15_000);
            var shown = (OfficeDocument)_w.ActiveDocument!;
            if (shown.Session is { } session)
            {
                await session.FullyLoaded;
                _w.HideToTray();
                Check(shown.State == OfficeState.NotLoaded || shown.MustSaveAs, $"corpus: {Path.GetFileName(path)}: kept in the tray");
                _w.BringToFront();
                Check(await Until(() => shown.State == OfficeState.Ready, 15_000) && Lines(shown).SequenceEqual(lines), $"corpus: {Path.GetFileName(path)}: back from the tray");
            }
            await CloseAll();
        }
    }
}
#endif
