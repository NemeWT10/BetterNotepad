#if DEBUG
using System.IO;
using System.Runtime.CompilerServices;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using BetterNotepad.Core;
using BetterNotepad.Core.Commands;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;
using BetterNotepad.Documents.Session;
using BetterNotepad.Modules.Info;
using BetterNotepad.Modules.Pdf;
using BetterNotepad.UI;
using BetterNotepad.UI.Controls;
using BetterNotepad.UI.Windows;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// Debug self-test of the Word and Excel tabs; presentations have their own (<see cref="Slides.SlidesSelfTest"/>) with the same tools (part of SelfTest, hidden desktop, no real clipboard, file dialog, UAC prompt or
/// other program): the Office assemblies load with the first such tab only; open, edit, working copy, restart, save (parts
/// nobody touched stay byte for byte), save as in every format, CSV, old .xls, a file held by another program, read-only,
/// missing rights, changes on disk, passwords, files that cannot be shown, new documents, shortcuts, menus, status bar, split,
/// pinned on top, tray, lock, settings, and that nothing is kept after the last tab closed.
/// With BETTERNOTEPAD_OFFICE_CORPUS=&lt;folder&gt; every Word and Excel file under it is opened and written back as well.
/// </summary>
internal static class OfficeSelfTest
{
    private static List<string> _failures = [];
    internal static MainWindow _w = null!;
    private static string _dir = "";
    private static string _part = "office";

    internal static void Check(bool ok, string what, [CallerLineNumber] int line = 0)
    {
        if (!ok) _failures.Add($"{_part}:{line}: {what}");
    }

    internal static string F(string name) => Path.Combine(_dir, name);

    /// <summary>The app's Word / Excel assemblies loaded so far.</summary>
    internal static List<string> LoadedAssemblies() => [.. AppDomain.CurrentDomain.GetAssemblies().Select(a => a.GetName().Name ?? "")
        .Where(n => n.StartsWith("BetterNotepad.Office", StringComparison.Ordinal) || n.StartsWith("BetterNotepad.Word", StringComparison.Ordinal) || n.StartsWith("BetterNotepad.Sheet", StringComparison.Ordinal) || n.StartsWith("BetterNotepad.Slides", StringComparison.Ordinal)).Order()];

    public static Task Run(MainWindow w, List<string> failures) => RunSteps(w, failures, "office",
        [
            ("nothing of Office is loaded before the first tab", LazyLoading), ("edit, working copy, restart, save", EditAndSave), ("text boxes", TextBoxes), ("save as", SaveAs), ("sheet and CSV", SheetAndCsv), ("old format", OldFormat),
            ("held by another program", InUse), ("read-only", ReadOnly), ("missing rights", MissingRights), ("changes on disk", ChangesOnDisk), ("password", Password), ("files that cannot be shown", CannotShow),
            ("new documents", NewDocuments), ("commands and shortcuts", Commands), ("split, pinned, tray", ViewsAndTray), ("print view and PDF", Printing),
            ("signature of comments", Signature), ("copy and paste between tabs", CopyAndPaste), ("keyboard, ribbon, drop", Interaction), ("text box on a sheet", SheetTextBox), ("pivot table", PivotTables), ("goal seek, flash fill, paste special, locks", Sheet.SheetToolsSelfTest.Run), ("documents made here", MadeHere), ("change of the theme", Themes),
            ("settings and file info", SettingsAndInfo), ("rename", Rename), ("everything goes", LettingGo),
            ("corpus", Corpus),
        ]);

    /// <summary>One step after the other, each with a time limit and a clean window before the next.</summary>
    internal static async Task RunSteps(MainWindow w, List<string> failures, string part, (string Name, Func<Task> Step)[] steps)
    {
        _failures = failures;
        _w = w;
        _part = part;
        _dir = Path.Combine(AppEnv.LocalDir, "selftest-" + part);
        if (Directory.Exists(_dir)) Directory.Delete(_dir, recursive: true);
        Directory.CreateDirectory(_dir);
        var appearance = SettingsService.I.Get<AppearanceSettings>();
        appearance.Language = "en";
        var before = w.Model.ActiveGroup.Active;
        // BETTERNOTEPAD_SELFTEST_STEP=part of a name: only these
        var only = Environment.GetEnvironmentVariable("BETTERNOTEPAD_SELFTEST_STEP");
        foreach (var (name, step) in steps)
        {
            if (only is { Length: > 0 } && !name.Contains(only, StringComparison.OrdinalIgnoreCase)) continue;
            Log.Info($"selftest: {part}: {name}");
            var run = step();
            if (await Task.WhenAny(run, Task.Delay(name is "corpus" or "pictures" ? 900_000 : 60_000)) != run) failures.Add($"{part}: timed out: {name}; dialog: {string.Join(" | ", DialogTexts())}");
            else if (run.Exception is { } ex) failures.Add($"{part}: {name}: {ex.GetBaseException()}");
            MainWindow.SaveDialogForTest = null;
            ElevatedSave.TestRunner = null;
            await CloseAll();
            if (OwnWindowInput.Holding(w) is { } holding) failures.Add($"{part}: {name}: something still holds the mouse after its tab closed: {holding}");
        }
        appearance.Language = "en";
        if (before is not null && w.Model.AllDocuments.Contains(before)) w.Model.Groups.First(g => g.Tabs.Contains(before)).Active = before;
        await Idle(50);
    }

    // ───────────── steps ─────────────

    private static async Task LazyLoading()
    {
        Check(LoadedAssemblies().Count == 0, "loaded before any Office tab (after every other part of the self test): " + string.Join(", ", LoadedAssemblies()));
        OfficeFixtures.WriteDocx(F("lazy.docx"));
        OfficeFixtures.WriteXlsx(F("lazy.xlsx"));
        // tabs of the last session that nobody has clicked: known, listed, saved again with the session — and still nothing loaded
        var group = _w.Model.ActiveGroup;
        var waiting = DocumentManager.I.Open(F("lazy.xlsx"));
        group.Add(waiting, activate: false);
        var fresh = DocumentManager.I.NewUntitled(DocumentKind.Word)!;
        group.Add(fresh, activate: false);
        await Idle(100);
        SessionService.I.Flush();
        Check(LoadedAssemblies().Count == 0, "loaded by tabs in the background: " + string.Join(", ", LoadedAssemblies()));
        var v = await Open(F("lazy.docx"));
        var loaded = LoadedAssemblies();
        Log.Info("selftest: office: loaded by the first Word tab: " + string.Join(", ", loaded));
        Check(v.Content is not null && loaded.Contains("BetterNotepad.Office") && loaded.Contains("BetterNotepad.Word"), "the Word assemblies come with the first Word tab");
        Check(!loaded.Any(n => n.StartsWith("BetterNotepad.Sheet", StringComparison.Ordinal) || n.StartsWith("BetterNotepad.Slides", StringComparison.Ordinal) || n.Contains("Legacy", StringComparison.Ordinal)), "a Word tab loads nothing of Excel, PowerPoint or the old formats");
        Check(((OfficeDocument)waiting).State == OfficeState.NotLoaded && ((OfficeDocument)fresh).State == OfficeState.NotLoaded, "background tabs are not read");
    }

    /// <summary>The program ends in the middle of writing in a text box: the text is in the working copy, and saving does not need the box to be left.</summary>
    private static async Task TextBoxes()
    {
        OfficeFixtures.WriteDocx(F("box.docx"));
        var v = await Open(F("box.docx"));
        var doc = (OfficeDocument)v.Document;
        OfficeProbe.WriteInNewBox(v.Content!, "written in a box");
        Check(doc.IsDirty, "writing in a text box makes the tab unsaved");
        // the note is written after the data: without it a restart would open the file itself
        Check(await Until(() => File.Exists(doc.Backup.NoteFile) && File.Exists(doc.Backup.DataFile) && OfficeFixtures.Parts(doc.Backup.DataFile)["word/document.xml"].AsSpan().IndexOf("written in a box"u8) > 0, 9000), "the text of the box is in the working copy while the caret is still in it");
        var again = (OfficeDocument)SessionService.RestoreDocument(SessionService.I.Capture().Documents.First(d => d.Id == doc.Id))!;
        await again.LoadAsync();
        Check(OfficeProbe.Boxes(again.Session!) is ["written in a box"], "after a restart: " + string.Join(" | ", OfficeProbe.Boxes(again.Session!)));
        Check(await _w.SaveAsync(doc) && !doc.IsDirty && OfficeFixtures.Parts(F("box.docx"))["word/document.xml"].AsSpan().IndexOf("written in a box"u8) > 0, "saved from inside of the box");
        v.Run(OfficeCommandIds.Undo);
        Check(doc.IsDirty, "undo goes on behind the saving");
        await _w.SaveAsync(doc);
    }

    private static async Task EditAndSave()
    {
        OfficeFixtures.WriteDocx(F("report.docx"));
        var original = File.ReadAllBytes(F("report.docx"));
        var parts = OfficeFixtures.Parts(F("report.docx"));
        var v = await Open(F("report.docx"));
        var doc = (OfficeDocument)v.Document;
        Check(doc is { Kind: DocumentKind.Word, IsDirty: false, State: OfficeState.Ready, CanSave: true, MustSaveAs: false }, $"opened: {doc.State}, dirty {doc.IsDirty}");
        Check(Lines(doc).SequenceEqual(OfficeFixtures.Letter), "the text: " + string.Join(" | ", Lines(doc)));
        Check(RecentFiles.I.Items.Count > 0 && FileUtil.PathEquals(RecentFiles.I.Items[0], F("report.docx")), "in the recent files");

        // unsaved: on the tab, in the working copy — not in the file
        Append(doc, "Added in the app: ąćę <&>");
        Check(doc.IsDirty && Chip(doc)?.Document.IsDirty == true, "an edit makes the tab unsaved");
        await Backup(doc);
        Check(File.Exists(doc.Backup.DataFile) && File.Exists(doc.Backup.NoteFile), "working copy on disk");
        Check(File.ReadAllBytes(F("report.docx")).AsSpan().SequenceEqual(original), "the file itself is untouched");
        Append(doc, "And one more");
        Check(await Until(() => OfficeFixtures.Parts(doc.Backup.DataFile)["word/document.xml"].AsSpan().IndexOf("And one more"u8) > 0, 9000), "the working copy follows by itself a moment after an edit");

        // the same entry of the session gives the same unsaved document back
        v.Content!.Zoom = 1.3;
        _w.CaptureViewState();
        var entry = SessionService.I.Capture().Documents.First(d => d.Id == doc.Id);
        Check(entry.State is not null && FileUtil.PathEquals(entry.Path, doc.FilePath), "in the session with its view state");
        var again = (OfficeDocument)SessionService.RestoreDocument(entry)!;
        Check(again is { IsDirty: true, State: OfficeState.NotLoaded } && again.SessionState == entry.State, $"after a restart: unsaved, not read yet: dirty {again.IsDirty}, {again.State}, “{again.SessionState}” / “{entry.State}”");
        await again.LoadAsync();
        Check(again.State == OfficeState.Ready && Lines(again).SequenceEqual(Lines(doc)), $"after a restart: both edits are back: {again.State} {again.Error}: {string.Join(" | ", Lines(again))}");
        Check(!again.DiskDiffers(out _), "after a restart: the file is known unchanged");
        // (not disposed: it shares id and working copy with the open tab)
        await Interrupted(doc);

        // save: only the edited part is new
        Check(await _w.SaveAsync(doc), "save");
        Check(!doc.IsDirty && !File.Exists(doc.Backup.DataFile) && !File.Exists(doc.Backup.NoteFile), "saved: clean, working copy gone");
        var now = OfficeFixtures.Parts(F("report.docx"));
        Check(now.Keys.Order().SequenceEqual(parts.Keys.Order()), "the same parts: " + string.Join(", ", now.Keys));
        foreach (var (name, data) in parts)
            Check(name is "word/document.xml" or "docProps/core.xml" ? !data.AsSpan().SequenceEqual(now[name]) : data.AsSpan().SequenceEqual(now[name]), "part " + name + ": only the text and the date of the last change are new");
        Check(Encoding(F("report.docx"), "docProps/core.xml") is var about && about.Contains("Jan Kowalski") && about.Contains("dcterms:modified"), "author kept, date of the change written: " + about);
        Check(Directory.GetFiles(_dir, ".*", SearchOption.TopDirectoryOnly).Length == 0, "no temporary files left");
        Check(!doc.DiskDiffers(out _), "our own save is no change on disk");
        await Idle(600); // the folder watcher reports it a moment later
        Check(doc.External == ExternalChange.None && !doc.IsDirty, "the watcher does not mistake our save for somebody else's");

        // undo goes back behind the save
        RunEdit("edit.undo");
        Check(doc.IsDirty && Lines(doc).Count == 5, "undo after saving: unsaved again");
        RunEdit("edit.redo");
        Check(!doc.IsDirty, "redo: as saved");
        await Backup(doc);
        Check(!File.Exists(doc.Backup.DataFile), "no working copy of a document that is as saved");

        // closing an unsaved tab asks; "Don't save" leaves nothing behind
        Append(doc, "dropped");
        await Backup(doc);
        var closing = _w.CloseTabAsync(_w.Model.ActiveGroup, doc);
        Check(await Press(Loc.T("close.discard")), "closing asks");
        Check(await closing && !File.Exists(doc.Backup.DataFile) && !File.Exists(doc.Backup.NoteFile), "closed without saving: working copy gone");

        // quitting: a change of the last moment is written before the process ends
        var v2 = await Open(F("report.docx"));
        var last = (OfficeDocument)v2.Document;
        Append(last, "typed right before quitting");
        OfficeModule.FlushBackups();
        Check(OfficeFixtures.Parts(last.Backup.DataFile)["word/document.xml"].AsSpan().IndexOf("typed right before quitting"u8) > 0, "quitting writes the working copy at once");
        // a leftover of a crash goes, a working copy in use stays
        var orphan = Path.Combine(AppEnv.BackupDir, Guid.NewGuid().ToString("N") + ".office.data");
        File.WriteAllText(orphan, "x");
        OfficeBackup.DeleteOrphans();
        Check(!File.Exists(orphan) && File.Exists(last.Backup.DataFile), "orphans go, the rest stays");

        // an unreadable working copy: said so, and the file itself can still be opened
        var id = Guid.NewGuid();
        var broken = new OfficeBackup(id);
        broken.Write(broken.Epoch, new OfficeNote(F("report.docx"), OfficeFileType.Docx, false, 1, DateTime.UtcNow, null), s => s.Write("rubbish"u8));
        var damaged = (OfficeDocument)DocumentManager.I.CreateFor(F("report.docx"), id);
        DocumentManager.I.Add(damaged);
        _w.Model.ActiveGroup.Add(damaged);
        Check(await Until(() => damaged.State == OfficeState.Failed), $"an unreadable working copy: {damaged.State}");
        await damaged.ReloadAsync();
        Check(damaged is { State: OfficeState.Ready, IsDirty: false } && Lines(damaged).Count == 6, "…and then the file from disk");
    }

    private static async Task SaveAs()
    {
        OfficeFixtures.WriteDocx(F("plan.docx"));
        var doc = (OfficeDocument)(await Open(F("plan.docx"))).Document;
        var (name, filter, index) = doc.SaveAsDialog();
        Check(name == "plan.docx" && index == 1 && filter.StartsWith("Word document (*.docx)|*.docx|", StringComparison.Ordinal) && filter.Contains("*.dotx") && !filter.Contains("docm"), $"the dialog's filter: {filter}");
        Append(doc, "copy");
        Answer(F("copy"), 1);
        Check(await _w.SaveAsync(doc, saveAs: true) && FileUtil.PathEquals(doc.FilePath, F("copy.docx")) && !doc.IsDirty && File.Exists(F("copy.docx")), "save as adds the extension and moves the tab: " + doc.FilePath);
        Check(!Encoding(F("plan.docx"), "word/document.xml").Contains("copy"), "the first file stays as it was");
        Answer(F("template.dotx"), 2);
        Check(await _w.SaveAsync(doc, saveAs: true) && Encoding(F("template.dotx"), "[Content_Types].xml").Contains("template.main+xml"), "saved as a template");
        Append(doc, "in the template");
        Check(await _w.SaveAsync(doc) && Encoding(F("template.dotx"), "[Content_Types].xml").Contains("template.main+xml") && Encoding(F("template.dotx"), "word/document.xml").Contains("in the template"), "Ctrl+S keeps a template a template");
        MainWindow.SaveDialogForTest = (_, _) => null;
        Check(!await _w.SaveAsync(doc, saveAs: true) && FileUtil.PathEquals(doc.FilePath, F("template.dotx")), "a cancelled dialog changes nothing");

        // a file whose extension the app adds is asked about once more before it is replaced
        File.WriteAllText(F("taken.doc.docx"), "x");
        OfficeFixtures.WriteDocx(F("taken.docx"));
        Append(doc, "x");
        Answer(F("taken.doc"), 2);
        var saving = _w.SaveAsync(doc, saveAs: true);
        Check(await Press(Loc.T("common.cancel")) && !await saving, "replacing a file the dialog did not ask about is asked here");

        // macros: kept in a .docm, gone in a .docx
        OfficeFixtures.WriteDocm(F("macros.docm"));
        var macros = (OfficeDocument)(await Open(F("macros.docm"))).Document;
        Append(macros, "more");
        Check(await _w.SaveAsync(macros) && OfficeFixtures.Parts(F("macros.docm")) is { } kept && kept.ContainsKey("word/vbaProject.bin") && Encoding(F("macros.docm"), "[Content_Types].xml").Contains("macroEnabled.main+xml"), "a .docm keeps its macros");
        Answer(F("clean.docx"), 2);
        Check(await _w.SaveAsync(macros, saveAs: true), "macro document as .docx");
        var clean = OfficeFixtures.Parts(F("clean.docx"));
        Check(!clean.Keys.Any(k => k.Contains("vba", StringComparison.OrdinalIgnoreCase)) && !Encoding(F("clean.docx"), "[Content_Types].xml").Contains("macroEnabled") && !Encoding(F("clean.docx"), "word/_rels/document.xml.rels").Contains("vba"), "…without a trace of them: " + string.Join(", ", clean.Keys));
    }

    private static async Task SheetAndCsv()
    {
        OfficeFixtures.WriteXlsx(F("budget.xlsx"));
        var v = await Open(F("budget.xlsx"));
        var doc = (OfficeDocument)v.Document;
        Check(doc is { Kind: DocumentKind.Sheet, IsDirty: false } && Lines(doc)[0] == "Name; what\tPieces\tPrice" && Lines(doc).Count == 13, "rows: " + Lines(doc)[0]);
        Append(doc, "Total\t100");
        Answer(F("budget.csv"), doc.SaveAsDialog().Filter.Split('|').Where((_, i) => i % 2 == 1).ToList().IndexOf("*.csv") + 1);
        Check(!await _w.SaveAsync(doc, saveAs: true), "CSV is an export, the workbook is not saved by it");
        var csv = File.ReadAllText(F("budget.csv"));
        Check(csv.StartsWith("Name; what,Pieces,Price\r\n", StringComparison.Ordinal) && csv.Contains("Total,100"), "CSV content: " + csv.Split('\n')[0]);
        Check(doc.IsDirty && FileUtil.PathEquals(doc.FilePath, F("budget.xlsx")), "…and still the same unsaved tab");
        SettingsService.I.Get<AppearanceSettings>().Language = "pl";
        await _w.SaveAsync(doc, saveAs: true);
        Check(File.ReadAllText(F("budget.csv")).StartsWith("\"Name; what\";Pieces;Price", StringComparison.Ordinal), "CSV for a Polish Excel: semicolons");
        SettingsService.I.Get<AppearanceSettings>().Language = "en";
        Check(await _w.SaveAsync(doc) && Encoding(F("budget.xlsx"), "xl/worksheets/sheet1.xml").Contains("<row r=\"14\">"), "saved as xlsx");
    }

    private static async Task OldFormat()
    {
        OfficeFixtures.WriteOldXls(F("old.xls"));
        var bytes = File.ReadAllBytes(F("old.xls"));
        var doc = (OfficeDocument)(await Open(F("old.xls"))).Document;
        Check(doc is { State: OfficeState.Ready, IsDirty: false, MustSaveAs: true }, $"an old .xls opens: {doc.State} {doc.Error}");
        Check(Lines(doc).Count > 0 && Lines(doc)[0].Contains("Zażółć"), "its text: " + Lines(doc).FirstOrDefault());
        Append(doc, "new row");
        await Backup(doc);
        var entry = SessionService.I.Capture().Documents.First(d => d.Id == doc.Id);
        var again = (OfficeDocument)SessionService.RestoreDocument(entry)!;
        await again.LoadAsync();
        Check(again is { IsDirty: true, MustSaveAs: true, State: OfficeState.Ready } && Lines(again).Contains("new row"), $"after a restart: unsaved, still asks for a new name ({again.State} {again.Error}, dirty {again.IsDirty}, {again.MustSaveAs}: {string.Join(" / ", Lines(again))})");
        await Interrupted(doc);
        string? suggested = null;
        MainWindow.SaveDialogForTest = (n, _) =>
        {
            suggested = n;
            return (F("old.xlsx"), 1);
        };
        Check(await _w.SaveAsync(doc) && suggested == "old.xlsx", "Ctrl+S asks for a new name: " + suggested);
        Check(File.ReadAllBytes(F("old.xls")).AsSpan().SequenceEqual(bytes), "the old file is not touched");
        Check(FileUtil.PathEquals(doc.FilePath, F("old.xlsx")) && doc is { MustSaveAs: false, IsDirty: false }, "the tab is the new file now");
        MainWindow.SaveDialogForTest = null;
        Append(doc, "again");
        Check(await _w.SaveAsync(doc), "…and Ctrl+S just saves it");
    }

    private static async Task InUse()
    {
        OfficeFixtures.WriteDocx(F("shared-report.docx"));
        // Word: denies writing to others and leaves its "~$" file next to the document
        var held = new FileStream(F("shared-report.docx"), FileMode.Open, FileAccess.ReadWrite, FileShare.Read);
        File.WriteAllText(F("~$ared-report.docx"), "owner");
        try
        {
            var doc = (OfficeDocument)(await Open(F("shared-report.docx"))).Document;
            Check(doc is { State: OfficeState.Ready, HeldBy: "Word" }, $"a document open in Word opens here too: {doc.State}, held by {doc.HeldBy}");
            Check(ToastTexts().Any(t => t.Contains("is also open in Word")), "…with a word about it: " + string.Join(" | ", ToastTexts()));
            Append(doc, "mine");
            var saving = _w.SaveAsync(doc);
            Check(await Until(() => DialogTexts().Any(t => t.Contains("while Word is using it"))), "saving explains the lock: " + string.Join(" | ", DialogTexts()));
            Answer(F("my-copy.docx"), 1);
            Check(await Press(Loc.T("save.saveAsElsewhere")) && await saving && FileUtil.PathEquals(doc.FilePath, F("my-copy.docx")), "…and offers another name");
            Check(!Directory.GetFiles(_dir).Any(f => Path.GetFileName(f).StartsWith('.')), "no temporary file left by the failed save");

            var again = (OfficeDocument)(await Open(F("shared-report.docx"))).Document;
            Append(again, "later");
            saving = _w.SaveAsync(again);
            await Until(() => _w.DialogLayer.IsOpen);
            held.Dispose();
            File.Delete(F("~$ared-report.docx"));
            Check(await Press(Loc.T("save.tryAgain")) && await saving && !again.IsDirty, "“Try again” saves once the other program is done");
        }
        finally
        {
            held.Dispose();
        }
        // held so that it cannot even be read
        OfficeFixtures.WriteDocx(F("secret-lock.docx"));
        using (new FileStream(F("secret-lock.docx"), FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            var closed = (OfficeDocument)(await Open(F("secret-lock.docx"), s => s == OfficeState.Failed)).Document;
            Check(closed is { State: OfficeState.Failed, Error: OfficeOpenError.InUse, CanSave: false }, $"cannot be read at all: {closed.State} {closed.Error}");
        }
        var retry = (OfficeDocument)_w.ActiveDocument!;
        await retry.RetryAsync();
        Check(retry.State == OfficeState.Ready, "…and opens with “Try again” later");
    }

    private static async Task ReadOnly()
    {
        OfficeFixtures.WriteDocx(F("locked.docx"));
        File.SetAttributes(F("locked.docx"), FileAttributes.ReadOnly);
        var v = await Open(F("locked.docx"));
        var doc = (OfficeDocument)v.Document;
        Check(doc.IsLocked && OfficeProbe.Options(v.Content!).ReadOnly, "a file with the read-only attribute opens locked");
        Append(doc, "x"); // (the engine's own test edit does not ask)
        Check(!await _w.SaveAsync(doc) && ToastTexts().Any(t => t == Loc.T("save.locked")), "saving a locked tab says why not");
        _w.SetLocked(doc, false);
        Check(await Press(Loc.T("lock.attrRemove")) && await Until(() => !doc.IsLocked), "unlocking offers to remove the attribute");
        Check(!OfficeProbe.Options(v.Content!).ReadOnly, "the view can be edited again");
        Check(await _w.SaveAsync(doc) && !File.GetAttributes(F("locked.docx")).HasFlag(FileAttributes.ReadOnly), "…and saves");
    }

    private static async Task MissingRights()
    {
        // a folder like Program Files: its files can be read, nothing can be written there
        var folder = F("protected");
        Directory.CreateDirectory(folder);
        var path = Path.Combine(folder, "form.docx");
        OfficeFixtures.WriteDocx(path);
        var me = WindowsIdentity.GetCurrent().User!;
        var deny = new FileSystemAccessRule(me, FileSystemRights.CreateFiles | FileSystemRights.CreateDirectories, AccessControlType.Deny);
        void Rights(bool closed)
        {
            var info = new DirectoryInfo(folder);
            var acl = info.GetAccessControl();
            if (closed) acl.AddAccessRule(deny);
            else acl.RemoveAccessRule(deny);
            info.SetAccessControl(acl);
        }
        var doc = (OfficeDocument)(await Open(path)).Document;
        Append(doc, "with rights");
        Rights(closed: true);
        try
        {
            string? target = null;
            ElevatedSave.TestRunner = (temp, to) =>
            {
                target = to;
                return ElevatedSave.Helper([ElevatedSave.Flag, temp, to]) == 0;
            };
            var saving = _w.SaveAsync(doc);
            Check(await Press(Loc.T("save.asAdmin")), "a protected folder: “Save as administrator” is offered");
            Check(await saving && target == doc.FilePath && !doc.IsDirty, $"saved through the helper: {target}");
            Append(doc, "refused");
            ElevatedSave.TestRunner = (_, _) => false; // the UAC prompt was declined
            saving = _w.SaveAsync(doc);
            Check(await Press(Loc.T("save.asAdmin")) && !await saving && doc.IsDirty, "declined: still unsaved");
        }
        finally
        {
            Rights(closed: false);
        }
        Check(OfficeFixtures.Parts(path)["word/document.xml"].AsSpan().IndexOf("with rights"u8) > 0 && Directory.GetFiles(folder).Length == 1, "the content arrived, nothing else");
        Check(!Directory.EnumerateFiles(AppEnv.CacheDir, "BetterNotepad-*.tmp").Any(), "no temporary copy left");
    }

    private static async Task ChangesOnDisk()
    {
        OfficeFixtures.WriteDocx(F("team.docx"), ["one", "two"]);
        var v = await Open(F("team.docx"));
        var doc = (OfficeDocument)v.Document;
        v.Content!.Zoom = 1.5;
        void Other(params string[] lines)
        {
            // as Word saves: a new file, the old one renamed away, the new one in its place
            OfficeFixtures.WriteDocx(F("~WRD0001.tmp"), lines);
            File.Move(F("team.docx"), F("~WRL0002.tmp"), overwrite: true);
            File.Move(F("~WRD0001.tmp"), F("team.docx"));
            File.Delete(F("~WRL0002.tmp"));
            File.SetLastWriteTimeUtc(F("team.docx"), DateTime.UtcNow.AddMinutes(++_clock));
        }
        Other("one", "two", "three");
        Check(await Until(() => Lines(doc).Count == 3), $"nothing unsaved: the new version shows by itself ({Lines(doc).Count})");
        Check(!doc.IsDirty && doc.External == ExternalChange.None && !_w.DialogLayer.IsOpen, "…without a question");
        Check(await Until(() => v.Content is { } c && Math.Abs(c.Zoom - 1.5) < 0.01), "…at the same zoom");

        Append(doc, "mine");
        Other("theirs");
        _w.CheckExternalChanges([doc]);
        Check(doc.External == ExternalChange.Modified && Lines(doc).Contains("mine"), "unsaved: noticed, nothing lost");
        if (!_w.IsActive) _w.QueueExternalPrompt(doc);
        Check(await Until(() => _w.DialogLayer.IsOpen) && Buttons().Any(b => b.Content as string == Loc.T("external.reload")) && Buttons().All(b => b.Content as string != Loc.T("external.compare")), "asks: reload / keep (no compare)");
        Check(await Press(Loc.T("external.keep")) && await Until(() => doc.External == ExternalChange.None) && doc.IsDirty, "keep mine: still unsaved");
        await AnswerLeftovers();
        await Backup(doc);
        // (on a busy computer the program's own writing may just be under way: then this one is put off)
        Check(await Until(() => File.Exists(doc.Backup.DataFile), 9000), "…with a working copy");
        Check(await _w.SaveAsync(doc) && Encoding(F("team.docx"), "word/document.xml").Contains("mine"), "saving puts mine in place of theirs");

        Append(doc, "mine again");
        Other("theirs again");
        _w.CheckExternalChanges([doc]);
        if (!_w.IsActive) _w.QueueExternalPrompt(doc);
        Check(await Press(Loc.T("external.reload")) && await Until(() => Lines(doc).SequenceEqual(["theirs again"])) && !doc.IsDirty, "reload: theirs, clean");
        await AnswerLeftovers();

        // half a file (still being written): the old content stays, then the whole one arrives
        var whole = File.ReadAllBytes(F("team.docx"));
        File.WriteAllBytes(F("team.docx"), whole[..(whole.Length / 2)]);
        _w.CheckExternalChanges([doc]);
        await Task.Delay(300);
        Check(doc.State == OfficeState.Ready && Lines(doc).Count == 1, "a half-written file does not replace what is shown");
        OfficeFixtures.WriteDocx(F("team.docx"), ["whole", "again"]);
        Check(await Until(() => Lines(doc).Count == 2 && doc.External == ExternalChange.None, 8000), $"the complete one does ({doc.External})");

        // deleted: the content stays here
        File.Delete(F("team.docx"));
        _w.CheckExternalChanges([doc]);
        Check(doc.External == ExternalChange.Deleted, "deleted: noticed");
        if (!_w.IsActive) _w.QueueExternalPrompt(doc);
        Check(await Press(Loc.T("external.keepInApp")) && await Until(() => doc.External == ExternalChange.None) && doc.IsDirty, "keep in the app");
        await AnswerLeftovers();
        Check(await Until(() => File.Exists(doc.Backup.DataFile), 9000), "…it survives a restart");
        Check(await _w.SaveAsync(doc) && File.Exists(F("team.docx")) && !doc.IsDirty, "…and is written again on save");

        // while the app was closed: gone, with unsaved changes → the tab comes back marked
        Append(doc, "later");
        await Backup(doc);
        var entry = SessionService.I.Capture().Documents.First(d => d.Id == doc.Id);
        File.Move(F("team.docx"), F("moved.docx"));
        Check(SessionService.RestoreDocument(entry) is OfficeDocument { IsDirty: true, External: ExternalChange.Deleted }, "deleted while the app was closed: kept, marked");
        File.Move(F("moved.docx"), F("team.docx"));
        await AnswerLeftovers();
    }

    internal static int _clock;

    private static async Task Password()
    {
        const string password = "zażółć 1";
        OfficeFixtures.WriteDocx(F("plain.docx"));
        var plain = File.ReadAllBytes(F("plain.docx"));
        await Task.Run(() => File.WriteAllBytes(F("secret.docx"), OfficeEngines.Converter!.Protect(plain, password)));
        _w.OpenFile(F("secret.docx"));
        Check(await Until(() => _w.ActiveView is OfficeDocumentView { Prompt: not null }), "a protected file asks for its password");
        if (_w.ActiveView is not OfficeDocumentView v) return;
        var doc = (OfficeDocument)v.Document;
        Check(DialogTexts().Any(t => t.Contains("secret.docx")), "…naming the file");
        v.Prompt!.SetPassword("wrong");
        Check(await Press(Loc.T("pdf.pw.open")) && await Until(() => v.Prompt?.ErrorShown == true), "a wrong password: said in the dialog");
        Check(await Press(Loc.T("common.cancel")) && await Until(() => v.ShowsLocked && v.Prompt is null && !_w.DialogLayer.IsOpen), "cancelled: the locked state");
        Check(doc is { State: OfficeState.NeedsPassword, IsDirty: false, CanSave: false, IsProtected: true }, $"locked: {doc.State}");
        _ = v.AskPasswordAsync();
        Check(await Until(() => v.Prompt is not null), "“Enter password” asks again");
        v.Prompt!.SetPassword(password);
        Check(await Press(Loc.T("pdf.pw.open")) && await Until(() => doc.State == OfficeState.Ready && v.Content is not null) && Lines(doc).SequenceEqual(OfficeFixtures.Letter), "the right one opens it");

        // nothing readable ever reaches the disk
        Append(doc, "secret line");
        await Backup(doc);
        Check(OfficeSniffer.IsCompound(File.ReadAllBytes(doc.Backup.DataFile)), "the working copy is encrypted too");
        Check(!File.ReadAllText(doc.Backup.NoteFile).Contains("zażółć") && !File.ReadAllText(SessionService.SessionPath).Contains("zażółć"), "the password is not written anywhere");
        Check(await _w.SaveAsync(doc) && OfficeSniffer.IsCompound(File.ReadAllBytes(F("secret.docx"))), "saving keeps the protection");
        var opened = await Task.Run(() => OfficeEngines.Converter!.Unprotect(OfficeSource.FromBytes(File.ReadAllBytes(F("secret.docx")), OfficeFileType.Docx), password).Package);
        File.WriteAllBytes(F("opened.docx"), opened);
        Check(Encoding(F("opened.docx"), "word/document.xml").Contains("secret line"), "…with the same password and the new content");

        // changed by somebody else: read again with the known password, no question
        await Task.Run(() => File.WriteAllBytes(F("secret.docx"), OfficeEngines.Converter!.Protect(plain, password)));
        File.SetLastWriteTimeUtc(F("secret.docx"), DateTime.UtcNow.AddMinutes(++_clock));
        _w.CheckExternalChanges([doc]);
        Check(await Until(() => Lines(doc).Count == OfficeFixtures.Letter.Length), "a changed protected file is read again without asking");
        await _w.CloseTabAsync(_w.Model.ActiveGroup, doc);
        var v2 = await Open(F("secret.docx"));
        Check(v2.Document is OfficeDocument { State: OfficeState.Ready } && v2.Prompt is null, "opened again in the same session: remembered in memory");

        // an unsaved protected document after a restart: asks, then the changes are there
        var doc2 = (OfficeDocument)v2.Document;
        Append(doc2, "unsaved secret");
        await doc2.WriteBackupAsync();
        var again = (OfficeDocument)SessionService.RestoreDocument(SessionService.I.Capture().Documents.First(d => d.Id == doc2.Id))!;
        OfficeDocument.ForgetPasswords();
        await again.LoadAsync();
        Check(again is { State: OfficeState.NeedsPassword, IsDirty: true }, $"after a restart: asks again ({again.State})");
        await again.UnlockAsync(password);
        Check(again.State == OfficeState.Ready && Lines(again).Contains("unsaved secret"), "…and has the unsaved changes");
        Append(doc2, "x");
    }

    private static async Task CannotShow()
    {
        OfficeFixtures.WriteDamaged(F("damaged.docx"));
        var v = await Open(F("damaged.docx"), s => s == OfficeState.Failed);
        var doc = (OfficeDocument)v.Document;
        Check(doc is { State: OfficeState.Failed, Error: OfficeOpenError.Damaged, CanSave: false } && v.FailureCard is not null, $"damaged: {doc.State} {doc.Error}");
        await Until(() => v.FailureCard?.MetadataReady == true);
        Check(Texts(v).Contains(Loc.T("office.fail.damaged")), "the Info card says why");
        Click(v, Loc.T("info.openWith"));
        Check(FileUtil.PathEquals(_w.LastOpenedElsewhere, F("damaged.docx")), "“Open in another program”");
        OfficeFixtures.WriteDocx(F("damaged.docx"));
        Click(v, Loc.T("office.fail.retry"));
        Check(await Until(() => doc.State == OfficeState.Ready && v.Content is not null), "repaired: “Try again” opens it");

        OfficeFixtures.WriteXlsx(F("table.docx"));
        File.WriteAllText(F("page.xls"), "<html><table><tr><td>1</td></tr></table></html>");
        File.WriteAllBytes(F("empty.docx"), []);
        Check((await Open(F("table.docx"), s => s == OfficeState.Failed)).Document is OfficeDocument { Error: OfficeOpenError.WrongContent }, "a workbook called .docx");
        Check((await Open(F("page.xls"), s => s == OfficeState.Failed)).Document is OfficeDocument { Error: OfficeOpenError.WrongContent }, "a web page called .xls");
        Check((await Open(F("empty.docx"))).Document is OfficeDocument { State: OfficeState.Ready, IsDirty: false }, "an empty file is a new document, as in Word");
    }

    private static async Task NewDocuments()
    {
        var settings = SettingsService.I.Get<OfficeSettings>();
        (settings.DefaultFont, settings.DefaultFontSize) = ("Georgia", 12);
        foreach (var (command, kind, title, polish, ext) in new[] { ("office.newWord", DocumentKind.Word, "new document 1.docx", "nowy dokument 1.docx", ".docx"), ("office.newSheet", DocumentKind.Sheet, "new sheet 1.xlsx", "nowy arkusz 1.xlsx", ".xlsx") })
        {
            _w.RunCommand(command);
            Check(await Until(() => _w.ActiveView is OfficeDocumentView { Content: not null } a && a.Document.Kind == kind), command + " opens a tab");
            if (_w.ActiveDocument is not OfficeDocument doc) continue;
            Check(doc.Title == title && doc is { IsUntitled: true, IsDirty: false }, $"{command}: “{doc.Title}”, dirty {doc.IsDirty}");
            SettingsService.I.Get<AppearanceSettings>().Language = "pl";
            Check(doc.Title == polish, $"in Polish: “{doc.Title}”");
            SettingsService.I.Get<AppearanceSettings>().Language = "en";
            var second = DocumentManager.I.NewUntitled(kind)!;
            Check(second.Title == title.Replace('1', '2'), "the next one: " + second.Title);
            DocumentManager.I.Close(second);

            // survives a restart, empty or not
            var empty = SessionService.I.Capture().Documents.First(d => d.Id == doc.Id);
            Check(empty.Kind == kind.ToString() && empty.Path is null, "in the session by its kind");
            Check(SessionService.RestoreDocument(empty) is OfficeDocument { IsDirty: false } blank && blank.Kind == kind && blank.Title == title, "an empty one comes back empty");
            if (kind == DocumentKind.Word) Check(await Until(() => _w.Status.SlotTexts is ["Page 1 of 1", "0 words", "English"]), "a new document knows its language: " + string.Join("|", _w.Status.SlotTexts));
            Append(doc, "first line");
            Check(doc.IsDirty, "edited: unsaved");
            await Backup(doc);
            var again = (OfficeDocument)SessionService.RestoreDocument(SessionService.I.Capture().Documents.First(d => d.Id == doc.Id))!;
            await again.LoadAsync();
            Check(again is { IsDirty: true, IsUntitled: true } && again.Title == title && Lines(again).Contains("first line"), $"an edited one comes back with its content ({kind} {again.State} {again.Error}, {again.Title}: {string.Join(" / ", Lines(again))})");

            _w.Rename(doc, "umowa");
            Check(doc.Title == "umowa" + ext, "renamed: the extension stays: " + doc.Title);
            string? suggested = null;
            MainWindow.SaveDialogForTest = (n, _) =>
            {
                suggested = n;
                return (F("umowa" + ext), 1);
            };
            Check(await _w.SaveAsync(doc) && suggested == "umowa" + ext && doc is { IsUntitled: false, IsDirty: false }, $"saving asks for a place: {suggested}");
            var style = kind == DocumentKind.Word ? "word/styles.xml" : "xl/styles.xml";
            Check(Encoding(F("umowa" + ext), style).Contains("Georgia"), "the default font of the settings");
            var about = OfficeFixtures.Parts(F("umowa" + ext)).Where(p => p.Key.StartsWith("docProps", StringComparison.Ordinal)).Select(p => System.Text.Encoding.UTF8.GetString(p.Value)).ToList();
            Check(!about.Any(x => x.Contains(Environment.UserName, StringComparison.OrdinalIgnoreCase) || x.Contains(Environment.MachineName, StringComparison.OrdinalIgnoreCase)), "no personal data in a new file");
        }
        (settings.DefaultFont, settings.DefaultFontSize) = ("Calibri", 11);

        // an untouched new document closes without a question, and makes room for an opened file
        await CloseAll();
        var group = _w.Model.ActiveGroup;
        var menu = _w.BuildNewTabMenu(group);
        Check(menu.Items.OfType<MenuItem>().Count() == 5, "the menu next to “+”");
        ((MenuItem)menu.Items[1]!).RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
        Check(await Until(() => _w.ActiveDocument is OfficeDocument { Kind: DocumentKind.Word, IsUntitled: true }), "…makes a Word document");
        Check(_w.ActiveDocument is { } d && await _w.CloseTabAsync(group, d) && !_w.DialogLayer.IsOpen, "an untouched one closes without a question");
    }

    private static async Task Commands()
    {
        OfficeFixtures.WriteDocx(F("keys.docx"));
        OfficeFixtures.WriteXlsx(F("keys.xlsx"));
        string? Key(ModifierKeys m, Key key, bool content = true)
        {
            var c = _w.Context();
            var ctx = new CommandContext { Window = c.Window, Document = c.Document, Group = c.Group, Editor = c.Editor, ContentFocused = content };
            var cmd = Keymap.Match(new KeyChord(m, key), ctx);
            if (cmd is { Id: not ("palette.files" or "file.rename") } && cmd.CanExecute?.Invoke(ctx) != false) cmd.Execute(ctx);
            if ((_w.ActiveView as OfficeDocumentView)?.Content is { } shown) OfficeProbe.ClosePopups(shown);
            return cmd?.Id;
        }
        var ctrl = ModifierKeys.Control;
        var v = await Open(F("keys.docx"));
        foreach (var (key, id) in new[] { (System.Windows.Input.Key.B, "office.bold"), (System.Windows.Input.Key.I, "office.italic"), (System.Windows.Input.Key.U, "office.underline"), (System.Windows.Input.Key.E, "word.alignCenter"), (System.Windows.Input.Key.L, "word.alignLeft"),
                     (System.Windows.Input.Key.R, "word.alignRight"), (System.Windows.Input.Key.J, "word.justify"), (System.Windows.Input.Key.D, "word.fontDialog"), (System.Windows.Input.Key.D1, "word.lineSingle"), (System.Windows.Input.Key.Enter, "word.pageBreak") })
        {
            Check(v.Content!.CanRun(id[(id.IndexOf('.') + 1)..]), $"Word: {id} can run");
            Check(Key(ctrl, key) == id, $"Word: Ctrl+{key} → {id}");
            Check(Key(ctrl, key, content: false) != id, $"Word: Ctrl+{key} only with the page focused");
        }
        Check(((OfficeDocument)v.Document).IsDirty, "the shortcuts changed the document");
        UndoAll(v);
        Check(!((OfficeDocument)v.Document).IsDirty, "…and undo takes all of it back");
        Check(OfficeProbe.IsOn(v.Content!, "word.bold") == false && Key(ctrl, System.Windows.Input.Key.B) == "office.bold" && OfficeProbe.IsOn(v.Content!, "word.bold") == true, "Ctrl+B switches bold on in the ribbon too");
        Key(ctrl, System.Windows.Input.Key.B);
        Check(Key(ctrl, System.Windows.Input.Key.F) == "editor.find" && Key(ModifierKeys.None, System.Windows.Input.Key.F3) == "editor.findNext", "Ctrl+F and F3 search in the document");
        Check(v.Content!.CanPrint && Key(ctrl, System.Windows.Input.Key.P) == "office.print" && await Until(() => OfficeProbe.PrintPanel(v.Content) is not null), "Ctrl+P prints");
        OfficeProbe.EndPrint(v.Content);
        Check(PillKeys() == "Ctrl+Shift+P", "the search box names a key that works here: " + PillKeys());
        var zoom = v.Content.Zoom;
        Check(Key(ctrl, System.Windows.Input.Key.OemPlus) == "word.subscript" && Key(ctrl | ModifierKeys.Shift, System.Windows.Input.Key.OemPlus) == "word.superscript" && v.Content.Zoom == zoom, "Ctrl+= is Word's subscript, not zoom");
        v.Content.Zoom = 1.1;
        await Idle(30);
        Check(v.StatusZoom == "110%", "zoom in the status bar " + v.StatusZoom);
        v.Content.Zoom = 1;
        Check(Math.Abs(SettingsService.I.Get<EditorSettings>().Zoom - 1) < 1e-6, "the editor's zoom is another one");
        foreach (var (id, _, _) in OfficeCommands.All)
            if (KeyChord.Parse(CommandRegistry.Get(id)!.DefaultGesture) is { } g) Check(!g.IsAltGrConflict, "Ctrl+Alt+letter: " + id);
        Check(!Keymap.Conflicts("office.bold", KeyChord.Parse("Ctrl+B")!.Value).Any() && !Keymap.Conflicts("editor.addNextOccurrence", KeyChord.Parse("Ctrl+D")!.Value).Any(), "taking over a shortcut in Office tabs is no conflict in the settings");

        // status bar
        await Until(() => _w.Status.SlotTexts.Count == 2);
        Check(string.Join("|", _w.Status.SlotTexts) == $"Page 1 of 1|{Words(OfficeFixtures.Letter)} words", "Word status: " + string.Join("|", _w.Status.SlotTexts));
        SettingsService.I.Get<AppearanceSettings>().Language = "pl";
        await Idle(60);
        Check(_w.Status.SlotTexts is ["Strona 1 z 1", "43 wyrazy"], "in Polish: " + string.Join("|", _w.Status.SlotTexts));
        SettingsService.I.Get<AppearanceSettings>().Language = "en";
        await Idle(60);

        // menus: the document's commands, only here
        var file = _w.TopMenu.Items.OfType<MenuItem>().First();
        file.RaiseEvent(new RoutedEventArgs(MenuItem.SubmenuOpenedEvent, file));
        Check(file.Items.OfType<MenuItem>().Count(i => i.Visibility == Visibility.Visible && i.Header as string is "File info and metadata" or "Print…" or "Export to PDF…") == 3, "File menu of a Word tab");
        Check(_w.BuildTabMenu(_w.Model.ActiveGroup, v.Document).Items.OfType<MenuItem>().Any(i => i.Header as string == Loc.T("cmd.office.info") && i.IsEnabled), "tab menu: file info");

        var s = await Open(F("keys.xlsx"));
        Check(Key(ctrl, System.Windows.Input.Key.D) == "sheet.fillDown" && Key(ctrl, System.Windows.Input.Key.R) == "sheet.fillRight" && Key(ctrl, System.Windows.Input.Key.D1) == "sheet.formatCells", "Excel: Ctrl+D, Ctrl+R, Ctrl+1");
        UndoAll(s);
        foreach (var view in new[] { v, s })
        {
            var kind = view.Document.Kind;
            Check(OfficeProbe.DeadButtons(view.Content!).Count == 0, $"{kind}: buttons without a function: {string.Join(", ", OfficeProbe.DeadButtons(view.Content!))}");
            var unknown = OfficeCommands.All.Where(c => c.Kinds.Contains(kind) && c.Command != OfficeCommandIds.ToggleRibbon && !OfficeProbe.Knows(view.Content!, c.Command)).Select(c => c.Id).ToList();
            Check(unknown.Count == 0, $"{kind}: commands of the palette that lead nowhere: {string.Join(", ", unknown)}");
        }
        Check(Key(ctrl, System.Windows.Input.Key.PageDown) == "sheet.nextSheet" && Key(ModifierKeys.None, System.Windows.Input.Key.F2) == "sheet.editCell", "Excel: Ctrl+PgDn next sheet, F2 edits the cell");
        Check(Key(ctrl, System.Windows.Input.Key.OemMinus) is null && Key(ctrl, System.Windows.Input.Key.D0) is null, "Excel: while a cell is edited the grid's shortcuts do not turn into zoom");
        s.CommitEdit(saving: false);
        Check(Key(ModifierKeys.None, System.Windows.Input.Key.F2, content: false) == "file.rename", "F2 elsewhere renames the file");
        var sheetZoom = s.Content!.Zoom;
        Check(Key(ctrl, System.Windows.Input.Key.D0) == "sheet.hideColumns" && Key(ctrl, System.Windows.Input.Key.D9) == "sheet.hideRows" && Key(ctrl, System.Windows.Input.Key.OemMinus) == "sheet.deleteCells"
            && Key(ctrl | ModifierKeys.Shift, System.Windows.Input.Key.OemPlus) == "sheet.insertCells" && s.Content.Zoom == sheetZoom, "Excel: Ctrl+0, Ctrl+9, Ctrl+-, Ctrl++ belong to the grid");
        await AnswerLeftovers();
        Check(CloseMenus() > 0, "Excel: Ctrl++ and Ctrl+- ask where the cells go");
        UndoAll(s);
        OfficeProbe.Select(s.Content, "A4:C4");
        await Idle(120);
        Check(string.Join("|", _w.Status.SlotTexts) == "Sheet 1 of 1|Average: 31|Count: 3|Sum: 62", "Excel status: " + string.Join("|", _w.Status.SlotTexts));

        // a text tab keeps the editor's meaning
        var text = _w.NewTab(content: "a b a");
        await Until(() => _w.ActiveView?.Editor is not null);
        Check(PillKeys() == "Ctrl+P", "the search box in a text tab: " + PillKeys());
        file.RaiseEvent(new RoutedEventArgs(MenuItem.SubmenuOpenedEvent, file));
        Check(!file.Items.OfType<MenuItem>().Any(i => i.Visibility == Visibility.Visible && i.Header as string == "File info and metadata"), "File menu of a text tab without them");
        Check(_w.Status.SlotTexts.Count == 0, "no Office texts in the status bar of a text tab");
        var editing = new CommandContext { Window = _w, Document = text, Group = _w.Model.ActiveGroup, Editor = _w.ActiveView!.Editor };
        Check(Keymap.Match(new KeyChord(ctrl, System.Windows.Input.Key.D), editing)?.Id == "editor.addNextOccurrence", "Ctrl+D in a text tab");
        _w.Model.ActiveGroup.Remove(text);
        DocumentManager.I.Close(text);
    }

    internal static string? PillKeys() => (_w.PalettePill.Template.FindName("PillKeys", _w.PalettePill) as TextBlock)?.Text;

    private static async Task ViewsAndTray()
    {
        OfficeFixtures.WriteDocx(F("views.docx"), Enumerable.Range(1, 300).Select(i => $"Line {i} of a longer document"));
        var v = await Open(F("views.docx"));
        var doc = (OfficeDocument)v.Document;

        // the same document twice
        _w.Split(Orientation.Horizontal);
        Check(await Until(() => _w.ActiveView is OfficeDocumentView { Content: not null } b && b != v), "split: a second view");
        var second = (OfficeDocumentView)_w.ActiveView!;
        Append(doc, "seen in both");
        int WordsIn(OfficeDocumentView x) => (x.Content!.Status as WordStatus)?.Words ?? -1;
        var all = Words(Lines(doc));
        Check(second.Document == doc && Lines(doc).Count == 301 && await Until(() => WordsIn(v) == all && WordsIn(second) == all), $"an edit shows in both views: {WordsIn(v)}, {WordsIn(second)} of {all} words");
        RunEdit("edit.undo");
        all = Words(Lines(doc));
        Check(Lines(doc).Count == 300 && !doc.IsDirty && await Until(() => WordsIn(v) == all && WordsIn(second) == all), "undo from one view applies to both");
        second.Content!.Zoom = 2;
        Check(Math.Abs(v.Content!.Zoom - 1) < 0.001, "each view has its own zoom");
        ScrollTo(v.Content, 0);
        ScrollTo(second.Content, 4);
        Check(await Until(() => PageOf(second.Content!) >= 3 && PageOf(v.Content!) == 0), $"each view has its own place: {PageOf(v.Content)} and {PageOf(second.Content)}");
        second.Content.Run(OfficeCommandIds.SelectAll);
        second.Content.Run(OfficeCommandIds.Bold);
        await Idle(200);
        Check(OfficeProbe.IsOn(v.Content!, "word.bold") == true && PageOf(v.Content!) == 0, "formatting in one shows in the ribbon of the other, which stays where it is: page " + PageOf(v.Content!));
        v.Content!.Run(OfficeCommandIds.Undo);
        Check(!doc.IsDirty, "undone from the other view");
        _w.Unsplit();
        await Idle(100);
        Check(_w.ActiveView is OfficeDocumentView { Content: not null } left && left.Content!.CanRun(OfficeCommandIds.Bold) && await Until(() => WordsIn(left) == all), "after closing one half the other goes on working");

        // pinned on top: the pages alone, nothing to edit
        _w.PinOnTop(_w.Model.Groups.First(g => g.Tabs.Contains(doc)), doc);
        var model = Workspace.I.Windows.FirstOrDefault(m => m.Pinned && m.AllDocuments.Contains(doc));
        if (model is not null && App.Current.WindowFor(model) is { } pin)
        {
            Check(await Until(() => pin.ActiveView is OfficeDocumentView { Content: { } small } && OfficeProbe.Options(small) is { Compact: true, ReadOnly: true }), "pinned: compact and read-only");
            pin.Toasts.Children.Clear();
            pin.UnpinFromTop();
            await Idle(200);
        }
        else Check(false, "pinning did not open a window");
        _w.Model.ActiveGroup.Active = doc;
        Check(await Until(() => _w.ActiveView is OfficeDocumentView { Content: { } full } && !OfficeProbe.Options(full).Compact), "unpinned: the full view");

        // tray: a document without changes is let go of and comes back as it was; one with unsaved changes stays
        await CloseAll();
        v = await Open(F("views.docx"));
        doc = (OfficeDocument)v.Document;
        v.Content!.Zoom = 1.2;
        await Idle(300);
        ScrollTo(v.Content, 3);
        await Idle(200);
        var at = PageOf(v.Content);
        OfficeFixtures.WriteXlsx(F("edited.xlsx"));
        var edited = (OfficeDocument)(await Open(F("edited.xlsx"))).Document;
        Append(edited, "unsaved");
        _w.HideToTray();
        Check(doc.State == OfficeState.NotLoaded && doc.Session is null && v.Content is null, "tray: a clean document is let go of");
        Check(edited.State == OfficeState.Ready && Lines(edited).Contains("unsaved"), "tray: an unsaved one stays");
        File.Delete(F("views.docx")); // the user's file may even be gone meanwhile
        await Idle(400);
        _w.BringToFront();
        await Idle(100);
        Check(doc.External == ExternalChange.Deleted || !_w.IsActive, "deleted while in the tray: noticed");
        _w.Model.ActiveGroup.Active = doc;
        await AnswerLeftovers(keep: true);
        Check(await Until(() => _w.ActiveView is OfficeDocumentView { Content: not null }) && Lines(doc).Count == 300, $"shown again: the content is back ({doc.State} {doc.Error})");
        var c = (_w.ActiveView as OfficeDocumentView)?.Content;
        Check(c is not null && Math.Abs(c.Zoom - 1.2) < 0.001, "…at the same zoom");
        Check(at > 1 && c is not null && await Until(() => PageOf(c) == at), $"…at the same place (page {at} → {(c is null ? 0 : PageOf(c))})");
    }

    private static void ScrollTo(IOfficeContent c, int page) => ((Word.WordContent)c).View.ScrollToPage(page);

    /// <summary>The page on screen, from the text a view leaves behind for the next time.</summary>
    private static int PageOf(IOfficeContent c) => System.Text.Json.JsonDocument.Parse(c.CaptureState()!).RootElement.GetProperty("p").GetInt32();

    /// <summary>Both kinds: the panel comes and goes, a PDF of it can be opened, nothing in the document changes.</summary>
    private static async Task Printing()
    {
        OfficeFixtures.WriteDocx(F("print.docx"), Enumerable.Range(1, 120).Select(i => $"Line {i} of a document to print"));
        OfficeFixtures.WriteXlsx(F("print.xlsx"), 90);
        foreach (var name in new[] { "print.docx", "print.xlsx" })
        {
            var v = await Open(F(name));
            var doc = (OfficeDocument)v.Document;
            await Idle(200);
            _w.RunCommand("office.print");
            Check(await Until(() => OfficeProbe.PrintPanel(v.Content!) is { Model.Pages.Count: > 1 }), $"{name}: Ctrl+P shows the print view with its pages: {OfficeProbe.PrintPanel(v.Content!)?.Model.Pages.Count}");
            if (OfficeProbe.PrintPanel(v.Content!) is not { } panel) continue;
            Check(!v.Content!.CanRun(OfficeCommandIds.Bold) && !v.Content.CanPrint, name + ": nothing can be edited meanwhile");
            Log.Info($"selftest: office: {name}: {panel.Model.Summary}");
            await panel.SavePdfAsync(F(name + ".pdf"));
            Check(File.Exists(F(name + ".pdf")) && File.ReadAllBytes(F(name + ".pdf")).AsSpan().StartsWith("%PDF"u8), name + ": PDF written");
            var pages = panel.Model.Pages.Count;
            _w.OpenFile(F(name + ".pdf"));
            Check(await Until(() => _w.ActiveView is PdfDocumentView p && p.PageCountOrZero == pages), $"{name}: the PDF has the pages of the view: {(_w.ActiveView as PdfDocumentView)?.PageCountOrZero} of {pages}");
            await _w.CloseTabAsync(_w.Model.ActiveGroup, _w.ActiveDocument!);
            _w.Model.ActiveGroup.Active = doc;
            await Until(() => _w.ActiveView == v && PresentationSource.FromVisual(panel) is not null);
            var escape = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(panel)!, 0, System.Windows.Input.Key.Escape) { RoutedEvent = Keyboard.KeyDownEvent };
            panel.RaiseEvent(escape);
            Check(await Until(() => OfficeProbe.PrintPanel(v.Content!) is null), name + ": Esc closes it");
            Check(v.Content.CanRun(OfficeCommandIds.Bold) && !doc.IsDirty, $"{name}: back in the document, nothing changed (dirty {doc.IsDirty})");
        }
    }

    /// <summary>Excel → Word, Word → Excel, a text tab → both, and what a text tab gets. The clipboard is the test instance's own.</summary>
    private static async Task CopyAndPaste()
    {
        OfficeFixtures.WriteDocx(F("clip.docx"));
        OfficeFixtures.WriteXlsx(F("clip.xlsx"));
        var sheet = await Open(F("clip.xlsx"));
        var cells = (OfficeDocument)sheet.Document;
        OfficeProbe.Select(sheet.Content!, "A2:C4");
        sheet.Content!.Run(OfficeCommandIds.Copy);
        var plain = OfficeDocumentView.TestClipboard?.GetData(DataFormats.UnicodeText) as string ?? "";
        Check(plain.ReplaceLineEndings("\n").TrimEnd('\n').Split('\n') is [var first, _, _] && first == Lines(cells)[1], "a text tab gets the cells apart by tabs: " + plain);

        var word = await Open(F("clip.docx"));
        var text = (OfficeDocument)word.Document;
        var before = Lines(text).Count;
        word.Content!.Run(OfficeCommandIds.Paste);
        Check(await Until(() => Lines(text).Count is var n && (n == before + 3 || n == before + 4)) && Lines(cells).Skip(1).Take(3).All(l => Lines(text).Contains(l)), "Excel → Word: a table with the cells: " + string.Join(" | ", Lines(text)));
        Check(OfficeProbe.Tables(text.Session!) == 1, "…as a real table");
        UndoAll(word);
        Check(Lines(text).SequenceEqual(OfficeFixtures.Letter), "undo of the paste brings the text back");

        // the whole letter → one row for each paragraph
        word.Content.Run(OfficeCommandIds.SelectAll);
        word.Content.Run(OfficeCommandIds.Copy);
        Check((OfficeDocumentView.TestClipboard?.GetData(DataFormats.UnicodeText) as string ?? "").ReplaceLineEndings("\n").TrimEnd('\n') == string.Join('\n', OfficeFixtures.Letter), "a text tab gets the paragraphs");
        _w.Model.ActiveGroup.Active = cells;
        await Until(() => _w.ActiveView == sheet);
        OfficeProbe.Select(sheet.Content, "E20");
        sheet.Content.Run(OfficeCommandIds.Paste);
        Check(await Until(() => OfficeFixtures.Letter.All(l => Lines(cells).Any(r => r.EndsWith(l, StringComparison.Ordinal)))), "Word → Excel: a row for each paragraph: " + string.Join(" | ", Lines(cells).Skip(18)));
        UndoAll(sheet);

        // lines as a text tab puts them on the clipboard
        OfficeDocumentView.TestClipboard = new DataObject(DataFormats.UnicodeText, "name\tvalue\r\nalpha\t1\r\nbeta\t2");
        OfficeProbe.Select(sheet.Content, "E20");
        sheet.Content.Run(OfficeCommandIds.Paste);
        Check(await Until(() => Lines(cells).Any(l => l.EndsWith("alpha\t1", StringComparison.Ordinal))), "text tab → Excel: tabs become columns: " + string.Join(" | ", Lines(cells).Skip(18)));
        UndoAll(sheet);
        _w.Model.ActiveGroup.Active = text;
        await Until(() => _w.ActiveView == word);
        word.Content.Run(OfficeCommandIds.PasteText);
        Check(await Until(() => string.Join('\n', Lines(text)).Contains("alpha\t1\nbeta\t2", StringComparison.Ordinal)), "text tab → Word: " + string.Join(" | ", Lines(text)));
        OfficeDocumentView.TestClipboard = null;
    }

    /// <summary>Keys as the keyboard sends them (letters with AltGr, dead keys), clicks on the ribbon, something dropped from another program.</summary>
    private static async Task Interaction()
    {
        OfficeFixtures.WriteDocx(F("input.docx"), ["start"]);
        OfficeFixtures.WriteXlsx(F("input.xlsx"));
        OwnWindowInput.Focus(_w); // as the active window has it
        await Idle(100);
        var word = await Open(F("input.docx"));
        var doc = (OfficeDocument)word.Document;
        Check(await Until(() => word.IsKeyboardFocusWithin, 2000), "an opened document has the keyboard: " + Keyboard.FocusedElement?.GetType().Name);
        var letters = OwnWindowInput.UseLayout(0x0415);
        if (!letters) Log.Warn("selftest: office: no Polish keyboard on this computer: letters with AltGr not tested");
        else
        {
            await OwnWindowInput.KeyAsync(word, 'A');
            await OwnWindowInput.KeyAsync(word, 'A', ctrl: true, alt: true);
            await OwnWindowInput.KeyAsync(word, 'L', ctrl: true, alt: true, shift: true);
            await OwnWindowInput.KeyAsync(word, 'E', ctrl: true, alt: true);
            Check(await Until(() => Lines(doc)[0] == "aąŁęstart", 2000), "letters with AltGr are typed and are no shortcuts: " + Lines(doc)[0]);
            // Windows keeps a waiting dead key for all programs together: whoever types at this very moment would get the accent on a letter of
            // theirs. So this part runs only when it is asked for.
            if (Environment.GetEnvironmentVariable("BETTERNOTEPAD_SELFTEST_DEADKEY") == "1")
            {
                for (var tries = 0; tries < 4; tries++)
                {
                    await OwnWindowInput.KeyAsync(word, 0xC0, shift: true, brief: true); // the dead key of the Polish layout
                    Check(Lines(doc)[0] == "aąŁęstart", "a dead key alone types nothing: " + Lines(doc)[0]);
                    await OwnWindowInput.KeyAsync(word, 'Z');
                    // a plain z: somebody typing in another program took the dead key in between, so once more
                    if (await Until(() => Lines(doc)[0] == "aąŁężstart", 700) || Lines(doc)[0] != "aąŁęzstart") break;
                    await OwnWindowInput.KeyAsync(word, 0x08);
                }
                Check(await Until(() => Lines(doc)[0] == "aąŁężstart", 2000), "a dead key and a letter: " + Lines(doc)[0]);
            }
        }
        await OwnWindowInput.KeyAsync(word, 'B', ctrl: true);
        Check(await Until(() => OfficeProbe.IsOn(word.Content!, "word.bold") == true, 2000), "Ctrl+B through the window");

        // the ribbon with the mouse
        FrameworkElement Part(string id) => OfficeProbe.RibbonPart(word.Content!, id)!;
        await OwnWindowInput.ClickAsync(Part("word.tab.insert"));
        Check(await Until(() => OfficeProbe.RibbonTab(word.Content!) == "word.tab.insert", 2000), "a click chooses a tab: " + OfficeProbe.RibbonTab(word.Content!));
        await OwnWindowInput.ClickAsync(Part("word.tab.home"));
        await Idle(300);
        await OwnWindowInput.HoverAsync(Part("word.italic"));
        Check(Part("word.italic").IsMouseOver, "the pointer is over a button");
        Check(await Until(() => OpenTips().Any(t => t.Contains("Italic") && t.Contains("Ctrl+I")), 3000), "its tip has the name and the shortcut: " + string.Join(" / ", OpenTips()));
        await OwnWindowInput.ClickAsync(Part("word.italic"));
        Check(await Until(() => OfficeProbe.IsOn(word.Content!, "word.italic") == true, 2000), "a click on a button runs it");
        Check(word.IsKeyboardFocusWithin, "…and the keyboard is still in the document");
        var s = SettingsService.I.Get<OfficeSettings>();
        await OwnWindowInput.ClickAsync(Part("word.tab.home"), times: 2);
        Check(await Until(() => s.RibbonCollapsed, 2000), "a double click on a tab folds the ribbon");
        await Idle(700);
        await OwnWindowInput.ClickAsync(Part("word.tab.home"), times: 2);
        Check(await Until(() => !s.RibbonCollapsed, 2000), "…and another one unfolds it");
        await OwnWindowInput.KeyAsync(word, 0x70, ctrl: true);
        Check(await Until(() => s.RibbonCollapsed, 2000), "Ctrl+F1 folds it");
        await OwnWindowInput.KeyAsync(word, 0x70, ctrl: true);
        Check(await Until(() => !s.RibbonCollapsed, 2000), "Ctrl+F1 unfolds it");

        // dropped from another program: text, then a picture file
        var page = OfficeProbe.Surface(word.Content!);
        var effect = await OwnWindowInput.DropAsync(page, new DataObject(DataFormats.UnicodeText, "dropped text"), new Point(page.ActualWidth / 2, 220));
        Check(string.Join('\n', Lines(doc)).Contains("dropped text", StringComparison.Ordinal), $"text from another program: {effect}: {string.Join(" | ", Lines(doc))}");
        WritePicture(F("photo.png"));
        effect = await OwnWindowInput.DropAsync(page, new DataObject(DataFormats.FileDrop, new[] { F("photo.png") }), new Point(page.ActualWidth / 2, 220));
        Check(await Until(() => string.Join("", Lines(doc)).Contains('\u25A1'), 3000), $"a picture file from another program lands in the text: {effect}");
        Check(_w.ActiveView == word, "…and is not opened as a tab");

        // Excel: typing starts a cell, Enter goes on below
        var sheet = await Open(F("input.xlsx"));
        var cells = (OfficeDocument)sheet.Document;
        OfficeProbe.Select(sheet.Content!, "E5");
        Check(await Until(() => sheet.IsKeyboardFocusWithin, 2000), "an opened workbook has the keyboard: " + Keyboard.FocusedElement?.GetType().Name);
        if (letters) await OwnWindowInput.KeyAsync(sheet, 'Z', ctrl: true, alt: true);
        await OwnWindowInput.KeyAsync(sheet, 'A');
        await OwnWindowInput.KeyAsync(sheet, 0x0D);
        await OwnWindowInput.KeyAsync(sheet, '7');
        await OwnWindowInput.KeyAsync(sheet, 0x0D);
        Check(await Until(() => Lines(cells)[5].EndsWith("\t7", StringComparison.Ordinal), 2000) && Lines(cells)[4].EndsWith(letters ? "\tża" : "\ta", StringComparison.Ordinal), $"typed into cells: {Lines(cells)[4]} / {Lines(cells)[5]}");
    }

    /// <summary>A text box from the ribbon, written in with the keyboard, left and entered again with the mouse, formatted, undone and saved.</summary>
    private static async Task SheetTextBox()
    {
        OfficeFixtures.WriteXlsx(F("textbox.xlsx"));
        OwnWindowInput.Focus(_w);
        var sheet = await Open(F("textbox.xlsx"));
        var doc = (OfficeDocument)sheet.Document;
        await Until(() => sheet.IsKeyboardFocusWithin, 2000);
        string Text() => OfficeProbe.TextOfBoxes(doc.Session!);
        await OwnWindowInput.ClickAsync(OfficeProbe.RibbonPart(sheet.Content!, "sheet.tab.insert")!);
        await Until(() => OfficeProbe.RibbonTab(sheet.Content!) == "sheet.tab.insert", 2000);
        await Idle(300);
        await OwnWindowInput.ClickAsync(OfficeProbe.RibbonPart(sheet.Content!, "sheet.textbox")!);
        Check(await Until(() => OfficeProbe.IsWriting(sheet.Content!) && sheet.IsKeyboardFocusWithin, 2000), "a new text box has the caret and the keyboard");
        var letters = OwnWindowInput.UseLayout(0x0415);
        await OwnWindowInput.KeyAsync(sheet, 'A', shift: true);
        if (letters) await OwnWindowInput.KeyAsync(sheet, 'Z', ctrl: true, alt: true);
        await OwnWindowInput.KeyAsync(sheet, 0x20);
        await OwnWindowInput.KeyAsync(sheet, 'B');
        await OwnWindowInput.KeyAsync(sheet, 0x0D);
        await OwnWindowInput.KeyAsync(sheet, 'C');
        var written = letters ? "Aż b|c" : "A b|c";
        Check(await Until(() => Text() == written, 3000), "typed into the box: " + Text());
        Check(doc.IsDirty, "writing makes the tab unsaved");
        // the shortcuts of the app reach the text, not the cells
        await OwnWindowInput.KeyAsync(sheet, 'A', ctrl: true);
        await OwnWindowInput.KeyAsync(sheet, 'B', ctrl: true);
        Check(await Until(() => OfficeProbe.IsOn(sheet.Content!, "sheet.bold") == true, 2000), "Ctrl+A and Ctrl+B in the box");
        await OwnWindowInput.KeyAsync(sheet, 0x1B);
        Check(!OfficeProbe.IsWriting(sheet.Content!), "Esc goes back to the box");
        await OwnWindowInput.KeyAsync(sheet, 0x71);
        Check(OfficeProbe.IsWriting(sheet.Content!), "F2 writes again");
        await OwnWindowInput.KeyAsync(sheet, 'Z', ctrl: true);
        Check(await Until(() => OfficeProbe.IsOn(sheet.Content!, "sheet.bold") == false, 2000) && Text() == written, "Ctrl+Z takes the bold letters back: " + Text());
        await OwnWindowInput.KeyAsync(sheet, 0x1B);
        await OwnWindowInput.KeyAsync(sheet, 0x1B);
        // the mouse: one click into the text
        var surface = OfficeProbe.Surface(sheet.Content!);
        await OwnWindowInput.ClickAsync(surface, OfficeProbe.MiddleOfBox(sheet.Content!));
        Check(await Until(() => OfficeProbe.IsWriting(sheet.Content!), 2000), "one click into the box puts the caret there");
        await OwnWindowInput.KeyAsync(sheet, 0x23, ctrl: true);
        await OwnWindowInput.KeyAsync(sheet, 'D');
        Check(await _w.SaveAsync(doc) && !doc.IsDirty && OfficeProbe.IsWriting(sheet.Content!), "saved while the caret is in the box");
        Check(OfficeFixtures.Parts(F("textbox.xlsx")).Any(p => p.Key.StartsWith("xl/drawings/drawing", StringComparison.Ordinal) && p.Value.AsSpan().IndexOf("<a:t>cd</a:t>"u8) > 0), "the last letter is in the file");
        await OwnWindowInput.KeyAsync(sheet, 'E');
        Check(await Until(() => doc.IsDirty && Text() == written + "de", 3000), "writing goes on after saving: " + Text());
        Check(await Until(() => File.Exists(doc.Backup.DataFile) && OfficeFixtures.Parts(doc.Backup.DataFile).Any(p => p.Key.StartsWith("xl/drawings/drawing", StringComparison.Ordinal) && p.Value.AsSpan().IndexOf("<a:t>cde</a:t>"u8) > 0), 9000),
            "the text is in the working copy while the caret is still in the box");
        await _w.SaveAsync(doc);
    }

    /// <summary>A report made with the commands, the keyboard and the mouse; saved, opened again, refreshed; nothing stays when its tab closes.</summary>
    private static async Task PivotTables()
    {
        OfficeFixtures.WriteXlsx(F("pivot.xlsx"));
        OwnWindowInput.Focus(_w);
        var weak = await Use();
        _w.NewTab();
        await Idle(3600);
        for (var i = 0; i < 10 && weak.Any(r => r.IsAlive); i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            await Idle(50);
        }
        Check(weak.All(r => !r.IsAlive), "pivot: still held after its tab closed: " + string.Join(", ", weak.Where(r => r.IsAlive).Select(r => r.Target?.GetType().Name)));

        [MethodImpl(MethodImplOptions.NoInlining)]
        static async Task<WeakReference[]> Use()
        {
            var v = await Open(F("pivot.xlsx"));
            var doc = (OfficeDocument)v.Document;
            await Until(() => v.IsKeyboardFocusWithin, 2000);
            OfficeProbe.Select(v.Content!, "B3");
            Check(!OfficeProbe.HasFieldPane(v.Content!), "pivot: no pane without a report");
            _w.RunCommand("sheet.pivotTable");
            if (!await Until(() => OfficeProbe.FormIsOpen(v.Content!), 3000)) throw new InvalidOperationException("the form did not open");
            await Idle(300);
            await OwnWindowInput.ClickAsync(OfficeProbe.FormDefault(v.Content!)!);
            Check(await Until(() => OfficeProbe.HasFieldPane(v.Content!), 3000), "pivot: made on a new sheet, with the pane");
            await Idle(500);
            foreach (var i in new[] { 0, 1 }) await OwnWindowInput.PressAsync(OfficeProbe.FieldRow(v.Content!, i)!);
            Check(await Until(() => OfficeProbe.PivotTotal(v.Content!) == "270", 3000), "pivot: two fields by clicks: " + OfficeProbe.PivotTotal(v.Content!) + "; " + OfficeProbe.PivotFields(v.Content!));
            Check(OfficeProbe.RibbonPart(v.Content!, "sheet.tab.pivot") is not null, "pivot: its tabs are in the ribbon");
            await OwnWindowInput.KeyAsync(v, 'Z', ctrl: true);
            Check(await Until(() => OfficeProbe.PivotTotal(v.Content!) != "270", 3000), "pivot: Ctrl+Z");
            await OwnWindowInput.KeyAsync(v, 'Y', ctrl: true);
            Check(await Until(() => OfficeProbe.PivotTotal(v.Content!) == "270", 3000), "pivot: Ctrl+Y");
            var button = OfficeProbe.AddSlicer(v.Content!, 0);
            await OwnWindowInput.ClickAsync(OfficeProbe.Surface(v.Content!), button);
            Check(await Until(() => OfficeProbe.PivotTotal(v.Content!) == "6", 3000), $"pivot: a click in the slicer filters: {OfficeProbe.PivotTotal(v.Content!)}; at {button}, {OfficeProbe.SheetState(v.Content!)}");
            _w.RunCommand("sheet.pivotChart");
            Check(await Until(() => OfficeProbe.Drawings(doc.Session!) == 2, 3000), $"pivot: the chart: {OfficeProbe.Drawings(doc.Session!)}, {OfficeProbe.SheetState(v.Content!)}");
            await OwnWindowInput.KeyAsync(v, 'Z', ctrl: true);
            await OwnWindowInput.KeyAsync(v, 'Z', ctrl: true);
            Check(await Until(() => OfficeProbe.Drawings(doc.Session!) == 1 && OfficeProbe.PivotTotal(v.Content!) == "270", 3000), "pivot: chart and filter taken back: " + OfficeProbe.PivotTotal(v.Content!));
            await OwnWindowInput.KeyAsync(v, 'Y', ctrl: true);
            await OwnWindowInput.KeyAsync(v, 'Y', ctrl: true);
            Check(await Until(() => OfficeProbe.Drawings(doc.Session!) == 2 && OfficeProbe.PivotTotal(v.Content!) == "6", 3000), "pivot: and done again: " + OfficeProbe.PivotTotal(v.Content!));
            Check(await _w.SaveAsync(doc), "pivot: saved");
            var parts = OfficeFixtures.Parts(F("pivot.xlsx")).Keys.Where(static k => !k.Contains("_rels")).ToArray();
            Check(new[] { "xl/pivotTables/", "xl/pivotCache/pivotCacheDefinition", "xl/pivotCache/pivotCacheRecords", "xl/slicers/", "xl/slicerCaches/", "xl/charts/" }.All(p => parts.Any(k => k.StartsWith(p, StringComparison.Ordinal))), "pivot: all parts are in the file: " + string.Join(", ", parts));
            await _w.CloseTabAsync(_w.Model.ActiveGroup, doc);

            v = await Open(F("pivot.xlsx"));
            doc = (OfficeDocument)v.Document;
            await Until(() => v.IsKeyboardFocusWithin, 2000);
            Check(OfficeProbe.PivotTotal(v.Content!) == "6" && OfficeProbe.Drawings(doc.Session!) == 2, "pivot: opened again: " + OfficeProbe.PivotTotal(v.Content!));
            OfficeProbe.ChangeSource(v.Content!, "B2", 1006);
            _w.RunCommand("sheet.pivotRefreshAll");
            Check(await Until(() => OfficeProbe.PivotTotal(v.Content!) == "1006", 3000), "pivot: refreshed: " + OfficeProbe.PivotTotal(v.Content!));
            Check(doc.IsDirty && await _w.SaveAsync(doc), "pivot: saved again");
            WeakReference[] weak = [new(doc.Session), new(v.Content), new(v), new(doc)];
            await _w.CloseTabAsync(_w.Model.ActiveGroup, doc);
            return weak;
        }
    }

    /// <summary>
    /// A document and a workbook made with nothing but the app: heading, picture, equations, a table copied from the workbook, contents,
    /// page number; numbers, formulas, picture, chart. They are saved, opened again, and stay behind for a look with Word and Excel.
    /// </summary>
    private static async Task MadeHere()
    {
        WritePicture(F("photo.png"));
        OfficeDocumentView.PickPicturesForTest = () => [F("photo.png")];
        void Do(OfficeDocumentView v, string id, object? value = null) => OfficeProbe.Execute(v.Content!, id, value);
        try
        {
            _w.RunCommand("office.newSheet");
            await Until(() => _w.ActiveView is OfficeDocumentView { Content: not null } a && a.Document.Kind == DocumentKind.Sheet);
            var sheet = (OfficeDocumentView)_w.ActiveView!;
            var cells = (OfficeDocument)sheet.Document;
            OfficeProbe.Append(cells.Session!, "Month\tShop\tOnline\tTotal");
            for (var i = 2; i < 6; i++) OfficeProbe.Append(cells.Session!, $"M{i - 1}\t{100 + 17 * i}\t{60 + 9 * i}\t=B{i}+C{i}");
            OfficeProbe.Select(sheet.Content!, "A1:D1");
            Do(sheet, "sheet.bold");
            OfficeProbe.Select(sheet.Content!, "A1:D5");
            Do(sheet, "sheet.borders.set", "all");
            sheet.Content!.Run(OfficeCommandIds.Copy);
            sheet.Content.Run(OfficeCommandIds.Chart);
            OfficeProbe.Select(sheet.Content, "H20");
            sheet.Content.Run(OfficeCommandIds.Picture);
            await Until(() => OfficeProbe.Drawings(cells.Session!) == 2);
            Check(OfficeProbe.Drawings(cells.Session!) == 2, "chart and picture on the sheet: " + OfficeProbe.Drawings(cells.Session!));
            Check(Lines(cells)[4].EndsWith("\t290", StringComparison.Ordinal), "a formula is computed: " + Lines(cells)[4]);

            _w.RunCommand("office.newWord");
            await Until(() => _w.ActiveView is OfficeDocumentView { Content: not null } a && a.Document.Kind == DocumentKind.Word);
            var word = (OfficeDocumentView)_w.ActiveView!;
            var doc = (OfficeDocument)word.Document;
            OfficeProbe.Append(doc.Session!, "Heading made here");
            Do(word, "word.style.heading", "1");
            OfficeProbe.Append(doc.Session!, "A picture: ");
            word.Content!.Run(OfficeCommandIds.StyleNormal);
            word.Content.Run(OfficeCommandIds.Picture);
            Check(await Until(() => string.Join("", Lines(doc)).Contains('\u25A1')), "the chosen picture is in the text");
            OfficeProbe.Append(doc.Session!, "Two equations: ");
            Do(word, "word.equation.insert", 1);
            OfficeProbe.Append(doc.Session!, "and ");
            Do(word, "word.equation.insert", 3);
            OfficeProbe.Append(doc.Session!, "The table of the workbook:");
            OfficeProbe.Append(doc.Session!, "");
            word.Content.Run(OfficeCommandIds.Paste);
            Check(await Until(() => OfficeProbe.Tables(doc.Session!) == 1), "the cells came as a table");
            Do(word, "word.pagenumber.insert", "bottom.center");
            foreach (var (view, name) in new[] { (word, "made-here.docx"), (sheet, "made-here.xlsx") })
            {
                Answer(F(name), 1);
                Check(await _w.SaveAsync(view.Document) && !view.Document.IsDirty, name + ": saved");
            }
            var (text, rows) = (Lines(doc), Lines(cells));
            await CloseAll();
            Check(Lines((OfficeDocument)(await Open(F("made-here.docx"))).Document).SequenceEqual(text), "made-here.docx: the same after opening again");
            Check(Lines((OfficeDocument)(await Open(F("made-here.xlsx"))).Document).SequenceEqual(rows), "made-here.xlsx: the same after opening again");
        }
        finally
        {
            OfficeDocumentView.PickPicturesForTest = null;
            OfficeDocumentView.TestClipboard = null;
        }
    }

    private static void WritePicture(string path)
    {
        var bitmap = System.Windows.Media.Imaging.BitmapSource.Create(64, 40, 96, 96, PixelFormats.Bgr24, null, Enumerable.Repeat((byte)120, 64 * 40 * 3).ToArray(), 64 * 3);
        var png = new System.Windows.Media.Imaging.PngBitmapEncoder { Frames = { System.Windows.Media.Imaging.BitmapFrame.Create(bitmap) } };
        using var to = File.Create(path);
        png.Save(to);
    }

    /// <summary>The first comment asks for the name; it is empty unless the user types or takes one, and asked only once.</summary>
    private static async Task Signature()
    {
        var s = SettingsService.I.Get<OfficeSettings>();
        Check(s is { Author: "", AuthorKnown: false }, "nobody is signed before the question");
        OfficeFixtures.WriteDocx(F("sign.docx"));
        var v = await Open(F("sign.docx"));
        v.Content!.Run(OfficeCommandIds.Comment);
        Check(await Until(() => _w.DialogLayer.IsOpen && Descendants<TextBox>(_w.DialogLayer).Any()), "the first comment asks how to sign");
        var box = Descendants<TextBox>(_w.DialogLayer).First();
        Check(box.Text == "", "the field is empty: “" + box.Text + "”");
        Check(await Press(Loc.T("common.cancel")) && s is { Author: "", AuthorKnown: false }, "cancelled: nothing remembered");
        await Idle(400);
        v.Content.Run(OfficeCommandIds.Comment);
        await Until(() => _w.DialogLayer.IsOpen && Descendants<TextBox>(_w.DialogLayer).Any());
        Check(await Press(Loc.T("office.sign.suggest", "Tester")) && Descendants<TextBox>(_w.DialogLayer).First().Text == "Tester", "the Windows name is one click away");
        Check(await Press(Loc.T("office.sign.ok")) && await Until(() => s is { Author: "Tester", AuthorKnown: true }), "remembered: " + s.Author);
        await Idle(300);
        v.Content.Run(OfficeCommandIds.Comment);
        await Idle(200);
        Check(!_w.DialogLayer.IsOpen, "not asked a second time");
        (s.Author, s.AuthorKnown) = ("", false);
    }

    /// <summary>Another theme while a tab is in front, while it is behind another one, and with the print view open: the view goes along.</summary>
    private static async Task Themes()
    {
        OfficeFixtures.WriteDocx(F("theme.docx"));
        OfficeFixtures.WriteXlsx(F("theme.xlsx"));
        var appearance = SettingsService.I.Get<AppearanceSettings>();
        var before = appearance.Theme;
        var (word, sheet) = (await Open(F("theme.docx")), await Open(F("theme.xlsx")));
        async Task Follows(OfficeDocumentView v, string theme, string how)
        {
            appearance.Theme = theme;
            await Idle(80);
            if (_w.ActiveView != v) _w.Model.ActiveGroup.Active = v.Document;
            await Until(() => _w.ActiveView == v);
            await Idle(80);
            var ink = ((SolidColorBrush)_w.FindResource("Brush.Text")).Color;
            Check(OfficeProbe.InkOf(v.Content!) == ink, $"{v.Document.Kind}, {how}: {theme}: {OfficeProbe.InkOf(v.Content!)} instead of {ink}");
        }
        try
        {
            foreach (var v in new[] { sheet, word })
            {
                await Follows(v, "daylight", "to the front");
                await Follows(v, "sunset", "in front");
                await Follows(v, "daylight", "in front");
                await v.Content!.ShowPrintAsync("theme", null);
                await Follows(v, "neon", "while printing");
                OfficeProbe.EndPrint(v.Content);
            }
            await Follows(sheet, "graphite", "was behind");
        }
        finally
        {
            appearance.Theme = before;
        }
    }

    private static async Task SettingsAndInfo()
    {
        OfficeFixtures.WriteDocx(F("info.docx"));
        var v = await Open(F("info.docx"));
        var s = SettingsService.I.Get<OfficeSettings>();
        OfficeViewOptions Options() => OfficeProbe.Options(v.Content!);
        Check(Options() is { WhitePage: true, ShowComments: true, PolishFunctions: false, PolishUi: false }, "defaults: " + Options());
        _w.ShowSettings("word");
        var page = SettingsPage.For(_w);
        Check(page?.CurrentPage == SettingsPageIds.Office, "settings page “Word and Excel”");
        if (page is not null)
        {
            page.FindById<CheckBox>("office.whitePage")!.IsChecked = false;
            page.FindById<CheckBox>("office.comments")!.IsChecked = false;
            page.FindById<RadioButton>("office.functions.pl")!.IsChecked = true;
            Check(Options() is { WhitePage: false, ShowComments: false, PolishFunctions: true }, "changes reach an open document at once: " + Options());
            page.FindById<Stepper>("office.fontSize")!.Step(+1);
            Check(Math.Abs(s.DefaultFontSize - 12) < 0.01, "font size of new documents");
            page.Close();
        }
        (s.WhitePage, s.ShowComments, s.FunctionLanguage, s.DefaultFontSize) = (true, true, "auto", 11);
        SettingsService.I.Get<AppearanceSettings>().Language = "pl";
        Check(Options() is { PolishFunctions: true, PolishUi: true }, "“as the app”: Polish function names in Polish");
        SettingsService.I.Get<AppearanceSettings>().Language = "en";
        v.Document.IsLocked = true;
        Check(Options().ReadOnly, "a locked tab is read-only");
        v.Document.IsLocked = false;

        // file info: metadata, "Clear metadata" and the document read again
        _w.RunCommand("office.info");
        Check(v.InfoPanel.IsOpen && await Until(() => v.InfoPanel.View?.MetadataReady == true) && Texts(v.InfoPanel).Any(t => t.Contains("Jan Kowalski")), "file info shows the author");
        var doc = (OfficeDocument)v.Document;
        var session = doc.Session;
        await Metadata.MetadataWriter.StripAsync(F("info.docx"));
        await doc.ReloadAsync();
        Append(doc, "after clearing");
        Check(!ReferenceEquals(session, doc.Session) && await _w.SaveAsync(doc) && !Encoding(F("info.docx"), "docProps/core.xml").Contains("Jan Kowalski"), "cleared metadata does not come back with the next save");
        v.ToggleInfo();
        Check(!v.InfoPanel.IsOpen, "the panel closes");
        Check(MainWindow.OpenFilter().Contains("Word documents|*.docx;*.docm;*.dotx;*.dotm;*.doc;*.dot;*.rtf;*.odt;") && MainWindow.OpenFilter().Contains("|PowerPoint presentations|*.pptx;*.pptm;*.potx;*.potm;*.ppsx;*.ppsm;*.ppt;*.pps;*.pot;*.odp;"), "“Open” offers all three kinds: " + MainWindow.OpenFilter());
    }

    private static async Task Rename()
    {
        OfficeFixtures.WriteDocx(F("name.docx"));
        var doc = (OfficeDocument)(await Open(F("name.docx"))).Document;
        _w.Rename(doc, "name2.docx");
        Check(File.Exists(F("name2.docx")) && doc is { Title: "name2.docx", IsDirty: false } && !doc.DiskDiffers(out _), "renamed");
        Append(doc, "x");
        _w.Rename(doc, "name2.zip");
        Check(File.Exists(F("name2.docx")) && doc.IsDirty, "another kind of name has to wait for saving");
        await _w.SaveAsync(doc);
        _w.Rename(doc, "name2.zip");
        await Idle(60);
        Check(_w.ActiveView is InfoView && _w.ActiveDocument is { Title: "name2.zip" }, "…then the tab becomes what the name says");
    }

    private static async Task LettingGo()
    {
        var weak = await OpenAndClose();
        await Idle(3600); // the collection after the last Office tab
        for (var i = 0; i < 10 && weak.Any(r => r.IsAlive); i++)
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            await Idle(50);
        }
        Check(weak.All(r => !r.IsAlive), "still held after the last Office tab closed: " + string.Join(", ", weak.Where(r => r.IsAlive).Select(r => r.Target?.GetType().Name)));
        Check(!Directory.Exists(OfficeBackup.CopyDir) || Directory.GetFiles(OfficeBackup.CopyDir).Length == 0, "no private copies left");
        Check(!Directory.EnumerateFiles(AppEnv.BackupDir, "*.office.*").Any(), "no working copies left: " + string.Join(", ", Directory.EnumerateFiles(AppEnv.BackupDir, "*.office.*").Select(Path.GetFileName)));

        [MethodImpl(MethodImplOptions.NoInlining)]
        static async Task<WeakReference[]> OpenAndClose()
        {
            OfficeFixtures.WriteDocx(F("gone.docx"));
            var v = await Open(F("gone.docx"));
            var doc = (OfficeDocument)v.Document;
            WeakReference[] weak = [new(doc.Session), new(v.Content), new(v), new(doc)];
            await _w.CloseTabAsync(_w.Model.ActiveGroup, doc);
            _w.NewTab(); // the keyboard goes to another tab: WPF holds on to the element that had it last
            return weak;
        }
    }

    /// <summary>
    /// Every document of a folder: is shown (or says why not), written back unchanged it has the same parts byte for byte, and a line
    /// added to it is there after saving and opening again while everything else stayed.
    /// </summary>
    private static async Task Corpus()
    {
        if (Environment.GetEnvironmentVariable("BETTERNOTEPAD_OFFICE_CORPUS") is not { Length: > 0 } root) return;
        foreach (var from in Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories).Where(f => FileTypes.KindFor(f) is DocumentKind.Word or DocumentKind.Sheet && !Path.GetFileName(f).StartsWith('~')).Order())
        {
            var path = F("corpus-" + Path.GetFileName(Path.GetDirectoryName(from)) + "-" + Path.GetFileName(from));
            File.Copy(from, path, overwrite: true);
            var clock = System.Diagnostics.Stopwatch.StartNew();
            var doc = (OfficeDocument)DocumentManager.I.Open(path);
            await doc.LoadAsync();
            var ms = clock.ElapsedMilliseconds;
            Log.Info($"selftest: office: corpus {Path.GetFileName(path)}: {doc.State} {doc.Error} {ms} ms, {OfficeProbe.Lines(doc.Session).Count} lines");
            if (doc.State == OfficeState.Ready && !doc.MustSaveAs && !doc.IsProtected)
            {
                var before = doc.Type.IsForeign() ? [] : OfficeFixtures.Parts(path);
                KeepUnsaved(doc);
                Check(await SaveAndAccept(doc, path), "corpus: save " + path);
                // (OpenDocument and RTF are written anew; what became of them is seen below, where the file is opened again)
                var after = doc.Type.IsForeign() ? before : OfficeFixtures.Parts(path);
                Check(before.Count == after.Count && before.All(p => after.TryGetValue(p.Key, out var b) && b.AsSpan().SequenceEqual(p.Value)), "corpus: parts changed by an unchanged save: " + path);
            }
            else if (!from.Contains("protected", StringComparison.OrdinalIgnoreCase)) Check(doc.State == OfficeState.Ready, $"corpus: {Path.GetFileName(path)} does not open: {doc.Error}");
            var opens = doc is { Error: null, State: OfficeState.Ready };
            DocumentManager.I.Close(doc);
            if (Path.GetFileName(Path.GetDirectoryName(from)) == "protected") await Unlock(path);
            else if (opens) await EditInTab(path);
        }
    }

    /// <summary>The protected samples (one password for all): a wrong password, then the right one; the old formats go through the converter's process.</summary>
    private static async Task Unlock(string path)
    {
        const string password = "test1234";
        var name = Path.GetFileName(path);
        var open = name.Contains("reserved", StringComparison.Ordinal) || name.Contains("structure", StringComparison.Ordinal);
        _w.OpenFile(path);
        await Until(() => _w.ActiveDocument is OfficeDocument d && FileUtil.PathEquals(d.FilePath, path) && d.State is OfficeState.NeedsPassword or OfficeState.Ready or OfficeState.Failed, 15000);
        var doc = (OfficeDocument)_w.ActiveDocument!;
        Check(doc.State == (open ? OfficeState.Ready : OfficeState.NeedsPassword), $"corpus: {name}: {(open ? "opens without a password" : "asks for the password")}: {doc.State} {doc.Error}");
        if (!open)
        {
            await PressIfShown(Loc.T("common.cancel"));
            await doc.UnlockAsync("wrong");
            Check(doc is { State: OfficeState.NeedsPassword, WrongPassword: true }, $"corpus: {name}: a wrong password: {doc.State}, wrong {doc.WrongPassword}");
            await PressIfShown(Loc.T("common.cancel"));
            await doc.UnlockAsync(password);
        }
        Check(doc.State == OfficeState.Ready && Lines(doc).Count > 3, $"corpus: {name}: opened: {doc.State} {doc.Error}, {Lines(doc).Count} lines");
        await CloseAll();
        OfficeDocument.ForgetPasswords();
    }

    internal static async Task EditInTab(string path)
    {
        const string added = "Line added by the test";
        var name = Path.GetFileName(path);
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var v = await Open(path);
        var shown = clock.ElapsedMilliseconds;
        var doc = (OfficeDocument)v.Document;
        Check(v.Content is not null && doc.State == OfficeState.Ready, $"corpus: {name} is not shown: {doc.State} {doc.Error}");
        if (v.Content is not null && doc.Session is { } session)
        {
            await session.FullyLoaded;
            if (session is Sheet.SheetSession { Book.Active.Protection.Enabled: true })
            {
                Log.Info($"selftest: {_part}: corpus {name}: shown after {shown} ms, its sheet is protected");
                await CloseAll();
                return;
            }
            var before = OfficeProbe.SteadyLines(session);
            try
            {
                Append(doc, added);
                Check(doc.IsDirty, "corpus: an edit does not count: " + name);
                if (doc.Kind == DocumentKind.Sheet) before = [.. OfficeProbe.SteadyLines(session).Take(before.Count)]; // formulas may count the new line
                var target = F("edited-" + Path.ChangeExtension(name, OfficeFileTypes.Plain(doc.Kind).Extension()));
                Answer(target, 1);
                Check(await _w.SaveAsync(doc, saveAs: true) && !doc.IsDirty, $"corpus: {name}: not saved after an edit; {string.Join(" | ", DialogTexts().Concat(ToastTexts()))}");
                await CloseAll();
                var again = (OfficeDocument)(await Open(target)).Document;
                await again.Session!.FullyLoaded;
                var after = OfficeProbe.SteadyLines(again.Session);
                Check(after.Any(l => l.StartsWith(added, StringComparison.Ordinal)), $"corpus: {name}: the added line is not in the saved file ({after.Count} lines)");
                // on a slide the text it was added to need not be the last one that is read
                if (again.Kind == DocumentKind.Slides) after = [.. after.Where(static l => l != added)];
                var at = Enumerable.Range(0, Math.Min(before.Count, after.Count)).FirstOrDefault(i => before[i] != after[i], -1);
                Check(at < 0 || before[at].Length == 0, $"corpus: {name}: line {at} is different after saving: “{(at < 0 ? "" : before[at])}” → “{(at < 0 ? "" : after[at])}”");
            }
            catch (Exception ex)
            {
                Check(false, $"corpus: {name}: {ex.GetBaseException()}");
            }
            Log.Info($"selftest: {_part}: corpus {name}: shown after {shown} ms, edited, saved and opened again");
        }
        MainWindow.SaveDialogForTest = null;
        await CloseAll();
    }

    // ───────────── helpers ─────────────

    /// <summary>Saves; the question what the format of the file cannot hold is answered with yes.</summary>
    internal static async Task<bool> SaveAndAccept(OfficeDocument doc, string path)
    {
        var saving = doc.SaveToAsync(path);
        while (!saving.IsCompleted)
        {
            await PressIfShown(Loc.T("office.loss.go", doc.Type.Extension()));
            await Task.WhenAny(saving, Task.Delay(20));
        }
        return await saving;
    }

    /// <summary>Marks a document unsaved without changing it.</summary>
    internal static void KeepUnsaved(OfficeDocument doc) => doc.KeepMine();

    private static int Words(IEnumerable<string> lines) => lines.Sum(l => l.Split(' ', StringSplitOptions.RemoveEmptyEntries).Length);

    internal static void Append(OfficeDocument doc, string line) => OfficeProbe.Append(doc.Session!, line);

    internal static IReadOnlyList<string> Lines(OfficeDocument doc) => OfficeProbe.Lines(doc.Session);

    internal static string Encoding(string file, string part) => System.Text.Encoding.UTF8.GetString(OfficeFixtures.Parts(file)[part]);

    private static List<string> OpenTips() => [.. PresentationSource.CurrentSources.OfType<PresentationSource>().Select(p => p.RootVisual).OfType<DependencyObject>().SelectMany(Descendants<ToolTip>).Where(t => t.IsOpen)
        .Select(t => string.Join(" ", Texts(t).Concat(Descendants<FrameworkElement>(t).Select(System.Windows.Automation.AutomationProperties.GetName)).Append(t.Content as string ?? "").Where(x => !string.IsNullOrEmpty(x))))];

    /// <summary>Closes the context menus that are open; how many there were.</summary>
    internal static int CloseMenus()
    {
        var menus = PresentationSource.CurrentSources.OfType<PresentationSource>().Select(p => p.RootVisual).OfType<DependencyObject>().SelectMany(Descendants<ContextMenu>).Where(m => m.IsOpen).ToList();
        foreach (var m in menus) m.IsOpen = false;
        return menus.Count;
    }

    /// <summary>The program was torn away while the working copy was put in its place: the next start finds the unsaved text all the same.</summary>
    internal static async Task Interrupted(OfficeDocument doc)
    {
        await Backup(doc);
        var entry = SessionService.I.Capture().Documents.First(d => d.Id == doc.Id);
        foreach (var dataToo in new[] { true, false })
        {
            if (dataToo) File.Move(doc.Backup.DataFile, doc.Backup.DataFile + ".new", overwrite: true);
            File.Move(doc.Backup.NoteFile, doc.Backup.NoteFile + ".new", overwrite: true);
            var again = (OfficeDocument)SessionService.RestoreDocument(entry)!;
            await again.LoadAsync();
            Check(again is { IsDirty: true, State: OfficeState.Ready } && Lines(again).SequenceEqual(Lines(doc)), $"{doc.Title}: stopped between data and note ({(dataToo ? "none" : "data")} in place): {again.State} {again.Error}");
            Check(File.Exists(doc.Backup.DataFile) && File.Exists(doc.Backup.NoteFile) && !File.Exists(doc.Backup.NoteFile + ".new"), doc.Title + ": …and the pair is whole again");
        }
    }

    /// <summary>Writes the working copy now; it waits for a document that is still being read.</summary>
    internal static async Task Backup(OfficeDocument doc)
    {
        await doc.Session!.FullyLoaded;
        await doc.WriteBackupAsync();
    }

    internal static void RunEdit(string id) => _w.RunCommand(id);

    internal static void UndoAll(OfficeDocumentView v)
    {
        v.CommitEdit(saving: false);
        for (var i = 0; i < 100 && v.Content!.CanRun(OfficeCommandIds.Undo); i++) v.Content.Run(OfficeCommandIds.Undo);
        Check(!v.Content!.CanRun(OfficeCommandIds.Undo), "undo comes to an end");
    }

    internal static void Answer(string path, int filter) => MainWindow.SaveDialogForTest = (_, _) => (path, filter);

    internal static TabChip? Chip(Document doc) => _w.ViewOf(_w.Model.Groups.First(g => g.Tabs.Contains(doc)))?.ChipFor(doc);

    internal static async Task<OfficeDocumentView> Open(string path, Func<OfficeState, bool>? until = null)
    {
        _w.OpenFile(path);
        until ??= s => s == OfficeState.Ready;
        await Until(() => _w.ActiveView is OfficeDocumentView v && FileUtil.PathEquals(v.Document.FilePath, path) && until(((OfficeDocument)v.Document).State) && (v.Content is not null || ((OfficeDocument)v.Document).State != OfficeState.Ready), 15000);
        await Idle(30);
        return _w.ActiveView as OfficeDocumentView ?? throw new InvalidOperationException("no Office view for " + Path.GetFileName(path));
    }

    internal static async Task CloseAll()
    {
        for (var i = 0; i < 5 && _w.DialogLayer.IsOpen; i++)
        {
            if (!await PressIfShown(Loc.T("common.cancel")) && !await PressIfShown(Loc.T("external.keep")) && !await PressIfShown(Loc.T("external.keepInApp"))) break;
            await Task.Delay(250);
        }
        foreach (var g in _w.Model.Groups.ToList())
            foreach (var d in g.Tabs.Where(d => FileTypes.IsOffice(d.Kind) || d.FilePath?.StartsWith(_dir, StringComparison.OrdinalIgnoreCase) == true).ToList())
            {
                g.Remove(d);
                if (!Workspace.I.IsOpenAnywhere(d)) DocumentManager.I.Close(d);
            }
        foreach (var d in DocumentManager.I.Documents.OfType<OfficeDocument>().ToList()) DocumentManager.I.Close(d);
        if (_w.Model.ActiveGroup.Tabs.Count == 0) _w.NewTab();
        _w.Toasts.Clear();
        await Idle(60);
    }

    /// <summary>The folder watcher may report a change a moment after it was answered: no question stays open behind the test.</summary>
    internal static async Task AnswerLeftovers(bool keep = true)
    {
        await Task.Delay(450);
        for (var i = 0; i < 6; i++)
        {
            await Idle(50);
            if (!await PressIfShown(Loc.T(keep ? "external.keep" : "external.reload")) && !await PressIfShown(Loc.T("external.keepInApp"))) return;
            await Task.Delay(300);
        }
    }

    internal static IEnumerable<Button> Buttons() => Descendants<Button>(_w.DialogLayer).Where(b => b.IsVisible);

    internal static IEnumerable<string> DialogTexts() => Texts(_w.DialogLayer);

    internal static IEnumerable<string> ToastTexts() => Texts(_w.Toasts);

    internal static IEnumerable<string> Texts(DependencyObject root) => Descendants<TextBlock>(root).Select(t => t.Text).Concat(Descendants<TextBox>(root).Select(t => t.Text));

    internal static void Click(DependencyObject root, string text)
    {
        var button = Descendants<Button>(root).FirstOrDefault(b => b.IsVisible && Texts(b).Contains(text));
        Check(button is not null, "no button “" + text + "”");
        button?.RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent));
    }

    /// <summary>Buttons pressed already: a dialog that is fading out still has them.</summary>
    private static readonly HashSet<Button> Pressed = [];

    private static async Task<bool> PressIfShown(string text)
    {
        if (Buttons().LastOrDefault(b => b.Content as string == text && !Pressed.Contains(b)) is not { } button) return false;
        Pressed.Add(button);
        button.RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent));
        await Task.Delay(50);
        return true;
    }

    internal static async Task<bool> Press(string text)
    {
        for (var waited = 0; waited < 6000; waited += 50)
        {
            if (await PressIfShown(text)) return true;
            await Task.Delay(50);
        }
        return false;
    }

    internal static async Task<bool> Until(Func<bool> condition, int ms = 6000)
    {
        for (var waited = 0; waited < ms; waited += 40)
        {
            if (condition()) return true;
            await Task.Delay(40);
        }
        return condition();
    }

    internal static async Task Idle(int ms)
    {
        await Task.Delay(ms);
        await Task.WhenAny(_w.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ContextIdle).Task, Task.Delay(2000));
        _w.UpdateLayout();
    }

    internal static IEnumerable<T> Descendants<T>(DependencyObject root) where T : DependencyObject
    {
        for (var i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var child = VisualTreeHelper.GetChild(root, i);
            if (child is T t) yield return t;
            foreach (var d in Descendants<T>(child)) yield return d;
        }
    }
}
#endif
