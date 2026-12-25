#if DEBUG
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Core.Settings;
using BetterNotepad.Documents;
using BetterNotepad.Documents.Session;
using BetterNotepad.Modules.Info;
using BetterNotepad.Modules.Slides;
using BetterNotepad.UI;
using BetterNotepad.UI.Windows;
using static BetterNotepad.Modules.Office.OfficeSelfTest;

namespace BetterNotepad.Modules.Office;

/// <summary>
/// Debug self-test of the formats that are not Office Open XML: every one of them is saved, opened, edited, kept over a restart and a
/// crash, saved again and turned into an Office file; passwords, templates, names that lie, damaged files, the question about what a
/// format cannot hold, opening as text. BETTERNOTEPAD_FORMATS_PICTURES=&lt;folder&gt; writes pictures of the messages in three themes
/// and both languages. BETTERNOTEPAD_FORMATS_FOLDER=&lt;from&gt;|&lt;to&gt;|&lt;.rtf&gt; writes the Office files of a folder in another format.
/// BETTERNOTEPAD_FORMATS_CORPUS=&lt;folder&gt; takes every file there through opening, editing, saving, the Office format and back, and a restart.
/// </summary>
internal static class FormatsSelfTest
{
    private static readonly OfficeFileType[] Written = [.. Enum.GetValues<OfficeFileType>().Where(static t => t.IsForeign())];

    public static Task Run(MainWindow w, List<string> failures) => RunSteps(w, failures, "formats",
        [("there and back", ThereAndBack), ("restart", Restart), ("templates", Templates), ("password", Password), ("names that lie", NamesThatLie), ("damaged", Damaged), ("what is lost", Losses), ("charts", Charts), ("signature", Signed),
            ("changed by another program", ChangedOutside), ("as text", AsText), ("hidden tabs", HiddenTabs), ("pictures", Pictures), ("a folder", Folder), ("corpus", Corpus)]);

    private static void WriteOffice(DocumentKind kind, string path)
    {
        if (kind == DocumentKind.Word) OfficeFixtures.WriteDocx(path);
        else if (kind == DocumentKind.Sheet) OfficeFixtures.WriteXlsx(path);
        else SlidesFixtures.Write(path);
    }

    private static string Office(DocumentKind kind, string name)
    {
        var path = F(name + OfficeFileTypes.Plain(kind).Extension());
        WriteOffice(kind, path);
        return path;
    }

    private static OfficeFileType? Content(string path)
    {
        var source = OfficeSource.Read(path, OfficeFileType.Docx, OfficeBackup.NewCopyFile);
        return OfficeSniffer.IsZip(source.Head(4)) ? OfficePackages.TypeOf(source) : OfficeSniffer.TextFormat(source);
    }

    /// <summary>Saves; a question about losses is answered with yes.</summary>
    private static async Task<bool> Save(OfficeDocument doc, string? path = null)
    {
        if (path is not null) MainWindow.SaveDialogForTest = (_, _) => (path, 1);
        var saving = _w.SaveAsync(doc, saveAs: path is not null);
        for (var i = 0; i < 1500 && !saving.IsCompleted; i++)
        {
            await PressGo();
            await Task.Delay(20);
        }
        MainWindow.SaveDialogForTest = null;
        return saving.IsCompleted && await saving;
    }

    private static readonly HashSet<Button> Gone = [];

    private static async Task PressGo()
    {
        var go = Written.Select(static t => Loc.T("office.loss.go", t.Extension())).ToHashSet();
        if (Buttons().LastOrDefault(b => b.Content is string s && go.Contains(s) && !Gone.Contains(b)) is not { } button) return;
        Gone.Add(button);
        Questions.AddRange(DialogTexts().Where(static t => t.Contains(':', StringComparison.Ordinal)));
        button.RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent));
        await Task.Delay(30);
    }

    /// <summary>A file of the format with the content of the usual test document.</summary>
    private static async Task<string> Make(OfficeFileType type, string name)
    {
        var doc = (OfficeDocument)(await Open(Office(type.Kind(), "from-" + name))).Document;
        var path = F(name + type.Extension());
        Check(await Save(doc, path), $"{type}: saved as {Path.GetFileName(path)}");
        await _w.CloseTabAsync(_w.Model.ActiveGroup, doc);
        return path;
    }

    private static async Task<OfficeDocument> OpenItself(string path)
    {
        _w.OpenFile(path, itself: true);
        await Until(() => _w.ActiveView is OfficeDocumentView { Content: not null } v && FileUtil.PathEquals(v.Document.FilePath, path), 15000);
        return (OfficeDocument)_w.ActiveDocument!;
    }

    private static async Task ThereAndBack()
    {
        foreach (var type in Written)
        {
            var doc = (OfficeDocument)(await Open(Office(type.Kind(), "report"))).Document;
            var lines = Lines(doc);
            Append(doc, "Zażółć gęślą jaźń");
            var path = F("report" + type.Extension());
            var (_, filter, _) = doc.SaveAsDialog();
            Check(type.IsText() && type != OfficeFileType.Rtf || filter.Contains("*" + type.Extension()), $"{type} is offered: {filter}");
            if (type is OfficeFileType.Fodt or OfficeFileType.Fods or OfficeFileType.Fodp)
            {
                // flat XML is not offered, only kept: made from the package format by its converter
                var office = await Task.Run(() => File.ReadAllBytes(doc.FilePath!));
                await File.WriteAllBytesAsync(path, await Task.Run(() => OfficeEngines.Converter!.Write(office, type, null, default).Bytes));
                await Backup(doc);
                await CloseAll();
            }
            else
            {
                Check(await Save(doc, path) && FileUtil.PathEquals(doc.FilePath, path) && doc is { IsDirty: false, MustSaveAs: false } && doc.Type == type, $"{type}: save as: {doc.FilePath}, dirty {doc.IsDirty}");
                lines = Lines(doc);
                Append(doc, "one more");
                Check(await Save(doc) && !doc.IsDirty, $"{type}: Ctrl+S goes on saving it");
                lines = Lines(doc);
                await _w.CloseTabAsync(_w.Model.ActiveGroup, doc);
            }
            Check(Content(path) == type, $"{type}: the file is what its name says: {Content(path)}");

            var bytes = File.ReadAllBytes(path);
            doc = await OpenItself(path);
            Check(doc is { State: OfficeState.Ready, IsDirty: false, MustSaveAs: false } && doc.Kind == type.Kind(), $"{type}: opens: {doc.State} {doc.Error}, dirty {doc.IsDirty}");
            if (doc.State != OfficeState.Ready) continue;
            Check(Lines(doc).SequenceEqual(lines), $"{type}: the same content: {string.Join(" | ", Lines(doc))} instead of {string.Join(" | ", lines)}");
            Check(await Save(doc) && File.ReadAllBytes(path).AsSpan().SequenceEqual(bytes), $"{type}: an untouched file is not written again");
            Append(doc, "edited");
            Check(await Save(doc) && Content(path) == type && !File.ReadAllBytes(path).AsSpan().SequenceEqual(bytes), $"{type}: saved in its own format");
            lines = Lines(doc);
            var office2 = F("back-" + type + OfficeFileTypes.Plain(type.Kind()).Extension());
            Check(await Save(doc, office2) && Content(office2) == OfficeFileTypes.Plain(type.Kind()), $"{type}: saved as an Office file");
            Check(!OfficeFixtures.Parts(office2).Keys.Any(static k => k.StartsWith("foreign/", StringComparison.Ordinal)), $"{type}: nothing of the other format is left in it");
            await _w.CloseTabAsync(_w.Model.ActiveGroup, doc);
            doc = (OfficeDocument)(await Open(office2)).Document;
            Check(Lines(doc).SequenceEqual(lines), $"{type}: …with the same content");
            await CloseAll();
        }
    }

    private static async Task Restart()
    {
        foreach (var type in new[] { OfficeFileType.Rtf, OfficeFileType.Odt, OfficeFileType.Ods, OfficeFileType.Odp, OfficeFileType.Fodt })
        {
            var path = type == OfficeFileType.Fodt ? F("report.fodt") : await Make(type, "restart");
            var doc = await OpenItself(path);
            Append(doc, "unsaved");
            await Backup(doc);
            var again = (OfficeDocument)SessionService.RestoreDocument(SessionService.I.Capture().Documents.First(d => d.Id == doc.Id))!;
            await again.LoadAsync();
            Check(again is { IsDirty: true, MustSaveAs: false, State: OfficeState.Ready } && again.Type == type && Lines(again).SequenceEqual(Lines(doc)), $"{type}: after a restart unsaved and still {again.Type}: {again.State} {again.Error}");
            Check(!again.DiskDiffers(out _), $"{type}: …the file is known unchanged");
            await Interrupted(doc);
            Check(await Save(doc) && Content(path) == type, $"{type}: …and saved in its own format");
            await CloseAll();
        }
    }

    private static async Task Templates()
    {
        OfficeFixtures.WriteDocx(F("letter.dotx"), main: "template.main+xml");
        OfficeFixtures.WriteOldXls(F("old.xlt"));
        foreach (var (path, title) in new[]
        {
            (F("letter.dotx"), "new document 1.docx"), (F("old.xlt"), "new sheet 1.xlsx"), (await Make(OfficeFileType.Ott, "letter"), "new document 1.odt"), (await Make(OfficeFileType.Ots, "table"), "new sheet 1.ods"),
            (await Make(OfficeFileType.Otp, "deck"), "new presentation 1.odp"),
        })
        {
            var name = Path.GetFileName(path);
            var bytes = File.ReadAllBytes(path);
            _w.OpenFile(path);
            Check(await Until(() => _w.ActiveView is OfficeDocumentView { Content: not null } v && FileUtil.PathEquals(v.Document.MadeFrom, path), 15000), name + " makes a new document");
            if (_w.ActiveDocument is not OfficeDocument { IsUntitled: true } made) continue;
            Check(made is { IsDirty: false } && made.Title == title && Lines(made).Count > 0, $"{name}: “{made.Title}”, {Lines(made).Count} lines, dirty {made.IsDirty}");
            Append(made, "mine");
            await Backup(made);
            var again = (OfficeDocument)SessionService.RestoreDocument(SessionService.I.Capture().Documents.First(d => d.Id == made.Id))!;
            await again.LoadAsync();
            Check(again.Title == title && Lines(again).Contains("mine"), $"{name}: after a restart “{again.Title}” with the edit");
            string? suggested = null;
            var target = F("made-from-" + name + Path.GetExtension(title));
            MainWindow.SaveDialogForTest = (n, _) =>
            {
                suggested = n;
                return (target, 1);
            };
            var saving = _w.SaveAsync(made);
            for (var i = 0; i < 1500 && !saving.IsCompleted; i++)
            {
                await PressGo();
                await Task.Delay(20);
            }
            Check(await saving && suggested == title && Content(target) == OfficeFileTypes.FromName(title), $"{name}: saved as an ordinary document: {suggested}, {Content(target)}");
            Check(File.ReadAllBytes(path).AsSpan().SequenceEqual(bytes), name + " itself is untouched");
            await CloseAll();
        }
        // the template itself: edited in its own format, an old one as the new template type
        _w.OpenFile(F("letter.ott"));
        await Until(() => _w.ActiveView is OfficeDocumentView { Content: not null }, 15000);
        Descendants<Button>(_w.Toasts).FirstOrDefault(static b => b.Content as string == Loc.T("office.fromTemplate.edit"))?.RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent));
        Check(await Until(() => _w.ActiveView is OfficeDocumentView { Content: not null } v && FileUtil.PathEquals(v.Document.FilePath, F("letter.ott")), 15000), "“Edit the template” opens it");
        var itself = (OfficeDocument)_w.ActiveDocument!;
        Append(itself, "in the template");
        Check(await Save(itself) && Content(F("letter.ott")) == OfficeFileType.Ott, "…and it stays a template");
        var old = await OpenItself(F("old.xlt"));
        Check(old.MustSaveAs && old.SaveAsDialog().FileName == "old.xltx", "an old template is saved as " + old.SaveAsDialog().FileName);
        // a template that was open in a tab before stays what it was
        var entry = SessionService.I.Capture().Documents.First(d => d.Id == itself.Id);
        Check(SessionService.RestoreDocument(entry) is OfficeDocument { IsUntitled: false, MadeFrom: null }, "a tab with the template itself comes back as that");
    }

    private static async Task Password()
    {
        const string password = "zażółć 1";
        var package = File.ReadAllBytes(Office(DocumentKind.Word, "plain"));
        await Task.Run(() => File.WriteAllBytes(F("secret.odt"), OfficeEngines.Converter!.Write(package, OfficeFileType.Odt, password, default).Bytes));
        _w.OpenFile(F("secret.odt"));
        Check(await Until(() => _w.ActiveView is OfficeDocumentView { Prompt: not null }, 15000), "a protected .odt asks for its password");
        if (_w.ActiveView is not OfficeDocumentView { Prompt: not null } v) return;
        var doc = (OfficeDocument)v.Document;
        v.Prompt.SetPassword("wrong");
        Check(await Press(Loc.T("pdf.pw.open")) && await Until(() => v.Prompt?.ErrorShown == true, 15000), "a wrong password: said in the dialog");
        v.Prompt!.SetPassword(password);
        Click(_w.DialogLayer, Loc.T("pdf.pw.open")); // (the same button of the same dialog)
        Check(await Until(() => doc.State == OfficeState.Ready && v.Content is not null, 15000) && Lines(doc).SequenceEqual(OfficeFixtures.Letter), "the right one opens it");
        Append(doc, "secret line");
        await Backup(doc);
        Check(OfficeSniffer.IsCompound(File.ReadAllBytes(doc.Backup.DataFile)), "the working copy is encrypted");
        Check(await Save(doc), "saved");
        var wrong = await Task.Run(() => Assert(() => OfficeEngines.Converter!.Convert(OfficeSource.FromBytes(File.ReadAllBytes(F("secret.odt")), OfficeFileType.Odt), OfficeFileType.Odt, null, default)));
        Check(wrong is OfficePasswordException, "…and still protected: " + wrong?.GetType().Name);
        Check(!doc.TryRelease() || doc.State == OfficeState.Ready, "nothing readable is left on disk for a hidden tab");

        // a password goes with the document into another format, and is lost, with a question, where there is no place for it
        MainWindow.SaveDialogForTest = (_, _) => (F("open.rtf"), 1);
        var saving = _w.SaveAsync(doc, saveAs: true);
        Check(await Until(() => DialogTexts().Any(t => t.Contains(Loc.T("office.loss.Password"))), 15000), "RTF has no password: asked before saving: " + string.Join(" | ", DialogTexts()));
        Check(await Press(Loc.T("common.cancel")) && !await saving && !File.Exists(F("open.rtf")) && FileUtil.PathEquals(doc.FilePath, F("secret.odt")) && doc.IsProtected, "cancelled: nothing written, still protected");
        Check(await Save(doc, F("secret.docx")) && OfficeSniffer.IsCompound(File.ReadAllBytes(F("secret.docx"))), "as a .docx it is protected too");
        Check(await Save(doc, F("open.rtf")) && !doc.IsProtected && Content(F("open.rtf")) == OfficeFileType.Rtf, "as .rtf after the question: not any more");
    }

    private static Exception? Assert(Action action)
    {
        try
        {
            action();
            return null;
        }
        catch (Exception ex)
        {
            return ex;
        }
    }

    private static async Task NamesThatLie()
    {
        var rtf = await Make(OfficeFileType.Rtf, "real");
        var odt = await Make(OfficeFileType.Odt, "real");
        var ods = await Make(OfficeFileType.Ods, "real");
        File.Copy(rtf, F("rtf-inside.doc"), overwrite: true);
        File.Copy(odt, F("odt-inside.docx"), overwrite: true);
        File.Copy(Office(DocumentKind.Word, "docx"), F("docx-inside.rtf"), overwrite: true);
        File.Copy(F("report.fodt"), F("flat-inside.odt"), overwrite: true);
        File.Copy(ods, F("ods-inside.odt"), overwrite: true);
        OfficeFixtures.WriteOldXls(F("xls-inside.xlsb"));
        foreach (var (name, saveAs) in new[] { ("rtf-inside.doc", true), ("odt-inside.docx", true), ("docx-inside.rtf", false), ("flat-inside.odt", false), ("xls-inside.xlsb", true) })
        {
            var doc = await OpenItself(F(name));
            Check(doc is { State: OfficeState.Ready, IsDirty: false } && doc.MustSaveAs == saveAs, $"{name}: {doc.State} {doc.Error}, asks for a new name: {doc.MustSaveAs}");
        }
        var rich = (OfficeDocument)DocumentManager.I.FindByPath(F("docx-inside.rtf"))!;
        Append(rich, "x");
        Check(await Save(rich) && Content(F("docx-inside.rtf")) == OfficeFileType.Rtf, "a .rtf that was a docx becomes what its name says");
        await Open(F("ods-inside.odt"), static s => s == OfficeState.Failed);
        Check(_w.ActiveDocument is OfficeDocument { Error: OfficeOpenError.WrongContent }, "a sheet called .odt is refused, as a workbook called .docx is");
    }

    private static async Task Damaged()
    {
        var random = new Random(5);
        foreach (var type in Written)
        {
            var good = File.ReadAllBytes(F("report" + type.Extension()));
            File.WriteAllBytes(F("half" + type.Extension()), good[..(good.Length / 2)]);
            File.WriteAllText(F("text" + type.Extension()), "just a few words");
            File.WriteAllBytes(F("empty" + type.Extension()), []);
            File.WriteAllBytes(F("noise" + type.Extension()), [.. Enumerable.Range(0, 3000).Select(_ => (byte)random.Next(256))]);
            foreach (var name in new[] { "half", "text", "noise", "empty" })
            {
                _w.OpenFile(F(name + type.Extension()), itself: true);
                Check(await Until(() => _w.ActiveDocument is OfficeDocument { State: OfficeState.Failed or OfficeState.Ready }, 20000), $"{name}{type.Extension()}: comes to an end");
                var doc = (OfficeDocument)_w.ActiveDocument!;
                // (half an RTF or XML file may still have its beginning to show)
                if (name == "empty") Check(doc is { State: OfficeState.Ready, IsDirty: false }, $"empty{type.Extension()} is a new document: {doc.State} {doc.Error}");
                else if (name != "half") Check(doc is { State: OfficeState.Failed, Error: OfficeOpenError.WrongContent }, $"{name}{type.Extension()}: {doc.State} {doc.Error}");
                if (name == "text") Check(_w.ActiveView is OfficeDocumentView { FailureCard: { } card } && Texts(card).Contains(Loc.T("cmd.office.openAsText")), $"{name}{type.Extension()}: can be opened as text");
            }
            await CloseAll();
        }
        OfficeFixtures.WriteXlsx(F("fake.xlsb"));
        Check((await OpenItself(F("fake.xlsb"))) is { State: OfficeState.Ready, MustSaveAs: true }, "an xlsx called .xlsb opens, and is saved as .xlsx");
    }

    private static async Task Losses()
    {
        foreach (var kind in Enum.GetNames<BetterNotepad.Office.Formats.LossKind>())
            Check(Loc.T("office.loss." + kind) != "office.loss." + kind, $"{kind} has a name to show");
        // (the password is the one thing that is lost for certain, whatever the converters learn)
        var package = File.ReadAllBytes(Office(DocumentKind.Word, "locked"));
        await Task.Run(() => File.WriteAllBytes(F("locked.docx"), OfficeEngines.Converter!.Protect(package, "a")));
        _w.OpenFile(F("locked.docx"));
        await Until(() => _w.ActiveView is OfficeDocumentView { Prompt: not null });
        if (_w.ActiveView is not OfficeDocumentView { Prompt: { } prompt } v) return;
        prompt.SetPassword("a");
        await Press(Loc.T("pdf.pw.open"));
        var doc = (OfficeDocument)v.Document;
        await Until(() => doc.State == OfficeState.Ready && v.Content is not null);
        await Until(() => !_w.DialogLayer.IsOpen);

        // the Office format instead
        var asked = 0;
        MainWindow.SaveDialogForTest = (n, _) => asked++ == 0 ? (F("lost.rtf"), 5) : (F("kept" + Path.GetExtension(n)), 1);
        var saving = _w.SaveAsync(doc, saveAs: true);
        Check(await Press(Loc.T("office.loss.office", ".docx")), "the Office format is offered");
        Check(await saving && asked == 2 && !File.Exists(F("lost.rtf")) && FileUtil.PathEquals(doc.FilePath, F("kept.docx")), $"taken: another name is asked for, and only that file is written: {doc.FilePath}");
        MainWindow.SaveDialogForTest = null;

        // yes, and never again
        await Until(() => !_w.DialogLayer.IsOpen);
        MainWindow.SaveDialogForTest = (_, _) => (F("lost.rtf"), 5);
        saving = _w.SaveAsync(doc, saveAs: true);
        await Until(() => Descendants<CheckBox>(_w.DialogLayer).Any(static c => c.Uid == "loss.never"), 15000);
        Descendants<CheckBox>(_w.DialogLayer).Last(static c => c.Uid == "loss.never").IsChecked = true;
        Check(await Press(Loc.T("office.loss.go", ".rtf")) && await saving && File.Exists(F("lost.rtf")), "saved after the question");
        Check(FileStateStore.I.Get(F("lost.rtf")).KeepFormat, "the answer is kept with the file");
        _w.Rename(doc, "renamed.rtf");
        Check(FileStateStore.I.Get(F("renamed.rtf")).KeepFormat && !FileStateStore.I.Get(F("lost.rtf")).KeepFormat, "…and goes with it to its new name");
        MainWindow.SaveDialogForTest = null;
    }

    /// <summary>A chart has no place in RTF: the converter process paints it.</summary>
    private static async Task Charts()
    {
        const string main = "http://schemas.openxmlformats.org/drawingml/2006/main", chart = "http://schemas.openxmlformats.org/drawingml/2006/chart", rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var path = Office(DocumentKind.Word, "chart");
        using (var zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Update))
        {
            using (var to = new StreamWriter(zip.CreateEntry("word/charts/chart1.xml").Open()))
                to.Write($"<c:chartSpace xmlns:c=\"{chart}\" xmlns:a=\"{main}\"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val=\"col\"/><c:grouping val=\"clustered\"/><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/>"
                    + "<c:val><c:numLit><c:ptCount val=\"3\"/><c:pt idx=\"0\"><c:v>3</c:v></c:pt><c:pt idx=\"1\"><c:v>5</c:v></c:pt><c:pt idx=\"2\"><c:v>4</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val=\"1\"/><c:axId val=\"2\"/></c:barChart>"
                    + "<c:catAx><c:axId val=\"1\"/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/></c:catAx><c:valAx><c:axId val=\"2\"/><c:axPos val=\"l\"/><c:crossAx val=\"1\"/></c:valAx></c:plotArea></c:chart></c:chartSpace>");
            Change(zip, "[Content_Types].xml", "</Types>", "<Override PartName=\"/word/charts/chart1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/></Types>");
            if (zip.GetEntry("word/_rels/document.xml.rels") is null)
                using (var to = new StreamWriter(zip.CreateEntry("word/_rels/document.xml.rels").Open())) to.Write("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>");
            Change(zip, "word/_rels/document.xml.rels", "</Relationships>", $"<Relationship Id=\"rIdChart\" Type=\"{rels}/chart\" Target=\"charts/chart1.xml\"/></Relationships>");
            Change(zip, "word/document.xml", "<w:body>", $"<w:body><w:p><w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"><wp:extent cx=\"2540000\" cy=\"1270000\"/><wp:docPr id=\"9\" name=\"c\"/>"
                + $"<a:graphic xmlns:a=\"{main}\"><a:graphicData uri=\"{chart}\"><c:chart xmlns:c=\"{chart}\" xmlns:r=\"{rels}\" r:id=\"rIdChart\"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>");
        }
        var package = File.ReadAllBytes(path);
        var made = await Task.Run(() => OfficeEngines.Converter!.Write(package, OfficeFileType.Rtf, null, default));
        var rtf = System.Text.Encoding.ASCII.GetString(made.Bytes);
        Check(made.Losses.Contains(nameof(BetterNotepad.Office.Formats.LossKind.DrawnAsPictures)) && rtf.Contains("\\pngblip", StringComparison.Ordinal) && rtf.Contains("\\picwgoal4000\\pichgoal2000", StringComparison.Ordinal),
            $"a chart goes into RTF as a picture: {string.Join(", ", made.Losses)}");

        static void Change(System.IO.Compression.ZipArchive zip, string part, string old, string now)
        {
            string text;
            using (var from = new StreamReader(zip.GetEntry(part)!.Open())) text = from.ReadToEnd();
            zip.GetEntry(part)!.Delete();
            using var to = new StreamWriter(zip.CreateEntry(part).Open());
            to.Write(text.Replace(old, now, StringComparison.Ordinal));
        }
    }

    /// <summary>A document with a digital signature (its parts, not a valid one).</summary>
    private static void WriteSigned(string path)
    {
        const string rels = "http://schemas.openxmlformats.org/package/2006/relationships";
        OfficeFixtures.WriteDocx(path);
        using (var zip = System.IO.Compression.ZipFile.Open(path, System.IO.Compression.ZipArchiveMode.Update))
        {
            using (var to = new StreamWriter(zip.CreateEntry("_xmlsignatures/origin.sigs").Open())) to.Write(" ");
            string text;
            using (var from = new StreamReader(zip.GetEntry("_rels/.rels")!.Open())) text = from.ReadToEnd();
            zip.GetEntry("_rels/.rels")!.Delete();
            using var back = new StreamWriter(zip.CreateEntry("_rels/.rels").Open());
            back.Write(text.Replace("</Relationships>", $"<Relationship Id=\"rIdSig\" Type=\"{rels}/digital-signature/origin\" Target=\"_xmlsignatures/origin.sigs\"/></Relationships>", StringComparison.Ordinal));
        }
    }

    /// <summary>The signature of a file is for what it was: one question before it is written over, then it is gone.</summary>
    private static async Task Signed()
    {
        var path = F("signed.docx");
        WriteSigned(path);
        var before = File.ReadAllBytes(path);
        var doc = (OfficeDocument)(await Open(path)).Document;
        Append(doc, "changed");
        var saving = _w.SaveAsync(doc);
        Check(await Press(Loc.T("common.cancel")) && !await saving && File.ReadAllBytes(path).AsSpan().SequenceEqual(before) && doc.IsDirty, "a signed file: asked first, cancel leaves it as it is");
        await Until(() => !_w.DialogLayer.IsOpen);
        saving = _w.SaveAsync(doc);
        Check(await Press(Loc.T("office.signed.save")) && await saving, "…saved after yes");
        var parts = OfficeFixtures.Parts(path);
        Check(!parts.Keys.Any(static k => k.StartsWith("_xmlsignatures", StringComparison.Ordinal)) && !System.Text.Encoding.UTF8.GetString(parts["_rels/.rels"]).Contains("digital-signature", StringComparison.Ordinal), "…without the signature");
        Check(await Until(() => !_w.DialogLayer.IsOpen), "…the question is gone");
        Append(doc, "again");
        var second = _w.SaveAsync(doc);
        Check(await Until(() => second.IsCompleted) && await second && !_w.DialogLayer.IsOpen, "…and not asked again");
        Check(!OfficeFixtures.Parts(path).Keys.Any(static k => k.StartsWith("_xmlsignatures", StringComparison.Ordinal)), "…and it does not come back");
    }

    private static async Task Corpus()
    {
        if (Environment.GetEnvironmentVariable("BETTERNOTEPAD_FORMATS_CORPUS") is not { Length: > 0 } folder) return;
        var pictures = Environment.GetEnvironmentVariable("BETTERNOTEPAD_FORMATS_PICTURES");
        Questions.Clear();
        foreach (var from in Directory.GetFiles(folder).Order(StringComparer.Ordinal))
        {
            var name = Path.GetFileName(from);
            var path = F(name);
            File.Copy(from, path, overwrite: true);
            var time = System.Diagnostics.Stopwatch.StartNew();
            var doc = await OpenItself(path);
            var type = OfficeFileTypes.FromName(path)!.Value;
            Check(doc is { State: OfficeState.Ready, IsDirty: false }, $"{name}: opens: {doc.State} {doc.Error}, dirty {doc.IsDirty}");
            if (doc.State != OfficeState.Ready)
            {
                await CloseAll();
                continue;
            }
            await doc.Session!.FullyLoaded;
            var opened = time.ElapsedMilliseconds;
            Check(Lines(doc).Any(static l => l.Length > 0), $"{name}: shows something");
            if (pictures is { Length: > 0 })
            {
                await Idle(600);
                await Shot(pictures, "file-" + name.Replace('.', '-'));
                // the other sheets as well
                for (var sheet = 2; sheet <= 4 && type.Kind() == DocumentKind.Sheet; sheet++)
                {
                    _w.RunCommand("sheet.nextSheet");
                    await Idle(400);
                    await Shot(pictures, $"file-{name.Replace('.', '-')}-sheet{sheet}");
                }
            }
            Append(doc, "written here");
            var lines = Lines(doc);

            // unsaved over a restart
            await Backup(doc);
            var again = (OfficeDocument)SessionService.RestoreDocument(SessionService.I.Capture().Documents.First(d => d.Id == doc.Id))!;
            await again.LoadAsync();
            Same(name, "after a restart", lines, again);

            // its own format, or the Office one where it is only read
            var plain = OfficeFileTypes.Plain(type.Kind());
            var own = type.IsForeign();
            var kept = own ? path : F("kept-" + Path.GetFileNameWithoutExtension(name) + plain.Extension());
            Check(await Save(doc, own ? null : kept), $"{name}: saved");
            Check(Content(kept) == (own ? type : plain), $"{name}: is {Content(kept)} afterwards");
            await _w.CloseTabAsync(_w.Model.ActiveGroup, doc);
            doc = await OpenItself(kept);
            Same(name, "opened again", lines, doc);

            // as an Office file and back
            if (own)
            {
                var office = F("office-" + Path.GetFileNameWithoutExtension(name) + plain.Extension());
                Check(await Save(doc, office), $"{name}: saved as {plain}");
                await _w.CloseTabAsync(_w.Model.ActiveGroup, doc);
                doc = await OpenItself(office);
                Same(name, $"as {plain}", lines, doc);
                if (type is not (OfficeFileType.Fodt or OfficeFileType.Fods or OfficeFileType.Fodp))
                {
                    var back = F("back-" + name);
                    Check(await Save(doc, back), $"{name}: and back");
                    await _w.CloseTabAsync(_w.Model.ActiveGroup, doc);
                    Same(name, "and back", lines, await OpenItself(back));
                }
            }
            Log.Info($"selftest: corpus: {name}: open {opened} ms, all {time.ElapsedMilliseconds} ms, {lines.Count} lines; asked: {string.Join(" / ", Questions)}");
            Questions.Clear();
            await CloseAll();
        }

        static void Same(string name, string when, IReadOnlyList<string> lines, OfficeDocument doc)
        {
            var now = Lines(doc);
            var at = Enumerable.Range(0, Math.Max(lines.Count, now.Count)).FirstOrDefault(i => i >= lines.Count || i >= now.Count || lines[i] != now[i], -1);
            Check(doc.State == OfficeState.Ready && at < 0, $"{name}: {when}: {doc.State} {doc.Error}, {now.Count} lines of {lines.Count}, first difference at {at}: “{(at >= 0 && at < now.Count ? now[at] : "")}” instead of “{(at >= 0 && at < lines.Count ? lines[at] : "")}”");
        }
    }

    /// <summary>What the question about losses said, for the log.</summary>
    private static readonly List<string> Questions = [];

    private static async Task Folder()
    {
        if (Environment.GetEnvironmentVariable("BETTERNOTEPAD_FORMATS_FOLDER")?.Split('|') is not [var from, var to, var extension]) return;
        var type = Written.First(t => t.Extension() == extension);
        foreach (var file in Directory.GetFiles(from, "*" + OfficeFileTypes.Plain(type.Kind()).Extension()))
        {
            var package = File.ReadAllBytes(file);
            var made = await Task.Run(() => OfficeEngines.Converter!.Write(package, type, null, default));
            File.WriteAllBytes(Path.Combine(to, Path.ChangeExtension(Path.GetFileName(file), extension)), made.Bytes);
        }
    }

    private static async Task ChangedOutside()
    {
        var path = await Make(OfficeFileType.Odt, "outside");
        var other = File.ReadAllBytes(F("report.odt"));
        var doc = await OpenItself(path);
        var before = Lines(doc).Count;
        File.WriteAllBytes(path, other);
        File.SetLastWriteTimeUtc(path, DateTime.UtcNow.AddMinutes(3));
        _w.CheckExternalChanges([doc]);
        Check(await Until(() => Lines(doc).Count > before, 15000) && doc is { IsDirty: false, State: OfficeState.Ready }, "a file changed by another program is read again");
        File.WriteAllText(OfficeFileTypes.LibreOfficeLock(path), ",tester;");
        await doc.ReloadAsync();
        Check(doc.HeldBy == "LibreOffice", "open in LibreOffice: said so: " + doc.HeldBy);
        File.Delete(OfficeFileTypes.LibreOfficeLock(path));
    }

    private static async Task AsText()
    {
        foreach (var name in new[] { "report.rtf", "report.fodt", "report.fods", "report.fodp" })
        {
            var doc = await OpenItself(F(name));
            Check(MainWindow.CanOpenAsText(doc), name + " can be opened as text");
            _w.RunCommand("office.openAsText");
            Check(await Until(() => _w.ActiveDocument is TextDocument { IsLoaded: true }) && _w.ActiveDocument is TextDocument t && FileUtil.PathEquals(t.FilePath, F(name)) && t.Buffer.TextLength > 20, name + " as text");
            if (_w.ActiveDocument is not TextDocument text) continue;
            var entry = SessionService.I.Capture().Documents.First(d => d.Id == text.Id);
            Check(entry.AsText && SessionService.RestoreDocument(entry) is TextDocument, name + ": still text after a restart");
            Check(SessionService.RestoreDocument(entry with { AsText = false }) is OfficeDocument, name + ": open since an earlier version, it is a document now");
            text.Buffer.Insert(0, " ");
            _w.RunCommand("office.openAsDocument");
            Check(_w.ActiveDocument == text, name + ": not with unsaved changes");
            text.Buffer.UndoStack.Undo();
            _w.RunCommand("office.openAsDocument");
            Check(await Until(() => _w.ActiveView is OfficeDocumentView { Content: not null }, 15000), name + " as a document again");
            await CloseAll();
        }
        Check(!MainWindow.CanOpenAsText(await OpenItself(F("report.odt"))), "a .odt is no text");
    }

    private static async Task HiddenTabs()
    {
        var doc = await OpenItself(F("report.odt"));
        var lines = Lines(doc);
        _w.NewTab();
        await Idle(100);
        File.Move(F("report.odt"), F("moved.odt"));
        Check(doc.TryRelease() && doc.State == OfficeState.NotLoaded, "a hidden tab lets go of its document");
        _w.Model.ActiveGroup.Active = doc;
        // (a file that is gone counts as not saved as soon as the watcher sees it; the document must have no changes of its own)
        Check(await Until(() => doc.State == OfficeState.Ready, 15000) && Lines(doc).SequenceEqual(lines) && doc is { MustSaveAs: false, HasOwnChanges: false }, $"…and has it again when it is shown, without the file: {doc.State} {doc.Error}, changed {doc.HasOwnChanges}, must save as {doc.MustSaveAs}: {string.Join(" | ", Lines(doc))} instead of {string.Join(" | ", lines)}");
        File.Move(F("moved.odt"), F("report.odt"));
    }

    private static async Task Pictures()
    {
        if (Environment.GetEnvironmentVariable("BETTERNOTEPAD_FORMATS_PICTURES") is not { Length: > 0 } folder) return;
        Directory.CreateDirectory(folder);
        var look = SettingsService.I.Get<AppearanceSettings>();
        var theme = look.Theme;
        foreach (var name in new[] { "aurora", "graphite", "daylight" })
            foreach (var language in new[] { "pl", "en" })
            {
                (look.Theme, look.Language) = (name, language);
                await CloseAll();
                var tag = $"{name}-{language}";
                var doc = await OpenItself(F("report.odt"));
                await Idle(500);
                Append(doc, "x");
                var asking = doc.AskLossesForTest(F("report.odt"), OfficeFileType.Odt, ["CommentReplies"], []);
                await Shot(folder, "question-" + tag);
                await Press(Loc.T("common.cancel"));
                await asking;
                await Until(() => !_w.DialogLayer.IsOpen);
                asking = doc.AskLossesForTest(F("report.odt"), OfficeFileType.Odt, ["Macros", "EmbeddedObjects", "SmartArt", "TextEffects", "PageBorders"], ["Signatures", "Bibliography", "MailMerge", "TrackedChanges"]);
                await Shot(folder, "question-long-" + tag);
                await Press(Loc.T("common.cancel"));
                await asking;
                await Until(() => !_w.DialogLayer.IsOpen);
                await doc.ReloadAsync();
                doc = await OpenItself(F("report.ods"));
                await Idle(500);
                asking = doc.AskLossesForTest(F("report.ods"), OfficeFileType.Ods, ["ProtectionPassword", "TableStyles", "Slicers", "PivotTables", "CellStyles"], []);
                await Shot(folder, "question-ods-" + tag);
                await Press(Loc.T("common.cancel"));
                await asking;
                await Until(() => !_w.DialogLayer.IsOpen);
                WriteSigned(F("signed-picture.docx"));
                doc = await OpenItself(F("signed-picture.docx"));
                Append(doc, "x");
                var saving = _w.SaveAsync(doc);
                await Shot(folder, "question-signed-" + tag);
                await Press(Loc.T("common.cancel"));
                await saving;
                await Until(() => !_w.DialogLayer.IsOpen);
                await doc.ReloadAsync();
                // clearing what the file says about itself, with the sentence about its signature
                _w.RunCommand("office.info");
                var panel = ((OfficeDocumentView)_w.ActiveView!).InfoPanel;
                await Until(() => panel.View?.MetadataReady == true);
                await Idle(500);
                Check(await PressIn(panel, Loc.T("info.strip")), "“Clear metadata” is there");
                await Shot(folder, "clear-metadata-" + tag);
                Check(DialogTexts().Any(static t => t.Contains(Loc.T("info.stripSigned"), StringComparison.Ordinal)), "clearing the metadata of a signed file says what happens to the signature");
                await Press(Loc.T("info.cancel"));
                await Until(() => !_w.DialogLayer.IsOpen);
                _w.RunCommand("office.info");
                UI.SettingsPage.Show(_w, UI.SettingsPageIds.About);
                await Idle(700);
                if (UI.SettingsPage.For(_w) is { } about)
                {
                    await Shot(folder, "about-" + tag);
                    UI.SettingsSelfTest.RenderContent(about, Path.Combine(folder, $"whats-new-{tag}.png"));
                    about.Close();
                }
                await Until(() => UI.SettingsPage.For(_w) is null);
                _w.OpenFile(F("letter.ott"));
                await Until(() => _w.ActiveView is OfficeDocumentView { Content: not null }, 15000);
                await Shot(folder, "template-" + tag);
                _w.OpenFile(F("text.rtf"));
                await Until(() => _w.ActiveView is OfficeDocumentView { FailureCard: not null }, 15000);
                await Shot(folder, "not-rtf-" + tag);
            }
        (look.Theme, look.Language) = (theme, "en");
        await CloseAll();
    }

    private static async Task<bool> PressIn(DependencyObject place, string text)
    {
        if (!await Until(() => Descendants<Button>(place).Any(b => b.IsEnabled && (b.Content as string == text || Texts(b).Contains(text))), 5000)) return false;
        Descendants<Button>(place).First(b => b.Content as string == text || Texts(b).Contains(text)).RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Primitives.ButtonBase.ClickEvent));
        return true;
    }

    private static async Task Shot(string folder, string name)
    {
        await Idle(700);
        const double scale = 1.25;
        var picture = new RenderTargetBitmap((int)Math.Ceiling(_w.ActualWidth * scale), (int)Math.Ceiling(_w.ActualHeight * scale), 96 * scale, 96 * scale, PixelFormats.Pbgra32);
        picture.Render(_w);
        var png = new PngBitmapEncoder();
        png.Frames.Add(BitmapFrame.Create(picture));
        using var to = File.Create(Path.Combine(folder, name + ".png"));
        png.Save(to);
    }
}
#endif
