using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;

namespace BetterNotepad.Office.Tests.Sheet;

/// <summary>What saving keeps, and that a saved workbook reads back as it was.</summary>
public class SaveTests
{
    public static IEnumerable<object[]> Corpus => SheetCorpus.Files.Select(f => new object[] { Path.GetFileName(f) }).DefaultIfEmpty([""]);

    private static Workbook Load(string file)
    {
        var w = SheetCorpus.Open(Path.Combine(SheetCorpus.Root!, "xlsx", file));
        foreach (var s in w.Sheets) s.EnsureLoaded();
        return w;
    }

    [Theory, MemberData(nameof(Corpus))]
    public void Without_an_edit_every_part_stays_byte_for_byte(string file)
    {
        if (file.Length == 0) return;
        using var w = Load(file);
        using var before = OfficePackage.Open(Path.Combine(SheetCorpus.Root!, "xlsx", file));
        using var after = OfficePackage.Open(w.ToBytes());
        Assert.Equal(before.PartNames.Order(), after.PartNames.Order());
        foreach (var p in before.PartNames) Assert.True(before.ReadBytes(p).AsSpan().SequenceEqual(after.ReadBytes(p)), p);
    }

    [Theory, MemberData(nameof(Corpus))]
    public void Editing_one_cell_changes_only_its_row(string file)
    {
        if (file.Length == 0) return;
        using var w = Load(file);
        var s = w.Sheets.First(x => x.Kind == SheetKind.Worksheet && x.UsedRange is not null);

        s.Workbook.Recalculator = new NoCalculation();
        w.Editor.SetValue(s, s.Store.Chunks[^1].End + 3, 1, CellValue.Of(12.5));
        using var before = OfficePackage.Open(Path.Combine(SheetCorpus.Root!, "xlsx", file));
        using var after = OfficePackage.Open(w.ToBytes());
        foreach (var p in before.PartNames)
        {
            if (p == s.Part || p.EndsWith("calcChain.xml", StringComparison.Ordinal) || p is "[Content_Types].xml" or "xl/_rels/workbook.xml.rels") continue;
            Assert.True(before.ReadBytes(p).AsSpan().SequenceEqual(after.ReadBytes(p)), p);
        }
        // the old rows are still there as they were
        string x = before.ReadText(s.Part!), y = after.ReadText(s.Part!);
        var rows = x[x.IndexOf("<row", StringComparison.Ordinal)..x.LastIndexOf("</sheetData>", StringComparison.Ordinal)];
        Assert.Contains(rows, y);
        SheetState.AssertSame(w, Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture));
    }

    [Theory, MemberData(nameof(Corpus))]
    public void Everything_written_anew_reads_back_the_same(string file)
    {
        if (file.Length == 0) return;
        using var w = Load(file);
        w.Recalculator = new NoCalculation();
        // a row in at the top moves everything: no row and no piece of the sheet can be a slice of the old file
        foreach (var s in w.Sheets.Where(x => x.Kind == SheetKind.Worksheet).ToArray())
            if (s.Arrays.Count == 0) w.Editor.InsertRows(s, 0, 2);
        var bytes = w.ToBytes();
        using var again = Workbook.Open(OfficePackage.Open(bytes), w.Culture);
        again.DigitWidth = w.DigitWidth;
        SheetState.AssertSame(w, again);
        // and a second saving finds nothing to do
        Assert.Equal(bytes.Length, w.ToBytes().Length);
    }

    /// <summary>Leaves results as they are.</summary>
    internal sealed class NoCalculation : IRecalculator
    {
        public void Recalculate(IReadOnlyList<(int Sheet, CellRange Range)> changed) { }
        public void Reset() { }
        public void RecalculateAll() { }
        public CellValue Evaluate(string formula, int sheet, CellRef origin, CellRef at, bool asArray = false) => default;
    }

    [Fact]
    public void Formulas_without_results_ask_for_calculation()
    {
        var bytes = SpeedTests.BigFile(3, 4).AsSpan().ToArray();
        using var w = Workbook.Open(OfficePackage.Open(bytes), SheetCulture.English);
        w.Active.EnsureLoaded();
        Assert.False(w.NeedsCalculation);
        w.Package.SetText("xl/worksheets/sheet1.xml", "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\"><c r=\"A1\"><v>2</v></c><c r=\"B1\"><f>A1*3</f></c></row></sheetData></worksheet>");
        using var bare = Workbook.Open(OfficePackage.Open(w.Package.ToBytes()), SheetCulture.English);
        bare.Active.EnsureLoaded();
        Assert.True(bare.NeedsCalculation);
        bare.Editor.CalculateLoaded();
        Assert.Equal((6, false, false), (bare.Active.Value(0, 1).Number, bare.NeedsCalculation, bare.Editor.IsModified));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Notes_leave_the_pictures_of_a_header_alone(bool hasNotes)
    {
        const string picture = "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:shape id=\"LH\" style='width:10pt;height:10pt'/></xml>", type = "application/vnd.openxmlformats-officedocument.vmlDrawing";
        using var w = Workbook.New(SheetCulture.English);
        if (hasNotes) w.Editor.SetNote(w.Active, new CellRef(1, 1), "old", "Me");
        w.UpdateParts();
        var part = w.Active.Part!;
        // the header's part comes first in the list of links
        var package = OfficePackage.Open(w.Package.ToBytes());
        var notes = package.RelsOf(part).ToArray();
        foreach (var r in notes) package.RemoveRel(part, r.Id);
        package.SetText("xl/drawings/vmlDrawing9.vml", picture, type);
        var header = package.AddRel(part, "vmlDrawing", "xl/drawings/vmlDrawing9.vml");
        foreach (var r in notes) package.RestoreRel(part, r);
        var xml = package.ReadText(part);
        var at = xml.IndexOf("</worksheet>", StringComparison.Ordinal);
        package.SetText(part, xml.Insert(at, $"<legacyDrawingHF r:id=\"{header}\"/>"));
        using var again = Workbook.Open(OfficePackage.Open(package.ToBytes()), SheetCulture.English);
        var s = again.Active;
        s.EnsureLoaded();
        Assert.Equal(hasNotes ? 1 : 0, s.Notes.Count);
        void Check(int count)
        {
            using var saved = Workbook.Open(OfficePackage.Open(again.ToBytes()), SheetCulture.English);
            saved.Active.EnsureLoaded();
            Assert.Equal(count, saved.Active.Notes.Count);
            Assert.Equal(picture, saved.Package.ReadText("xl/drawings/vmlDrawing9.vml"));
            Assert.Equal("xl/drawings/vmlDrawing9.vml", saved.Package.RelById(part, saved.Package.ReadXml(part)!.Child("x:legacyDrawingHF")!["r:id"])!.Target);
        }
        again.Editor.SetNote(s, new CellRef(5, 5), "new", "Me");
        Check(hasNotes ? 2 : 1);
        while (s.Notes.Count > 0) again.Editor.SetNote(s, s.Notes[0].Cell, null);
        Check(0);
        again.Editor.Undo();
        Check(1);
    }

    /// <summary>Delete a sheet, save, undo, save: the pictures of its header and behind its cells are back too.</summary>
    [Fact]
    public void A_sheet_brought_back_keeps_its_header_picture_and_background()
    {
        const string picture = "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:shape id=\"LH\" style='width:10pt;height:10pt'/></xml>";
        OfficePackage package;
        using (var w = Workbook.New(SheetCulture.English))
        {
            w.Editor.AddSheet(1, "Second");
            package = OfficePackage.Open(w.ToBytes());
        }
        var part = package.RelsOf(package.MainPart).Last(r => r.Kind == "worksheet").Target;
        package.SetText("xl/drawings/vmlDrawing9.vml", picture, "application/vnd.openxmlformats-officedocument.vmlDrawing");
        package.SetPart("xl/media/image9.png", [1, 2, 3], "image/png");
        package.AddRel("xl/drawings/vmlDrawing9.vml", "image", "xl/media/image9.png");
        string header = package.AddRel(part, "vmlDrawing", "xl/drawings/vmlDrawing9.vml"), back = package.AddRel(part, "image", "xl/media/image9.png");
        var xml = package.ReadText(part);
        package.SetText(part, xml.Insert(xml.IndexOf("</worksheet>", StringComparison.Ordinal), $"<legacyDrawingHF r:id=\"{header}\"/><picture r:id=\"{back}\"/>"));
        using var book = Workbook.Open(OfficePackage.Open(package.ToBytes()), SheetCulture.English);
        foreach (var s in book.Sheets) s.EnsureLoaded();
        book.Editor.DeleteSheet(book.Sheets[1]);
        using (var without = OfficePackage.Open(book.ToBytes())) Assert.DoesNotContain("xl/media/image9.png", without.PartNames);
        book.Editor.Undo();
        for (var round = 0; round < 2; round++)
        {
            using var saved = OfficePackage.Open(book.ToBytes());
            var sheet = saved.RelsOf(saved.MainPart).Last(r => r.Kind == "worksheet").Target;
            var root = saved.ReadXml(sheet)!;
            var vml = saved.RelById(sheet, root.Child("x:legacyDrawingHF")!["r:id"])!.Target;
            Assert.Equal(picture, saved.ReadText(vml));
            Assert.Equal([1, 2, 3], saved.ReadBytes(saved.PartByKind(vml, "image")!));
            Assert.Equal([1, 2, 3], saved.ReadBytes(saved.RelById(sheet, root.Child("x:picture")!["r:id"])!.Target));
        }
    }

    /// <summary>All that Excel needs to show conversations: the part, the list of people, the plain note beside it and the links between them.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Conversations_are_written_answered_and_deleted(bool polish)
    {
        using var w = Workbook.New(polish ? SheetCulture.Polish : SheetCulture.English);
        var (e, s) = (w.Editor, w.Active);
        CellRef at = new(1, 1);
        var first = e.AddComment(s, at, "  What is\r\nthis? ", "Anna <A&B>");
        var answer = e.Reply(s, first.Id, "A sum.");
        Assert.Equal(("What is\nthis?", polish ? "Autor" : "Author", first.Id, at), (first.Text, answer.Author, answer.ParentId, answer.Cell));
        Assert.Equal(answer.Id, e.Reply(s, answer.Id, "Right.", "Anna <A&B>") is var third ? s.ThreadAt(1, 1)[1].Id : "");
        Assert.Equal(3, e.AddComment(s, new CellRef(8, 0), "Other", "B") is var other ? s.ThreadAt(1, 1).Count : 0);
        e.SetDone(s, third.Id, true);
        Assert.True(s.ThreadAt(1, 1)[0].Done);

        Workbook Reopened()
        {
            var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
            again.Active.EnsureLoaded();
            SheetState.AssertSame(w, again);
            return again;
        }
        using (var again = Reopened())
        {
            var p = again.Package;
            var part = again.Active.Part!;
            const string types = "http://schemas.microsoft.com/office/2017/10/relationships/";
            Assert.Equal(types + "threadedComment", p.RelsOf(part).Single(r => r.Kind == "threadedComment").Type);
            Assert.Equal(types + "person", p.RelsOf("xl/workbook.xml").Single(r => r.Kind == "person").Type);
            var people = p.ReadXml(p.PartByKind("xl/workbook.xml", "person")!)!.Children;
            Assert.Equal(["Anna <A&B>", polish ? "Autor" : "Author", "B"], people.Select(x => x["displayName"]));
            var comments = p.ReadXml(p.PartByKind(part, "threadedComment")!)!.Children;
            Assert.Equal([people[0]["id"], people[1]["id"], people[0]["id"], people[2]["id"]], comments.Select(x => x["personId"]));
            Assert.Equal(["1", null, null, null], comments.Select(x => x["done"]));
            var notes = p.ReadXml(p.PartByKind(part, "comments")!)!;
            var note = notes.Child("x:commentList")!.Children[0];
            Assert.Contains($"<comment ref=\"B2\" authorId=\"{note.Int("authorId")}\" shapeId=\"0\" xr:uid=\"{first.Id}\">", p.ReadText(p.PartByKind(part, "comments")!));
            Assert.Equal("tc=" + first.Id, notes.Child("x:authors")!.Children[note.Int("authorId")!.Value].Text);
            Assert.EndsWith(polish ? "Komentarz:\n    What is\nthis?\nOdpowiedź:\n    A sum.\nOdpowiedź:\n    Right." : "Comment:\n    What is\nthis?\nReply:\n    A sum.\nReply:\n    Right.", again.Active.NoteAt(1, 1)!.Text.Text);
        }

        // one of both at a cell
        Assert.Equal(EditError.HasComment, Assert.Throws<SheetEditException>(() => e.SetNote(s, at, "note")).Error);
        e.SetNote(s, new CellRef(3, 3), "note");
        Assert.Equal(EditError.HasNote, Assert.Throws<SheetEditException>(() => e.AddComment(s, new CellRef(3, 3), "x")).Error);
        Assert.Equal(EditError.NothingToDo, Assert.Throws<SheetEditException>(() => e.AddComment(s, new CellRef(4, 4), " \n ")).Error);

        // copies are conversations of their own; both go along with their cells
        e.Copy(s, new CellRange(1, 1, 1, 1), s, new CellRange(1, 5, 1, 5));
        var copy = s.ThreadAt(1, 5);
        Assert.True(copy.Count == 3 && copy[0].Id != first.Id && copy[1].ParentId == copy[0].Id && s.NoteAt(1, 5)!.Author == "tc=" + copy[0].Id);
        e.InsertRows(s, 0);
        var sheet = e.CopySheet(s, 1);
        Assert.True(sheet.ThreadAt(2, 1).Count == 3 && sheet.ThreadAt(2, 1)[0].Id != first.Id);
        Reopened().Dispose();

        e.SetCommentText(s, answer.Id, "A product.");
        e.DeleteComment(s, third.Id);
        Assert.Equal(["What is\nthis?", "A product."], s.ThreadAt(2, 1).Select(c => c.Text));
        Reopened().Dispose();
        e.DeleteComment(s, first.Id);
        Assert.True(s.ThreadAt(2, 1).Count == 0 && s.NoteAt(2, 1) is null);
        Reopened().Dispose();
        while (e.CanUndo) e.Undo();
        Assert.True(s.Comments.Count == 0 && s.Notes.Count == 0);
        Reopened().Dispose();
        while (e.CanRedo) e.Redo();
        Assert.Equal((1, 3), (s.Comments.Count(c => c.Cell == new CellRef(9, 0)), s.ThreadAt(2, 5).Count));
        Reopened().Dispose();
    }

    [Fact]
    public void New_workbook_saves_and_opens()
    {
        using var w = Workbook.New(SheetCulture.Polish);
        Assert.Equal("Arkusz1", w.Active.Name);
        w.Editor.SetInput(w.Active, 0, 0, "Ala");
        w.Editor.SetInput(w.Active, 1, 0, "12,5");
        w.Editor.SetInput(w.Active, 2, 0, "=A2*2");
        w.Editor.SetInput(w.Active, 3, 0, "=SUMA(A2:A3)");
        w.Editor.SetInput(w.Active, 0, 1, "31.12.2024");
        Assert.Equal(25, w.Active.Value(2, 0).Number);
        Assert.Equal(37.5, w.Active.Value(3, 0).Number);
        Assert.Equal("31.12.2024", w.Active.Text(0, 1).Text);
        Assert.Equal("=SUMA(A2:A3)", w.Active.EditText(3, 0));
        using var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), SheetCulture.Polish);
        SheetState.AssertSame(w, again);
        Assert.Equal("SUM(A2:A3)", again.Active.Formula(3, 0));
    }
}

/// <summary>Everything a sheet holds as text, to compare two states.</summary>
internal static class SheetState
{
    /// <summary>Every XML part read by a strict reader: undeclared prefixes and the like, which our own reader would forgive.</summary>
    public static void AssertWellFormed(OfficePackage p)
    {
        foreach (var part in p.PartNames.Where(n => n.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || n.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
            try
            {
                System.Xml.Linq.XDocument.Load(p.OpenRead(part));
            }
            catch (System.Xml.XmlException e)
            {
                Assert.Fail($"{part}: {e.Message}");
            }
    }

    public static void AssertSame(Workbook a, Workbook b)
    {
        AssertWellFormed(b.Package);
        Assert.Equal(a.Sheets.Select(s => s.Name), b.Sheets.Select(s => s.Name));
        for (var i = 0; i < a.Sheets.Count; i++)
        {
            string x = Of(a.Sheets[i]), y = Of(b.Sheets[i]);
            if (x == y) continue;
            string[] l = x.Split('\n'), r = y.Split('\n');
            var at = 0;
            while (at < l.Length && at < r.Length && l[at] == r[at]) at++;
            Assert.Fail($"{a.Sheets[i].Name} differs in line {at}:\n  {(at < l.Length ? l[at] : "(end)")}\n  {(at < r.Length ? r[at] : "(end)")}");
        }
        Assert.Equal(Names(a), Names(b));
    }

    private static string Names(Workbook w) => string.Join('\n', ((IEnumerable<DefinedName>)w.Names).Select(n => $"{n.Name}|{n.Formula}|{n.Sheet?.Name}|{n.Hidden}").Order(StringComparer.Ordinal));

    public static string Of(Worksheet s)
    {
        s.EnsureLoaded();
        var sb = new StringBuilder();
        sb.Append($"{s.Name} {s.Visibility} {s.TabColor}\n{s.Defaults}\n");
        var (from, look) = (0, "");
        foreach (var c in s.Columns.Add(new ColumnInfo(CellRef.MaxColumns, CellRef.MaxColumns) { Outline = 9 }))
        {
            var now = $"{s.ColumnPixels(c.First)} px style {c.Style} {c.Hidden} {c.CustomWidth} {c.Outline} {c.Collapsed}";
            if (now == look && c.First == from + 1) from = c.Last; // how neighbours of one look are split does not matter
            else sb.Append($"columns to {from} {look}, {c.First} {now}\n");
            (from, look) = (c.Last, now);
        }
        foreach (var m in ((IEnumerable<CellRange>)s.Merges).OrderBy(m => m.TopLeft)) sb.Append("merge ").Append(m).Append('\n');
        for (var row = s.Store.NextRow(0); row >= 0; row = s.Store.NextRow(row + 1))
        {
            var p = s.Store.Properties(row);
            if (p.StyleId != 0 || p.Height != 0 || p.Outline != 0 || (p.Flags & ~(BetterNotepad.Sheet.Storage.RowFlags.Dirty | BetterNotepad.Sheet.Storage.RowFlags.Exists)) != 0)
                sb.Append($"row {row} style {p.StyleId} height {p.Height} outline {p.Outline} {p.Flags & ~(BetterNotepad.Sheet.Storage.RowFlags.Dirty | BetterNotepad.Sheet.Storage.RowFlags.Exists | BetterNotepad.Sheet.Storage.RowFlags.Filtered)}\n"); // the file does not say who hid a row
            foreach (var c in s.Store.Row(row))
            {
                var rich = s.RichText(row, c.Column);
                sb.Append($"{new CellRef(row, c.Column)} {s.Workbook.Styles[c.Style].GetHashCode():X} {s.ValueOf(c).Kind} {(s.ValueOf(c) is { IsError: true, Error: CellError.Spill or CellError.Calc } ? "#VALUE!" : s.ValueOf(c).ToString())} ={s.Formula(row, c.Column)}{(rich is null ? "" : " rich " + string.Join('|', ((IEnumerable<TextRun>)rich.Runs).Select(r => r.Text + r.Font)))}\n");
            }
        }
        foreach (var a in ((IEnumerable<CellRange>)s.Arrays).OrderBy(a => a.TopLeft))
        {
            sb.Append("array ").Append(a).Append('\n');
            // the list and the formula's own entry say the same
            Assert.True(s.Store.TryGet(a.Top, a.Left, out var c) && s.Extras[c.Extra].Info is BetterNotepad.Sheet.Storage.ArrayFormula f && f.At(a.Top, a.Left) == a, $"{s.Name}: array {a} is not what its formula says");
        }
        foreach (var h in s.Hyperlinks) sb.Append($"link {h.Range} {h.Target} {h.Location} {h.Tooltip}\n");
        foreach (var v in s.Validations) sb.Append($"validation {v.Kind} {v.Operator} {string.Join(' ', (IEnumerable<CellRange>)v.Ranges)} {v.Formula1} {v.Formula2} {v.AllowBlank} {v.DropDown} {v.Prompt} {v.Error} {v.Alert}\n");
        foreach (var r in ((IEnumerable<ConditionalFormat>)s.Rules).OrderBy(r => r.Priority).ThenBy(r => r.Ranges[0].TopLeft))
            sb.Append($"rule {r.Priority} {r.Kind} {r.Operator} {string.Join(' ', (IEnumerable<CellRange>)r.Ranges)} {string.Join('|', (IEnumerable<string>)r.Formulas)} {r.Style?.GetHashCode()} {r.ColorScale?.GetHashCode()} {r.DataBar} {r.IconSet?.Set} {r.IconSet?.Points.GetHashCode()} {r.Rank} {r.Percent} {r.Bottom} {r.Text}\n");
        foreach (var t in ((IEnumerable<SheetTable>)s.Tables).OrderBy(t => t.Id)) sb.Append($"table {t.Id} {t.Name} {t.Range} {t.StyleName} {t.HasHeader} {t.HasTotals} {string.Join('|', (IEnumerable<TableColumn>)t.Columns)} {Filter(t.Filter)}\n");
        foreach (var p in s.Pivots) sb.Append($"pivot {p.Name} {p.Range}\n");
        sb.Append(Filter(s.Filter)).Append('\n');
        foreach (var n in ((IEnumerable<CellNote>)s.Notes).OrderBy(n => n.Cell)) sb.Append($"note {n.Cell} {n.Author} {n.Text.Text} {n.Visible}\n");
        foreach (var n in s.Comments) sb.Append($"comment {n.Cell} {n.Author} {n.Text} {n.Time:O} {n.Done} {n.Id} {n.ParentId}\n");
        foreach (var d in s.Drawings) sb.Append($"drawing {d.Kind} {d.Name} {d.Anchor}\n");
        foreach (var g in s.Sparklines) sb.Append($"sparklines {g.Kind} {g.Color} {string.Join('|', (IEnumerable<Sparkline>)g.Items)}\n");
        var page = s.Page.IsDefaultPaper ? s.Page with { Paper = s.Workbook.UsualPaper } : s.Page; // no paper named means the usual one
        sb.Append(page with { RowBreaks = default, ColumnBreaks = default }).Append(string.Join(',', (IEnumerable<int>)page.RowBreaks)).Append('/').Append(string.Join(',', (IEnumerable<int>)page.ColumnBreaks)).Append('\n');
        sb.Append(s.View.Pane).Append(s.View.GridLines).Append(s.View.Zoom).Append('\n');
        return sb.ToString();
    }

    private static string Filter(AutoFilter? f) => f is null ? "no filter" : $"filter {f.Range} {string.Join('|', ((IEnumerable<FilterColumn>)f.Columns).Select(c => $"{c.Column} {c.Criteria}"))} sorted {string.Join(' ', ((IEnumerable<SortCondition>)f.Conditions).Select(c => $"{c.Column} {c.Descending} {c.Tag}"))} {f.SortMatchCase}";
}
