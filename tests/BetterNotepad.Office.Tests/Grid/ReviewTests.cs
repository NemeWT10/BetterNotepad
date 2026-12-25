using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>Conversations, notes in view, circles, outlines from formulas, statistics, spelling, cell styles; and copies that survive inserted rows.</summary>
public sealed class ReviewTests
{
    private static void With(Action<ViewHarness, IRibbonCommands> test) => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        test(h, SheetCommands.Connect(h.View));
    });

    [Fact]
    public void ConversationsAreAnsweredAndClosed() => With((h, r) =>
    {
        var first = h.Book.Editor.AddComment(h.Sheet, ViewHarness.C("B2"), "Czy to dobra kwota?", "Ola");
        h.Author = "Jan";
        h.Select("B2");
        r.Execute("sheet.comment.new", null);
        Assert.Equal("Rozmowa — B2", h.View.LastForm!.Title);
        Assert.Equal(1, h.Signings); // answers are signed like notes
        h.Control<TextBox>("answer").Text = "Tak, sprawdzona";
        h.Accept();
        var thread = h.Sheet.ThreadAt(1, 1);
        Assert.Equal([("Ola", "Czy to dobra kwota?"), ("Jan", "Tak, sprawdzona")], thread.Select(c => (c.Author, c.Text)));
        // without a signature nobody is named, and the form says what the file gets
        h.Author = "";
        Assert.Null(h.Form("comment", ("answer", "Dzięki"), ("done", true)));
        Assert.Contains(h.View.LastForm!.AllFields, f => f.Label.StartsWith("Bez podpisu"));
        thread = h.Sheet.ThreadAt(1, 1);
        Assert.Equal((3, "Autor", true), (thread.Count, thread[2].Author, thread[0].Done));
        h.Key(Key.Z, ctrl: true); // the answer and "resolved" were one step
        Assert.Equal((2, false), (h.Sheet.ThreadAt(1, 1).Count, h.Sheet.ThreadAt(1, 1)[0].Done));
        Assert.Contains(h.View.CellMenu().OfType<MenuItem>(), i => (string)i.Header == "Odpowiedz…");
        h.View.RequestDialog("comment");
        h.View.LastForm!.Other!.Value.Run();
        Assert.Empty(h.Sheet.ThreadAt(1, 1));
        _ = first;
    });

    [Fact]
    public void NotesCanStayInView() => With((h, r) =>
    {
        h.Book.Editor.SetNote(h.Sheet, ViewHarness.C("B2"), "Kwota brutto,\nz podatkiem", "");
        h.Book.Editor.SetNote(h.Sheet, ViewHarness.C("B9"), "Druga", "");
        h.Select("A20");
        Assert.False(r.State("sheet.comment.show").Checked);
        r.Execute("sheet.comment.show", null);
        Assert.True(r.State("sheet.comment.show").Checked);
        var picture = GridHarness.Draw(h.View, 800, 420);
        GridHarness.Save(picture, "view-notes");
        var box = h.View.Surface.NoteBox(h.Sheet.NoteAt(1, 1)!);
        var l = h.View.Surface.Layout;
        var surface = GridHarness.Draw(h.View.Surface, 800, 360);
        Assert.Equal(0xFFFFFFE1, GridHarness.Pixel(surface, (int)(box.Right - GridHarness.Px(6) + l.HeadingWidth), (int)(box.Bottom - GridHarness.Px(6) + l.HeadingHeight)));
        r.Execute("sheet.comment.show", null);
        Assert.All(h.Sheet.Notes, n => Assert.False(n.Visible));
        h.Key(Key.Z, ctrl: true);
        Assert.All(h.Sheet.Notes, n => Assert.True(n.Visible));
    });

    [Fact]
    public void ForbiddenValuesAreCircled() => With((h, r) =>
    {
        h.Fill("B2", [5], [50], ["tekst"], [7]);
        h.Select("B2:B9");
        Assert.Null(h.Form("validation", ("kind", (int)ValidationKind.Decimal), ("op", (int)CompareOp.Less), ("first", "10")));
        Assert.False(r.State("sheet.validation.clear").Enabled);
        r.Execute("sheet.validation.circle", null);
        Assert.Equal(["B3", "B4"], h.View.Surface.Circles.Order().Select(c => c.ToString()));
        // corrected: its circle goes. Rows put in above: the other one goes along
        h.Book.Editor.SetValue(h.Sheet, 2, 1, CellValue.Of(3.0));
        h.Book.Editor.InsertRows(h.Sheet, 0, 2);
        Assert.Equal(["B6"], h.View.Surface.Circles.Select(c => c.ToString()));
        r.Execute("sheet.validation.clear", null);
        Assert.Empty(h.View.Surface.Circles);
        Assert.NotNull(h.Sheet.ValidationAt(5, 1)); // only the circles, never the conditions
    });

    [Fact]
    public void OutlinesFromFormulas() => With((h, r) =>
    {
        h.Fill("B1", [1], [2], [null], [3], [4]);
        h.Type("B3", "=SUMA(B1:B2)").Type("B6", "=SUMA(B4:B5)").Type("B7", "=B3+B6");
        h.Fill("D1", [1, 2]).Type("F1", "=SUMA(D1:E1)");
        h.Select("A1");
        r.Execute("sheet.group.auto", null);
        Assert.Equal([2, 2, 1, 2, 2, 1, 0], Enumerable.Range(0, 7).Select(i => h.Sheet.RowOutline(i)));
        Assert.Equal((1, 1, 0), (h.Sheet.Column(3)?.Outline ?? 0, h.Sheet.Column(4)?.Outline ?? 0, h.Sheet.Column(5)?.Outline ?? 0));
        h.Select("A1");
        h.View.FoldGroup(true);
        Assert.True(h.Sheet.IsRowHidden(0));
        r.Execute("sheet.ungroup.all", null);
        Assert.All(Enumerable.Range(0, 7), i => Assert.Equal((0, false), (h.Sheet.RowOutline(i), h.Sheet.IsRowHidden(i))));
        h.Key(Key.Z, ctrl: true);
        Assert.Equal(2, h.Sheet.RowOutline(0));
        r.Execute("sheet.ungroup.all", null);
        r.Execute("sheet.ungroup.all", null);
        Assert.NotEmpty(h.Messages); // nothing left to do
    });

    [Fact]
    public void ErrorsAndStatistics() => With((h, r) =>
    {
        h.Fill("A1", [5, 0]).Type("C1", "=A1/B1").Select("A9");
        r.Execute("sheet.errors.explain", null);
        Assert.Equal("C1", h.Active);
        h.View.AddSheet();
        h.Fill("A1", ["x"]);
        r.Execute("sheet.stats", null);
        GridHarness.Pump();
        var all = (long[])h.View.LastForm!.AllFields.OfType<BetterNotepad.Office.Wpf.Controls.FormCustom>().Single().Read();
        Assert.Equal((4, 1), (all[0], all[1]));
    });

    private sealed class Dictionary(params string[] known) : ISheetSpelling
    {
        private readonly HashSet<string> _known = [.. known];

        public IReadOnlyList<(int Start, int Length)> Check(string text)
        {
            lock (_known) return [.. System.Text.RegularExpressions.Regex.Matches(text, "\\w+").Where(m => !_known.Contains(m.Value)).Select(m => (m.Index, m.Length))];
        }

        public IReadOnlyList<string> Suggest(string word, string text) => word == "sprzedarz" ? ["sprzedaż", "sprzedasz"] : [];

        public void AddToDictionary(string word, string text) => Ignore(word);

        public void Ignore(string word)
        {
            lock (_known) _known.Add(word);
        }
    }

    [Fact]
    public void Spelling() => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness(spelling: new Dictionary("raport", "sprzedaż"));
        h.Fill("A1", ["sprzedarz raport"], ["raport sklepp"], ["raport"], [5]).Select("A1");
        void Wait(BetterNotepad.Office.Wpf.Controls.FormSpec? before)
        {
            for (var until = Environment.TickCount64 + 60000; ReferenceEquals(before, h.View.LastForm) && h.Messages.Count == 0 && Environment.TickCount64 < until;) GridHarness.Pump();
        }
        h.Key(Key.F7);
        Wait(null);
        Assert.Equal(("Pisownia — A1", "sprzedaż"), (h.View.LastForm!.Title, h.Control<TextBox>("with").Text));
        var form = h.View.LastForm;
        h.Accept();
        Wait(form);
        Assert.Equal("sprzedaż raport", h.Text("A1"));
        Assert.Equal(("Pisownia — A2", "A2"), (h.View.LastForm!.Title, h.Active));
        form = h.View.LastForm;
        form.Other!.Value.Run(); // skipped
        Wait(form);
        Assert.Equal("Pisownia: sprawdzono wszystkie teksty", Assert.Single(h.Messages));
        Assert.Equal("raport sklepp", h.Text("A2"));
    });

    [Fact]
    public void ANewCellStyle() => With((h, r) =>
    {
        h.Fill("B2", [5, 6]).Select("B2").Key(Key.B, ctrl: true).Key(Key.D4, shift: true, ctrl: true);
        h.Select("B2");
        Assert.NotNull(h.Form("style.new", ("name", "Normalny"))); // Excel's own names are taken
        Assert.Null(h.Form("style.new", ("name", "Kwota ważna"), ("fill", false)));
        h.Select("C2");
        r.Execute("sheet.style", "Kwota ważna");
        Assert.True(h.Sheet.Style(1, 2).Font.Bold);
        Assert.Contains(r.Choices("sheet.style"), c => c.Label == "Kwota ważna");
        using var ms = new MemoryStream();
        h.Book.SaveTo(ms);
        using var again = Workbook.Open(OfficePackage.Open(ms.ToArray()), SheetCulture.Polish);
        Assert.Contains(again.Styles.Named, n => n.Name == "Kwota ważna" && n.Style.Font.Bold);
        // another normal font: columns are measured anew
        var width = h.Book.DigitWidth;
        h.Book.Editor.ChangeStyle(0, h.Book.Styles.Named[0].Style with { Font = h.Book.Styles.Named[0].Style.Font with { Size = 20 } });
        Assert.True(h.Book.DigitWidth > width);
        h.Key(Key.Z, ctrl: true);
        Assert.Equal(width, h.Book.DigitWidth);
    });

    [Fact]
    public void ACopySurvivesInsertedAndDeletedRows() => With((h, _) =>
    {
        h.Fill("A5", [1], [2]).Type("B5", "=A5*10").Type("B6", "=A6*10").Select("B5:B6").Key(Key.C, ctrl: true);
        h.Book.Editor.InsertRows(h.Sheet, 0, 3);
        h.Book.Editor.InsertColumns(h.Sheet, 0);
        Assert.Equal("C8:C9", h.View.Surface.Copied.Single().ToString());
        h.Select("E8").Key(Key.V, ctrl: true);
        Assert.Equal(["D8*10", "D9*10"], new[] { "E8", "E9" }.Select(c => h.Formula(c)!)); // the formulas, not only their results
        h.Book.Editor.DeleteRows(h.Sheet, 1, 2);
        Assert.Equal("C6:C7", h.View.Surface.Copied.Single().ToString());
        h.Key(Key.Z, ctrl: true);
        Assert.Equal("C8:C9", h.View.Surface.Copied.Single().ToString());
        h.Book.Editor.DeleteRows(h.Sheet, 7, 2); // the copied cells themselves
        Assert.Empty(h.View.Surface.Copied);
    });
}
