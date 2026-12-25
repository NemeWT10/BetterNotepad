using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Controls;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>The forms behind "…" commands, filled in without a window: what they change, what they refuse, and that nothing lacks a text.</summary>
public sealed class FormTests
{
    private static void With(Action<ViewHarness> test) => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness();
        test(h);
    });

    private static readonly string[] All =
    [
        "rowHeight", "columnWidth", "goTo", "link", "comment", "names", "createNames", "sortDialog", "duplicates", "textcolumns", "subtotal", "makeTable", "moveSheet", "paste.dialog",
            "insertFunction", "formatCells", "format.font", "format.align", "format.number", "format.border",
        "pageSetup", "pageSetup.margins", "pageSetup.header", "pageSetup.sheet", "validation", "cf.greater", "cf.less", "cf.between", "cf.equal", "cf.text", "cf.date", "cf.duplicates", "cf.top10",
            "cf.top10percent", "cf.bottom10", "cf.bottom10percent", "cf.above", "cf.below", "cf.new", "cf.manage", "protect", "protectBook",
    ];

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void EveryFormOpensAndHasItsTexts(bool polish) => GridHarness.OnUi(() =>
    {
        var missing = new HashSet<string>();
        var known = SheetLabels.In(polish);
        var labels = new SheetLabels { Culture = known.Culture, Text = key => known.Text(key) ?? Missing(key) };
        string? Missing(string key)
        {
            missing.Add(key);
            return null;
        }
        using var book = Workbook.New(polish ? SheetCulture.Polish : SheetCulture.English);
        using var view = new WorkbookView(new WorkbookViewOptions { Labels = labels, Animated = static () => false }) { Book = book };
        GridHarness.Arrange(view, 900, 600);
        var sheet = view.Sheet!;
        book.Editor.SetInputs(sheet, new CellRef(0, 0), new[,] { { "Miasto", "Ile" }, { "Gdańsk", "5" }, { "Kraków", "7" } });
        view.Selection!.Select(new CellRef(1, 0));
        view.AddRule(new ConditionalFormat(RuleKind.DuplicateValues, default) { Style = new DiffStyle { Bold = true } });
        foreach (var name in All)
        {
            var before = view.LastForm;
            view.RequestDialog(name);
            Assert.True(!ReferenceEquals(before, view.LastForm), name + " did not open");
            Assert.NotEmpty(view.LastForm!.Title);
            // the real panel, laid out: nothing in it may fail
            var panel = view.PanelOf(view.LastForm);
            GridHarness.Arrange(panel, 900, 900);
            Assert.True(panel.DesiredSize is { Width: > 100, Height: > 60 }, name + " is empty");
        }
        Assert.Empty(missing);
    });

    [Fact]
    public void SizesNamesAndLinks() => With(h =>
    {
        h.Select("B2");
        Assert.Null(h.Form("rowHeight", ("size", 30.0)));
        Assert.Null(h.Form("columnWidth", ("size", 20.0)));
        Assert.Equal((40, 145), (h.Sheet.RowPixels(1), h.Sheet.ColumnPixels(1)));

        Assert.Null(h.Form("names", ("name", "Stawka"), ("refers", "=0,23")));
        Assert.Equal("0.23", h.Book.Name("Stawka", null)!.Formula);
        h.Type("D1", "=100*Stawka");
        Assert.Equal("23", h.Text("D1"));
        Assert.NotNull(h.Form("names", ("name", "zła nazwa")));
        Assert.NotNull(h.Form("names", ("name", "Druga"), ("refers", "=SUMA(")));
        // changing: the entry is chosen in the list, its values come along
        h.View.RequestDialog("names");
        h.Control<ListBox>("list").SelectedIndex = 1;
        Assert.Equal(("Stawka", "=0,23"), (h.Control<TextBox>("name").Text, h.Control<TextBox>("refers").Text));
        h.Control<TextBox>("name").Text = "VAT";
        h.View.LastForm!.Done(h.View.LastForm.AllFields.ToDictionary(f => f.Key, f => ((BetterNotepad.Office.Wpf.Controls.FormCustom)f).Read()));
        Assert.Equal("100*VAT", h.Formula("D1"));

        h.Select("A5");
        Assert.NotNull(h.Form("link"));
        Assert.Null(h.Form("link", ("target", "www.example.com"), ("text", "Strona")));
        Assert.Equal(("https://www.example.com", "Strona"), (h.Sheet.HyperlinkAt(4, 0)!.Target, h.Text("A5")));
        h.Select("A6");
        Assert.NotNull(h.Form("link", ("kind", 1), ("target", "NieMa!A1")));
        Assert.Null(h.Form("link", ("kind", 1), ("target", "Arkusz1!D9")));
        Assert.Equal("Arkusz1!D9", h.Sheet.HyperlinkAt(5, 0)!.Location);
        Assert.Equal("mailto:ja@example.com", WorkbookView.Address("ja@example.com"));

        Assert.Null(h.Form("comment", ("text", "Pierwszy wiersz\nDrugi")));
        Assert.Equal("Pierwszy wiersz\nDrugi", h.Sheet.NoteAt(5, 0)!.Text.Text);
        h.View.RequestDialog("comment");
        h.View.LastForm!.Other!.Value.Run();
        Assert.Null(h.Sheet.NoteAt(5, 0));

        Assert.NotNull(h.Form("goTo", ("place", "nic takiego")));
        Assert.Null(h.Form("goTo", ("place", "C3:D9")));
        Assert.Equal("C3:D9", h.Selected);
    });

    [Fact]
    public void NewNotesAreSignedAsTheUserWants() => With(h =>
    {
        // unsigned is an answer too
        h.Select("A1");
        Assert.Null(h.Form("comment", ("text", "bez podpisu")));
        Assert.Equal((1, ""), (h.Signings, h.Sheet.NoteAt(0, 0)!.Author));

        h.Author = "Ola";
        h.Select("B2");
        Assert.Null(h.Form("comment", ("text", "z podpisem")));
        Assert.Equal((2, "Ola"), (h.Signings, h.Sheet.NoteAt(1, 1)!.Author));

        // a note that is there: nobody is asked, its author stays
        h.Author = "Jan";
        Assert.Null(h.Form("comment", ("text", "poprawiona")));
        h.Select("A1");
        Assert.Null(h.Form("comment", ("text", "też poprawiona")));
        Assert.Equal((2, "Ola", ""), (h.Signings, h.Sheet.NoteAt(1, 1)!.Author, h.Sheet.NoteAt(0, 0)!.Author));
        h.View.RequestDialog("comment");
        h.View.LastForm!.Other!.Value.Run();
        Assert.Equal(2, h.Signings);

        // given up: no form
        var last = h.View.LastForm;
        h.Signing = Task.FromResult(false);
        h.Select("C3");
        h.View.RequestDialog("comment");
        Assert.Same(last, h.View.LastForm);
    });

    [Fact]
    public void TheQuestionForASignatureMayTakeItsTime() => With(h =>
    {
        var answer = new TaskCompletionSource<bool>();
        h.Signing = answer.Task;
        h.Select("C3");
        h.View.RequestDialog("comment");
        h.View.RequestDialog("comment"); // pressed again while the question is open
        Assert.Equal((1, null), (h.Signings, h.View.LastForm));
        answer.SetResult(true);
        GridHarness.Pump();
        Assert.Contains("C3", h.View.LastForm!.Title);

        // another sheet was chosen meanwhile: the note is not wanted any more
        answer = new TaskCompletionSource<bool>();
        h.Signing = answer.Task;
        var last = h.View.LastForm;
        h.View.RequestDialog("comment");
        h.View.AddSheet();
        answer.SetResult(true);
        GridHarness.Pump();
        Assert.Same(last, h.View.LastForm);
    });

    [Fact]
    public void NamesFromHeadings() => With(h =>
    {
        h.Fill("A1", ["Miasto", "Cena netto"], ["Gdańsk", 5], ["Kraków", 7]).Select("A2");
        Assert.Null(h.Form("createNames", ("top", true), ("left", false)));
        Assert.Equal(["Arkusz1!$A$2:$A$3", "Arkusz1!$B$2:$B$3"], new[] { "Miasto", "Cena_netto" }.Select(n => h.Book.Name(n, null)!.Formula));
        h.Key(Key.Z, ctrl: true);
        Assert.Null(h.Book.Name("Miasto", null)); // all of them are one step
        Assert.Equal(("_2026", "_A1", null), (WorkbookView.NameFrom("2026"), WorkbookView.NameFrom("A1"), WorkbookView.NameFrom(" ")));
    });

    [Fact]
    public void DataForms() => With(h =>
    {
        h.Fill("A1", ["Miasto", "Ile"], ["Kraków", 7], ["Gdańsk", 5], ["Kraków", 1], ["Gdańsk", 5]).Select("A2");
        Assert.Null(h.Form("sortDialog", ("level0", (0, 0)), ("level1", (2, 1)), ("header", true)));
        Assert.Equal(["Miasto", "Gdańsk", "Gdańsk", "Kraków", "Kraków"], new[] { "A1", "A2", "A3", "A4", "A5" }.Select(h.Text));
        Assert.Equal(["7", "1"], new[] { "B4", "B5" }.Select(h.Text));

        Assert.Null(h.Form("subtotal", ("by", 0), ("columns", (IReadOnlyList<int>)[1])));
        Assert.Equal(["Gdańsk Suma", "Kraków Suma", "Suma końcowa"], new[] { "A4", "A7", "A8" }.Select(h.Text));
        Assert.Equal(["10", "8", "18"], new[] { "B4", "B7", "B8" }.Select(h.Text));
        Assert.Equal((2, 1, 0), (h.Sheet.RowOutline(1), h.Sheet.RowOutline(3), h.Sheet.RowOutline(7)));
        h.Key(Key.Z, ctrl: true);
        Assert.Equal("", h.Text("A6"));

        h.Select("A2");
        Assert.Null(h.Form("duplicates", ("header", true)));
        Assert.Equal(["Gdańsk", "Kraków", "Kraków", ""], new[] { "A2", "A3", "A4", "A5" }.Select(h.Text));
        Assert.Contains(h.Messages, m => m.Contains("1 wiersz"));

        h.Fill("D1", ["a;b;5"], ["c;d;6"]).Select("D1:D2");
        Assert.Null(h.Form("textcolumns")); // the semicolon is found by itself
        Assert.Equal(["a", "b", "5", "6"], new[] { "D1", "E1", "F1", "F2" }.Select(h.Text));
        Assert.Empty(h.Questions);

        h.Select("A1");
        Assert.NotNull(h.Form("makeTable", ("range", "bzdura")));
        Assert.Null(h.Form("makeTable", ("range", "A1:B4")));
        Assert.Equal("A1:B4", h.Sheet.Tables[0].Range.ToString());
        Assert.Null(h.Form("resizeTable", ("range", "A1:B5")));
        Assert.NotNull(h.Form("resizeTable", ("range", "A2:B5")));
        Assert.Equal("A1:B5", h.Sheet.Tables[0].Range.ToString());
    });

    [Fact]
    public void TheFormatOfCells() => With(h =>
    {
        h.Fill("B2", [1234.5, 2]).Select("B2:C3");
        h.View.RequestDialog("formatCells");
        var number = h.Control<NumberPicker>("number");
        number.KindList.SelectedIndex = Array.IndexOf(NumberPicker.Kinds, "number");
        number.CodeList.SelectedIndex = 3;
        Assert.Equal("1 234,50", number.Sample.Replace('\u00A0', ' '));
        Assert.Equal("#,##0.00", number.Code);
        Assert.Null(h.Form("formatCells", ("number", "#,##0.00"), ("bold", true), ("horizontal", 2), ("wrap", true), ("rotation", 45.0), ("size", 14.0), ("locked", false)));
        var s = h.Sheet.Style(2, 2);
        Assert.Equal(("#,##0.00", true, HorizontalAlign.Center, true, 45, 14.0, false), (s.NumberFormat, s.Font.Bold, s.Alignment.Horizontal, s.Alignment.Wrap, s.Alignment.Rotation, s.Font.Size,
            s.Locked));
        // what is not touched stays different in the cells of the selection
        h.Select("C3").Key(Key.I, ctrl: true).Select("B2:C3");
        Assert.Null(h.Form("format.font", ("strike", true)));
        Assert.Equal((false, true, true), (h.Sheet.Style(1, 1).Font.Italic, h.Sheet.Style(2, 2).Font.Italic, h.Sheet.Style(2, 2).Font.Strike));

        h.View.RequestDialog("format.border");
        var borders = h.Control<BorderPicker>("border");
        borders.Set(BorderEdges.Outline);
        borders.Toggle(BorderEdges.InsideVertical);
        h.Accept();
        Assert.Equal((LineKind.Thin, LineKind.Thin, LineKind.None), (h.Sheet.Style(1, 1).Border.Top.Kind, h.Sheet.Style(1, 1).Border.Right.Kind, h.Sheet.Style(1, 1).Border.Bottom.Kind));

        h.View.RequestDialog("formatCells");
        h.Control<ColorField>("fill").Take(new BetterNotepad.Office.Wpf.Ribbon.RibbonColor(new BetterNotepad.Office.Drawing.Rgba(0xFFFFFF00)));
        h.Accept();
        Assert.Equal(CellFill.Solid(SheetColor.Rgb(0xFFFF00)).Foreground, h.Sheet.Style(1, 1).Fill.Foreground);
        Assert.Equal(FillPattern.Solid, h.Sheet.Style(1, 1).Fill.Pattern);
        // accepted without a change: no step of its own, undo takes the color back
        Assert.Null(h.Form("formatCells"));
        h.Key(Key.Z, ctrl: true);
        Assert.True(h.Sheet.Style(1, 1).Fill.IsNone);
    });

    [Fact]
    public void ThePage() => With(h =>
    {
        Assert.Null(h.Form("pageSetup", ("orientation", 1), ("paper", 1), ("scaling", 1), ("wide", 1.0), ("tall", 0.0), ("left", 36.0), ("head1", "Raport [Data]"), ("foot2", "[Strona] / [Stron]"),
            ("area", "A1:F40"), ("rows", "1:2"), ("grid", true)));
        var p = h.Sheet.Page;
        Assert.Equal((true, 8, true, 1, 0, 0.5, "&CRaport &D", "&R&P / &N", true), (p.Landscape, p.Paper, p.FitToPage, p.FitWidth, p.FitHeight, p.Left, p.OddHeader, p.OddFooter, p.GridLines));
        h.View.RequestDialog("pageSetup");
        var again = h.View.LastForm!.AllFields.OfType<BetterNotepad.Office.Wpf.Controls.FormText>().ToDictionary(f => f.Key, f => f.Value);
        Assert.Equal(("A1:F40", "1:2", "", "Raport [Data]"), (again["area"], again["rows"], again["columns"], again["head1"]));
        Assert.NotNull(h.Form("pageSetup", ("area", "tu i tam")));
        Assert.NotNull(h.Form("pageSetup", ("rows", "A:B")));
        // fonts in a header survive when another part is changed
        Assert.Equal(["&\"Arial,Bold\"&12Lewy", "&P", "A&&B"], WorkbookView.HeaderParts("&L&\"Arial,Bold\"&12Lewy&C&P&RA&&B"));
        Assert.Equal(["", "bez znaku", ""], WorkbookView.HeaderParts("bez znaku"));
    });

    [Fact]
    public void ValidationAndRules() => With(h =>
    {
        h.Select("B2:B9");
        Assert.NotNull(h.Form("validation", ("kind", (int)ValidationKind.Whole), ("first", "abc"), ("second", "5")));
        Assert.Null(h.Form("validation", ("kind", (int)ValidationKind.List), ("first", "tak; nie; może"), ("errorTitle", "Zła wartość")));
        Assert.Equal(("\"tak,nie,może\"", "Zła wartość"), (h.Sheet.ValidationAt(4, 1)!.Formula1, h.Sheet.ValidationAt(4, 1)!.ErrorTitle));
        h.View.RequestDialog("validation");
        Assert.Equal("tak; nie; może", h.Control<TextBox>("first").Text);
        Assert.Null(h.Form("validation", ("kind", (int)ValidationKind.Decimal), ("op", (int)CompareOp.Greater), ("first", "=A2*1,5")));
        Assert.Equal(("A2*1.5", null), (h.Sheet.ValidationAt(4, 1)!.Formula1, h.Sheet.ValidationAt(4, 1)!.Formula2));
        // seen from a cell further down the same condition speaks of its own row
        h.Select("B5");
        h.View.RequestDialog("validation");
        Assert.Equal("=A5*1,5", h.Control<TextBox>("first").Text);
        h.View.LastForm!.Other!.Value.Run();
        Assert.Null(h.Sheet.ValidationAt(4, 1));

        h.Fill("D1", [1], [5], [9]).Select("D1:D3");
        Assert.NotNull(h.Form("cf.greater"));
        Assert.Null(h.Form("cf.greater", ("one", "4,5"), ("look", 2)));
        Assert.Equal((RuleKind.CellIs, "4.5", "D1:D3"), (h.Sheet.Rules[0].Kind, h.Sheet.Rules[0].Formulas[0], h.Sheet.Rules[0].Ranges[0].ToString()));
        Assert.Equal((false, true), (h.Sheet.Look(0, 3).Style.Fill.Pattern == FillPattern.Solid, h.Sheet.Look(1, 3).Style.Fill.Pattern == FillPattern.Solid));
        Assert.Null(h.Form("cf.new", ("kind", 1), ("one", "=D1=9"), ("bold", true)));
        Assert.True(h.Sheet.Look(2, 3).Style.Font.Bold);
        Assert.False(h.Sheet.Look(1, 3).Style.Font.Bold);
        Assert.Equal("większa niż 4,5", h.View.RuleText(h.Sheet.Rules.First(r => r.Kind == RuleKind.CellIs)));
        h.View.RequestDialog("cf.manage");
        var list = h.Control<ListBox>("rules");
        Assert.Equal(2, list.Items.Count);
        h.Control<TextBox>("area").Text = "D1:D9";
        h.Accept();
        Assert.Contains(h.Sheet.Rules, r => r.Ranges[0].ToString() == "D1:D9");
    });

    [Fact]
    public void SheetsAndFunctions() => With(h =>
    {
        h.View.AddSheet();
        h.View.AddSheet();
        Assert.Null(h.Form("moveSheet", ("before", 0)));
        Assert.Equal(0, h.Sheet.Index);
        Assert.Null(h.Form("moveSheet", ("before", 3), ("copy", true)));
        Assert.Equal((4, 3), (h.Book.Sheets.Count, h.Sheet.Index));
        var name = h.Sheet.Name;
        h.View.HideSheet();
        Assert.Null(h.Form("unhideSheet", ("sheet", 0)));
        Assert.Equal(name, h.Sheet.Name);

        h.Select("B2");
        h.View.RequestDialog("insertFunction");
        h.Control<TextBox>("search").Text = "średnia.jeż";
        Assert.Equal("AVERAGEIF", h.View.LastForm!.AllFields.OfType<BetterNotepad.Office.Wpf.Controls.FormCustom>().Single(f => f.Key == "function").Read());
        h.Accept();
        Assert.Equal("=ŚREDNIA.JEŻELI()", h.Editor.Text);
        h.View.CancelEdit();

        h.View.IsReadOnly = true;
        var last = h.View.LastForm;
        h.View.RequestDialog("formatCells");
        Assert.Same(last, h.View.LastForm);
        Assert.NotEmpty(h.Messages);
    });

    [Fact]
    public void FindAndReplace() => With(h =>
    {
        h.Fill("A1", ["Kot", 15], ["kotlet", 150], ["pies", 1.5]).Type("C1", "=SUMA(B1:B2)").Select("A1");
        h.Key(Key.F, ctrl: true);
        void Find(string text)
        {
            h.View.Finder!.Pattern = text;
            h.View.Finder.Now();
            GridHarness.Pump();
        }
        string[] Cells() => [.. h.View.Found.Select(f => f.Cell.ToString())];
        Find("kot");
        Assert.Equal(["A1", "A2"], Cells());
        h.View.StepFind(1);
        Assert.Equal(("A2", "2 / 2"), (h.Active, h.View.Finder!.Count));
        h.View.StepFind(1);
        Assert.Equal("A1", h.Active);
        h.View.Finder.MatchCase = true;
        Find("kot");
        Assert.Equal(["A2"], Cells());
        h.View.Finder.MatchCase = false;
        h.View.Finder.WholeCell = true;
        Find("k?t");
        Assert.Equal(["A1"], Cells());
        h.View.Finder.WholeCell = false;
        Find("1,5"); // as the cell shows it
        Assert.Equal(["B3"], Cells());
        Find("165");
        Assert.Equal(["C1"], Cells());
        h.View.Finder.InFormulas = true;
        Find("SUMA");
        Assert.Equal(["C1"], Cells());
        h.View.Finder.InFormulas = false;

        Find("kot");
        h.View.Finder.With = "pies";
        h.View.ReplaceAllFound();
        GridHarness.Pump();
        Assert.Equal(["pies", "pieslet"], new[] { "A1", "A2" }.Select(h.Text));
        h.Key(Key.Z, ctrl: true);
        Assert.Equal(["Kot", "kotlet"], new[] { "A1", "A2" }.Select(h.Text));
        h.View.CloseFind();
        Assert.Null(h.View.Finder);
    });

    [Fact]
    public void TheAppTakesTheShortcutsItWants() => GridHarness.OnUi(() =>
    {
        using var view = new WorkbookView(new WorkbookViewOptions { AppKey = static (key, mods) => key is Key.D or Key.Home or Key.F9 });
        Assert.True(view.BelongsToApp(Key.D, ModifierKeys.Control));
        Assert.True(view.BelongsToApp(Key.F9, ModifierKeys.None));
        Assert.False(view.BelongsToApp(Key.D, ModifierKeys.None)); // typing
        Assert.False(view.BelongsToApp(Key.Home, ModifierKeys.Control)); // moving
        Assert.False(view.BelongsToApp(Key.R, ModifierKeys.Control));
    });
}
