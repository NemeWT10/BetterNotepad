using System.Windows;
using System.Windows.Input;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Wpf;
using BetterNotepad.Sheet.Wpf.Controls;

namespace BetterNotepad.Office.Tests.Grid;

/// <summary>The whole view without a window: typing, formulas, moving, sheets, clipboard, filters.</summary>
public sealed class ViewTests
{
    private static void With(Action<ViewHarness> test, SheetCulture? culture = null) => GridHarness.OnUi(() =>
    {
        using var h = new ViewHarness(culture);
        test(h);
    });

    // ───────────── typing ─────────────

    [Fact]
    public void TypedValuesTakeTheFormatExcelGivesThem() => With(h =>
    {
        h.Type("A1", "12,5").Type("A2", "50%").Type("A3", "tekst").Type("A4", "23.12.2026").Type("A5", "prawda");
        Assert.Equal(["12,5", "50%", "tekst", "23.12.2026", "PRAWDA"], new[] { "A1", "A2", "A3", "A4", "A5" }.Select(h.Text));
    });

    [Fact]
    public void PolishFormulasAreKeptInTheFilesForm() => With(h =>
    {
        h.Type("A1", "2").Type("A2", "3,5").Type("A3", "=SUMA(A1:A2;1");
        Assert.Equal("SUM(A1:A2,1)", h.Formula("A3")); // the missing bracket was added
        Assert.Equal("6,5", h.Text("A3"));
        h.Select("A3");
        Assert.Equal("=SUMA(A1:A2;1)", h.View.BarText);
        h.Type("A1", "10");
        Assert.Equal("14,5", h.Text("A3"));
    });

    [Fact]
    public void AWrongFormulaStaysInTheEditorWithAnExplanation() => With(h =>
    {
        h.Select("B2");
        h.View.BeginEdit("=1+*2");
        Assert.False(h.View.CommitEdit());
        Assert.True(h.View.IsEditing);
        Assert.Contains("błąd", Assert.Single(h.Messages));
        h.View.CancelEdit();
        Assert.False(h.View.IsEditing);
        Assert.Equal("", h.Text("B2"));
    });

    [Fact]
    public void BarAndCellShowTheSameTextWhileTyping() => With(h =>
    {
        h.Select("B2");
        h.View.BeginEdit("ab");
        h.Editor.Put(2, 0, "c");
        Assert.Equal("abc", h.View.BarText);
        h.View.CommitEdit();
        Assert.Equal("abc", h.Text("B2"));
    });

    [Fact]
    public void EnterAndTabGoWhereExcelGoes() => With(h =>
    {
        h.Select("B2");
        h.View.BeginEdit("1");
        h.View.PressInEditor(Key.Tab);
        Assert.Equal("C2", h.Active);
        h.View.BeginEdit("2");
        h.View.PressInEditor(Key.Tab);
        h.View.BeginEdit("3");
        h.View.PressInEditor(Key.Enter);
        Assert.Equal("B3", h.Active); // under the cell the row began with
        Assert.Equal(["1", "2", "3"], new[] { "B2", "C2", "D2" }.Select(h.Text));
        h.View.BeginEdit("4");
        h.View.PressInEditor(Key.Up);
        Assert.Equal("B2", h.Active);
        Assert.Equal("4", h.Text("B3"));
    });

    [Fact]
    public void ArrowsMoveTheCaretAfterF2() => With(h =>
    {
        h.Type("A1", "abc").Select("A1").Key(Key.F2);
        Assert.True(h.View.IsEditing);
        Assert.Equal("abc", h.Editor.Text);
        Assert.Equal(3, h.Editor.SelectionStart);
        Assert.False(h.View.PressInEditor(Key.Left)); // left to the text box
        Assert.True(h.View.IsEditing);
    });

    [Fact]
    public void ArrowsPointAtCellsInAFormula() => With(h =>
    {
        h.Select("B5");
        h.View.BeginEdit("=");
        h.View.PressInEditor(Key.Up);
        Assert.Equal("=B4", h.Editor.Text);
        h.View.PressInEditor(Key.Left);
        Assert.Equal("=A4", h.Editor.Text);
        h.View.PressInEditor(Key.Up, shift: true);
        Assert.Equal("=A3:A4", h.Editor.Text);
        h.Editor.Put(h.Editor.SelectionStart, 0, "+");
        h.View.PressInEditor(Key.Right);
        Assert.Equal("=A3:A4+C5", h.Editor.Text);
        Assert.Equal(2, h.View.MarkCount);
        h.View.PressInEditor(Key.F4);
        Assert.Equal("=A3:A4+$C$5", h.Editor.Text);
        h.View.PressInEditor(Key.Escape);
        Assert.Equal(0, h.View.MarkCount);
        Assert.Equal("B5", h.Active);
    });

    [Fact]
    public void PointingReachesOtherSheets() => With(h =>
    {
        h.View.AddSheet();
        var second = h.Sheet;
        h.Type("C3", "7");
        h.View.ShowSheet(h.Book.Sheets[0]);
        h.Select("A1");
        h.View.BeginEdit("=2*");
        h.View.ShowSheet(second);
        Assert.True(h.View.IsEditing);
        h.View.PointAt(ViewHarness.C("C3"));
        Assert.Equal("=2*Arkusz2!C3", h.Editor.Text);
        h.View.PressInEditor(Key.Enter);
        Assert.Same(h.Book.Sheets[0], h.Sheet);
        Assert.Equal("14", h.Text("A1"));
        Assert.Equal("A2", h.Active);
    });

    [Fact]
    public void CtrlEnterFillsTheSelection() => With(h =>
    {
        h.Fill("A1", [1], [2], [3]).Select("B1:B3");
        h.View.BeginEdit("=A1*2");
        h.View.PressInEditor(Key.Enter, ctrl: true);
        Assert.Equal(["2", "4", "6"], new[] { "B1", "B2", "B3" }.Select(h.Text));
        Assert.Equal("B1:B3", h.Selected);
    });

    [Fact]
    public void TextsAreCompletedFromTheColumn() => With(h =>
    {
        h.Fill("A1", ["Warszawa"], ["Kraków"], ["Katowice"]).Select("A4");
        h.View.BeginEdit("");
        h.Letters("w");
        Assert.Equal("warszawa", h.Editor.Text);
        Assert.Equal(("arszawa", 1), (h.Editor.SelectedText, h.Editor.SelectionStart));
        h.Letters("x");
        Assert.Equal("wx", h.Editor.Text);
        h.Editor.SelectAll();
        h.Letters("k");
        Assert.Equal("k", h.Editor.Text); // two begin like this
        h.Letters("r");
        Assert.Equal("kraków", h.Editor.Text);
    });

    [Fact]
    public void FunctionsAreSuggestedInTheUsersLanguage() => With(h =>
    {
        h.Select("A1");
        h.View.BeginEdit("");
        h.Letters("=sum");
        Assert.Contains("SUMA", h.View.SuggestionTexts);
        h.View.PressInEditor(Key.Tab);
        Assert.Equal("=SUMA(", h.Editor.Text);
        Assert.True(h.View.HintShown);
    });

    [Fact]
    public void RichTextKeepsTheFontsOfWhatWasNotTouched() => With(h =>
    {
        var bold = new CellFont { Bold = true };
        h.Book.Editor.SetRichText(h.Sheet, 0, 0, new RichText(new[] { new TextRun("ab", bold), new TextRun("cd", null) }));
        h.Select("A1").Key(Key.F2);
        h.Editor.Put(1, 0, "x");
        h.View.CommitEdit();
        var rich = h.Sheet.RichText(0, 0)!;
        Assert.Equal("axbcd", rich.Text);
        Assert.Equal("axb", rich.Runs[0].Text);
        Assert.True(rich.Runs[0].Font!.Bold);
    });

    [Fact]
    public void AForbiddenValueIsNotTaken() => With(h =>
    {
        h.Book.Editor.SetValidation(h.Sheet, new DataValidation(ValidationKind.Whole, new[] { ViewHarness.R("A1:A5") }) { Operator = CompareOp.Between, Formula1 = "1", Formula2 = "10",
            ShowError = true, Error = "Od 1 do 10" });
        h.Select("A1");
        h.View.BeginEdit("50");
        Assert.False(h.View.CommitEdit());
        Assert.Contains("Od 1 do 10", h.Messages.Single());
        h.Editor.Put(0, 2, "5");
        Assert.True(h.View.CommitEdit());
    });

    [Fact]
    public void ReadOnlyLooksButDoesNotTouch() => With(h =>
    {
        h.Type("A1", "1");
        h.View.IsReadOnly = true;
        h.Select("A1");
        Assert.False(h.View.BeginEdit("2"));
        h.Key(Key.Delete);
        h.View.AddSheet();
        Assert.Equal("1", h.Text("A1"));
        Assert.Single(h.Book.Sheets);
        h.Key(Key.C, ctrl: true);
        Assert.NotNull(h.Clipboard);
    });

    // ───────────── actions ─────────────

    [Fact]
    public void UndoSelectsWhatItBroughtBack() => With(h =>
    {
        h.Type("C4", "x").Select("A1").Key(Key.Z, ctrl: true);
        Assert.Equal("", h.Text("C4"));
        Assert.Equal("C4", h.Selected);
        h.Select("A1").Key(Key.Y, ctrl: true);
        Assert.Equal("x", h.Text("C4"));
        Assert.Equal("C4", h.Selected);
    });

    [Fact]
    public void AutoSumOffersTheNumbersAbove() => With(h =>
    {
        h.Fill("A1", [1], [2], [3]).Select("A4").Key(Key.OemPlus, alt: true);
        Assert.Equal("=SUMA(A1:A3)", h.Editor.Text);
        Assert.Equal("A1:A3", h.Editor.SelectedText);
        h.View.PressInEditor(Key.Enter);
        Assert.Equal("6", h.Text("A4"));
        h.Fill("C1", [1, 10], [2, 20]).Select("C1:D3");
        h.View.AutoSum();
        Assert.Equal(["3", "30"], new[] { "C3", "D3" }.Select(h.Text));
    });

    [Fact]
    public void KeysFormatAndFill() => With(h =>
    {
        h.Fill("A1", [1], [null], [null]).Select("A1:A3").Key(Key.B, ctrl: true).Key(Key.D, ctrl: true);
        Assert.Equal("1", h.Text("A3"));
        Assert.True(h.Sheet.Style(2, 0).Font.Bold);
        h.Key(Key.D5, shift: true, ctrl: true);
        Assert.Equal("100%", h.Text("A2"));
        h.Select("A5").Key(Key.Oem1, ctrl: true);
        h.View.CommitEdit();
        Assert.True(h.Book.Styles.FormatOf(h.Sheet.StyleId(4, 0)).IsDate);
    });

    [Fact]
    public void RowsAreInsertedAndDeletedWithTheKeyboard() => With(h =>
    {
        h.Fill("A1", ["a"], ["b"], ["c"]).Select("2:2").Key(Key.OemPlus, shift: true, ctrl: true);
        Assert.Equal(["a", "", "b"], new[] { "A1", "A2", "A3" }.Select(h.Text));
        h.Key(Key.OemMinus, ctrl: true).Key(Key.OemMinus, ctrl: true);
        Assert.Equal(["a", "c"], new[] { "A1", "A2" }.Select(h.Text));
    });

    [Fact]
    public void TheFillHandleGoesOnWithSeries() => With(h =>
    {
        h.Fill("A1", [1], [3]);
        h.View.DragFill(ViewHarness.R("A1:A2"), ViewHarness.C("A5"));
        Assert.Equal("9", h.Text("A5"));
        Assert.Equal("A1:A5", h.Selected);
        Assert.Equal(ViewHarness.R("A1:C2"), WorkbookView.FillTarget(ViewHarness.R("A1:A2"), ViewHarness.C("C2")));
        Assert.Equal(ViewHarness.R("B2:B9"), WorkbookView.FillTarget(ViewHarness.R("B2:B3"), ViewHarness.C("C9")));
    });

    [Fact]
    public void PanesFreezeAtTheActiveCell() => With(h =>
    {
        h.Select("B3");
        h.View.FreezePanes();
        Assert.Equal((2, 1), (h.Sheet.View.Pane!.FrozenRows, h.Sheet.View.Pane.FrozenColumns));
        GridHarness.Arrange(h.View, 1000, 640);
        h.Select("H200");
        h.View.Reveal(ViewHarness.C("H200"));
        Assert.True(h.View.TopLeft.Row > 100);
        h.Key(Key.Home, ctrl: true);
        Assert.Equal("B3", h.Active);
        h.View.Unfreeze();
        Assert.Null(h.Sheet.View.Pane);
    });

    // ───────────── sheets, names ─────────────

    [Fact]
    public void SheetsKeepTheirSelectionAndPosition() => With(h =>
    {
        h.Select("D40");
        h.View.Reveal(ViewHarness.C("D100"));
        var top = h.View.TopLeft;
        h.View.AddSheet();
        Assert.Equal("A1", h.Active);
        h.Key(Key.PageUp, ctrl: true);
        Assert.Equal("D40", h.Active);
        Assert.Equal(top, h.View.TopLeft);
        Assert.False(h.View.RenameSheet(h.Sheet, "a/b"));
        Assert.True(h.View.RenameSheet(h.Sheet, "Dane"));
        Assert.Equal("Dane", h.Book.Sheets[0].Name);
    });

    [Fact]
    public void TheNameBoxFindsAddressesAndNames() => With(h =>
    {
        Assert.True(h.View.GoTo("C5:D9"));
        Assert.Equal("C5:D9", h.Selected);
        h.Book.Editor.SetName(new DefinedName("Stawka", WorkbookEditor.SheetRef(h.Sheet, ViewHarness.R("F7"))));
        Assert.True(h.View.GoTo("stawka"));
        Assert.Equal("F7", h.Active);
        Assert.Equal("Stawka", h.View.NameText);
        Assert.False(h.View.GoTo("nic takiego"));
        Assert.Single(h.Messages);
    });

    // ───────────── clipboard ─────────────

    [Fact]
    public void CopiedFormulasFollow() => With(h =>
    {
        h.Fill("A1", [1], [2]).Type("B1", "=A1*10").Select("B1").Key(Key.C, ctrl: true).Select("B2").Key(Key.V, ctrl: true);
        Assert.Equal("A2*10", h.Formula("B2"));
        h.Select("C1").Key(Key.V, shift: true, ctrl: true);
        Assert.Null(h.Formula("C1"));
        Assert.Equal("10", h.Text("C1"));
    });

    [Fact]
    public void CutMovesAndReferencesFollow() => With(h =>
    {
        h.Fill("A1", [5]).Type("B1", "=A1").Select("A1").Key(Key.X, ctrl: true).Select("D4").Key(Key.V, ctrl: true);
        Assert.Equal("", h.Text("A1"));
        Assert.Equal("5", h.Text("D4"));
        Assert.Equal("D4", h.Formula("B1"));
    });

    [Fact]
    public void OtherProgramsGetTextAndHtml() => With(h =>
    {
        h.Fill("A1", ["a", 1.5], ["b\nc", 2]);
        h.Book.Editor.SetFormat(h.Sheet, new[] { ViewHarness.R("A1") }, s => s with { Font = s.Font with { Bold = true, Color = SheetColor.Rgb(0xFF0000) },
            Fill = CellFill.Solid(SheetColor.Rgb(0x00FF00)) });
        h.Select("A1:B2").Key(Key.C, ctrl: true);
        Assert.Equal("a\t1,5\r\n\"b\nc\"\t2\r\n", h.Clipboard!.GetData(DataFormats.UnicodeText));
        var html = (string)h.Clipboard.GetData(DataFormats.Html)!;
        Assert.StartsWith("Version:1.0", html);
        Assert.Contains("font-weight:bold", html);
        Assert.Contains("background:#00FF00", html);
        Assert.Contains("b<br>c", html);
        Assert.Contains("x:num=\"1.5\"", html);
        // the offsets point at what they say
        var bytes = System.Text.Encoding.UTF8.GetBytes(html);
        int At(string name) => int.Parse(html.AsSpan(html.IndexOf(name, StringComparison.Ordinal) + name.Length, 10));
        Assert.StartsWith("<table", System.Text.Encoding.UTF8.GetString(bytes, At("StartFragment:"), At("EndFragment:") - At("StartFragment:")));
        Assert.StartsWith("<html", System.Text.Encoding.UTF8.GetString(bytes, At("StartHTML:"), 5));
    });

    [Fact]
    public void TablesOfOtherProgramsArriveWithTheirLooks() => With(h =>
    {
        var data = new DataObject();
        data.SetData(DataFormats.Html, """
            Version:1.0
            <html><head><style>.xl1 {font-weight:700; background:#FFFF00; mso-number-format:"0\.00";}</style></head><body>
            <table><tr><td class=xl1 colspan=2>Nagłówek &amp; co</td></tr><tr><td style="color:rgb(255, 0, 0)">1,5</td><td align=right><b>x</b><br>y</td></tr></table></body></html>
            """);
        h.Clipboard = data;
        h.Select("B2").Key(Key.V, ctrl: true);
        Assert.Equal("Nagłówek & co", h.Text("B2"));
        Assert.True(h.Sheet.Style(1, 1).Font.Bold);
        Assert.Equal(SheetColor.Rgb(0xFFFF00), h.Sheet.Style(1, 1).Fill.Foreground);
        Assert.Equal(ViewHarness.R("B2:C2"), h.Sheet.MergeAt(1, 1));
        Assert.Equal(CellValue.Of(1.5), h.Sheet.Value(2, 1));
        Assert.Equal(SheetColor.Rgb(0xFF0000), h.Sheet.Style(2, 1).Font.Color);
        Assert.Equal("x\ny", h.Sheet.Value(2, 2).Text);
        h.Key(Key.Z, ctrl: true);
        Assert.Equal("", h.Text("B2")); // one step of undo
        Assert.Null(h.Sheet.MergeAt(1, 1));
    });

    [Fact]
    public void PlainTextIsTyped() => With(h =>
    {
        h.Clipboard = new DataObject(DataFormats.UnicodeText, "1\t2,5\r\n\"a \"\"b\"\"\"\t=1+1\r\n");
        h.Select("A1").Key(Key.V, ctrl: true);
        Assert.Equal(["1", "2,5", "a \"b\"", "2"], new[] { "A1", "B1", "A2", "B2" }.Select(h.Text));
        Assert.Equal("A1:B2", h.Selected);
    });

    [Fact]
    public void CellsGoToAnotherWorkbook() => With(h =>
    {
        h.Fill("A1", [2, 3]).Type("C1", "=A1*B1");
        h.Book.Editor.SetFormat(h.Sheet, new[] { ViewHarness.R("C1") }, s => s with { Fill = CellFill.Solid(SheetColor.Theme(4)) });
        h.Select("A1:C1").Key(Key.C, ctrl: true);
        using var other = new ViewHarness();
        other.Clipboard = h.Clipboard;
        other.Select("B5").Key(Key.V, ctrl: true);
        Assert.Equal("6", other.Text("D5"));
        Assert.Equal("B5*C5", other.Formula("D5"));
        Assert.Equal(ColorKind.Rgb, other.Sheet.Style(4, 3).Fill.Foreground.Kind);
    });

    [Fact]
    public void TwoViewsOfOneWorkbookShareWhatWasCopied() => With(h =>
    {
        h.Fill("A1", [2, 3]).Type("C1", "=A1*B1").Type("C2", "=$A$1+A1");
        h.Book.Editor.SetFormat(h.Sheet, new[] { ViewHarness.R("C1") }, s => s with { Fill = CellFill.Solid(SheetColor.Theme(4)) });
        h.Select("C1:C2").Key(Key.C, ctrl: true);
        using var other = new ViewHarness(h.Book) { Clipboard = h.Clipboard };
        // formulas follow, and colors stay colors of the theme: these are its own cells
        other.Select("D5").Key(Key.V, ctrl: true);
        Assert.Equal(("B5*C5", "$A$1+B5"), (other.Formula("D5"), other.Formula("D6")));
        Assert.Equal(ColorKind.Theme, other.Sheet.Style(4, 3).Fill.Foreground.Kind);
        // rows put in above: the copied cells moved, and what is pasted is still them
        h.Book.Editor.InsertRows(h.Sheet, 0, 2);
        other.Select("F9").Key(Key.V, ctrl: true);
        Assert.Equal("D9*E9", other.Formula("F9"));
        // values only, and pasted in the first view again
        h.Select("H1").Key(Key.V, ctrl: true, shift: true);
        Assert.Equal(("6", null), (h.Text("H1"), h.Formula("H1")));

        // cut here, put there: moved, and nothing waits any more in either
        h.Select("C3").Key(Key.X, ctrl: true);
        other.Clipboard = h.Clipboard;
        other.Select("C8").Key(Key.V, ctrl: true);
        Assert.Equal(("", "A3*B3"), (h.Text("C3"), other.Formula("C8")));
        Assert.Empty(h.View.Surface.Copied);

        // the view it was copied in is closed: formulas are still formulas
        IDataObject? left;
        using (var third = new ViewHarness(h.Book))
        {
            third.Select("C8").Key(Key.C, ctrl: true);
            left = third.Clipboard;
        }
        other.Clipboard = left;
        other.Select("D9").Key(Key.V, ctrl: true);
        Assert.Equal("B4*C4", other.Formula("D9"));
        Assert.Empty(other.Messages);
    });

    [Fact]
    public void WhatWasCopiedOutlivesItsWorkbook() => GridHarness.OnUi(() =>
    {
        IDataObject? clipboard;
        WeakReference Copied()
        {
            using var h = new ViewHarness();
            h.Fill("A1", [2, 3]).Type("C1", "=A1*B1").Type("A2", "tytuł");
            h.Book.Editor.SetFormat(h.Sheet, new[] { ViewHarness.R("C1") }, s => s with { Fill = CellFill.Solid(SheetColor.Theme(4)) });
            h.Book.Editor.Merge(h.Sheet, ViewHarness.R("A2:C2"), center: false);
            h.Select("A1:C2").Key(Key.C, ctrl: true);
            clipboard = h.Clipboard;
            // changed after it was copied: it is still what it was
            h.Type("A1", "50");
            return new WeakReference(h.Book);
        }
        var source = Copied();
        for (var i = 0; i < 5 && source.IsAlive; i++)
        {
            GridHarness.Pump();
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
        using var other = new ViewHarness { Clipboard = clipboard };
        other.Select("B5").Key(Key.V, ctrl: true);
        Assert.Equal(("2", "6", "B5*C5", "tytuł"), (other.Text("B5"), other.Text("D5"), other.Formula("D5"), other.Text("B6")));
        Assert.Equal(ColorKind.Rgb, other.Sheet.Style(4, 3).Fill.Foreground.Kind);
        Assert.Equal(ViewHarness.R("B6:D6"), other.Sheet.Merges[0]);
        // something else was copied in another program
        var text = new DataObject();
        text.SetData(DataFormats.UnicodeText, "x");
        other.Clipboard = text;
        other.Select("A1").Key(Key.V, ctrl: true);
        Assert.Equal("x", other.Text("A1"));
    });

    // ───────────── filter, sums ─────────────

    [Fact]
    public void TheFilterListCountsAndFilters() => With(h =>
    {
        h.Fill("A1", ["Miasto", "Kwota"], ["Kraków", 5], ["Gdańsk", 7], ["Kraków", 9], [null, 1]).Select("A1").Key(Key.L, shift: true, ctrl: true);
        Assert.NotNull(h.Sheet.Filter);
        var p = h.View.FilterFor(0);
        Wait(p.Collecting);
        Assert.Equal([("Gdańsk", "1"), ("Kraków", "2"), ("(Puste)", "1")], p.Shown.Select(e => (e.Shown, e.Count)));
        foreach (var e in p.Shown) e.IsChecked = e.Text == "Kraków";
        p.Accept();
        Assert.Equal([false, true, false, true], Enumerable.Range(1, 4).Select(h.Sheet.IsRowHidden));
        h.Select("A1:B4");
        h.View.ClearFilter();
        Assert.DoesNotContain(true, Enumerable.Range(1, 4).Select(h.Sheet.IsRowHidden));
    });

    [Fact]
    public void SumsOfTheSelection() => With(h =>
    {
        h.Fill("A1", [1.5], [2.5], ["x"], [null]).Select("A1:A4");
        GridHarness.Pump();
        Assert.Equal((3, 2), (h.View.Summary!.Count, h.View.Summary.Numbers));
        Assert.Equal(("4", "2"), (h.View.Summary.SumText, h.View.Summary.AverageText));
        h.Select("A1");
        GridHarness.Pump();
        Assert.Null(h.View.Summary);
    });

    [Fact]
    public void TextStopsAtAFormulaThatShowsNothing() => With(h =>
    {
        const string text = "Ten długi tekst nie mieści się w jednej komórce";
        h.Type("A1", text).Type("A2", text).Type("B2", "=\"\"").Select("H20");
        var picture = GridHarness.Draw(h.View.Surface, 600, 200);
        bool Ink(string cell)
        {
            var r = h.View.Surface.CellRect(ViewHarness.R(cell));
            for (var x = (int)r.X + 2; x < r.Right - 2; x++)
                for (var y = (int)r.Y + 2; y < r.Bottom - 2; y++)
                    if ((GridHarness.Pixel(picture, x, y) & 0xFF) < 0x60) return true;
            return false;
        }
        Assert.True(Ink("B1"));
        Assert.False(Ink("B2"));
    });

    [Fact]
    public void AClosedViewCanBeCollected()
    {
        WeakReference? view = null;
        Workbook? book = null;
        GridHarness.OnUi(() =>
        {
            book = Workbook.New(SheetCulture.Polish);
            view = Make(book);
            // work started for it in the background (the summary of the selection) may take a moment to end on a busy computer
            for (var until = Environment.TickCount64 + 60000; view.IsAlive && Environment.TickCount64 < until; Thread.Sleep(20))
            {
                GridHarness.Pump();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
            Assert.False(view.IsAlive); // the workbook lives on and must not hold it
        });
        book!.Dispose();

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        static WeakReference Make(Workbook book)
        {
            var v = new WorkbookView();
            v.Book = book;
            GridHarness.Arrange(v, 600, 400);
            v.Selection!.Select(ViewHarness.R("B2:C5"));
            v.Dispose();
            return new WeakReference(v);
        }
    }

    [Fact]
    public void EveryTextExistsInBothLanguages()
    {
        foreach (var (key, (pl, en)) in SheetTexts.All)
        {
            Assert.False(string.IsNullOrWhiteSpace(pl), key);
            Assert.False(string.IsNullOrWhiteSpace(en), key);
            Assert.Equal(System.Text.RegularExpressions.Regex.Count(pl, @"\{\d\}"), System.Text.RegularExpressions.Regex.Count(en, @"\{\d\}"));
        }
        Assert.Equal("Cut", new SheetLabels()["cut"]);
    }

    private static void Wait(Task t)
    {
        while (!t.IsCompleted) GridHarness.Pump(System.Windows.Threading.DispatcherPriority.Background);
        GridHarness.Pump();
    }
}
