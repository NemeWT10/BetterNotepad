using BetterNotepad.Office.Package;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Office.Tests.Pivots;

/// <summary>Typing into the labels of a report: names, places of items, page filters; what cannot be typed changes nothing.</summary>
public class TypingTests
{
    private static (Workbook Book, Worksheet Sheet) Report(Func<PivotTable, PivotTable>? more = null)
    {
        var w = Workbook.New(SheetCulture.English);
        var (s, e) = (w.Sheets[0], w.Editor);
        string[][] rows = [["Region", "Product", "Value"], ["North", "Doors", "1"], ["South", "Doors", "2"], ["West", "Windows", "4"], ["North", "Windows", "8"]];
        for (var r = 0; r < rows.Length; r++)
            for (var c = 0; c < 3; c++) e.SetInput(s, r, c, rows[r][c]);
        var sheet = e.AddSheet(1, "Report");
        e.CreatePivot(e.PivotSourceFor(s, new CellRange(new CellRef(1, 1))), sheet, new CellRef(2, 0), t => (more ?? (x => x))(t.Place(0, PivotAxis.Row).AddValue(2)));
        return (w, sheet);
    }

    private static string Column(Worksheet s, int column = 0) => string.Join('|', Enumerable.Range(0, 9).Select(r => s.Text(r, column).Text)).TrimEnd('|');

    private static PivotRefusal Refused(Action action) => Assert.Throws<PivotException>(action).Reason;

    [Fact]
    public void Labels_get_other_names()
    {
        var (w, s) = Report();
        using var _ = w;
        Assert.Equal("||Row Labels|North|South|West|Grand Total", Column(s));
        w.Editor.TypeInPivot(s, 3, 0, "Top");
        w.Editor.TypeInPivot(s, 2, 0, "Where");
        w.Editor.TypeInPivot(s, 6, 0, "All");
        w.Editor.TypeInPivot(s, 2, 1, "Money");
        Assert.Equal("||Where|Top|South|West|All", Column(s));
        Assert.Equal("||Money|9|2|4|15", Column(s, 1));
        // its own name again is no name of its own any more
        w.Editor.TypeInPivot(s, 3, 0, "North");
        Assert.Null(w.PivotTables.Single().Table.Fields[0].Items[0].Caption);
        while (w.Editor.UndoDepth > 0 && Column(s) != "||Row Labels|North|South|West|Grand Total") w.Editor.Undo();
        Assert.Equal("||Sum of Value|9|2|4|15", Column(s, 1));
    }

    [Fact]
    public void The_name_of_another_item_puts_it_here()
    {
        var (w, s) = Report();
        using var _ = w;
        w.Editor.TypeInPivot(s, 3, 0, "west");
        Assert.Equal("||Row Labels|West|North|South|Grand Total", Column(s));
        Assert.Equal("||Sum of Value|4|9|2|15", Column(s, 1));
    }

    [Fact]
    public void A_page_filter_takes_the_name_of_an_item()
    {
        var (w, s) = Report(t => t.Place(1, PivotAxis.Page));
        using var _ = w;
        Assert.Equal("(All)", s.Text(0, 1).Text);
        w.Editor.TypeInPivot(s, 0, 1, "doors");
        Assert.Equal("Doors||Sum of Value|1|2|3", Column(s, 1));
        w.Editor.TypeInPivot(s, 0, 1, "(all)");
        Assert.Equal("(All)||Sum of Value|9|2|4|15", Column(s, 1));
        Assert.Equal(PivotRefusal.NameInvalid, Refused(() => w.Editor.TypeInPivot(s, 0, 1, "Roofs")));
        w.Editor.TypeInPivot(s, 0, 0, "What");
        Assert.Equal("What", w.PivotTables.Single().Table.NameOf(1));
    }

    [Fact]
    public void What_cannot_be_typed_changes_nothing()
    {
        var (w, s) = Report();
        using var _ = w;
        var depth = w.Editor.UndoDepth;
        Assert.Equal(PivotRefusal.CellNotEditable, Refused(() => w.Editor.TypeInPivot(s, 3, 1, "5")));
        Assert.Equal(PivotRefusal.CellNotEditable, Refused(() => w.Editor.TypeInPivot(s, 20, 9, "5")));
        Assert.Equal(PivotRefusal.NameInvalid, Refused(() => w.Editor.TypeInPivot(s, 3, 0, " ")));
        // a value field cannot be called like a column of the source
        Assert.Equal(PivotRefusal.NameTaken, Refused(() => w.Editor.TypeInPivot(s, 2, 1, "value")));
        w.Editor.TypeInPivot(s, 3, 0, "North");
        Assert.Equal(depth, w.Editor.UndoDepth);
        Assert.Equal("||Row Labels|North|South|West|Grand Total", Column(s));
    }

    [Fact]
    public void Subtotals_and_fields_of_the_tabular_form()
    {
        var (w, s) = Report(t => t.Place(1, PivotAxis.Row).SetForm(PivotForm.Tabular));
        using var _ = w;
        Assert.Equal("||Region|North||North Total|South|South Total|West", Column(s));
        w.Editor.TypeInPivot(s, 5, 0, "Together");
        w.Editor.TypeInPivot(s, 2, 0, "Part");
        Assert.Equal("||Part|North||Together|South|Together|West", Column(s));
        Assert.Equal(PivotRefusal.NameTaken, Refused(() => w.Editor.TypeInPivot(s, 2, 1, "part")));
        using var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        var sheet = again.Sheet("Report")!;
        sheet.EnsureLoaded();
        Assert.Equal("Part", again.PivotTables.Single().Table.NameOf(0));
        Assert.Equal(Column(s), Column(sheet));
    }

    /// <summary>In a workbook with a locked structure nothing that needs a new sheet is done, and nothing half-done stays.</summary>
    [Theory, InlineData("details"), InlineData("pages"), InlineData("new report"), InlineData("copy")]
    public void A_locked_workbook_gets_no_sheets(string what)
    {
        var (w, s) = Report(t => t.Place(1, PivotAxis.Page));
        using var _ = w;
        w.Editor.SetWorkbookProtection(new WorkbookProtection { Structure = true });
        var (before, depth) = (PivotFuzzTests.State(w), w.Editor.UndoDepth);
        var t = w.PivotTables.Single().Table;
        var refused = Assert.Throws<SheetEditException>(() =>
        {
            if (what == "details") w.Editor.ShowPivotDetails(s, 3, 1);
            else if (what == "pages") w.Editor.ShowPivotPages(t, 1);
            else if (what == "copy") w.Editor.CopySheet(s, 1);
            else w.Editor.CreatePivotOnNewSheet(w.SourceNow(t.Cache), w.Sheets[0]);
        });
        Assert.Equal(EditError.Structure, refused.Error);
        Assert.Equal(before, PivotFuzzTests.State(w));
        Assert.Equal((depth, 2), (w.Editor.UndoDepth, w.Sheets.Count));
        // the report itself may still be changed
        w.Editor.SetPivot(t.Place(1, PivotAxis.Row));
    }

    /// <summary>A workbook without pivot tables never touches this code: nothing of it is made while it is opened, edited and saved.</summary>
    [Fact]
    public void Nothing_of_it_is_made_without_pivot_tables()
    {
        using var w = Workbook.New(SheetCulture.English);
        w.Editor.SetInput(w.Sheets[0], 0, 0, "=1+1");
        w.Editor.InsertRows(w.Sheets[0], 0, 1);
        w.Editor.CopySheet(w.Sheets[0], 1);
        w.Editor.DeleteSheet(w.Sheets[1]);
        using var again = Workbook.Open(OfficePackage.Open(w.ToBytes()), w.Culture);
        again.Sheets[0].EnsureLoaded();
        Assert.DoesNotContain(again.Package.PartNames, p => p.Contains("pivot", StringComparison.OrdinalIgnoreCase) || p.Contains("slicer", StringComparison.OrdinalIgnoreCase));
        Assert.Empty(again.PivotTables);
        Assert.Empty(again.SlicerFilters);
    }
}
