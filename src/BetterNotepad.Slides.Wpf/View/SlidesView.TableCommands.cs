using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View;

// Commands for tables: inserting, rows and columns, looks, lines, sizes.
public sealed partial class SlidesView
{
    /// <summary>PowerPoint's "no style, no grid": what clearing a table leaves.</summary>
    private const string PlainTable = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}";

    private static readonly Dictionary<string, (double Side, double Edge)> CellMargins = new() { ["normal"] = (7.2, 3.6), ["none"] = (0, 0), ["narrow"] = (3.6, 3.6), ["wide"] = (10.8, 10.8) };

    private RibbonColor _penColor = RibbonColor.None;
    private double _penWidth = 1;
    private string _penDash = "solid", _lastBorders = "all";

    private bool InTable => TableHere is not null;

    private int RowsHere => TableHere is { Cells: var c } ? c.LastRow - c.FirstRow + 1 : 1;

    private int ColumnsHere => TableHere is { Cells: var c } ? c.LastColumn - c.FirstColumn + 1 : 1;

    private void ConnectTables(RibbonCommands c)
    {
        Set<TableSize>("slides.table.insert", v => Editor.AddTable(v.Rows, v.Columns), can: () => Front is not null);
        Open("slides.table.dialog", () => OpenForm(new FormSpec(Labels["table.new"], [new FormNumber("columns", Labels["table.columns"], 5, RibbonUnit.None, 1, 75), new FormNumber("rows", Labels["table.rows"], 3, RibbonUnit.None, 1, 75)], Labels["ok"],
            v => Edit(() => Editor.AddTable((int)(double)v["rows"], (int)(double)v["columns"])))), () => Front is not null);

        Option("header", static o => o.FirstRow, static (o, v) => o with { FirstRow = v });
        Option("total", static o => o.LastRow, static (o, v) => o with { LastRow = v });
        Option("banded", static o => o.BandedRows, static (o, v) => o with { BandedRows = v });
        Option("first", static o => o.FirstColumn, static (o, v) => o with { FirstColumn = v });
        Option("last", static o => o.LastColumn, static (o, v) => o with { LastColumn = v });
        Option("bandedcols", static o => o.BandedColumns, static (o, v) => o with { BandedColumns = v });

        Set<string>("slides.table.style", v => Editor.SetTableStyle(v), () => TableHere?.Shape.Table.StyleId, () => InTable);
        Act("slides.table.style.clear", ClearTable, () => InTable);
        Set<RibbonColor>("slides.table.shading", v => Editor.SetCellFill(IsNone(v) ? FillSpec.None : FillSpec.Of(ToObject(v))), () => CellLookHere is { } l ? ColorOf(l.Fill) : null, () => InTable);
        Act("slides.table.borders", () => SetBorders(_lastBorders), () => InTable);
        Set<string>("slides.table.borders.set", v => SetBorders(_lastBorders = v), can: () => InTable);
        Set<RibbonColor>("slides.table.borders.color", v => ChangePen(() => _penColor = v), () => _penColor, () => InTable);
        Set<double>("slides.table.borders.width", v => ChangePen(() => _penWidth = v), () => _penWidth, () => InTable);
        Set<string>("slides.table.borders.dash", v => ChangePen(() => _penDash = v), () => _penDash, () => InTable);

        Act("slides.table.delete.rows", Editor.DeleteRows, () => InTable);
        Act("slides.table.delete.columns", Editor.DeleteColumns, () => InTable);
        Act("slides.table.delete.table", () =>
        {
            if (TableHere is not { } t) return;
            SelectShapes([t.Shape.Id]);
            Editor.DeleteShapes();
        }, () => InTable);
        Act("slides.table.row.above", () => Editor.InsertRows(false, RowsHere), () => InTable);
        Act("slides.table.row.below", () => Editor.InsertRows(true, RowsHere), () => InTable);
        Act("slides.table.col.left", () => Editor.InsertColumns(false, ColumnsHere), () => InTable);
        Act("slides.table.col.right", () => Editor.InsertColumns(true, ColumnsHere), () => InTable);
        Act("slides.table.merge", Editor.MergeCells, () => Editor.Selection.Cells is { } s && (s.LastRow - s.FirstRow + 1) * (s.LastColumn - s.FirstColumn + 1) > 1);
        Open("slides.table.split", AskSplit, () => InTable);
        Act("slides.table.distribute.rows", Editor.DistributeRows, () => InTable);
        Act("slides.table.distribute.cols", Editor.DistributeColumns, () => InTable);
        Set<double>("slides.table.height", v => SetRows(v), () => TableHere is { } t ? t.Shape.Table.Rows[t.Cells.FirstRow].Height / 12700.0 : null, () => InTable);
        Set<double>("slides.table.width", v => SetColumns(v), () => TableHere is { } t ? t.Shape.Table.Columns[t.Cells.FirstColumn].Width / 12700.0 : null, () => InTable);
        Set<string>("slides.table.margins.set", v =>
        {
            if (CellMargins.TryGetValue(v, out var m)) OnCells(() => Editor.FormatBody(new BodyFormat { Left = m.Side, Right = m.Side, Top = m.Edge, Bottom = m.Edge }));
        }, () => CellLookHere is { Body: var b } ? CellMargins.FirstOrDefault(m => Math.Abs(m.Value.Side - b.Left) < 0.1 && Math.Abs(m.Value.Edge - b.Top) < 0.1).Key : null, () => InTable);

        void Option(string id, Func<TableOptions, bool> get, Func<TableOptions, bool, TableOptions> set) =>
            Mark("slides.table." + id, v => { if (TableHere is { } t) Editor.SetTableOptions(set(t.Shape.Table.Options, v)); }, () => TableHere is { } t ? get(t.Shape.Table.Options) : false, () => InTable);
    }

    private Resolve.CellLook? CellLookHere => TableHere is { } t && Front is { } page ? Editor.Resolver(page).LookOf(t.Shape.Table)[t.Cells.FirstRow, t.Cells.FirstColumn] : null;

    /// <summary>Carries out something for the selected cells; without any for the whole table.</summary>
    private void OnCells(Action run)
    {
        if (Editor.Selection.Text is null && Editor.Selection.Cells is null && TableHere is { } t) SelectCells(t.Shape.Id, t.Cells);
        run();
    }

    private void ClearTable() => Editor.Group(SlideEditKind.Table, () =>
    {
        if (TableHere is not { } t) return;
        var before = Editor.Selection;
        SelectCells(t.Shape.Id, new CellRange(0, 0, t.Shape.Table.Rows.Length - 1, t.Shape.Table.Columns.Length - 1));
        Editor.SetCellFill(FillSpec.None);
        Editor.SetCellBorders(CellBorders.All | CellBorders.DiagonalDown | CellBorders.DiagonalUp, LineSpec.None);
        Editor.Select(before);
        Editor.SetTableStyle(PlainTable);
    });

    internal static CellBorders SidesOf(string v) => v switch
    {
        "outside" => CellBorders.Outside, "inside" => CellBorders.Inside, "top" => CellBorders.Top, "bottom" => CellBorders.Bottom, "left" => CellBorders.Left, "right" => CellBorders.Right, "insideh" => CellBorders.InsideHorizontal,
        "insidev" => CellBorders.InsideVertical, "diagdown" => CellBorders.DiagonalDown, "diagup" => CellBorders.DiagonalUp, "none" => CellBorders.All | CellBorders.DiagonalDown | CellBorders.DiagonalUp, _ => CellBorders.All,
    };

    private LineSpec Pen => new() { Fill = FillSpec.Of(ToObject(_penColor, "tx1")), Width = _penWidth, Dash = _penDash };

    private void SetBorders(string v) => Editor.SetCellBorders(SidesOf(v), v == "none" ? LineSpec.None : Pen);

    /// <summary>Another pen draws the borders chosen last again: one sees at once what it does.</summary>
    private void ChangePen(Action change)
    {
        change();
        if (_lastBorders != "none") SetBorders(_lastBorders);
        RaiseState();
    }

    private void AskSplit()
    {
        if (TableHere is not { } t) return;
        var merged = t.Shape.Table[t.Cells.FirstRow, t.Cells.FirstColumn];
        OpenForm(new FormSpec(Labels["table.split"], [new FormNumber("columns", Labels["table.columns"], Math.Max(merged.ColumnSpan, merged.RowSpan > 1 ? 1 : 2), RibbonUnit.None, 1, 20), new FormNumber("rows", Labels["table.rows"], merged.RowSpan, RibbonUnit.None, 1, 20)],
            Labels["ok"], v => Edit(() => Editor.SplitCells((int)(double)v["rows"], (int)(double)v["columns"]))));
    }

    private void SetRows(double height)
    {
        if (TableHere is not { } t) return;
        Editor.SetRowHeights(t.Shape.Id, [.. t.Shape.Table.Rows.Select((r, i) => i >= t.Cells.FirstRow && i <= t.Cells.LastRow ? Objects.ShapeFrame.Emu(Math.Max(1, height)) : r.Height)]);
    }

    private void SetColumns(double width)
    {
        if (TableHere is not { } t) return;
        Editor.Group(SlideEditKind.Table, () =>
        {
            for (var i = t.Cells.FirstColumn; i <= t.Cells.LastColumn; i++) Editor.SetColumnWidth(t.Shape.Id, i, Objects.ShapeFrame.Emu(Math.Max(5, width)));
        });
    }
}
