using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Writing;
using BetterNotepad.Word.Wpf.Layout;
using TableLook = BetterNotepad.Word.Model.TableLook;

namespace BetterNotepad.Word.Wpf.View;

// The table tab of the ribbon.
public sealed partial class WordView
{
    private Table? TableHere => Editor.TableAtSelection() is { } t ? t.Cells.Grid.Table : null;

    private void ConnectTable(RibbonCommands c)
    {
        bool In() => InTable;
        Option("word.table.header", TableLook.FirstRow, true);
        Option("word.table.total", TableLook.LastRow, true);
        Option("word.table.banded", TableLook.NoRowBands, false);
        Option("word.table.first", TableLook.FirstColumn, true);
        Option("word.table.last", TableLook.LastColumn, true);
        Option("word.table.bandedcols", TableLook.NoColumnBands, false);
        Set<string>("word.table.style", s => Editor.SetTableStyle(s), () => TableHere?.Props.Style, In);
        c.Choices("word.table.style", TableStyleChoices);
        Do("word.table.style.clear", () => Editor.SetTableStyle("Normal Table"), In);
        Set<RibbonColor>("word.table.shading", v => Editor.SetCellShading(v.Color is null ? null : ToWord(v)), null, In);
        Do("word.table.borders", () => Editor.SetCellBorders(BorderSides.All, _borderLine), In);
        Set<string>("word.table.borders.set", v => Editor.SetCellBorders(SidesOf(v), v == "none" ? null : _borderLine), null, In);
        c.Add<RibbonColor>("word.table.borders.color", v => _borderLine = _borderLine with { Color = ToWord(v) });
        Do("word.table.delete.rows", Editor.DeleteRows, In);
        Do("word.table.delete.columns", Editor.DeleteColumns, In);
        Do("word.table.delete.table", Editor.DeleteTable, In);
        Open("word.table.delete.cells", () => OpenForm(new FormSpec(Labels["cells.title"], [Choice("what", "cells.what", ["cells.rows", "cells.columns", "cells.contents"], 0)], Labels["ok"], v => Edit((int)v["what"] switch { 0 => Editor.DeleteRows, 1 => Editor.DeleteColumns, _ => () => Editor.DeleteSelection() }))), In);
        Do("word.table.row.above", () => Editor.InsertRows(false), In);
        Do("word.table.row.below", () => Editor.InsertRows(true), In);
        Do("word.table.col.left", () => Editor.InsertColumns(false), In);
        Do("word.table.col.right", () => Editor.InsertColumns(true), In);
        Do("word.table.merge", Editor.MergeCells, () => Document.CellsOf(Editor.Selection) is not null);
        Open("word.table.split", () => Form("split.title", v => Editor.SplitCells((int)(double)v["rows"], (int)(double)v["columns"]), Number("columns", "table.columns", 2, 1, 20), Number("rows", "table.rows", 1, 1, 50)), In);
        Do("word.table.splittable", SplitTable, () => Editor.TableAtSelection() is { Cells.Top: > 0 });
        Set<double>("word.table.height", h => Editor.SetRowHeight(h <= 0 ? null : h), () => CellHere is { } cell ? Math.Round(cell.Bounds.Height, 1) : null, In);
        Set<double>("word.table.width", w => Editor.SetColumnWidth(w), () => CellHere is { } cell ? Math.Round(cell.Bounds.Width, 1) : null, In);
        Set<string>("word.table.autofit.set", FitTable, () => TableHere?.Props.FixedLayout == true ? "fixed" : null, In);
        Do("word.table.distribute.rows", () => Editor.DistributeRows(SelectedHeight()), In);
        Do("word.table.distribute.cols", Editor.DistributeColumns, In);
        Switch("word.table.header.repeat", () => Editor.SetHeaderRow(!RowRepeats), () => RowRepeats, In);
        foreach (var (v, vertical) in new[] { ("top", CellAlign.Top), ("middle", CellAlign.Center), ("bottom", CellAlign.Bottom) })
            foreach (var (h, horizontal) in new[] { ("left", ParaAlign.Left), ("center", ParaAlign.Center), ("right", ParaAlign.Right) })
                Switch($"word.table.align.{v}.{h}", () => Editor.SetCellAlign(vertical, horizontal), () => Format.Align == horizontal && CellPropsHere?.VAlign.GetValueOrDefault() == vertical, In);

        void Option(string id, TableLook flag, bool set) => Check(id, v => { if (Writable()) Edit(() => Editor.FormatTable(t => t with { Look = With(t.Look ?? DefaultLook, flag, v == set) })); }, () => (TableHere?.Props.Look ?? DefaultLook).HasFlag(flag) == set, () => CanEdit && In());

        static TableLook With(TableLook look, TableLook flag, bool on) => on ? look | flag : look & ~flag;
    }

    private const TableLook DefaultLook = TableLook.FirstRow | TableLook.FirstColumn | TableLook.NoColumnBands;

    private bool RowRepeats => Editor.TableAtSelection() is { } t && t.Cells.Top == 0 && t.Cells.Grid.Table.Rows[0].Props.Header == true;

    private CellProps? CellPropsHere => Editor.TableAtSelection() is { } t && t.Cells.Cells.FirstOrDefault() is var g ? t.Cells.Grid.Table.Rows[g.Row].Cells[g.Cell].Props : null;

    /// <summary>The cell of the caret on its page.</summary>
    private CellBox? CellHere => Layout is { } l && l.Document == Document && l.Find(Editor.Caret, _lineEnd, _page) is { } f ? f.Line.Paragraph.Cell : null;

    private double SelectedHeight()
    {
        if (Editor.TableAtSelection() is not { } t || Layout is not { } l) return 0;
        var sum = 0.0;
        foreach (var p in l.Pages)
            foreach (var box in p.AllTables)
                if (box.Path == t.Table && box.Story == Editor.Caret.Story)
                    foreach (var r in box.Rows)
                        if (!r.Repeated && r.Row >= t.Cells.Top && r.Row < t.Cells.Bottom) sum += r.Bottom - r.Top;
        return sum;
    }

    private void FitTable(string how)
    {
        if (Editor.TableAtSelection() is not { } t || Layout is not { } l) return;
        if (how == "fixed")
        {
            Editor.FormatTable(static p => p with { FixedLayout = true });
            return;
        }
        var box = l.Pages.SelectMany(static p => p.AllTables).FirstOrDefault(x => x.Path == t.Table && x.Story == Editor.Caret.Story);
        if (box is null) return;
        var widths = WidthsOf(box);
        var room = Document.CellsOf(Editor.Selection) is null && t.Table.Depth == 0 ? BoxHere is { } b && DrawingBody.RoomOf(b.Drawing, b.Box) is { } inside ? inside : Section is var s ? (s.PageWidth - s.MarginLeft - s.MarginRight) / 20.0 : 450 : box.Bounds.Width;
        if (how == "window")
        {
            var by = room / widths.Sum();
            Editor.SetColumnWidths(t.Table, [.. widths.Select(w => w * by)]);
            return;
        }
        // to the contents: what the longest line of every column needs, all together at most the page
        var need = new double[widths.Length];
        Array.Fill(need, 18);
        foreach (var page in l.Pages)
            foreach (var line in page.AllLines)
                if (line.Paragraph.Cell is { Span: 1 } cell && cell.Table.Path == t.Table && cell.Table.Story == Editor.Caret.Story && cell.Column < need.Length) need[cell.Column] = Math.Max(need[cell.Column], line.Right - line.Paragraph.ColumnLeft + cell.Bounds.Width - cell.Content.Width + 1);
        var total = need.Sum();
        if (total > room)
            for (var i = 0; i < need.Length; i++) need[i] *= room / total;
        Editor.SetColumnWidths(t.Table, need);
    }

    /// <summary>The rows from the caret on become a table of their own, with an empty paragraph between the two.</summary>
    private void SplitTable()
    {
        if (Editor.TableAtSelection() is not { } t || t.Cells.Top == 0) return;
        var story = Editor.Caret.Story;
        var top = t.Cells.Top;
        Editor.Group(EditKind.Table, () =>
        {
            var last = t.Cells.Grid.Table.Rows.Length - 1;
            SelectRows(top, last);
            var lower = Editor.Copy();
            Editor.DeleteRows();
            var after = CaretAfter(t.Table, story);
            Editor.Select(after);
            Editor.InsertParagraph();
            Editor.Paste(lower);
            Editor.Select(Document.Nearest(new DocPosition(story, t.Table.WithLast(t.Table.Last + 1), 0)));

            void SelectRows(int from, int to) => Editor.Select(new DocRange(Document.FirstIn(story, t.Table.CellOf(from, 0)), Document.LastIn(story, t.Table.CellOf(to, t.Cells.Grid.Table.Rows[to].Cells.Length - 1))));
        });
    }

    private DocPosition CaretAfter(BlockPath table, StoryId story)
    {
        var blocks = Document.Container(story, table.Container);
        for (var i = table.Last + 1; i < blocks.Count; i++)
            if (blocks[i] is Paragraph) return new DocPosition(story, table.WithLast(i), 0);
        return Document.End(story);
    }

    /// <summary>Sorts the rows below the header by the column of the caret; a second time the other way round.</summary>
    private void SortRows()
    {
        if (Editor.TableAtSelection() is not { } t) return;
        var table = t.Cells.Grid.Table;
        // merged rows cannot change places
        if (table.Rows.Any(static r => r.Cells.Any(static c => c.Props.Merge != VerticalMerge.None))) return;
        var first = t.Cells.Bottom - t.Cells.Top > 1 ? t.Cells.Top : (table.Props.Look ?? DefaultLook).HasFlag(TableLook.FirstRow) && table.Rows.Length > 2 ? 1 : 0;
        var last = t.Cells.Bottom - t.Cells.Top > 1 ? t.Cells.Bottom : table.Rows.Length;
        var column = t.Cells.Left;
        string Key(TableRow r)
        {
            var at = r.Props.GridBefore;
            foreach (var c in r.Cells)
            {
                at += c.Props.Span;
                if (at > column) return string.Join(' ', c.Blocks.OfType<Paragraph>().Select(static p => p.Text));
            }
            return "";
        }
        var rows = table.Rows[first..last];
        if (rows.Any(r => r.Cells.Length != rows[0].Cells.Length)) return;
        var sorted = rows.OrderBy(Key, NaturalOrder(Labels.Culture)).ToArray();
        if (sorted.SequenceEqual(rows)) Array.Reverse(sorted);
        var story = Editor.Caret.Story;
        // the contents move from row to row, the rows themselves (heights, shading) stay
        Editor.Group(EditKind.Table, () =>
        {
            var copies = sorted.Select(r => Editor.Copy(RowRange(Array.IndexOf(table.Rows, r)))).ToList();
            for (var i = 0; i < copies.Count; i++)
            {
                if (ReferenceEquals(sorted[i], rows[i])) continue;
                Editor.Select(RowRange(first + i));
                Editor.Paste(copies[i]);
            }
            Editor.Select(Document.FirstIn(story, t.Table.CellOf(first, 0)));
        });

        DocRange RowRange(int row) => new(Document.FirstIn(story, t.Table.CellOf(row, 0)), Document.LastIn(story, t.Table.CellOf(row, table.Rows[row].Cells.Length - 1)));
    }

    private IReadOnlyList<RibbonChoice> TableStyleChoices()
    {
        var sheet = Document.Styles;
        var list = new List<RibbonChoice>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var name in BuiltInStyles.Names.Where(static n => n.Contains("Table", StringComparison.Ordinal) && n is not ("Normal Table" or "table of figures")))
            Add(sheet.ByName(name, StyleKind.Table) ?? BuiltInStyles.Ensure(sheet, name, out var id).Get(id));
        foreach (var s in sheet.All.Where(static s => s.Kind == StyleKind.Table && !s.Hidden && !s.IsDefault)) Add(s);
        return list;

        void Add(Style? s)
        {
            if (s is not { Kind: StyleKind.Table } || !seen.Add(s.Name)) return;
            var whole = sheet;
            TablePartFormat? Part(TablePart p) => s.TableParts is { } all && all.TryGetValue(p, out var part) ? part : null;
            var lines = Part(TablePart.WholeTable)?.Table.Borders;
            var header = Part(TablePart.FirstRow);
            Rgba? Fill(TablePartFormat? f) => f?.Cell.Shading?.Fill.Resolve(Document.Theme);
            var line = (lines?.InsideH ?? lines?.Bottom ?? lines?.Top)?.Color.Resolve(Document.Theme) ?? (lines is null ? null : Rgba.Black);
            list.Add(new RibbonChoice(whole.Get(s.Id) is null ? s.Name : s.Id, StyleName(s.Name), new Office.Wpf.Controls.TableLook(Fill(header), Fill(Part(TablePart.Band1Rows)), Fill(Part(TablePart.WholeTable)), line, Rgba.Black) { HeaderInk = header?.Run.Color?.Resolve(Document.Theme), Grid = lines?.InsideV is { Visible: true } }));
        }
    }
}
