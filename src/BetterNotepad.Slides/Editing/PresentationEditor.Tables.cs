using System.Collections.Immutable;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using BetterNotepad.Office;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Slides.Editing;

// Tables: new ones, their rows, columns and cells. The selection gives the cells: selected ones, the caret's, or the whole table.
public sealed partial class PresentationEditor
{
    private const long UsualRow = 370840;

    // ───────────── new tables ─────────────

    public int AddTable(int rows, int columns, ShapeBox? box = null, string? styleId = null) =>
        AddTable(new TableData([.. Enumerable.Range(0, Math.Clamp(rows, 1, 200)).Select(_ => (IReadOnlyList<CellData?>)[.. Enumerable.Range(0, Math.Clamp(columns, 1, 75)).Select(static _ => new CellData(""))])])
        { ColumnShares = [.. Enumerable.Repeat(1.0, Math.Clamp(columns, 1, 75))], FontSize = 18 }, box, styleId);

    /// <summary>A table with content in one step, as wide as the slide's text.</summary>
    public int AddTable(TableData data, ShapeBox? box = null, string? styleId = null)
    {
        var page = FrontPage;
        int rows = data.Rows.Count, columns = data.Rows.Count == 0 ? 0 : data.Rows.Max(static r => r.Count);
        if (rows == 0 || columns == 0) throw new SlideEditException(SlideEditProblem.NothingSelected);
        var (target, place) = PlaceFor(page, box, "tbl", rows);
        var size = data.FontSize ?? FontFor(rows, place.Height);
        var sz = size == 18 ? "" : $" sz=\"{(int)Math.Round(size * 100)}\"";
        var row = data.FontSize is null && size < 18 ? Units.PtToEmu(size * 1.2 + 7.2) : UsualRow;

        var shares = data.ColumnShares.Count == columns ? data.ColumnShares : [.. Enumerable.Range(0, columns).Select(c => Math.Clamp(data.Rows.Max(r => c < r.Count ? r[c]?.Text.Split('\n').Max(static l => l.Length) ?? 0 : 0), 4, 40) + 2.0)];
        var sum = shares.Sum();
        var widths = shares.Select(s => (long)Math.Round(place.Width * s / sum)).ToArray();
        widths[^1] += place.Width - widths.Sum();

        var cells = data.Rows.Select(r => Enumerable.Range(0, columns).Select(c => Cell(c < r.Count ? r[c] : new CellData(""), sz)).ToImmutableArray()).ToList();
        var style = styleId ?? Presentation.TableStyles.Element["def"] ?? TableStyles.MediumStyle2Accent1;
        var table = Table.New($"<a:tblPr{(data.HeaderRow ? " firstRow=\"1\"" : "")} bandRow=\"1\"><a:tableStyleId>{XmlText.Content(style)}</a:tableStyleId></a:tblPr>", [.. widths.Select(TableColumn.New)], [.. cells.Select(c => TableRow.New(row, c))]);
        // merged cells: their rectangles win over what lies under them
        var edit = new TableEdit(table);
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < data.Rows[r].Count; c++)
                if (data.Rows[r][c] is { } d && (d.RowSpan > 1 || d.ColumnSpan > 1))
                {
                    var range = new CellRange(r, c, Math.Min(r + d.RowSpan, rows) - 1, Math.Min(c + d.ColumnSpan, columns) - 1);
                    if (edit.Pieces.Where(p => range.Contains(p.Row, p.Column)).All(static p => p is { Rows: 1, Columns: 1 })) edit.Merge(range);
                }
        table = edit.Build();

        var id = target?.Id ?? page.FreeId();
        var name = target?.Name is { Length: > 0 } n ? n : $"{Names.Table} {id - 1}";
        place = place with { Height = table.Height };
        var ph = target?.Placeholder is { } own ? PageXml.Ph(own.Type, own.Index, own.Size, own.Vertical) : null;
        var shape = ShapeReader.Read($"<p:graphicFrame><p:nvGraphicFramePr>{PageXml.Names(id, name)}<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp=\"1\"/></p:cNvGraphicFramePr>{(ph is null ? "<p:nvPr/>" : $"<p:nvPr>{ph}</p:nvPr>")}</p:nvGraphicFramePr>"
            + $"{PageXml.Transform(place, "p:xfrm")}<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\">{table.Xml}</a:graphicData></a:graphic></p:graphicFrame>");
        page = target is null ? page.With(page.Shapes.Add(shape)) : page.WithShape(id, _ => shape);
        Apply(SlideEditKind.Table, WithTableStyle(Presentation.With(page), style), Shapes(id) with { Text = new TextRange(new TextPosition(new TextRef(page.Part, id, 0, 0), 0, 0)) });
        return id;

        TableCell Cell(CellData? d, string sz)
        {
            d ??= new CellData("");
            var run = $"<a:rPr lang=\"{NewLanguage}\"{sz}{(d.Bold ? " b=\"1\"" : "")}{(d.Italic ? " i=\"1\"" : "")}" + (d.Color is { } color ? $"><a:solidFill>{SpecXml.Color(color)}</a:solidFill></a:rPr>" : "/>");
            var props = RunProps.From(run);
            var arrangement = d.Align is { } a and not TextAlign.Left ? ParaProps.From($"<a:pPr algn=\"{PropsEdit.AlignName(a)}\"/>") : ParaProps.Empty;
            var text = TextBody.Read(Fragment.Parse("<a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>")).With([.. Clean(d.Text).Split('\r').Select(l => new TextParagraph(l, l.Length == 0 ? [] : [new TextSpan(l.Length, props)], [], arrangement, props))]);
            return TableCell.New(text, d.Fill is { } fill ? $"<a:tcPr>{Specs(page.Part).Fill(FillSpec.Of(fill))}</a:tcPr>" : "<a:tcPr/>");
        }
    }

    /// <summary>The largest usual size with which so many one-line rows fit; at least 8.</summary>
    private static double FontFor(int rows, long height)
    {
        foreach (var size in new double[] { 18, 16, 14, 12, 11, 10, 9 })
            if (rows * Math.Max(size * 1.2 + 7.2, size == 18 ? 29.2 : 0) <= Units.EmuToPt(height)) return size;
        return 8;
    }

    /// <summary>
    /// Where something new comes: the wished place, the selected empty placeholder that takes it, or the space for content on the slide.
    /// </summary>
    private (Shape? Placeholder, ShapeBox Box) PlaceFor(SlidePage page, ShapeBox? box, string type, int rows = 0)
    {
        if (box is { } wished) return (null, wished);
        if (SelectedShapes is [AutoShape { Placeholder: { } ph, Text: null or { IsEmpty: true } } empty] && (ph.Type == type || ph.Type == "obj")) return (empty, BoxOnPage(page, empty));
        var (w, h) = Presentation.SlideSize;
        // the body of the master says where content stands
        var body = Presentation.MasterOf(page)?.FindPlaceholder("body")?.OwnBox ?? new ShapeBox(w / 14, h / 4, w * 6 / 7, h * 5 / 8);
        return (null, rows == 0 ? new ShapeBox(w / 6, h / 10, w * 2 / 3, h * 4 / 5) : body);
    }

    /// <summary>The definition of a style of the program goes into the file with the first table that uses it.</summary>
    private static Presentation WithTableStyle(Presentation d, string id)
    {
        if (d.TableStyles.Element.ChildrenNamed("a:tblStyle").Any(s => string.Equals(s["styleId"], id, StringComparison.OrdinalIgnoreCase)) || TableStyles.BuiltIn(id) is not { } style) return d;
        return d with { TableStyles = d.TableStyles.Change((e, root) => e.Append(root, style.Xml)) };
    }

    // ───────────── cells ─────────────

    /// <summary>The table and cells operations work on; null when no table is selected.</summary>
    public (int Table, CellRange Cells)? TableAtSelection() => TryTable(out var t, out var cells) ? (t.Id, cells) : null;

    private bool TryTable([NotNullWhen(true)] out TableShape? table, out CellRange cells)
    {
        cells = default;
        table = Selection.Shapes is [var id] ? Page?.Find(id) as TableShape : null;
        if (table is null || table.Table.Rows.IsEmpty) return false;
        cells = Selection.Cells ?? (Selection.Text is { Text: { InCell: true } at } ? Covering(table.Table, new CellRange(at.Row, at.Column)) : new CellRange(0, 0, table.Table.Rows.Length - 1, table.Table.Columns.Length - 1));
        return true;
    }

    private void ChangeTable(Func<TableEdit, CellRange, CellRange?> change)
    {
        var page = FrontPage;
        if (!TryTable(out var shape, out var cells)) return;
        var edit = new TableEdit(shape.Table);
        var next = change(edit, cells);
        if (edit.RowCount == 0 || edit.Columns.Count == 0)
        {
            Apply(SlideEditKind.Table, Remove(page, [shape.Id]), Shapes());
            return;
        }
        var inText = Selection.Text is not null;
        page = page.WithShape(shape.Id, s => Resized((TableShape)s, edit.Build()));
        Apply(SlideEditKind.Table, page, next is not { } n ? Selection : inText ? CaretIn(shape.Id, n.FirstRow, n.FirstColumn) : Selection with { Text = null, Cells = n });
    }

    private SlideSelection CaretIn(int table, int row, int column) => Selection with { Shapes = [table], Cells = null, Text = new TextRange(new TextPosition(new TextRef(Selection.Page, table, row, column), 0, 0)) };

    /// <summary>The table in its frame, which is as large as its columns and rows.</summary>
    private static TableShape Resized(TableShape shape, Table table)
    {
        var made = shape.With(table);
        if (shape.OwnBox is { } b && b.Width == table.Width && b.Height == table.Height) return made;
        return (TableShape)made.Change((e, s) =>
        {
            if (s.Child("p:xfrm")?.Child("a:ext") is not { } ext) return;
            e.SetAttribute(ext, "cx", table.Width.ToString(CultureInfo.InvariantCulture));
            e.SetAttribute(ext, "cy", table.Height.ToString(CultureInfo.InvariantCulture));
        });
    }

    public void InsertRows(bool below, int count = 1) => ChangeTable((t, c) =>
    {
        var at = below ? c.LastRow + 1 : c.FirstRow;
        t.InsertRows(at, Math.Clamp(count, 1, 200), below ? c.LastRow : c.FirstRow);
        return new CellRange(at, c.FirstColumn, at + count - 1, c.LastColumn);
    });

    public void InsertColumns(bool right, int count = 1) => ChangeTable((t, c) =>
    {
        var at = right ? c.LastColumn + 1 : c.FirstColumn;
        t.InsertColumns(at, Math.Clamp(count, 1, 75), right ? c.LastColumn : c.FirstColumn);
        return new CellRange(c.FirstRow, at, c.LastRow, at + count - 1);
    });

    public void DeleteRows() => ChangeTable(static (t, c) =>
    {
        t.DeleteRows(c.FirstRow, c.LastRow);
        return t.RowCount == 0 ? null : new CellRange(Math.Min(c.FirstRow, t.RowCount - 1), c.FirstColumn);
    });

    public void DeleteColumns() => ChangeTable(static (t, c) =>
    {
        t.DeleteColumns(c.FirstColumn, c.LastColumn);
        return t.Columns.Count == 0 ? null : new CellRange(c.FirstRow, Math.Min(c.FirstColumn, t.Columns.Count - 1));
    });

    public void MergeCells() => ChangeTable(static (t, c) =>
    {
        t.Merge(c);
        return new CellRange(c.FirstRow, c.FirstColumn, c.FirstRow, c.FirstColumn);
    });

    public void SplitCells(int rows, int columns) => ChangeTable((t, c) =>
    {
        if (rows * columns > 1) t.Split(t.At(c.FirstRow, c.FirstColumn), Math.Clamp(rows, 1, 50), Math.Clamp(columns, 1, 25));
        return new CellRange(c.FirstRow, c.FirstColumn);
    });

    private void ChangeSizes(int table, Func<Table, Table> change, SlideEditKind kind = SlideEditKind.Table)
    {
        var page = FrontPage;
        Apply(kind, page.WithShape(table, s => s is TableShape t && change(t.Table) is var next && !ReferenceEquals(next, t.Table) ? Resized(t, next) : s), Selection);
    }

    /// <summary>EMU; the table grows or shrinks.</summary>
    public void SetColumnWidth(int table, int column, long width, bool keepTableWidth = false) => ChangeSizes(table, t =>
    {
        width = Math.Max(width, 36000);
        var was = t.Columns[column].Width;
        if (keepTableWidth && column + 1 < t.Columns.Length)
        {
            width = Math.Min(width, was + t.Columns[column + 1].Width - 36000);
            return width == was ? t : t.With(t.Columns.SetItem(column, t.Columns[column].With(width)).SetItem(column + 1, t.Columns[column + 1].With(t.Columns[column + 1].Width + was - width)));
        }
        return width == was ? t : t.With(t.Columns.SetItem(column, t.Columns[column].With(width)));
    });

    public void SetRowHeight(int table, int row, long height) => ChangeSizes(table, t => t.Rows[row].Height == height ? t : t.With(rows: t.Rows.SetItem(row, t.Rows[row].With(Math.Max(height, 1)))));

    /// <summary>What the text needs, found out by the layout; for <see cref="Amend"/>.</summary>
    public void SetRowHeights(int table, IReadOnlyList<long> heights) => ChangeSizes(table, t => t.Rows.Select(static r => r.Height).SequenceEqual(heights) ? t : t.With(rows: [.. t.Rows.Select((r, i) => i < heights.Count ? r.With(Math.Max(heights[i], 1)) : r)]));

    public void DistributeColumns() => ChangeTable(static (t, c) =>
    {
        var count = c.LastColumn - c.FirstColumn + 1;
        var all = Enumerable.Range(c.FirstColumn, count).Sum(i => t.Columns[i].Width);
        for (var i = 0; i < count; i++) t.Columns[c.FirstColumn + i] = t.Columns[c.FirstColumn + i].With(all * (i + 1) / count - all * i / count);
        return null;
    });

    public void DistributeRows() => ChangeTable(static (t, c) =>
    {
        var count = c.LastRow - c.FirstRow + 1;
        var all = Enumerable.Range(c.FirstRow, count).Sum(t.RowHeight);
        for (var i = 0; i < count; i++) t.SetRowHeight(c.FirstRow + i, all * (i + 1) / count - all * i / count);
        return null;
    });

    // ───────────── look ─────────────

    private static string ChangeHead(Table t, Action<XmlEdit, XElem> change)
    {
        var f = Fragment.Parse(t.Head.Length == 0 ? "<a:tblPr/>" : t.Head);
        var edit = new XmlEdit(f);
        change(edit, f.Element);
        return edit.Apply();
    }

    public void SetTableStyle(string styleId)
    {
        if (!TryTable(out var shape, out _)) return;
        var page = FrontPage.WithShape(shape.Id, s => ((TableShape)s).With(((TableShape)s).Table is var t ? t.With(head: ChangeHead(t, (e, p) =>
        {
            e.Set(p, "a:tableStyle", null, Orders.Table);
            e.Set(p, "a:tableStyleId", $"<a:tableStyleId>{XmlText.Content(styleId)}</a:tableStyleId>", Orders.Table);
        })) : t));
        Apply(SlideEditKind.Table, WithTableStyle(Presentation.With(page), styleId), Selection);
    }

    public void SetTableOptions(TableOptions o)
    {
        if (!TryTable(out var shape, out _) || shape.Table.Options == o) return;
        Apply(SlideEditKind.Table, FrontPage.WithShape(shape.Id, s => ((TableShape)s).With(((TableShape)s).Table is var t ? t.With(head: ChangeHead(t, (e, p) =>
        {
            foreach (var (name, on) in new[] { ("firstRow", o.FirstRow), ("firstCol", o.FirstColumn), ("lastRow", o.LastRow), ("lastCol", o.LastColumn), ("bandRow", o.BandedRows), ("bandCol", o.BandedColumns) }) e.SetAttribute(p, name, on ? "1" : null);
        })) : t)), Selection);
    }

    /// <summary>Changes a:tcPr of the selected cells.</summary>
    private void ChangeCells(Action<XmlEdit, XElem, int, int> change, int around = 0)
    {
        var page = FrontPage;
        if (!TryTable(out var shape, out var cells)) return;
        var table = shape.Table;
        for (var r = Math.Max(cells.FirstRow - around, 0); r <= Math.Min(cells.LastRow + around, table.Rows.Length - 1); r++)
            for (var c = Math.Max(cells.FirstColumn - around, 0); c <= Math.Min(cells.LastColumn + around, table.Columns.Length - 1); c++)
            {
                var (row, column) = (r, c);
                table = table.With(r, c, table[r, c].Change((e, x) =>
                {
                    if (x.Child("a:tcPr") is { } p) change(e, p, row, column);
                    else
                    {
                        // a cell without properties gets its own, changed on their own
                        var own = Fragment.Parse("<a:tcPr/>");
                        var inner = new XmlEdit(own);
                        change(inner, own.Element, row, column);
                        if (inner.Any) e.Add(x, inner.Apply(), ["a:txBody", "a:tcPr", "a:extLst"]);
                    }
                }));
            }
        Apply(SlideEditKind.Table, page.WithShape(shape.Id, s => ((TableShape)s).With(table)), Selection);
    }

    public void SetCellFill(FillSpec fill)
    {
        var xml = Specs(Selection.Page).Fill(fill);
        ChangeCells((e, p, _, _) => e.SetOne(p, Orders.Fills, xml, Orders.Cell));
    }

    /// <summary>Lines of the selected cells; neighbors get the same on the shared side, so that no other line shows there.</summary>
    public void SetCellBorders(CellBorders sides, LineSpec line)
    {
        if (!TryTable(out _, out var cells)) return;
        var specs = Specs(Selection.Page);
        ChangeCells((e, p, r, c) =>
        {
            bool inRows = r >= cells.FirstRow && r <= cells.LastRow, inColumns = c >= cells.FirstColumn && c <= cells.LastColumn, inside = inRows && inColumns;
            if (inRows && Edge(c, cells.FirstColumn, cells.LastColumn, CellBorders.Left, CellBorders.Right, CellBorders.InsideVertical)) Put("a:lnL");
            if (inRows && Edge(c + 1, cells.FirstColumn, cells.LastColumn, CellBorders.Left, CellBorders.Right, CellBorders.InsideVertical)) Put("a:lnR");
            if (inColumns && Edge(r, cells.FirstRow, cells.LastRow, CellBorders.Top, CellBorders.Bottom, CellBorders.InsideHorizontal)) Put("a:lnT");
            if (inColumns && Edge(r + 1, cells.FirstRow, cells.LastRow, CellBorders.Top, CellBorders.Bottom, CellBorders.InsideHorizontal)) Put("a:lnB");
            if (inside && sides.HasFlag(CellBorders.DiagonalDown)) Put("a:lnTlToBr");
            if (inside && sides.HasFlag(CellBorders.DiagonalUp)) Put("a:lnBlToTr");

            // the line in front of a column or row: the outer one or one between
            bool Edge(int at, int first, int last, CellBorders before, CellBorders after, CellBorders between) =>
                at == first ? sides.HasFlag(before) : at == last + 1 ? sides.HasFlag(after) : at > first && at <= last && sides.HasFlag(between);

            void Put(string name) => e.Set(p, name, specs.Line(line, p.Child(name) is { } old ? new Fragment(e.Of.Source, old) : Fragment.Parse($"<{name} w=\"12700\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"/>"), false, name), Orders.Cell);
        }, around: 1);
    }

    /// <summary>To the next cell; at the end of the table a new row.</summary>
    public bool NextCell(bool back = false)
    {
        if (Selection.Text is not { Text: { InCell: true } at } || Page?.Find(at.Shape) is not TableShape { Table: var t }) return false;
        var i = at.Row * t.Columns.Length + at.Column;
        do i += back ? -1 : 1;
        while (i >= 0 && i < t.Rows.Length * t.Columns.Length && t[i / t.Columns.Length, i % t.Columns.Length].IsCovered);
        if (i < 0) return false;
        if (i >= t.Rows.Length * t.Columns.Length)
        {
            InsertRows(below: true);
            Select(CaretIn(at.Shape, t.Rows.Length, 0));
            return true;
        }
        var text = new TextRef(at.Page, at.Shape, i / t.Columns.Length, i % t.Columns.Length);
        var body = TextOf(text)!;
        Select(new TextRange(new TextPosition(text, 0, 0), new TextPosition(text, body.Paragraphs.Length - 1, body.Paragraphs[^1].Length)));
        return true;
    }
}
