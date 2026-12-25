using System.Collections.Immutable;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Model;

/// <summary>Which parts of a table style count.</summary>
public sealed record TableOptions(bool FirstRow = false, bool LastRow = false, bool FirstColumn = false, bool LastColumn = false, bool BandedRows = false, bool BandedColumns = false)
{
    /// <summary>What a new table has.</summary>
    public static readonly TableOptions Usual = new(FirstRow: true, BandedRows: true);
}

/// <summary>
/// A table (a:tbl). Immutable; cells, rows and columns nobody changed keep their XML. Merged cells stay in the grid: the first one has the
/// spans, the others say that they are covered.
/// </summary>
public sealed class Table
{
    private readonly Fragment? _whole;
    private readonly string _head;
    private string? _xml;
    private XElem? _properties;

    private Table(Fragment? whole, string head, ImmutableArray<TableColumn> columns, ImmutableArray<TableRow> rows)
    {
        (_whole, _head, Columns, Rows) = (whole, head, columns, rows);
    }

    public ImmutableArray<TableColumn> Columns { get; }

    public ImmutableArray<TableRow> Rows { get; }

    /// <summary>a:tblPr.</summary>
    public XElem? Properties => _head.Length == 0 ? null : _properties ??= XmlParser.ParseFragment(_head);

    /// <summary>The raw a:tblPr, "" when there is none.</summary>
    internal string Head => _head;

    public TableOptions Options
    {
        get
        {
            var p = Properties;
            return new TableOptions(Is("firstRow"), Is("lastRow"), Is("firstCol"), Is("lastCol"), Is("bandRow"), Is("bandCol"));

            bool Is(string name) => p?.Bool(name) == true;
        }
    }

    public bool RightToLeft => Properties?.Bool("rtl") == true;

    /// <summary>The style's id: "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"; null = none.</summary>
    public string? StyleId => Properties?.Child("a:tableStyleId")?.Text.Trim() is { Length: > 0 } id ? id : null;

    public long Width => Columns.Sum(static c => c.Width);

    /// <summary>The rows' heights as saved; text may need more.</summary>
    public long Height => Rows.Sum(static r => r.Height);

    public TableCell this[int row, int column] => Rows[row].Cells[column];

    /// <summary>The cell that covers a place: itself, or the first one of the merged ones around it.</summary>
    public (int Row, int Column) Owner(int row, int column)
    {
        while (column > 0 && this[row, column].CoveredAcross) column--;
        while (row > 0 && this[row, column].CoveredDown) row--;
        while (column > 0 && this[row, column].CoveredAcross) column--;
        return (row, column);
    }

    /// <summary>As it is saved.</summary>
    public string Xml => _xml ??= _whole is { } w ? w.Xml : Compose();

    internal static Table Read(Fragment f)
    {
        var e = f.Element;
        var columns = ImmutableArray.CreateBuilder<TableColumn>();
        foreach (var c in e.Child("a:tblGrid")?.ChildrenNamed("a:gridCol") ?? []) columns.Add(new TableColumn(ShapeBox.Emu(c, "w"), f.Slice(c)));
        var rows = ImmutableArray.CreateBuilder<TableRow>();
        foreach (var r in e.ChildrenNamed("a:tr"))
        {
            var cells = ImmutableArray.CreateBuilder<TableCell>(columns.Count);
            int from = r.ContentStart, to = r.ContentStart;
            foreach (var c in r.ChildrenNamed("a:tc"))
            {
                if (cells.Count == 0) from = c.Start;
                to = c.End;
                cells.Add(new TableCell(new Fragment(f.Source, c)));
            }
            while (cells.Count < columns.Count) cells.Add(TableCell.New()); // a damaged row
            if (cells.Count > columns.Count && columns.Count > 0) cells.RemoveRange(columns.Count, cells.Count - columns.Count);
            var tag = f.Source[r.Start..r.ContentStart];
            var empty = r.ContentStart == r.End;
            rows.Add(new TableRow(ShapeBox.Emu(r, "h"), cells.ToImmutable(), empty ? tag[..^2] + ">" : tag, empty ? "</a:tr>" : f.Source[to..r.End]));
        }
        if (columns.Count == 0 && rows.Count > 0)
            foreach (var _ in rows[0].Cells) columns.Add(TableColumn.New(914400));
        return new Table(f, e.Child("a:tblPr") is { } p ? f.Slice(p) : "", columns.ToImmutable(), rows.ToImmutable());
    }

    internal static Table New(string head, ImmutableArray<TableColumn> columns, ImmutableArray<TableRow> rows) => new(null, head, columns, rows);

    internal Table With(ImmutableArray<TableColumn>? columns = null, ImmutableArray<TableRow>? rows = null, string? head = null) => new(null, head ?? _head, columns ?? Columns, rows ?? Rows);

    internal Table With(int row, int column, TableCell cell)
    {
        var r = Rows[row];
        return ReferenceEquals(r.Cells[column], cell) ? this : With(rows: Rows.SetItem(row, r.With(r.Cells.SetItem(column, cell))));
    }

    private string Compose()
    {
        var sb = new StringBuilder("<a:tbl>").Append(_head).Append("<a:tblGrid>");
        foreach (var c in Columns) sb.Append(c.Xml);
        sb.Append("</a:tblGrid>");
        foreach (var r in Rows) r.Write(sb);
        return sb.Append("</a:tbl>").ToString();
    }
}

/// <summary>A column: its width in EMU and its a:gridCol.</summary>
public sealed class TableColumn
{
    internal TableColumn(long width, string xml) => (Width, Xml) = (width, xml);

    public long Width { get; }

    internal string Xml { get; }

    internal static TableColumn New(long width) => new(width, $"<a:gridCol w=\"{width}\"><a:extLst><a:ext uri=\"{{9D8B030D-6E8A-4147-A177-3AD203B41FA5}}\"><a16:colId xmlns:a16=\"http://schemas.microsoft.com/office/drawing/2014/main\" val=\"{TableRow.NewId()}\"/></a:ext></a:extLst></a:gridCol>");

    internal TableColumn With(long width)
    {
        if (width == Width) return this;
        var edit = new XmlEdit(Fragment.Parse(Xml));
        edit.SetAttribute(edit.Of.Element, "w", width.ToString(System.Globalization.CultureInfo.InvariantCulture));
        return new TableColumn(width, edit.Apply());
    }
}

/// <summary>A row: its least height in EMU and as many cells as the table has columns.</summary>
public sealed class TableRow
{
    private readonly string _tag, _rest;

    internal TableRow(long height, ImmutableArray<TableCell> cells, string tag, string rest) => (Height, Cells, _tag, _rest) = (height, cells, tag, rest);

    public long Height { get; }

    public ImmutableArray<TableCell> Cells { get; }

    internal static uint NewId() => (uint)Random.Shared.NextInt64(10000, uint.MaxValue);

    internal static TableRow New(long height, ImmutableArray<TableCell> cells) => new(height, cells, $"<a:tr h=\"{height}\">",
        $"<a:extLst><a:ext uri=\"{{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}}\"><a16:rowId xmlns:a16=\"http://schemas.microsoft.com/office/drawing/2014/main\" val=\"{NewId()}\"/></a:ext></a:extLst></a:tr>");

    internal TableRow With(ImmutableArray<TableCell> cells) => new(Height, cells, _tag, _rest);

    internal TableRow With(long height) => height == Height ? this : new TableRow(height, Cells, XmlEdit.WithAttribute(_tag[..^1], "h", height.ToString(System.Globalization.CultureInfo.InvariantCulture)) + ">", _rest);

    internal void Write(StringBuilder sb)
    {
        sb.Append(_tag);
        foreach (var c in Cells) sb.Append(c.Xml);
        sb.Append(_rest);
    }
}

/// <summary>A cell: its text, its look (a:tcPr) and how many places it covers.</summary>
public sealed class TableCell
{
    private readonly Fragment _whole;
    private readonly bool _changed;
    private TextBody? _text;
    private string? _xml;

    internal TableCell(Fragment whole, TextBody? text = null) => (_whole, _text, _changed) = (whole, text, text is not null);

    internal static TableCell New(TextBody? text = null, string properties = "<a:tcPr/>") =>
        new(Fragment.Parse($"<a:tc>{text?.Xml ?? "<a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>"}{properties}</a:tc>"));

    public TextBody Text => _text ??= TextBody.Read(_whole.Element.Child("a:txBody") is { } e ? new Fragment(_whole.Source, e) : Fragment.Parse("<a:txBody/>"));

    /// <summary>a:tcPr: margins, anchor, borders, fill.</summary>
    public XElem? Properties => _whole.Element.Child("a:tcPr");

    public int ColumnSpan => Math.Max(_whole.Element.Int("gridSpan") ?? 1, 1);
    public int RowSpan => Math.Max(_whole.Element.Int("rowSpan") ?? 1, 1);

    /// <summary>Covered by a cell to the left.</summary>
    public bool CoveredAcross => _whole.Element.Bool("hMerge") == true;

    /// <summary>Covered by a cell above.</summary>
    public bool CoveredDown => _whole.Element.Bool("vMerge") == true;

    public bool IsCovered => CoveredAcross || CoveredDown;

    public string Xml => _xml ??= !_changed ? _whole.Xml : _whole.Element.Child("a:txBody") is { } e
        ? string.Concat(_whole.Source.AsSpan(_whole.Element.Start, e.Start - _whole.Element.Start), _text!.Xml, _whole.Source.AsSpan(e.End, _whole.Element.End - e.End)) : _whole.Xml;

    internal TableCell With(TextBody text)
    {
        if (ReferenceEquals(text, _text)) return this;
        return _whole.Element.Child("a:txBody") is not null ? new TableCell(_whole, text) : Change((e, c) => e.Set(c, "a:txBody", text.Xml, ["a:txBody", "a:tcPr", "a:extLst"]));
    }

    /// <summary>Changes the cell's own XML; the text stays the same object.</summary>
    internal TableCell Change(Action<XmlEdit, XElem> change)
    {
        var edit = new XmlEdit(_whole);
        change(edit, _whole.Element);
        if (_changed && _whole.Element.Child("a:txBody") is { } old) edit.Replace(old, _text!.Xml);
        else if (!edit.Any) return this;
        var f = Fragment.Parse(edit.Apply());
        return new TableCell(f, _changed && f.Element.Child("a:txBody") is not null ? _text : null);
    }
}
