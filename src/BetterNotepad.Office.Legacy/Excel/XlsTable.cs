using System.Text;

namespace BetterNotepad.Office.Legacy.Excel;

/// <summary>A table of a sheet (a "list" in Excel 2003): its columns, totals and look.</summary>
internal sealed class XlsTable
{
    private static readonly string[] Totals = ["", "average", "count", "countNums", "max", "min", "sum", "stdDev", "var", "custom"];

    private sealed record Column(string Name, int Total, string Label, string? Formula, string? TotalFormula, bool Arrow);

    private readonly List<Column> _columns = [];
    private int _row1, _row2, _column1, _column2;
    private bool _header, _total, _filter;
    private string _name = "", _style = "";
    private int _look;

    public int Id { get; private init; }

    /// <summary>What the columns are filtered by, by their number.</summary>
    public SortedDictionary<int, string> Filters { get; } = [];

    /// <summary>Reads the record of a table; null when it is another feature of a sheet or cannot be read.</summary>
    public static XlsTable? Read(XlsBook book, BiffReader r)
    {
        r.Skip(12);
        if (r.U16() != 5) return null;
        r.Skip(5);
        var areas = r.U16();
        r.Skip(6);
        if (areas != 1) return null;
        int row1 = r.U16(), row2 = r.U16(), column1 = r.U16(), column2 = r.U16();
        int source = r.I32(), id = r.I32(), header = r.I32(), totals = r.I32();
        r.Skip(4 + 4 + 4);
        var flags = r.U32();
        r.Skip(16 + 16);
        if ((flags & 0x200) != 0 || source is not (0 or 2)) return null; // a single cell linked to XML, a list of a server
        var t = new XlsTable { Id = id, _row1 = row1, _row2 = row2, _column1 = column1, _column2 = column2, _header = header != 0, _total = totals != 0, _filter = (flags & 2) != 0, _name = r.LongText() };
        var count = r.U16();
        if (count != column2 - column1 + 1) return null;
        if ((flags & 0x4000) != 0) r.LongText();
        if ((flags & 0x100000) != 0) r.LongText();
        for (var i = 0; i < count; i++)
        {
            r.Skip(12);
            int total = r.I32(), totalFormat = r.I32();
            r.Skip(4);
            var bits = r.U32();
            var rowFormat = r.I32();
            r.Skip(4);
            r.LongText();
            var name = r.LongText();
            r.Skip(Math.Max(0, totalFormat));
            r.Skip(Math.Max(0, rowFormat));
            if ((bits & 0x01) != 0)
            {
                var size = r.I32();
                r.Skip(2);
                r.Skip(Math.Max(0, size));
            }
            if ((bits & 0x04) != 0) return null; // a map to XML
            string? Formula()
            {
                var length = r.U16();
                return XlsFormula.ToText(book, r.Bytes(length), length, row1 + header, column1 + i);
            }
            var formula = (bits & 0x08) != 0 ? Formula() : null;
            var totalFormula = (bits & 0x80) != 0 && (bits & 0x100) == 0 ? Formula() : null;
            if ((bits & 0x180) == 0x180) return null;
            var label = (bits & 0x400) != 0 ? r.LongText() : "";
            t._columns.Add(new Column(name, total, label, formula, totalFormula, (bits & 2) == 0));
        }
        return t;
    }

    /// <summary>Newer versions say more about a table in records of their own: its style and its full name.</summary>
    public static void ReadMore(BiffReader r, List<XlsTable> tables)
    {
        r.Skip(12);
        var kind = r.U16();
        var id = r.I32();
        if (tables.Find(t => t.Id == id) is not { } table) return;
        if (kind == 1) (table._look, table._style) = (r.U16(), r.LongText());
        else if (kind == 2 && r.LongText() is { Length: > 0 } name) table._name = name;
    }

    public string ToXml(int number)
    {
        var area = XlsXml.Area(_row1, _row2, _column1, _column2);
        var sb = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
            + $"id=\"{number}\" name=\"{XlsXml.Attr(_name)}\" displayName=\"{XlsXml.Attr(_name)}\" ref=\"{area}\"{(_header ? "" : " headerRowCount=\"0\"")}{(_total ? " totalsRowCount=\"1\"" : " totalsRowShown=\"0\"")}>");
        if (_filter && _header)
        {
            sb.Append($"<autoFilter ref=\"{XlsXml.Area(_row1, _row2 - (_total ? 1 : 0), _column1, _column2)}\">");
            for (var i = 0; i < _columns.Count; i++)
                if (Filters.TryGetValue(i, out var filter) || !_columns[i].Arrow) sb.Append($"<filterColumn colId=\"{i}\"{(_columns[i].Arrow ? "" : " hiddenButton=\"1\"")}>{filter}</filterColumn>");
            sb.Append("</autoFilter>");
        }
        sb.Append($"<tableColumns count=\"{_columns.Count}\">");
        for (var i = 0; i < _columns.Count; i++)
        {
            var c = _columns[i];
            sb.Append($"<tableColumn id=\"{i + 1}\" name=\"{XlsXml.Attr(c.Name).Replace("&#10;", "_x000a_").Replace("&#13;", "_x000d_")}\"");
            var total = Totals.ElementAtOrDefault(c.Total) ?? "";
            if (total == "custom" && c.TotalFormula is null) total = "";
            if (total.Length > 0) sb.Append($" totalsRowFunction=\"{total}\"");
            else if (c.Label.Length > 0) sb.Append($" totalsRowLabel=\"{XlsXml.Attr(c.Label)}\"");
            var inner = (c.Formula is null ? "" : $"<calculatedColumnFormula>{XlsXml.Text(c.Formula)}</calculatedColumnFormula>") + (total != "custom" ? "" : $"<totalsRowFormula>{XlsXml.Text(c.TotalFormula!)}</totalsRowFormula>");
            sb.Append(inner.Length == 0 ? "/>" : $">{inner}</tableColumn>");
        }
        sb.Append("</tableColumns>");
        if (_style.Length > 0)
            sb.Append($"<tableStyleInfo name=\"{XlsXml.Attr(_style)}\" showFirstColumn=\"{_look & 1}\" showLastColumn=\"{_look >> 1 & 1}\" showRowStripes=\"{_look >> 2 & 1}\" showColumnStripes=\"{_look >> 3 & 1}\"/>");
        return sb.Append("</table>").ToString();
    }
}
