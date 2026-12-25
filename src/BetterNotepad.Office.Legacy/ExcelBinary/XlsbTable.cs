using System.Text;
using BetterNotepad.Office.Legacy.Excel;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>A table of a sheet.</summary>
internal static class XlsbTable
{
    private static readonly string[] Totals = ["", "average", "count", "countNums", "max", "min", "sum", "stdDev", "var", "custom"];

    public static string ToXml(byte[] data, XlsbBook book)
    {
        var r = new BrtReader(data);
        var formula = new XlsbFormula(book);
        string head = "", filter = "", sort = "", style = "";
        var columns = new List<string>();
        var (row, column) = (0, 0);
        while (r.Next())
        {
            switch (r.Type)
            {
                case Brt.BeginList:
                    var area = BrtArea.Read(r);
                    int kind = r.I32(), id = r.I32(), headers = r.I32(), totals = r.I32(), flags = r.I32();
                    (row, column) = (area.Row1 + headers, area.Column1);
                    string[] formats = ["headerRowDxfId", "dataDxfId", "totalsRowDxfId", "tableBorderDxfId", "headerRowBorderDxfId", "totalsRowBorderDxfId"];
                    var looks = string.Concat(formats.Select(n => r.I32() is >= 0 and var dxf ? $" {n}=\"{dxf}\"" : ""));
                    r.Skip(4); // the connection, which stays behind
                    string? own = r.TextOrNull(), shown = r.TextOrNull(), comment = r.TextOrNull(), headerStyle = r.TextOrNull(), dataStyle = r.TextOrNull(), totalStyle = r.TextOrNull();
                    var name = XlsXml.Attr(shown ?? own ?? "Table" + id);
                    head = $"id=\"{id}\" name=\"{XlsXml.Attr(own ?? shown ?? "Table" + id)}\" displayName=\"{name}\"{Text("comment", comment)} ref=\"{area}\"{(kind == 2 ? " tableType=\"xml\"" : "")}"
                        + (headers == 0 ? " headerRowCount=\"0\"" : "") + (totals > 0 ? $" totalsRowCount=\"{totals}\"" : (flags & 1) == 0 ? " totalsRowShown=\"0\"" : "")
                        + ((flags & 4) != 0 ? " insertRow=\"1\"" : "") + ((flags & 8) != 0 ? " insertRowShift=\"1\"" : "") + ((flags & 16) != 0 ? " published=\"1\"" : "") + looks
                        + Text("headerRowCellStyle", headerStyle) + Text("dataCellStyle", dataStyle) + Text("totalsRowCellStyle", totalStyle);
                    break;
                case Brt.BeginAFilter: filter = XlsbFilter.Read(r); break;
                case Brt.BeginSortState: sort = XlsbFilter.Sort(r); break;
                case Brt.BeginListCol: columns.Add(Column(r, formula, row, column + columns.Count)); break;
                case Brt.TableStyleClient:
                    var look = r.U16();
                    style = $"<tableStyleInfo{Text("name", r.TextOrNull())} showFirstColumn=\"{look & 1}\" showLastColumn=\"{look >> 1 & 1}\" showRowStripes=\"{look >> 2 & 1}\" showColumnStripes=\"{look >> 3 & 1}\"/>";
                    break;
            }
        }
        if (head.Length == 0 || columns.Count == 0) throw new InvalidDataException("A table has no columns.");
        return $"{Utf8Xml.Head}<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" {head}>{filter}{sort}<tableColumns count=\"{columns.Count}\">{string.Concat(columns)}</tableColumns>{style}</table>";
    }

    private static string Text(string name, string? value) => value is { Length: > 0 } ? $" {name}=\"{XlsXml.Attr(value)}\"" : "";

    private static string Column(BrtReader r, XlsbFormula formula, int row, int column)
    {
        int id = r.I32(), total = r.I32(), headerFormat = r.I32(), dataFormat = r.I32(), totalFormat = r.I32();
        r.Skip(4);
        string? unique = r.TextOrNull(), name = r.TextOrNull(), label = r.TextOrNull(), headerStyle = r.TextOrNull(), dataStyle = r.TextOrNull(), totalStyle = r.TextOrNull();
        var body = new StringBuilder();
        string calculated = "", totals = "";
        while (r.Next() && r.Type != Brt.EndListCol)
        {
            if (r.Type is not (Brt.ListCcFmla or Brt.ListTrFmla)) continue;
            var array = r.U8() != 0 ? " array=\"1\"" : "";
            if (formula.Read(r, row, column) is not { Length: > 0 } text) continue;
            if (r.Type == Brt.ListCcFmla) calculated = $"<calculatedColumnFormula{array}>{XlsXml.Text(text)}</calculatedColumnFormula>";
            else totals = $"<totalsRowFormula{array}>{XlsXml.Text(text)}</totalsRowFormula>";
        }
        static string Format(string name, int dxf) => dxf >= 0 ? $" {name}=\"{dxf}\"" : "";
        return $"<tableColumn id=\"{id}\"{Text("uniqueName", unique)} name=\"{XlsXml.Attr(name ?? unique ?? "Column" + id)}\"{(Totals.ElementAtOrDefault(total) is { Length: > 0 } f ? $" totalsRowFunction=\"{f}\"" : "")}{Text("totalsRowLabel", label)}"
            + $"{Format("headerRowDxfId", headerFormat)}{Format("dataDxfId", dataFormat)}{Format("totalsRowDxfId", totalFormat)}{Text("headerRowCellStyle", headerStyle)}{Text("dataCellStyle", dataStyle)}{Text("totalsRowCellStyle", totalStyle)}"
            + (calculated.Length + totals.Length == 0 ? "/>" : $">{calculated}{totals}</tableColumn>");
    }
}
