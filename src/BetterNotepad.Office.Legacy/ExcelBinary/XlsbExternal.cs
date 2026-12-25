using System.Text;
using BetterNotepad.Office.Legacy.Excel;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>A link to another workbook (or by DDE or OLE to another program): its sheets, names and the values last seen there.</summary>
internal static class XlsbExternal
{
    /// <summary>What formulas need: the names of the sheets and the names defined there.</summary>
    public static void ReadNames(byte[] data, XlsbLink link)
    {
        var r = new BrtReader(data);
        while (r.Next())
        {
            if (r.Type == Brt.SupTabs)
                for (var n = r.I32(); n > 0; n--) link.Sheets.Add(r.Text());
            else if (r.Type == Brt.SupNameStart) link.Names.Add(r.Text());
        }
    }

    public static string ToXml(byte[] data)
    {
        var r = new BrtReader(data);
        var kind = 0;
        string first = "", second = "", name = "";
        var sheets = new List<string>();
        var names = new StringBuilder();
        var cells = new Utf8Xml();
        var (row, refersTo) = (-1, "");
        while (r.Next())
        {
            switch (r.Type)
            {
                case Brt.BeginSupBook: (kind, first, second) = (r.U16(), r.Text(), r.Text()); break;
                case Brt.SupTabs:
                    for (var n = r.I32(); n > 0; n--) sheets.Add(r.Text());
                    break;
                case Brt.SupNameStart: (name, refersTo) = (r.Text(), ""); break;
                case Brt.SupNameFmla: refersTo = Target(r, sheets); break;
                case Brt.SupNameEnd when name.Length > 0:
                    names.Append(kind switch
                    {
                        0 => $"<definedName name=\"{XlsXml.Attr(name)}\"{(refersTo.Length > 0 ? $" refersTo=\"{XlsXml.Attr("=" + refersTo)}\"" : "")}/>",
                        1 => $"<ddeItem name=\"{XlsXml.Attr(name)}\"/>",
                        _ => $"<oleItem name=\"{XlsXml.Attr(name)}\"/>",
                    });
                    break;
                case Brt.ExternTableStart:
                    cells.Raw("<sheetData sheetId=\""u8).Int(r.I32()).Raw((r.U8() & 1) != 0 ? "\" refreshError=\"1\">"u8 : "\">"u8);
                    row = -1;
                    break;
                case Brt.ExternRowHdr:
                    if (row >= 0) cells.Raw("</row>"u8);
                    row = r.I32();
                    cells.Raw("<row r=\""u8).Int(row + 1).Raw("\">"u8);
                    break;
                case Brt.ExternCellBlank or Brt.ExternCellReal or Brt.ExternCellBool or Brt.ExternCellError or Brt.ExternCellString when row >= 0:
                    cells.Raw("<cell r=\""u8).Cell(row, r.I32() & XlsXml.NewLastColumn);
                    switch (r.Type)
                    {
                        case Brt.ExternCellReal: cells.Raw("\"><v>"u8).Number(r.F64()); break;
                        case Brt.ExternCellBool: cells.Raw("\" t=\"b\"><v>"u8).Int(r.U8() & 1); break;
                        case Brt.ExternCellError: cells.Raw("\" t=\"e\"><v>"u8).Raw(XlsbFormula.Error(r.U8())); break;
                        case Brt.ExternCellString: cells.Raw("\" t=\"str\"><v>"u8).Text(r.Text()); break;
                        default: cells.Raw("\"><v>"u8); break;
                    }
                    cells.Raw("</v></cell>"u8);
                    break;
                case Brt.ExternTableEnd:
                    cells.Raw(row >= 0 ? "</row></sheetData>"u8 : "</sheetData>"u8);
                    row = -1;
                    break;
            }
        }
        var sb = new StringBuilder(Utf8Xml.Head + "<externalLink xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
        if (kind == 1) return sb.Append($"<ddeLink ddeService=\"{XlsXml.Attr(first)}\" ddeTopic=\"{XlsXml.Attr(second)}\">").Append(names.Length > 0 ? $"<ddeItems>{names}</ddeItems>" : "").Append("</ddeLink></externalLink>").ToString();
        if (kind == 2) return sb.Append($"<oleLink r:id=\"{XlsXml.Attr(first)}\" progId=\"{XlsXml.Attr(second)}\">").Append(names.Length > 0 ? $"<oleItems>{names}</oleItems>" : "").Append("</oleLink></externalLink>").ToString();
        sb.Append($"<externalBook r:id=\"{XlsXml.Attr(first)}\">");
        if (sheets.Count > 0) sb.Append("<sheetNames>").AppendJoin("", sheets.Select(s => $"<sheetName val=\"{XlsXml.Attr(s)}\"/>")).Append("</sheetNames>");
        if (names.Length > 0) sb.Append("<definedNames>").Append(names).Append("</definedNames>");
        if (cells.Length > 0) sb.Append("<sheetDataSet>").Append(Encoding.UTF8.GetString(cells.Written.Span)).Append("</sheetDataSet>");
        return sb.Append("</externalBook></externalLink>").ToString();
    }

    /// <summary>What a name in the other file stands for: a cell or an area, with the number of its sheet in place of a list of sheets.</summary>
    private static string Target(BrtReader r, List<string> sheets)
    {
        var length = r.I32();
        if (length < 1 || length > r.Left) return "";
        var area = (r.U8() & 0x1F) switch { 0x1A => false, 0x1B => true, _ => (bool?)null };
        // the sheets, then the cells; Excel writes the rows here with two bytes
        if (area is null || length != (area.Value ? 13 : 9) && length != (area.Value ? 17 : 11)) return "";
        var wide = length is 17 or 11;
        int from = r.U16(), to = r.U16(), row1 = Row(), row2 = area.Value ? Row() : row1, column1 = r.U16() & XlsXml.NewLastColumn, column2 = area.Value ? r.U16() & XlsXml.NewLastColumn : column1;
        int Row() => wide ? r.I32() : r.U16();
        if ((uint)from >= (uint)sheets.Count) return "";
        var name = to > from && to < sheets.Count ? sheets[from] + ":" + sheets[to] : sheets[from];
        static string Cell(int row, int column) => "$" + XlsXml.Column(column) + "$" + (row + 1);
        return $"'{name.Replace("'", "''")}'!{Cell(row1, column1)}{(area.Value ? ":" + Cell(row2, column2) : "")}";
    }
}
