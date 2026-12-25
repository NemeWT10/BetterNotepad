using System.Text;
using BetterNotepad.Office.Legacy.Excel;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>Filters and sorting, which sheets, tables and pivot tables write in the same records.</summary>
internal static class XlsbFilter
{
    private static readonly string[] Periods =
    [
        "null", "aboveAverage", "belowAverage", "", "", "", "", "", "tomorrow", "today", "yesterday", "nextWeek", "thisWeek", "lastWeek", "nextMonth", "thisMonth", "lastMonth", "nextQuarter", "thisQuarter",
        "lastQuarter", "nextYear", "thisYear", "lastYear", "yearToDate", "Q1", "Q2", "Q3", "Q4", "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12",
    ];

    private static readonly string[] DateParts = ["year", "month", "day", "hour", "minute", "second"];

    public static readonly string[] IconSets =
    [
        "3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows",
        "5ArrowsGray", "5Rating", "5Quarters", "3Stars", "3Triangles", "5Boxes",
    ];

    /// <summary>The reader stands on the record that begins the filter and ends on the one that closes it.</summary>
    public static string Read(BrtReader r)
    {
        var sb = new StringBuilder($"<autoFilter ref=\"{BrtArea.Read(r)}\">");
        while (r.Next() && r.Type != Brt.EndAFilter)
        {
            if (r.Type == Brt.BeginFilterColumn) sb.Append(Column(r));
            else if (r.Type == Brt.BeginSortState) sb.Append(Sort(r));
        }
        return sb.Append("</autoFilter>").ToString();
    }

    private static string Column(BrtReader r)
    {
        int column = r.I32(), flags = r.U16();
        var head = $"<filterColumn colId=\"{column}\"{((flags & 1) != 0 ? " hiddenButton=\"1\"" : "")}{((flags & 2) != 0 ? " showButton=\"0\"" : "")}>";
        var list = new StringBuilder();
        string open = "", close = "";
        while (r.Next() && r.Type != Brt.EndFilterColumn)
        {
            switch (r.Type)
            {
                case Brt.BeginFilters: (open, close) = (r.I32() != 0 ? "<filters blank=\"1\">" : "<filters>", "</filters>"); break;
                // the same with room for the parts of rich values: what plain values have of it is written the old way
                case Brt.BeginRichFilters:
                    r.Skip(4);
                    (open, close) = (r.I32() != 0 ? "<filters blank=\"1\">" : "<filters>", "</filters>");
                    break;
                case Brt.Filter: list.Append($"<filter val=\"{XlsXml.Attr(r.Text())}\"/>"); break;
                case Brt.DateGroupItem: list.Append(DateGroup(r)); break;
                case Brt.RichFilterDateGroupItem:
                    r.Skip(4);
                    list.Append(DateGroup(r, 6));
                    break;
                case Brt.ColorFilter:
                    var format = r.I32();
                    open = $"<colorFilter{(format >= 0 ? $" dxfId=\"{format}\"" : "")}{(r.I32() == 0 ? " cellColor=\"0\"" : "")}/>";
                    break;
                case Brt.IconFilter:
                    int set = r.I32(), icon = r.I32();
                    if (set is >= 0 and < 17) open = $"<iconFilter iconSet=\"{IconSets[set]}\"{(icon >= 0 ? $" iconId=\"{icon}\"" : "")}/>";
                    break;
                case Brt.Top10Filter:
                    var kind = r.U8();
                    double value = r.F64(), limit = r.F64();
                    open = $"<top10{((kind & 1) == 0 ? " top=\"0\"" : "")}{((kind & 2) != 0 ? " percent=\"1\"" : "")} val=\"{XlsXml.Number(value)}\"{(limit != 0 ? $" filterVal=\"{XlsXml.Number(limit)}\"" : "")}/>";
                    break;
                case Brt.DynamicFilter:
                    var period = r.I32();
                    double from = r.F64(), to = r.F64();
                    if (Periods.ElementAtOrDefault(period) is { Length: > 0 } name)
                        open = $"<dynamicFilter type=\"{name}\"{(from != 0 ? $" val=\"{XlsXml.Number(from)}\"" : "")}{(to != 0 ? $" maxVal=\"{XlsXml.Number(to)}\"" : "")}/>";
                    break;
                case Brt.BeginCustomFilters: (open, close) = (r.I32() != 0 ? "<customFilters and=\"1\">" : "<customFilters>", "</customFilters>"); break;
                case Brt.CustomFilter: list.Append(Custom(r)); break;
            }
        }
        return open.Length == 0 ? (flags & 3) != 0 ? head + "</filterColumn>" : "" : $"{head}{open}{list}{close}</filterColumn>";
    }

    private static string DateGroup(BrtReader r, int unused = 2)
    {
        int[] parts = [r.U16(), r.U16(), r.I32(), r.U16(), r.U16(), r.U16()];
        r.Skip(unused);
        var depth = r.I32();
        if ((uint)depth >= (uint)DateParts.Length) return "";
        return $"<dateGroupItem{string.Concat(Enumerable.Range(0, depth + 1).Select(i => $" {DateParts[i]}=\"{parts[i]}\""))} dateTimeGrouping=\"{DateParts[depth]}\"/>";
    }

    private static string Custom(BrtReader r)
    {
        int kind = r.U8(), sign = r.U8();
        string value;
        switch (kind)
        {
            case 4: value = XlsXml.Number(r.F64()); break;
            case 6:
                r.Skip(8);
                value = r.Text();
                break;
            case 8:
                int code = r.U8(), error = r.U8();
                value = error != 0 ? XlsbFormula.Error(code) : code != 0 ? "TRUE" : "FALSE";
                break;
            case 0x0C: value = ""; break;
            case 0x0E: value = " "; break;
            default: return "";
        }
        var name = sign switch { 1 => "lessThan", 3 => "lessThanOrEqual", 4 => "greaterThan", 5 => "notEqual", 6 => "greaterThanOrEqual", _ => "" };
        return $"<customFilter{(name.Length > 0 ? $" operator=\"{name}\"" : "")} val=\"{XlsXml.Attr(value)}\"/>";
    }

    /// <summary>The order the rows were last brought into; the reader ends on the closing record.</summary>
    public static string Sort(BrtReader r)
    {
        var flags = r.U16();
        var sb = new StringBuilder($"<sortState{((flags & 1) != 0 ? " columnSort=\"1\"" : "")}{((flags & 2) != 0 ? " caseSensitive=\"1\"" : "")}{((flags & 4) != 0 ? " sortMethod=\"stroke\"" : "")} ref=\"{BrtArea.Read(r)}\">");
        while (r.Next() && r.Type != Brt.EndSortState)
        {
            if (r.Type != Brt.BeginSortCond) continue;
            var kind = r.U16();
            var area = BrtArea.Read(r);
            int first = r.I32(), second = r.I32();
            var list = r.TextOrNull();
            var by = (kind >> 1 & 15) switch
            {
                1 => $" sortBy=\"cellColor\"{(first >= 0 ? $" dxfId=\"{first}\"" : "")}",
                2 => $" sortBy=\"fontColor\"{(first >= 0 ? $" dxfId=\"{first}\"" : "")}",
                3 when first is >= 0 and < 17 => $" sortBy=\"icon\" iconSet=\"{IconSets[first]}\"{(second >= 0 ? $" iconId=\"{second}\"" : "")}",
                _ => "",
            };
            sb.Append($"<sortCondition{((kind & 1) != 0 ? " descending=\"1\"" : "")}{by} ref=\"{area}\"{(list is { Length: > 0 } ? $" customList=\"{XlsXml.Attr(list)}\"" : "")}/>");
        }
        return sb.Append("</sortState>").ToString();
    }
}
