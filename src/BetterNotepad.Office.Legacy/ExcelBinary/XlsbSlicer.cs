using System.Text;
using BetterNotepad.Office.Legacy.Excel;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>Slicers: the ones a sheet shows, and what each of them filters.</summary>
internal static class XlsbSlicer
{
    private const string Ns = "xmlns=\"" + XlsbSheet.Ns14 + "\" xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"";

    /// <summary>The name of a cache that filters a cube; null for any other.</summary>
    public static string? NameOfCube(byte[] data)
    {
        var name = "";
        var r = new BrtReader(data);
        while (r.Next())
        {
            if (r.Type == Brt.BeginSlicerCacheDef) name = r.Text();
            else if (r.Type == Brt.BeginSlicerCacheOlapImpl) return name;
        }
        return null;
    }

    /// <summary>Whether one of the slicers belongs to one of these caches.</summary>
    public static bool Uses(byte[] data, HashSet<string> caches)
    {
        var r = new BrtReader(data);
        while (caches.Count > 0 && r.Next())
        {
            if (r.Type != Brt.BeginSlicer) continue;
            r.Skip(17);
            r.Text();
            if (caches.Contains(r.Text())) return true;
        }
        return false;
    }

    public static string ViewsXml(byte[] data)
    {
        var r = new BrtReader(data);
        var sb = new StringBuilder($"{Utf8Xml.Head}<slicers {Ns}>");
        while (r.Next())
        {
            if (r.Type != Brt.BeginSlicer) continue;
            var flags = r.U8();
            int first = r.I32(), columns = r.I32(), level = r.I32(), height = r.I32();
            string name = r.Text(), cache = r.Text();
            var caption = (flags & 2) != 0 ? r.TextOrNull() : null;
            var style = (flags & 4) != 0 ? r.TextOrNull() : null;
            sb.Append($"<slicer name=\"{XlsXml.Attr(name)}\" cache=\"{XlsXml.Attr(cache)}\"{(caption is { Length: > 0 } ? $" caption=\"{XlsXml.Attr(caption)}\"" : "")}{(first > 0 ? $" startItem=\"{first}\"" : "")}{(columns > 1 ? $" columnCount=\"{columns}\"" : "")}"
                + $"{((flags & 1) == 0 ? " showCaption=\"0\"" : "")}{(level > 0 ? $" level=\"{level}\"" : "")}{(style is { Length: > 0 } ? $" style=\"{XlsXml.Attr(style)}\"" : "")}{((flags & 8) != 0 ? " lockedPosition=\"1\"" : "")} rowHeight=\"{height}\"/>");
        }
        return sb.Append("</slicers>").ToString();
    }

    private static string Order(int flags) => ((flags & 3) == 2 ? " sortOrder=\"descending\"" : "") + ((flags & 16) == 0 ? " customListSort=\"0\"" : "")
        + ((flags >> 2 & 3) switch { 0 => " crossFilter=\"none\"", 2 => " crossFilter=\"showItemsWithNoData\"", _ => "" });

    public static string CacheXml(byte[] data)
    {
        var r = new BrtReader(data);
        string head = "", tables = "", values = "", more = "";
        while (r.Next())
        {
            switch (r.Type)
            {
                case Brt.BeginSlicerCacheDef: head = $" name=\"{XlsXml.Attr(r.Text())}\" sourceName=\"{XlsXml.Attr(r.Text())}\""; break;
                case Brt.SlicerCachePivotTables:
                    var sb = new StringBuilder("<pivotTables>");
                    for (var n = r.I32(); n > 0; n--) sb.Append($"<pivotTable tabId=\"{r.I32()}\" name=\"{XlsXml.Attr(r.Text())}\"/>");
                    tables = sb.Length > "<pivotTables>".Length ? sb.Append("</pivotTables>").ToString() : "";
                    break;
                case Brt.BeginSlicerCacheNative:
                    r.Skip(4);
                    var cache = r.U32();
                    var flags = r.U8();
                    values = $"<data><tabular pivotCacheId=\"{cache}\"{Order(flags)}{((flags & 32) == 0 ? " showMissing=\"0\"" : "")}>";
                    while (r.Next() && r.Type != Brt.EndSlicerCacheNative)
                    {
                        if (r.Type != Brt.SlicerCacheNativeItem) continue;
                        var count = r.I32();
                        sb = new StringBuilder($"<items count=\"{count}\">");
                        for (var i = 0; i < count; i++)
                        {
                            int at = r.I32(), state = r.U8();
                            sb.Append($"<i x=\"{at}\"{((state & 1) != 0 ? " s=\"1\"" : "")}{((state & 2) != 0 ? " nd=\"1\"" : "")}/>");
                        }
                        values += sb.Append("</items>");
                    }
                    values += "</tabular></data>";
                    break;
                case Brt.BeginTableSlicerCache:
                    r.Skip(4);
                    int column = r.I32(), table = r.I32();
                    more = $"<extLst><x:ext uri=\"{{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}}\" xmlns:x15=\"{XlsbSheet.Ns15}\"><x15:tableSlicerCache tableId=\"{table}\" column=\"{column}\"{Order(r.U8())}/></x:ext></extLst>";
                    break;
            }
        }
        if (head.Length == 0) throw new InvalidDataException("A slicer has no name.");
        return $"{Utf8Xml.Head}<slicerCacheDefinition {Ns}{head}>{tables}{values}{more}</slicerCacheDefinition>";
    }
}
