using System.Text;
using BetterNotepad.Office.Legacy.Excel;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>
/// The connections of a workbook, for pivot tables whose data comes from a database: they name one and are nothing without it. Nothing is
/// ever connected to; this only keeps what the file says.
/// </summary>
internal static class XlsbConnections
{
    public static string ToXml(byte[] data)
    {
        var r = new BrtReader(data);
        var sb = new StringBuilder($"{Utf8Xml.Head}<connections xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
        var open = false;
        while (r.Next())
        {
            switch (r.Type)
            {
                case Brt.BeginExtConnection:
                    int refreshed = r.U8(), least = r.U8();
                    r.Skip(2);
                    int interval = r.U16(), flags = r.U16(), strings = r.U16(), kind = r.I32(), how = r.I32(), id = r.I32();
                    r.Skip(1);
                    var source = (strings & 1) != 0 ? r.TextOrNull() : null;
                    var file = (strings & 2) != 0 ? r.TextOrNull() : null;
                    var description = (strings & 4) != 0 ? r.TextOrNull() : null;
                    var name = r.Text();
                    static string Text(string name, string? value) => value is { Length: > 0 } ? $" {name}=\"{XlsXml.Attr(value)}\"" : "";
                    sb.Append($"<connection id=\"{id}\"{Text("sourceFile", source)}{Text("odcFile", file)}{((flags & 1) != 0 ? " keepAlive=\"1\"" : "")}{(interval > 0 ? $" interval=\"{interval}\"" : "")}{Text("name", name)}{Text("description", description)} type=\"{Math.Max(0, kind)}\""
                        + $"{(how is 2 or 3 ? $" reconnectionMethod=\"{how}\"" : "")} refreshedVersion=\"{refreshed}\"{(least > 0 ? $" minRefreshableVersion=\"{least}\"" : "")}{((flags & 2) != 0 ? " new=\"1\"" : "")}{((flags & 4) != 0 ? " deleted=\"1\"" : "")}{((flags & 8) != 0 ? " onlyUseConnectionFile=\"1\"" : "")}"
                        + $"{((flags & 16) != 0 ? " background=\"1\"" : "")}{((flags & 64) != 0 ? " saveData=\"1\"" : "")}>");
                    open = true;
                    break;
                case Brt.BeginEcDbProps when open:
                    int command = r.I32(), parts = r.U8();
                    var connection = r.Text();
                    var text = (parts & 2) != 0 ? r.TextOrNull() : null;
                    sb.Append($"<dbPr connection=\"{XlsXml.Attr(connection)}\"{(text is { Length: > 0 } ? $" command=\"{XlsXml.Attr(text)}\"" : "")}{(command is > 0 and not 2 ? $" commandType=\"{command}\"" : "")}/>");
                    break;
                case Brt.EndExtConnection when open:
                    sb.Append("</connection>");
                    open = false;
                    break;
            }
        }
        return sb.Append(open ? "</connection></connections>" : "</connections>").ToString();
    }
}
