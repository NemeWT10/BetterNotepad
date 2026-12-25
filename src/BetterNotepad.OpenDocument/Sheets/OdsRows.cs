using System.Text;
using System.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>
/// The columns and rows of a spreadsheet, taken out of its content before the rest is read as a tree: a tree of a million cells would need
/// gigabytes. What stays of a table are its name, its shapes, names and rules; its rows are walked later, one by one.
/// </summary>
public sealed class OdsRows
{
    private readonly List<(int From, int To)> _tables = [];

    private OdsRows(byte[] data) => Data = data;

    internal byte[] Data { get; }

    /// <summary>
    /// Drawings that stand in cells: by the place of their tag, the number they have among the children of the table's element
    /// <see cref="Shapes"/>, which keeps them with the rest.
    /// </summary>
    internal Dictionary<int, int> ShapeAt { get; } = [];

    internal const string Shapes = "table:shapes-of-cells";

    /// <summary>Where the columns and rows of the tables stand, in the order of the file.</summary>
    internal IReadOnlyList<(int From, int To)> Tables => _tables;

    /// <summary>Takes the rows out of a part; null (and the part as it was) when it holds no spreadsheet.</summary>
    internal static OdsRows? Take(ref byte[] part)
    {
        if (!IsWide(part) && part.AsSpan().IndexOf("spreadsheet"u8) < 0) return null;
        byte[] bytes;
        try
        {
            bytes = Usual(part);
        }
        catch (Exception e) when (e is XmlException or InvalidOperationException or ArgumentException)
        {
            throw new InvalidDataException("The document is damaged.", e);
        }
        var data = bytes.AsSpan();
        var from = data.IndexOf("<office:spreadsheet"u8);
        if (from < 0) return null;
        var rows = new OdsRows(bytes);
        var rest = new MemoryStream();
        var kept = 0;
        var at = from;
        while (data[at..].IndexOf("<table:table "u8) is >= 0 and var next)
        {
            at += next;
            var end = End(data, at);
            var tags = new OdsTags(data, at, end);
            tags.Next();
            if (tags.IsEmpty)
            {
                rows._tables.Add((at, at));
                at = tags.After;
                continue;
            }
            // what stands in front of the columns: a title, shapes, forms
            var first = -1;
            while (tags.Next() && !tags.IsEnd)
            {
                if (IsGrid(tags.Name))
                {
                    first = tags.Start;
                    break;
                }
                tags.SkipElement();
            }
            if (first < 0)
            {
                rows._tables.Add((at, at));
                at = end;
                continue;
            }
            // what stands behind the last row: names, rules
            var last = first;
            foreach (var name in (ReadOnlySpan<string>)["table:table-row", "table:table-row-group", "table:table-rows", "table:table-header-rows", "table:table-column", "table:table-columns", "table:table-column-group", "table:table-header-columns"])
                last = Math.Max(last, Last(data[first..end], Encoding.ASCII.GetBytes(name)) + first);
            rows._tables.Add((first, last));
            rest.Write(data[kept..first]);
            rows.KeepShapes(data, first, last, rest);
            kept = last;
            at = end;
        }
        if (rows._tables.Count == 0) return null;
        rest.Write(data[kept..]);
        part = rest.ToArray();
        return rows;
    }

    private void KeepShapes(ReadOnlySpan<byte> data, int from, int to, MemoryStream rest)
    {
        var number = 0;
        for (var at = from; ;)
        {
            int drawn = data[at..to].IndexOf("<draw:"u8), solid = data[at..to].IndexOf("<dr3d:"u8);
            if (drawn < 0 && solid < 0) break;
            at += drawn < 0 ? solid : solid < 0 ? drawn : Math.Min(drawn, solid);
            var tag = new OdsTags(data, at, to);
            tag.Next();
            if (number == 0) rest.Write("<"u8.ToArray().Concat(Encoding.ASCII.GetBytes(Shapes + ">")).ToArray());
            ShapeAt[at] = number++;
            var end = tag.SkipElement();
            rest.Write(data[at..end]);
            at = end;
        }
        if (number > 0) rest.Write(Encoding.ASCII.GetBytes($"</{Shapes}>"));
    }

    private static bool IsGrid(ReadOnlySpan<byte> name) => name.StartsWith("table:table-"u8) && (name[12..].StartsWith("row"u8) || name[12..].StartsWith("column"u8) || name[12..].StartsWith("header"u8));

    /// <summary>One past the end tag of a table. A cell of an old file may hold a table of its own.</summary>
    private static int End(ReadOnlySpan<byte> data, int at)
    {
        var depth = 0;
        for (var i = at; ;)
        {
            var close = data[i..].IndexOf("</table:table>"u8);
            // an empty table has no end tag
            var head = new OdsTags(data, i, data.Length);
            if (depth == 0 && i == at)
            {
                head.Next();
                if (head.IsEmpty) return head.After;
                depth = 1;
                i = head.After;
                continue;
            }
            if (close < 0) throw new InvalidDataException("The document is damaged: a table is not closed.");
            depth += Count(data.Slice(i, close));
            depth--;
            i += close + "</table:table>"u8.Length;
            if (depth == 0) return i;
        }

        static int Count(ReadOnlySpan<byte> piece)
        {
            var n = 0;
            for (var i = 0; piece[i..].IndexOf("<table:table "u8) is >= 0 and var next;)
            {
                i += next;
                var tag = new OdsTags(piece, i, piece.Length);
                tag.Next();
                if (!tag.IsEmpty) n++;
                i = tag.After;
            }
            return n;
        }
    }

    /// <summary>One past the last tag with this name; 0 when there is none.</summary>
    private static int Last(ReadOnlySpan<byte> piece, ReadOnlySpan<byte> name)
    {
        for (var search = piece; search.LastIndexOf(name) is >= 0 and var at; search = search[..at])
        {
            var after = at + name.Length;
            if (at < 1 || after >= piece.Length || piece[after] is not ((byte)'>' or (byte)' ' or (byte)'/' or (byte)'\n' or (byte)'\r' or (byte)'\t')) continue;
            var start = piece[at - 1] == '<' ? at - 1 : at >= 2 && piece[at - 1] == '/' && piece[at - 2] == '<' ? at - 2 : -1;
            if (start < 0) continue;
            var tag = new OdsTags(piece, start, piece.Length);
            tag.Next();
            return tag.After;
        }
        return 0;
    }

    // ───────────── prefixes ─────────────

    /// <summary>Two bytes for every letter.</summary>
    private static bool IsWide(byte[] part) => part is [0xFE, 0xFF, ..] or [0xFF, 0xFE, ..] or [0, ..] or [_, 0, ..];

    private static readonly string[] Needed = ["office", "table", "text"];

    /// <summary>The part as UTF-8 with the prefixes everybody writes. A file with others — allowed, but nobody makes them — is written anew.</summary>
    private static byte[] Usual(byte[] part)
    {
        if (IsWide(part) || part.AsSpan(0, Math.Min(part.Length, 120)).IndexOf("8859"u8) >= 0) part = Encoding.UTF8.GetBytes(Declared(OdfXml.Decode(part)));
        var head = Encoding.UTF8.GetString(part, 0, Math.Min(part.Length, 16384));
        if (Needed.All(p => head.Contains($"xmlns:{p}=\"{Office.Xml.Namespaces.OpenDocument[p]}\"", StringComparison.Ordinal) || head.Contains($"xmlns:{p}='{Office.Xml.Namespaces.OpenDocument[p]}'", StringComparison.Ordinal))) return part;
        var prefixes = Office.Xml.Namespaces.OpenDocument.ToDictionary(static n => n.Value, static n => n.Key, StringComparer.Ordinal);
        using var reader = XmlReader.Create(new MemoryStream(part), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = OdfXml.MaxLength });
        var to = new MemoryStream();
        using (var writer = XmlWriter.Create(to, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CheckCharacters = false }))
        {
            string Prefix(string uri, string own) => prefixes.GetValueOrDefault(uri, own);
            while (reader.Read())
            {
                switch (reader.NodeType)
                {
                    case XmlNodeType.Element:
                        var isRoot = reader.Depth == 0;
                        var empty = reader.IsEmptyElement;
                        writer.WriteStartElement(Prefix(reader.NamespaceURI, reader.Prefix), reader.LocalName, reader.NamespaceURI);
                        if (isRoot)
                            foreach (var (uri, prefix) in prefixes) writer.WriteAttributeString("xmlns", prefix, null, uri);
                        while (reader.MoveToNextAttribute())
                            if (reader.NamespaceURI == "http://www.w3.org/2000/xmlns/")
                            {
                                if (!prefixes.ContainsKey(reader.Value) && !Office.Xml.Namespaces.OpenDocument.ContainsKey(reader.LocalName) && reader.Prefix.Length > 0) writer.WriteAttributeString("xmlns", reader.LocalName, null, reader.Value);
                            }
                            else if (reader.NamespaceURI.Length == 0) writer.WriteAttributeString(reader.LocalName, reader.Value);
                            else writer.WriteAttributeString(Prefix(reader.NamespaceURI, reader.Prefix), reader.LocalName, reader.NamespaceURI, reader.Value);
                        if (empty) writer.WriteEndElement();
                        break;
                    case XmlNodeType.EndElement: writer.WriteFullEndElement(); break;
                    case XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace when reader.Depth > 0: writer.WriteString(reader.Value); break;
                }
            }
        }
        return to.ToArray();

        // the text says UTF-8 from now on
        static string Declared(string text) => text.StartsWith("<?xml", StringComparison.Ordinal) && text.IndexOf("?>", StringComparison.Ordinal) is > 0 and var end ? "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" + text[(end + 2)..] : text;
    }
}
