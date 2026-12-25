using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy;

/// <summary>The title, author, dates and so on of an old file, carried over to the core properties of the new one.</summary>
internal static class OldProperties
{
    private const string Part = "docProps/core.xml", Kind = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";

    public static void Copy(IReadOnlyDictionary<string, byte[]> streams, OfficePackage package)
    {
        if (!streams.TryGetValue("\u0005SummaryInformation", out var data) || Read(data) is not { Count: > 0 } found) return;
        Write(package, new[] { (2, "dc:title"), (3, "dc:subject"), (4, "dc:creator"), (5, "cp:keywords"), (6, "dc:description"), (8, "cp:lastModifiedBy"), (12, "dcterms:created"), (13, "dcterms:modified") }
            .Where(p => found.TryGetValue(p.Item1, out var text) && text.Length > 0).Select(p => (p.Item2, found[p.Item1])));
    }

    /// <summary>The part with the properties, by the names of its elements.</summary>
    public static void Write(OfficePackage package, IEnumerable<(string Name, string Value)> properties)
    {
        var sb = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" "
            + "xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">");
        foreach (var (name, value) in properties) sb.Append($"<{name}{(name.StartsWith("dcterms:", StringComparison.Ordinal) ? " xsi:type=\"dcterms:W3CDTF\"" : "")}>{XmlText.Content(value)}</{name}>");
        package.SetText(Part, sb.Append("</cp:coreProperties>").ToString(), "application/vnd.openxmlformats-package.core-properties+xml");
        package.AddRel("", Kind, Part);
    }

    private static Dictionary<int, string> Read(ReadOnlySpan<byte> d)
    {
        var found = new Dictionary<int, string>();
        int I32(ReadOnlySpan<byte> b, int at) => at >= 0 && at + 4 <= b.Length ? BinaryPrimitives.ReadInt32LittleEndian(b[at..]) : 0;
        var start = I32(d, 44);
        if (d.Length < 48 || start < 48 || start + 8 > d.Length) return found;
        var section = d[start..];
        var count = Math.Min(I32(section, 4), 64);
        var encoding = Encoding.Latin1;
        // the code page of the texts first
        for (var pass = 0; pass < 2; pass++)
        {
            for (var i = 0; i < count; i++)
            {
                int id = I32(section, 8 + i * 8), at = I32(section, 12 + i * 8);
                if (at < 8 || at + 8 > section.Length || (id == 1) != (pass == 0)) continue;
                var value = section[(at + 4)..];
                switch (I32(section, at))
                {
                    case 2 when id == 1: encoding = CodePage(I32(section, at + 4) & 0xFFFF) ?? encoding; break;
                    case 30: found[id] = encoding.GetString(value.Slice(4, Math.Clamp(I32(value, 0), 0, value.Length - 4))).Split('\0')[0]; break;
                    case 31: found[id] = Encoding.Unicode.GetString(value.Slice(4, (int)Math.Clamp(I32(value, 0) * 2L, 0, value.Length - 4))).Split('\0')[0]; break;
                    case 64 when value.Length >= 8 && BinaryPrimitives.ReadInt64LittleEndian(value) is > 0 and < 2650467743999999999 and var time:
                        found[id] = DateTime.FromFileTimeUtc(time).ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);
                        break;
                }
            }
        }
        return found;
    }

    private static Encoding? CodePage(int number)
    {
        try
        {
            return number == 1200 ? Encoding.Unicode : number == 65001 ? Encoding.UTF8 : CodePagesEncodingProvider.Instance.GetEncoding(number);
        }
        catch (Exception e) when (e is ArgumentException or NotSupportedException)
        {
            return null;
        }
    }
}
