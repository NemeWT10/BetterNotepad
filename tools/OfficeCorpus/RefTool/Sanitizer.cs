using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeCorpus.RefTool;

/// <summary>
/// Removes personal data from files Office wrote, by editing their parts (no re-save through Office), and checks that
/// none is left. The strings to look for come from the environment so they never appear on a command line or in output.
/// </summary>
internal static partial class Sanitizer
{
    private const string Author = "Autor Testowy";
    private const string Initials = "AT";

    public static string[] PrivateStrings() =>
        (Environment.GetEnvironmentVariable("OFFICE_PRIVATE") ?? "").Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
        .Where(s => s.Length >= 3).Distinct(StringComparer.OrdinalIgnoreCase).OrderByDescending(s => s.Length).ToArray();

    [GeneratedRegex(@"[A-Za-z0-9._%+-]+@(?!example\.)[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}")]
    private static partial Regex Mail();

    static Sanitizer() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

    public static void Sanitize(string path)
    {
        byte[] data = File.ReadAllBytes(path);
        byte[] clean = IsZip(data) ? CleanZip(data) : CleanBinary(data);
        if (!clean.AsSpan().SequenceEqual(data)) File.WriteAllBytes(path, clean);
    }

    private static bool IsZip(byte[] d) => d.Length > 4 && d[0] == 'P' && d[1] == 'K' && d[2] == 3 && d[3] == 4;

    private static List<(string Name, byte[] Data)> ReadZip(byte[] data)
    {
        using var zip = new ZipArchive(new MemoryStream(data), ZipArchiveMode.Read);
        return zip.Entries.Select(e =>
        {
            using var s = e.Open();
            var copy = new MemoryStream();
            s.CopyTo(copy);
            return (e.FullName, copy.ToArray());
        }).ToList();
    }

    // Printer settings can carry the names of the machine's printers: the parts and every reference to them go.
    private static byte[] CleanZip(byte[] data)
    {
        var entries = ReadZip(data);
        bool printers = entries.Any(e => e.Name.Contains("/printerSettings/", StringComparison.OrdinalIgnoreCase));
        var output = new MemoryStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, bytes) in entries)
            {
                if (name.Contains("/printerSettings/", StringComparison.OrdinalIgnoreCase)) continue;
                byte[] result = bytes;
                if (IsZip(bytes)) result = CleanZip(bytes);
                else if (IsXml(name)) result = CleanXml(name, bytes, printers);
                else if (name.EndsWith(".bin", StringComparison.OrdinalIgnoreCase)) result = CleanBinary(bytes);
                var entry = zip.CreateEntry(name, CompressionLevel.Optimal);
                entry.LastWriteTime = new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var s = entry.Open();
                s.Write(result);
            }
        }
        return output.ToArray();
    }

    private static bool IsXml(string name) =>
        name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) || name.EndsWith(".vml", StringComparison.OrdinalIgnoreCase);

    private static byte[] CleanXml(string name, byte[] bytes, bool printers)
    {
        bool bom = bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF;
        string before = Encoding.UTF8.GetString(bytes, bom ? 3 : 0, bytes.Length - (bom ? 3 : 0));
        string s = before;
        string lower = name.ToLowerInvariant();
        if (lower == "docprops/core.xml")
            s = Regex.Replace(s, @"(<(dc:creator|cp:lastModifiedBy)(?:\s[^>/]*)?>)[^<]*(</\2>)", "$1" + Author + "$3");
        if (lower == "docprops/app.xml")
            s = Regex.Replace(s, @"<(Company|Manager)>[^<]*</\1>", "<$1></$1>");
        s = Regex.Replace(s, "\\b(w|w15):author=\"[^\"]*\"", "$1:author=\"" + Author + "\"");
        s = Regex.Replace(s, "\\bw:initials=\"[^\"]*\"", "w:initials=\"" + Initials + "\"");
        // Authors of the form tc={id} link a note to its threaded comment and must stay.
        s = Regex.Replace(s, "<author>(?!tc=)[^<]*</author>", "<author>" + Author + "</author>");
        if (lower.Contains("person") || lower.EndsWith("people.xml"))
        {
            s = Regex.Replace(s, "\\bdisplayName=\"[^\"]*\"", "displayName=\"" + Author + "\"");
            s = Regex.Replace(s, "\\b((?:w15:)?userId)=\"[^\"]*\"", "$1=\"" + Author + "\"");
            s = Regex.Replace(s, "\\b((?:w15:)?providerId)=\"[^\"]*\"", "$1=\"None\"");
        }
        if (lower == "xl/workbook.xml")
            s = Regex.Replace(s, @"<mc:AlternateContent[^>]*>(?:(?!</mc:AlternateContent>).)*?absPath(?:(?!</mc:AlternateContent>).)*</mc:AlternateContent>", "", RegexOptions.Singleline);
        if (lower == "word/settings.xml")
            s = Regex.Replace(s, "<w:(removePersonalInformation|removeDateAndTime)\\s*/>", "");
        if (printers)
        {
            s = Regex.Replace(s, "<Relationship [^>]*Target=\"[^\"]*printerSettings/[^\"]*\"[^>]*/>", "");
            if (lower.StartsWith("xl/worksheets/") && lower.EndsWith(".xml"))
                s = Regex.Replace(s, "(<pageSetup\\b[^>]*?) r:id=\"[^\"]*\"", "$1");
        }
        foreach (var secret in PrivateStrings()) s = s.Replace(secret, Initials, StringComparison.OrdinalIgnoreCase);
        s = Mail().Replace(s, "test@example.com");
        if (s == before) return bytes;
        var body = Encoding.UTF8.GetBytes(s);
        return bom ? [0xEF, 0xBB, 0xBF, .. body] : body;
    }

    // Old binary formats and OLE parts: overwrite in place with the same length, so the container stays valid.
    private static byte[] CleanBinary(byte[] data)
    {
        byte[] copy = (byte[])data.Clone();
        foreach (var secret in PrivateStrings())
            foreach (var (needle, encoding) in Forms(secret))
            {
                var filler = encoding.GetBytes(Initials.PadRight(secret.Length)[..secret.Length]);
                if (filler.Length != needle.Length) continue;
                for (int at = Find(copy, needle, 0); at >= 0; at = Find(copy, needle, at + needle.Length)) filler.CopyTo(copy, at);
            }
        return copy;
    }

    private static IEnumerable<(byte[] Needle, Encoding Encoding)> Forms(string secret)
    {
        foreach (var encoding in new[] { Encoding.GetEncoding(1250), Encoding.UTF8, Encoding.Unicode, Encoding.BigEndianUnicode })
            yield return (encoding.GetBytes(secret), encoding);
    }

    private static byte Fold(byte b) => b is >= (byte)'A' and <= (byte)'Z' ? (byte)(b + 32) : b;

    private static int Find(byte[] data, byte[] needle, int from)
    {
        for (int i = from; i <= data.Length - needle.Length; i++)
        {
            int k = 0;
            while (k < needle.Length && Fold(data[i + k]) == Fold(needle[k])) k++;
            if (k == needle.Length) return i;
        }
        return -1;
    }

    /// <summary>Places (file or file!part) that still hold a private string or a mail address.</summary>
    public static IEnumerable<string> Check(string path) => Check(path, File.ReadAllBytes(path));

    private static IEnumerable<string> Check(string where, byte[] data)
    {
        if (IsZip(data))
        {
            foreach (var (name, bytes) in ReadZip(data))
                foreach (var hit in Check(where + "!" + name, bytes)) yield return hit;
            yield break;
        }
        foreach (var secret in PrivateStrings())
            if (Forms(secret).Any(f => Find(data, f.Needle, 0) >= 0)) yield return where + " (private name)";
        if (IsXml(where) && Mail().IsMatch(Encoding.UTF8.GetString(data))) yield return where + " (mail address)";
    }
}
