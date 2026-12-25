using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace BetterNotepad.Metadata;

/// <summary>
/// Properties of OpenDocument packages (.odt, .ods, .odp and their templates): meta.xml, the preview picture, and the printer that
/// settings.xml remembers. They have the same names as those of Office files, so everything that shows and edits these works with both.
/// </summary>
internal static class OdfProperties
{
    private const string Meta = "meta.xml", Settings = "settings.xml", Manifest = "META-INF/manifest.xml", Thumbnail = "Thumbnails/thumbnail.png", Prefix = "office.", CustomPrefix = "office.custom.";

    private static readonly XNamespace Office = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
    private static readonly XNamespace M = "urn:oasis:names:tc:opendocument:xmlns:meta:1.0";
    private static readonly XNamespace Config = "urn:oasis:names:tc:opendocument:xmlns:config:1.0";
    private static readonly XNamespace Man = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0";
    private static readonly XNamespace Dc = "http://purl.org/dc/elements/1.1/";
    private static readonly XNamespace XLink = "http://www.w3.org/1999/xlink";

    private sealed record Field(string Key, XName Name, MetadataValueKind Kind, bool Editable, bool Sensitive, bool AlwaysShow);

    private static readonly Field[] Fields =
    [
        new("Title", Dc + "title", MetadataValueKind.Text, true, false, true),
        new("Subject", Dc + "subject", MetadataValueKind.Text, true, false, true),
        new("Author", M + "initial-creator", MetadataValueKind.Text, true, true, true),
        new("Keywords", M + "keyword", MetadataValueKind.Text, true, false, true),
        new("Comments", Dc + "description", MetadataValueKind.Text, true, true, true),
        new("LastModifiedBy", Dc + "creator", MetadataValueKind.Text, true, true, true),
        new("Revision", M + "editing-cycles", MetadataValueKind.Number, true, false, true),
        new("Created", M + "creation-date", MetadataValueKind.DateTime, true, false, true),
        new("Modified", Dc + "date", MetadataValueKind.DateTime, true, false, true),
        new("LastPrinted", M + "print-date", MetadataValueKind.DateTime, true, false, false),
        new("Language", Dc + "language", MetadataValueKind.Text, true, false, false),
        new("Application", M + "generator", MetadataValueKind.Text, true, true, true),
        new("Template", M + "template", MetadataValueKind.Text, false, true, false),
        new("TotalTime", M + "editing-duration", MetadataValueKind.Number, false, false, false),
    ];

    private static readonly (string Key, string Attribute)[] Counts =
        [("Pages", "page-count"), ("Words", "word-count"), ("CharactersWithSpaces", "character-count"), ("Characters", "non-whitespace-character-count"), ("Paragraphs", "paragraph-count")];

    public static bool Is(ZipArchive z) => z.Mode != ZipArchiveMode.Create && z.GetEntry("mimetype") is { } type && z.GetEntry(Manifest) is not null && Kind(type).StartsWith("application/vnd.oasis.opendocument.", StringComparison.Ordinal);

    private static string Kind(ZipArchiveEntry e)
    {
        using var s = e.Open();
        var head = new byte[100];
        return Encoding.ASCII.GetString(head, 0, s.ReadAtLeast(head, head.Length, throwOnEndOfStream: false));
    }

    private static XDocument Load(ZipArchiveEntry e)
    {
        using var s = e.Open();
        using var r = XmlReader.Create(s, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, CheckCharacters = false });
        return XDocument.Load(r, LoadOptions.PreserveWhitespace);
    }

    private static void Save(ZipArchiveEntry e, XDocument doc)
    {
        using var s = e.Open();
        s.SetLength(0);
        using var w = XmlWriter.Create(s, new XmlWriterSettings { Encoding = new UTF8Encoding(false) });
        doc.Save(w);
    }

    /// <summary>In a file with a password the parts are ciphertext; only the list of parts can be read.</summary>
    private static bool IsLocked(ZipArchive z, string part)
    {
        try
        {
            return z.GetEntry(Manifest) is { } m && Load(m).Descendants(Man + "file-entry").Any(e => (string?)e.Attribute(Man + "full-path") == part && e.Element(Man + "encryption-data") is not null);
        }
        catch (XmlException)
        {
            return false;
        }
    }

    private static XElement? Root(XDocument? doc) => doc?.Root?.Element(Office + "meta");

    // ───────────── show ─────────────

    public static void Read(MetadataReport report, ZipArchive z)
    {
        XElement? meta = null;
        try
        {
            if (IsLocked(z, Meta)) report.Warnings.Add("office.coreUnreadable");
            else if (z.GetEntry(Meta) is { } e) meta = Root(Load(e));
        }
        catch (XmlException)
        {
            report.Warnings.Add("office.coreUnreadable");
        }
        report.IsSigned = PackageSignatures.Is(z);
        var group = Show(meta);
        if (z.GetEntry(Thumbnail) is { } picture)
            group.Entries.Add(new MetadataEntry("office.Thumbnail", "meta.office.Thumbnail", picture.Length.ToString(CultureInfo.InvariantCulture), MetadataValueKind.Number, false, true, "Thumbnail"));
        report.Groups.Add(group);
    }

    private static MetadataGroup Show(XElement? meta)
    {
        var group = new MetadataGroup(MetadataGroupId.Office);
        foreach (var f in Fields)
        {
            var found = meta?.Elements(f.Name).ToList() ?? [];
            if (found.Count == 0 && !f.AlwaysShow) continue;
            var text = f.Key switch
            {
                "Template" => (string?)found[0].Attribute(XLink + "href") ?? (string?)found[0].Attribute(XLink + "title") ?? "",
                "TotalTime" => Minutes(found[0].Value),
                _ => string.Join(", ", found.Select(static x => x.Value.Trim()).Where(static x => x.Length > 0)),
            };
            var value = f.Kind == MetadataValueKind.DateTime && Date(text) is { } date ? Txt.Iso(date) : text;
            group.Entries.Add(new MetadataEntry(Prefix + f.Key, "meta.office." + f.Key, Txt.Clip(value), f.Kind, f.Editable, f.Sensitive && text.Length > 0, f.Key));
        }
        if (meta?.Element(M + "document-statistic") is { } counts)
            foreach (var (key, attribute) in Counts)
                if ((string?)counts.Attribute(M + attribute) is { Length: > 0 } n) group.Entries.Add(new MetadataEntry(Prefix + key, "meta.office." + key, Txt.Clip(n), MetadataValueKind.Number, false, false, key));
        foreach (var (key, name, e) in Custom(meta))
        {
            var kind = (string?)e.Attribute(M + "value-type") switch { "float" => MetadataValueKind.Number, "boolean" => MetadataValueKind.Boolean, "date" => MetadataValueKind.DateTime, _ => MetadataValueKind.Text };
            group.Entries.Add(new MetadataEntry(key, "meta.office.Custom", Txt.Clip(e.Value), kind, IsText(e), true, name));
        }
        return group;
    }

    private static bool IsText(XElement e) => (string?)e.Attribute(M + "value-type") is null or "string";

    /// <summary>The user's own properties; a name that is there twice gets a number.</summary>
    private static IEnumerable<(string Key, string Name, XElement Element)> Custom(XElement? meta)
    {
        var used = new HashSet<string>(StringComparer.Ordinal);
        foreach (var e in meta?.Elements(M + "user-defined") ?? [])
        {
            if ((string?)e.Attribute(M + "name") is not { Length: > 0 } name) continue;
            var key = CustomPrefix + name;
            for (var n = 2; !used.Add(key); n++) key = CustomPrefix + name + "#" + n.ToString(CultureInfo.InvariantCulture);
            yield return (key, name, e);
        }
    }

    /// <summary>Times without a zone, the usual case here, are those of the computer.</summary>
    private static DateTimeOffset? Date(string text) => Txt.TryParseIso(text, out var d) ? d.ToLocalTime() : null;

    /// <summary>"PT1H5M12S" in minutes, as Office files say it.</summary>
    private static string Minutes(string duration)
    {
        try
        {
            return ((long)XmlConvert.ToTimeSpan(duration.Trim()).TotalMinutes).ToString(CultureInfo.InvariantCulture);
        }
        catch (Exception e) when (e is FormatException or OverflowException)
        {
            return "";
        }
    }

    // ───────────── edit ─────────────

    public static void Set(ZipArchive z, IReadOnlyDictionary<string, string?> changes, SetResult result)
    {
        if (IsLocked(z, Meta) || z.GetEntry(Meta) is not { } entry || Load(entry) is not { Root: { } top } doc)
        {
            // (every program writes a meta.xml; adding one would need a change of the manifest)
            foreach (var key in changes.Keys) result.Rejected[key] = "notPresent";
            return;
        }
        var meta = Root(doc);
        if (meta is null) top.Add(meta = new XElement(Office + "meta"));
        Change(meta, changes, result);
        if (result.Applied.Count == 0) return;
        Save(entry, doc);
        PackageSignatures.Remove(z);
    }

    private static void Change(XElement meta, IReadOnlyDictionary<string, string?> changes, SetResult result)
    {
        var custom = Custom(meta).ToDictionary(static c => c.Key, static c => c.Element, StringComparer.Ordinal);
        foreach (var (key, given) in changes)
        {
            var value = given?.Trim() ?? "";
            if (key.StartsWith(CustomPrefix, StringComparison.Ordinal))
            {
                if (!custom.TryGetValue(key, out var own)) result.Rejected[key] = "notPresent";
                else if (!IsText(own)) result.Rejected[key] = "notEditable";
                else
                {
                    own.Value = value;
                    result.Applied.Add(key);
                }
                continue;
            }
            if (Array.Find(Fields, f => Prefix + f.Key == key) is not { } field)
            {
                result.Rejected[key] = "unknown";
                continue;
            }
            if (!field.Editable)
            {
                result.Rejected[key] = "notEditable";
                continue;
            }
            if (value.Length > 0 && field.Kind == MetadataValueKind.DateTime)
            {
                if (!Txt.TryParseIso(value, out var date))
                {
                    result.Rejected[key] = "invalidValue";
                    continue;
                }
                value = Txt.Iso(date.ToLocalTime().DateTime);
            }
            else if (value.Length > 0 && field.Kind == MetadataValueKind.Number && !long.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out _))
            {
                result.Rejected[key] = "invalidValue";
                continue;
            }
            // every keyword is an element of its own
            string[] values = value.Length == 0 ? [] : field.Key == "Keywords" ? value.Split([',', ';'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries) : [value];
            var old = meta.Elements(field.Name).ToList();
            var fresh = values.Select(v => new XElement(field.Name, v)).ToArray();
            if (old.Count > 0) old[0].AddBeforeSelf(fresh);
            else meta.Add(fresh);
            foreach (var o in old) o.Remove();
            result.Applied.Add(key);
        }
    }

    // ───────────── clean ─────────────

    public static bool Strip(ZipArchive z, StripOptions o, List<string> removed)
    {
        var changed = Clean(z, o, removed);
        // a signature is for the file as it was
        if (changed && PackageSignatures.Remove(z)) removed.Add("office.signature");
        return changed;
    }

    private static bool Clean(ZipArchive z, StripOptions o, List<string> removed)
    {
        var changed = false;
        if (o.DocumentProperties && !IsLocked(z, Meta) && z.GetEntry(Meta) is { } entry && Load(entry) is var doc && Root(doc) is { HasElements: true } meta)
        {
            if (meta.Elements(M + "user-defined").Any()) removed.Add("office.custom");
            removed.Add("office.core");
            meta.RemoveNodes();
            Save(entry, doc);
            changed = true;
        }
        if (!o.OtherEmbedded) return changed;
        if (z.GetEntry(Thumbnail) is { } picture)
        {
            picture.Delete();
            if (z.GetEntry(Manifest) is { } list)
            {
                var manifest = Load(list);
                var lines = manifest.Descendants(Man + "file-entry").Where(static e => (string?)e.Attribute(Man + "full-path") == Thumbnail).ToList();
                foreach (var l in lines) l.Remove();
                if (lines.Count > 0) Save(list, manifest);
            }
            removed.Add("office.thumbnail");
            changed = true;
        }
        // the name of the printer, and all of its settings, which have the name in them again
        if (!IsLocked(z, Settings) && z.GetEntry(Settings) is { } settings)
        {
            var kept = Load(settings);
            var printers = kept.Descendants(Config + "config-item").Where(static e => (string?)e.Attribute(Config + "name") is "PrinterName" or "PrinterSetup" && e.Value.Length > 0).ToList();
            foreach (var p in printers) p.Value = "";
            if (printers.Count > 0)
            {
                Save(settings, kept);
                removed.Add("office.printer");
                changed = true;
            }
        }
        return changed;
    }

    // ───────────── checks ─────────────

    /// <summary>Parts a change may touch.</summary>
    public static readonly string[] Touched = [Meta, Settings, Manifest, Thumbnail, .. PackageSignatures.OpenDocument];

    // ───────────── flat files ─────────────

    /// <summary>The same document as one XML file: office:meta is an element near its beginning.</summary>
    public static bool IsFlat(ReadOnlySpan<byte> head) =>
        head.IndexOf("office:document"u8) >= 0 && head.IndexOf("urn:oasis:names:tc:opendocument:xmlns:office:1.0"u8) >= 0 && head.IndexOf("office:document-"u8) < 0;

    private static readonly UTF8Encoding Strict = new(false, throwOnInvalidBytes: true);

    private static string Flat(ReadOnlySpan<byte> d) => Strict.GetString(d); // a mark at the beginning stays a character

    /// <summary>The element as it stands in the text; the rest of the file is never parsed and written again.</summary>
    private static (int Start, int End, XElement? Element) FlatMeta(string text)
    {
        var root = text.IndexOf("<office:document", StringComparison.Ordinal);
        var body = text.IndexOf("<office:body", StringComparison.Ordinal);
        var start = text.IndexOf("<office:meta", StringComparison.Ordinal);
        if (root < 0 || start < root || body >= 0 && start > body || text[start + 12] is not ('>' or '/' or ' ' or '\t' or '\r' or '\n')) return (0, 0, null);
        var tag = text.IndexOf('>', start) + 1;
        var end = tag;
        if (text[tag - 2] != '/')
        {
            const string close = "</office:meta>";
            end = text.IndexOf(close, tag, StringComparison.Ordinal) + close.Length;
            if (end < close.Length) throw new InvalidDataException("office:meta does not end.");
        }
        // the names of the prefixes are declared at the root
        var opening = text[root..(text.IndexOf('>', root) + 1)];
        using var r = XmlReader.Create(new StringReader(opening + text[start..end] + "</office:document>"), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, CheckCharacters = false });
        return (start, end, XDocument.Load(r, LoadOptions.PreserveWhitespace).Root!.Element(Office + "meta"));
    }

    public static void ReadFlat(MetadataReport report, ReadOnlySpan<byte> d) => report.Groups.Add(Show(FlatMeta(Flat(d)).Element));

    public static bool SetFlat(ReadOnlySpan<byte> d, IReadOnlyDictionary<string, string?> changes, SetResult result, Stream output)
    {
        var text = Flat(d);
        var (start, end, meta) = FlatMeta(text);
        if (meta is null)
        {
            foreach (var key in changes.Keys) result.Rejected[key] = "notPresent";
            return false;
        }
        Change(meta, changes, result);
        if (result.Applied.Count == 0) return false;
        output.Write(Strict.GetBytes(text[..start] + meta.ToString(SaveOptions.DisableFormatting) + text[end..]));
        return true;
    }

    private const string PrinterItem = "(<config:config-item [^>]*config:name=\"Printer(?:Name|Setup)\"[^>]*(?<!/)>)[^<]+(</config:config-item>)";

    public static bool StripFlat(ReadOnlySpan<byte> d, StripOptions o, List<string> removed, Stream output)
    {
        var text = Flat(d);
        var changed = false;
        if (o.OtherEmbedded)
        {
            var clean = System.Text.RegularExpressions.Regex.Replace(text, PrinterItem, "$1$2");
            if (clean != text)
            {
                (text, changed) = (clean, true);
                removed.Add("office.printer");
            }
        }
        if (o.DocumentProperties && FlatMeta(text) is { Element: { HasElements: true } meta } at)
        {
            if (meta.Elements(M + "user-defined").Any()) removed.Add("office.custom");
            removed.Add("office.core");
            text = text[..at.Start] + "<office:meta/>" + text[at.End..];
            changed = true;
        }
        if (changed) output.Write(Strict.GetBytes(text));
        return changed;
    }

    /// <summary>Everything but the properties and the printer is the same, and the file is still XML.</summary>
    public static void VerifyFlat(ReadOnlySpan<byte> original, ReadOnlySpan<byte> result)
    {
        static string Core(string text)
        {
            var (start, end, _) = FlatMeta(text);
            return System.Text.RegularExpressions.Regex.Replace(text[..start] + text[end..], PrinterItem, "$1$2");
        }
        var now = Flat(result);
        if (Core(Flat(original)) != Core(now)) throw new MetadataException(MetadataErrorCode.VerificationFailed, "The text would change; nothing was written.");
        using var r = XmlReader.Create(new StringReader(now.TrimStart('\uFEFF')), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, CheckCharacters = false });
        while (r.Read())
        {
        }
    }

    /// <summary>What is wrong with the package: its first entry says what it is, unpacked; the parts programs begin with can be read.</summary>
    public static HashSet<string> Problems(ZipArchive z)
    {
        var problems = new HashSet<string>();
        if (z.Entries is not [{ FullName: "mimetype" } first, ..] || first.CompressedLength != first.Length) problems.Add("mimetype is not first");
        foreach (var part in (ReadOnlySpan<string>)[Manifest, Meta, Settings])
        {
            if (z.GetEntry(part) is not { } e || part != Manifest && IsLocked(z, part)) continue;
            try
            {
                Load(e);
            }
            catch (XmlException)
            {
                problems.Add("malformed part " + part);
            }
        }
        return problems;
    }
}
