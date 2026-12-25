using System.Security.Cryptography;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>
/// An OpenDocument file being written: named parts that become a zip with its manifest, or one flat XML file. Embedded documents (charts,
/// equations) are folders with parts of their own.
/// </summary>
public sealed class OdfPackageWriter(OdfKind kind, bool template)
{
    public const string Version = "1.3";
    public const string Generator = "BetterNotepad";

    /// <param name="Pieces">The data of a large part, one after another.</param>
    private sealed record Part(IReadOnlyList<ReadOnlyMemory<byte>> Pieces, string Type)
    {
        /// <summary>All of it in one array: made anew for a part of several pieces.</summary>
        public byte[] Data
        {
            get
            {
                if (Pieces is [var only]) return System.Runtime.InteropServices.MemoryMarshal.TryGetArray(only, out var a) && a is { Offset: 0, Array: { } all } && all.Length == a.Count ? all : only.ToArray();
                var data = new byte[checked((int)Length)];
                var at = 0;
                foreach (var p in Pieces)
                {
                    p.CopyTo(data.AsMemory(at));
                    at += p.Length;
                }
                return data;
            }
        }

        public long Length => Pieces.Sum(static p => (long)p.Length);
    }

    private readonly List<(string Name, Part Part)> _parts = [];
    private readonly HashSet<string> _names = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _pictures = new(StringComparer.Ordinal);
    private readonly List<(string Folder, string Type)> _objects = [];

    public OdfKind Kind { get; } = kind;

    public string MimeType { get; } = "application/vnd.oasis.opendocument." + kind switch { OdfKind.Text => "text", OdfKind.Spreadsheet => "spreadsheet", _ => "presentation" } + (template ? "-template" : "");

    public bool Exists(string name) => _names.Contains(name);

    /// <summary>Adds a part; the first one of a name stays.</summary>
    public void Add(string name, byte[] data, string type) => Add(name, [data.AsMemory()], type);

    /// <summary>The same for a part so large that it was written in pieces.</summary>
    public void Add(string name, IReadOnlyList<ReadOnlyMemory<byte>> pieces, string type)
    {
        if (_names.Add(name)) _parts.Add((name, new Part(pieces, type)));
    }

    /// <summary>An XML part of the document or, with a folder ("Object 1/"), of an embedded one: <paramref name="inside"/> goes into its root element.</summary>
    /// <param name="root">"content", "styles", "meta" or "settings".</param>
    public void AddXml(string root, string inside, string folder = "") =>
        Add(folder + root + ".xml", Encoding.UTF8.GetBytes($"{Head}<office:document-{root}{OdfXml.AllNamespaces} office:version=\"{Version}\">{inside}</office:document-{root}>"), "text/xml");

    private const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n";

    /// <summary>Puts a picture into the package once, however often it is used, and gives the address for xlink:href.</summary>
    public string AddPicture(byte[] data, string extension, string type)
    {
        var name = Convert.ToHexString(SHA256.HashData(data), 0, 16);
        if (_pictures.TryGetValue(name, out var there)) return there;
        there = $"Pictures/{name}{extension}";
        Add(there, data, type);
        return _pictures[name] = there;
    }

    /// <summary>A folder for an embedded document, "Object 3/"; <paramref name="type"/> is its media type.</summary>
    public string NewObject(string type)
    {
        var folder = $"Object {_objects.Count + 1}/";
        _objects.Add((folder, type));
        return folder;
    }

    public const string ChartType = "application/vnd.oasis.opendocument.chart", FormulaType = "application/vnd.oasis.opendocument.formula";

    /// <summary>The file as a zip; with a password every part but the manifest is encrypted.</summary>
    public byte[] ToBytes(string? password = null)
    {
        var to = new MemoryStream();
        var zip = new ZipOutput(to);
        // the first part, not compressed: programs look for it at a fixed place
        zip.Add("mimetype", Encoding.ASCII.GetBytes(MimeType), compress: false);
        var salt = password is null ? [] : RandomNumberGenerator.GetBytes(16);
        var key = password is null ? null : OdfCrypto.MakeKey(password, salt);
        var manifest = new StringBuilder(Head).Append("<manifest:manifest").Append(OdfXml.Declare("manifest", "loext")).Append($" manifest:version=\"{Version}\">")
            .Append($"<manifest:file-entry manifest:full-path=\"/\" manifest:version=\"{Version}\" manifest:media-type=\"{MimeType}\"/>");
        foreach (var (folder, type) in _objects) manifest.Append($"<manifest:file-entry manifest:full-path=\"{XmlText.Attr(folder)}\" manifest:version=\"{Version}\" manifest:media-type=\"{type}\"/>");
        foreach (var (name, part) in _parts)
        {
            manifest.Append($"<manifest:file-entry manifest:full-path=\"{XmlText.Attr(name)}\" manifest:media-type=\"{XmlText.Attr(part.Type)}\"");
            if (key is null)
            {
                // a large sheet is packed on several processors
                if (part.Length >= 8 << 20 && !IsPacked(name) && (part.Pieces is [var only] ? ZipOutput.Pack(only) : ZipOutput.Pack(part.Pieces)) is { } packed) zip.Add(name, packed);
                else zip.Add(name, part.Data, compress: !IsPacked(name));
                manifest.Append("/>");
                continue;
            }
            zip.Add(name, OdfCrypto.Encrypt(part.Data, salt, key, out var how), compress: false);
            manifest.Append($" manifest:size=\"{part.Length}\">{how}</manifest:file-entry>");
        }
        zip.Add("META-INF/manifest.xml", Encoding.UTF8.GetBytes(manifest.Append("</manifest:manifest>").ToString()));
        zip.Finish();
        var file = to.ToArray();
        if (password is not null) Verify(file, password);
        return file;
    }

    /// <summary>Opens what was just encrypted and compares every part: a protected file that does not open again is never handed out.</summary>
    private void Verify(byte[] file, string password)
    {
        try
        {
            var again = OdfPackage.Open(file, password);
            if (_parts.TrueForAll(p => again.Exists(p.Name) && again.Read(p.Name).AsSpan().SequenceEqual(p.Part.Data))) return;
        }
        catch (ForeignException e)
        {
            throw new ForeignException(ForeignProblem.Failed, "The protected file could not be opened again and was not saved.", e);
        }
        throw new ForeignException(ForeignProblem.Failed, "The protected file came back different and was not saved.");
    }

    private static bool IsPacked(string name) => name.EndsWith(".png", StringComparison.OrdinalIgnoreCase) || name.EndsWith(".jpg", StringComparison.OrdinalIgnoreCase)
        || name.EndsWith(".jpeg", StringComparison.OrdinalIgnoreCase) || name.EndsWith(".gif", StringComparison.OrdinalIgnoreCase);

    // ───────────── flat ─────────────

    /// <summary>
    /// The file as one XML document: the children of the four parts one after another, pictures as office:binary-data and embedded documents as
    /// office:document in the place they are linked from. Parts nothing links to are left out.
    /// </summary>
    public byte[] ToFlat() => Encoding.UTF8.GetBytes($"{Head}<office:document{OdfXml.AllNamespaces} office:version=\"{Version}\" office:mimetype=\"{MimeType}\">{Flat("", 0)}</office:document>");

    private string Flat(string folder, int depth)
    {
        var sb = new StringBuilder();
        var parts = new Dictionary<string, OdfXml>(StringComparer.Ordinal);
        foreach (var root in new[] { "meta", "settings", "styles", "content" })
            if (_parts.Find(p => p.Name == folder + root + ".xml").Part is { } part) parts[root] = OdfXml.Parse(part.Data);
        // the order the schema wants; styles.xml and content.xml both have fonts and automatic styles, which are written together
        Copy("meta", "office:meta");
        Copy("settings", "office:settings");
        Copy("content", "office:scripts");
        Merged("office:font-face-decls");
        Copy("styles", "office:styles");
        Merged("office:automatic-styles");
        Copy("styles", "office:master-styles");
        Copy("content", "office:body");
        return sb.ToString();

        void Copy(string part, string name)
        {
            if (parts.TryGetValue(part, out var xml) && xml.Root.Child(name) is { } e) Write(xml, e, sb, folder, depth);
        }

        void Merged(string name)
        {
            var seen = new HashSet<string>(StringComparer.Ordinal);
            sb.Append('<').Append(name).Append('>');
            foreach (var part in new[] { "styles", "content" })
                if (parts.TryGetValue(part, out var xml) && xml.Root.Child(name) is { } e)
                    foreach (var c in e.Children)
                        if (seen.Add(c.Name + "|" + c["style:family"] + "|" + c["style:name"])) Write(xml, c, sb, folder, depth);
            sb.Append("</").Append(name).Append('>');
        }
    }

    /// <summary>Copies an element, putting what its links lead to in their place.</summary>
    private void Write(OdfXml xml, XElem e, StringBuilder sb, string folder, int depth)
    {
        var from = e.Start;
        Walk(e);
        sb.Append(xml.Source, from, e.End - from);

        void Walk(XElem at)
        {
            foreach (var c in at.Children)
            {
                if (c.Name is "draw:image" or "draw:object" or "draw:fill-image" or "style:background-image" or "text:list-level-style-image" && c["xlink:href"] is { } href && Inline(c, href) is { } inside)
                {
                    sb.Append(xml.Source, from, c.Start - from).Append('<').Append(c.Name);
                    foreach (var a in c.Attrs)
                        if (a.Name is not ("xlink:href" or "xlink:type" or "xlink:show" or "xlink:actuate")) sb.Append(' ').Append(a.Name).Append("=\"").Append(XmlText.Attr(a.Value)).Append('"');
                    sb.Append('>').Append(inside);
                    from = c.ContentStart;
                    Walk(c);
                    if (c.ContentStart == c.End) sb.Append("</").Append(c.Name).Append('>');
                }
                else Walk(c);
            }
        }

        string? Inline(XElem c, string href)
        {
            var name = folder + (href.StartsWith("./", StringComparison.Ordinal) ? href[2..] : href).TrimEnd('/');
            if (_parts.Find(p => p.Name == name).Part is { } data) return $"<office:binary-data>{Convert.ToBase64String(data.Data)}</office:binary-data>";
            if (c.Name != "draw:object" || depth > 4 || _objects.Find(o => o.Folder == name + "/").Type is not { } type) return null;
            // an equation is only its formula
            if (type == FormulaType) return _parts.Find(p => p.Name == name + "/content.xml").Part is { } math ? OdfXml.Parse(math.Data) is var m ? m.Raw(m.Root) : null : null;
            return $"<office:document office:version=\"{Version}\" office:mimetype=\"{type}\">{Flat(name + "/", depth + 1)}</office:document>";
        }
    }
}
