using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>
/// An OpenDocument file opened for reading: a zip with content.xml, styles.xml and so on, or one flat XML file that holds all of that. Protected
/// parts are decrypted when they are asked for. Sizes are limited, links are never followed.
/// </summary>
public sealed class OdfPackage
{
    /// <summary>All parts together may not unpack to more.</summary>
    private const long MaxTotal = 1536L << 20;

    private const string ManifestPart = "META-INF/manifest.xml";

    private readonly ZipInput? _zip;
    private readonly Dictionary<string, ZipItem> _items = new(StringComparer.Ordinal);
    private readonly Dictionary<string, OdfEncryption> _encrypted = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _types = new(StringComparer.Ordinal);
    private readonly OdfKeys? _keys;
    private long _total;

    /// <summary>The document itself. Embedded ones (charts, equations) come from <see cref="OdfDocument.OpenObject"/>.</summary>
    public OdfDocument Document { get; }

    public OdfKind Kind { get; }

    public bool IsTemplate { get; }

    /// <summary>One XML file instead of a zip.</summary>
    public bool IsFlat => _zip is null;

    public bool IsSigned => _items.ContainsKey("META-INF/documentsignatures.xml");

    /// <summary>The rows of a spreadsheet: they are not part of the tree of <see cref="Document"/>. Null for other documents.</summary>
    internal Sheets.OdsRows? Rows { get; }

    private OdfPackage(OdfXml flat, Sheets.OdsRows? rows)
    {
        Rows = rows;
        if (flat.Root.Name != "office:document" || Parse(flat.Root["office:mimetype"]) is not { } kind) throw NotOurs();
        (Kind, IsTemplate) = kind;
        Document = new OdfDocument(this, "", flat, flat, flat, flat);
    }

    private OdfPackage(ZipInput zip, string? password)
    {
        _zip = zip;
        foreach (var i in zip.Items) _items.TryAdd(i.Name, i);
        var mime = Exists("mimetype") ? Encoding.ASCII.GetString(ReadPlain("mimetype")).Trim() : null;
        if (Exists(ManifestPart)) ReadManifest(OdfXml.Parse(ReadPlain(ManifestPart)).Root);
        mime ??= _types.GetValueOrDefault("/");
        if (Parse(mime) is not { } kind) throw NotOurs();
        (Kind, IsTemplate) = kind;
        if (_encrypted.Count > 0)
        {
            if (password is null) throw new ForeignException(ForeignProblem.Encrypted, "The file is protected with a password.");
            _keys = new OdfKeys(password);
        }
        byte[]? content = null;
        if (Kind == OdfKind.Spreadsheet && Exists("content.xml"))
        {
            content = Read("content.xml");
            Rows = Sheets.OdsRows.Take(ref content);
        }
        Document = OdfDocument.Load(this, "", content);
    }

    /// <summary>Opens a file; the password is only looked at when the file is protected.</summary>
    /// <exception cref="ForeignException">Not an OpenDocument file, protected, or damaged.</exception>
    public static OdfPackage Open(byte[] file, string? password = null)
    {
        try
        {
            if (!IsZip(file))
            {
                var rows = Sheets.OdsRows.Take(ref file);
                return new OdfPackage(OdfXml.Parse(file), rows);
            }
            var zip = new ZipInput(new ZipSource(file));
            if (zip.Items.FirstOrDefault(i => i.Name == "encrypted-package") is null) return new OdfPackage(zip, password);
            // since ODF 1.4 (and LibreOffice 24): the whole package encrypted inside of another one
            var outer = new OdfPackageShell(zip);
            if (password is null) throw new ForeignException(ForeignProblem.Encrypted, "The file is protected with a password.");
            return new OdfPackage(new ZipInput(new ZipSource(outer.Unwrap(password))), password);
        }
        catch (Exception e) when (e is InvalidDataException or EndOfStreamException or ArgumentException or IndexOutOfRangeException or OverflowException or FormatException)
        {
            throw new ForeignException(ForeignProblem.Damaged, "The file is damaged and cannot be opened.", e);
        }
    }

    /// <summary>What the file holds, judged by its content; null when it is no OpenDocument file of a kind we open.</summary>
    public static OdfKind? Detect(byte[] file)
    {
        try
        {
            if (IsZip(file))
            {
                var zip = new ZipInput(new ZipSource(file));
                if (zip.Items.FirstOrDefault(i => i.Name == "mimetype") is not { Size: < 256 } mime) return null;
                return Parse(Encoding.ASCII.GetString(zip.ReadAll(mime)).Trim())?.Kind;
            }
            // the first tag tells; the start of a long file is enough
            var head = Encoding.UTF8.GetString(file, 0, Math.Min(file.Length, 16384));
            var at = head.IndexOf("mimetype=", StringComparison.Ordinal);
            if (at < 0 || !head.Contains("urn:oasis:names:tc:opendocument", StringComparison.Ordinal)) return null;
            var end = head.IndexOf(head[at + 9], at + 10);
            return end < 0 ? null : Parse(head[(at + 10)..end])?.Kind;
        }
        catch (Exception e) when (e is InvalidDataException or EndOfStreamException or ArgumentException or IndexOutOfRangeException)
        {
            return null;
        }
    }

    private static bool IsZip(byte[] file) => file is [0x50, 0x4B, ..];

    private static ForeignException NotOurs() => new(ForeignProblem.Unsupported, "This is not an OpenDocument text, spreadsheet or presentation.");

    private static (OdfKind Kind, bool Template)? Parse(string? mime) => mime switch
    {
        "application/vnd.oasis.opendocument.text" or "application/vnd.oasis.opendocument.text-master" => (OdfKind.Text, false),
        "application/vnd.oasis.opendocument.text-template" or "application/vnd.oasis.opendocument.text-master-template" or "application/vnd.oasis.opendocument.text-web" => (OdfKind.Text, true),
        "application/vnd.oasis.opendocument.spreadsheet" => (OdfKind.Spreadsheet, false),
        "application/vnd.oasis.opendocument.spreadsheet-template" => (OdfKind.Spreadsheet, true),
        "application/vnd.oasis.opendocument.presentation" => (OdfKind.Presentation, false),
        "application/vnd.oasis.opendocument.presentation-template" => (OdfKind.Presentation, true),
        _ => null,
    };

    private void ReadManifest(XElem root)
    {
        foreach (var f in root.ChildrenNamed("manifest:file-entry"))
        {
            if (f["manifest:full-path"] is not { } path) continue;
            _types[path] = f["manifest:media-type"] ?? "";
            if (f.Child("manifest:encryption-data") is { } data) _encrypted[path] = OdfEncryption.Read(data, f.Long("manifest:size") ?? 0);
        }
    }

    // ───────────── parts ─────────────

    public IEnumerable<string> PartNames => _items.Keys;

    public bool Exists(string part) => _items.ContainsKey(part);

    /// <summary>The media type the manifest gives a part, "" when it gives none.</summary>
    public string TypeOf(string part) => _types.GetValueOrDefault(part, "");

    /// <summary>A part, decrypted.</summary>
    public byte[] Read(string part)
    {
        if (!_encrypted.TryGetValue(part, out var how)) return ReadPlain(part);
        var data = OdfCrypto.Decrypt(ReadPlain(part), how, _keys!);
        if ((_total += data.Length) > MaxTotal) throw new InvalidDataException("The parts of the document are too large.");
        return data;
    }

    private byte[] ReadPlain(string part)
    {
        if (_zip is null || !_items.TryGetValue(part, out var item)) throw new InvalidDataException($"The document has no part {part}.");
        // deflate makes nothing more than about a thousand times smaller: whoever says so lies
        if (item.Size > (item.Packed + 64) * 1100 || (_total += item.Size) > MaxTotal) throw new InvalidDataException($"The part {part} is too large.");
        return _zip.ReadAll(item);
    }
}

/// <summary>The outer package of a file that is encrypted as a whole.</summary>
internal sealed class OdfPackageShell(ZipInput zip)
{
    public byte[] Unwrap(string password)
    {
        var manifest = zip.Items.FirstOrDefault(i => i.Name == "META-INF/manifest.xml") ?? throw new InvalidDataException("The document has no manifest.");
        var entry = OdfXml.Parse(zip.ReadAll(manifest)).Root.ChildrenNamed("manifest:file-entry").FirstOrDefault(f => f["manifest:full-path"] == "encrypted-package");
        if (entry?.Child("manifest:encryption-data") is not { } data) throw new InvalidDataException("The manifest does not say how the document is encrypted.");
        return OdfCrypto.Decrypt(zip.ReadAll(zip.Items.First(i => i.Name == "encrypted-package")), OdfEncryption.Read(data, entry.Long("manifest:size") ?? 0), new OdfKeys(password));
    }
}

/// <summary>
/// One document of a package: the file itself, or an embedded object in a folder of its own ("Object 1/"). In a flat file all four parts are the
/// same XML, and embedded documents stand inside of it.
/// </summary>
public sealed class OdfDocument
{
    private static readonly OdfXml Empty = OdfXml.Parse("<empty/>");

    internal OdfDocument(OdfPackage package, string folder, OdfXml content, OdfXml? styles, OdfXml? meta, OdfXml? settings, XElem? root = null)
    {
        (Package, Folder, Content, StylesPart) = (package, folder, content, styles ?? Empty);
        ContentRoot = root ?? content.Root;
        StylesRoot = root is not null && styles is not null ? root : StylesPart.Root;
        MetaPart = meta ?? Empty;
        SettingsPart = settings ?? Empty;
        MetaRoot = root is not null && meta is not null ? root : MetaPart.Root;
        SettingsRoot = root is not null && settings is not null ? root : SettingsPart.Root;
    }

    /// <param name="own">The content when somebody has read it already.</param>
    internal static OdfDocument Load(OdfPackage package, string folder, byte[]? own = null)
    {
        OdfXml? Part(string name) => package.Exists(folder + name) ? OdfXml.Parse(package.Read(folder + name)) : null;
        // the content first: a wrong password shows there
        var content = (own is null ? Part("content.xml") : OdfXml.Parse(own)) ?? throw new InvalidDataException("The document has no content.");
        return new OdfDocument(package, folder, content, Part("styles.xml"), Part("meta.xml"), Part("settings.xml"));
    }

    public OdfPackage Package { get; }

    /// <summary>"" for the file itself, "Object 1/" for an embedded one.</summary>
    public string Folder { get; }

    public OdfXml Content { get; }

    /// <summary>The part named styles.xml (the same as <see cref="Content"/> in a flat file).</summary>
    public OdfXml StylesPart { get; }

    public OdfXml MetaPart { get; }
    public OdfXml SettingsPart { get; }

    /// <summary>office:document-content, or office:document of a flat file.</summary>
    public XElem ContentRoot { get; }

    public XElem StylesRoot { get; }
    public XElem MetaRoot { get; }
    public XElem SettingsRoot { get; }

    /// <summary>office:text, office:spreadsheet, office:presentation, office:chart…; null when there is none.</summary>
    public XElem? Body => ContentRoot.Child("office:body")?.Children.FirstOrDefault(c => c.Prefix == "office");

    /// <summary>"Pictures/1.png" for "./Pictures/1.png"; null for an address outside of the package.</summary>
    public string? PartOf(string? href)
    {
        if (string.IsNullOrEmpty(href) || href[0] is '#' or '/' || href.Contains(':') || href.StartsWith("../", StringComparison.Ordinal)) return null;
        var name = href.StartsWith("./", StringComparison.Ordinal) ? href[2..] : href;
        if (Package.Exists(Folder + name)) return Folder + name;
        name = Folder + Uri.UnescapeDataString(name);
        return Package.Exists(name) ? name : null;
    }

    /// <summary>The data an element with xlink:href or office:binary-data stands for; null when it is not in the file.</summary>
    public byte[]? DataOf(XElem e)
    {
        if (e.Child("office:binary-data") is { } inline)
        {
            try
            {
                return Convert.FromBase64String(inline.Text);
            }
            catch (FormatException)
            {
                return null;
            }
        }
        return PartOf(e["xlink:href"]) is { } part ? Package.Read(part) : null;
    }

    /// <summary>The document a draw:object shows (a chart, an equation, a spreadsheet); null when it is missing or broken.</summary>
    public OdfDocument? OpenObject(XElem e)
    {
        try
        {
            // in a flat file, and for equations sometimes in a package too, it stands right here
            if (e.Child("office:document") is { } inside) return new OdfDocument(Package, Folder, Content, Content, Content, Content, inside);
            if (e.Child("math:math") is { } math) return new OdfDocument(Package, Folder, Content, null, null, null, math);
            var href = e["xlink:href"]?.TrimEnd('/');
            if (string.IsNullOrEmpty(href) || href.Contains(':') || href.StartsWith("../", StringComparison.Ordinal)) return null;
            var folder = Folder + (href.StartsWith("./", StringComparison.Ordinal) ? href[2..] : href) + "/";
            // an object in an object in an object: somebody plays tricks
            return Package.Exists(folder + "content.xml") && folder.Count(c => c == '/') < 8 ? Load(Package, folder) : null;
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }
}
