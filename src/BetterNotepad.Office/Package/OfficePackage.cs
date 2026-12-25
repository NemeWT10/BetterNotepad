using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Package;

/// <summary>A link from one part to another (or to the outside: a web address, a linked picture).</summary>
public sealed record Relationship(string Id, string Type, string Target, bool External)
{
    /// <summary>The last word of the type ("image", "styles", "hyperlink") — the same in transitional and strict files.</summary>
    public string Kind => Type[(Type.LastIndexOf('/') + 1)..];

    /// <summary>The target exactly as the file has it, written back as it is.</summary>
    internal string? Written { get; init; }
}

/// <summary>
/// A docx / xlsx file as named parts. Reading is lazy (a part is unpacked when somebody asks for it); saving copies every part
/// nobody replaced byte for byte, so things this app does not understand (macros, custom XML, SmartArt…) stay in the file.
/// Part names have no leading slash: "word/document.xml". Safe from several threads: a layout may read pictures in the background
/// while the editor adds one.
/// </summary>
public sealed class OfficePackage : IDisposable
{
    public const string RelsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
    public const string DocRels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string StrictRels = "http://purl.oclc.org/ooxml/officeDocument/relationships/";

    private const string ContentTypesPart = "[Content_Types].xml";

    /// <summary>
    /// A part made or changed here. A large one is held as the zip will have it once it has been written for the first time (the XML of a
    /// big sheet is 50 MB, packed 8): the working copy written after every change needs it packed anyway. Shared with forks, never changed.
    /// </summary>
    private sealed class NewPart(object content)
    {
        private const int Large = 1 << 20;

        /// <summary>Boxed ReadOnlyMemory or <see cref="PackedData"/>; replaced by the same content in the other form.</summary>
        private object _content = content;

        public byte[] Bytes => Volatile.Read(ref _content) switch { PackedData p => p.Unpack(), var d => Whole((ReadOnlyMemory<byte>)d) };

        public long Size => Volatile.Read(ref _content) switch { PackedData p => p.Size, var d => ((ReadOnlyMemory<byte>)d).Length };

        public Stream Open() => Volatile.Read(ref _content) switch { PackedData p => p.Open(), var d => new MemoryStream(Whole((ReadOnlyMemory<byte>)d), writable: false) };

        private static byte[] Whole(ReadOnlyMemory<byte> m) => System.Runtime.InteropServices.MemoryMarshal.TryGetArray(m, out var a) && a.Offset == 0 && a.Count == a.Array!.Length ? a.Array : m.ToArray();

        public void WriteTo(ZipOutput zip, string name, bool compress)
        {
            var content = Volatile.Read(ref _content);
            if (compress && content is ReadOnlyMemory<byte> { Length: >= Large } large && ZipOutput.Pack(large) is { } packed) Volatile.Write(ref _content, content = packed);
            if (content is PackedData p) zip.Add(name, p);
            else zip.Add(name, ((ReadOnlyMemory<byte>)content).Span, compress);
        }
    }

    private readonly ZipInput? _zip;
    private readonly Dictionary<string, ZipItem> _items = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, NewPart> _new = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _removed = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, Relationship[]> _rels = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<(string Part, string Id)> _addedRels = [];
    private readonly HashSet<string> _relsLost = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _addedParts = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _relsChanged = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, HashSet<string>> _retiredIds = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _typeByExt = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _typeByPart = new(StringComparer.OrdinalIgnoreCase);
    private readonly Lock _lock = new();
    private readonly bool _ownsZip = true;
    private bool _typesChanged;
    private bool? _strict;

    private OfficePackage(ZipInput? zip)
    {
        _zip = zip;
        if (zip is null) return;
        foreach (var i in zip.Items) _items[i.Name] = i;
        ReadContentTypes();
    }

    public static OfficePackage Open(string path) => Open(new ZipSource(path));

    public static OfficePackage Open(byte[] bytes) => Open(new ZipSource(bytes));

    private OfficePackage(OfficePackage of)
    {
        _zip = of._zip;
        _ownsZip = false;
        lock (of._lock)
        {
            _items = new(of._items, StringComparer.OrdinalIgnoreCase);
            _new = new(of._new, StringComparer.OrdinalIgnoreCase);
            _removed = new(of._removed, StringComparer.OrdinalIgnoreCase);
            _rels = new(of._rels, StringComparer.OrdinalIgnoreCase);
            _relsChanged = new(of._relsChanged, StringComparer.OrdinalIgnoreCase);
            _typeByExt = new(of._typeByExt, StringComparer.OrdinalIgnoreCase);
            _typeByPart = new(of._typeByPart, StringComparer.OrdinalIgnoreCase);
            _addedRels = [.. of._addedRels];
            _relsLost = new(of._relsLost, StringComparer.OrdinalIgnoreCase);
            _addedParts = new(of._addedParts, StringComparer.OrdinalIgnoreCase);
            foreach (var (part, ids) in of._retiredIds) _retiredIds[part] = new HashSet<string>(ids, StringComparer.Ordinal);
            _typesChanged = of._typesChanged;
        }
    }

    /// <summary>
    /// A copy to change and save while this one stays as it is (it reads from the same file, so it must not outlive this one).
    /// Saving works on such a copy: the open document goes on referring to its original parts.
    /// </summary>
    public OfficePackage Fork() => new(this);

    /// <summary>An empty package (a new document builds its parts itself).</summary>
    public static OfficePackage CreateEmpty()
    {
        var p = new OfficePackage((ZipInput?)null) { _typesChanged = true };
        p._typeByExt["rels"] = "application/vnd.openxmlformats-package.relationships+xml";
        p._typeByExt["xml"] = "application/xml";
        return p;
    }

    /// <summary>
    /// True for a compound file (D0 CF 11 E0): an old .doc / .xls — or a docx / xlsx protected with a password, which Office wraps in one.
    /// </summary>
    public static bool IsCompoundFile(ReadOnlySpan<byte> head) => head.Length >= 8 && head[..8].SequenceEqual<byte>([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);

    private static OfficePackage Open(ZipSource source)
    {
        try
        {
            return new OfficePackage(new ZipInput(source));
        }
        catch
        {
            source.Dispose();
            throw;
        }
    }

    // ───────────── parts ─────────────

    public IEnumerable<string> PartNames
    {
        get
        {
            lock (_lock) return [.. _items.Keys.Where(n => !_removed.Contains(n) && !_new.ContainsKey(n)), .. _new.Keys];
        }
    }

    public bool Exists(string part)
    {
        lock (_lock) return _new.ContainsKey(part) || (_items.ContainsKey(part) && !_removed.Contains(part));
    }

    /// <summary>ISO strict files name their namespaces and relationships differently; what is added to them follows suit.</summary>
    public bool IsStrict => _strict ??= RelsOf("").Any(r => r.Type.StartsWith("http://purl.oclc.org/ooxml/", StringComparison.Ordinal));

    /// <summary>The part's data: replaced here, or its place in the zip; both null = no such part.</summary>
    private (NewPart? New, ZipItem? Item) Find(string part)
    {
        lock (_lock)
        {
            if (_new.TryGetValue(part, out var n)) return (n, null);
            return _items.TryGetValue(part, out var i) && !_removed.Contains(part) ? (null, i) : (null, null);
        }
    }

    /// <summary>Stands for the present data of a part: another object as soon as the part is replaced. Null = no such part.</summary>
    public object? VersionOf(string part) => Find(part) is var (n, i) ? (object?)n ?? i : null;

    /// <summary>Unpacked size of a part, 0 when there is none.</summary>
    public long SizeOf(string part) => Find(part) switch { ({ } n, _) => n.Size, (_, { } i) => i.Size, _ => 0 };

    public Stream OpenRead(string part) => Find(part) switch
    {
        ({ } n, _) => n.Open(),
        (_, { } i) => _zip!.Open(i),
        _ => throw new FileNotFoundException($"The document has no part {part}."),
    };

    public byte[] ReadBytes(string part) => Find(part) switch
    {
        ({ } n, _) => n.Bytes,
        (_, { } i) => _zip!.ReadAll(i),
        _ => throw new FileNotFoundException($"The document has no part {part}."),
    };

    /// <summary>
    /// An XML part as text. The same part always gives the same text, so offsets into it (<see cref="XElem.Start"/>) stay valid:
    /// a document keeps only offsets and reads the text again when it is saved.
    /// </summary>
    public string ReadText(string part)
    {
        var b = ReadBytes(part);
        if (b is [0xEF, 0xBB, 0xBF, ..]) return Encoding.UTF8.GetString(b, 3, b.Length - 3);
        if (b is [0xFF, 0xFE, ..]) return Encoding.Unicode.GetString(b, 2, b.Length - 2);
        if (b is [0xFE, 0xFF, ..]) return Encoding.BigEndianUnicode.GetString(b, 2, b.Length - 2);
        return Encoding.UTF8.GetString(b);
    }

    /// <summary>The root element of an XML part, null when the part is missing.</summary>
    public XElem? ReadXml(string part) => Exists(part) ? XmlParser.Parse(ReadText(part)) : null;

    public string ContentTypeOf(string part)
    {
        lock (_lock)
        {
            if (_typeByPart.TryGetValue(part, out var t)) return t;
            return _typeByExt.TryGetValue(ExtensionOf(part), out t) ? t : "application/octet-stream";
        }
    }

    /// <summary>Replaces or adds a part. Null content type: keeps the part's own, or the one of its extension.</summary>
    public void SetPart(string part, byte[] data, string? contentType = null) => SetPart(part, (ReadOnlyMemory<byte>)data, contentType);

    /// <summary>The same for a part of a larger array; it must not change any more.</summary>
    public void SetPart(string part, ReadOnlyMemory<byte> data, string? contentType = null) => Set(part, data, contentType);

    /// <summary>The same for the XML of a sheet, which may be very large and was written in pieces: they are packed at once and never stand in one array.</summary>
    internal void SetPieces(string part, IReadOnlyList<ReadOnlyMemory<byte>> pieces, string? contentType = null)
    {
        if (pieces.Sum(static p => (long)p.Length) >= 8 << 20 && ZipOutput.Pack(pieces) is { } packed)
        {
            Set(part, packed, contentType);
            return;
        }
        var all = new byte[pieces.Sum(static p => p.Length)];
        var at = 0;
        foreach (var p in pieces)
        {
            p.CopyTo(all.AsMemory(at));
            at += p.Length;
        }
        SetPart(part, all, contentType);
    }

    /// <param name="content">ReadOnlyMemory or <see cref="PackedData"/>.</param>
    private void Set(string part, object content, string? contentType)
    {
        lock (_lock)
        {
            if (!Exists(part)) _addedParts.Add(part);
            _new[part] = new NewPart(content);
            _removed.Remove(part);
            if (contentType is null || ContentTypeOf(part) == contentType) return;
            if (IsMediaExtension(ExtensionOf(part)) && !_typeByExt.ContainsKey(ExtensionOf(part))) _typeByExt[ExtensionOf(part)] = contentType;
            else _typeByPart[part] = contentType;
            _typesChanged = true;
        }
    }

    public void SetText(string part, string xml, string? contentType = null) => SetPart(part, Encoding.UTF8.GetBytes(xml), contentType);

    public void RemovePart(string part)
    {
        lock (_lock)
        {
            _new.Remove(part);
            _addedParts.Remove(part);
            if (_items.ContainsKey(part)) _removed.Add(part);
            if (_typeByPart.Remove(part)) _typesChanged = true;
            var rels = RelsPartOf(part);
            _rels.Remove(part);
            _relsChanged.Remove(part);
            if (part != rels && Exists(rels)) RemovePart(rels);
        }
    }

    /// <summary>Was the part made since the file was opened?</summary>
    public bool IsAddedPart(string part)
    {
        lock (_lock) return _addedParts.Contains(part);
    }

    /// <summary>Was the link made since the file was opened?</summary>
    public bool IsAddedRel(string part, string id)
    {
        lock (_lock) return _addedRels.Contains((part, id));
    }

    /// <summary>Every part something leads to from the package itself, through the links between parts.</summary>
    public HashSet<string> Reachable()
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var open = new Stack<string>([""]);
        while (open.TryPop(out var p))
            foreach (var r in RelsOf(p))
                if (!r.External && seen.Add(r.Target)) open.Push(r.Target);
        return seen;
    }

    /// <summary>"word/media/image3.png" for ("word/media/image", ".png") when 1 and 2 exist (in any format) or are already linked to.</summary>
    public string FreePartName(string prefix, string extension)
    {
        IEnumerable<string> linked;
        lock (_lock) linked = [.. _rels.Values.SelectMany(l => l).Where(r => !r.External).Select(r => r.Target)];
        var taken = PartNames.Concat(linked).Where(n => n.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            .Select(n => n[prefix.Length..].Split('.')[0]).ToHashSet(StringComparer.OrdinalIgnoreCase);
        for (var i = 1;; i++)
            if (!taken.Contains(i.ToString(System.Globalization.CultureInfo.InvariantCulture))) return prefix + i + extension;
    }

    // ───────────── relationships ─────────────

    /// <summary>The links of a part; "" = the package's own. The list never changes: adding a link makes a new one.</summary>
    public IReadOnlyList<Relationship> RelsOf(string part)
    {
        lock (_lock)
        {
            if (_rels.TryGetValue(part, out var list)) return list;
            var read = new List<Relationship>();
            var file = RelsPartOf(part);
            if (Exists(file) && ReadXml(file) is { } root)
                foreach (var r in root.Children)
                {
                    if (r["Id"] is not { } id || r["Target"] is not { } target) continue;
                    var external = r["TargetMode"] == "External";
                    read.Add(new Relationship(id, r["Type"] ?? "", external ? target : ResolveTarget(part, target), external) { Written = target });
                }
            return _rels[part] = [.. read];
        }
    }

    public Relationship? RelById(string part, string? id) => id is null ? null : RelsOf(part).FirstOrDefault(r => r.Id == id);

    /// <summary>The part linked with the given kind ("styles", "theme"), null when there is none.</summary>
    public string? PartByKind(string part, string kind) => RelsOf(part).FirstOrDefault(r => !r.External && r.Kind == kind && Exists(r.Target))?.Target;

    /// <summary>
    /// Links <paramref name="target"/> (a part name, or an address when external) from a part; an equal link is reused.
    /// <paramref name="kind"/>: "image", "hyperlink"… or a whole type address. <paramref name="id"/>: a wished id, taken when it is free.
    /// </summary>
    public string AddRel(string part, string kind, string target, bool external = false, string? id = null)
    {
        // conversations came later and have types of their own
        var type = kind.Contains("://", StringComparison.Ordinal) ? kind
            : (kind is "threadedComment" or "person" ? "http://schemas.microsoft.com/office/2017/10/relationships/" : IsStrict ? StrictRels : DocRels) + kind;
        lock (_lock)
        {
            var list = (Relationship[])RelsOf(part);
            if (list.FirstOrDefault(r => r.Type == type && r.External == external && r.Target == target && (id is null || r.Id == id)) is { } same) return same.Id;
            var ids = list.Select(r => r.Id).ToHashSet(StringComparer.Ordinal);
            var wished = id is not null && !ids.Contains(id);
            if (_retiredIds.TryGetValue(part, out var retired)) ids.UnionWith(retired);
            var n = 1;
            while (ids.Contains("rId" + n)) n++;
            var rel = new Relationship(wished ? id! : "rId" + n, type, target, external);
            _rels[part] = [.. list, rel];
            _relsChanged.Add(part);
            _addedRels.Add((part, rel.Id));
            return rel.Id;
        }
    }

    public void RemoveRel(string part, string id)
    {
        lock (_lock)
        {
            var list = (Relationship[])RelsOf(part);
            if (!list.Any(r => r.Id == id)) return;
            _rels[part] = [.. list.Where(r => r.Id != id)];
            if (!_addedRels.Remove((part, id))) _relsLost.Add(part);
            // taking back everything that was added leaves the part's links as the file has them
            if (_relsLost.Contains(part) || _rels[part].Any(r => _addedRels.Contains((part, r.Id)))) _relsChanged.Add(part);
            else _relsChanged.Remove(part);
            if (!_retiredIds.TryGetValue(part, out var retired)) _retiredIds[part] = retired = new HashSet<string>(StringComparer.Ordinal);
            retired.Add(id);
        }
    }

    /// <summary>
    /// Puts back a link that was removed (undo), under the id the XML of the part knows. Ids of removed links are never given to new
    /// ones, so this only fails for a link that was never here.
    /// </summary>
    public bool RestoreRel(string part, Relationship link)
    {
        lock (_lock)
        {
            var list = (Relationship[])RelsOf(part);
            if (list.FirstOrDefault(r => r.Id == link.Id) is { } same) return same == link;
            _rels[part] = [.. list, link];
            _relsChanged.Add(part);
            return true;
        }
    }

    /// <summary>Goes on where another package of the same document was: takes over which link ids are used up.</summary>
    public void ContinueFrom(OfficePackage other)
    {
        foreach (var (part, ids) in other._retiredIds) _retiredIds[part] = ids;
    }

    /// <summary>The main part: "word/document.xml", "xl/workbook.xml", "ppt/presentation.xml".</summary>
    public string MainPart => PartByKind("", "officeDocument") ?? (Exists("word/document.xml") ? "word/document.xml" : Exists("xl/workbook.xml") ? "xl/workbook.xml"
        : Exists("ppt/presentation.xml") ? "ppt/presentation.xml" : throw new InvalidDataException("This is not an Office document (no main part)."));

    // ───────────── save ─────────────

    /// <summary>Writes the package. Parts nobody changed are copied as they are.</summary>
    public void SaveTo(Stream to)
    {
        var zip = new ZipOutput(to);
        var done = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var overrides = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        foreach (var p in _relsChanged) overrides[RelsPartOf(p)] = Encoding.UTF8.GetBytes(WriteRels(p));
        if (_typesChanged || _zip is null) overrides[ContentTypesPart] = Encoding.UTF8.GetBytes(WriteContentTypes());
        foreach (var name in (_zip?.Items.Select(i => i.Name) ?? []).Prepend(ContentTypesPart))
        {
            if (!done.Add(name)) continue;
            if (overrides.TryGetValue(name, out var o)) zip.Add(name, o);
            else if (_new.TryGetValue(name, out var n)) n.WriteTo(zip, name, !IsPacked(name));
            else if (!_removed.Contains(name) && _items.TryGetValue(name, out var item)) zip.Copy(_zip!, item);
        }
        foreach (var (name, data) in overrides)
            if (done.Add(name)) zip.Add(name, data);
        foreach (var (name, n) in _new)
            if (done.Add(name)) n.WriteTo(zip, name, !IsPacked(name));
        zip.Finish();
    }

    public byte[] ToBytes()
    {
        using var ms = new MemoryStream();
        SaveTo(ms);
        return ms.ToArray();
    }

    public void Dispose()
    {
        if (_ownsZip) _zip?.Dispose();
    }

    // ───────────── names ─────────────

    public static string RelsPartOf(string part)
    {
        if (part.Length == 0) return "_rels/.rels";
        var slash = part.LastIndexOf('/');
        return string.Concat(part.AsSpan(0, slash + 1), "_rels/", part.AsSpan(slash + 1), ".rels");
    }

    /// <summary>"../media/image1.png" seen from "word/charts/chart1.xml" → "word/media/image1.png".</summary>
    public static string ResolveTarget(string fromPart, string target)
    {
        target = target.Replace('\\', '/');
        var hash = target.IndexOf('#');
        if (hash > 0) target = target[..hash];
        if (target.Contains('%')) target = Uri.UnescapeDataString(target);
        if (target.StartsWith('/')) return target[1..];
        var stack = new List<string>(fromPart.Split('/'));
        stack.RemoveAt(stack.Count - 1);
        foreach (var s in target.Split('/'))
        {
            if (s is "" or ".") continue;
            if (s == "..")
            {
                if (stack.Count > 0) stack.RemoveAt(stack.Count - 1);
            }
            else stack.Add(s);
        }
        return string.Join('/', stack);
    }

    private static string RelativeTarget(string fromPart, string target)
    {
        var from = fromPart.Split('/')[..^1];
        var to = target.Split('/');
        var same = 0;
        while (same < from.Length && same < to.Length - 1 && string.Equals(from[same], to[same], StringComparison.OrdinalIgnoreCase)) same++;
        return string.Concat(Enumerable.Repeat("../", from.Length - same)) + string.Join('/', to[same..]);
    }

    private string WriteRels(string part)
    {
        var sb = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<Relationships xmlns=\"" + RelsNamespace + "\">");
        foreach (var r in _rels[part])
        {
            sb.Append("<Relationship Id=\"").Append(XmlText.Attr(r.Id)).Append("\" Type=\"").Append(XmlText.Attr(r.Type))
                .Append("\" Target=\"").Append(XmlText.Attr(r.Written ?? (r.External ? r.Target : RelativeTarget(part, r.Target)))).Append('"');
            if (r.External) sb.Append(" TargetMode=\"External\"");
            sb.Append("/>");
        }
        return sb.Append("</Relationships>").ToString();
    }

    private void ReadContentTypes()
    {
        if (ReadXml(ContentTypesPart) is not { } root) throw new InvalidDataException("This is not an Office document (no content types).");
        foreach (var e in root.Children)
        {
            if (e["ContentType"] is not { } type) continue;
            if (e["Extension"] is { } ext) _typeByExt[ext] = type;
            else if (e["PartName"] is { } name) _typeByPart[name.TrimStart('/')] = type;
        }
    }

    private string WriteContentTypes()
    {
        var sb = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
        foreach (var (ext, type) in _typeByExt) sb.Append("<Default Extension=\"").Append(XmlText.Attr(ext)).Append("\" ContentType=\"").Append(XmlText.Attr(type)).Append("\"/>");
        foreach (var (part, type) in _typeByPart)
            if (Exists(part)) sb.Append("<Override PartName=\"/").Append(XmlText.Attr(part)).Append("\" ContentType=\"").Append(XmlText.Attr(type)).Append("\"/>");
        return sb.Append("</Types>").ToString();
    }

    private static string ExtensionOf(string part)
    {
        var dot = part.LastIndexOf('.');
        return dot < 0 || dot < part.LastIndexOf('/') ? "" : part[(dot + 1)..];
    }

    private static bool IsMediaExtension(string ext) => ext.ToLowerInvariant() is "png" or "jpg" or "jpeg" or "gif" or "bmp" or "tif" or "tiff" or "emf" or "wmf" or "svg" or "webp"
        or "mp4" or "m4v" or "mov" or "wmv" or "avi" or "mpg" or "mpeg" or "mp3" or "m4a" or "wav" or "wma" or "aac" or "xlsx";

    /// <summary>Formats that are compressed already.</summary>
    private static bool IsPacked(string part) => ExtensionOf(part).ToLowerInvariant() is "png" or "jpg" or "jpeg" or "gif" or "webp" or "docx" or "xlsx" or "pptx"
        or "mp4" or "m4v" or "mov" or "wmv" or "mpg" or "mpeg" or "mp3" or "m4a" or "wma" or "aac";
}
