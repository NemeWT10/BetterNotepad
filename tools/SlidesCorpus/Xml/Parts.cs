using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;

namespace SlidesCorpus.Xml;

/// <summary>Addresses of namespaces and relationship kinds, named by the prefixes PowerPoint uses.</summary>
public static class Ns
{
    public const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";
    public const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public const string P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    public const string Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    public const string P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
    public const string P15 = "http://schemas.microsoft.com/office/powerpoint/2012/main";
    public const string P188 = "http://schemas.microsoft.com/office/powerpoint/2018/8/main";
    public const string Rel = R + "/";
    public const string Pml = "application/vnd.openxmlformats-officedocument.presentationml.";

    /// <summary>The three declarations every PresentationML root has.</summary>
    public const string Apr = $"xmlns:a=\"{A}\" xmlns:r=\"{R}\" xmlns:p=\"{P}\"";
}

/// <summary>Small helpers for writing XML text: points to EMU, numbers, escaping.</summary>
public static class Xt
{
    public static long Emu(double points) => (long)Math.Round(points * 12700);

    public static string N(double value) => value.ToString("0.############", CultureInfo.InvariantCulture);

    public static string Esc(string s)
    {
        var sb = new StringBuilder(s.Length + 8);
        foreach (var c in s)
        {
            _ = c switch { '&' => sb.Append("&amp;"), '<' => sb.Append("&lt;"), '>' => sb.Append("&gt;"), '"' => sb.Append("&quot;"), _ => sb.Append(c) };
        }
        return sb.ToString();
    }

    public static string Xfrm(double x, double y, double w, double h, double rot = 0, bool flipH = false, bool flipV = false, string tag = "a:xfrm", string child = "") =>
        $"<{tag}{(rot == 0 ? "" : $" rot=\"{(long)Math.Round(rot * 60000)}\"")}{(flipH ? " flipH=\"1\"" : "")}{(flipV ? " flipV=\"1\"" : "")}><a:off x=\"{Emu(x)}\" y=\"{Emu(y)}\"/><a:ext cx=\"{Emu(w)}\" cy=\"{Emu(h)}\"/>{child}</{tag}>";
}

/// <summary>The relationships of one part.</summary>
public sealed class Links
{
    private readonly List<(string Id, string Type, string Target, bool External)> _all = [];

    public int Count => _all.Count;

    /// <summary>Adds a link and returns its id; the same target of the same kind is linked once. A kind without "://" is an ordinary Office one.</summary>
    public string Add(string kind, string target, bool external = false, bool again = false)
    {
        var type = kind.Contains("://", StringComparison.Ordinal) ? kind : Ns.Rel + kind;
        if (!again && _all.FirstOrDefault(l => l.Type == type && l.Target == target) is { Id: { } known }) return known;
        var id = "rId" + (_all.Count + 1);
        _all.Add((id, type, target, external));
        return id;
    }

    public string ToXml(string fromPart)
    {
        var sb = new StringBuilder(Ns.Head).Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
        foreach (var (id, type, target, external) in _all)
            sb.Append($"<Relationship Id=\"{id}\" Type=\"{type}\" Target=\"{Xt.Esc(external ? target : Relative(fromPart, target))}\"{(external ? " TargetMode=\"External\"" : "")}/>");
        return sb.Append("</Relationships>").ToString();
    }

    /// <summary>The way from one part to another, as PowerPoint writes it: "../media/image1.png".</summary>
    private static string Relative(string from, string to)
    {
        if (to.StartsWith('#') || to == "NULL") return to;
        var a = from.Split('/')[..^1];
        var b = to.Split('/');
        var same = 0;
        while (same < a.Length && same < b.Length - 1 && a[same] == b[same]) same++;
        return string.Concat(Enumerable.Repeat("../", a.Length - same)) + string.Join('/', b[same..]);
    }
}

/// <summary>Collects the parts of a package and writes the zip, always the same bytes for the same content.</summary>
public sealed class Parts
{
    private static readonly Dictionary<string, string> Defaults = new(StringComparer.OrdinalIgnoreCase)
    {
        ["rels"] = "application/vnd.openxmlformats-package.relationships+xml", ["xml"] = "application/xml",
        ["png"] = "image/png", ["jpg"] = "image/jpeg", ["jpeg"] = "image/jpeg", ["gif"] = "image/gif", ["svg"] = "image/svg+xml", ["emf"] = "image/x-emf",
        ["wav"] = "audio/x-wav", ["mp4"] = "video/mp4", ["bin"] = "application/vnd.ms-office.vbaProject",
        ["xlsx"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    };

    private readonly List<(string Name, byte[] Data, string? Type)> _parts = [];
    private readonly HashSet<string> _names = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _media = new(StringComparer.Ordinal);

    /// <summary>Adds a part with its links.</summary>
    public void Add(string name, string xml, string type, Links? links = null)
    {
        Add(name, Encoding.UTF8.GetBytes(xml), type);
        if (links is { Count: > 0 }) AddLinks(name, links);
    }

    public void AddLinks(string name, Links links)
    {
        var cut = name.LastIndexOf('/') + 1;
        Add($"{name[..cut]}_rels/{name[cut..]}.rels", Encoding.UTF8.GetBytes(links.ToXml(name)), null);
    }

    /// <summary>A part whose type follows from the extension takes no <paramref name="type"/>.</summary>
    public void Add(string name, byte[] data, string? type)
    {
        if (!_names.Add(name)) throw new InvalidOperationException($"Part {name} added twice.");
        _parts.Add((name, data, type));
    }

    /// <summary>Puts a picture, sound or film into the package once and returns its part name.</summary>
    public string Media(byte[] data, string extension, string stem = "image")
    {
        var key = extension + Convert.ToHexString(SHA256.HashData(data));
        if (_media.TryGetValue(key, out var known)) return known;
        var number = 1;
        while (_names.Contains($"ppt/media/{stem}{number}.{extension}")) number++;
        var name = $"ppt/media/{stem}{number}.{extension}";
        Add(name, data, null);
        return _media[key] = name;
    }

    public byte[] ToZip()
    {
        var types = new StringBuilder(Ns.Head).Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
        foreach (var ext in _parts.Where(p => p.Type is null).Select(p => p.Name[(p.Name.LastIndexOf('.') + 1)..].ToLowerInvariant()).Append("xml").Distinct().Order(StringComparer.Ordinal))
            types.Append($"<Default Extension=\"{ext}\" ContentType=\"{Defaults[ext]}\"/>");
        foreach (var (name, _, type) in _parts) if (type is not null) types.Append($"<Override PartName=\"/{name}\" ContentType=\"{type}\"/>");
        types.Append("</Types>");

        using var to = new MemoryStream();
        using (var zip = new ZipArchive(to, ZipArchiveMode.Create, true))
        {
            Write(zip, "[Content_Types].xml", Encoding.UTF8.GetBytes(types.ToString()), true);
            foreach (var (name, data, _) in _parts) Write(zip, name, data, !(name.EndsWith(".jpg", StringComparison.Ordinal) || name.EndsWith(".jpeg", StringComparison.Ordinal) || name.EndsWith(".png", StringComparison.Ordinal) || name.EndsWith(".mp4", StringComparison.Ordinal) || name.EndsWith(".xlsx", StringComparison.Ordinal)));
        }
        return to.ToArray();
    }

    private static void Write(ZipArchive zip, string name, byte[] data, bool pack)
    {
        var entry = zip.CreateEntry(name, pack ? CompressionLevel.Optimal : CompressionLevel.NoCompression);
        entry.LastWriteTime = new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);
        using var s = entry.Open();
        s.Write(data);
    }
}
