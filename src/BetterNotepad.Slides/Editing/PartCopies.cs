using System.Globalization;
using System.Security.Cryptography;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.Slides.Editing;

/// <summary>Stores pictures, films and other data in a package; the same bytes are kept once.</summary>
internal static class MediaParts
{
    public static string Store(OfficePackage package, byte[] bytes, string extension, string folder = "ppt/media/", string name = "image")
    {
        extension = extension.ToLowerInvariant() is var e && e.StartsWith('.') ? e : "." + e;
        if (extension == ".jpg") extension = ".jpeg";
        var hash = SHA256.HashData(bytes);
        foreach (var part in package.PartNames)
            if (part.StartsWith(folder, StringComparison.OrdinalIgnoreCase) && package.SizeOf(part) == bytes.Length && SHA256.HashData(package.ReadBytes(part)).AsSpan().SequenceEqual(hash)) return part;
        var made = package.FreePartName(folder + name, extension);
        package.SetPart(made, bytes, TypeOf(extension));
        return made;
    }

    public static string TypeOf(string extension) => extension switch
    {
        ".png" => "image/png", ".jpeg" or ".jpg" => "image/jpeg", ".gif" => "image/gif", ".bmp" => "image/bmp", ".tif" or ".tiff" => "image/tiff", ".svg" => "image/svg+xml", ".emf" => "image/x-emf", ".wmf" => "image/x-wmf",
        ".mp4" => "video/mp4", ".m4v" => "video/x-m4v", ".mov" => "video/quicktime", ".wmv" => "video/x-ms-wmv", ".avi" => "video/x-msvideo", ".mpg" or ".mpeg" => "video/mpeg",
        ".mp3" => "audio/mpeg", ".m4a" => "audio/mp4", ".wav" => "audio/x-wav", ".wma" => "audio/x-ms-wma", ".aac" => "audio/aac", ".xlsx" => ContentTypes.Workbook, _ => "application/octet-stream",
    };
}

/// <summary>
/// Moves XML from one page to another: every relationship it names gets a counterpart there. Pictures and media are shared inside one
/// file; charts, diagrams and embedded files are copied with all that hangs on them, so that each copy can be edited for itself.
/// </summary>
internal sealed class Relinker(OfficePackage from, string fromPart, OfficePackage to, string toPart)
{
    private readonly Dictionary<string, string?> _ids = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _parts = new(StringComparer.OrdinalIgnoreCase);

    private bool SameFile => ReferenceEquals(from, to);

    /// <summary>Where slides that come along have gone: links between them stay.</summary>
    public IReadOnlyDictionary<string, string>? Slides { get; init; }

    /// <summary>Links that do not come along (a master's to its layouts): their ids stay as they are.</summary>
    public Func<Relationship, bool>? Ignore { get; init; }

    /// <summary>The XML with the ids of the other page.</summary>
    public string Move(string xml)
    {
        if (!xml.Contains("r:", StringComparison.Ordinal)) return xml;
        var f = Fragment.Parse(xml);
        var edit = new XmlEdit(f);
        foreach (var e in f.Element.Descendants().Prepend(f.Element))
        {
            if (e.Name == "dgm:relIds") Diagram(e);
            foreach (var a in e.Attrs)
            {
                if (!a.Name.StartsWith("r:", StringComparison.Ordinal) || a.Value.Length == 0) continue;
                var id = Id(a.Value);
                if (id is not null) edit.SetAttribute(e, a.Name, id);
                else if (e.Name is "a:hlinkClick" or "a:hlinkHover" or "a:hlinkMouseOver") edit.Remove(e);
                else edit.SetAttribute(e, a.Name, a.Name == "r:embed" ? "" : null);
            }
        }
        return edit.Apply();
    }

    /// <summary>The ready drawing of a diagram is linked from the page, but only the diagram's data names that link.</summary>
    private void Diagram(XElem ids)
    {
        if (from.RelById(fromPart, ids["r:dm"]) is not { External: false } data || !from.Exists(data.Target)) return;
        var text = from.ReadText(data.Target);
        if (XmlParser.Parse(text).Descendants().FirstOrDefault(static d => d.Name == "dsp:dataModelExt")?["relId"] is not { Length: > 0 } old || from.RelById(fromPart, old) is not { External: false } drawing || !from.Exists(drawing.Target)) return;
        var made = to.AddRel(toPart, KindOf(drawing), Copy(drawing.Target), false, old);
        var there = Copy(data.Target);
        if (made != old) to.SetText(there, text.Replace($"relId=\"{old}\"", $"relId=\"{made}\"", StringComparison.Ordinal));
    }

    public Shape Move(Shape shape) => shape.Xml is var xml && Move(xml) is var moved && moved == xml ? shape : ShapeReader.Read(moved);

    /// <summary>The counterpart of a relationship; null when there can be none (a slide that does not come along).</summary>
    private string? Id(string id)
    {
        if (_ids.TryGetValue(id, out var known)) return known;
        return _ids[id] = Make();

        string? Make()
        {
            if (from.RelById(fromPart, id) is not { } r) return null;
            if (Ignore?.Invoke(r) == true) return id;
            if (SameFile && string.Equals(fromPart, toPart, StringComparison.OrdinalIgnoreCase) && IsShared(r)) return id;
            if (r.External) return to.AddRel(toPart, r.Type, r.Target, true);
            if (r.Kind == "slide")
                return Slides is not null && Slides.TryGetValue(r.Target, out var there) ? to.AddRel(toPart, "slide", there) : SameFile ? to.AddRel(toPart, "slide", r.Target) : null;
            if (!from.Exists(r.Target)) return null;
            return to.AddRel(toPart, KindOf(r), Part(r));
        }
    }

    /// <summary>In a strict file the links have other addresses than in an ordinary one.</summary>
    private string KindOf(Relationship r) => r.Type.StartsWith("http://purl.oclc.org/ooxml/", StringComparison.Ordinal) || r.Type.StartsWith(OfficePackage.DocRels, StringComparison.Ordinal) ? r.Kind : r.Type;

    private static bool IsShared(Relationship r) => r.External || r.Kind is "image" or "media" or "video" or "audio" or "slide" or "hdphoto";

    private string Part(Relationship r)
    {
        if (IsShared(r)) return SameFile ? r.Target : _parts.TryGetValue(r.Target, out var there) ? there : _parts[r.Target] = Media(r.Target);
        return Copy(r.Target);
    }

    private string Media(string part)
    {
        var name = Stem(part);
        return MediaParts.Store(to, from.ReadBytes(part), Path.GetExtension(part), name[..(name.LastIndexOf('/') + 1)], name[(name.LastIndexOf('/') + 1)..]);
    }

    /// <summary>"ppt/charts/chart" for "ppt/charts/chart12.xml".</summary>
    private static string Stem(string part) => part[..^Path.GetExtension(part).Length].TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9') is var s && s.EndsWith('/') ? s + "part" : s;

    /// <summary>A part of its own with everything it leads to.</summary>
    public string Copy(string part)
    {
        if (_parts.TryGetValue(part, out var done)) return done;
        var made = to.FreePartName(Stem(part), Path.GetExtension(part));
        _parts[part] = made;
        to.SetPart(made, from.ReadBytes(part), from.ContentTypeOf(part));
        foreach (var r in from.RelsOf(part))
            if (r.External) to.AddRel(made, KindOf(r), r.Target, true, r.Id);
            else if (from.Exists(r.Target)) to.AddRel(made, KindOf(r), Part(r), false, r.Id);
        return made;
    }
}

/// <summary>Makes copies of shapes whose ids and marks are their own.</summary>
internal static class ShapeCopies
{
    /// <summary>
    /// Gives shapes free ids. Connectors go on sticking to shapes that are copied with them and let go of others.
    /// </summary>
    /// <param name="next">The first free id of the page they come to.</param>
    public static List<Shape> Fresh(IEnumerable<Shape> shapes, int next, Dictionary<int, int>? ids = null)
    {
        ids ??= [];
        var map = ids;
        var list = shapes.Select(Renumber).ToList();
        for (var i = 0; i < list.Count; i++) list[i] = Tie(list[i]);
        return list;

        Shape Renumber(Shape s)
        {
            map[s.Id] = next;
            var id = next++;
            var made = s.Change((e, x) =>
            {
                if (Shape.NamesOf(x) is not { } n) return;
                e.SetAttribute(n, "id", id.ToString(CultureInfo.InvariantCulture));
                if (n.Child("a:extLst")?.Descendant("a16:creationId") is { } mark) e.SetAttribute(mark, "id", PageXml.NewGuid());
            }, true);
            return made is GroupShape g ? g.With([.. g.Children.Select(Renumber)]) : made;
        }

        Shape Tie(Shape s)
        {
            if (s is GroupShape g) return g.With([.. g.Children.Select(Tie)]);
            if (s is not ConnectorShape c) return s;
            if (c.Start is { } a) s = Connectors.WithGlue(s, false, map.TryGetValue(a.Shape, out var x) ? a with { Shape = x } : null);
            if (c.End is { } b) s = Connectors.WithGlue(s, true, map.TryGetValue(b.Shape, out var y) ? b with { Shape = y } : null);
            return s;
        }
    }
}
