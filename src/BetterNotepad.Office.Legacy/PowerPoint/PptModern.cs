using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>
/// The description of a shape, layout or theme in the new format that versions since 2007 put into old files. It is used only
/// where it still agrees with the old description: an older version may have changed the shape since.
/// </summary>
internal sealed partial class PptModern
{
    private const int MaxParts = 200;

    private readonly OfficePackage _package;
    private readonly string _part, _text;
    private readonly XElem _root;

    private PptModern(OfficePackage package, string part, string text, XElem root) => (_package, _part, _text, _root) = (package, part, text, root);

    public XElem Root => _root;

    public static PptModern? Read(ReadOnlyMemory<byte> data, string folder = "drs/")
    {
        if (data.Length < 100 || !data.Span.StartsWith("PK\u0003\u0004"u8)) return null;
        try
        {
            var package = OfficePackage.Open(data.ToArray());
            var part = package.PartNames.Where(p => p.StartsWith(folder, StringComparison.Ordinal) && p.EndsWith(".xml", StringComparison.Ordinal) && !p.EndsWith("downrev.xml", StringComparison.Ordinal)
                && !p.EndsWith("Manager.xml", StringComparison.Ordinal) && !p.Contains("/diagrams/", StringComparison.Ordinal) && !p.Contains("/charts/", StringComparison.Ordinal)).FirstOrDefault();
            if (part is null) return null;
            var text = package.ReadText(part);
            if (text.Contains("<!", StringComparison.Ordinal)) return null;
            return new PptModern(package, part, text, XmlParser.Parse(text));
        }
        catch (Exception e) when (e is InvalidDataException or IOException or ArgumentException or NotSupportedException)
        {
            return null;
        }
    }

    /// <summary>The whole part, without anything it leans on; null when it does.</summary>
    public string? Alone(string root) => _root.Name == root && _package.RelsOf(_part).Count == 0 ? _text : null;

    /// <summary>The whole part, its pictures and links added to the page it becomes.</summary>
    public string? Whole(PptPage page, string root) => _root.Name == root && Links(page) is { } links ? Relink(_text, links) : null;

    /// <summary>A shape, connector or picture; null when it does not agree with the old one.</summary>
    public string? Shape(PptPage page, int id, string names, string? place, PptTextBox? text, PptBox box, EscherOptions options)
    {
        if (_root.Name is not ("p:sp" or "p:cxnSp" or "p:pic" or "p:grpSp")) return null;
        // shapes the old format cannot show at all are kept as pictures, with more room around them and without text
        var picture = options.Get(0x104) > 0 && options.Get(0x180) != 3 && _root.Name != "p:pic";
        var changes = new List<(int From, int To, string Text)>();
        if (!Words(text, picture, changes)) return null;
        var nonVisual = _root.Children.FirstOrDefault();
        if (nonVisual?.Child("p:cNvPr") is not { } name || nonVisual.Child("p:nvPr") is not { } kind) return null;
        changes.Add((name.Start, name.End, names));
        changes.Add((kind.Start, kind.End, $"<p:nvPr>{place}</p:nvPr>"));
        // members of a group keep their names, but no id may be there twice
        if (_root.Name == "p:grpSp")
            foreach (var member in _root.Children.Skip(2).SelectMany(static c => c.Descendants().Prepend(c)).Where(static e => e.Name == "p:cNvPr"))
                changes.Add((member.Start, member.End, $"<p:cNvPr id=\"{page.NewId().S()}\" name=\"{XmlText.Attr(member["name"] ?? "")}\"/>"));
        if (_root.Child("p:spPr")?.Child("a:xfrm") is { } frame && !picture && !Agrees(frame, box, options))
            changes.Add((frame.Start, frame.End, $"<a:xfrm xmlns:a=\"{Namespaces.A}\"" + PptShapes.Transform((box.X, box.Y, box.Width, box.Height), options, Flips(frame))["<a:xfrm".Length..]));
        if (Links(page) is not { } links) return null;
        // fields are stored without what they show
        var shape = Field().Replace(Apply(changes, links), m =>
        {
            var (type, shown) = m.Groups[2].Value == "slidenum" ? ("slidenum", page.Number > 0 ? page.Number.S() : "‹#›") : m.Groups[2].Value == "hfDateTime" || m.Groups[2].Value.StartsWith("datetime", StringComparison.Ordinal)
                ? PptFields.Date(int.TryParse(m.Groups[2].Value.Replace("datetime", "", StringComparison.Ordinal), out var n) ? n - 1 : 0) : (m.Groups[2].Value, m.Groups[4].Value);
            return m.Groups[1].Value + type + m.Groups[3].Value + (string.IsNullOrWhiteSpace(m.Groups[4].Value) ? shown : m.Groups[4].Value) + "</a:t>";
        });
        // connectors are stored under the name of other shapes
        return nonVisual.Name == "p:nvCxnSpPr" && _root.Name == "p:sp" ? "<p:cxnSp" + shape["<p:sp".Length..shape.LastIndexOf("</p:sp>", StringComparison.Ordinal)] + "</p:cxnSp>" : shape;
    }

    /// <summary>
    /// The description has every property of the text, but strokes in the place of the letters: they come from the old text. False when
    /// the two do not fit together any more.
    /// </summary>
    private bool Words(PptTextBox? text, bool picture, List<(int From, int To, string Text)> changes)
    {
        var body = _root.Child("p:txBody");
        if (body is null || text is null)
        {
            // letters nobody knows any more: the old picture shows them
            if (_root.Descendants().Any(static e => e.Name == "a:t" && e.Text.Contains('_', StringComparison.Ordinal) && e.Text.All(static c => c is '_' or ' '))) return false;
            return picture || body is null ? text is null or { IsEmpty: true } : body.Descendants().All(static e => e.Name != "a:t" || string.IsNullOrWhiteSpace(e.Text));
        }
        var ours = text.Marked.Split('\r');
        var paragraphs = body.ChildrenNamed("a:p").ToList();
        if (paragraphs.Count != ours.Length) return false;
        for (var i = 0; i < ours.Length; i++)
        {
            var at = 0;
            foreach (var c in paragraphs[i].Children)
            {
                if (c.Name is "a:br" or "a:fld")
                {
                    if (at >= ours[i].Length || ours[i][at++] != (c.Name == "a:br" ? '\v' : PptTextBox.FieldMark)) return false;
                }
                else if (c.Name == "a:r" && c.Child("a:t") is { } t)
                {
                    if (at + t.Text.Length > ours[i].Length) return false;
                    var letters = ours[i].AsSpan(at, t.Text.Length);
                    if (letters.IndexOfAny('\v', PptTextBox.FieldMark) >= 0) return false;
                    at += t.Text.Length;
                    if (t.ContentEnd > t.ContentStart) changes.Add((t.ContentStart, t.ContentEnd, XmlText.Content(PptTextBox.Clean(letters))));
                }
            }
            if (at != ours[i].Length) return false;
        }
        return true;
    }

    /// <summary>A table, chart or diagram.</summary>
    public string? Frame(PptPage page, int id, string names, string place)
    {
        if (_root.Name != "p:E2oFrame" || _root.Child("p:nvGraphicFramePr") is not { } nonVisual || nonVisual.Child("p:cNvPr") is not { } name || nonVisual.Child("p:nvPr") is not { } kind) return null;
        if (Links(page) is not { } links) return null;
        return Apply([(name.Start, name.End, names), (kind.Start, kind.End, $"<p:nvPr>{place}</p:nvPr>")], links).Replace("<p:E2oFrame", "<p:graphicFrame", StringComparison.Ordinal).Replace("</p:E2oFrame>", "</p:graphicFrame>", StringComparison.Ordinal);
    }

    private static int Flips(XElem frame) => (frame.Bool("flipH") == true ? 0x40 : 0) | (frame.Bool("flipV") == true ? 0x80 : 0);

    private bool Agrees(XElem frame, PptBox box, EscherOptions options)
    {
        if (frame.Child("a:off") is not { } off || frame.Child("a:ext") is not { } ext) return true;
        var (x, y, w, h) = ShapeLook.Frame((box.X, box.Y, box.Width, box.Height), options);
        long left = off.Long("x") ?? 0, top = off.Long("y") ?? 0, width = ext.Long("cx") ?? 0, height = ext.Long("cy") ?? 0;
        // older versions see a picture of the shape with its effects: how much larger it is stands next to the description
        if (_package.Exists("drs/downrev.xml") && _package.ReadXml("drs/downrev.xml")?.Child("a:preciseEffectOffsets") is { } more)
        {
            long By(string side) => more.Child("a:" + side)?.Long("n") ?? 0;
            var (l, t) = (left + By("l"), top + By("t"));
            if (box.Near(new PptBox(l, t, left + width + By("r") - l, top + height + By("b") - t))) return true;
        }
        return box.Width == 0 || new PptBox(left, top, width, height).Near(new PptBox(x, y, w, h));
    }

    /// <summary>The root element with pieces replaced; what stays gets the relationships of the page.</summary>
    private string Apply(List<(int From, int To, string Text)> changes, Dictionary<string, string> links)
    {
        var sb = new StringBuilder();
        var at = _root.Start;
        foreach (var (from, to, with) in changes.OrderBy(static c => c.From))
        {
            sb.Append(Relink(_text[at..from], links)).Append(with);
            at = to;
        }
        return sb.Append(Relink(_text[at.._root.End], links)).ToString();
    }

    private static string Relink(string text, Dictionary<string, string> links) =>
        links.Count == 0 ? text : LinkName().Replace(text, m => links.TryGetValue(m.Groups[2].Value, out var id) ? $" r:{m.Groups[1].Value}=\"{id}\"" : m.Value);

    // ───────────── parts it leans on ─────────────

    /// <summary>Copies the parts it leans on; its relationships and those of the page. Null when one cannot be copied.</summary>
    private Dictionary<string, string>? Links(PptPage page)
    {
        var known = new Dictionary<string, string>(StringComparer.Ordinal);
        var copied = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var r in _package.RelsOf(_part))
        {
            if (r.External) known[r.Id] = page.Link(r.Type, r.Target, true);
            else if (Copy(r.Target, page, copied, 0) is { } part) known[r.Id] = page.Link(r.Type, part);
            else return null;
        }
        // a diagram names the relationship of its drawing inside its data
        foreach (var (from, to) in copied)
        {
            if (!from.Contains("/data", StringComparison.OrdinalIgnoreCase)) continue;
            var data = page.Package.ReadText(to);
            page.Package.SetText(to, DrawingLink().Replace(data, m => $"relId=\"{known.GetValueOrDefault(m.Groups[1].Value, m.Groups[1].Value)}\""), page.Package.ContentTypeOf(to));
        }
        return known;
    }

    private string? Copy(string part, PptPage page, Dictionary<string, string> copied, int depth)
    {
        if (copied.TryGetValue(part, out var known)) return known;
        if (depth > 4 || copied.Count > MaxParts || !_package.Exists(part)) return null;
        var extension = part[(part.LastIndexOf('.') + 1)..].ToLowerInvariant();
        if (extension is not ("xml" or "png" or "jpg" or "jpeg" or "gif" or "bmp" or "tif" or "tiff" or "emf" or "wmf" or "svg" or "wdp" or "xlsx")) return null;
        var bytes = _package.ReadBytes(part);
        var type = _package.ContentTypeOf(part);
        if (extension != "xml") return copied[part] = page.Deck.AddMedia(bytes, extension, type);
        var name = part[(part.LastIndexOf('/') + 1)..^4].TrimEnd("0123456789".ToCharArray());
        var folder = part.Contains("/charts/", StringComparison.Ordinal) ? "charts" : "diagrams";
        var target = page.Package.FreePartName($"ppt/{folder}/{name}", ".xml");
        page.Package.SetPart(target, bytes, type);
        copied[part] = target;
        foreach (var r in _package.RelsOf(part))
            if (r.External) page.Package.AddRel(target, r.Type, r.Target, true, r.Id);
            else if (Copy(r.Target, page, copied, depth + 1) is { } inner) page.Package.AddRel(target, r.Type, inner, false, r.Id);
        return target;
    }

    [GeneratedRegex(@"(<a:fld [^>]*type="")(\w{8,24})(""[^>]*>(?:(?!</a:fld>).)*?<a:t>)([^<]*)</a:t>", RegexOptions.Singleline)]
    private static partial Regex Field();

    [GeneratedRegex(@" r:(\w+)=""([^""]*)""")]
    private static partial Regex LinkName();

    [GeneratedRegex(@"relId=""([^""]*)""")]
    private static partial Regex DrawingLink();
}
