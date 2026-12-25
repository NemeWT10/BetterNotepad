using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>A picture taken out of a file: what it really is, whatever its name says.</summary>
/// <param name="Size">Its own size in points; (0, 0) when it does not say.</param>
public sealed record OdfPicture(byte[] Data, string Extension, string ContentType, (double Width, double Height) Size)
{
    /// <summary>Null for a format Office cannot hold (the metafiles of old OpenOffice versions, webp, a broken file).</summary>
    public static OdfPicture? From(byte[]? data)
    {
        if (data is null || data.Length < 8) return null;
        if (ImageInfo.Read(data) is { } i) return new OdfPicture(data, i.Extension, i.ContentType, i.Points);
        var head = System.Text.Encoding.UTF8.GetString(data, 0, Math.Min(data.Length, 2048));
        return head.TrimStart('\uFEFF', ' ', '\r', '\n', '\t').StartsWith('<') && head.Contains("<svg", StringComparison.Ordinal) ? new OdfPicture(data, ".svg", "image/svg+xml", (0, 0)) : null;
    }
}

/// <summary>Pictures on their way from an OpenDocument file into an Office package: each is stored once.</summary>
/// <param name="folder">"word/media/", "xl/media/" or "ppt/media/".</param>
public sealed class OdfPictures(OfficePackage package, string folder)
{
    private readonly Dictionary<string, string> _parts = new(StringComparer.Ordinal);

    /// <summary>
    /// The picture of a draw:frame: of several forms of one picture (a drawing and its bitmap for older programs) the first Office can show, and the
    /// drawing beside it when that is an SVG.
    /// </summary>
    public static (OdfPicture? Shown, OdfPicture? Svg) Choose(OdfDocument document, XElem frame)
    {
        OdfPicture? shown = null, svg = null;
        foreach (var image in frame.ChildrenNamed("draw:image"))
        {
            if (OdfPicture.From(document.DataOf(image)) is not { } p) continue;
            if (p.Extension == ".svg") svg ??= p;
            else shown ??= p;
        }
        return (shown, svg);
    }

    /// <summary>The part of a picture, added when it is not there yet.</summary>
    public string Add(OdfPicture picture)
    {
        var id = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(picture.Data), 0, 16);
        if (_parts.TryGetValue(id, out var part)) return part;
        part = $"{folder}image{_parts.Count + 1}{picture.Extension}";
        package.SetPart(part, picture.Data, picture.ContentType);
        return _parts[id] = part;
    }

    /// <summary>Links the picture from a part and gives the relationship id.</summary>
    public string Link(string fromPart, OdfPicture picture) => package.AddRel(fromPart, "image", Add(picture));
}
