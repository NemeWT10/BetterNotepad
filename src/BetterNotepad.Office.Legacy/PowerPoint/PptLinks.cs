using System.Text;
using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>Links and actions of texts and shapes. Macros and programs are left out.</summary>
internal sealed class PptLinks
{
    private static readonly string[] Jumps = ["", "nextslide", "previousslide", "firstslide", "lastslide", "lastslideviewed", "endshow"];

    private readonly Dictionary<int, (string Target, string Location)> _links = [];
    private readonly Dictionary<int, string> _tips = [];
    private readonly Func<int, string?> _slide;

    /// <param name="slide">The part of a slide by its number.</param>
    public PptLinks(EscherRecord? objects, IEnumerable<EscherRecord> added, Func<int, string?> slide)
    {
        _slide = slide;
        foreach (var l in objects?.All(Ppt.Link) ?? [])
            if (l.Child(Ppt.LinkAtom) is { } atom) _links.TryAdd(atom.Int(0), (l.String(1), l.String(3)));
        foreach (var l in added.Where(static r => r.Type == 4068))
            if (l.Child(Ppt.LinkAtom) is { } atom && l.String(0) is { Length: > 0 } tip) _tips.TryAdd(atom.Int(0), tip);
    }

    /// <summary>An action as a:hlinkClick and the like; "" when it does nothing here.</summary>
    public string Write(EscherRecord action, PptPage page, bool inText)
    {
        if (action.Child(Ppt.ActionAtom) is not { } atom) return "";
        int number = atom.Int(4), kind = atom.Byte(8), jump = atom.Byte(10), type = atom.Byte(12);
        var name = action.Instance == 0 ? "hlinkClick" : inText ? "hlinkMouseOver" : "hlinkHover";
        var tip = _tips.TryGetValue(number, out var t) ? $" tooltip=\"{XmlText.Attr(t)}\"" : "";
        string To(string id, string what) => $"<a:{name} r:id=\"{id}\"{(what.Length == 0 ? "" : $" action=\"{what}\"")}{tip}/>";
        string Show(int to) => To("", $"ppaction://hlinkshowjump?jump={Jumps[to]}");
        switch (kind)
        {
            case 3 when jump is >= 1 and <= 6: return Show(jump);
            case 6: return To("", "ppaction://media");
            case 4 when type is >= 0 and <= 3: return Show(type + 1);
            case 4 when _links.TryGetValue(number, out var link):
                if (type == 7) return int.TryParse(link.Location.Split(',')[0], out var slide) && _slide(slide) is { } part ? To(page.Link("slide", part), "ppaction://hlinksldjump") : "";
                var place = link.Location.Length > 0 && type == 8 ? "#" + link.Location : "";
                if (Address(link.Target + place) is not { } address) return "";
                return To(page.Link("hyperlink", address, true), type switch { 9 => "ppaction://hlinkpres?slideindex=1&amp;slidetitle=", 10 => "ppaction://hlinkfile", _ => "" });
            default: return "";
        }
    }

    /// <summary>An address as a package allows it; null when it is none. Paths of files become addresses.</summary>
    public static string? Address(string target)
    {
        target = target.Trim();
        if (target.Length is 0 or > 8000) return null;
        if (target.StartsWith(@"\\", StringComparison.Ordinal)) target = "file:" + target.Replace('\\', '/');
        else if (target.Length > 2 && char.IsAsciiLetter(target[0]) && target[1] == ':' && target[2] is '\\' or '/') target = "file:///" + target.Replace('\\', '/');
        else if (!target.Contains(':', StringComparison.Ordinal)) target = target.Replace('\\', '/');
        var sb = new StringBuilder(target.Length);
        foreach (var b in Encoding.UTF8.GetBytes(target))
        {
            if (b is > 32 and < 127 && b is not ((byte)'"' or (byte)'<' or (byte)'>' or (byte)'\\' or (byte)'^' or (byte)'`' or (byte)'{' or (byte)'|' or (byte)'}')) sb.Append((char)b);
            else sb.Append($"%{b:X2}");
        }
        return Uri.TryCreate(sb.ToString(), UriKind.RelativeOrAbsolute, out _) ? sb.ToString() : null;
    }
}

/// <summary>Sounds stored in the presentation, and sounds and films it names.</summary>
internal sealed class PptMedia
{
    private readonly Dictionary<int, (string Name, ReadOnlyMemory<byte> Data)> _sounds = [];
    private readonly Dictionary<int, EscherRecord> _objects = [];
    private readonly HashSet<int> _films = [];

    public PptMedia(EscherRecord? objects, EscherRecord? sounds)
    {
        foreach (var s in sounds?.All(Ppt.Sound) ?? [])
            if (int.TryParse(s.String(2), out var id) && s.Child(Ppt.SoundData) is { } data) _sounds.TryAdd(id, (s.String(0), data.Data));
        foreach (var o in objects?.Children ?? [])
        {
            // a film is described inside of what plays it
            var atom = o.Child(Ppt.Media) ?? o.Child(Ppt.Video)?.Child(Ppt.Media);
            if (atom is not null) _objects.TryAdd(atom.Int(0), o);
        }
    }

    public bool IsFilm(int shape) => _films.Contains(shape);

    public (string Link, string Name)? Sound(int id, PptPage page)
    {
        // only sounds of the one kind everybody plays are stored by themselves
        if (!_sounds.TryGetValue(id, out var s) || s.Data.Length < 12 || !s.Data.Span.StartsWith("RIFF"u8)) return null;
        return (page.Link("audio", page.Deck.AddMedia(s.Data.ToArray(), "wav", "audio/x-wav")), s.Name.Length == 0 ? "sound.wav" : s.Name);
    }

    /// <summary>What a picture on a slide plays, for p:nvPr.</summary>
    public string Write(int id, int shape, PptPage page)
    {
        if (!_objects.TryGetValue(id, out var o)) return "";
        string Named(string element, string kind, string path) => PptLinks.Address(path) is { } address ? $"<a:{element} r:link=\"{page.Link(kind, address, true)}\"/>" : "";
        switch (o.Type)
        {
            case Ppt.WavEmbedded when o.Child(Ppt.WavEmbeddedAtom) is { } atom && Sound(atom.Int(0), page) is { } s:
                return $"<a:wavAudioFile r:embed=\"{s.Link}\" name=\"{XmlText.Attr(s.Name)}\"/>";
            case Ppt.WavLink or Ppt.Midi: return Named("audioFile", "audio", o.Child(Ppt.Text).String());
            case Ppt.Avi or Ppt.Mci:
                _films.Add(shape);
                return Named("videoFile", "video", o.Child(Ppt.Video)?.Child(Ppt.Text).String() ?? "");
            default: return "";
        }
    }
}
