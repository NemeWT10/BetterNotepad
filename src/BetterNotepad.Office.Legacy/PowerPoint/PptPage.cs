using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Package;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>A page being written — slide, layout, master, notes — with its relationships and colors.</summary>
internal sealed class PptPage(PptDeck deck, OfficePackage package, string part, uint[] colors)
{
    private static readonly string[] Names = ["bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "hlink", "folHlink"];

    private readonly Dictionary<string, string> _links = new(StringComparer.Ordinal);

    public PptDeck Deck { get; } = deck;

    public OfficePackage Package { get; } = package;

    public string Part { get; } = part;

    /// <summary>Background, text, shadow, title, fill, accent, link, followed link.</summary>
    public uint[] Colors { get; } = colors;

    /// <summary>The page has colors of its own, which the theme of its master does not know: they are written as they are.</summary>
    public bool OwnColors { get; init; }

    public PptMaster? Master { get; init; }

    public string Footer { get; set; } = "";
    public string Header { get; set; } = "";
    public int Number { get; init; }

    /// <summary>The fill of the page, for shapes that show it.</summary>
    public string Background { get; set; } = "";

    /// <summary>Shapes by their old number.</summary>
    public Dictionary<int, PptShape> Shapes { get; } = [];

    private readonly HashSet<int> _ids = [1];
    private int _next = 2;

    /// <summary>An id no other shape of the page has; the wanted one when it is free.</summary>
    public int NewId(int wanted = 0)
    {
        if (wanted > 1 && _ids.Add(wanted)) return wanted;
        while (!_ids.Add(_next)) _next++;
        return _next;
    }

    /// <summary>The relationship to a part or address; the same one when it is asked for again.</summary>
    public string Link(string kind, string target, bool external = false)
    {
        if (_links.TryGetValue(kind + target, out var id)) return id;
        return _links[kind + target] = Package.AddRel(Part, kind, target, external);
    }

    public string Scheme(int number, string inside = "")
    {
        if (OwnColors) return Rgb(Colors[number], inside);
        return inside.Length == 0 ? $"<a:schemeClr val=\"{Names[number]}\"/>" : $"<a:schemeClr val=\"{Names[number]}\">{inside}</a:schemeClr>";
    }

    public static string Rgb(uint rgb, string inside) => inside.Length == 0 ? $"<a:srgbClr val=\"{rgb:X6}\"/>" : $"<a:srgbClr val=\"{rgb:X6}\">{inside}</a:srgbClr>";

    /// <summary>A color of text: red, green, blue and what kind it is.</summary>
    public string? TextColor(int v) => (v >> 24 & 0xFF) switch
    {
        < 8 and var number => Scheme(number),
        0xFF => null,
        _ => Rgb((uint)((v & 0xFF) << 16 | (v & 0xFF00) | (v >> 16 & 0xFF)), ""),
    };

    /// <summary>The eight colors of a scheme.</summary>
    public static uint[] ReadColors(EscherRecord? scheme)
    {
        uint[] colors = [0xFFFFFF, 0x000000, 0x808080, 0x000000, 0xBBE0E3, 0x333399, 0x009999, 0x99CC00];
        if (scheme is not null && scheme.Data.Length >= 32)
            for (var i = 0; i < 8; i++) colors[i] = (uint)(scheme.Byte(i * 4) << 16 | scheme.Byte(i * 4 + 1) << 8 | scheme.Byte(i * 4 + 2));
        return colors;
    }
}

/// <summary>What became of an old shape.</summary>
internal sealed record PptShape(int Id, PptTextBox? Text);
