using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.PowerPoint;

/// <summary>A layout in the new presentation and its placeholders.</summary>
internal sealed record PptLayout(string Part, string Key, List<PptPlace> Places);

/// <summary>A master of the old presentation, or the master for title slides that stands on one.</summary>
internal sealed class PptMaster
{
    public required int Id { get; init; }
    public required EscherRecord Record { get; init; }
    public required uint[] Colors { get; init; }

    /// <summary>For a master of title slides: the one it belongs to.</summary>
    public PptMaster? Main { get; set; }

    public string Part { get; set; } = "";

    /// <summary>The five levels of every type of text.</summary>
    public PptProps[][] Styles { get; set; } = [];

    /// <summary>Its shapes by number: placeholders on slides follow them.</summary>
    public Dictionary<int, EscherOptions> ShapeOptions { get; } = [];

    public List<PptPlace> Places { get; set; } = [];

    public List<PptLayout> Layouts { get; } = [];

    /// <summary>Layouts stored by versions since 2007, by their number.</summary>
    public Dictionary<int, PptLayout> NewLayouts { get; } = [];

    /// <summary>The layout a master of title slides became.</summary>
    public PptLayout? TitleLayout { get; set; }

    public string MajorFont { get; set; } = "Arial";
    public string MinorFont { get; set; } = "Arial";

    /// <summary>The font behind the name of a theme's font.</summary>
    public string FontOf(string name) => name.StartsWith('+') ? name.EndsWith("-lt", StringComparison.Ordinal) ? name.StartsWith("+mj", StringComparison.Ordinal) ? MajorFont : MinorFont : "" : name;

    public void ReadOptions()
    {
        void Walk(EscherRecord r, int depth)
        {
            if (depth > 40) return;
            foreach (var c in r.Children)
            {
                if (c.Type is Ppt.Drawing or EscherRecord.Drawing or EscherRecord.Group) Walk(c, depth + 1);
                else if (c.Type == EscherRecord.Shape && c.Child(EscherRecord.ShapeInfo) is { } info) ShapeOptions.TryAdd(info.Int(0), new EscherOptions(c));
            }
        }
        Walk(Record, 0);
    }
}

/// <summary>Themes, as far as the old format has any: eight colors and two fonts.</summary>
internal static class PptTheme
{
    private const string Ph = "<a:schemeClr val=\"phClr\"/>";

    public static string Write(string name, uint[] c, string major, string minor)
    {
        // the last four accents are made from the others, the way PowerPoint does it
        static uint Mix(uint a, uint b) => (((a >> 16 & 0xFF) + (b >> 16 & 0xFF)) / 2) << 16 | (((a >> 8 & 0xFF) + (b >> 8 & 0xFF)) / 2) << 8 | ((a & 0xFF) + (b & 0xFF)) / 2;
        static uint Dark(uint a) => ((a >> 16 & 0xFF) * 9 / 10) << 16 | ((a >> 8 & 0xFF) * 9 / 10) << 8 | (a & 0xFF) * 9 / 10;
        var colors = string.Concat(new[]
        {
            ("dk1", c[1]), ("lt1", c[0]), ("dk2", c[3]), ("lt2", c[2]), ("accent1", c[4]), ("accent2", c[5]), ("accent3", c[0]), ("accent4", Dark(c[1])), ("accent5", Mix(c[4], c[0])), ("accent6", Dark(c[5])), ("hlink", c[6]), ("folHlink", c[7]),
        }.Select(static p => $"<a:{p.Item1}><a:srgbClr val=\"{p.Item2:X6}\"/></a:{p.Item1}>"));
        static string Font(string element, string face) => $"<a:{element}><a:latin typeface=\"{XmlText.Attr(face)}\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:{element}>";
        const string fill = $"<a:solidFill>{Ph}</a:solidFill>";
        static string Line(int width) => $"<a:ln w=\"{width.S()}\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill>{Ph}</a:solidFill><a:prstDash val=\"solid\"/></a:ln>";
        const string effect = "<a:effectStyle><a:effectLst/></a:effectStyle>";
        return PptDeck.Declaration + $"<a:theme xmlns:a=\"{Namespaces.A}\" name=\"{XmlText.Attr(name)}\"><a:themeElements><a:clrScheme name=\"{XmlText.Attr(name)}\">{colors}</a:clrScheme><a:fontScheme name=\"{XmlText.Attr(name)}\">"
            + Font("majorFont", major) + Font("minorFont", minor) + $"</a:fontScheme><a:fmtScheme name=\"Office\"><a:fillStyleLst>{fill}{fill}{fill}</a:fillStyleLst><a:lnStyleLst>{Line(9525)}{Line(25400)}{Line(38100)}</a:lnStyleLst>"
            + $"<a:effectStyleLst>{effect}{effect}{effect}</a:effectStyleLst><a:bgFillStyleLst>{fill}{fill}{fill}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>";
    }
}

/// <summary>Names and prompts that stand in the presentation itself, in its own language.</summary>
internal sealed record PptWords(string TitleSlide, string TitleContent, string TwoContent, string TitleOnly, string Blank, string Own, string Title, string Text, string Subtitle, string Theme)
{
    public static PptWords For(string? language) => language?.StartsWith("pl", StringComparison.OrdinalIgnoreCase) == true
        ? new("Slajd tytułowy", "Tytuł i zawartość", "Dwa elementy zawartości", "Tylko tytuł", "Pusty", "Układ", "Kliknij, aby edytować styl", "Kliknij, aby edytować style wzorca tekstu", "Kliknij, aby edytować styl wzorca podtytułu", "Projekt")
        : new("Title Slide", "Title and Content", "Two Content", "Title Only", "Blank", "Layout", "Click to edit Master title style", "Click to edit Master text styles", "Click to edit Master subtitle style", "Design");
}
