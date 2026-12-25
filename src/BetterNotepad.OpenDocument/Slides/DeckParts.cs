using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Slides;

/// <summary>A place for text or an object on a master or layout, as the slides below it see it.</summary>
/// <param name="Type">"title", "body", "" (anything), "dt"…, as in p:ph.</param>
/// <param name="Class">What OpenDocument calls it: "title", "outline", "page-number"…</param>
/// <param name="Levels">All its text has from here and from below.</param>
/// <param name="Body">a:bodyPr.</param>
/// <param name="Paint">Fill, line and effects.</param>
internal sealed record DeckPlace(string Type, uint Index, string Class, OdfBox Box, OdfLevels Levels, string Body, string Paint)
{
    public bool IsFooter => Type is "dt" or "ftr" or "sldNum" or "hdr";

    public string Xml => $"<p:ph{(Type.Length == 0 ? "" : $" type=\"{Type}\"")}{(Index == 0 ? "" : $" idx=\"{Index}\"")}/>";

    public bool IsNear(OdfBox b) => Math.Abs(Box.X - b.X) < 1300 && Math.Abs(Box.Y - b.Y) < 1300 && Math.Abs(Box.Width - b.Width) < 1300 && Math.Abs(Box.Height - b.Height) < 1300 && b.Rotation == Box.Rotation;

    public double Distance(OdfBox b) => Math.Abs((double)Box.X - b.X) + Math.Abs((double)Box.Y - b.Y) + Math.Abs((double)Box.Right - b.X - b.Width) + Math.Abs((double)Box.Bottom - b.Y - b.Height);
}

/// <summary>A layout that was written.</summary>
internal sealed class DeckLayout
{
    public required string Part { get; init; }

    /// <summary>The kinds of its places, for finding it again.</summary>
    public string Key { get; init; } = "";

    public List<DeckPlace> Places { get; init; } = [];

    public string Background { get; init; } = "";
}

/// <summary>A master of PowerPoint and what was made of it.</summary>
internal sealed class DeckMaster
{
    /// <summary>The page it comes from; null when a file only has pages for the layouts.</summary>
    public required OdfMasterPage Page { get; init; }

    public string Part { get; set; } = "";
    public string Theme { get; set; } = "";

    /// <summary>The number in "Master2-Layout3-…"; 0 for a master of LibreOffice, which has no layouts.</summary>
    public int Number { get; init; }

    public List<DeckPlace> Places { get; } = [];
    public List<DeckLayout> Layouts { get; } = [];

    /// <summary>Layouts that have a page of their own.</summary>
    public List<(OdfMasterPage Page, string Type)> Pages { get; } = [];
    public Dictionary<string, DeckLayout> ByPage { get; } = new(StringComparer.Ordinal);

    public string Background { get; set; } = "";
    public OdfLevels Title { get; set; } = new([]);
    public OdfLevels Text { get; set; } = new([]);
    public string MajorFont { get; set; } = "";
    public string MinorFont { get; set; } = "";
    public bool IsDark { get; set; }
}

/// <summary>Parts of PresentationML that are always the same.</summary>
internal static class DeckXml
{
    public const string Declaration = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n", Main = "ppt/presentation.xml";
    public const string Root = $" xmlns:a=\"{Namespaces.A}\" xmlns:r=\"{Namespaces.R}\" xmlns:p=\"{Namespaces.P}\"";
    public const string Inherit = "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>";

    private const string Tree = "<p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>";

    public static string Page(string root, string attributes, string name, string background, string shapes, string rest) =>
        $"{Declaration}<{root}{Root}{attributes}><p:cSld{(name.Length == 0 ? "" : $" name=\"{XmlText.Attr(name)}\"")}>{background}{Tree}{shapes}</p:spTree></p:cSld>{rest}</{root}>";

    /// <summary>A placeholder with text.</summary>
    /// <param name="names">p:cNvPr.</param>
    public static string Place(string names, string ph, string properties, string body, string levels, string text) =>
        $"<p:sp><p:nvSpPr>{names}<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr><p:nvPr>{ph}</p:nvPr></p:nvSpPr>{(properties.Length == 0 ? "<p:spPr/>" : $"<p:spPr>{properties}</p:spPr>")}<p:txBody>{body}{(levels.Length == 0 ? "<a:lstStyle/>" : $"<a:lstStyle>{levels}</a:lstStyle>")}{text}</p:txBody></p:sp>";

    public static string Names(int id, string name) => $"<p:cNvPr id=\"{id}\" name=\"{XmlText.Attr(name)}\"/>";
}

/// <summary>Colors that OpenDocument files of newer programs name for a whole design (loext:theme).</summary>
internal static class DeckTheme
{
    private static readonly string[] Names = ["dark1", "light1", "dark2", "light2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hyperlink", "followed-hyperlink"];

    /// <summary>The twelve colors in the order of <see cref="ThemeXml.Slots"/>; null without a theme.</summary>
    public static (string Name, string[] Colors)? Read(XElem? holder)
    {
        if (holder?.Child("loext:theme") is not { } theme || theme.Child("loext:theme-colors") is not { } list) return null;
        var colors = Names.Select(n => OdfUnits.Hex(list.ChildrenNamed("loext:color").FirstOrDefault(c => c["loext:name"] == n)?["loext:color"])).ToArray();
        return colors.Any(static c => c is null) ? null : (theme["loext:name"] ?? "Office", [.. colors.Select(static c => c!)]);
    }

    public static string Write(string name, Theme theme)
    {
        var sb = new StringBuilder($"<loext:theme loext:name=\"{XmlText.Attr(name)}\"><loext:theme-colors loext:name=\"{XmlText.Attr(name)}\">");
        for (var i = 0; i < Names.Length; i++) sb.Append($"<loext:color loext:name=\"{Names[i]}\" loext:color=\"{OdfUnits.Color(theme.Color(ThemeXml.Slots[i]) ?? Rgba.Black)}\"/>");
        return sb.Append("</loext:theme-colors></loext:theme>").ToString();
    }

    /// <summary>"accent1" → "accent1", "dk1" → "dark1", "hlink" → "hyperlink"; null for what is no color of a theme.</summary>
    public static string? Slot(string office) => Array.IndexOf(ThemeXml.Slots, office) is >= 0 and var i ? Names[i] : null;
}
