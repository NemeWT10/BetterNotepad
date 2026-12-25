using System.Globalization;
using System.Text;

namespace BetterNotepad.Office.Equations;

/// <summary>Font commands of the page applied to a whole equation: size and color of every run, bar and bracket.</summary>
public static class MathFormat
{
    /// <param name="equation">The equation.</param>
    /// <param name="size">Points; null leaves the sizes.</param>
    /// <param name="color">RRGGBB or "auto"; null leaves the colors.</param>
    public static MathEquation With(this MathEquation equation, double? size, string? color)
    {
        if (size is null && color is null) return equation;
        MathTextProps Props(MathTextProps p) => Change(p, size, color);
        string? Ctrl(string? ctrl) => ctrl is null ? null : "<m:ctrlPr>" + Change(OmmlReader.CtrlProps(ctrl) ?? MathTextProps.None, size, color).Raw + "</m:ctrlPr>";
        MathRow Walk(MathRow row) => row.IsEmpty && row.Ctrl is null ? row : new MathRow([.. row.Items.Select(n => n switch
        {
            MathRun r => r with { Props = Props(r.Props) },
            MathStructure s => s with { Ctrl = Ctrl(s.Ctrl), Slots = [.. s.Slots.Select(Walk)] },
            _ => n,
        })]) { ArgSize = row.ArgSize, Ctrl = Ctrl(row.Ctrl) };
        return equation with { Lines = [.. equation.Lines.Select(Walk)] };
    }

    /// <summary>The order of w:rPr's children up to the size: what comes after stays behind.</summary>
    private static readonly string[] Order =
    [
        "w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps", "w:strike", "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint", "w:noProof", "w:snapToGrid", "w:vanish", "w:webHidden",
        "w:color", "w:spacing", "w:w", "w:kern", "w:position", "w:sz", "w:szCs",
    ];

    private static MathTextProps Change(MathTextProps p, double? size, string? color)
    {
        var children = p.Raw is null ? [] : OmmlReader.Parse(p.Raw).Children.Select(c => (c.Name, Xml: MathXml.Of(c))).ToList();
        void Set(string name, string value)
        {
            children.RemoveAll(c => c.Name == name);
            var rank = Array.IndexOf(Order, name);
            var at = children.FindIndex(c => Array.IndexOf(Order, c.Name) is var i && (i < 0 || i > rank));
            children.Insert(at < 0 ? children.Count : at, (name, $"<{name} w:val=\"{value}\"/>"));
        }
        if (color is not null) Set("w:color", color);
        if (size is { } points)
        {
            var half = Math.Round(points * 2).ToString(CultureInfo.InvariantCulture);
            Set("w:sz", half);
            Set("w:szCs", half);
        }
        var raw = new StringBuilder("<w:rPr>");
        foreach (var (_, xml) in children) raw.Append(xml);
        return OmmlReader.Props(OmmlReader.Parse(raw.Append("</w:rPr>").ToString()));
    }
}
