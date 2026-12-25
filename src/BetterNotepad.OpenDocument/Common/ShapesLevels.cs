using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>
/// What nine levels of text have from a master, a layout or a shape (a:lvl1pPr…). Text that repeats it says it no more: files of Office name every
/// property at every word, and a presentation read from them would not follow its master any more.
/// </summary>
public sealed class OdfLevels
{
    private sealed record Known(Dictionary<string, string> Paragraph, Dictionary<string, string> Letters);

    private readonly string[] _xml;
    private readonly Known[] _known;
    private readonly Dictionary<(int, string), string> _done = [];

    /// <param name="xml">For each level an a:lvlNpPr, or "".</param>
    /// <param name="under">What lies below: a level that says less than all has the rest from there.</param>
    public OdfLevels(IReadOnlyList<string> xml, OdfLevels? under = null)
    {
        _xml = [.. Enumerable.Range(0, 9).Select(i => i < xml.Count ? xml[i] : "")];
        _known = new Known[9];
        for (var i = 0; i < 9; i++)
        {
            Dictionary<string, string> paragraph = under is null ? new(StringComparer.Ordinal) : new(under._known[i].Paragraph), letters = under is null ? new(StringComparer.Ordinal) : new(under._known[i].Letters);
            if (_xml[i].Length > 0)
            {
                Take(_xml[i], paragraph);
                var root = XmlParser.ParseFragment(_xml[i]);
                if (root.Child("a:defRPr") is { } d) Take(_xml[i][d.Start..d.End], letters);
            }
            _known[i] = new Known(paragraph, letters);
        }
    }

    /// <summary>For a:lstStyle or p:bodyStyle.</summary>
    public string Xml => string.Concat(_xml);

    public string this[int level] => _xml[level];

    /// <summary>The size of letters in points.</summary>
    public double Size(int level) => _known[Math.Clamp(level, 0, 8)].Letters.TryGetValue("@sz", out var s) && int.TryParse(s, out var v) ? v / 100.0 : 18;

    private static string Kind(string name) => name switch
    {
        "a:buClrTx" or "a:buClr" => "color", "a:buSzTx" or "a:buSzPct" or "a:buSzPts" => "size", "a:buFontTx" or "a:buFont" => "font", "a:buNone" or "a:buChar" or "a:buAutoNum" or "a:buBlip" => "bullet",
        "a:noFill" or "a:solidFill" or "a:gradFill" or "a:pattFill" or "a:blipFill" => "fill", _ => name,
    };

    private static void Take(string xml, Dictionary<string, string> into)
    {
        var e = XmlParser.ParseFragment(xml);
        foreach (var a in e.Attrs) into["@" + a.Name] = a.Value;
        foreach (var c in e.Children)
            if (c.Name != "a:defRPr") into[Kind(c.Name)] = xml[c.Start..c.End];
    }

    /// <summary>An a:pPr without what its level has already.</summary>
    public string Paragraph(int level, string xml) => Reduced(Math.Clamp(level, 0, 8), xml, false);

    /// <summary>An a:rPr or a:endParaRPr without it.</summary>
    public string Letters(int level, string xml) => Reduced(Math.Clamp(level, 0, 8), xml, true);

    private string Reduced(int level, string xml, bool letters)
    {
        if (xml.Length == 0) return "";
        if (_done.TryGetValue((level, xml), out var there)) return there;
        var known = letters ? _known[level].Letters : _known[level].Paragraph;
        var e = XmlParser.ParseFragment(xml);
        var sb = new StringBuilder("<").Append(e.Name);
        var some = false;
        foreach (var a in e.Attrs)
        {
            if (known.TryGetValue("@" + a.Name, out var v) && v == a.Value) continue;
            sb.Append(' ').Append(a.Name).Append("=\"").Append(XmlText.Attr(a.Value)).Append('"');
            some = true;
        }
        var inside = new StringBuilder();
        var bullet = e.Children.Any(c => c.Name is "a:buChar" or "a:buAutoNum" or "a:buBlip");
        var said = e.Children.Select(c => Kind(c.Name)).ToHashSet(StringComparer.Ordinal);
        var added = false;
        foreach (var c in e.Children)
        {
            // a bullet that names no color has that of its text, whatever the level says
            if (bullet && !added && c.Name.StartsWith("a:bu", StringComparison.Ordinal))
            {
                added = true;
                if (!said.Contains("color") && known.TryGetValue("color", out var k) && k != "<a:buClrTx/>") inside.Append("<a:buClrTx/>");
            }
            if (bullet && Kind(c.Name) is "font" or "bullet" && !said.Contains("size") && known.TryGetValue("size", out var s) && s != "<a:buSzTx/>")
            {
                inside.Append("<a:buSzTx/>");
                said.Add("size");
            }
            var piece = xml[c.Start..c.End];
            if (known.TryGetValue(Kind(c.Name), out var has) && has == piece) continue;
            inside.Append(piece);
        }
        var result = inside.Length > 0 ? $"{sb}>{inside}</{e.Name}>" : some ? $"{sb}/>" : "";
        if (_done.Count < 20_000) _done[(level, xml)] = result;
        return result;
    }
}
