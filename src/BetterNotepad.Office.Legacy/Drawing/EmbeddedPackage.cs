using System.Text.RegularExpressions;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.Drawing;

/// <summary>
/// Since 2007 the programs put small packages of the new format into old files, for what the old one cannot say: the theme, and
/// the full description of a shape.
/// </summary>
internal static class EmbeddedPackage
{
    /// <summary>The theme; null when it is damaged or needs pictures, which are not carried over.</summary>
    public static string? Theme(byte[] package)
    {
        return Read(package, p => p.Contains("theme/theme", StringComparison.OrdinalIgnoreCase) && !p.Contains("Manager", StringComparison.OrdinalIgnoreCase), "a:theme");
    }

    /// <summary>The shape as an element of a drawing part; null when there is none or it leans on other parts.</summary>
    public static (string Xml, string Text)? Shape(byte[] package)
    {
        if (Read(package, p => p.StartsWith("drs/", StringComparison.Ordinal) && p.EndsWith("xml.xml", StringComparison.Ordinal), null) is not { } text) return null;
        var root = XmlParser.Parse(text);
        if (root.Descendants().FirstOrDefault(e => e.Name is "xdr:sp" or "xdr:cxnSp") is not { } shape) return null;
        var words = string.Join('\n', shape.Descendants().Where(e => e.Name == "a:p").Select(p => string.Concat(p.Descendants().Where(e => e.Name is "a:t" or "a:br").Select(e => e.Name == "a:t" ? e.Text : "\n"))));
        var xml = text[shape.Start..shape.End];
        // taken out of its document it may only use names the drawing part knows
        foreach (Match name in Regex.Matches(xml, @"[<\s/]([A-Za-z0-9]+):[A-Za-z]+(?=[\s=/>])"))
            if (name.Groups[1].Value is not ("xdr" or "a" or "xml" or "xmlns") && !xml.Contains($"xmlns:{name.Groups[1].Value}=", StringComparison.Ordinal)) return null;
        return (xml, words);
    }

    private static string? Read(byte[] data, Func<string, bool> wanted, string? root)
    {
        if (data is not [(byte)'P', (byte)'K', ..]) return null;
        try
        {
            using var package = OfficePackage.Open(data);
            var part = package.PartNames.FirstOrDefault(p => p.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) && wanted(p));
            if (part is null || package.RelsOf(part).Count > 0) return null;
            var text = package.ReadText(part);
            return XmlParser.Parse(text).Name is var name && (root is null || name == root) && !text.Contains("<!", StringComparison.Ordinal) ? text : null;
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }
}
