using System.Globalization;
using System.IO;
using System.Windows;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Sheet.Wpf.Printing;

/// <summary>The pictures of a sheet's header and footer: VML shapes in a part of their own, named by their place ("LH", "CFEVEN").</summary>
internal static class HeaderPictures
{
    private static readonly HashSet<string> Places = [.. from side in "LCR" from edge in "HF" from kind in new[] { "", "EVEN", "FIRST" } select $"{side}{edge}{kind}"];

    public static Dictionary<string, (XElem Shape, string Part)> Of(Worksheet sheet)
    {
        var found = new Dictionary<string, (XElem, string)>(StringComparer.OrdinalIgnoreCase);
        var package = sheet.Workbook.Package;
        if (sheet.Part is not { } part) return found;
        foreach (var rel in package.RelsOf(part))
        {
            if (rel.External || rel.Kind != "vmlDrawing" || !package.Exists(rel.Target)) continue;
            try
            {
                // notes have such a part too: its shapes have other names
                foreach (var shape in package.ReadXml(rel.Target)?.Descendants().Where(e => e.Name == "v:shape") ?? [])
                    if (shape["id"] is { } id && Places.Contains(id)) found.TryAdd(id, (shape, rel.Target));
            }
            catch (InvalidDataException)
            {
                // damaged: the header prints without its picture
            }
        }
        return found;
    }

    /// <summary>Points, from the shape's style.</summary>
    public static Size? SizeOf(XElem shape)
    {
        double w = 0, h = 0;
        foreach (var item in (shape["style"] ?? "").Split(';'))
        {
            var colon = item.IndexOf(':');
            if (colon < 0) continue;
            var name = item[..colon].Trim();
            if (name == "width") w = Points(item[(colon + 1)..]);
            else if (name == "height") h = Points(item[(colon + 1)..]);
        }
        return w > 0 && h > 0 ? new Size(w, h) : null;

        static double Points(string s)
        {
            s = s.Trim();
            var unit = s.Length > 2 ? s[^2..] : "";
            if (!double.TryParse(char.IsLetter(unit.FirstOrDefault()) ? s[..^2] : s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v)) return 0;
            return v * unit switch { "in" => 72, "cm" => 72 / 2.54, "mm" => 72 / 25.4, "px" => 0.75, "pc" => 12, _ => 1 };
        }
    }
}
