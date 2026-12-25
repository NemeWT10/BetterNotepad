using System.Globalization;
using System.Text.RegularExpressions;
using BetterNotepad.Office;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Word.Reading;

/// <summary>
/// The w14: effects of letters (fill, outline, shadow, glow, reflection). They are the elements of drawings under another prefix, but for one thing:
/// w14:alpha says how much shines through, a:alpha how much covers.
/// </summary>
internal static partial class LetterEffects
{
    /// <summary>The same in the words of drawings.</summary>
    public static string AsDrawing(string raw) => Alpha().Replace(Attribute().Replace(Element().Replace(raw, "<$1a:"), " $1="),
        static m => $"<a:alpha val=\"{(100000 - Math.Clamp(int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), 0, 100000)).ToString(CultureInfo.InvariantCulture)}\"");

    /// <summary>A root around the effects of one run in the words of drawings; null when they are damaged.</summary>
    public static XElem? Parse(string raw)
    {
        try
        {
            return XmlParser.Parse($"<bn xmlns:a=\"{Namespaces.A}\" xmlns:w=\"{Namespaces.W}\" xmlns:w14=\"{Namespaces.UriOf("w14")}\" xmlns:w15=\"{Namespaces.UriOf("w15")}\" xmlns:r=\"{Namespaces.R}\">{AsDrawing(raw)}</bn>");
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    [GeneratedRegex(@"<(/?)w14:")]
    private static partial Regex Element();

    [GeneratedRegex(@" w14:(\w+)=")]
    private static partial Regex Attribute();

    [GeneratedRegex("<a:alpha val=\"(\\d{1,9})\"")]
    private static partial Regex Alpha();
}
