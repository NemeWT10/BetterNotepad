using System.Collections.Immutable;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Writing;

/// <summary>
/// Fields keep the text they showed last beside what they are. Programs that do not work them out show just that, so slide numbers and
/// dates are brought up to date when a page is written, as PowerPoint does. Only these texts change, letter for letter.
/// </summary>
internal static partial class StoredFields
{
    // a field without content closes at once: it must not reach on to the end of the next one
    [GeneratedRegex("(<a:fld (?=[^>]*\\btype=\"(slidenum|datetime\\w*)\")[^>]*(?<!/)>)(.*?)(?=</a:fld>)", RegexOptions.CultureInvariant | RegexOptions.Singleline)]
    private static partial Regex Fields();

    [GeneratedRegex("<a:t>([^<]*)</a:t>|<a:t ?/>", RegexOptions.CultureInvariant)]
    private static partial Regex Shown();

    [GeneratedRegex("<a:rPr[^>]* lang=\"([^\"]+)\"", RegexOptions.CultureInvariant)]
    private static partial Regex Language();

    /// <param name="number">The slide's number; null leaves numbers as they are.</param>
    /// <param name="today">For the dates; null leaves them as they are.</param>
    public static PageContent Current(PageContent content, int? number, DateTime? today)
    {
        if (content.Problem is not null) return content;
        var shapes = content.Shapes.Select(s => s.Xml is var xml && xml.Contains("<a:fld ", StringComparison.Ordinal) && Current(xml, number, today) is var next && next != xml ? ShapeReader.Read(next) : s).ToImmutableArray();
        return shapes.AsSpan().SequenceEqual(content.Shapes.AsSpan()) ? content : content.With(shapes);
    }

    private static string Current(string xml, int? number, DateTime? today) => Fields().Replace(xml, field =>
    {
        var (type, inside) = (field.Groups[2].Value, field.Groups[3].Value);
        var language = Language().Match(inside) is { Success: true } l ? XmlText.Decode(l.Groups[1].Value) : null;
        // the form of a date follows its language: without one it is not known here
        if (type == "slidenum" ? number is null : today is null || language is null) return field.Value;
        return field.Groups[1].Value + Shown().Replace(inside, was =>
        {
            var old = XmlText.Decode(was.Groups[1].Value);
            var now = FieldText.Of(new FieldObject { Type = type, Shown = old, Xml = "" }, number, today ?? default, language);
            return now == old ? was.Value : $"<a:t>{XmlText.Content(now)}</a:t>";
        }, 1);
    });

    /// <summary>Has the page a slide number? Pages nobody has read yet are not taken apart for the question.</summary>
    public static bool HasNumber(SlidePage page, Office.Package.OfficePackage package) =>
        page.IsLoaded ? page.Content.Shapes.Any(static s => s.Xml.Contains("\"slidenum\"", StringComparison.Ordinal)) : HasNumber(page.Part, package);

    public static bool HasNumber(string? part, Office.Package.OfficePackage package) => part is not null && package.Exists(part) && package.ReadText(part).Contains("slidenum", StringComparison.Ordinal);
}
