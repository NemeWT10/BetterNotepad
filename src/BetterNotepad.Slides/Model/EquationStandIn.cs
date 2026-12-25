using System.Collections.Immutable;
using BetterNotepad.Office.Equations;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Model;

/// <summary>
/// A shape with an equation in its text is written twice, as PowerPoint does it: as it is for programs that know equations, and with the
/// equations as plain text for the others.
/// </summary>
internal static class EquationStandIn
{
    public static string Compose(ShapeSource source, TextBody text)
    {
        var shape = Shape(source, text);
        // the alternative may be there for another reason than an equation: then only the text inside changes
        if (source.Whole.Element is { Name: "mc:AlternateContent" } old && !(old.Child("mc:Choice")?["Requires"] ?? "").Split(' ').Contains("a14")) return source.Compose(text.Xml);
        return !text.HasEquation ? shape
            : $"<mc:AlternateContent xmlns:mc=\"{Namespaces.Mc}\"><mc:Choice xmlns:a14=\"{Namespaces.UriOf("a14")}\" Requires=\"a14\">{shape}</mc:Choice><mc:Fallback>{Shape(source, Plain(text))}</mc:Fallback></mc:AlternateContent>";
    }

    private static string Shape(ShapeSource s, TextBody text) =>
        string.Concat(s.Whole.Source.AsSpan(s.Drawn.Start, s.From - s.Drawn.Start), text.Xml, s.Whole.Source.AsSpan(s.To, s.Drawn.End - s.To));

    private static TextBody Plain(TextBody text) => text.With([.. text.Paragraphs.Select(static p =>
    {
        for (var i = p.Objects.Length - 1; i >= 0; i--)
        {
            if (p.Objects[i] is not { Object: EquationObject equation, Offset: var at }) continue;
            var props = p.PropsAt(at);
            p = Editing.ParagraphEdit.Insert(Editing.ParagraphEdit.Delete(p, at, at + 1), at, Text(equation).Replace('\n', ' '), props);
        }
        return p;
    })]);

    /// <summary>An equation written in a line: "(a+b)/2".</summary>
    public static string Text(EquationObject equation)
    {
        try
        {
            return equation.Math is { } m ? LinearWriter.Write(OmmlReader.Read(m)) : "";
        }
        catch (Exception e) when (e is InvalidDataException or ArgumentException or InvalidOperationException or IndexOutOfRangeException or NullReferenceException)
        {
            return "";
        }
    }
}
