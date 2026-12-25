using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Model;

/// <summary>
/// An element together with the text it stands in: a whole part right after reading, only its own slice after an edit. Pieces use
/// the usual prefixes ("p:", "a:", "r:"…) and need no declarations of them.
/// </summary>
public sealed class Fragment(string source, XElem element)
{
    private string? _xml;

    /// <summary>The text the places of <see cref="Element"/> count in.</summary>
    public string Source { get; } = source;

    public XElem Element { get; } = element;

    /// <summary>The element's own text.</summary>
    public string Xml => _xml ??= Element.Start == 0 && Element.End == Source.Length ? Source : Source[Element.Start..Element.End];

    /// <summary>The text of a descendant.</summary>
    public string Slice(XElem e) => Source[e.Start..e.End];

    public static Fragment Parse(string xml) => new(xml, XmlParser.ParseFragment(xml));
}
