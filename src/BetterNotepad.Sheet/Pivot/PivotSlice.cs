using BetterNotepad.Office.Xml;

namespace BetterNotepad.Sheet.Pivots;

/// <summary>An element that was cut out of a part: it is read again inside an element that declares what the root of the part did.</summary>
internal readonly struct PivotSlice
{
    public string Text { get; }
    public XElem Element { get; }

    public PivotSlice(string slice)
    {
        Text = $"<w xmlns=\"{Namespaces.X}\" xmlns:x=\"{Namespaces.X}\" xmlns:r=\"{Namespaces.R}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\">{slice}</w>";
        Element = XmlParser.Parse(Text).Children[0];
    }

    public Writing.StartTag Tag => Writing.StartTag.Parse(Text[Element.Start..Element.ContentStart]);

    public string this[XElem e] => Text[e.Start..e.End];
}
