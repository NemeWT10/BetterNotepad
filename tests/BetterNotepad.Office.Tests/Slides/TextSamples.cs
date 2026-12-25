using System.Windows;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf;
using BetterNotepad.Slides.Wpf.Typesetting;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>Texts of shapes made from a few words of XML, laid out without any presentation around them.</summary>
internal static class TextSamples
{
    private const string A = "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";

    public static readonly OfficePackage Package = OfficePackage.CreateEmpty();

    /// <summary>Calibri 18 pt without anything else, as a new text box has it.</summary>
    public static readonly TextStyles Styles = StylesOf("<a:lvl1pPr><a:defRPr sz=\"1800\" kern=\"1200\"><a:latin typeface=\"Calibri\"/></a:defRPr></a:lvl1pPr>");

    public static TextStyles StylesOf(string levels) => new(Theme.Default, TextStyles.Merge([TextStyles.Read(Parse($"<a:lstStyle {A}>{levels}</a:lstStyle>"), "")]));

    public static XElem Parse(string xml) => XmlParser.Parse(xml);

    /// <param name="paragraphs">a:p elements.</param>
    public static TextBody Body(string paragraphs, string properties = "<a:bodyPr/>") => TextBody.Read(Fragment.Parse($"<p:txBody {A}>{properties}<a:lstStyle/>{paragraphs}</p:txBody>"));

    public static string P(string text, string pPr = "", string rPr = "") => $"<a:p>{(pPr.Length == 0 ? "" : pPr.StartsWith('<') ? pPr : $"<a:pPr {pPr}/>")}<a:r><a:rPr lang=\"en-US\" {rPr}/><a:t>{text}</a:t></a:r></a:p>";

    /// <param name="width">Of the text itself: the insets are added.</param>
    public static TextRequest Request(TextBody body, double width, double height = double.PositiveInfinity, BodyLook? look = null, TextStyles? styles = null)
    {
        look ??= new BodyLook();
        return new TextRequest(body, styles ?? Styles, look, new Size(width + look.Left + look.Right, height + look.Top + look.Bottom)) { Package = Package, Part = "" };
    }

    public static TextFlow Lay(string paragraphs, double width = 300, double height = double.PositiveInfinity, BodyLook? look = null, TextStyles? styles = null) =>
        new TextLayouter().Make(Request(Body(paragraphs), width, height, look, styles));

    /// <summary>The texts of the lines.</summary>
    public static string[] TextsOf(TextFlow flow) => [.. flow.Lines.Select(l => flow.Paragraphs[l.Paragraph].Shaped.Text[l.Start..l.End].TrimEnd('\n'))];
}
