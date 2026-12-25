using System.Globalization;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Writing;

/// <summary>Writes pages and their shapes the way PowerPoint does.</summary>
internal static class PageXml
{
    public const string Empty = "<a:p/>";

    /// <summary>A whole page part. <paramref name="root"/>: "p:sld", "p:sldLayout"…</summary>
    public static string Page(string root, string attributes, string name, string background, string shapes, string rest, bool creationId = true) =>
        PresentationWriter.Declaration + $"<{root} xmlns:a=\"{Namespaces.A}\" xmlns:r=\"{Namespaces.R}\" xmlns:p=\"{Namespaces.P}\"{attributes}><p:cSld{(name.Length == 0 ? "" : $" name=\"{XmlText.Attr(name)}\"")}>{background}"
        + "<p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>"
        + shapes + "</p:spTree>" + (creationId ? CreationId() : "") + "</p:cSld>" + rest + $"</{root}>";

    /// <summary>The number that tells a slide from its copies (comments refer to it).</summary>
    public static string CreationId() => string.Create(CultureInfo.InvariantCulture,
        $"<p:extLst><p:ext uri=\"{{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}}\"><p14:creationId xmlns:p14=\"http://schemas.microsoft.com/office/powerpoint/2010/main\" val=\"{Random.Shared.NextInt64(1, uint.MaxValue)}\"/></p:ext></p:extLst>");

    public const string MasterColors = "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>";

    /// <summary>p:cNvPr with the id newer programs know the shape by.</summary>
    public static string Names(int id, string name, string more = "") => string.Create(CultureInfo.InvariantCulture,
        $"<p:cNvPr id=\"{id}\" name=\"{XmlText.Attr(name)}\"{more}><a:extLst><a:ext uri=\"{{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}}\"><a16:creationId xmlns:a16=\"http://schemas.microsoft.com/office/drawing/2014/main\" id=\"{NewGuid()}\"/></a:ext></a:extLst></p:cNvPr>");

    public static string NewGuid() => Guid.NewGuid().ToString("B").ToUpperInvariant();

    /// <summary>p:ph.</summary>
    public static string Ph(string type, uint index, string? size = null, bool vertical = false, bool ownPrompt = false) => "<p:ph" + (type == "obj" ? "" : $" type=\"{type}\"") + (vertical ? " orient=\"vert\"" : "")
        + (size is null ? "" : $" sz=\"{size}\"") + (index == 0 ? "" : string.Create(CultureInfo.InvariantCulture, $" idx=\"{index}\"")) + (ownPrompt ? " hasCustomPrompt=\"1\"" : "") + "/>";

    /// <summary>A placeholder with text (also an empty one for pictures, tables and the like).</summary>
    /// <param name="properties">Inside of p:spPr.</param>
    public static string Placeholder(int id, string name, string ph, string properties, string body, string styles, string paragraphs) =>
        $"<p:sp><p:nvSpPr>{Names(id, name)}<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr><p:nvPr>{ph}</p:nvPr></p:nvSpPr>{(properties.Length == 0 ? "<p:spPr/>" : $"<p:spPr>{properties}</p:spPr>")}"
        + $"<p:txBody>{body}{(styles.Length == 0 ? "<a:lstStyle/>" : $"<a:lstStyle>{styles}</a:lstStyle>")}{paragraphs}</p:txBody></p:sp>";

    public static string Transform(ShapeBox b, string element = "a:xfrm") => string.Create(CultureInfo.InvariantCulture,
        $"<{element}{Turn(b)}><a:off x=\"{b.X}\" y=\"{b.Y}\"/><a:ext cx=\"{b.Width}\" cy=\"{b.Height}\"/></{element}>");

    /// <summary>The attributes for turn and mirroring.</summary>
    public static string Turn(ShapeBox b)
    {
        var rot = (int)Math.Round(((b.Rotation % 360) + 360) % 360 * 60000) % 21600000;
        return (rot == 0 ? "" : " rot=\"" + rot.ToString(CultureInfo.InvariantCulture) + "\"") + (b.FlipH ? " flipH=\"1\"" : "") + (b.FlipV ? " flipV=\"1\"" : "");
    }

    public static string Field(string type, string language, string shown) => $"<a:fld id=\"{NewGuid()}\" type=\"{type}\"><a:rPr lang=\"{XmlText.Attr(language)}\"/><a:t>{XmlText.Content(shown)}</a:t></a:fld>";
}

/// <summary>Names and prompts that stand in the file itself, in the language the presentation is made in.</summary>
internal sealed record FileTexts
{
    public string Title { get; init; } = "Title";
    public string Subtitle { get; init; } = "Subtitle";
    public string Content { get; init; } = "Content Placeholder";
    public string Text { get; init; } = "Text Placeholder";
    public string Picture { get; init; } = "Picture Placeholder";
    public string Chart { get; init; } = "Chart Placeholder";
    public string Table { get; init; } = "Table Placeholder";
    public string Media { get; init; } = "Media Placeholder";
    public string Diagram { get; init; } = "SmartArt Placeholder";
    public string NewLayout { get; init; } = "Custom Layout";
    public string VerticalText { get; init; } = "Vertical Text Placeholder";
    public string VerticalTitle { get; init; } = "Vertical Title";
    public string Date { get; init; } = "Date Placeholder";
    public string Footer { get; init; } = "Footer Placeholder";
    public string Number { get; init; } = "Slide Number Placeholder";
    public string Header { get; init; } = "Header Placeholder";
    public string SlideImage { get; init; } = "Slide Image Placeholder";
    public string Notes { get; init; } = "Notes Placeholder";
    public string EditTitle { get; init; } = "Click to edit Master title style";
    public string EditSubtitle { get; init; } = "Click to edit Master subtitle style";
    public string EditPicture { get; init; } = "Click icon to add picture";
    /// <summary>The five levels of text.</summary>
    public string[] EditText { get; init; } = ["Click to edit Master text styles", "Second level", "Third level", "Fourth level", "Fifth level"];
    /// <summary>The eleven layouts in their order.</summary>
    public string[] Layouts { get; init; } =
        ["Title Slide", "Title and Content", "Section Header", "Two Content", "Comparison", "Title Only", "Blank", "Content with Caption", "Picture with Caption", "Title and Vertical Text", "Vertical Title and Text"];
    public string ThemeName { get; init; } = "Office Theme";

    public static FileTexts For(string language) => language.StartsWith("pl", StringComparison.OrdinalIgnoreCase) ? Polish : English;

    private static readonly FileTexts English = new(), Polish = new()
    {
        Title = "Tytuł", Subtitle = "Podtytuł", Content = "Symbol zastępczy zawartości", Text = "Symbol zastępczy tekstu", Chart = "Symbol zastępczy wykresu", Table = "Symbol zastępczy tabeli", Media = "Symbol zastępczy obiektu multimediów", Diagram = "Symbol zastępczy obiektu SmartArt", NewLayout = "Układ niestandardowy",
        Picture = "Symbol zastępczy obrazu", VerticalText = "Symbol zastępczy tekstu pionowego",
        VerticalTitle = "Tytuł pionowy", Date = "Symbol zastępczy daty", Footer = "Symbol zastępczy stopki", Number = "Symbol zastępczy numeru slajdu", Header = "Symbol zastępczy nagłówka",
        SlideImage = "Symbol zastępczy obrazu slajdu", Notes = "Symbol zastępczy notatek", EditTitle = "Kliknij, aby edytować styl", EditSubtitle = "Kliknij, aby edytować styl wzorca podtytułu",
        EditPicture = "Kliknij ikonę, aby dodać obraz", EditText = ["Kliknij, aby edytować style wzorca tekstu", "Drugi poziom", "Trzeci poziom", "Czwarty poziom", "Piąty poziom"],
        Layouts = ["Slajd tytułowy", "Tytuł i zawartość", "Nagłówek sekcji", "Dwa elementy zawartości", "Porównanie", "Tylko tytuł", "Pusty", "Zawartość z podpisem", "Obraz z podpisem", "Tytuł i tekst pionowy", "Tytuł pionowy i tekst"],
        ThemeName = "Motyw pakietu Office",
    };
}
