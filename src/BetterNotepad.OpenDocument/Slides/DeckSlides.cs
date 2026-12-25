using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Writing;

namespace BetterNotepad.OpenDocument.Slides;

/// <summary>Slides, their shapes and their notes.</summary>
internal sealed partial class DeckReader
{
    private const string NotesMaster = "ppt/notesMasters/notesMaster1.xml", ChartType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

    /// <summary>What a master or layout makes of a shape with a class: its place, its own levels, and sample words instead of its text (null = its text).</summary>
    private delegate (DeckPlace Place, string Levels, string? Words)? Placer(OdfShape shape, string kind);

    /// <summary>Paragraphs that animations name: by their id the shape and their number in it.</summary>
    private readonly Dictionary<string, (int Shape, int Paragraph)> _targets = new(StringComparer.Ordinal);

    /// <summary>The shapes of a master or layout.</summary>
    /// <param name="m">The master below a layout; null for a master itself.</param>
    private string Tree(List<OdfShape> shapes, DeckMaster? m, Placer place)
    {
        var xml = new OdfShapeXml(OdfDialect.Slide, _part, _pictures);
        Prepare(xml, null);
        xml.Number(shapes, 2);
        var sb = new StringBuilder();
        foreach (var s in shapes)
        {
            if (s.Element["presentation:class"] is not { } kind)
            {
                var written = xml.Write(s);
                sb.Append(written);
                if (m is null && written.Length > 0) _hasBackdrop.Add(_part);
                continue;
            }
            if (place(s, kind) is not { } p) continue;
            var under = m is null ? null : Under(m, p.Place.Type);
            var where = under is not null && under.IsNear(s.Box) ? "" : s.Box.Xml() + (m is null ? s.Geometry : "");
            sb.Append(DeckXml.Place(xml.Names(s), p.Place.Xml, where + (under?.Paint == p.Place.Paint ? "" : p.Place.Paint), under?.Body == s.Body ? "<a:bodyPr/>" : s.Body, p.Levels, p.Words ?? TextOf(s, p.Place)));
        }
        return sb.ToString();
    }

    private void Prepare(OdfShapeXml xml, Func<OdfShape, DeckPlace?>? place)
    {
        xml.Text = s => "<a:lstStyle/>" + TextOf(s, null);
        xml.Click = ClickOf;
        xml.Graphic = GraphicOf;
        xml.Whole = s => s.Kind == OdfShapeKind.Media ? MediaXml(s, xml) : s.ObjectKind == "formula" ? EquationXml(s, xml) : null;
        if (place is not null) xml.Application = s => place(s)?.Xml ?? "";
    }

    /// <summary>A named style of a master: what it says, the place knows already.</summary>
    private static bool OfMaster(OdfStyle x) =>
        !x.Automatic && x.Family == "presentation" && x.Name.LastIndexOf('-') is > 0 and var at && (x.Name[(at + 1)..] is "title" or "subtitle" or "notes" || x.Name.AsSpan(at + 1).StartsWith("outline"));

    /// <summary>The paragraphs of a shape.</summary>
    /// <param name="place">What it follows; null for a shape that follows nobody.</param>
    private string TextOf(OdfShape s, DeckPlace? place)
    {
        if (s.Text is null) return $"<a:p><a:endParaRPr lang=\"{_language}\"/></a:p>";
        var style = s.Look.Style;
        var known = place?.Levels ?? _plain;
        var outline = s.Element["presentation:class"] == "outline";
        List<XElem>?[] letters = new List<XElem>?[9], paragraphs = new List<XElem>?[9], margins = new List<XElem>?[9];
        (List<XElem> Letters, List<XElem> Paragraphs) Own(int level) => place is null ? Whole(outline ? OfLevel(style, level) : style) : (_text.LettersOf(style, OfMaster), _text.ParagraphsOf(style, OfMaster));
        return _text.Write(s.Text, new OdfShapeText.Setting
        {
            Scope = s.Scope, Known = known, HasBullets = known[0].Contains("<a:buChar", StringComparison.Ordinal) || known[0].Contains("<a:buAutoNum", StringComparison.Ordinal) || known[0].Contains("<a:buBlip", StringComparison.Ordinal),
            List = ListOf(style), LetterLook = s.LetterLook, Paragraph = _styles.Find("paragraph", s.Element["draw:text-style-name"], s.Scope),
            ShapeLetters = l => letters[l] ??= Own(l).Letters, ShapeParagraphs = l => paragraphs[l] ??= Own(l).Paragraphs,
            // a list of its own adds to the margins the style of the place has
            Indents = place is null ? null : l => margins[l] ??= Whole(outline ? OfLevel(style, l) : style).Paragraphs,
            Written = (p, number) =>
            {
                foreach (var id in new[] { p["xml:id"], p["text:id"] })
                    if (id is not null) _targets.TryAdd(id, (s.Number, number));
            },
        });
    }

    // ───────────── a slide ─────────────

    private void WriteSlide(XElem page, int index)
    {
        var part = $"ppt/slides/slide{index + 1}.xml";
        _page = page;
        _targets.Clear();
        _films.Clear();
        var pageName = page["draw:master-page-name"] ?? "";
        var m = _masters.Find(x => x.ByPage.ContainsKey(pageName)) ?? _masters.Find(x => x.Page.Name == pageName) ?? _masters[0];
        FollowFonts(m);
        _shapes.Paint.ThemeColors = ThemeOf(m) is not null;
        var shapes = ShapesOf(page, OdfScope.Content, part);

        // what the slide has places for
        var classes = shapes.Where(static s => TypeOf(s.Element["presentation:class"]) is { } t && t is not ("sldImg" or "hdr")).ToList();
        if (!m.ByPage.TryGetValue(pageName, out var layout)) layout = LayoutFor(m, Wanted(classes));
        _package.AddRel(part, "slideLayout", layout.Part);
        var free = layout.Places.ToList();
        var places = new Dictionary<OdfShape, DeckPlace>();
        foreach (var s in classes.OrderBy(static s => s.Element["presentation:class"] is "title" or "subtitle" ? 0 : 1))
        {
            var kind = s.Element["presentation:class"]!;
            var type = TypeOf(kind)!;
            bool Fits(DeckPlace p) => type switch { "title" => p.Type is "title" or "ctrTitle", "dt" or "ftr" or "sldNum" => p.Type == type, _ => !p.IsFooter && p.Type is not ("title" or "ctrTitle") };
            if (free.Where(Fits).OrderBy(p => p.Class == kind ? 0 : 1).ThenBy(p => p.Distance(s.Box)).FirstOrDefault() is not { } found) continue;
            places[s] = found;
            free.Remove(found);
        }

        var xml = new OdfShapeXml(OdfDialect.Slide, part, _pictures);
        Prepare(xml, s => places.GetValueOrDefault(s));
        var next = xml.Number(shapes, 2);
        var sb = new StringBuilder();
        foreach (var s in shapes) sb.Append(OnSlide(s, xml, places));

        // LibreOffice shows date, footer and number of the master when the page says so
        var style = _styles.Find("drawing-page", page["draw:style-name"]);
        string? Prop(string name) => _styles.Get(style, "style:drawing-page-properties", name, false);
        foreach (var (type, show) in new[] { ("dt", "date-time"), ("ftr", "footer"), ("sldNum", "page-number") })
        {
            if (Prop($"presentation:display-{show}") != "true" || free.Find(p => p.Type == type) is not { } place) continue;
            var words = type == "sldNum" ? "" : Field(new XElem { Name = "presentation:" + show }) ?? "";
            if (type != "sldNum" && words.Trim('|').Length == 0) continue;
            sb.Append(DeckXml.Place(DeckXml.Names(next, $"{FooterName(type)} {next - 1}"), place.Xml, "", "<a:bodyPr/>", "", FooterText(type, words, (index + 1).ToString(CultureInfo.InvariantCulture))));
            next++;
        }

        var background = Background(style, part);
        if (background == layout.Background) background = "";
        var name = page["draw:name"] ?? "";
        // names nobody chose are not kept
        if (UsualName().IsMatch(name)) name = "";
        var attributes = (Prop("presentation:background-objects-visible") == "false" ? " showMasterSp=\"0\"" : "") + (Prop("presentation:visibility") == "hidden" ? " show=\"0\"" : "");
        var all = shapes.SelectMany(static s => s.All()).ToList();
        var numbers = all.Where(static s => s.Id is not null).GroupBy(static s => s.Id!).ToDictionary(static g => g.Key, static g => g.First().Number, StringComparer.Ordinal);
        var texts = all.Where(static s => s.Text is not null).Select(static s => s.Number).ToHashSet();
        var timing = new DeckTimingReader(_styles, _losses, id => _targets.TryGetValue(id, out var t) ? t : numbers.TryGetValue(id, out var n) ? (n, -1) : null, texts.Contains, SoundLink);
        var rest = DeckXml.Inherit + timing.Transition(style, page) + timing.Read(page, _films);
        _package.SetText(part, DeckXml.Page("p:sld", attributes, name, background, sb.ToString(), rest), ContentTypes.Slide);
        WriteComments(page, part, index + 1);
        if (page.Child("presentation:notes") is { } notes) WriteNotes(notes, part, index + 1);
    }

    [GeneratedRegex(@"^(page|Page|Slide|Slajd|Strona|Folie|Seite)\s?\d+$")]
    private static partial Regex UsualName();

    /// <summary>The places a slide of LibreOffice asks for, in the order of a layout.</summary>
    private static List<(string, string, OdfBox)> Wanted(List<OdfShape> classes)
    {
        var list = new List<(string Type, string Class, OdfBox Box)>();
        var subtitle = classes.Exists(static s => s.Element["presentation:class"] == "subtitle");
        foreach (var s in classes)
        {
            var kind = s.Element["presentation:class"]!;
            var type = TypeOf(kind)!;
            if (type is "dt" or "ftr" or "sldNum" || (type == "title" && list.Exists(static l => l.Type is "title" or "ctrTitle")) || (type == "subTitle" && list.Exists(static l => l.Type == "subTitle"))) continue;
            list.Add((type == "title" ? subtitle ? "ctrTitle" : "title" : type == "subTitle" ? type : "", kind, s.Box with { Rotation = 0, FlipH = false, FlipV = false }));
        }
        return [.. list.OrderBy(static l => l.Type switch { "title" or "ctrTitle" => 0, "subTitle" => 1, _ => 2 })];
    }

    private string OnSlide(OdfShape s, OdfShapeXml xml, Dictionary<OdfShape, DeckPlace> places)
    {
        string result;
        var holds = s.Picture is not null || s.Svg is not null || s.Table is not null || s.Object is not null || s.Kind is OdfShapeKind.Group or OdfShapeKind.Media;
        if (places.TryGetValue(s, out var place) && !holds)
        {
            var empty = s.Element.Bool("presentation:placeholder") == true;
            var paint = s.Fill + s.Line + s.Effects;
            var properties = (place.IsNear(s.Box) ? "" : s.Box.Xml()) + (OdfShapes.PresetOf(s.Geometry) == "rect" ? "" : s.Geometry) + (paint == place.Paint || empty ? "" : paint);
            result = DeckXml.Place(xml.Names(s), place.Xml, properties, s.Body == place.Body || empty || s.Text is null ? "<a:bodyPr/>" : s.Body, "", empty ? $"<a:p><a:endParaRPr lang=\"{_language}\"/></a:p>" : TextOf(s, place));
        }
        else result = xml.Write(s);
        // a layer that is not shown
        if (s.Element["draw:layer"] is { } layer && _hiddenLayers.Contains(layer) && result.IndexOf(":cNvPr ", StringComparison.Ordinal) is > 0 and var at) result = result.Insert(at + 7, "hidden=\"1\" ");
        return Alternative(result);
    }

    // ───────────── equations ─────────────

    [GeneratedRegex("<a14:m>.*?</a14:m>", RegexOptions.Singleline)]
    private static partial Regex EquationIn();

    [GeneratedRegex("<m:r>(<m:rPr>.*?</m:rPr>)?", RegexOptions.Singleline)]
    private static partial Regex MathRun();

    /// <summary>A shape with an equation is written twice, as PowerPoint does it: for programs that know equations, and with plain letters.</summary>
    private static string Alternative(string shape)
    {
        if (!shape.Contains("<a14:m>", StringComparison.Ordinal)) return shape;
        var plain = EquationIn().Replace(shape, static m =>
        {
            var words = EquationStandIn.Text(new EquationObject { Xml = m.Value });
            return words.Length == 0 ? "" : $"<a:r><a:t>{XmlText.Content(words)}</a:t></a:r>";
        });
        return $"<mc:AlternateContent xmlns:mc=\"{Namespaces.Mc}\"><mc:Choice xmlns:a14=\"{Namespaces.UriOf("a14")}\" Requires=\"a14\">{shape}</mc:Choice><mc:Fallback>{plain}</mc:Fallback></mc:AlternateContent>";
    }

    /// <summary>a14:m for the equation in a frame; null when it holds none.</summary>
    /// <param name="alone">It stands on a line of its own.</param>
    private string? Equation(OdfDocument? inside, double height, double around, bool alone)
    {
        if ((inside?.ContentRoot.Name == "math:math" ? inside.ContentRoot : inside?.ContentRoot.Child("math:math")) is not { } math) return null;
        var omath = OdfMath.ToOffice(math, wordRuns: false);
        // the size of its letters stands nowhere but in the size of the frame
        var (_, above, below) = OdfMath.Measure(XmlParser.ParseFragment(omath));
        var size = height > 2 && above + below > 0.1 ? Math.Round(height / (above + below)) : around;
        if (size is < 4 or > 400) size = around;
        omath = MathRun().Replace(omath, m => $"<m:r>{m.Groups[1].Value}<a:rPr lang=\"{_language}\" sz=\"{(int)Math.Round(size * 100)}\"{(m.Groups[1].Value.Contains("m:val=\"p\"", StringComparison.Ordinal) || m.Groups[1].Value.Contains("<m:nor", StringComparison.Ordinal) ? "" : " i=\"1\"")}><a:latin typeface=\"Cambria Math\"/></a:rPr>");
        const string names = $"xmlns:m=\"{Namespaces.M}\"";
        return alone ? $"<a14:m><m:oMathPara {names}><m:oMathParaPr><m:jc m:val=\"centerGroup\"/></m:oMathParaPr>{omath}</m:oMathPara></a14:m>" : $"<a14:m>{omath.Insert("<m:oMath".Length, " " + names)}</a14:m>";
    }

    /// <summary>What stands in the line of a text.</summary>
    private string? InText(XElem e, double size)
    {
        if (e.Child("draw:object") is { } o && Equation(_document.OpenObject(o), OdfUnits.Points(e["svg:height"]) ?? 0, size, false) is { } math) return math;
        _losses.Add(e.Child("draw:object") is null ? LossKind.Shapes : LossKind.EmbeddedObjects);
        return null;
    }

    /// <summary>An equation on the slide becomes a text box with nothing but the equation.</summary>
    private string? EquationXml(OdfShape s, OdfShapeXml xml)
    {
        if (Equation(s.Object, s.Box.HeightPt, 18, true) is not { } math)
        {
            _losses.Add(LossKind.Equations);
            return null;
        }
        return $"<p:sp><p:nvSpPr>{xml.Names(s)}<p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr>{s.Box.Xml()}{s.Geometry}<a:noFill/></p:spPr><p:txBody><a:bodyPr wrap=\"none\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" anchor=\"ctr\"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p>{math}</a:p></p:txBody></p:sp>";
    }

    // ───────────── what frames hold ─────────────

    private string? GraphicOf(OdfShape s)
    {
        switch (s.Kind)
        {
            case OdfShapeKind.Table: return new DeckTable(_styles, _shapes.Paint, _text, _plain, Whole, _part).Write(s);
            case OdfShapeKind.Object when s.ObjectKind == "chart" && s.Object is { } chart:
            {
                OdfChart? read = null;
                try
                {
                    read = OdfChartReader.Read(chart, s.Box.WidthPt, s.Box.HeightPt);
                }
                catch (Exception e) when (e is InvalidDataException or FormatException or ArgumentException)
                {
                    // the picture beside it is shown
                }
                if (read is null)
                {
                    _losses.Add(LossKind.Charts);
                    return null;
                }
                var part = _package.FreePartName("ppt/charts/chart", ".xml");
                var xml = read.Xml;
                if (read.Workbook is { } book)
                {
                    var data = _package.FreePartName("ppt/embeddings/Microsoft_Excel_Sheet", ".xlsx");
                    _package.SetPart(data, book, ContentTypes.Workbook);
                    xml = xml.Replace("</c:chartSpace>", $"<c:externalData r:id=\"{_package.AddRel(part, "package", data)}\"><c:autoUpdate val=\"0\"/></c:externalData></c:chartSpace>", StringComparison.Ordinal);
                }
                _package.SetText(part, xml, ChartType);
                return $"<a:graphic><a:graphicData uri=\"{Namespaces.C}\"><c:chart xmlns:c=\"{Namespaces.C}\" r:id=\"{_package.AddRel(_part, "chart", part)}\"/></a:graphicData></a:graphic>";
            }
            case OdfShapeKind.Object:
                _losses.Add(LossKind.EmbeddedObjects);
                return null;
            default: return null;
        }
    }

    private readonly List<(int Shape, bool Video, XElem Plugin)> _films = [];

    private static string? MediaType(string extension) => extension switch
    {
        ".mp3" => "audio/mpeg", ".wav" => "audio/x-wav", ".m4a" or ".aac" => "audio/mp4", ".wma" => "audio/x-ms-wma", ".ogg" or ".oga" => "audio/ogg", ".flac" => "audio/flac", ".mid" or ".midi" => "audio/mid", ".mp4" or ".m4v" => "video/mp4", ".mov" => "video/quicktime",
        ".avi" => "video/avi", ".wmv" => "video/x-ms-wmv", ".mpg" or ".mpeg" => "video/mpeg", ".webm" => "video/webm", ".mkv" => "video/x-matroska", ".ogv" => "video/ogg", _ => null,
    };

    private string Stored(string inside, string extension, string type)
    {
        if (_media.TryGetValue(inside, out var part)) return part;
        part = _package.FreePartName("ppt/media/media", extension);
        _package.SetPart(part, _from.Read(inside), type);
        return _media[inside] = part;
    }

    /// <summary>A film or sound with its picture.</summary>
    private string? MediaXml(OdfShape s, OdfShapeXml xml)
    {
        var plugin = s.Element.Child("draw:plugin")!;
        var extension = Path.GetExtension((plugin["xlink:href"] ?? "").Split('?')[0]).ToLowerInvariant();
        if (MediaType(extension) is not { } type || _document.PartOf(plugin["xlink:href"]) is not { } inside)
        {
            // it stands beside the presentation, or is no film
            _losses.Add(LossKind.VideoAndSound);
            return s.Picture is null ? "" : null;
        }
        var part = Stored(inside, extension, type);
        var kind = type.StartsWith("video", StringComparison.Ordinal) ? "video" : "audio";
        string link = _package.AddRel(_part, kind, part), embed = _package.AddRel(_part, ContentTypes.MediaLink, part);
        _films.Add((s.Number, kind == "video", plugin));
        // without a picture of its own a dark area stands for it
        var shown = s.Picture is not null ? s : new OdfShape { Kind = OdfShapeKind.Picture, Element = s.Element, Look = s.Look, Box = s.Box, Name = s.Name, Number = s.Number, Id = s.Id, Picture = OdfPicture.From(OdfPng.Write(1, 1, [0, 64, 64, 64, 255])) };
        var names = xml.Names(shown);
        if (!names.Contains("</p:cNvPr>", StringComparison.Ordinal)) names = $"{names[..^2]}><a:hlinkClick xmlns:r=\"{Namespaces.R}\" r:id=\"\" action=\"ppaction://media\"/></p:cNvPr>";
        return $"<p:pic><p:nvPicPr>{names}<p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr><p:nvPr><a:{kind}File r:link=\"{link}\"/><p:extLst><p:ext uri=\"{{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}}\"><p14:media xmlns:p14=\"{Namespaces.UriOf("p14")}\" r:embed=\"{embed}\"/></p:ext></p:extLst></p:nvPr></p:nvPicPr>"
            + $"{xml.BlipFill(shown, "p")}<p:spPr>{s.Box.Xml()}{s.Geometry}{s.Line}{s.Effects}</p:spPr></p:pic>";
    }

    /// <summary>A sound for a transition or an effect; null when it is not in the file or not of the one kind PowerPoint plays there.</summary>
    private (string Id, string Name)? SoundLink(string href)
    {
        if (_document.PartOf(href) is { } inside && inside.EndsWith(".wav", StringComparison.OrdinalIgnoreCase)) return (_package.AddRel(_part, "audio", Stored(inside, ".wav", "audio/x-wav")), inside[(inside.LastIndexOf('/') + 1)..]);
        _losses.Add(LossKind.VideoAndSound);
        return null;
    }

    // ───────────── notes ─────────────

    [GeneratedRegex("(?<=<a:(?:rPr|endParaRPr)[^>]*) sz=\"\\d+\"")]
    private static partial Regex LetterSize();

    private void WriteNotes(XElem notes, string slide, int number)
    {
        var part = $"ppt/notesSlides/notesSlide{number}.xml";
        var shapes = ShapesOf(notes, OdfScope.Content, part);
        var body = shapes.Find(static s => s.Element["presentation:class"] == "notes" && s.Text is not null);
        var empty = body?.Text is null || body.Element.Bool("presentation:placeholder") == true || _document.Content.PlainText(body.Text).Trim().Length == 0;
        var others = shapes.Where(static s => s.Element["presentation:class"] is null).ToList();
        if (empty && others.Count == 0) return;
        if (!_package.Exists(NotesMaster))
        {
            _package.SetText(NotesMaster, NotesXml.Master(_language, NotesSize, (_width, _height)), ContentTypes.NotesMaster);
            var theme = $"ppt/theme/theme{_masters.Count + 1}.xml";
            _package.SetText(theme, NotesXml.Theme, ContentTypes.Theme);
            _package.AddRel(NotesMaster, "theme", theme);
        }
        var xml = new OdfShapeXml(OdfDialect.Slide, part, _pictures);
        Prepare(xml, null);
        xml.Number(others, 4);
        // the size of notes is that of the notes master, whatever the other program shows them in
        var text = empty ? $"<a:p><a:endParaRPr lang=\"{_language}\"/></a:p>" : LetterSize().Replace(_text.Write(body!.Text!, new OdfShapeText.Setting { Size = static _ => 12 }), "");
        var tree = $"<p:sp><p:nvSpPr>{DeckXml.Names(2, $"{_words.SlideImage} 1")}<p:cNvSpPr><a:spLocks noGrp=\"1\" noRot=\"1\" noChangeAspect=\"1\"/></p:cNvSpPr><p:nvPr><p:ph type=\"sldImg\"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>"
            + DeckXml.Place(DeckXml.Names(3, $"{_words.Notes} 2"), "<p:ph type=\"body\" idx=\"1\"/>", "", "<a:bodyPr/>", "", text) + xml.Write(others);
        _package.SetText(part, DeckXml.Page("p:notes", "", "", "", tree, DeckXml.Inherit), ContentTypes.Notes);
        _package.AddRel(part, "notesMaster", NotesMaster);
        _package.AddRel(part, "slide", slide);
        _package.AddRel(slide, "notesSlide", part);
    }
}
