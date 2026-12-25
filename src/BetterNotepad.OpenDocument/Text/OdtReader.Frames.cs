using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using static BetterNotepad.OpenDocument.Common.OdfUnits;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtReader
{
    private const string GraphicGroup = "style:graphic-properties";
    private int _drawings;

    /// <summary>A frame or drawing in the text: pictures, text boxes, equations; it stands in the line or floats where its style says.</summary>
    private void Frame(Story story, XElem e, Look look)
    {
        if (e.Name == "draw:a")
        {
            foreach (var inside in e.Children) Frame(story, inside, look);
            return;
        }
        if (e.Name == "draw:control")
        {
            Control(story, e, look);
            return;
        }
        if (e.Name != "draw:frame")
        {
            Drawn(story, e, look);
            return;
        }
        if (e.Child("draw:object") is { } o && _document.OpenObject(o) is { } inner)
        {
            if ((inner.ContentRoot.Name == "math:math" ? inner.ContentRoot : inner.ContentRoot.Child("math:math")) is { } math)
            {
                // on a line of its own it is what Word calls a display equation
                var equation = OdfMath.ToOffice(math);
                if (!story.IsAlone(e)) story.BesideRuns(equation);
                else story.BesideRuns($"<m:oMathPara><m:oMathParaPr><m:jc m:val=\"{story.Alignment switch { "right" => "right", "center" => "center", _ => "left" }}\"/></m:oMathParaPr>{equation}</m:oMathPara>");
                return;
            }
            if (Chart(story, e, inner, look)) return;
        }
        if (e.Child("draw:text-box") is { } box)
        {
            TextBox(story, e, box, look);
            return;
        }
        var (shown, svg) = OdfPictures.Choose(_document, e);
        if (e.Child("draw:object") is not null || e.Child("draw:object-ole") is not null) _losses.Add(LossKind.EmbeddedObjects);
        if (shown is null && svg is null)
        {
            if (e.Children.Any(c => c.Name is "draw:image")) _losses.Add(LossKind.Pictures);
            return;
        }
        var style = _styles.Find("graphic", e["draw:style-name"], story.Scope);
        var (width, height) = Size(e, (shown ?? svg)!.Size, story);
        var at = BoxOf(e, width, height);
        var id = shown is null ? null : _pictures.Link(story.Part, shown);
        var vector = svg is null ? "" : $"<a:extLst><a:ext uri=\"{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}\"><asvg:svgBlip r:embed=\"{_pictures.Link(story.Part, svg)}\"/></a:ext></a:extLst>";
        var number = ++_drawings;
        var name = e["draw:name"] ?? $"{(_options.Polish ? "Obraz" : "Picture")} {number}";
        var graphic = $"<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic><pic:nvPicPr><pic:cNvPr id=\"{number}\" name=\"{A(name)}\"/><pic:cNvPicPr/></pic:nvPicPr>"
            + $"<pic:blipFill><a:blip{(id is null ? "" : $" r:embed=\"{id}\"")}>{PictureLook(style)}{vector}</a:blip>{Crop(style, (shown ?? svg)!.Size)}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>"
            + $"<pic:spPr><a:xfrm{Turn(at)}{Mirror(style)}><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{width}\" cy=\"{height}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{Outline(style)}</pic:spPr></pic:pic></a:graphicData></a:graphic>";
        Place(story, e, style, at, number, name, graphic, look);
    }

    /// <summary>Where a frame lies: its corner before it is turned, its size, the turn.</summary>
    private static OdfBox BoxOf(XElem e, long width, long height) => OdfMatrix.Parse(e["draw:transform"]).Box(Points(e["svg:x"]) ?? 0, Points(e["svg:y"]) ?? 0, width / 12700.0, height / 12700.0) with { Width = width, Height = height };

    private static string Turn(OdfBox at) => (long)Math.Round((at.Rotation % 360 + 360) % 360 * 60000) % 21600000 is > 0 and var rot ? $" rot=\"{rot}\"" : "";

    private static string Mirror(OdfStyle? style) => style?.Element.Child(GraphicGroup)?["style:mirror"] is { } m && m != "none"
        ? (m.Contains("horizontal", StringComparison.Ordinal) ? " flipH=\"1\"" : "") + (m.Contains("vertical", StringComparison.Ordinal) ? " flipV=\"1\"" : "") : "";

    /// <summary>Brightness, contrast, gray and see-through, which belong to the picture in Word.</summary>
    private string PictureLook(OdfStyle? style)
    {
        string? P(string name) => _styles.Get(style, GraphicGroup, name);
        var sb = new StringBuilder();
        if (Percent(P("draw:image-opacity")) is { } opacity && opacity < 0.999) sb.Append(CultureInfo.InvariantCulture, $"<a:alphaModFix amt=\"{(int)Math.Round(opacity * 100000)}\"/>");
        switch (P("draw:color-mode"))
        {
            case "greyscale": sb.Append("<a:grayscl/>"); break;
            case "mono": sb.Append("<a:biLevel thresh=\"50000\"/>"); break;
            case "watermark": sb.Append("<a:lum bright=\"70000\" contrast=\"-70000\"/>"); break;
        }
        double bright = Percent(P("draw:luminance")) ?? 0, contrast = Percent(P("draw:contrast")) ?? 0;
        if ((bright != 0 || contrast != 0) && P("draw:color-mode") != "watermark") sb.Append(CultureInfo.InvariantCulture, $"<a:lum{(bright != 0 ? $" bright=\"{(int)Math.Round(bright * 100000)}\"" : "")}{(contrast != 0 ? $" contrast=\"{(int)Math.Round(contrast * 100000)}\"" : "")}/>");
        return sb.ToString();
    }

    /// <summary>fo:clip="rect(top, right, bottom, left)": what is cut off, in lengths of the picture in its own size.</summary>
    private string Crop(OdfStyle? style, (double Width, double Height) size)
    {
        var clip = _styles.Get(style, GraphicGroup, "fo:clip");
        if (clip is null || !clip.StartsWith("rect(", StringComparison.Ordinal) || size.Width <= 0 || size.Height <= 0) return "";
        var sides = clip[5..].TrimEnd(')').Split([',', ' '], StringSplitOptions.RemoveEmptyEntries).Select(s => Points(s) ?? 0).ToArray();
        if (sides.Length != 4 || sides.All(s => Math.Abs(s) < 0.01)) return "";
        int Part(double cut, double of) => (int)Math.Round(cut / of * 100000);
        return $"<a:srcRect l=\"{Part(sides[3], size.Width)}\" t=\"{Part(sides[0], size.Height)}\" r=\"{Part(sides[1], size.Width)}\" b=\"{Part(sides[2], size.Height)}\"/>";
    }

    /// <summary>A border around a frame, when it is the same on all sides.</summary>
    private string Outline(OdfStyle? style)
    {
        if (OdtProps.Border("x", _styles.GetSide(style, GraphicGroup, "fo:border", "top"), null, 0) is null || _styles.GetSide(style, GraphicGroup, "fo:border", "top") is not { } border) return "";
        var parts = border.Split(' ');
        var width = parts.Select(Points).FirstOrDefault(p => p is not null) ?? 0.75;
        var color = parts.Select(Hex).FirstOrDefault(h => h is not null) ?? "000000";
        var dash = parts.Contains("dashed") ? "<a:prstDash val=\"dash\"/>" : parts.Contains("dotted") ? "<a:prstDash val=\"sysDot\"/>" : "";
        return $"<a:ln w=\"{(long)Math.Round(width * 12700)}\"{(parts.Contains("double") ? " cmpd=\"dbl\"" : "")}><a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill>{dash}</a:ln>";
    }

    /// <summary>Width and height in EMU: as given, in parts of the text, or the picture's own.</summary>
    private (long Width, long Height) Size(XElem e, (double Width, double Height) own, Story story)
    {
        var width = Emu(e["svg:width"]) ?? Emu(e.Child("draw:text-box")?["fo:min-width"]);
        var height = Emu(e["svg:height"]) ?? Emu(e.Child("draw:text-box")?["fo:min-height"]);
        if (Percent(e["style:rel-width"]) is { } part && part > 0 && width is null) width = (long)(story.Room() * 635 * part);
        double ratio = own is { Width: > 0, Height: > 0 } ? own.Height / own.Width : 1;
        if (width is null && height is null) (width, height) = own.Width > 0 ? ((long)(own.Width * 12700), (long)(own.Height * 12700)) : (1800000, 1800000);
        width ??= (long)(height!.Value / ratio);
        height ??= (long)(width.Value * ratio);
        return (Math.Clamp(width.Value, 1, 20_000_000), Math.Clamp(height.Value, 1, 20_000_000));
    }

    /// <summary>Puts a drawing into the text: in the line, or floating with the distances, the wrapping and the anchor of its style.</summary>
    private void Place(Story story, XElem e, OdfStyle? style, OdfBox at, int number, string name, string graphic, Look look)
    {
        var (width, height) = (Math.Max(1, at.Width), Math.Max(1, at.Height));
        string? P(string attribute) => _styles.Get(style, GraphicGroup, attribute);
        // Word leaves its usual distance out of the file
        long Gap(string side) => Math.Max(0, Emu(_styles.GetSide(style, GraphicGroup, "fo:margin", side)) ?? (_fromWord && side is "left" or "right" ? 114300 : 0));
        // how much a turned drawing sticks out of its box, and what a line around it takes
        double rad = at.Rotation * Math.PI / 180, sin = Math.Abs(Math.Sin(rad)), cos = Math.Abs(Math.Cos(rad));
        long outAcross = (long)Math.Max(0, (width * cos + height * sin - width) / 2), outDown = (long)Math.Max(0, (width * sin + height * cos - height) / 2);
        var line = Outline(style).Length > 0 ? 19050 : 0;
        var extent = $"<wp:effectExtent l=\"{outAcross + line}\" t=\"{outDown + line}\" r=\"{outAcross + line}\" b=\"{outDown + line}\"/>";
        var title = e.Child("svg:title")?.Text;
        var text = e.Child("svg:desc")?.Text;
        var about = $"<wp:docPr id=\"{number}\" name=\"{A(name)}\"{(string.IsNullOrEmpty(text) ? "" : $" descr=\"{A(text)}\"")}{(string.IsNullOrEmpty(title) ? "" : $" title=\"{A(title)}\"")}/>";
        var anchor = e["text:anchor-type"] ?? P("text:anchor-type") ?? "paragraph";
        if (anchor == "as-char" || story.Place == StoryPlace.TextBox)
        {
            story.InRun($"<w:drawing><wp:inline distT=\"{Gap("top")}\" distB=\"{Gap("bottom")}\" distL=\"{(_fromWord ? 0 : Gap("left"))}\" distR=\"{(_fromWord ? 0 : Gap("right"))}\"><wp:extent cx=\"{width}\" cy=\"{height}\"/>{extent}{about}<wp:cNvGraphicFramePr/>{graphic}</wp:inline></w:drawing>", look);
            return;
        }
        var wrap = P("style:wrap") ?? "none";
        var contour = P("style:wrap-contour") == "true";
        var through = wrap == "run-through";
        var behind = through && P("style:run-through") == "background";
        var side = wrap switch { "left" => "left", "right" => "right", "biggest" => "largest", _ => "bothSides" };
        var wrapping = wrap switch
        {
            "run-through" => "<wp:wrapNone/>", "none" => "<wp:wrapTopAndBottom/>",
            _ when contour => $"<wp:wrapTight wrapText=\"{side}\"><wp:wrapPolygon edited=\"0\"><wp:start x=\"0\" y=\"0\"/><wp:lineTo x=\"0\" y=\"21600\"/><wp:lineTo x=\"21600\" y=\"21600\"/><wp:lineTo x=\"21600\" y=\"0\"/><wp:lineTo x=\"0\" y=\"0\"/></wp:wrapPolygon></wp:wrapTight>",
            _ => $"<wp:wrapSquare wrapText=\"{side}\"/>",
        };
        var page = anchor == "page";
        var (horizontal, vertical) = (P("style:horizontal-pos"), P("style:vertical-pos"));
        string FromAcross(string? rel) => rel switch { "page" or "page-start-margin" or "page-end-margin" => rel == "page" ? "page" : rel == "page-start-margin" ? "leftMargin" : "rightMargin", "page-content" => "margin", "char" => "character", _ => page ? "page" : "column" };
        string FromDown(string? rel) => rel switch { "page" => "page", "page-content" => "margin", "line" or "baseline" or "text" => "line", _ => page ? "page" : "paragraph" };
        var (x, y) = (at.X, at.Y);
        var acrossFrom = FromAcross(P("style:horizontal-rel"));
        var downFrom = FromDown(P("style:vertical-rel"));
        var across = horizontal switch { "left" => "<wp:align>left</wp:align>", "center" => "<wp:align>center</wp:align>", "right" => "<wp:align>right</wp:align>", "inside" => "<wp:align>inside</wp:align>", "outside" => "<wp:align>outside</wp:align>", _ => $"<wp:posOffset>{x}</wp:posOffset>" };
        var down = vertical switch
        {
            // the top of a paragraph is its beginning: an offset, so that Word does not take it for the page
            "top" when downFrom is "page" or "margin" => "<wp:align>top</wp:align>", "top" => "<wp:posOffset>0</wp:posOffset>",
            "middle" when downFrom is "page" or "margin" => "<wp:align>center</wp:align>", "bottom" when downFrom is "page" or "margin" => "<wp:align>bottom</wp:align>", _ => $"<wp:posOffset>{y}</wp:posOffset>",
        };
        var order = Math.Clamp((e.Int("draw:z-index") ?? number) & 0x1FFFFFFF, 0, 0x1FFFFFFF);
        story.InRun($"<w:drawing><wp:anchor distT=\"{Gap("top")}\" distB=\"{Gap("bottom")}\" distL=\"{Gap("left")}\" distR=\"{Gap("right")}\" simplePos=\"0\" relativeHeight=\"{order}\" behindDoc=\"{(behind ? 1 : 0)}\" locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\">"
            + $"<wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"{acrossFrom}\">{across}</wp:positionH><wp:positionV relativeFrom=\"{downFrom}\">{down}</wp:positionV><wp:extent cx=\"{width}\" cy=\"{height}\"/>{extent}"
            + $"{wrapping}{about}<wp:cNvGraphicFramePr/>{graphic}</wp:anchor></w:drawing>", look);
    }

    private OdfShapes? _shapes;

    /// <summary>A drawing: a shape with or without text, a line, a group, letters bent along a shape.</summary>
    private void Drawn(Story story, XElem e, Look look)
    {
        if (story.Depth > 6) throw new InvalidDataException("The document is nested too deep.");
        _shapes ??= new OdfShapes(_document, _styles, _pictures, _losses);
        if (_shapes.Read(e, story.Scope, story.Part) is not { } shape || shape.Kind is OdfShapeKind.Control or OdfShapeKind.Thumbnail) return;
        var at = shape.Box;
        var xml = new OdfShapeXml(OdfDialect.Word, story.Part, _pictures) { Text = s => ShapeText(story, s), Graphic = s => s.Object is { } o ? ChartGraphic(story.Part, o, s.Box.WidthPt, s.Box.HeightPt) : null };
        var number = _drawings + 1;
        _drawings = xml.Number([shape], number) - 1;
        // in the text the anchor says where it is; members of a group keep their places in it
        if (shape.Kind != OdfShapeKind.Group) shape.Box = at with { X = 0, Y = 0 };
        var graphic = xml.WordGraphic(shape);
        if (graphic.Length == 0) return;
        if (shape.Kind == OdfShapeKind.Group && graphic.IndexOf("<a:off ", StringComparison.Ordinal) is > 0 and var off) graphic = string.Concat(graphic.AsSpan(0, off), "<a:off x=\"0\" y=\"0\"/>", graphic.AsSpan(graphic.IndexOf("/>", off, StringComparison.Ordinal) + 2));
        var name = shape.Name.Length > 0 ? shape.Name : $"{(_options.Polish ? "Kształt" : "Shape")} {number}";
        Place(story, e, _styles.Find("graphic", e["draw:style-name"], story.Scope), at, number, name, graphic, look);
    }

    private string? ShapeText(Story story, OdfShape s)
    {
        if (s.Text is not { } text) return s.Kind == OdfShapeKind.TextBox ? "<w:p/>" : null;
        var inside = new Story(this, story.Part, s.Scope, StoryPlace.TextBox, story.Depth + 1);
        // bent letters have the fill of the shape
        if (s.LetterLook.IndexOf("<a:srgbClr val=\"", s.LetterLook.IndexOf("</a:ln>", StringComparison.Ordinal) is >= 0 and var ln ? ln : 0, StringComparison.Ordinal) is > 0 and var color)
        {
            inside.Letter = WordProps.Run();
            var hex = s.LetterLook.Substring(color + 16, 6);
            // letters one can see through (watermarks) as the color they have on white paper
            if (s.LetterLook.IndexOf("<a:alpha val=\"", color, StringComparison.Ordinal) is > 0 and var alpha && alpha < s.LetterLook.IndexOf("</a:srgbClr>", color, StringComparison.Ordinal)
                && int.TryParse(s.LetterLook.AsSpan(alpha + 14, s.LetterLook.IndexOf('"', alpha + 14) - alpha - 14), out var see) && Rgba.Parse(hex) is { } c)
            {
                byte On(byte part) => (byte)Math.Round(255 - (255 - part) * Math.Clamp(see / 100000.0, 0, 1));
                hex = $"{On(c.R):X2}{On(c.G):X2}{On(c.B):X2}";
            }
            inside.Letter.Val("color", hex);
        }
        inside.Blocks(text);
        inside.Finish();
        return inside.Xml;
    }

    private int _charts;

    private bool Chart(Story story, XElem e, OdfDocument inner, Look look)
    {
        if (inner.Body is not { Name: "office:chart" }) return false;
        var (width, height) = Size(e, (0, 0), story);
        if (ChartGraphic(story.Part, inner, width / 12700.0, height / 12700.0) is not { } graphic) return false;
        var number = ++_drawings;
        Place(story, e, _styles.Find("graphic", e["draw:style-name"], story.Scope), BoxOf(e, width, height), number, e["draw:name"] ?? $"{(_options.Polish ? "Wykres" : "Chart")} {number}", graphic, look);
        return true;
    }

    /// <summary>The parts of a chart, its numbers as a workbook beside it, and the element that shows it.</summary>
    private string? ChartGraphic(string part, OdfDocument inner, double width, double height)
    {
        if (OdfChartReader.Read(inner, width, height) is not { } chart) return null;
        var name = $"word/charts/chart{++_charts}.xml";
        var xml = chart.Xml;
        if (chart.Workbook is { } book)
        {
            var file = $"word/embeddings/Microsoft_Excel_Worksheet{_charts}.xlsx";
            _package.SetPart(file, book, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
            var id = _package.AddRel(name, "package", file);
            var end = xml.LastIndexOf("</c:chartSpace>", StringComparison.Ordinal);
            if (end > 0 && !xml.Contains("<c:externalData", StringComparison.Ordinal)) xml = xml.Insert(end, $"<c:externalData xmlns:r=\"{Namespaces.R}\" r:id=\"{id}\"><c:autoUpdate val=\"0\"/></c:externalData>");
        }
        _package.SetText(name, xml, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
        return $"<a:graphic><a:graphicData uri=\"{Namespaces.C}\"><c:chart xmlns:c=\"{Namespaces.C}\" r:id=\"{_package.AddRel(part, "chart", name)}\"/></a:graphicData></a:graphic>";
    }

    private void TextBox(Story story, XElem e, XElem box, Look look)
    {
        var style = _styles.Find("graphic", e["draw:style-name"], story.Scope);
        if (story.Depth > 6) throw new InvalidDataException("The document is nested too deep.");
        var inside = new Story(this, story.Part, story.Scope, StoryPlace.TextBox, story.Depth + 1);
        inside.Blocks(box);
        inside.Finish();
        var (width, height) = Size(e, (0, 0), story);
        var at = BoxOf(e, width, height);
        var number = ++_drawings;
        var name = e["draw:name"] ?? $"{(_options.Polish ? "Pole tekstowe" : "Text Box")} {number}";
        string? P(string attribute) => _styles.Get(style, GraphicGroup, attribute);
        long Room(string side) => Emu(_styles.GetSide(style, GraphicGroup, "fo:padding", side)) ?? 0;
        var grows = box["fo:min-height"] is not null || P("draw:auto-grow-height") == "true";
        // both say the same in files of LibreOffice; Word only means the first
        var fill = (P("fo:background-color") is { } ground ? Hex(ground) : P("draw:fill") == "solid" ? Hex(P("draw:fill-color")) : null) is { } color ? $"<a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill>" : "<a:noFill/>";
        var line = Outline(style) is { Length: > 0 } l ? l : "<a:ln><a:noFill/></a:ln>";
        var anchor = P("draw:textarea-vertical-align") switch { "middle" => "ctr", "bottom" => "b", _ => "t" };
        var graphic = "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp><wps:cNvSpPr txBox=\"1\"/>"
            + $"<wps:spPr><a:xfrm{Turn(at)}><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{width}\" cy=\"{height}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>{fill}{line}</wps:spPr><wps:txbx><w:txbxContent>{inside.Xml}</w:txbxContent></wps:txbx>"
            + $"<wps:bodyPr wrap=\"square\" lIns=\"{Room("left")}\" tIns=\"{Room("top")}\" rIns=\"{Room("right")}\" bIns=\"{Room("bottom")}\" anchor=\"{anchor}\">{(grows ? "<a:spAutoFit/>" : "<a:noAutofit/>")}</wps:bodyPr></wps:wsp></a:graphicData></a:graphic>";
        Place(story, e, style, at, number, name, graphic, look);
    }

    /// <summary>A field of a form: what it shows stays, the field itself does not.</summary>
    private void Control(Story story, XElem e, Look look)
    {
        if (e["draw:control"] is not { } id || !_formControls.TryGetValue(id, out var c)) return;
        _losses.Add(LossKind.FormControls);
        var shown = c.Local switch
        {
            "checkbox" => (c["form:current-state"] ?? c["form:state"]) == "checked" ? "☒ " + c["form:label"] : "☐ " + c["form:label"],
            "radio" => (c.Bool("form:current-selected") ?? c.Bool("form:selected") ?? false ? "◉ " : "○ ") + c["form:label"],
            "button" or "fixed-text" or "frame" => c["form:label"], "hidden" or "image" or "image-frame" => null, _ => c["form:current-value"] ?? c["form:value"],
        };
        if (!string.IsNullOrWhiteSpace(shown)) story.InRun($"<w:t xml:space=\"preserve\">{XmlText.Content(shown.Trim())}</w:t>", look);
    }
}
