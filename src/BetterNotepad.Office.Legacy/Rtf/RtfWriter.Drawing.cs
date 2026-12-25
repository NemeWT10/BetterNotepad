using System.Buffers.Binary;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Rtf;
using BetterNotepad.Office.Xml;
using ShapeLook = BetterNotepad.Office.Drawing.ShapeLook;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>Pictures and shapes. RTF describes shapes by the names of the properties old Word files have (see <see cref="RtfShape"/>).</summary>
internal sealed partial class RtfWriter
{
    private const double EmuPerTwip = 635;

    private static int Twips(double emu) => (int)Math.Clamp(Math.Round(emu / EmuPerTwip), int.MinValue / 2, int.MaxValue / 2);

    private static int Bgr(Rgba c) => c.R | c.G << 8 | c.B << 16;

    private void Drawing(Flow f, XElem e)
    {
        if (e.Name == "w:drawing")
        {
            if (e.Children.FirstOrDefault(static c => c.Name is "wp:inline" or "wp:anchor") is { } frame) Frame(f, frame);
            return;
        }
        if (e.Name == "w:object") Lose(LossKind.EmbeddedObjects);
        if (!VmlShape(f, e)) VmlPicture(f.Part, e);
    }

    /// <summary>DrawingML in the text or floating over it.</summary>
    private void Frame(Flow f, XElem frame)
    {
        if (frame.Path("a:graphic", "a:graphicData") is not { Children: [var content, ..] }) return;
        var inline = frame.Name == "wp:inline";
        double width = frame.Child("wp:extent")?.Double("cx") ?? 0, height = frame.Child("wp:extent")?.Double("cy") ?? 0;
        var name = frame.Child("wp:docPr")?["name"];
        var description = frame.Child("wp:docPr")?["descr"];
        byte[]? painted = null;
        switch (content.Name)
        {
            case "pic:pic" when inline: Picture(f.Part, content, width, height, name, description); return;
            case "c:chart" or "cx:chart" or "dgm:relIds":
                painted = ForeignPictures.Paint?.Invoke(_package, f.Part, frame, width / Units.EmuPerPoint, height / Units.EmuPerPoint);
                Lose(painted is not null ? LossKind.DrawnAsPictures : content.Name switch { "c:chart" => LossKind.Charts, "cx:chart" => LossKind.NewCharts, _ => LossKind.SmartArt });
                if (painted is null) return;
                if (!inline) break;
                _sb.Append("{\\*\\shppict");
                Pict(painted, Twips(width), Twips(height), null);
                _sb.Append('}');
                return;
            case "wpc:wpc" or "wpg:wgp" or "wps:wsp" or "pic:pic": break;
            default: Lose(LossKind.Shapes); return;
        }
        var shape = new StringBuilder();
        (shape, _sb) = (_sb, shape);
        var angle = Angle(content);
        double x = 0, y = 0;
        var place = inline ? "" : Placed(frame, out x, out y);
        var (left, top, w, h) = Stored(Twips(x), Twips(y), Twips(width), Twips(height), angle);
        _sb.Append(content.Name is "wpc:wpc" or "wpg:wgp" ? "{\\shpgrp{\\*\\shpinst" : "{\\shp{\\*\\shpinst");
        W("shpleft", left).Append("\\shptop").Append(top).Append("\\shpright").Append(left + w).Append("\\shpbottom").Append(top + h).Append("\\shpfhdr").Append(f.Kind == RtfStoryKind.Head ? 1 : 0);
        _sb.Append(place);
        W("shplid", _shapes++);
        Property("fPseudoInline", inline ? 1 : 0);
        if (inline) Property("posrelh", 3);
        if (description is { Length: > 0 }) Property("wzDescription", description);
        if (name is { Length: > 0 }) Property("wzName", name);
        if (painted is null) Shape(f, content, null);
        else
        {
            Property("shapeType", 75);
            Property("fLine", 0);
            Blip("pib", painted);
        }
        _sb.Append("}}");
        shape.Append(_sb);
        _sb = shape;
    }

    private List<long>? _heights;

    /// <summary>Which drawing covers which: their order in the whole document, as the numbers themselves say nothing.</summary>
    private int Height(long height)
    {
        if (_heights is null)
        {
            var all = new SortedSet<long>();
            foreach (var part in _package.PartNames.Where(static p => p.StartsWith("word/", StringComparison.OrdinalIgnoreCase) && p.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)))
                foreach (System.Text.RegularExpressions.Match m in StackingNumber().Matches(_package.ReadText(part))) all.Add(long.Parse(m.Groups[1].ValueSpan, CultureInfo.InvariantCulture));
            _heights = [.. all];
        }
        return Math.Max(0, _heights.BinarySearch(height));
    }

    [System.Text.RegularExpressions.GeneratedRegex("relativeHeight=\"([0-9]{1,18})\"")]
    private static partial System.Text.RegularExpressions.Regex StackingNumber();

    /// <summary>Words and properties for the place of a floating object and the text around it.</summary>
    private string Placed(XElem a, out double x, out double y)
    {
        var sb = new StringBuilder();
        void Say(string name, long value) => sb.Append("{\\sp{\\sn ").Append(name).Append("}{\\sv ").Append(value.ToString(CultureInfo.InvariantCulture)).Append("}}");
        XElem? h = a.Child("wp:positionH"), v = a.Child("wp:positionV");
        x = double.TryParse(h?.Child("wp:posOffset")?.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out var left) ? left : 0;
        y = double.TryParse(v?.Child("wp:posOffset")?.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out var top) ? top : 0;
        var fromX = h?["relativeFrom"] switch { "page" => 1, "column" => 2, "character" => 3, _ => 0 };
        var fromY = v?["relativeFrom"] switch { "page" => 1, "paragraph" => 2, "line" => 3, _ => 0 };
        sb.Append(fromX switch { 1 => "\\shpbxpage", 0 => "\\shpbxmargin", _ => "\\shpbxcolumn" }).Append("\\shpbxignore").Append(fromY switch { 1 => "\\shpbypage", 0 => "\\shpbymargin", _ => "\\shpbypara" }).Append("\\shpbyignore");
        var wrap = a.Children.FirstOrDefault(static c => c.Name.StartsWith("wp:wrap", StringComparison.Ordinal));
        var behind = a.Bool("behindDoc") == true;
        sb.Append("\\shpwr").Append(wrap?.Name switch { "wp:wrapTopAndBottom" => 1, "wp:wrapSquare" => 2, "wp:wrapTight" => 4, "wp:wrapThrough" => 5, _ => 3 })
            .Append("\\shpwrk").Append(wrap?["wrapText"] switch { "left" => 1, "right" => 2, "largest" => 3, _ => 0 })
            .Append("\\shpfblwtxt").Append(behind ? 1 : 0).Append("\\shpz").Append(Height(a.Long("relativeHeight") ?? 0));
        if (a.Bool("locked") == true) sb.Append("\\shplockanchor");
        Say("posrelh", fromX);
        Say("posrelv", fromY);
        if (h?.Child("wp:align")?.Text.Trim() is { } alignX) Say("posh", alignX switch { "center" => 2, "right" => 3, "inside" => 4, "outside" => 5, _ => 1 });
        if (v?.Child("wp:align")?.Text.Trim() is { } alignY) Say("posv", alignY switch { "center" => 2, "bottom" => 3, "inside" => 4, "outside" => 5, _ => 1 });
        foreach (var (name, side, usual) in new[] { ("dxWrapDistLeft", "distL", 114300), ("dyWrapDistTop", "distT", 0), ("dxWrapDistRight", "distR", 114300), ("dyWrapDistBottom", "distB", 0) })
            if (a.Int(side) is { } d && d != usual) Say(name, d);
        if (wrap?.Child("wp:wrapPolygon") is { } polygon)
        {
            var points = polygon.Children.Select(static p => $"({p.Int("x") ?? 0},{p.Int("y") ?? 0})").ToList();
            if (points.Count > 2) sb.Append("{\\sp{\\sn pWrapPolygonVertices}{\\sv 8;").Append(points.Count).Append(';').Append(string.Join(';', points)).Append("}}");
        }
        Say("fBehindDocument", behind ? 1 : 0);
        Say("fAllowOverlap", a.Bool("allowOverlap") == false ? 0 : 1);
        Say("fLayoutInCell", a.Bool("layoutInCell") == false ? 0 : 1);
        return sb.ToString();
    }

    private void Property(string name, long value) => _sb.Append("{\\sp{\\sn ").Append(name).Append("}{\\sv ").Append(value.ToString(CultureInfo.InvariantCulture)).Append("}}");

    private void Property(string name, string value)
    {
        _sb.Append("{\\sp{\\sn ").Append(name).Append("}{\\sv ");
        RtfText.Append(_sb, value);
        _sb.Append("}}");
    }

    private void Blip(string name, byte[] picture)
    {
        _sb.Append("{\\sp{\\sn ").Append(name).Append("}{\\sv ");
        Pict(picture, 1440, 1440, null);
        _sb.Append("}}");
    }

    private static XElem? Transform(XElem shape) => (shape.Child("wps:spPr") ?? shape.Child("pic:spPr") ?? shape.Child("wpg:grpSpPr"))?.Child("a:xfrm");

    private static double Angle(XElem shape) => (((Transform(shape)?.Double("rot") ?? 0) / 60000 % 360) + 360) % 360;

    /// <summary>The frame of an object turned to its side is kept as it looks.</summary>
    private static (int X, int Y, int W, int H) Stored(int x, int y, int w, int h, double angle) => angle is (>= 45 and < 135) or (>= 225 and < 315) ? (x + (w - h) / 2, y + (h - w) / 2, h, w) : (x, y, w, h);

    /// <summary>The properties of a shape, a picture or a group behind its place.</summary>
    /// <param name="inGroup">Null for one that stands alone.</param>
    private void Shape(Flow f, XElem e, Fill? groupFill, bool inGroup = false)
    {
        var xfrm = Transform(e);
        bool flipH = xfrm?.Bool("flipH") == true, flipV = xfrm?.Bool("flipV") == true;
        var angle = Angle(e);
        if (angle != 0) Property("rotation", (long)Math.Round((flipH != flipV ? 360 - angle : angle) * 65536));
        if (flipH) Property(inGroup ? "fRelFlipH" : "fFlipH", 1);
        if (flipV) Property(inGroup ? "fRelFlipV" : "fFlipV", 1);
        switch (e.Name)
        {
            case "wpg:wgp" or "wpg:grpSp" or "wpc:wpc": Group(f, e, xfrm, groupFill); break;
            case "pic:pic":
                Property("shapeType", 75);
                Crop(e.Child("pic:blipFill"));
                var line = ShapeLook.Resolve(e.Child("pic:spPr"), null, _doc.Theme).Line;
                Line(line);
                if (Blip(f.Part, e.Child("pic:blipFill")) is { } picture)
                    Blip("pib", picture.Bytes);
                break;
            default: One(f, e, groupFill); break;
        }
    }

    private void Group(Flow f, XElem e, XElem? xfrm, Fill? groupFill)
    {
        var properties = e.Child("wpg:grpSpPr");
        var inside = ShapeLook.FillOf(properties, _doc.Theme, null, groupFill) ?? groupFill;
        double x = xfrm?.Child("a:chOff")?.Double("x") ?? 0, y = xfrm?.Child("a:chOff")?.Double("y") ?? 0, w = xfrm?.Child("a:chExt")?.Double("cx") ?? xfrm?.Child("a:ext")?.Double("cx") ?? 0, h = xfrm?.Child("a:chExt")?.Double("cy") ?? xfrm?.Child("a:ext")?.Double("cy") ?? 0;
        // the coordinates inside are of any unit; only those too large for the format are made smaller
        var unit = Math.Max(Math.Abs(x) + w, Math.Abs(y) + h) > 1e6 ? EmuPerTwip : 1;
        int Inner(double v) => Twips(v * EmuPerTwip / unit);
        Property("groupLeft", Inner(x));
        Property("groupTop", Inner(y));
        Property("groupRight", Inner(x + w));
        Property("groupBottom", Inner(y + h));
        foreach (var c in e.Children)
        {
            var child = c.Name == "mc:AlternateContent" ? c.Child("mc:Choice")?.Children.FirstOrDefault() : c;
            if (child?.Name is not ("wps:wsp" or "pic:pic" or "wpg:grpSp" or "wps:cxnSp") || Transform(child) is not { } t) continue;
            var (left, top, width, height) = Stored(Inner(t.Child("a:off")?.Double("x") ?? 0), Inner(t.Child("a:off")?.Double("y") ?? 0), Inner(t.Child("a:ext")?.Double("cx") ?? 0), Inner(t.Child("a:ext")?.Double("cy") ?? 0), Angle(child));
            _sb.Append(child.Name == "wpg:grpSp" ? "{\\shpgrp{\\*\\shpinst" : "{\\shp{\\*\\shpinst");
            W("shplid", _shapes++);
            Property("relLeft", left);
            Property("relTop", top);
            Property("relRight", left + width);
            Property("relBottom", top + height);
            Shape(f, child, inside, inGroup: true);
            _sb.Append("}}");
        }
    }

    private static readonly Dictionary<string, int> Types = Enumerable.Range(1, 188).Select(static n => (Name: ShapeXml.Preset(n), n)).Where(static x => x.Name != "rect" || x.n == 1).GroupBy(static x => x.Name).ToDictionary(static g => g.Key, static g => g.First().n);

    /// <summary>Shapes that were drawn the same in the old format. The others are written by their points: a heart or a star of then has another form.</summary>
    private static readonly HashSet<string> Plain = new(StringComparer.Ordinal)
    {
        "rect", "ellipse", "diamond", "triangle", "rtTriangle", "line", "straightConnector1", "flowChartProcess", "flowChartDecision", "flowChartInputOutput", "flowChartConnector", "flowChartExtract", "flowChartMerge",
    };

    private static readonly HashSet<string> OneHandle = new(StringComparer.Ordinal) { "roundRect", "plaque", "octagon", "plus", "bevel", "foldedCorner", "donut", "sun", "moon", "bracketPair", "bracePair" };

    private void One(Flow f, XElem e, Fill? groupFill)
    {
        var sp = e.Child("wps:spPr");
        var look = ShapeLook.Resolve(sp, e.Child("wps:style"), _doc.Theme, groupFill);
        var (geometry, adjusts, preset) = ShapeGeometry.FromProperties(sp);
        var box = e.Path("wps:txbx", "w:txbxContent");
        var body = e.Child("wps:bodyPr");
        double width = (sp?.Path("a:xfrm", "a:ext")?.Double("cx") ?? 0) / Units.EmuPerPoint, height = (sp?.Path("a:xfrm", "a:ext")?.Double("cy") ?? 0) / Units.EmuPerPoint;
        // text bent or stretched over its box stays as text, the way Word writes it
        if (box is not null && body?.Child("a:prstTxWarp")?["prst"] is not (null or "textNoShape")) Lose(LossKind.TextEffects);
        if (sp?.Child("a:effectLst")?.Children.Any(static x => x.Name is not "a:outerShdw") == true || sp?.Child("a:sp3d") is not null || sp?.Child("a:scene3d") is not null) Lose(LossKind.ShapeEffects);
        if (preset is not null && Types.TryGetValue(preset, out var type) && (Plain.Contains(preset) && adjusts.Count == 0 || OneHandle.Contains(preset) && adjusts.Keys.All(static k => k == "adj") || OldHandles.Knows(preset)))
        {
            Property("shapeType", type == 1 && box is not null ? 202 : type);
            if (OldHandles.Knows(preset))
            {
                var (first, second) = OldHandles.Write(preset, adjusts, width, height);
                Property("adjustValue", first);
                if (second is { } shaft) Property("adjust2Value", shaft);
            }
            else if (adjusts.TryGetValue("adj", out var adjust)) Property("adjustValue", (long)Math.Round(adjust * 21600 / 100000));
        }
        else Freeform(geometry.Compute(width, height, adjusts), width, height);
        Fill(f, look.Fill);
        Line(look.Line);
        if (look.Shadow is { } shadow)
        {
            Property("fShadow", 1);
            Property("shadowColor", Bgr(shadow.Color));
            if (shadow.Color.A < 255) Property("shadowOpacity", shadow.Color.A * 65536L / 255);
            var turn = shadow.Angle * Math.PI / 180;
            Property("shadowOffsetX", (long)Math.Round(Math.Cos(turn) * shadow.Distance * Units.EmuPerPoint));
            Property("shadowOffsetY", (long)Math.Round(Math.Sin(turn) * shadow.Distance * Units.EmuPerPoint));
            if (shadow.Blur > 0) Property("shadowSoftness", (long)Math.Round(shadow.Blur * Units.EmuPerPoint));
        }
        if (body is not null)
        {
            foreach (var (name, side, usual) in new[] { ("dxTextLeft", "lIns", 91440), ("dyTextTop", "tIns", 45720), ("dxTextRight", "rIns", 91440), ("dyTextBottom", "bIns", 45720) })
                if (body.Int(side) is { } inset && inset != usual) Property(name, inset);
            if (body["anchor"] is "ctr" or "b") Property("anchorText", body["anchor"] == "ctr" ? 1 : 2);
            if (body["wrap"] == "none") Property("WrapText", 2);
            if (body["vert"] is "vert" or "vert270" or "eaVert") Property("txflTextFlow", body["vert"] switch { "vert270" => 2, "vert" => 3, _ => 1 });
            if (body.Child("a:spAutoFit") is not null) Property("fFitShapeToText", 1);
        }
        if (box is null) return;
        _sb.Append("{\\shptxt ");
        Text(new Flow(f.Part, f.Source, f.Props, RtfStoryKind.Box), [.. Blocks(box)], "\\par");
        _sb.Append('}');
    }

    private const double Finest = 1_000_000;

    /// <summary>A shape by its points: one drawn by hand, or of a kind the old format does not know.</summary>
    private void Freeform(ShapeOutline outline, double width, double height)
    {
        // the size may be in any unit, inside of a group a very coarse one
        var unit = Finest / Math.Max(1e-6, Math.Max(width, height));
        var points = new List<string>();
        var joins = new List<int>();
        void Point(double x, double y) => points.Add($"({(int)Math.Round(x * unit)},{(int)Math.Round(y * unit)})");
        foreach (var path in outline.Paths)
        {
            foreach (var s in path.Steps)
            {
                switch (s.Kind)
                {
                    case 'M':
                        joins.Add(0x4000);
                        Point(s.X1, s.Y1);
                        break;
                    case 'L':
                        joins.Add(1);
                        Point(s.X1, s.Y1);
                        break;
                    case 'C':
                        joins.Add(0x2001);
                        Point(s.X1, s.Y1);
                        Point(s.X2, s.Y2);
                        Point(s.X3, s.Y3);
                        break;
                    case 'Z': joins.Add(0x6001); break;
                }
            }
            joins.Add(0x8000);
        }
        Property("shapeType", 0);
        Property("geoRight", (long)Math.Max(1, Math.Round(width * unit)));
        Property("geoBottom", (long)Math.Max(1, Math.Round(height * unit)));
        Property("shapePath", 4);
        _sb.Append("{\\sp{\\sn pVerticies}{\\sv 8;").Append(points.Count).Append(';').Append(string.Join(';', points)).Append("}}{\\sp{\\sn pSegmentInfo}{\\sv 2;").Append(joins.Count).Append(';').Append(string.Join(';', joins)).Append("}}");
    }

    private void Fill(Flow f, Fill fill)
    {
        void Paint(string name, string opacity, Rgba c)
        {
            Property(name, Bgr(c));
            if (c.A < 255) Property(opacity, c.A * 65536L / 255);
        }
        switch (fill)
        {
            case SolidFill s: Paint("fillColor", "fillOpacity", s.Color); break;
            case PatternFill p:
                Paint("fillColor", "fillOpacity", p.Background);
                Lose(LossKind.ShapeEffects);
                break;
            case GradientFill g:
                // two colors, the second one in the middle or at the end
                Property("fillType", g.Kind == GradientKind.Linear ? 7 : 6);
                var middle = g.Stops.Count == 3 && g.Stops[0].Color == g.Stops[2].Color;
                Paint("fillColor", "fillOpacity", g.Stops[0].Color);
                Paint("fillBackColor", "fillBackOpacity", middle ? g.Stops[1].Color : g.Stops[^1].Color);
                Property("fillAngle", (long)Math.Round((90 - g.Angle) * 65536));
                Property("fillFocus", middle ? 50 : 100);
                if (g.Stops.Count > 2 && !middle) Lose(LossKind.ShapeEffects);
                break;
            case PictureFill p when Blip(f.Part, p.Element) is { } picture:
                Property("fillType", p.Element.Child("a:tile") is null ? 3 : 2);
                Blip("fillBlip", picture.Bytes);
                break;
            default:
                Property("fFilled", 0);
                return;
        }
        Property("fFilled", 1);
    }

    private void Line(LineLook l)
    {
        if (!l.Visible)
        {
            Property("fLine", 0);
            return;
        }
        var color = l.Fill switch { SolidFill s => s.Color, GradientFill { Stops.Count: > 0 } g => g.Stops[0].Color, PatternFill p => p.Foreground, _ => Rgba.Black };
        Property("lineColor", Bgr(color));
        if (color.A < 255) Property("lineOpacity", color.A * 65536L / 255);
        Property("lineWidth", (long)Math.Round(l.Width * Units.EmuPerPoint));
        if (l.Compound is { } lines) Property("lineStyle", lines switch { "dbl" => 1, "thickThin" => 2, "thinThick" => 3, "tri" => 4, _ => 0 });
        if (l.Dash.Count > 0 && Enumerable.Range(1, 10).FirstOrDefault(k => ShapeLook.PresetDash(ShapeXml.Dash(k)).SequenceEqual(l.Dash), 6) is var dash) Property("lineDashing", dash);
        static int Arrow(ArrowKind k) => k switch { ArrowKind.Triangle => 1, ArrowKind.Stealth => 2, ArrowKind.Diamond => 3, ArrowKind.Oval => 4, ArrowKind.Open => 5, _ => 0 };
        if (Arrow(l.Head.Kind) is > 0 and var head) Property("lineStartArrowhead", head);
        if (Arrow(l.Tail.Kind) is > 0 and var tail) Property("lineEndArrowhead", tail);
        Property("fLine", 1);
    }

    private void Crop(XElem? blipFill)
    {
        if (blipFill?.Child("a:srcRect") is not { } r) return;
        foreach (var (side, name) in new[] { ("l", "cropFromLeft"), ("t", "cropFromTop"), ("r", "cropFromRight"), ("b", "cropFromBottom") })
            if (r.Double(side) is { } part && part != 0) Property(name, (long)Math.Round(part * 65536 / 100000));
    }

    // ───────────── pictures ─────────────

    private (byte[] Bytes, string Part)? Blip(string part, XElem? blipFill)
    {
        if (blipFill?.Child("a:blip") is not { } blip) return null;
        if (blip.Children.Any(static c => c.Name is not ("a:extLst" or "a:alphaModFix"))) Lose(LossKind.PictureEffects);
        return Stored(part, blip["r:embed"]);
    }

    /// <summary>The bytes of a picture that is in the file; linked ones are not fetched.</summary>
    private (byte[] Bytes, string Part)? Stored(string part, string? id)
    {
        if (_package.RelById(part, id) is not { External: false } rel || !_package.Exists(rel.Target))
        {
            Lose(LossKind.Pictures);
            return null;
        }
        var bytes = _package.ReadBytes(rel.Target);
        // metafiles may be packed
        if (bytes is [0x1F, 0x8B, ..])
        {
            using var z = new GZipStream(new MemoryStream(bytes), CompressionMode.Decompress);
            using var ms = new MemoryStream();
            z.CopyTo(ms);
            bytes = ms.ToArray();
        }
        return (bytes, rel.Target);
    }

    private void Picture(string part, XElem pic, double width, double height, string? name, string? description)
    {
        var fill = pic.Child("pic:blipFill");
        if (Blip(part, fill) is not { } picture) return;
        var properties = new StringBuilder();
        (properties, _sb) = (_sb, properties);
        Property("shapeType", 75);
        if (name is { Length: > 0 }) Property("wzName", name);
        if (description is { Length: > 0 }) Property("wzDescription", description);
        var angle = Angle(pic);
        if (angle != 0) Property("rotation", (long)Math.Round(angle * 65536));
        Line(ShapeLook.Resolve(pic.Child("pic:spPr"), null, _doc.Theme).Line);
        var words = _sb.ToString();
        _sb = properties;
        var (_, _, w, h) = Stored(0, 0, Twips(width), Twips(height), angle);
        var r = fill?.Child("a:srcRect");
        double Side(string side) => Math.Clamp((r?.Double(side) ?? 0) / 100000, -10, 0.99);
        double fullWidth = w / Math.Max(0.01, 1 - Side("l") - Side("r")), fullHeight = h / Math.Max(0.01, 1 - Side("t") - Side("b"));
        var crop = $"\\piccropl{(int)(fullWidth * Side("l"))}\\piccropr{(int)(fullWidth * Side("r"))}\\piccropt{(int)(fullHeight * Side("t"))}\\piccropb{(int)(fullHeight * Side("b"))}";
        _sb.Append("{\\*\\shppict");
        Pict(picture.Bytes, (int)Math.Round(fullWidth), (int)Math.Round(fullHeight), $"{{\\*\\picprop\\shplid{_shapes++}{words}}}" + crop);
        _sb.Append('}');
    }

    /// <param name="width">Shown so wide, in twips, before it is cropped.</param>
    private void Pict(byte[] bytes, int width, int height, string? properties)
    {
        var kind = bytes switch { [0x89, 0x50, 0x4E, 0x47, ..] => "pngblip", [0xFF, 0xD8, ..] => "jpegblip", _ => null };
        if (kind is null && bytes.Length > 44 && BinaryPrimitives.ReadUInt32LittleEndian(bytes) == 1 && bytes.AsSpan(40, 4).SequenceEqual(" EMF"u8)) kind = "emfblip";
        if (kind is null && bytes is [0xD7, 0xCD, 0xC6, 0x9A, ..] && bytes.Length > 22) (kind, bytes) = ("wmetafile8", bytes[22..]);
        else if (kind is null && bytes is [1 or 2, 0, 9, 0, ..]) kind = "wmetafile8";
        if (kind is null)
        {
            if (PngPicture.From(bytes) is not { } png)
            {
                Lose(LossKind.Pictures);
                return;
            }
            (kind, bytes) = ("pngblip", png);
        }
        (width, height) = (Math.Max(1, width), Math.Max(1, height));
        _sb.Append("{\\pict").Append(properties).Append("\\picscalex100\\picscaley100\\picw").Append(width * 2540L / 1440).Append("\\pich").Append(height * 2540L / 1440).Append("\\picwgoal").Append(width).Append("\\pichgoal").Append(height)
            .Append('\\').Append(kind);
        RtfText.Hex(_sb, bytes);
        _sb.Append('}');
    }

    // ───────────── the older drawing language ─────────────

    /// <summary>A picture in v:imagedata, in the text: also what an embedded object shows.</summary>
    private void VmlPicture(string part, XElem e)
    {
        if (e.Descendant("v:imagedata") is not { } data || (data["r:id"] ?? data["o:relid"]) is not { } id || Stored(part, id) is not { } picture) return;
        var style = Vml.Style(e.Descendants().FirstOrDefault(static x => x.Name is "v:shape" or "v:rect")?["style"]);
        int width = (int)Math.Round((Vml.Length(style.GetValueOrDefault("width")) ?? 72) * 20), height = (int)Math.Round((Vml.Length(style.GetValueOrDefault("height")) ?? 72) * 20);
        _sb.Append("{\\*\\shppict");
        Pict(picture.Bytes, width, height, null);
        _sb.Append('}');
    }

    /// <summary>Shapes and floating pictures of VML; false when there is only a picture in the text.</summary>
    private bool VmlShape(Flow f, XElem e)
    {
        if (e.Descendants().FirstOrDefault(static x => x.Name is "v:shape" or "v:rect" or "v:roundrect" or "v:oval" or "v:line" or "v:group") is not { } shape) return false;
        var style = Vml.Style(shape["style"]);
        var floating = style.GetValueOrDefault("position") == "absolute";
        if (!floating && shape.Child("v:imagedata") is not null) return false;
        if (shape.Name is "v:group")
        {
            Lose(LossKind.Shapes);
            return true;
        }
        double Points(string name) => Vml.Length(style.GetValueOrDefault(name)) ?? 0;
        int Twip(double points) => (int)Math.Round(points * 20);
        double width = Points("width"), height = Points("height"), left = style.ContainsKey("margin-left") ? Points("margin-left") : Points("left"), top = style.ContainsKey("margin-top") ? Points("margin-top") : Points("top");
        var angle = (Vml.Angle(style.GetValueOrDefault("rotation")) % 360 + 360) % 360;
        var (x, y, w, h) = Stored(Twip(left), Twip(top), Twip(width), Twip(height), angle);
        string? fromX = style.GetValueOrDefault("mso-position-horizontal-relative"), fromY = style.GetValueOrDefault("mso-position-vertical-relative");
        var behind = style.GetValueOrDefault("z-index")?.StartsWith('-') == true;
        var wrap = shape.Child("w10:wrap");
        _sb.Append("{\\shp{\\*\\shpinst");
        W("shpleft", x).Append("\\shptop").Append(y).Append("\\shpright").Append(x + w).Append("\\shpbottom").Append(y + h).Append("\\shpfhdr").Append(f.Kind == RtfStoryKind.Head ? 1 : 0);
        _sb.Append(fromX switch { "page" => "\\shpbxpage", "margin" => "\\shpbxmargin", _ => "\\shpbxcolumn" }).Append("\\shpbxignore").Append(fromY switch { "page" => "\\shpbypage", "margin" => "\\shpbymargin", _ => "\\shpbypara" }).Append("\\shpbyignore");
        W("shpwr", wrap?["type"] switch { "topAndBottom" => 1, "square" => 2, "tight" => 4, "through" => 5, _ => 3 }).Append("\\shpwrk0\\shpfblwtxt").Append(behind ? 1 : 0).Append("\\shpz0\\shplid").Append(_shapes++);
        if (!floating)
        {
            Property("fPseudoInline", 1);
            Property("posrelh", 3);
        }
        else
        {
            Property("posrelh", fromX switch { "page" => 1, "margin" => 0, "char" => 3, _ => 2 });
            Property("posrelv", fromY switch { "page" => 1, "margin" => 0, "line" => 3, _ => 2 });
            if (style.GetValueOrDefault("mso-position-horizontal") is { } h2 and not "absolute") Property("posh", h2 switch { "center" => 2, "right" => 3, "inside" => 4, "outside" => 5, _ => 1 });
            if (style.GetValueOrDefault("mso-position-vertical") is { } v2 and not "absolute") Property("posv", v2 switch { "center" => 2, "bottom" => 3, "inside" => 4, "outside" => 5, _ => 1 });
            Property("fBehindDocument", behind ? 1 : 0);
        }
        if (angle != 0) Property("rotation", (long)Math.Round(angle * 65536));
        var letters = shape.Child("v:textpath");
        var type = shape.Name switch { "v:rect" => 1, "v:roundrect" => 2, "v:oval" => 3, "v:line" => 20, _ => int.TryParse(shape["type"]?[(shape["type"]!.LastIndexOf('t') + 1)..], NumberStyles.None, CultureInfo.InvariantCulture, out var t) ? t : 1 };
        Property("shapeType", type);
        if (shape.Child("v:imagedata") is { } data && Stored(f.Part, data["r:id"]) is { } picture)
            Blip("pib", picture.Bytes);
        if (letters?["string"] is { } text)
        {
            var font = Vml.Style(letters["style"]);
            Property("gtextUNICODE", text);
            Property("gtextFont", font.GetValueOrDefault("font-family", "Arial").Trim('"', '\''));
            Property("gtextSize", (long)((Vml.Length(font.GetValueOrDefault("font-size")) ?? 36) * 65536));
            Property("fGtext", 1);
        }
        var filled = shape["filled"] is not ("f" or "false");
        if (filled)
        {
            Property("fillColor", Bgr(Vml.Color(shape["fillcolor"]) ?? Rgba.White));
            if (Vml.Fraction(shape.Child("v:fill")?["opacity"]) is { } opacity and < 1) Property("fillOpacity", (long)(opacity * 65536));
        }
        Property("fFilled", filled ? 1 : 0);
        var stroked = shape["stroked"] is not ("f" or "false") && shape.Child("v:imagedata") is null;
        if (stroked)
        {
            Property("lineColor", Bgr(Vml.Color(shape["strokecolor"]) ?? Rgba.Black));
            Property("lineWidth", (long)((Vml.Length(shape["strokeweight"]) ?? 0.75) * Units.EmuPerPoint));
        }
        Property("fLine", stroked ? 1 : 0);
        if (shape.Path("v:textbox", "w:txbxContent") is { } box)
        {
            _sb.Append("{\\shptxt ");
            Text(new Flow(f.Part, f.Source, f.Props, RtfStoryKind.Box), [.. Blocks(box)], "\\par");
            _sb.Append('}');
        }
        _sb.Append("}}");
        return true;
    }
}
