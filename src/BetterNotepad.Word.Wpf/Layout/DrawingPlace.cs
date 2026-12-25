using System.Globalization;
using System.Runtime.CompilerServices;
using System.Windows;
using BetterNotepad.Office;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Wpf.Layout;

/// <summary>
/// Size and position of a drawing as written around it (wp:inline, wp:anchor, or the style of a VML shape), in points.
/// What is inside is the drawing factory's business.
/// </summary>
internal sealed class DrawingPlace
{
    // text written into a box does not change its place: versions of a drawing share the XML around the text
    private static readonly ConditionalWeakTable<object, DrawingPlace> Known = [];

    internal static void Trim() => Known.Clear();

    public required XElem Content { get; init; }
    public bool Inline { get; init; }
    public double Width { get; init; }
    public double Height { get; init; }
    /// <summary>Room for shadows and outlines around the drawing itself.</summary>
    public Thickness Effect { get; init; }
    /// <summary>Distance kept from the text around it.</summary>
    public Thickness Distance { get; init; }
    public bool Behind { get; init; }
    public long Order { get; init; }
    public bool InCell { get; init; } = true;
    public bool Overlap { get; init; } = true;

    /// <summary>"page", "margin", "column", "character", "leftMargin", "rightMargin", "insideMargin", "outsideMargin".</summary>
    public string HFrom { get; init; } = "column";
    /// <summary>"page", "margin", "paragraph", "line", "topMargin", "bottomMargin", "insideMargin", "outsideMargin".</summary>
    public string VFrom { get; init; } = "paragraph";
    public string? HAlign { get; init; }
    public string? VAlign { get; init; }
    public double X { get; init; }
    public double Y { get; init; }
    /// <summary>Position as a fraction of what it is relative to; wins over the distance.</summary>
    public double? XPart { get; init; }
    public double? YPart { get; init; }
    /// <summary>Size as a fraction of page or margins.</summary>
    public (string From, double Part)? WidthPart { get; init; }
    public (string From, double Part)? HeightPart { get; init; }

    /// <summary>"none", "square", "tight", "through", "topAndBottom".</summary>
    public string Wrap { get; init; } = "none";
    /// <summary>"bothSides", "left", "right", "largest".</summary>
    public string Side { get; init; } = "bothSides";
    /// <summary>Outline text flows along (tight, through), as fractions of the drawing's size.</summary>
    public Point[]? Outline { get; init; }

    public static DrawingPlace? Of(DrawingObject d)
    {
        var shell = d.Shell;
        if (Known.TryGetValue(shell, out var p)) return p;
        try
        {
            p = Read(shell);
        }
        catch (System.IO.InvalidDataException)
        {
            p = null;
        }
        if (p is not null) Known.AddOrUpdate(shell, p);
        return p;
    }

    /// <summary>The piece to draw, with the room for its effects around it when it stands in a line.</summary>
    public static IPiece Create(LayoutContext x, DrawingObject d, DrawingPlace place, Size? given = null)
    {
        var size = given ?? new Size(place.Width, place.Height);
        IPiece piece;
        if (x.Package is null) piece = new BoxPiece(size.Width, size.Height);
        else
        {
            piece = Make(size);
            // a box that grows with its text: other shapes than rectangles may need a few steps
            for (var i = 0; i < 4 && piece is IGrowingPiece g && (g.FitWidth is { } w && Math.Abs(w - size.Width) > 0.05 || g.FitHeight is { } h && Math.Abs(h - size.Height) > 0.05); i++)
            {
                size = new Size(g.FitWidth ?? size.Width, g.FitHeight ?? size.Height);
                piece = Make(size);
            }
        }
        return place.Inline && place.Effect != default ? new PaddedPiece(piece, place.Effect) : piece;

        IPiece Make(Size s)
        {
            var text = x.Depth < 4 ? new ShapeTextLayout(x, d) : null;
            var made = x.Drawings.Create(place.Content, s, new DrawingScope(x.Package!, x.Story.Part, x.Document.Theme) { Text = text });
            return text is { Loading.Count: > 0 } ? new NestedPiece(made, text.Loading) : made;
        }
    }

    /// <summary>The size on a page: some drawings are as wide or high as a part of the page or of the space between its margins.</summary>
    public Size SizeOn(PageFrame? page)
    {
        if (page is null) return new Size(Width, Height);
        double w = Width, h = Height;
        if (WidthPart is { } wp) w = wp.Part * (wp.From switch { "margin" => page.MarginWidth, "leftMargin" or "insideMargin" => page.Left, "rightMargin" or "outsideMargin" => page.Right, _ => page.Width });
        if (HeightPart is { } hp) h = hp.Part * (hp.From switch { "margin" => page.MarginHeight, "topMargin" or "insideMargin" => page.Top, "bottomMargin" or "outsideMargin" => page.Bottom, _ => page.Height });
        return new Size(Math.Max(0, w), Math.Max(0, h));
    }

    private static DrawingPlace? Read(XElem e)
    {
        switch (e.Name)
        {
            case "mc:AlternateContent":
                foreach (var c in e.ChildrenNamed("mc:Choice"))
                    if (c.Children.Count > 0 && Read(c.Children[0]) is { } choice) return choice;
                return e.Child("mc:Fallback") is { Children.Count: > 0 } f ? Read(f.Children[0]) : null;
            case "w:drawing":
                return (e.Child("wp:inline") ?? e.Child("wp:anchor")) is { } box ? ReadDrawing(box) : null;
            case "w:pict" or "w:object":
                return ReadVml(e);
            default: return null;
        }
    }

    // ───────────── DrawingML ─────────────

    private static DrawingPlace? ReadDrawing(XElem e)
    {
        if (e.Child("a:graphic") is not { } graphic) return null;
        var extent = e.Child("wp:extent");
        double w = Pt(extent, "cx"), h = Pt(extent, "cy");
        var fx = e.Child("wp:effectExtent");
        var effect = fx is null ? default : new Thickness(Pt(fx, "l"), Pt(fx, "t"), Pt(fx, "r"), Pt(fx, "b"));
        if (e.Name == "wp:inline") return new DrawingPlace { Content = graphic, Inline = true, Width = w, Height = h, Effect = effect };

        var wrap = e.Children.FirstOrDefault(c => c.Name.StartsWith("wp:wrap", StringComparison.Ordinal));
        var ph = e.Child("wp:positionH") ?? InAlternate(e, "wp:positionH");
        var pv = e.Child("wp:positionV") ?? InAlternate(e, "wp:positionV");
        // simplePos="1": a plain place on the page, whatever else is written
        var simple = e.Bool("simplePos") == true ? e.Child("wp:simplePos") : null;
        if (simple is not null) ph = pv = null;
        return new DrawingPlace
        {
            Content = graphic, Width = w, Height = h, Effect = effect, Distance = new Thickness(Pt(e, "distL"), Pt(e, "distT"), Pt(e, "distR"), Pt(e, "distB")),
            Behind = e.Bool("behindDoc") ?? false, Order = e.Long("relativeHeight") ?? 0, InCell = e.Bool("layoutInCell") ?? true, Overlap = e.Bool("allowOverlap") ?? true,
            HFrom = ph?["relativeFrom"] ?? (simple is null ? "column" : "page"), VFrom = pv?["relativeFrom"] ?? (simple is null ? "paragraph" : "page"), HAlign = ph?.Child("wp:align")?.Text.Trim(), VAlign = pv?.Child("wp:align")?.Text.Trim(),
            X = simple is null ? Offset(ph) : Pt(simple, "x"), Y = simple is null ? Offset(pv) : Pt(simple, "y"), XPart = Part(ph?.Child("wp14:pctPosHOffset")?.Text), YPart = Part(pv?.Child("wp14:pctPosVOffset")?.Text),
            WidthPart = Relative(e.Child("wp14:sizeRelH"), "wp14:pctWidth"), HeightPart = Relative(e.Child("wp14:sizeRelV"), "wp14:pctHeight"),
            Wrap = wrap?.Name switch { "wp:wrapSquare" => "square", "wp:wrapTight" => "tight", "wp:wrapThrough" => "through", "wp:wrapTopAndBottom" => "topAndBottom", _ => "none" },
            Side = wrap?["wrapText"] ?? "bothSides", Outline = Polygon(wrap?.Child("wp:wrapPolygon")),
        };

        static double Offset(XElem? p) => p?.Child("wp:posOffset") is { } o && double.TryParse(o.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v / Units.EmuPerPoint : 0;

        static double? Part(string? s) => double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v / 100000 : null;

        static (string, double)? Relative(XElem? s, string child) => s?.Child(child)?.Text is { } t && double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) && v > 0 ? (s["relativeFrom"] ?? "page", v / 100000) : null;

        static XElem? InAlternate(XElem e, string name) => e.ChildrenNamed("mc:AlternateContent").SelectMany(a => a.Children).Select(c => c.Child(name)).FirstOrDefault(c => c is not null);

        static Point[]? Polygon(XElem? p) => p is null ? null : [.. p.Children.Where(c => c.Name is "wp:start" or "wp:lineTo").Select(c => new Point((c.Double("x") ?? 0) / 21600, (c.Double("y") ?? 0) / 21600))];
    }

    private static double Pt(XElem? e, string attr) => Units.EmuToPt(e?.Double(attr) ?? 0);

    // ───────────── VML ─────────────

    private static DrawingPlace? ReadVml(XElem e)
    {
        var shape = e.Children.FirstOrDefault(c => c.Name.StartsWith("v:", StringComparison.Ordinal) && c.Name != "v:shapetype" && c["style"] is not null);
        if (shape is null) return null;
        var s = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var part in shape["style"]!.Split(';', StringSplitOptions.RemoveEmptyEntries))
            if (part.IndexOf(':') is > 0 and var i) s[part[..i].Trim()] = part[(i + 1)..].Trim();
        double w = Length(s.GetValueOrDefault("width")), h = Length(s.GetValueOrDefault("height"));
        if (s.GetValueOrDefault("position") != "absolute") return new DrawingPlace { Content = e, Inline = true, Width = w, Height = h };
        var wrap = shape.Child("w10:wrap");
        var z = double.TryParse(s.GetValueOrDefault("z-index"), NumberStyles.Float, CultureInfo.InvariantCulture, out var order) ? order : 0;
        return new DrawingPlace
        {
            Content = e, Width = w, Height = h, X = Length(s.GetValueOrDefault("margin-left") ?? s.GetValueOrDefault("left")), Y = Length(s.GetValueOrDefault("margin-top") ?? s.GetValueOrDefault("top")),
            Behind = z < 0, Order = (long)z, HAlign = Align(s.GetValueOrDefault("mso-position-horizontal")), VAlign = Align(s.GetValueOrDefault("mso-position-vertical")),
            HFrom = s.GetValueOrDefault("mso-position-horizontal-relative") switch
            {
                "margin" => "margin", "page" => "page", "char" => "character", "left-margin-area" => "leftMargin", "right-margin-area" => "rightMargin", "inner-margin-area" => "insideMargin",
                "outer-margin-area" => "outsideMargin", _ => "column",
            },
            VFrom = s.GetValueOrDefault("mso-position-vertical-relative") switch
            {
                "margin" => "margin", "page" => "page", "line" => "line", "top-margin-area" => "topMargin", "bottom-margin-area" => "bottomMargin", "inner-margin-area" => "insideMargin",
                "outer-margin-area" => "outsideMargin", _ => "paragraph",
            },
            Distance = new Thickness(Length(s.GetValueOrDefault("mso-wrap-distance-left") ?? "9pt"), Length(s.GetValueOrDefault("mso-wrap-distance-top")), Length(s.GetValueOrDefault("mso-wrap-distance-right") ?? "9pt"), Length(s.GetValueOrDefault("mso-wrap-distance-bottom"))),
            Wrap = wrap?["type"] switch { "square" => "square", "tight" => "tight", "through" => "through", "topAndBottom" => "topAndBottom", _ => "none" },
            Side = wrap?["side"] switch { "left" => "left", "right" => "right", "largest" => "largest", _ => "bothSides" },
        };

        static string? Align(string? v) => v is null or "absolute" ? null : v;
    }

    /// <summary>A CSS length of VML: "12.5pt", "1in", "3cm", "20px" or a bare number (pixels).</summary>
    internal static double Length(string? s)
    {
        if (string.IsNullOrEmpty(s)) return 0;
        var end = s.Length;
        while (end > 0 && (char.IsLetter(s[end - 1]) || s[end - 1] == '%')) end--;
        if (!double.TryParse(s.AsSpan(0, end), NumberStyles.Float, CultureInfo.InvariantCulture, out var v)) return 0;
        return s[end..].ToLowerInvariant() switch { "pt" => v, "in" => v * 72, "cm" => v * 72 / 2.54, "mm" => v * 72 / 25.4, "pc" or "pi" => v * 12, "emu" => v / 12700, _ => v * 0.75 };
    }
}
