using System.Collections.Concurrent;
using System.Text;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Wpf.Drawing;
using BetterNotepad.Office.Wpf.Printing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;
using BetterNotepad.Slides.Wpf.Rendering;

namespace BetterNotepad.Slides.Wpf.Printing;

/// <summary>One presentation at one moment with everything needed to put it on pages. Safe on any thread; the presentation may be edited on meanwhile.</summary>
internal sealed class PrintSource(Presentation presentation, OfficePackage package, ISlideRenderer renderer, ITextLayouter layouter, PrintLabels labels)
{
    /// <summary>The last things drawn: a background picture on every slide is then decoded and packed once, not once per page.</summary>
    private const int Held = 3;

    private readonly ConcurrentQueue<object> _held = new();
    private readonly ConcurrentDictionary<string, double> _grounds = new(StringComparer.OrdinalIgnoreCase);
    private TextStyles? _styles;

    public Presentation Presentation => presentation;
    public OfficePackage Package => package;
    public PrintLabels Labels => labels;

    /// <summary>What dates on slides and pages show.</summary>
    public DateTime Now { get; init; } = DateTime.Now;

    /// <summary>Points.</summary>
    public Size SlideSize { get; } = SceneBuilder.SizeOf(presentation, presentation.Slides.FirstOrDefault() ?? (SlidePage)presentation.Masters[0]);

    public Size NotesSize => new(presentation.NotesSize.Width / 12700.0, presentation.NotesSize.Height / 12700.0);

    /// <param name="scale">How large the page is drawn: pictures are only as sharp as they are seen.</param>
    public ISlideScene Scene(SlidePage page, double scale = 1) => renderer.Create(presentation, page, new SceneOptions(SceneUse.Print)
    {
        PixelsPerPoint = Math.Clamp((PrintScope.PixelsPerPoint ?? 2) * scale, 0.1, 16), Now = Now, DecodeInPlace = true,
    });

    public void Hold(object drawn)
    {
        _held.Enqueue(drawn);
        while (_held.Count > Held) _held.TryDequeue(out _);
    }

    /// <summary>The number people know the slide by.</summary>
    public string NumberOf(int index) => presentation.NumberOf(index).ToString(labels.Culture);

    public string TitleOf(int index) => presentation.Slides[index].TitleText is { Length: > 0 } t ? t : labels.Format("slides.slide", NumberOf(index));

    // ───────────── the ground slides stand on ─────────────

    /// <summary>How light the slide's background is, 0 (black) … 1 (white), with everything that covers the whole slide from behind.</summary>
    public double GroundOf(Slide slide) => _grounds.GetOrAdd(slide.Part, _ =>
    {
        if (Scene(slide, 0.1) is not SlideScene scene || scene.Backdrop is not BackdropPiece backdrop) return 1;
        var covering = CoveringOf(scene);
        if (covering.Count == 0 && PageResolver.Of(presentation, slide).BackgroundOf(slide).Fill is SolidFill plain) return Light.Of(Color.FromRgb(plain.Color.R, plain.Color.G, plain.Color.B)) * plain.Color.A / 255 + 1 - plain.Color.A / 255.0;
        const int w = 24, h = 16;
        var visual = new DrawingVisual();
        using (PrintScope.Enter(36))
        using (var dc = visual.RenderOpen())
        {
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, w, h));
            dc.PushTransform(new ScaleTransform(w / scene.Width, h / scene.Height));
            backdrop.DrawPaint(dc);
            SlideScene.Draw(dc, covering);
            dc.Pop();
        }
        var bitmap = new RenderTargetBitmap(w, h, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(visual);
        var pixels = new byte[w * h * 4];
        bitmap.CopyPixels(pixels, w * 4, 0);
        double sum = 0;
        for (var i = 0; i < pixels.Length; i += 4) sum += Light.Of(Color.FromRgb(pixels[i + 2], pixels[i + 1], pixels[i]));
        return sum / (w * h);
    });

    public bool IsDark(Slide slide) => GroundOf(slide) < 0.32;

    /// <summary>
    /// Shapes that are a background in all but name: they lie at the very back, cover the slide and say nothing. A picture counts only on
    /// the layout or master; on the slide it is what the slide shows.
    /// </summary>
    public static IReadOnlyList<Piece> CoveringOf(SlideScene scene)
    {
        var found = new List<Piece>();
        var page = new Rect(0, 0, scene.Width, scene.Height);
        foreach (var p in ((BackdropPiece)scene.Backdrop).Shapes)
            if (Covers(p, true)) found.Add(p);
            else return found;
        foreach (var p in scene.Shapes)
            if (p is Piece piece && Covers(piece, false)) found.Add(piece);
            else break;
        return found;

        bool Covers(Piece p, bool pictures)
        {
            if (p is not SolidPiece || p.Shape is ConnectorShape || !pictures && (p.Shape is PictureShape || p.Pictures.Any()) || p.Text?.Lines.Any(static l => l.End > l.Start) == true) return false;
            if (p.Shape is AutoShape && p.Key.Look.LookOf(p.Shape, p.Key.Group?.Fill).Fill is NoFill) return false;
            var seen = Rect.Intersect(Rect.Transform(new Rect(0, 0, p.Width, p.Height), p.ToPage), page);
            return !seen.IsEmpty && seen.Width >= page.Width * 0.97 && seen.Height >= page.Height * 0.97;
        }
    }

    // ───────────── writing of our own ─────────────

    /// <summary>Text laid out like that of slides, in the presentation's own font, without insets.</summary>
    /// <param name="paragraphs">Ready a:p elements, see <see cref="Paragraph"/>.</param>
    public ITextFlow Write(string paragraphs, double width, double height = double.PositiveInfinity, string anchor = "t", int? slideNumber = null)
    {
        SlidePage page = presentation.Masters.FirstOrDefault() ?? (SlidePage)presentation.Slides[0];
        _styles ??= PageResolver.Of(presentation, page).PlainStyles;
        var body = TextBody.Read(Fragment.Parse($"<p:txBody><a:bodyPr/><a:lstStyle/>{paragraphs}</p:txBody>"));
        return layouter.Layout(new TextRequest(body, _styles, new BodyLook { Left = 0, Top = 0, Right = 0, Bottom = 0, Anchor = anchor, Wrap = double.IsFinite(width) }, new Size(width, height)) { Package = package, Part = page.Part, SlideNumber = slideNumber, Now = Now });
    }

    /// <summary>A paragraph with everything said that a presentation's own defaults could say otherwise.</summary>
    /// <param name="align">"l", "ctr", "r".</param>
    public static string Paragraph(string runs, string align = "l", double left = 0, double indent = 0, double before = 0, string bullet = "<a:buNone/>") =>
        FormattableString.Invariant($"<a:p><a:pPr marL=\"{left * 12700:0}\" marR=\"0\" indent=\"{indent * 12700:0}\" algn=\"{align}\"><a:lnSpc><a:spcPct val=\"100000\"/></a:lnSpc><a:spcBef><a:spcPts val=\"{before * 100:0}\"/></a:spcBef><a:spcAft><a:spcPts val=\"0\"/></a:spcAft>{bullet}</a:pPr>{runs}</a:p>");

    public static string Run(string text, double size, bool bold = false, string color = "000000", bool italic = false)
    {
        var look = Look(size, bold, color, italic);
        var sb = new StringBuilder();
        foreach (var line in text.Replace("\r\n", "\n").Split('\n', '\r', '\v'))
        {
            if (sb.Length > 0) sb.Append("<a:br>").Append(look).Append("</a:br>");
            sb.Append("<a:r>").Append(look).Append("<a:t>").Append(XmlText.Content(line)).Append("</a:t></a:r>");
        }
        return sb.ToString();
    }

    public static string Look(double size, bool bold = false, string color = "000000", bool italic = false) =>
        FormattableString.Invariant($"<a:rPr sz=\"{size * 100:0}\" b=\"{(bold ? 1 : 0)}\" i=\"{(italic ? 1 : 0)}\" u=\"none\" strike=\"noStrike\" cap=\"none\" baseline=\"0\"><a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill></a:rPr>");
}

/// <summary>How light a color looks, and colors for white paper.</summary>
internal static class Light
{
    /// <summary>Relative luminance, 0 … 1.</summary>
    public static double Of(Color c) => 0.2126 * Linear(c.R) + 0.7152 * Linear(c.G) + 0.0722 * Linear(c.B);

    private static double Linear(byte v) => v <= 10 ? v / 255.0 / 12.92 : Math.Pow((v / 255.0 + 0.055) / 1.055, 2.4);

    /// <summary>1 (the same) … 21 (black on white).</summary>
    public static double Contrast(double a, double b) => (Math.Max(a, b) + 0.05) / (Math.Min(a, b) + 0.05);

    /// <summary>What a printer without colors makes of it.</summary>
    public static byte Gray(Color c) => (byte)Math.Round(0.299 * c.R + 0.587 * c.G + 0.114 * c.B);

    /// <summary>The same hue, dark enough to be read on white: at least 4.5 : 1.</summary>
    public static Color Darkened(Color c, double contrast = 4.5)
    {
        // grays turn over (white becomes black), colors only lose their light
        int most = Math.Max(c.R, Math.Max(c.G, c.B)), least = Math.Min(c.R, Math.Min(c.G, c.B));
        if (most - least < 24)
        {
            var g = (byte)Math.Clamp(255 - (most + least) / 2, 0, 90);
            return Color.FromArgb(c.A, g, g, g);
        }
        // pale colors get some strength back, or they would end up as a dirty gray
        var k = most == least ? 0 : Math.Min(1, 0.45 * most / Math.Max(1, most - least)) * least / most;
        double r = c.R - k * least, green = c.G - k * least, b = c.B - k * least;
        for (var f = 1.0; f > 0.02; f *= 0.93)
        {
            var d = Color.FromArgb(c.A, (byte)(r * f), (byte)(green * f), (byte)(b * f));
            if (Contrast(Of(d), 1) >= contrast) return d;
        }
        return Color.FromArgb(c.A, 0, 0, 0);
    }
}
