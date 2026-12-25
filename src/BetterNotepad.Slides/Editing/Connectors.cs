using System.Globalization;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Editing;

/// <summary>Keeps connectors at the shapes they stick to: where their ends are, and the way an elbow or curve takes between them.</summary>
internal static class Connectors
{
    /// <summary>How far an elbow runs straight out of a shape before it turns, EMU.</summary>
    private const double Stub = 228600;

    /// <summary>The end of a connector on the page and the direction it leaves in (degrees clockwise, 0 = right); null = a free end.</summary>
    private readonly record struct End(double X, double Y, double? Angle);

    /// <summary>The connection points of a shape on the page.</summary>
    public static IReadOnlyList<(double X, double Y, double Angle)> SitesOf(SlidePage page, PageResolver look, Shape shape)
    {
        var box = Placement.ToPage(look.BoxOf(shape), page.GroupsAround(shape.Id));
        double w = Units.EmuToPt(box.Width), h = Units.EmuToPt(box.Height);
        IReadOnlyList<ShapeSite> sites;
        if (shape is AutoShape or PictureShape)
        {
            var l = look.LookOf(shape);
            sites = ShapeSites.Of(l.Geometry, l.Preset, w, h, l.Adjusts);
        }
        else sites = ShapeSites.Of("rect", w, h);
        return [.. sites.Select(s =>
        {
            var (x, y, a) = (s.X, s.Y, s.Angle);
            if (box.FlipH) (x, a) = (w - x, 180 - a);
            if (box.FlipV) (y, a) = (h - y, -a);
            var (px, py) = Placement.Turn(box.X + Units.EmuPerPoint * x, box.Y + Units.EmuPerPoint * y, box.CenterX, box.CenterY, box.Rotation);
            return (px, py, ((a + box.Rotation) % 360 + 360) % 360);
        })];
    }

    /// <summary>The ends of a connector as it lies now: its geometry runs from the upper left to the lower right corner of its box.</summary>
    public static ((double X, double Y) Start, (double X, double Y) End) EndsOf(ShapeBox b)
    {
        double left = b.FlipH ? b.Right : b.X, right = b.FlipH ? b.X : b.Right, top = b.FlipV ? b.Bottom : b.Y, bottom = b.FlipV ? b.Y : b.Bottom;
        return (Placement.Turn(left, top, b.CenterX, b.CenterY, b.Rotation), Placement.Turn(right, bottom, b.CenterX, b.CenterY, b.Rotation));
    }

    /// <summary>Lets every connector that sticks to one of these shapes follow it.</summary>
    public static SlidePage Follow(SlidePage page, PageResolver look, IReadOnlySet<int> moved)
    {
        foreach (var c in page.AllShapes().OfType<ConnectorShape>().ToList())
            if ((c.Start is { } s && moved.Contains(s.Shape)) || (c.End is { } e && moved.Contains(e.Shape))) page = Reroute(page, look, c);
        return page;
    }

    /// <summary>Draws one connector anew between its ends.</summary>
    public static SlidePage Reroute(SlidePage page, PageResolver look, ConnectorShape c)
    {
        var groups = page.GroupsAround(c.Id);
        var now = EndsOf(Placement.ToPage(look.BoxOf(c), groups));
        End start = Of(c.Start, now.Start), end = Of(c.End, now.End);
        var adjusts = ShapeGeometry.ReadAdjusts(c.Properties?.Path("a:prstGeom", "a:avLst"));
        var (preset, box, values) = Route(c.Preset, start, end, adjusts);
        page = page.WithShape(c.Id, s =>
        {
            s = Placement.WithBox(s, Placement.FromPage(box, groups));
            return preset == c.Preset && values.Count == adjusts.Count && values.All(v => adjusts.TryGetValue(v.Key, out var a) && a == v.Value) ? s
                : s.Change((e, x) => e.SetOne(x.Child("p:spPr")!, Orders.Geometry, SpecXml.Geometry(preset, values), Orders.ShapeProperties));
        });
        return groups.Count == 0 ? page : Placement.RefitGroups(page, [c.Id]);

        End Of(Glue? glue, (double X, double Y) free)
        {
            if (glue is not { } g || page.Find(g.Shape) is not { } shape) return new End(free.X, free.Y, null);
            var sites = SitesOf(page, look, shape);
            return g.Site >= 0 && g.Site < sites.Count ? new End(sites[g.Site].X, sites[g.Site].Y, sites[g.Site].Angle) : new End(free.X, free.Y, null);
        }
    }

    /// <summary>
    /// The geometry between two ends. Elbows and curves leave a shape straight and reach the other one straight; how many corners that
    /// takes depends on where the ends are and which way they look.
    /// </summary>
    private static (string Preset, ShapeBox Box, IReadOnlyDictionary<string, double> Adjusts) Route(string preset, End start, End end, IReadOnlyDictionary<string, double> adjusts)
    {
        var none = new Dictionary<string, double>();
        double mx = (start.X + end.X) / 2, my = (start.Y + end.Y) / 2;
        var family = preset.StartsWith("bent", StringComparison.Ordinal) ? "bentConnector" : preset.StartsWith("curved", StringComparison.Ordinal) ? "curvedConnector" : null;
        if (family is null) return (preset, Placement.Around(mx, my, Math.Abs(end.X - start.X), Math.Abs(end.Y - start.Y), 0, end.X < start.X, end.Y < start.Y), none);

        // a free end looks towards the other one, so that the simplest way is taken
        var across = Math.Abs(end.X - start.X) >= Math.Abs(end.Y - start.Y);
        double from = start.Angle is { } a ? Quarter(a) : end.Angle is { } b ? Quarter(b + 180) : across ? end.X >= start.X ? 0 : 180 : end.Y >= start.Y ? 90 : 270;
        var to = end.Angle is { } c ? Quarter(c) : Quarter(from + 180);

        // turned so that the start leaves to the right: (x, y) is the other end, look the way it faces
        var (x, y) = Placement.Turn(end.X - start.X, end.Y - start.Y, 0, 0, -from);
        var look = Quarter(to - from);
        double w = Math.Max(Math.Abs(x), 12700), h = Math.Max(Math.Abs(y), 12700), sign = x < 0 ? -1 : 1;
        double Along(double at) => Math.Round(at * sign / w * 100000);
        double Down(double at) => Math.Round(at * (y < 0 ? -1 : 1) / h * 100000);
        string shape;
        IReadOnlyDictionary<string, double> values;
        switch (look)
        {
            case 180 when x >= 2 * Stub || (x > 0 && Math.Abs(y) < 1):
                shape = "3";
                values = adjusts.Count == 1 && preset.EndsWith('3') && adjusts.TryGetValue("adj1", out var kept) && kept is > 0 and < 100000 ? adjusts : One(50000);
                break;
            case 180:
                shape = "5";
                values = new Dictionary<string, double> { ["adj1"] = Along(Stub), ["adj2"] = 50000, ["adj3"] = Along(x - Stub) };
                break;
            case 0:
                shape = "3";
                values = One(Along(Math.Max(x, 0) + Stub));
                break;
            default:
                // the end faces up (270) or down (90): one corner is enough when it lies ahead on that side
                var ahead = look == 270 ? y > 0 : y < 0;
                if (x > 0 && ahead)
                {
                    shape = "2";
                    values = none;
                    break;
                }
                shape = "4";
                var beyond = look == 270 ? Math.Min(y, 0) - Stub : Math.Max(y, 0) + Stub;
                values = new Dictionary<string, double> { ["adj1"] = x > 2 * Stub ? 50000 : Along(Stub), ["adj2"] = Down(beyond) };
                break;
        }
        return (family + shape, Placement.Around(mx, my, w, h, from, x < 0, y < 0), values);

        static Dictionary<string, double> One(double v) => new() { ["adj1"] = v };

        static double Quarter(double angle) => Math.Round(((angle % 360) + 360) % 360 / 90) % 4 * 90;
    }

    /// <summary>The connector with an end tied to a shape, or let go of it.</summary>
    public static Shape WithGlue(Shape connector, bool end, Glue? glue) => connector.Change((e, s) =>
    {
        if (s.Path("p:nvCxnSpPr", "p:cNvCxnSpPr") is not { } n) return;
        var name = end ? "a:endCxn" : "a:stCxn";
        e.Set(n, name, glue is not { } g ? null : string.Create(CultureInfo.InvariantCulture, $"<{name} id=\"{g.Shape}\" idx=\"{g.Site}\"/>"), ["a:cxnSpLocks", "a:stCxn", "a:endCxn", "a:extLst"]);
    });

    /// <summary>Ends that stuck to shapes which are gone stay where they are.</summary>
    public static SlidePage LetGo(SlidePage page, IReadOnlySet<int> gone)
    {
        foreach (var c in page.AllShapes().OfType<ConnectorShape>().ToList())
        {
            if (c.Start is { } s && gone.Contains(s.Shape)) page = page.WithShape(c.Id, static x => WithGlue(x, false, null));
            if (c.End is { } e && gone.Contains(e.Shape)) page = page.WithShape(c.Id, static x => WithGlue(x, true, null));
        }
        return page;
    }
}
