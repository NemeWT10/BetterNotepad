using System.Globalization;
using BetterNotepad.Office;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>Where a shape stands: its box before it is turned, in EMU, degrees clockwise around the middle, mirrored first.</summary>
public readonly record struct OdfBox(long X, long Y, long Width, long Height, double Rotation = 0, bool FlipH = false, bool FlipV = false)
{
    public double WidthPt => Width / Units.EmuPerPoint;
    public double HeightPt => Height / Units.EmuPerPoint;

    /// <summary>From points; sizes are never negative.</summary>
    public static OdfBox Points(double x, double y, double w, double h, double rotation = 0, bool flipH = false, bool flipV = false) =>
        new(Units.PtToEmu(x), Units.PtToEmu(y), Units.PtToEmu(Math.Abs(w)), Units.PtToEmu(Math.Abs(h)), rotation, flipH, flipV);

    public OdfBox Moved(long dx, long dy) => this with { X = X + dx, Y = Y + dy };

    public long Right => X + Width;
    public long Bottom => Y + Height;

    /// <summary>The box around it on the page as it stands there turned.</summary>
    public (long Left, long Top, long Right, long Bottom) Bounds
    {
        get
        {
            var a = Rotation * Math.PI / 180;
            double cos = Math.Abs(Math.Cos(a)), sin = Math.Abs(Math.Sin(a)), w = (Width * cos + Height * sin) / 2, h = (Width * sin + Height * cos) / 2, cx = X + Width / 2.0, cy = Y + Height / 2.0;
            return ((long)Math.Round(cx - w), (long)Math.Round(cy - h), (long)Math.Round(cx + w), (long)Math.Round(cy + h));
        }
    }

    /// <summary>An a:xfrm, or p:xfrm and xdr:xfrm.</summary>
    public string Xml(string element = "a:xfrm", string inside = "")
    {
        var turn = (long)Math.Round((Rotation % 360 + 360) % 360 * 60000) % 21600000;
        return string.Create(CultureInfo.InvariantCulture,
            $"<{element}{(turn == 0 ? "" : $" rot=\"{turn}\"")}{(FlipH ? " flipH=\"1\"" : "")}{(FlipV ? " flipV=\"1\"" : "")}><a:off x=\"{X}\" y=\"{Y}\"/><a:ext cx=\"{Width}\" cy=\"{Height}\"/>{inside}</{element}>");
    }
}

/// <summary>x' = A·x + C·y + E, y' = B·x + D·y + F: what draw:transform adds up to, in points.</summary>
public readonly record struct OdfMatrix(double A, double B, double C, double D, double E, double F)
{
    public static readonly OdfMatrix Identity = new(1, 0, 0, 1, 0, 0);

    public (double X, double Y) Apply(double x, double y) => (A * x + C * y + E, B * x + D * y + F);

    /// <summary>This one first, then <paramref name="n"/>.</summary>
    public OdfMatrix Then(OdfMatrix n) => new(n.A * A + n.C * B, n.B * A + n.D * B, n.A * C + n.C * D, n.B * C + n.D * D, n.A * E + n.C * F + n.E, n.B * E + n.D * F + n.F);

    /// <summary>
    /// "rotate (0.5) translate (3cm 4cm)": the steps are done from left to right. Positive angles turn against the clock, unlike in SVG: that is
    /// how all programs write it.
    /// </summary>
    public static OdfMatrix Parse(string? text)
    {
        var m = Identity;
        for (var at = 0; text is not null && at < text.Length;)
        {
            var open = text.IndexOf('(', at);
            var close = open < 0 ? -1 : text.IndexOf(')', open);
            if (close < 0) break;
            var name = text[at..open].Trim(' ', ',', '\t', '\r', '\n');
            var args = text[(open + 1)..close].Split([' ', ',', '\t', '\r', '\n'], StringSplitOptions.RemoveEmptyEntries);
            double Length(int i) => i < args.Length ? OdfUnits.Points(args[i]) ?? OdfUnits.Number(args[i]) ?? 0 : 0;
            double Angle(int i) => i < args.Length ? args[i].Any(char.IsAsciiLetter) && OdfUnits.Number(args[i]) is null ? (OdfUnits.Degrees(args[i]) ?? 0) * Math.PI / 180 : OdfUnits.Number(args[i]) ?? 0 : 0;
            double Factor(int i, double missing) => i < args.Length ? OdfUnits.Number(args[i]) ?? missing : missing;
            var next = name switch
            {
                "translate" or "translateX" => new OdfMatrix(1, 0, 0, 1, Length(0), Length(1)),
                "translateY" => new OdfMatrix(1, 0, 0, 1, 0, Length(0)),
                "rotate" => new OdfMatrix(Math.Cos(Angle(0)), -Math.Sin(Angle(0)), Math.Sin(Angle(0)), Math.Cos(Angle(0)), 0, 0),
                "scale" => new OdfMatrix(Factor(0, 1), 0, 0, Factor(1, Factor(0, 1)), 0, 0),
                "skewX" => new OdfMatrix(1, 0, Math.Tan(Angle(0)), 1, 0, 0),
                "skewY" => new OdfMatrix(1, Math.Tan(Angle(0)), 0, 1, 0, 0),
                "matrix" => new OdfMatrix(Factor(0, 1), Factor(1, 0), Factor(2, 0), Factor(3, 1), Length(4), Length(5)),
                _ => Identity,
            };
            m = m.Then(next);
            at = close + 1;
        }
        return double.IsFinite(m.A + m.B + m.C + m.D + m.E + m.F) ? m : Identity;
    }

    /// <summary>The turned and mirrored box a rectangle becomes; a slant is left out (<see cref="IsSlanted"/>).</summary>
    public OdfBox Box(double x, double y, double w, double h)
    {
        double sx = Math.Sqrt(A * A + B * B), det = A * D - B * C;
        var (cx, cy) = Apply(x + w / 2, y + h / 2);
        if (sx < 1e-9) return OdfBox.Points(cx - w / 2, cy - h / 2, w, h);
        var angle = Math.Atan2(B, A) * 180 / Math.PI;
        // what comes out of sine and cosine is not quite round
        if (Math.Abs(angle - Math.Round(angle)) < 1e-3) angle = Math.Round(angle);
        double nw = w * sx, nh = h * Math.Abs(det) / sx;
        return OdfBox.Points(cx - nw / 2, cy - nh / 2, nw, nh, (angle + 360) % 360, false, det < 0);
    }

    public bool IsSlanted => Math.Abs(A * C + B * D) > 1e-3 * Math.Max(1e-9, Math.Abs(A * D - B * C));
}
