using System.Windows;
using System.Windows.Media;
using BetterNotepad.UI.Themes;

namespace BetterNotepad.Ui.Sample;

/// <summary>Color.* / Brush.* resources of any of the app's five themes, made from its own palettes the way ThemeManager.Build does.</summary>
internal static class AppTheme
{
    public static readonly string[] Ids = ["aurora", "graphite", "daylight", "neon", "sunset"];

    public static void Use(string id)
    {
        var res = Application.Current.Resources.MergedDictionaries;
        res.Clear();
        res.Add(Build(Palettes.ById(id)));
    }

    public static ResourceDictionary Build(ThemePalette p)
    {
        var d = new ResourceDictionary { ["Color.Shadow"] = p.Shadow, ["Theme.IsDark"] = p.IsDark };
        foreach (var prop in typeof(ThemePalette).GetProperties())
            if (prop.PropertyType == typeof(Color)) C(prop.Name, (Color)prop.GetValue(p)!);
        C("AccentText", p.Caret);
        d["Brush.AccentGradient"] = Gradient(p.AccentGradient, new Point(1, 1));
        d["Brush.AccentGradientH"] = Gradient(p.AccentGradient, new Point(1, 0));
        var toward = Luminance(p.OnAccent) > 0.5 ? Colors.Black : Colors.White;
        d["Brush.AccentFill"] = Gradient([.. p.AccentGradient.Select(stop =>
        {
            var c = stop;
            for (var t = 0.06; t <= 0.6 && Contrast(p.OnAccent, c) < 3.2; t += 0.06) c = Blend(stop, toward, t);
            return c;
        })], new Point(1, 1));
        return d;

        void C(string name, Color c)
        {
            d["Color." + name] = c;
            var b = new SolidColorBrush(c);
            b.Freeze();
            d["Brush." + name] = b;
        }
    }

    private static LinearGradientBrush Gradient(Color[] stops, Point end)
    {
        var g = new LinearGradientBrush { StartPoint = new Point(0, 0), EndPoint = end };
        for (var i = 0; i < stops.Length; i++) g.GradientStops.Add(new GradientStop(stops[i], (double)i / (stops.Length - 1)));
        g.Freeze();
        return g;
    }

    private static Color Blend(Color a, Color b, double t) => Color.FromRgb((byte)(a.R + (b.R - a.R) * t), (byte)(a.G + (b.G - a.G) * t), (byte)(a.B + (b.B - a.B) * t));

    private static double Luminance(Color c)
    {
        static double L(byte v) => v / 255.0 is var x && x <= 0.03928 ? x / 12.92 : Math.Pow((x + 0.055) / 1.055, 2.4);
        return 0.2126 * L(c.R) + 0.7152 * L(c.G) + 0.0722 * L(c.B);
    }

    private static double Contrast(Color a, Color b) => (Math.Max(Luminance(a), Luminance(b)) + 0.05) / (Math.Min(Luminance(a), Luminance(b)) + 0.05);
}
