using System.Windows;
using System.Windows.Media;
using BetterNotepad.UI.Themes;

namespace BetterNotepad.Office.Tests.WordViews;

/// <summary>Color.* / Brush.* resources as ThemeManager.Build makes them from the palettes of the app: the libraries render here exactly as there.</summary>
internal static class TestTheme
{
    private static Color A(Color c, byte a) => Color.FromArgb(a, c.R, c.G, c.B);

    private static Color Blend(Color a, Color b, double t)
    {
        byte L(byte x, byte y) => (byte)Math.Round(x + (y - x) * t);
        return Color.FromArgb(L(a.A, b.A), L(a.R, b.R), L(a.G, b.G), L(a.B, b.B));
    }

    public static ResourceDictionary Aurora() => Of(Palettes.Aurora);

    public static ResourceDictionary Daylight() => Of(Palettes.Daylight);

    public static ResourceDictionary Of(ThemePalette p)
    {
        var d = new ResourceDictionary();

        void C(string name, Color c)
        {
            d["Color." + name] = c;
            var b = new SolidColorBrush(c);
            b.Freeze();
            d["Brush." + name] = b;
        }

        C("Accent", p.Accent); C("Accent2", p.Accent2); C("AccentOnPaper", p.AccentOnPaper); C("Glow", p.Glow); C("Shadow", p.Shadow); C("AccentSoft", p.AccentSoft); C("AccentGlow", p.AccentGlow); C("OnAccent", p.OnAccent); C("AccentText", p.Caret);
        C("Bg", p.Bg); C("BgAlt", p.BgAlt); C("Surface", p.Surface); C("SurfaceHover", p.SurfaceHover); C("SurfacePressed", p.SurfacePressed);
        C("Border", p.Border); C("BorderStrong", p.BorderStrong); C("Text", p.Text); C("TextDim", p.TextDim); C("TextFaint", p.TextFaint);
        C("Panel", p.Panel); C("PanelBorder", p.PanelBorder); C("PanelText", p.PanelText); C("PanelTextDim", p.PanelTextDim); C("PanelHover", p.PanelHover); C("PanelPressed", p.PanelPressed); C("PanelSeparator", p.PanelSeparator); C("Dim", p.Dim);
        C("Success", p.Success); C("Danger", p.Danger); C("Warning", p.Warning); C("Info", p.Info); C("ToggleOff", p.ToggleOff);
        C("TabActive", p.TabActive); C("Editor.Bg", p.EditorBg); C("Editor.Text", p.EditorText); C("Editor.Selection", p.Selection); C("Editor.SelectionInactive", p.SelectionInactive);
        C("Editor.CurrentLine", p.CurrentLine); C("Editor.LineNumber", p.LineNumber); C("Editor.LineNumberActive", p.LineNumberActive); C("Editor.FindMatch", p.FindMatch);

        d["Theme.IsDark"] = p.IsDark;
        d["Shadow.Opacity"] = p.IsDark ? 0.45 : 0.16;
        d["Brush.AccentGradient"] = Gradient(p.AccentGradient, new Point(0, 0), new Point(1, 1));
        d["Brush.AccentGradientH"] = Gradient(p.AccentGradient, new Point(0, 0.5), new Point(1, 0.5));
        d["Brush.AccentFill"] = Gradient(p.AccentGradient, new Point(0, 0), new Point(1, 1));

        C("TabHover", p.IsDark ? A(Colors.White, 0x0E) : A(p.Shadow, 0x0C));
        C("SuccessSoft", A(p.Success, 0x26));
        C("DangerSoft", A(p.Danger, 0x26));
        C("WarningSoft", A(p.Warning, 0x26));
        C("InfoSoft", A(p.Info, 0x26));

        C("Md.CodeBg", Blend(p.EditorBg, p.Text, p.IsDark ? 0.045 : 0.035));
        C("Md.QuoteBar", p.Accent);
        C("Md.TableHeader", Blend(p.EditorBg, p.Text, p.IsDark ? 0.06 : 0.045));
        C("Md.TableStripe", Blend(p.EditorBg, p.Text, p.IsDark ? 0.025 : 0.018));
        return d;
    }

    private static LinearGradientBrush Gradient(Color[] stops, Point start, Point end)
    {
        var g = new LinearGradientBrush { StartPoint = start, EndPoint = end };
        for (var i = 0; i < stops.Length; i++) g.GradientStops.Add(new GradientStop(stops[i], (double)i / (stops.Length - 1)));
        g.Freeze();
        return g;
    }
}
