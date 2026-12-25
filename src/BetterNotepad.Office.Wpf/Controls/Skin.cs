using System.Windows;
using System.Windows.Media;

namespace BetterNotepad.Office.Wpf.Controls;

/// <summary>
/// The theme's brushes the ribbon and its popups paint with, read once per theme and handed down the tree as one inherited value:
/// self-drawn elements need no resource lookups of their own, and a theme switch repaints all of them.
/// </summary>
public sealed class Skin
{
    private static readonly Dictionary<string, Color> Defaults = new()
    {
        ["Text"] = C(0xFFEEF0F7), ["TextDim"] = C(0xFFA2A8B8), ["TextFaint"] = C(0xFF6A7185), ["Accent"] = C(0xFF7C5CFF), ["AccentOnPaper"] = C(0xFF7C5CFF), ["AccentText"] = C(0xFFB39DFF), ["AccentSoft"] = C(0x2E7C5CFF),
        ["OnAccent"] = C(0xFFFFFFFF), ["AccentFill"] = C(0xFF7C5CFF), ["AccentGradientH"] = C(0xFF7C5CFF), ["TabActive"] = C(0xFF12141C), ["Bg"] = C(0xFF0F1117), ["BgAlt"] = C(0xFF0B0D12),
        ["Surface"] = C(0xFF161922), ["SurfaceHover"] = C(0xFF1E2230), ["Border"] = C(0xFF252A37), ["BorderStrong"] = C(0xFF353B4D), ["Panel"] = C(0xEB141722), ["PanelBorder"] = C(0x2EFFFFFF),
        ["PanelHover"] = C(0x1CFFFFFF), ["PanelPressed"] = C(0x2AFFFFFF), ["PanelSeparator"] = C(0x22FFFFFF), ["Success"] = C(0xFF34D399), ["Danger"] = C(0xFFF43F5E), ["Warning"] = C(0xFFFBBF24), ["Info"] = C(0xFF60A5FA),
    };

    private readonly Dictionary<(Brush Brush, double Width), Pen> _pens = [];
    private readonly Brush _accentOnPaper;
    private Skin? _onPaper;

    private Skin(Func<string, Brush> brush, Color shadow)
    {
        Text = brush("Text");
        Dim = brush("TextDim");
        Faint = brush("TextFaint");
        Accent = brush("Accent");
        _accentOnPaper = brush("AccentOnPaper");
        AccentText = brush("AccentText");
        AccentSoft = brush("AccentSoft");
        OnAccent = brush("OnAccent");
        AccentFill = brush("AccentFill");
        AccentLine = brush("AccentGradientH");
        Strip = brush("TabActive");
        Desk = brush("Bg");
        Field = brush("BgAlt");
        Surface = brush("Surface");
        SurfaceHover = brush("SurfaceHover");
        Border = brush("Border");
        BorderStrong = brush("BorderStrong");
        Panel = brush("Panel");
        PanelBorder = brush("PanelBorder");
        Hover = brush("PanelHover");
        Pressed = brush("PanelPressed");
        Separator = brush("PanelSeparator");
        Success = brush("Success");
        Danger = brush("Danger");
        Warning = brush("Warning");
        Info = brush("Info");
        Shadow = shadow;
        IsDark = ColorOf(Text) is var t && 0.299 * t.R + 0.587 * t.G + 0.114 * t.B > 128;
    }

    /// <summary>Used until an element is in a tree with a skin (measuring in tests, a control shown alone).</summary>
    public static Skin Fallback { get; } = Plain();

    /// <summary>A skin of its own for work on another thread (pens are made as needed, without a lock).</summary>
    internal static Skin Plain() => new(static k => Solid(Defaults[k]), Colors.Black);

    public Brush Text { get; }
    public Brush Dim { get; }
    public Brush Faint { get; }
    public Brush Accent { get; private set; }
    public Brush AccentText { get; }
    public Brush AccentSoft { get; private set; }
    public Brush OnAccent { get; }
    public Brush AccentFill { get; }
    public Brush AccentLine { get; }

    /// <summary>The ribbon's own ground: the color of the active document tab, so the tab and its ribbon are one surface.</summary>
    public Brush Strip { get; }
    public Brush Desk { get; }
    public Brush Field { get; }
    public Brush Surface { get; }
    public Brush SurfaceHover { get; }
    public Brush Border { get; }
    public Brush BorderStrong { get; }
    public Brush Panel { get; }
    public Brush PanelBorder { get; }

    /// <summary>Translucent, so it works on the strip and on panels alike.</summary>
    public Brush Hover { get; }
    public Brush Pressed { get; }
    public Brush Separator { get; }
    public Brush Success { get; }
    public Brush Danger { get; }
    public Brush Warning { get; }
    public Brush Info { get; }
    public Color Shadow { get; }
    public bool IsDark { get; }

    /// <summary>
    /// The skin for what is drawn over a page: on light paper the accent is the one that shows there (a white accent would vanish on white).
    /// </summary>
    public Skin On(Color paper) => 0.299 * paper.R + 0.587 * paper.G + 0.114 * paper.B < 128 ? this : OnAny;

    /// <summary>The skin for what is drawn over a ground of any color, light or dark: a slide, a picture.</summary>
    public Skin OnAny => _onPaper ??= Paper();

    private Skin Paper()
    {
        var s = (Skin)MemberwiseClone();
        s.Accent = _accentOnPaper;
        var c = ColorOf(_accentOnPaper);
        s.AccentSoft = Solid(Color.FromArgb(0x2E, c.R, c.G, c.B));
        return s._onPaper = s;
    }

    /// <summary>A shadow that is right on a dark ground looks dirty on a light one.</summary>
    public double ShadowOpacity => IsDark ? 0.4 : 0.2;

    public static readonly DependencyProperty Property = DependencyProperty.RegisterAttached("Skin", typeof(Skin), typeof(Skin),
        new FrameworkPropertyMetadata(null, FrameworkPropertyMetadataOptions.Inherits | FrameworkPropertyMetadataOptions.AffectsRender));

    // one resource reference per root is enough to hear of a theme switch: the app swaps all brushes in one dictionary
    private static readonly DependencyProperty WatchProperty = DependencyProperty.RegisterAttached("Watch", typeof(object), typeof(Skin), new PropertyMetadata(null, static (d, _) =>
    {
        if (d is FrameworkElement el) el.SetValue(Property, Load(el));
    }));

    public static Skin Of(DependencyObject d) => (Skin?)d.GetValue(Property) ?? Fallback;

    /// <summary>Makes an element (and everything below it) follow the theme.</summary>
    public static void Follow(FrameworkElement root)
    {
        root.SetValue(Property, Load(root));
        root.SetResourceReference(WatchProperty, "Brush.Text");
    }

    private static Skin Load(FrameworkElement el) => new(k => el.TryFindResource("Brush." + k) as Brush ?? Solid(Defaults[k]), el.TryFindResource("Color.Shadow") is Color c ? c : Colors.Black);

    /// <summary>A frozen round-capped pen, kept for the life of the skin.</summary>
    public Pen Pen(Brush brush, double width)
    {
        if (_pens.TryGetValue((brush, width), out var pen)) return pen;
        pen = new Pen(brush, width) { StartLineCap = PenLineCap.Round, EndLineCap = PenLineCap.Round, LineJoin = PenLineJoin.Round };
        pen.Freeze();
        return _pens[(brush, width)] = pen;
    }

    public static Color ColorOf(Brush b) => b switch
    {
        SolidColorBrush s => s.Color,
        GradientBrush { GradientStops.Count: > 0 } g => g.GradientStops[0].Color,
        _ => Colors.Gray,
    };

    public static SolidColorBrush Solid(Color c)
    {
        var b = new SolidColorBrush(c);
        b.Freeze();
        return b;
    }

    private static Color C(uint argb) => Color.FromArgb((byte)(argb >> 24), (byte)(argb >> 16), (byte)(argb >> 8), (byte)argb);
}
