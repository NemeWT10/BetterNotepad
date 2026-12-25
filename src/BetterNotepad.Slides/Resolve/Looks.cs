using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Resolve;

/// <summary>What a stretch of text looks like after all inheritance: real fonts, points, colors. Shared between equal stretches.</summary>
public sealed record RunLook
{
    public required string Latin { get; init; }
    /// <summary>"+mn-lt" or "+mj-lt" when <see cref="Latin"/> comes from the theme.</summary>
    public string? ThemeFont { get; init; }
    /// <summary>For East Asian and complex scripts; null = the document names none, take a fallback.</summary>
    public string? EastAsian { get; init; }
    public string? Complex { get; init; }
    public string? Symbol { get; init; }
    /// <summary>Its font comes from the theme's fonts for headings: those of other scripts too.</summary>
    public bool IsMajor => ThemeFont?.StartsWith("+mj", StringComparison.Ordinal) ?? false;
    /// <summary>Points, before the shape's font scale.</summary>
    public double Size { get; init; } = 18;
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    /// <summary>"none", "sng", "dbl", "heavy", "dotted", "dash", "wavy"….</summary>
    public string Underline { get; init; } = "none";
    /// <summary>"noStrike", "sngStrike", "dblStrike".</summary>
    public string Strike { get; init; } = "noStrike";
    /// <summary>"none", "all", "small".</summary>
    public string Caps { get; init; } = "none";
    /// <summary>Raised (+) or lowered (−) as a share of the font size; such text is also drawn smaller.</summary>
    public double Baseline { get; init; }
    public double Spacing { get; init; }
    /// <summary>Pairs are kerned from this size on; null = never.</summary>
    public double? Kerning { get; init; }
    public string? Language { get; init; }
    public required Fill Fill { get; init; }
    /// <summary>What the text of a link would be filled with if it were none: its bullet keeps that. Null for other text.</summary>
    public Fill? OwnFill { get; init; }
    /// <summary>A line around the letters.</summary>
    public LineLook Outline { get; init; } = LineLook.None;
    public ShadowLook? Shadow { get; init; }
    /// <summary>a:effectLst: glow, reflection….</summary>
    public XElem? Effects { get; init; }
    public Rgba? Highlight { get; init; }
    /// <summary>The underline's own color or line; null = as the text.</summary>
    public Fill? UnderlineFill { get; init; }
    public LineLook? UnderlineLine { get; init; }
    public LinkTarget? Click { get; init; }
    public LinkTarget? Hover { get; init; }

    /// <summary>One color for what can only have one (a caret, a bullet).</summary>
    public Rgba Color => Fill switch { SolidFill s => s.Color, GradientFill { Stops.Count: > 0 } g => g.Stops[0].Color, PatternFill p => p.Foreground, _ => new Rgba(0) };
}

/// <summary>How large a bullet is: a share of the text's size, or points.</summary>
public readonly record struct BulletSize(double Value, bool IsShare)
{
    public static readonly BulletSize AsText = new(1, true);
}

/// <summary>A paragraph's arrangement after all inheritance; measures in points.</summary>
public sealed record ParaLook
{
    public int Level { get; init; }
    public TextAlign Align { get; init; }
    public bool RightToLeft { get; init; }
    public double MarginLeft { get; init; }
    public double MarginRight { get; init; }
    /// <summary>First line against the margin; negative = hanging, the bullet stands there.</summary>
    public double Indent { get; init; }
    public TextSpacing LineSpacing { get; init; } = TextSpacing.Share(1);
    public TextSpacing Before { get; init; } = TextSpacing.Share(0);
    public TextSpacing After { get; init; } = TextSpacing.Share(0);
    public IReadOnlyList<TabStop> Tabs { get; init; } = [];
    public double DefaultTab { get; init; } = 72;
    /// <summary>"auto", "t", "ctr", "base", "b".</summary>
    public string FontAlign { get; init; } = "auto";
    public bool BreakLatinWords { get; init; }
    public bool BreakEastAsian { get; init; } = true;
    public bool HangingPunctuation { get; init; }

    public Bullet Bullet { get; init; } = Bullet.None;
    /// <summary>Null = the font of the paragraph's first text.</summary>
    public string? BulletFont { get; init; }
    /// <summary>Null = the color of the paragraph's first text.</summary>
    public Rgba? BulletColor { get; init; }
    public BulletSize BulletSize { get; init; } = BulletSize.AsText;
}

/// <summary>How the text stands in its shape after all inheritance; measures in points.</summary>
public sealed record BodyLook
{
    public double Left { get; init; } = 7.2;
    public double Top { get; init; } = 3.6;
    public double Right { get; init; } = 7.2;
    public double Bottom { get; init; } = 3.6;
    /// <summary>"t", "ctr", "b", "just", "dist".</summary>
    public string Anchor { get; init; } = "t";
    /// <summary>The text's block as a whole stands in the middle across.</summary>
    public bool AnchorCenter { get; init; }
    /// <summary>Lines end at the shape's edge; else only at line breaks.</summary>
    public bool Wrap { get; init; } = true;
    /// <summary>"horz", "vert" (turned right), "vert270" (turned left), "wordArtVert", "eaVert", "mongolianVert", "wordArtVertRtl".</summary>
    public string Direction { get; init; } = "horz";
    /// <summary>Degrees, besides the shape's own turn.</summary>
    public double Rotation { get; init; }
    /// <summary>The text stays upright when the shape is turned.</summary>
    public bool Upright { get; init; }
    public int Columns { get; init; } = 1;
    public double ColumnGap { get; init; }
    public bool ColumnsRightToLeft { get; init; }
    public AutofitKind Autofit { get; init; }
    /// <summary>The saved scale of all font sizes (1 = 100 %).</summary>
    public double FontScale { get; init; } = 1;
    /// <summary>What is taken off line and paragraph spacing (0.2 = 20 % points less).</summary>
    public double SpacingReduction { get; init; }
    /// <summary>"overflow", "ellipsis", "clip".</summary>
    public string VerticalOverflow { get; init; } = "overflow";
    public string HorizontalOverflow { get; init; } = "overflow";
    /// <summary>Space before the first and after the last paragraph counts.</summary>
    public bool KeepsOuterSpacing { get; init; }
    /// <summary>a:prstTxWarp when the text is bent or stretched (WordArt).</summary>
    public XElem? Warp { get; init; }
    /// <summary>a:scene3d or a:sp3d of the text: not drawn in depth.</summary>
    public bool Has3D { get; init; }
}

/// <summary>Everything about a shape's look except its text.</summary>
/// <param name="FillPart">The part a picture fill's relationship belongs to (the slide, its layout, its master or the theme).</param>
/// <param name="Effects">The a:effectLst that counts: glow, soft edges, reflection, shadows.</param>
public sealed record PageShapeLook(ShapeBox Box, ShapeGeometry Geometry, IReadOnlyDictionary<string, double> Adjusts, string? Preset, Fill Fill, string FillPart, LineLook Line, ShadowLook? Shadow, XElem? Effects)
{
    /// <summary>What a:phClr means in <see cref="Effects"/>, <see cref="Scene"/> and <see cref="Depth"/> when they come from the theme.</summary>
    public Rgba? EffectColor { get; init; }

    /// <summary>a:scene3d: camera and light.</summary>
    public XElem? Scene { get; init; }

    /// <summary>a:sp3d: bevels, depth, material.</summary>
    public XElem? Depth { get; init; }

    /// <summary>The look in the form the drawing code of all Office kinds takes.</summary>
    public ShapeLook ToShapeLook(Rgba? textColor = null) => new(Fill, Line, Shadow, textColor);
}

/// <summary>What a page is painted with; <paramref name="Part"/> is where a picture's relationship belongs to.</summary>
public sealed record BackgroundLook(Fill Fill, string Part);

/// <summary>A shape of the layout or master that shows behind the page's own.</summary>
public readonly record struct BackdropShape(SlidePage Page, Shape Shape);

/// <summary>A cell's look: fill, room around the text, where the text stands.</summary>
public sealed record CellLook(Fill Fill, BodyLook Body, TextStyles Styles, LineLook? DiagonalDown, LineLook? DiagonalUp);
