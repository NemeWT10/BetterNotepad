using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Slides.Editing;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Wpf.View;

// The forms for font, paragraph and list, and text that is drawn like a picture (WordArt).
public sealed partial class SlidesView
{
    private static readonly string[] Underlines = ["none", "sng", "dbl", "heavy", "dotted", "dash", "wavy"];

    private double _artWidth = 1;

    private void ConnectTextForms()
    {
        Open("slides.font.dialog", AskFont, () => HasText);
        Open("slides.paragraph.dialog", AskParagraph, () => HasText);
        Open("slides.list.dialog", AskList, () => HasText);
        Switch("slides.shadow", () => Editor.Format(new TextFormat { Effects = new EffectSpec { Shadow = HasTextShadow ? ShadowSpec.None : ShadowOf("bottomRight") } }), () => HasTextShadow, () => HasText);

        Set<string>("slides.wordart.style", v => Editor.Format(ArtOf(v)), can: () => HasText);
        Set<string>("slides.wordart.insert", v => Editor.Group(SlideEditKind.Insert, () =>
        {
            var size = _surface.Geometry.Page;
            var id = Editor.AddTextBox(BoxOf(new System.Windows.Rect(size.Width * 0.2, size.Height * 0.4, size.Width * 0.6, 0)));
            Editor.TypeText(Labels["wordart.text"]);
            SelectShapes([id]);
            Editor.Format(ArtOf(v) with { Size = 54, Bold = true });
            Editor.FormatParagraphs(new ParagraphFormat { Align = TextAlign.Center });
        }), can: () => Front is not null);
        Act("slides.wordart.clear", () => Editor.Format(new TextFormat { Fill = FillSpec.Of(new ObjectColor(null, "tx1")), Outline = LineSpec.None, Effects = EffectSpec.None }), () => HasText);
        Set<RibbonColor>("slides.wordart.fill", v => Editor.Format(new TextFormat { Fill = IsNone(v) ? FillSpec.None : FillSpec.Of(ToObject(v)) }), () => Format.Color is { } x ? new RibbonColor(x) : null, () => HasText);
        Set<RibbonColor>("slides.wordart.outline", v => Editor.Format(new TextFormat { Outline = IsNone(v) ? LineSpec.None : new LineSpec { Fill = FillSpec.Of(ToObject(v)), Width = _artWidth } }), can: () => HasText);
        Set<double>("slides.wordart.outline.width", v => Editor.Format(new TextFormat { Outline = new LineSpec { Width = _artWidth = v } }), () => _artWidth, () => HasText);
        Set<string>("slides.wordart.outline.dash", v => Editor.Format(new TextFormat { Outline = new LineSpec { Dash = v } }), can: () => HasText);
        Set<string>("slides.wordart.shadow", v => Editor.Format(new TextFormat { Effects = new EffectSpec { Shadow = ShadowOf(v) } }), can: () => HasText);
        Set<string>("slides.wordart.reflection", v => Editor.Format(new TextFormat { Effects = new EffectSpec { Reflection = ReflectionOf(v) } }), can: () => HasText);
        Set<string>("slides.wordart.glow", v => Editor.Format(new TextFormat { Effects = new EffectSpec { Glow = GlowOf(v) } }), can: () => HasText);
    }

    /// <summary>The letters at the caret (or the first ones of the selected shape) have a shadow.</summary>
    private bool HasTextShadow
    {
        get
        {
            var text = Editor.Selection.Text?.Text ?? (OnlyShape is AutoShape { Text: not null } s && Front is { } page ? new TextRef(page.Part, s.Id) : (TextRef?)null);
            if (text is not { } t || Editor.TextOf(t) is not { Paragraphs: [var first, ..] } body) return false;
            var p = Editor.Selection.Text is { } at && at.Start.Paragraph < body.Paragraphs.Length ? body.Paragraphs[at.Start.Paragraph] : first;
            return Editor.StylesOf(t).Of(p, p.TypingProps(Editor.Selection.Text?.Start.Offset ?? 0)).Shadow is not null;
        }
    }

    /// <summary>A look of the gallery as formatting: "solid.accent1", "outline.accent2", "gradient.accent6". The old built-in ones come close in color and line.</summary>
    internal TextFormat ArtOf(string value)
    {
        var dot = value.IndexOf('.');
        var (kind, slot) = (value[..dot], value[(dot + 1)..]);
        if (kind == "classic")
        {
            var look = _galleries?.Of("slides.wordart.style")?.FirstOrDefault(x => (string)x.Value == value)?.Look as WordArtLook;
            return new TextFormat
            {
                Fill = look is not null && SpecOf(look.Fill) is { } f ? f : FillSpec.Of(new ObjectColor(null, "accent1")),
                Outline = look?.Line is { Fill: SolidFill line } l ? new LineSpec { Fill = FillSpec.Of(Named(line.Color)), Width = l.Width } : LineSpec.None,
                Effects = EffectSpec.None with { Shadow = look?.Shadow is not null ? ShadowOf("bottomRight") : ShadowSpec.None }, Caps = SlidesLooks.WordArtLetters(value).Capitals ? "all" : "none", Spacing = SlidesLooks.WordArtLetters(value).Spacing / 100.0,
            };
        }
        var color = new ObjectColor(ThemeHere.Color(slot), slot);
        return new TextFormat
        {
            Fill = kind switch { "outline" => FillSpec.Of(new ObjectColor(null, "bg1")), "gradient" => GradientOf("light.down", color), _ => FillSpec.Of(color) },
            Outline = kind == "outline" ? new LineSpec { Fill = FillSpec.Of(color), Width = 1 } : LineSpec.None, Effects = EffectSpec.None with { Shadow = kind == "gradient" ? ShadowSpec.None : ShadowOf("bottomRight") },
        };
    }

    // ───────────── forms ─────────────

    private void AskFont()
    {
        var now = Format;
        int Index(string[] list, string? v) => v is null ? -1 : Array.IndexOf(list, v);
        string[] caps = ["none", "small", "all"];
        var script = now.Baseline switch { > 0 => 1, < 0 => 2, 0 => 0, _ => -1 };
        OpenForm(new FormSpec(Labels["font.title"],
        [
            new FormText("font", Labels["font.name"], now.Font ?? ""), new FormNumber("size", Labels["font.size"], now.Size ?? 18, RibbonUnit.Points, 1, 4000), new FormNumber("spacing", Labels["font.spacing"], now.Spacing ?? 0, RibbonUnit.Points, -20, 100),
            new FormChoice("underline", Labels["font.underline"], [.. Underlines.Select(u => Labels["underline." + u])], Index(Underlines, now.Underline)), new FormChoice("script", Labels["font.script"], [Labels["font.script.none"], Labels["font.script.up"], Labels["font.script.down"]], script),
            new FormChoice("caps", Labels["font.caps"], [Labels["font.caps.none"], Labels["font.caps.small"], Labels["font.caps.all"]], Index(caps, now.Caps)), new FormCheck("double", Labels["font.strike2"], now.Strike == "dblStrike"),
        ], Labels["ok"], v =>
        {
            int underline = (int)v["underline"], cap = (int)v["caps"], place = (int)v["script"];
            // only what was changed: a selection with several looks keeps them
            string font = ((string)v["font"]).Trim();
            double size = (double)v["size"], spacing = (double)v["spacing"];
            var twice = (bool)v["double"];
            Edit(() => Editor.Format(new TextFormat
            {
                Font = font.Length > 0 && font != now.Font ? font : null, Size = size != (now.Size ?? 18) ? size : null, Spacing = spacing != (now.Spacing ?? 0) ? spacing : null, Underline = underline >= 0 && Underlines[underline] != now.Underline ? Underlines[underline] : null,
                Baseline = place >= 0 && place != script ? place switch { 1 => 0.3, 2 => -0.25, _ => 0 } : null, Caps = cap >= 0 && caps[cap] != now.Caps ? caps[cap] : null, Strike = twice != (now.Strike == "dblStrike") ? twice ? "dblStrike" : "noStrike" : null,
            }));
        }));
    }

    private void AskParagraph()
    {
        var now = Format;
        var text = Editor.Selection.Text?.Text ?? (OnlyShape is AutoShape { Text: not null } s && Front is { } page ? new TextRef(page.Part, s.Id) : (TextRef?)null);
        var look = text is { } t && Editor.TextOf(t) is { } body && body.Paragraphs.ElementAtOrDefault(Editor.Selection.Text?.Start.Paragraph ?? 0) is { } p ? Editor.StylesOf(t).Of(p) : null;
        TextAlign[] aligns = [TextAlign.Left, TextAlign.Center, TextAlign.Right, TextAlign.Justify];
        double left = look?.MarginLeft ?? 0, first = look?.Indent ?? 0, before = now.Before is { IsShare: false } b ? b.Value : 0, after = now.After is { IsShare: false } a ? a.Value : 0;
        var share = now.LineSpacing is not { IsShare: false };
        var spacing = share ? (now.LineSpacing?.Value ?? 1) * 100 : 100;
        OpenForm(new FormSpec(Labels["para.title"],
        [
            new FormChoice("align", Labels["para.align"], [Labels["para.left"], Labels["para.center"], Labels["para.right"], Labels["para.justify"]], now.Align is { } g ? Array.IndexOf(aligns, g) : -1), new FormNumber("left", Labels["para.indent"], left, RibbonUnit.Centimeters, 0, 56),
            new FormNumber("first", Labels["para.first"], first, RibbonUnit.Centimeters, -56, 56), new FormNumber("before", Labels["para.before"], before, RibbonUnit.Points, 0, 1584), new FormNumber("after", Labels["para.after"], after, RibbonUnit.Points, 0, 1584),
            new FormNumber("lines", Labels["para.lines"], spacing, RibbonUnit.Percent, 10, 990),
        ], Labels["ok"], v =>
        {
            double Of(string key) => (double)v[key];
            var align = (int)v["align"];
            Edit(() => Editor.FormatParagraphs(new ParagraphFormat
            {
                Align = align >= 0 && aligns[align] != now.Align ? aligns[align] : null, MarginLeft = Changed(Of("left"), left), Indent = Changed(Of("first"), first), Before = Changed(Of("before"), before) is { } x ? TextSpacing.Points(x) : null,
                After = Changed(Of("after"), after) is { } y ? TextSpacing.Points(y) : null, LineSpacing = Changed(Of("lines"), spacing) is { } z ? TextSpacing.Share(z / 100) : null,
            }));
        }));

        static double? Changed(double now, double was) => Math.Abs(now - was) > 0.005 ? now : null;
    }

    private void AskList()
    {
        var number = Format.Bullet as NumberBullet;
        var own = Format.Bullet as CharBullet;
        OpenForm(new FormSpec(Labels["list.title"],
        [
            new FormChoice("kind", Labels["list.kind"], [Labels["list.char"], Labels["list.number"]], number is null ? 0 : 1), new FormText("char", Labels["list.own"], own?.Char ?? "•"), new FormNumber("start", Labels["list.start"], number?.StartAt ?? 1, RibbonUnit.None, 1, 32767),
            new FormNumber("size", Labels["list.size"], 100, RibbonUnit.Percent, 25, 400),
        ], Labels["ok"], v => Edit(() =>
        {
            var size = (double)v["size"] / 100;
            var character = ((string)v["char"]).Trim();
            Editor.FormatParagraphs(new ParagraphFormat
            {
                Bullet = (int)v["kind"] == 1 ? new BulletFormat((number ?? new NumberBullet("arabicPeriod")) with { StartAt = (int)Math.Round((double)v["start"]) }) { Font = "+mj-lt", Size = size }
                    : new BulletFormat(new CharBullet(character.Length > 0 ? character[..(char.IsSurrogatePair(character, 0) ? 2 : 1)] : "•")) { Font = own is not null && own.Char == character ? null : "Arial", Size = size },
            });
        })));
    }
}
