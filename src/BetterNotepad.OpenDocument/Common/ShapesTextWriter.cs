using System.Collections.Immutable;
using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>
/// Text of shapes on its way into an OpenDocument file: a:p → text:p and text:list. Styles only say what differs from the text a shape has from its
/// own style (<see cref="Under"/>), so that a change of that style still reaches it.
/// </summary>
/// <param name="auto">Where the styles of paragraphs, letters and lists go.</param>
public sealed class OdfShapeTextWriter(OdfAutoStyles auto, OdfInk ink)
{
    /// <summary>What a level has already from the style of the shape.</summary>
    public readonly record struct Under(ParaLook Paragraph, RunLook Letters);

    /// <summary>The address a link leads to; null when it cannot be told.</summary>
    public Func<LinkTarget, string?>? Address { get; set; }

    /// <summary>The picture of a bullet in the file being written.</summary>
    public Func<PictureBullet, string?>? BulletPicture { get; set; }

    /// <summary>Told about things the format has no place for.</summary>
    public Action<Office.Formats.LossKind>? Lost { get; set; }

    /// <summary>An equation inside of text; null = its letters.</summary>
    public Func<EquationObject, string?>? Equation { get; set; }

    // ───────────── letters ─────────────

    /// <summary>style:text-properties with what differs; "" when nothing does.</summary>
    /// <param name="source">a:solidFill the color comes from.</param>
    public string Letters(RunLook look, RunLook? under, XElem? source = null)
    {
        var sb = new StringBuilder();
        var children = "";
        void Three(string name, string value) => sb.Append($" fo:{name}=\"{value}\" style:{name}-asian=\"{value}\" style:{name}-complex=\"{value}\"");
        if (look.Latin != under?.Latin) sb.Append($" fo:font-family=\"{Font(look.Latin)}\"");
        if (look.EastAsian != under?.EastAsian && look.EastAsian is { Length: > 0 } ea) sb.Append($" style:font-family-asian=\"{Font(ea)}\"");
        if (look.Complex != under?.Complex && look.Complex is { Length: > 0 } cs) sb.Append($" style:font-family-complex=\"{Font(cs)}\"");
        if (look.Size != under?.Size) Three("font-size", OdfUnits.Pt(look.Size));
        if (look.Bold != under?.Bold) Three("font-weight", look.Bold ? "bold" : "normal");
        if (look.Italic != under?.Italic) Three("font-style", look.Italic ? "italic" : "normal");
        // links are written the way they show: other programs leave the color to the text
        var fill = look.Fill;
        if (under is null || !fill.Equals(under.Fill))
        {
            var color = ColorOf(fill);
            // letters without a color of their own show only their line
            if (fill is NoFill && look.Outline.Visible) (color, _) = (ColorOf(look.Outline.Fill), sb.Append(" style:text-outline=\"true\""));
            else if (fill is GradientFill or PictureFill or PatternFill) Lost?.Invoke(Office.Formats.LossKind.TextEffects);
            sb.Append($" fo:color=\"{OdfUnits.Color(color)}\"");
            if (color.A != 255 || (under is not null && ColorOf(under.Fill).A != 255)) sb.Append($" loext:opacity=\"{OdfUnits.Pct(Math.Round(color.A / 255.0, 3))}\"");
            children = ink.Complex("loext:char-complex-color", source);
        }
        if (look.Outline.Visible && fill is not NoFill && under?.Outline.Visible != true) Lost?.Invoke(Office.Formats.LossKind.TextEffects);
        if (look.Effects?.Children.Any(static c => c.Name is "a:glow" or "a:reflection" or "a:innerShdw" or "a:blur") == true && !ReferenceEquals(look.Effects, under?.Effects)) Lost?.Invoke(Office.Formats.LossKind.TextEffects);
        var line = look.Underline;
        if (line != (under?.Underline ?? "none")) sb.Append(Underline(line));
        if (line != "none" && look.UnderlineFill is { } uf && uf != under?.UnderlineFill) sb.Append($" style:text-underline-color=\"{OdfUnits.Color(ColorOf(uf))}\"");
        if (look.Strike != (under?.Strike ?? "noStrike")) sb.Append(look.Strike == "noStrike" ? " style:text-line-through-style=\"none\" style:text-line-through-type=\"none\"" : $" style:text-line-through-style=\"solid\" style:text-line-through-type=\"{(look.Strike == "dblStrike" ? "double" : "single")}\"");
        if (look.Caps != (under?.Caps ?? "none")) sb.Append(look.Caps switch { "all" => " fo:text-transform=\"uppercase\" fo:font-variant=\"normal\"", "small" => " fo:font-variant=\"small-caps\" fo:text-transform=\"none\"", _ => " fo:text-transform=\"none\" fo:font-variant=\"normal\"" });
        if (look.Baseline != (under?.Baseline ?? 0)) sb.Append($" style:text-position=\"{(look.Baseline == 0 ? "0% 100%" : $"{OdfUnits.Pct(look.Baseline)} 66%")}\"");
        if (look.Spacing != (under?.Spacing ?? 0)) sb.Append($" fo:letter-spacing=\"{(look.Spacing == 0 ? "normal" : OdfUnits.Pt(look.Spacing))}\"");
        if ((look.Kerning is > 0) != (under?.Kerning is > 0)) sb.Append(look.Kerning is > 0 ? " style:letter-kerning=\"true\"" : " style:letter-kerning=\"false\"");
        if (look.Shadow != under?.Shadow)
            sb.Append(look.Shadow is { } s ? $" fo:text-shadow=\"{OdfUnits.Pt(s.Distance * Math.Cos(s.Angle * Math.PI / 180))} {OdfUnits.Pt(s.Distance * Math.Sin(s.Angle * Math.PI / 180))}\"" : " fo:text-shadow=\"none\"");
        if (look.Highlight != under?.Highlight) sb.Append($" fo:background-color=\"{(look.Highlight is { } h ? OdfUnits.Color(h) : "transparent")}\"");
        if (look.Language != under?.Language && look.Language is { Length: > 0 } language)
        {
            var parts = language.Split('-');
            sb.Append($" fo:language=\"{XmlText.Attr(parts[0])}\" fo:country=\"{XmlText.Attr(parts.Length > 1 ? parts[^1] : "none")}\"");
        }
        return sb.Length + children.Length == 0 ? "" : $"<style:text-properties{sb}{(children.Length == 0 ? "/>" : $">{children}</style:text-properties>")}";
    }

    internal static Rgba ColorOf(Fill fill) => fill switch { SolidFill s => s.Color, GradientFill { Stops.Count: > 0 } g => g.Stops[0].Color, PatternFill p => p.Foreground, _ => Rgba.Black };

    /// <summary>A name with blanks stands in quotes.</summary>
    private static string Font(string name) => XmlText.Attr(name.Contains(' ') ? $"'{name}'" : name);

    private static string Underline(string kind)
    {
        if (kind == "none") return " style:text-underline-style=\"none\"";
        var style = kind switch { "dotted" or "dottedHeavy" => "dotted", "dash" or "dashHeavy" => "dash", "dashLong" or "dashLongHeavy" => "long-dash", "dotDash" or "dotDashHeavy" => "dot-dash", "dotDotDash" or "dotDotDashHeavy" => "dot-dot-dash", "wavy" or "wavyHeavy" or "wavyDbl" => "wave", _ => "solid" };
        return $" style:text-underline-style=\"{style}\" style:text-underline-width=\"{(kind.EndsWith("eavy", StringComparison.Ordinal) ? "bold" : "auto")}\" style:text-underline-color=\"font-color\" style:text-underline-type=\"{(kind is "dbl" or "wavyDbl" ? "double" : "single")}\""
            + (kind == "words" ? " style:text-underline-mode=\"skip-white-space\"" : "");
    }

    // ───────────── paragraphs ─────────────

    /// <summary>What was done to letters and lines so that the text fits its shape: they are written as they are seen.</summary>
    public (double Letters, double Lines) Fit { get; init; } = (1, 0);

    private RunLook Fitted(RunLook r) => Fit.Letters is >= 0.999 or <= 0 ? r : r with { Size = Math.Max(1, Math.Floor(r.Size * Fit.Letters + 0.5 + 1e-6)) };

    private ParaLook Fitted(ParaLook p) => Fit.Lines <= 0 || !p.LineSpacing.IsShare ? p : p with { LineSpacing = TextSpacing.Share(Math.Max(0.1, p.LineSpacing.Value - Fit.Lines)) };

    /// <summary>
    /// Paragraphs carry the indents of their list and the levels of the list have none. The standard adds the two, so it is the same place;
    /// PowerPoint only looks at the paragraph.
    /// </summary>
    public bool IndentsInParagraphs { get; init; }

    /// <summary>style:paragraph-properties with what differs.</summary>
    /// <param name="size">The size of its letters: distances given as a share are counted from it.</param>
    /// <param name="listed">Its indents stand in the list.</param>
    /// <param name="own">See <see cref="IndentsInParagraphs"/>.</param>
    public static string Paragraph(ParaLook look, ParaLook? under, double size, bool listed, double underSize = 0, bool own = false)
    {
        var sb = new StringBuilder();
        if (look.Align != under?.Align || look.RightToLeft != under.RightToLeft)
            sb.Append($" fo:text-align=\"{look.Align switch { TextAlign.Center => "center", TextAlign.Right => look.RightToLeft ? "right" : "end", TextAlign.Left => look.RightToLeft ? "left" : "start", _ => "justify" }}\"");
        if (look.Align is TextAlign.Distributed or TextAlign.ThaiDistributed) sb.Append(" fo:text-align-last=\"justify\"");
        var wasListed = !own && under is not null && under.Bullet is not NoBullet;
        if (listed && !own)
        {
            if (!wasListed || under is null) sb.Append(" fo:margin-left=\"0cm\" fo:text-indent=\"0cm\"");
        }
        else if (under is null || wasListed || look.MarginLeft != under.MarginLeft || look.Indent != under.Indent) sb.Append($" fo:margin-left=\"{OdfUnits.Pt(look.MarginLeft)}\" fo:text-indent=\"{OdfUnits.Pt(look.Indent)}\"");
        if (look.MarginRight != (under?.MarginRight ?? (under is null ? double.NaN : 0))) sb.Append($" fo:margin-right=\"{OdfUnits.Pt(look.MarginRight)}\"");
        double Space(TextSpacing s, double of) => s.IsShare ? s.Value * of * 1.2 : s.Value;
        foreach (var (now, was, side) in new[] { (look.Before, under?.Before, "top"), (look.After, under?.After, "bottom") })
            if (was is not { } w || Math.Abs(Space(now, size) - Space(w, underSize > 0 ? underSize : size)) > 0.01) sb.Append($" fo:margin-{side}=\"{OdfUnits.Pt(Space(now, size))}\"");
        if (look.LineSpacing != under?.LineSpacing) sb.Append($" fo:line-height=\"{(look.LineSpacing.IsShare ? OdfUnits.Pct(look.LineSpacing.Value) : OdfUnits.Pt(look.LineSpacing.Value))}\"");
        if (look.RightToLeft != (under?.RightToLeft ?? false)) sb.Append($" style:writing-mode=\"{(look.RightToLeft ? "rl-tb" : "lr-tb")}\"");
        if (look.DefaultTab != (under?.DefaultTab ?? 0)) sb.Append($" style:tab-stop-distance=\"{OdfUnits.Pt(look.DefaultTab)}\"");
        if (look.HangingPunctuation != (under?.HangingPunctuation ?? look.HangingPunctuation)) sb.Append($" style:punctuation-wrap=\"{(look.HangingPunctuation ? "hanging" : "simple")}\"");
        var tabs = "";
        if (!look.Tabs.SequenceEqual(under?.Tabs ?? []))
            tabs = $"<style:tab-stops>{string.Concat(look.Tabs.Select(t => $"<style:tab-stop style:position=\"{OdfUnits.Pt(t.Position)}\"{t.Align switch { "ctr" => " style:type=\"center\"", "r" => " style:type=\"right\"", "dec" => " style:type=\"char\" style:char=\",\"", _ => "" }}/>"))}</style:tab-stops>";
        return sb.Length + tabs.Length == 0 ? "" : $"<style:paragraph-properties{sb}{(tabs.Length == 0 ? "/>" : $">{tabs}</style:paragraph-properties>")}";
    }

    /// <summary>One level of a list style.</summary>
    /// <param name="level">1 to 10.</param>
    /// <param name="source">a:buClr, for the color of the theme.</param>
    public string ListLevel(ParaLook look, RunLook letters, int level)
    {
        double hang = Math.Max(0, -look.Indent), before = Math.Max(0, look.MarginLeft + Math.Min(0, look.Indent));
        if (look.Indent > 0) before = look.MarginLeft + look.Indent;
        if (IndentsInParagraphs) (before, hang) = (0, 0);
        var place = $"<style:list-level-properties text:space-before=\"{OdfUnits.Pt(before)}\" text:min-label-width=\"{OdfUnits.Pt(hang)}\"";
        var color = look.BulletColor is { } c ? $" fo:color=\"{OdfUnits.Color(c)}\"" : " style:use-window-font-color=\"false\"";
        if (look.BulletColor is null) color = $" fo:color=\"{OdfUnits.Color(ColorOf(letters.Fill))}\"";
        var share = look.BulletSize.IsShare ? look.BulletSize.Value : look.BulletSize.Value / Math.Max(1, letters.Size);
        var n = level.ToString(CultureInfo.InvariantCulture);
        var size = $" fo:font-size=\"{OdfUnits.Pct(Math.Round(share, 2))}\"";
        switch (look.Bullet)
        {
            case NumberBullet number:
            {
                var (kind, before_, after) = Scheme(number.Scheme);
                return $"<text:list-level-style-number text:level=\"{n}\" style:num-format=\"{kind}\"{(before_.Length == 0 ? "" : $" style:num-prefix=\"{before_}\"")}{(after.Length == 0 ? "" : $" style:num-suffix=\"{after}\"")}{(number.StartAt == 1 ? "" : $" text:start-value=\"{number.StartAt.ToString(CultureInfo.InvariantCulture)}\"")}>{place}/>"
                    + $"<style:text-properties{(look.BulletFont is { } f ? $" fo:font-family=\"{Font(f)}\"" : "")}{color}{size}/></text:list-level-style-number>";
            }
            case PictureBullet picture when BulletPicture?.Invoke(picture) is { } href:
            {
                var side = OdfUnits.Pt(letters.Size * share);
                return $"<text:list-level-style-image text:level=\"{n}\" xlink:href=\"{XmlText.Attr(href)}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\">{place} style:vertical-pos=\"middle\" style:vertical-rel=\"line\" fo:width=\"{side}\" fo:height=\"{side}\"/></text:list-level-style-image>";
            }
            case NoBullet: return $"<text:list-level-style-number text:level=\"{n}\" style:num-format=\"\">{place}/></text:list-level-style-number>";
            default:
            {
                var sign = look.Bullet is CharBullet { Char.Length: > 0 } b ? b.Char : "•";
                return $"<text:list-level-style-bullet text:level=\"{n}\" text:bullet-char=\"{XmlText.Attr(sign)}\">{place}/><style:text-properties fo:font-family=\"{Font(look.BulletFont ?? letters.Latin)}\"{color}{size}/></text:list-level-style-bullet>";
            }
        }
    }

    private static (string Kind, string Before, string After) Scheme(string scheme)
    {
        var kind = scheme.StartsWith("alphaLc", StringComparison.Ordinal) ? "a" : scheme.StartsWith("alphaUc", StringComparison.Ordinal) ? "A" : scheme.StartsWith("romanLc", StringComparison.Ordinal) ? "i" : scheme.StartsWith("romanUc", StringComparison.Ordinal) ? "I" : "1";
        return scheme.EndsWith("ParenBoth", StringComparison.Ordinal) ? (kind, "(", ")") : scheme.EndsWith("ParenR", StringComparison.Ordinal) ? (kind, "", ")") : scheme.EndsWith("Period", StringComparison.Ordinal) ? (kind, "", ".") : (kind, "", "");
    }

    // ───────────── the text ─────────────

    /// <summary>All paragraphs of a shape.</summary>
    /// <param name="styles">What the text looks like.</param>
    /// <param name="under">What each level has from the style of the shape already; null = nothing.</param>
    /// <param name="ids">An xml:id for a paragraph animations name; "" for the others.</param>
    /// <param name="parent">The style paragraphs come from, as an attribute.</param>
    /// <param name="outline">The levels of the shape have a style each, which only paragraphs in a list get: those without a bullet stand in one too.</param>
    public string Write(TextBody body, TextStyles styles, Func<int, Under?> under, Func<int, string>? ids = null, string parent = "", bool outline = false)
    {
        var sb = new StringBuilder();
        var numbers = Numbering.NumbersOf(body, styles);
        var open = 0;
        string? list = null;
        var last = new int?[9];
        // one list style for all levels the shape uses, by the first paragraph of each
        var levels = new SortedDictionary<int, (ParaLook Look, RunLook Letters)>();
        for (var i = 0; i < body.Paragraphs.Length; i++)
        {
            var p = body.Paragraphs[i];
            var look = Fitted(styles.Of(p));
            var letters = Fitted(p.Spans.IsEmpty ? styles.OfEnd(p) : styles.Of(p, p.Spans[0].Props));
            // an empty paragraph shows no bullet
            var listed = IsListed(p, look);
            if (!listed)
            {
                Close(0);
                list = null;
                levels.Clear();
            }
            else
            {
                if (levels.TryGetValue(look.Level, out var had) && !SameBullet(had.Look, had.Letters, look, letters))
                {
                    Close(0);
                    levels.Clear();
                    list = null;
                }
                if (list is null)
                {
                    // the levels that follow in the same list, as far as they agree
                    for (var k = i; k < body.Paragraphs.Length; k++)
                    {
                        var q = body.Paragraphs[k];
                        var other = styles.Of(q);
                        if (!IsListed(q, other)) break;
                        var first = q.Spans.IsEmpty ? styles.OfEnd(q) : styles.Of(q, q.Spans[0].Props);
                        if (levels.TryGetValue(other.Level, out var known))
                        {
                            if (!SameBullet(known.Look, known.Letters, other, first)) break;
                        }
                        else levels[other.Level] = (other, first);
                    }
                    var inside = string.Concat(levels.Select(l => ListLevel(l.Value.Look, l.Value.Letters, l.Key + 1)));
                    list = auto.Add("L", inside, n => $"<text:list-style style:name=\"{n}\">{inside}</text:list-style>");
                }
                var depth = look.Level + 1;
                Close(depth);
                // the number follows from the one before, unless the shape counts otherwise
                var start = numbers[i] is { } number && (last[look.Level] is not { } before || number != before + 1 || open < depth) && number != 1 ? $" text:start-value=\"{number.ToString(CultureInfo.InvariantCulture)}\"" : "";
                last[look.Level] = numbers[i];
                for (var deeper = look.Level + 1; deeper < 9; deeper++) last[deeper] = null;
                if (open == depth) sb.Append("</text:list-item><text:list-item").Append(start).Append('>');
                while (open < depth)
                {
                    open++;
                    sb.Append(open == 1 ? $"<text:list text:style-name=\"{list}\">" : "<text:list>").Append(open == depth ? $"<text:list-item{start}>" : "<text:list-item>");
                }
            }
            sb.Append(One(p, look, letters, styles, under(listed ? look.Level : 0), listed, ids?.Invoke(i) ?? "", parent));
        }
        Close(0);
        return sb.ToString();

        bool IsListed(TextParagraph p, ParaLook look) => (look.Bullet is not NoBullet && p.Length > 0) || (outline && look.Level > 0);

        void Close(int depth)
        {
            for (; open > depth; open--) sb.Append("</text:list-item></text:list>");
        }
    }

    private static bool SameBullet(ParaLook a, RunLook la, ParaLook b, RunLook lb) => a.Bullet.Equals(b.Bullet) && a.MarginLeft == b.MarginLeft && a.Indent == b.Indent && a.BulletFont == b.BulletFont && a.BulletColor == b.BulletColor && a.BulletSize == b.BulletSize
        && (a.BulletColor is not null || ColorOf(la.Fill) == ColorOf(lb.Fill)) && (a.BulletFont is not null || la.Latin == lb.Latin);

    private string One(TextParagraph p, ParaLook look, RunLook letters, TextStyles styles, Under? under, bool listed, string id, string parent)
    {
        var level = styles.Level(look.Level).Run;
        XElem? Source(RunProps run) => run.Values.Fill ?? level.Fill;
        // an empty paragraph carries the size of its letters itself
        var inside = Paragraph(look, under?.Paragraph, letters.Size, listed, under?.Letters.Size ?? 0, IndentsInParagraphs) + (p.Length == 0 ? Letters(letters, under?.Letters, Source(p.EndProps)) : "");
        var style = inside.Length == 0 && parent.Length == 0 ? "" : $" text:style-name=\"{auto.Style("paragraph", "P", inside, parent)}\"";
        var sb = new StringBuilder($"<text:p{style}{(id.Length == 0 ? "" : $" xml:id=\"{id}\" text:id=\"{id}\"")}>");
        var blank = true;
        var from = 0;
        foreach (var span in p.Spans)
        {
            var run = Fitted(styles.Of(p, span.Props));
            var properties = Letters(run, under?.Letters, run.OwnFill is not null ? null : Source(span.Props));
            var name = properties.Length == 0 ? "" : auto.Style("text", "T", properties);
            var to = run.Click is { } click ? Address?.Invoke(click) : null;
            var words = new StringBuilder();
            for (var at = from; at < span.End;)
            {
                var next = p.Text.IndexOf(TextParagraph.Object, at, span.End - at);
                var end = next < 0 ? span.End : next;
                OdfXml.AppendText(words, p.Text.AsSpan(at, end - at), ref blank);
                if (next >= 0)
                {
                    words.Append(Special(p.ObjectAt(next)));
                    blank = false;
                }
                at = next < 0 ? span.End : next + 1;
            }
            from = span.End;
            if (words.Length == 0) continue;
            var text = name.Length == 0 ? words.ToString() : $"<text:span text:style-name=\"{name}\">{words}</text:span>";
            sb.Append(to is null ? text : $"<text:a xlink:href=\"{XmlText.Attr(to)}\" xlink:type=\"simple\">{text}</text:a>");
        }
        return sb.Append("</text:p>").ToString();
    }

    private string Special(TextObject? o)
    {
        switch (o)
        {
            case FieldObject { IsSlideNumber: true }: return "<text:page-number>&lt;number&gt;</text:page-number>";
            case FieldObject { IsDate: true } d:
            {
                var code = OdfDateFields.CodeOf(d.Type);
                var name = auto.Add("D", code, n => OdfNumbers.ToXml(code, n));
                var element = d.Type is "datetime10" or "datetime11" or "datetime12" or "datetime13" ? "time" : "date";
                return $"<text:{element} style:data-style-name=\"{name}\">{XmlText.Content(d.Shown)}</text:{element}>";
            }
            case FieldObject f: return XmlText.Content(f.Shown);
            case EquationObject e:
                if (Equation?.Invoke(e) is { } written) return written;
                Lost?.Invoke(Office.Formats.LossKind.Equations);
                return XmlText.Content(string.Concat(e.Element.Descendants().Where(static x => x.Name == "m:t").Select(static x => x.Text)));
            default: return o is null ? "" : XmlText.Content(string.Concat(o.Element.Descendants().Where(static x => x.Name == "a:t").Select(static x => x.Text)));
        }
    }
}
