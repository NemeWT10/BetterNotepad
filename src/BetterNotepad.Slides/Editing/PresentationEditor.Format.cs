using System.Collections.Immutable;
using System.Globalization;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Resolve;

namespace BetterNotepad.Slides.Editing;

// Formatting of text: characters, paragraphs, bullets, the text's place in its shape.
public sealed partial class PresentationEditor
{
    /// <summary>A stretch of one paragraph; <paramref name="End"/>: its end belongs to it.</summary>
    private readonly record struct Stretch(int Paragraph, int From, int To, bool End);

    /// <summary>What is selected of each text: the selected characters, all of selected cells, all of selected shapes.</summary>
    private List<(TextRef Text, TextBody Body, List<Stretch> Parts)> Stretches()
    {
        var list = new List<(TextRef, TextBody, List<Stretch>)>();
        if (Selection.Text is { } range)
        {
            if (TextOf(range.Text) is not { } body) return list;
            var parts = new List<Stretch>();
            for (var i = range.Start.Paragraph; i <= range.End.Paragraph; i++)
            {
                int length = body.Paragraphs[i].Length, from = i == range.Start.Paragraph ? range.Start.Offset : 0, to = i == range.End.Paragraph ? range.End.Offset : length;
                parts.Add(new Stretch(i, from, to, i < range.End.Paragraph || (from == 0 && to == length && !range.IsEmpty)));
            }
            list.Add((range.Text, body, parts));
            return list;
        }
        foreach (var text in SelectedTexts())
            if (TextOf(text) is { } body) list.Add((text, body, [.. body.Paragraphs.Select(static (p, i) => new Stretch(i, 0, p.Length, true))]));
        return list;
    }

    /// <summary>The texts of selected cells or shapes as a whole.</summary>
    private IEnumerable<TextRef> SelectedTexts()
    {
        foreach (var s in SelectedShapes.SelectMany(static s => s.Descendants()))
            if (s is AutoShape) yield return new TextRef(Selection.Page, s.Id);
            else if (s is TableShape { Table: var t })
                for (var r = 0; r < t.Rows.Length; r++)
                    for (var c = 0; c < t.Columns.Length; c++)
                        if (!t[r, c].IsCovered && (Selection.Cells is not { } cells || cells.Contains(r, c))) yield return new TextRef(Selection.Page, s.Id, r, c);
    }

    /// <summary>Changes every selected text as a whole (its paragraphs or settings), as one step.</summary>
    private void ChangeTexts(SlideEditKind kind, Func<TextRef, TextBody, List<Stretch>, TextBody> change, string? joins = null)
    {
        var d = Presentation;
        foreach (var (text, body, parts) in Stretches())
            if (change(text, body, parts) is var next && !ReferenceEquals(next, body)) d = WithText(d, text, next);
        Apply(kind, d, Selection, joins);
    }

    /// <param name="change">Gets the properties, how they look now, and the shape's font scale.</param>
    private void ChangeRuns(SlideEditKind kind, Func<RunProps, RunLook, double, RunProps> change, string? joins = null)
    {
        if (Selection.Text is { IsEmpty: true } caret && TextOf(caret.Text) is { } at)
        {
            var p = at.Paragraphs[caret.Focus.Paragraph];
            var props = _pending ?? TypingAt(at, caret.Focus);
            var next = change(props, StylesOf(caret.Text).Of(props, p.Level), BodyOf(caret.Text).FontScale);
            if (next.Equals(props)) return;
            if (p.Length == 0)
            {
                // an empty paragraph has a look of its own to change
                Apply(kind, WithText(Presentation, caret.Text, at.With(caret.Focus.Paragraph, ParagraphEdit.WithEnd(p, next))), Selection, joins);
                return;
            }
            _pending = next;
            Seal();
            SelectionChanged?.Invoke();
            return;
        }
        ChangeTexts(kind, (text, body, parts) =>
        {
            var styles = StylesOf(text);
            var scale = BodyOf(text).FontScale;
            var paragraphs = body.Paragraphs;
            foreach (var part in parts)
            {
                var p = paragraphs[part.Paragraph];
                paragraphs = paragraphs.SetItem(part.Paragraph, ParagraphEdit.Map(p, part.From, part.To, r => change(r, styles.Of(r, p.Level), scale), part.End));
            }
            return Same(paragraphs, body.Paragraphs) ? body : body.With(paragraphs);
        }, joins);
    }

    private static bool Same(ImmutableArray<TextParagraph> a, ImmutableArray<TextParagraph> b)
    {
        if (a.Length != b.Length) return false;
        for (var i = 0; i < a.Length; i++)
            if (!ReferenceEquals(a[i], b[i])) return false;
        return true;
    }

    private void ChangeParagraphs(SlideEditKind kind, Func<TextParagraph, TextStyles, ParaProps> change) => ChangeTexts(kind, (text, body, parts) =>
    {
        var styles = StylesOf(text);
        var paragraphs = body.Paragraphs;
        foreach (var part in parts) paragraphs = paragraphs.SetItem(part.Paragraph, ParagraphEdit.With(paragraphs[part.Paragraph], change(paragraphs[part.Paragraph], styles)));
        return Same(paragraphs, body.Paragraphs) ? body : body.With(paragraphs);
    });

    private SpecXml Specs(string page) => new(image => AddImage(page, image));

    // ───────────── state ─────────────

    public SelectionFormat GetFormat()
    {
        var runs = new List<(RunLook Look, double Scale, RunProps Props)>();
        var paragraphs = new List<ParaLook>();
        var bodies = new List<BodyLook>();
        foreach (var (text, body, parts) in Stretches())
        {
            var styles = StylesOf(text);
            var place = BodyOf(text);
            bodies.Add(place);
            foreach (var part in parts)
            {
                var p = body.Paragraphs[part.Paragraph];
                paragraphs.Add(styles.Of(p));
                var from = 0;
                var any = false;
                foreach (var s in p.Spans)
                {
                    if (s.End > part.From && from < part.To)
                    {
                        Add(s.Props);
                        any = true;
                    }
                    from = s.End;
                }
                if (!any && (parts.Count == 1 || p.Length == 0)) Add(Selection.Text is { IsEmpty: true } caret ? _pending ?? TypingAt(body, caret.Focus) : p.EndProps);

                void Add(RunProps props) => runs.Add((styles.Of(props, p.Level), place.FontScale, props));
            }
        }
        if (runs.Count == 0) return new SelectionFormat();
        var link = Selection.Text is { } t && TextOf(t.Text) is { } at ? LinkAt(at, t) : null;
        return new SelectionFormat
        {
            Bold = Value(runs, static r => r.Look.Bold), Italic = Value(runs, static r => r.Look.Italic), Underline = Text(runs, static r => r.Look.Underline), Strike = Text(runs, static r => r.Look.Strike),
            Baseline = Value(runs, static r => r.Look.Baseline), Caps = Text(runs, static r => r.Look.Caps), Font = Text(runs, static r => r.Look.Latin),
            ThemeFont = Text(runs, static r => r.Look.ThemeFont), Size = Value(runs, static r => Math.Round(r.Look.Size * r.Scale, 1)),
            Color = Value(runs, static r => r.Look.Color), Highlight = Value(runs, static r => r.Look.Highlight ?? new Rgba(0)) is { A: > 0 } h ? h : null, Spacing = Value(runs, static r => r.Look.Spacing),
            Language = Text(runs, static r => r.Look.Language), Align = Value(paragraphs, static p => p.Align), Level = Value(paragraphs, static p => p.Level), Bullet = paragraphs.All(p => p.Bullet == paragraphs[0].Bullet) ? paragraphs[0].Bullet : null,
            LineSpacing = Value(paragraphs, static p => p.LineSpacing), Before = Value(paragraphs, static p => p.Before), After = Value(paragraphs, static p => p.After), RightToLeft = Value(paragraphs, static p => p.RightToLeft),
            Anchor = Text(bodies, static b => b.Anchor), Columns = Value(bodies, static b => b.Columns), Direction = Text(bodies, static b => b.Direction), Autofit = Value(bodies, static b => b.Autofit),
            Link = link is null ? null : LinkOf(Selection.Page, link),
        };

        static TValue? Value<TItem, TValue>(List<TItem> list, Func<TItem, TValue> of) where TValue : struct => list.Count > 0 && list.TrueForAll(x => of(x).Equals(of(list[0]))) ? of(list[0]) : null;

        static string? Text<TItem>(List<TItem> list, Func<TItem, string?> of) => list.Count > 0 && list.TrueForAll(x => of(x) == of(list[0])) ? of(list[0]) : null;
    }

    private static LinkTarget? LinkAt(TextBody body, TextRange range)
    {
        var p = body.Paragraphs[range.Start.Paragraph];
        if (p.Length == 0) return null;
        return p.PropsAt(Math.Min(range.Start.Offset, p.Length - 1)).Values.Click ?? (range.IsEmpty && range.Start.Offset > 0 ? p.PropsAt(range.Start.Offset - 1).Values.Click : null);
    }

    // ───────────── characters ─────────────

    public void Format(TextFormat change)
    {
        var xml = Specs(Selection.Page);
        ChangeRuns(SlideEditKind.Format, (p, _, scale) => PropsEdit.Apply(p, change, xml, scale));
    }

    private void Toggle(Func<RunLook, bool> isOn, Func<bool, TextFormat> change)
    {
        // on, unless everything selected has it already
        var all = true;
        ChangeRuns((p, look) => all &= isOn(look));
        Format(change(!all));

        void ChangeRuns(Action<RunProps, RunLook> look)
        {
            foreach (var (text, body, parts) in Stretches())
            {
                var styles = StylesOf(text);
                foreach (var part in parts)
                {
                    var p = body.Paragraphs[part.Paragraph];
                    var from = 0;
                    if (Selection.Text is { IsEmpty: true } caret) look(_pending ?? TypingAt(body, caret.Focus), styles.Of(_pending ?? TypingAt(body, caret.Focus), p.Level));
                    else if (p.Length == 0) look(p.EndProps, styles.OfEnd(p));
                    else
                        foreach (var s in p.Spans)
                        {
                            if (s.End > part.From && from < part.To) look(s.Props, styles.Of(s.Props, p.Level));
                            from = s.End;
                        }
                }
            }
        }
    }

    public void ToggleBold() => Toggle(static l => l.Bold, static on => new TextFormat { Bold = on });
    public void ToggleItalic() => Toggle(static l => l.Italic, static on => new TextFormat { Italic = on });
    public void ToggleUnderline() => Toggle(static l => l.Underline != "none", static on => new TextFormat { Underline = on ? "sng" : "none" });
    public void ToggleStrike() => Toggle(static l => l.Strike != "noStrike", static on => new TextFormat { Strike = on ? "sngStrike" : "noStrike" });
    public void ToggleSuperscript() => Toggle(static l => l.Baseline > 0, static on => new TextFormat { Baseline = on ? 0.3 : 0 });
    public void ToggleSubscript() => Toggle(static l => l.Baseline < 0, static on => new TextFormat { Baseline = on ? -0.25 : 0 });

    private static readonly double[] FontSteps = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96, 115, 138, 166, 199, 239, 287, 344, 413];

    private static double NextSize(double size, bool larger) => larger ? FontSteps.FirstOrDefault(s => s > size + 0.05, Math.Min(size + 10, 4000)) : size <= 8 ? Math.Max(size - 1, 1) : FontSteps.LastOrDefault(s => s < size - 0.05, 8);

    public void GrowFont() => StepFont(true);
    public void ShrinkFont() => StepFont(false);

    private void StepFont(bool larger)
    {
        var xml = Specs(Selection.Page);
        ChangeRuns(SlideEditKind.Format, (p, look, scale) => PropsEdit.Apply(p, new TextFormat { Size = NextSize(look.Size * scale, larger) }, xml, scale));
    }

    /// <summary>Changes the case of the selected text (or the word at the caret); formatting and objects stay.</summary>
    public void ChangeCase(CaseChange change)
    {
        ChangeTexts(SlideEditKind.Format, (text, body, parts) =>
        {
            var styles = StylesOf(text);
            var paragraphs = body.Paragraphs;
            foreach (var part in parts)
            {
                var p = paragraphs[part.Paragraph];
                var (from, to) = Selection.Text is { IsEmpty: true } caret ? TextNavigator.WordAt(p.Text, caret.Focus.Offset) : (part.From, part.To);
                if (to > from) paragraphs = paragraphs.SetItem(part.Paragraph, ParagraphEdit.WithSameLength(p, TextNavigator.Recase(p.Text, from, to, (TextCase)change, styles.Of(p, p.PropsAt(from)).Language)));
            }
            return Same(paragraphs, body.Paragraphs) ? body : body.With(paragraphs);
        });
    }

    /// <summary>Back to what the layout says: character formatting goes, links stay.</summary>
    public void ClearFormatting() => ChangeRuns(SlideEditKind.Format, static (p, _, _) => PropsEdit.Plain(p));

    // ───────────── paragraphs ─────────────

    public void FormatParagraphs(ParagraphFormat change)
    {
        var page = Selection.Page;
        ChangeParagraphs(change.Bullet is null ? SlideEditKind.ParagraphFormat : SlideEditKind.List, (p, _) => PropsEdit.Apply(p.Props, change, image => AddImage(page, image)));
    }

    /// <summary>Tab and Shift + Tab at the start of a paragraph.</summary>
    public void ChangeLevel(int by) => ChangeParagraphs(SlideEditKind.List, (p, styles) =>
    {
        var level = Math.Clamp(p.Level + by, 0, 8);
        return PropsEdit.WithLevel(p.Props, level, (styles.Level(level).MarginLeft ?? level * 36) - (styles.Level(p.Level).MarginLeft ?? p.Level * 36));
    });

    private static readonly string[] BulletParts = [.. Orders.Bullet, .. Orders.BulletColor, .. Orders.BulletSize, .. Orders.BulletFont];

    /// <summary>Bullets on or off; null = the usual ones of the level.</summary>
    public void ToggleBullets(BulletFormat? bullet = null) => ToggleList(bullet ?? new BulletFormat(new CharBullet("•")) { Font = "Arial" }, bullet is null, static b => b is CharBullet or PictureBullet, 22.5, 27);

    public void ToggleNumbering(string scheme = "arabicPeriod") => ToggleList(new BulletFormat(new NumberBullet(scheme)) { Font = "+mj-lt" }, false, b => b is NumberBullet n && n.Scheme == scheme, 27, 36);

    /// <param name="usual">Where the level has bullets by itself, those are taken.</param>
    /// <param name="hang">Room for the bullet at usual and at large font sizes, in points.</param>
    private void ToggleList(BulletFormat bullet, bool usual, Func<Bullet, bool> isThis, double hang, double wideHang)
    {
        var page = Selection.Page;
        var off = Stretches().All(s => s.Parts.TrueForAll(p => isThis(StylesOf(s.Text).Of(s.Body.Paragraphs[p.Paragraph]).Bullet))) && (usual || bullet.Bullet is NumberBullet || Stretches().All(s => s.Parts.TrueForAll(p =>
            StylesOf(s.Text).Of(s.Body.Paragraphs[p.Paragraph]).Bullet == bullet.Bullet)));
        ChangeParagraphs(SlideEditKind.List, (p, styles) =>
        {
            var style = styles.Level(p.Level);
            var styled = style.Bullet is not (null or NoBullet);
            if (off)
            {
                var plain = PropsEdit.Without(p.Props, ["marL", "indent"], BulletParts);
                return styled ? PropsEdit.Apply(plain, new ParagraphFormat { Bullet = new BulletFormat(Bullet.None), MarginLeft = 0, Indent = 0 }, static _ => "") : plain;
            }
            if (usual && styled) return PropsEdit.Without(p.Props, ["marL", "indent"], BulletParts);
            var now = styles.Of(p);
            var change = new ParagraphFormat { Bullet = bullet };
            // a paragraph that has room for a bullet keeps it
            if (now.Bullet is NoBullet || now.Indent >= 0)
            {
                var size = styles.Of(p, p.PropsAt(0)).Size;
                var room = size > 24 ? wideHang * (size > 32 ? 1.5 : 1) : hang;
                change = change with { MarginLeft = (styled ? 0 : style.MarginLeft ?? 0) + room, Indent = -room };
            }
            return PropsEdit.Apply(PropsEdit.Without(p.Props, [], BulletParts), change, image => AddImage(page, image));
        });
    }

    // ───────────── the text in its shape ─────────────

    /// <summary>Margins, anchor, columns, direction, autofit of the selected shapes' text (cells: margins, anchor, direction).</summary>
    public void FormatBody(BodyFormat f)
    {
        var d = Presentation;
        foreach (var text in Selection.Text is { } t ? [t.Text] : SelectedTexts())
        {
            if (text.InCell)
            {
                var page = d.Page(text.Page)!;
                d = d.With(page.WithShape(text.Shape, s => ((TableShape)s).With(((TableShape)s).Table.With(text.Row, text.Column, ((TableShape)s).Table[text.Row, text.Column].Change((e, c) =>
                {
                    var p = c.Child("a:tcPr");
                    if (p is null) e.Set(c, "a:tcPr", $"<a:tcPr{Attributes()}/>", ["a:txBody", "a:tcPr", "a:extLst"]);
                    else
                        foreach (var (name, value) in Pairs()) e.SetAttribute(p, name, value);
                })))));
                continue;

                string Attributes() => string.Concat(Pairs().Select(static a => $" {a.Name}=\"{a.Value}\""));

                IEnumerable<(string Name, string Value)> Pairs()
                {
                    if (f.Left is { } l) yield return ("marL", SpecXml.Emu(l));
                    if (f.Right is { } r) yield return ("marR", SpecXml.Emu(r));
                    if (f.Top is { } o) yield return ("marT", SpecXml.Emu(o));
                    if (f.Bottom is { } b) yield return ("marB", SpecXml.Emu(b));
                    if (f.Direction is { } v) yield return ("vert", v);
                    if (f.Anchor is { } a) yield return ("anchor", a);
                    if (f.AnchorCenter is { } ac) yield return ("anchorCtr", ac ? "1" : "0");
                }
            }
            if (TextOf(d, text) is not { } body) continue;
            d = WithText(d, text, body.Change((e, root) =>
            {
                if (root.Child("a:bodyPr") is not { } p) return;
                if (f.Direction is { } v) e.SetAttribute(p, "vert", v);
                if (f.Wrap is { } w) e.SetAttribute(p, "wrap", w ? "square" : "none");
                if (f.Left is { } l) e.SetAttribute(p, "lIns", SpecXml.Emu(l));
                if (f.Top is { } o) e.SetAttribute(p, "tIns", SpecXml.Emu(o));
                if (f.Right is { } r) e.SetAttribute(p, "rIns", SpecXml.Emu(r));
                if (f.Bottom is { } b) e.SetAttribute(p, "bIns", SpecXml.Emu(b));
                if (f.Columns is { } n) e.SetAttribute(p, "numCol", n.ToString(CultureInfo.InvariantCulture));
                if (f.ColumnGap is { } g) e.SetAttribute(p, "spcCol", SpecXml.Emu(g));
                if (f.Anchor is { } a) e.SetAttribute(p, "anchor", a);
                if (f.AnchorCenter is { } ac) e.SetAttribute(p, "anchorCtr", ac ? "1" : "0");
                if (f.Warp is { } warp) e.Set(p, "a:prstTxWarp", $"<a:prstTxWarp prst=\"{XmlText.Attr(warp)}\"><a:avLst/></a:prstTxWarp>", Orders.Body);
                if (f.Autofit is { } fit) e.SetOne(p, Orders.Autofit, fit switch { AutofitKind.Shrink => "<a:normAutofit/>", AutofitKind.Grow => "<a:spAutoFit/>", _ => "<a:noAutofit/>" }, Orders.Body);
            }));
        }
        Apply(SlideEditKind.ParagraphFormat, d, Selection);
    }

    /// <summary>The scale the layout found for a text that is shrunk to its shape; 1 and 0 = full size. The only thing that changes a saved scale.</summary>
    public void FitText(int shape, double fontScale, double spacingReduction)
    {
        var text = new TextRef(Selection.Page, shape);
        if (TextOf(text) is not { } body) return;
        var inside = (fontScale < 1 ? $" fontScale=\"{SpecXml.Share(fontScale)}\"" : "") + (spacingReduction > 0 ? $" lnSpcReduction=\"{SpecXml.Share(spacingReduction)}\"" : "");
        Apply(SlideEditKind.Fit, WithText(Presentation, text, body.Change((e, root) =>
        {
            if (root.Child("a:bodyPr") is { } p) e.SetOne(p, Orders.Autofit, $"<a:normAutofit{inside}/>", Orders.Body);
        })), Selection);
    }

    /// <summary>Font sizes themselves multiplied, for "fit" with real sizes instead of a scale.</summary>
    public void ScaleFonts(IReadOnlyList<int> shapes, double factor)
    {
        var d = Presentation;
        var xml = Specs(Selection.Page);
        foreach (var id in shapes)
        {
            var text = new TextRef(Selection.Page, id);
            if (TextOf(text) is not { } body) continue;
            var styles = StylesOf(text);
            d = WithText(d, text, body.With([.. body.Paragraphs.Select(p => ParagraphEdit.Map(p, 0, p.Length, r => PropsEdit.Apply(r, new TextFormat { Size = Math.Max(Math.Round(styles.Of(r, p.Level).Size * factor, 1), 1) }, xml), true))]));
        }
        Apply(SlideEditKind.Fit, d, Selection);
    }
}
