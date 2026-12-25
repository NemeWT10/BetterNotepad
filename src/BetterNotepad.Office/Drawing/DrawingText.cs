using System.Globalization;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Drawing;

/// <summary>A place in the text of a shape: before a character of a paragraph. <paramref name="AtLineEnd"/>: where a line ends by wrapping, the caret stands at its end, not at the start of the next.</summary>
public readonly record struct TextSpot(int Paragraph, int Offset, bool AtLineEnd = false) : IComparable<TextSpot>
{
    public int CompareTo(TextSpot other) => Paragraph != other.Paragraph ? Paragraph.CompareTo(other.Paragraph) : Offset.CompareTo(other.Offset);

    public static bool operator <(TextSpot a, TextSpot b) => a.CompareTo(b) < 0;
    public static bool operator >(TextSpot a, TextSpot b) => a.CompareTo(b) > 0;
    public static bool operator <=(TextSpot a, TextSpot b) => a.CompareTo(b) <= 0;
    public static bool operator >=(TextSpot a, TextSpot b) => a.CompareTo(b) >= 0;
}

/// <summary>What is to be different about letters; null = stays.</summary>
public sealed record LetterChange
{
    public string? Font { get; init; }
    /// <summary>Points.</summary>
    public double? Size { get; init; }
    public bool? Bold { get; init; }
    public bool? Italic { get; init; }
    public bool? Strike { get; init; }
    /// <summary>By its DrawingML name: "none", "sng", "dbl".</summary>
    public string? Underline { get; init; }
    /// <summary>Raised (positive) or lowered, as a part of the size; 0 = on the line.</summary>
    public double? Baseline { get; init; }
    /// <summary>Without a color inside: back to the one the shape gives its text.</summary>
    public ObjectColor? Color { get; init; }
}

public enum ShapeTextPartKind : byte { Run, Break, Field, Other }

/// <summary>A piece of a paragraph: letters of one look, a line break, a field, or something only kept (an equation).</summary>
/// <param name="Look">Its a:rPr as text, "" = none.</param>
/// <param name="Xml">The whole element as it stands in the file while nobody touched it.</param>
public sealed record ShapeTextPart(ShapeTextPartKind Kind, string Text, string Look, string? Xml = null);

/// <summary>A paragraph; <paramref name="Xml"/> is its element as it stands in the file while nobody touched it.</summary>
/// <param name="Properties">Its a:pPr as text, "" = none.</param>
/// <param name="End">Its a:endParaRPr as text: the look of an empty paragraph.</param>
/// <param name="After">White space between it and the next one.</param>
public sealed record ShapeTextParagraph(string Properties, IReadOnlyList<ShapeTextPart> Parts, string End, string? Xml = null, string After = "")
{
    public string Text { get; } = string.Concat(Parts.Select(static p => p.Text));
}

/// <summary>
/// The text of a shape (a:txBody) for editing. Immutable: an edit gives a new text that shares what stayed, and runs and paragraphs
/// nobody touched are written back as they stand in the file. A line break is "\n" inside a paragraph.
/// </summary>
public sealed class DrawingText
{
    private static readonly string[] LookOrder = ["a:ln", "a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill", "a:effectLst", "a:effectDag", "a:highlight", "a:uLnTx", "a:uLn", "a:uFillTx", "a:uFill",
        "a:latin", "a:ea", "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst"];

    private static readonly string[] Bullets = ["a:buChar", "a:buAutoNum", "a:buBlip"];

    /// <summary>The prefix DrawingML has in this file, with its colon ("a:"), and a start tag with all declarations to read pieces in.</summary>
    private readonly string _prefix, _open;
    private const string Close = "</w>";

    private DrawingText(string prefix, string open, IReadOnlyList<ShapeTextParagraph> paragraphs) => (_prefix, _open, Paragraphs) = (prefix, open, paragraphs);

    /// <summary>At least one.</summary>
    public IReadOnlyList<ShapeTextParagraph> Paragraphs { get; }

    public TextSpot End => new(Paragraphs.Count - 1, Paragraphs[^1].Text.Length);

    public bool IsEmpty => Paragraphs.All(static p => p.Text.Length == 0);

    /// <summary>All of it, for comparing.</summary>
    public string Xml => string.Concat(Paragraphs.Select(Write));

    /// <param name="source">The text <paramref name="root"/> was parsed from.</param>
    /// <param name="body">The a:txBody inside.</param>
    public static DrawingText Read(string source, XElem root, XElem body)
    {
        var first = body.Children.Count > 0 ? body.Children[0] : null;
        var name = first is null ? "a:p" : source[(first.Start + 1)..(first.Start + 1 + source.AsSpan(first.Start + 1).IndexOfAny(" />\r\n\t"))];
        var prefix = name[..(name.IndexOf(':') + 1)];
        string Slice(XElem? e) => e is null ? "" : source[e.Start..e.End];
        List<ShapeTextParagraph> all = [];
        for (var i = 0; i < body.Children.Count; i++)
        {
            var p = body.Children[i];
            if (p.Name != "a:p") continue;
            List<ShapeTextPart> parts = [];
            foreach (var c in p.Children)
                switch (c.Name)
                {
                    case "a:pPr" or "a:endParaRPr": break;
                    case "a:r": parts.Add(new ShapeTextPart(ShapeTextPartKind.Run, (c.Child("a:t")?.Text ?? "").Replace('\v', '\n'), Slice(c.Child("a:rPr")), Slice(c))); break;
                    case "a:br": parts.Add(new ShapeTextPart(ShapeTextPartKind.Break, "\n", Slice(c.Child("a:rPr")), Slice(c))); break;
                    case "a:fld": parts.Add(new ShapeTextPart(ShapeTextPartKind.Field, (c.Child("a:t")?.Text ?? "").Replace('\v', '\n'), Slice(c.Child("a:rPr")), Slice(c))); break;
                    default: parts.Add(new ShapeTextPart(ShapeTextPartKind.Other, "", "", Slice(c))); break;
                }
            var between = i + 1 < body.Children.Count ? source[p.End..body.Children[i + 1].Start] : "";
            all.Add(new ShapeTextParagraph(Slice(p.Child("a:pPr")), parts, Slice(p.Child("a:endParaRPr")), Slice(p), string.IsNullOrWhiteSpace(between) ? between : ""));
        }
        if (all.Count == 0) all.Add(new ShapeTextParagraph("", [], ""));
        return new DrawingText(prefix, $"<w{TagText.DeclarationsFor(source, root, body)}>", all);
    }

    // ───────────── writing ─────────────

    internal string Write(ShapeTextParagraph p) => p.Xml ?? $"<{_prefix}p>{p.Properties}{string.Concat(p.Parts.Select(Write))}{p.End}</{_prefix}p>";

    private string Write(ShapeTextPart p) => p.Xml ?? (p.Kind == ShapeTextPartKind.Break
        ? p.Look.Length == 0 ? $"<{_prefix}br/>" : $"<{_prefix}br>{p.Look}</{_prefix}br>"
        : $"<{_prefix}r>{p.Look}<{_prefix}t>{XmlText.Content(p.Text)}</{_prefix}t></{_prefix}r>");

    private DrawingText With(IReadOnlyList<ShapeTextParagraph> paragraphs) => new(_prefix, _open, paragraphs);

    // ───────────── places ─────────────

    /// <summary>A place that exists, and not inside a field: those are taken as a whole.</summary>
    public TextSpot Settled(TextSpot at, bool forward = true)
    {
        var p = Math.Clamp(at.Paragraph, 0, Paragraphs.Count - 1);
        var offset = Math.Clamp(at.Offset, 0, Paragraphs[p].Text.Length);
        var from = 0;
        foreach (var part in Paragraphs[p].Parts)
        {
            var to = from + part.Text.Length;
            if (part.Kind == ShapeTextPartKind.Field && offset > from && offset < to) return new TextSpot(p, forward ? to : from);
            from = to;
        }
        return new TextSpot(p, offset, at.AtLineEnd);
    }

    /// <summary>What stands between two places as plain text; paragraphs and line breaks end lines.</summary>
    public string Plain(TextSpot from, TextSpot to)
    {
        var lines = new List<string>();
        for (var i = from.Paragraph; i <= to.Paragraph; i++)
        {
            var t = Paragraphs[i].Text;
            lines.Add(t[(i == from.Paragraph ? from.Offset : 0)..(i == to.Paragraph ? to.Offset : t.Length)]);
        }
        return string.Join("\r\n", lines.Select(static l => l.Replace("\n", "\r\n", StringComparison.Ordinal)));
    }

    /// <summary>The look typed letters get: that of the letter before them, at the start of a paragraph that of the one behind.</summary>
    public string LookAt(TextSpot at)
    {
        var p = Paragraphs[at.Paragraph];
        string? look = null;
        var from = 0;
        foreach (var part in p.Parts)
        {
            if (part.Kind == ShapeTextPartKind.Other) continue;
            if (from >= at.Offset && look is not null) break;
            look = part.Look;
            from += part.Text.Length;
        }
        return Clean(look ?? Renamed(p.End, "endParaRPr", "rPr"));
    }

    /// <summary>A look without the mark "this word is misspelled".</summary>
    private static string Clean(string look) => look.Contains(" err=", StringComparison.Ordinal) ? TagText.Set(look, "err", null) : look;

    private static string Renamed(string xml, string from, string to)
    {
        if (xml.Length == 0) return xml;
        var at = xml.IndexOf(from, StringComparison.Ordinal);
        if (at < 0) return xml;
        var end = xml.LastIndexOf(from, StringComparison.Ordinal);
        if (end > at) xml = string.Concat(xml.AsSpan(0, end), to, xml.AsSpan(end + from.Length));
        return string.Concat(xml.AsSpan(0, at), to, xml.AsSpan(at + from.Length));
    }

    private static string AsEnd(string look) => Renamed(look, "rPr", "endParaRPr");

    // ───────────── text ─────────────

    /// <summary>
    /// Other text between two places, in one look (null = that of the place). "\n" begins a new paragraph with the properties of the one
    /// it is in, "\v" a new line. Gives the place behind the new text.
    /// </summary>
    public (DrawingText Text, TextSpot Behind) Replace(TextSpot from, TextSpot to, string text, string? look = null)
    {
        if (to < from) (from, to) = (to, from);
        (from, to) = from == to ? (Settled(from), Settled(to)) : (Settled(from, forward: false), Settled(to));
        look ??= LookAt(from < to && from.Offset < Paragraphs[from.Paragraph].Text.Length ? new TextSpot(from.Paragraph, from.Offset + 1) : from);
        text = text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
        if (from == to && text.Length == 0) return (this, from);

        ShapeTextParagraph first = Paragraphs[from.Paragraph], last = Paragraphs[to.Paragraph];
        List<ShapeTextPart> left = Cut(first, from.Offset).Left, right = Cut(last, to.Offset).Right;
        var lines = text.Split('\n');
        List<ShapeTextParagraph> made = [];
        for (var i = 0; i < lines.Length; i++)
        {
            List<ShapeTextPart> parts = [];
            if (i == 0) parts.AddRange(left);
            foreach (var (n, line) in lines[i].Split('\v').Index())
            {
                if (n > 0) parts.Add(new ShapeTextPart(ShapeTextPartKind.Break, "\n", look));
                var clean = new string([.. line.Where(static c => c >= ' ' || c == '\t')]);
                if (clean.Length == 0) continue;
                // letters behind letters of the same look belong to them
                if (parts.Count > 0 && parts[^1] is { Kind: ShapeTextPartKind.Run } before && Clean(before.Look) == look) parts[^1] = new ShapeTextPart(ShapeTextPartKind.Run, before.Text + clean, look);
                else parts.Add(new ShapeTextPart(ShapeTextPartKind.Run, clean, look));
            }
            if (i == lines.Length - 1)
            {
                if (right.Count > 0 && parts.Count > 0 && parts[^1] is { Kind: ShapeTextPartKind.Run, Xml: null } a && right[0] is { Kind: ShapeTextPartKind.Run, Xml: null } b && a.Look == b.Look)
                {
                    parts[^1] = a with { Text = a.Text + b.Text };
                    right.RemoveAt(0);
                }
                // typed in front of a run: it is that run which got longer
                else if (from == to && left.Count == 0 && parts is [{ Kind: ShapeTextPartKind.Run }] && right.Count > 0 && right[0] is { Kind: ShapeTextPartKind.Run } next && Clean(next.Look) == look)
                {
                    parts[^1] = new ShapeTextPart(ShapeTextPartKind.Run, parts[^1].Text + next.Text, look);
                    right.RemoveAt(0);
                }
                parts.AddRange(right);
            }
            var empty = parts.All(static x => x.Text.Length == 0);
            var end = i == lines.Length - 1 ? last.End : "";
            // an emptied paragraph remembers the look for what is typed next
            if (empty && (end.Length == 0 || first.Text.Length > 0 || last.Text.Length > 0)) end = AsEnd(look);
            // an empty paragraph gives way to the one that moves up into it
            var properties = lines.Length == 1 && from.Paragraph < to.Paragraph && first.Text.Length == 0 && last.Text.Length > to.Offset ? last.Properties : first.Properties;
            made.Add(new ShapeTextParagraph(properties, parts, end, null, i == lines.Length - 1 ? last.After : first.After));
        }
        var behind = new TextSpot(from.Paragraph + lines.Length - 1, made[^1].Text.Length - (last.Text.Length - to.Offset));
        return (With([.. Paragraphs.Take(from.Paragraph), .. made, .. Paragraphs.Skip(to.Paragraph + 1)]), behind);
    }

    /// <summary>The parts before and behind a place; a run is cut in two.</summary>
    private static (List<ShapeTextPart> Left, List<ShapeTextPart> Right) Cut(ShapeTextParagraph p, int at)
    {
        List<ShapeTextPart> left = [], right = [];
        var from = 0;
        foreach (var part in p.Parts)
        {
            var to = from + part.Text.Length;
            if (to <= at) left.Add(part);
            else if (from >= at) right.Add(part);
            else
            {
                var look = Clean(part.Look);
                left.Add(new ShapeTextPart(ShapeTextPartKind.Run, part.Text[..(at - from)], look));
                right.Add(new ShapeTextPart(ShapeTextPartKind.Run, part.Text[(at - from)..], look));
            }
            from = to;
        }
        return (left, right);
    }

    // ───────────── pieces to copy ─────────────

    /// <summary>
    /// A part of the text that stands for itself, always with the prefix "a:". What only means something in its own file stays behind: links,
    /// pictures of bullets, equations; a field becomes its text.
    /// </summary>
    /// <param name="fixedBy">The theme of this file, for a text that leaves it: its colors and fonts become fixed ones. null = the theme goes on giving them.</param>
    public IReadOnlyList<ShapeTextParagraph> Piece(TextSpot from, TextSpot to, Theme? fixedBy = null)
    {
        if (to < from) (from, to) = (to, from);
        (from, to) = (Settled(from, forward: false), Settled(to));
        var made = new List<ShapeTextParagraph>();
        for (var i = from.Paragraph; i <= to.Paragraph; i++)
        {
            var p = Paragraphs[i];
            var parts = i == to.Paragraph ? Cut(p, to.Offset).Left : p.Parts;
            if (i == from.Paragraph) parts = Cut(p with { Parts = parts }, from.Offset).Right;
            made.Add(new ShapeTextParagraph(Portable(p.Properties, fixedBy),
                [.. parts.Where(static x => x.Kind != ShapeTextPartKind.Other).Select(x => new ShapeTextPart(x.Kind == ShapeTextPartKind.Break ? ShapeTextPartKind.Break : ShapeTextPartKind.Run, x.Text, Portable(x.Look, fixedBy)))], Portable(p.End, fixedBy)));
        }
        return made;
    }

    private string Portable(string piece, Theme? theme) => piece.Length == 0 ? "" : Portable(XmlParser.Parse(_open + piece + Close).Children[0], theme);

    private static string Portable(XElem e, Theme? theme)
    {
        if (!e.Name.StartsWith("a:", StringComparison.Ordinal) || e.Name is "a:hlinkClick" or "a:hlinkMouseOver" or "a:extLst" or "a:buBlip" or "a:blipFill") return "";
        if (theme is not null && e.Name == "a:schemeClr" && theme.DrawingColor(e) is { } c)
            return $"<a:srgbClr val=\"{c.Hex}\"" + (c.A == 255 ? "/>" : string.Create(CultureInfo.InvariantCulture, $"><a:alpha val=\"{(int)Math.Round(c.A / 255.0 * 100000)}\"/></a:srgbClr>"));
        var sb = new System.Text.StringBuilder("<").Append(e.Name);
        foreach (var a in e.Attrs)
        {
            if (a.Name.Contains(':') || a.Name is "xmlns" or "err" or "dirty" or "smtClean") continue;
            var value = theme is not null && a.Name == "typeface" ? a.Value switch { "+mn-lt" => theme.MinorLatin, "+mj-lt" => theme.MajorLatin, var v => v } : a.Value;
            if (theme is not null && a.Name == "typeface" && value.StartsWith('+')) return ""; // the theme's fonts for other scripts
            sb.Append(' ').Append(a.Name).Append("=\"").Append(XmlText.Attr(value)).Append('"');
        }
        if (e.Children.Count == 0) return sb.Append("/>").ToString();
        sb.Append('>');
        foreach (var x in e.Children) sb.Append(Portable(x, theme));
        return sb.Append("</").Append(e.Name).Append('>').ToString();
    }

    private static readonly DrawingText Loose = new("a:", $"<w xmlns:a=\"{Namespaces.A}\">", []);

    /// <summary>A piece as text for the clipboard.</summary>
    public static string WritePiece(IReadOnlyList<ShapeTextParagraph> piece) => $"<a:txBody xmlns:a=\"{Namespaces.A}\">{string.Concat(piece.Select(Loose.Write))}</a:txBody>";

    /// <summary>What <see cref="WritePiece"/> wrote; null when it is something else.</summary>
    public static IReadOnlyList<ShapeTextParagraph>? ReadPiece(string xml)
    {
        try
        {
            var root = XmlParser.Parse(xml);
            if (root.Name != "a:txBody") return null;
            var text = Read(xml, root, root);
            return text.Piece(default, text.End);
        }
        catch (Exception ex) when (ex is System.IO.InvalidDataException or FormatException or ArgumentException or IndexOutOfRangeException)
        {
            return null;
        }
    }

    /// <summary>
    /// Puts a piece between two places. Its letters keep their looks; its paragraphs keep their properties where they stand for themselves:
    /// text inside of a paragraph takes those of that paragraph.
    /// </summary>
    public (DrawingText Text, TextSpot Behind) Replace(TextSpot from, TextSpot to, IReadOnlyList<ShapeTextParagraph> piece)
    {
        if (piece.Count == 0) return (this, from);
        if (to < from) (from, to) = (to, from);
        (from, to) = from == to ? (Settled(from), Settled(to)) : (Settled(from, forward: false), Settled(to));
        ShapeTextParagraph first = Paragraphs[from.Paragraph], last = Paragraphs[to.Paragraph];
        List<ShapeTextPart> left = Cut(first, from.Offset).Left, right = Cut(last, to.Offset).Right;
        bool opens = left.All(static x => x.Text.Length == 0), closes = right.All(static x => x.Text.Length == 0);
        string Own(string s) => _prefix == "a:" ? s : s.Replace("<a:", "<" + _prefix, StringComparison.Ordinal).Replace("</a:", "</" + _prefix, StringComparison.Ordinal);
        var made = new List<ShapeTextParagraph>();
        for (var i = 0; i < piece.Count; i++)
        {
            bool head = i == 0, tail = i == piece.Count - 1;
            List<ShapeTextPart> parts = [.. piece[i].Parts.Select(x => x with { Look = Own(x.Look), Xml = null })];
            if (head) parts.InsertRange(0, left);
            if (tail) parts.AddRange(right);
            for (var k = parts.Count - 1; k > 0; k--)
                if (parts[k] is { Kind: ShapeTextPartKind.Run } b && parts[k - 1] is { Kind: ShapeTextPartKind.Run } a && (a.Xml is null || b.Xml is null) && a.Look == b.Look)
                {
                    parts[k - 1] = a with { Text = a.Text + b.Text, Xml = null };
                    parts.RemoveAt(k);
                }
            // a paragraph with other text in it stays what it is; one that says nothing takes after its neighbor
            var around = head ? first.Properties : last.Properties;
            var free = (!head || opens) && (!tail || closes);
            var properties = free && piece[i].Properties.Length > 0 ? Own(piece[i].Properties) : around;
            var end = tail ? last.End.Length > 0 || parts.Exists(static x => x.Text.Length > 0) ? last.End : Own(piece[i].End) : Own(piece[i].End);
            made.Add(new ShapeTextParagraph(properties, parts, end, null, tail ? last.After : first.After));
        }
        var behind = new TextSpot(from.Paragraph + piece.Count - 1, made[^1].Text.Length - (last.Text.Length - to.Offset));
        return (With([.. Paragraphs.Take(from.Paragraph), .. made, .. Paragraphs.Skip(to.Paragraph + 1)]), behind);
    }

    // ───────────── looks ─────────────

    /// <summary>A look with something changed.</summary>
    public string Changed(string look, LetterChange c)
    {
        if (look.Length == 0) look = $"<{_prefix}rPr/>";
        static string Hundredths(double v) => ((int)Math.Round(v * 100)).ToString(CultureInfo.InvariantCulture);
        if (c.Size is { } size) look = TagText.Set(look, "sz", Hundredths(Math.Clamp(size, 1, 4000)));
        if (c.Bold is { } b) look = TagText.Set(look, "b", b ? "1" : "0");
        if (c.Italic is { } i) look = TagText.Set(look, "i", i ? "1" : "0");
        if (c.Underline is { } u) look = TagText.Set(look, "u", u);
        if (c.Strike is { } s) look = TagText.Set(look, "strike", s ? "sngStrike" : "noStrike");
        if (c.Baseline is { } raised && (raised != 0 || look.Contains(" baseline=", StringComparison.Ordinal))) look = TagText.Set(look, "baseline", ((int)Math.Round(raised * 100000)).ToString(CultureInfo.InvariantCulture));
        if (c.Font is null && c.Color is null) return look;
        return Patched(look, (p, e) =>
        {
            if (c.Color is { Color: not null } color) ObjectEditor.PutFill(p, e, ObjectEditor.FillXml(color), LookOrder);
            else if (c.Color is not null)
                foreach (var f in e.Children.Where(static x => x.Name.EndsWith("Fill", StringComparison.Ordinal))) p.Remove(f);
            if (c.Font is not { } font) return;
            foreach (var name in new[] { "a:latin", "a:cs" }) p.Set(e, name, $"<{name} typeface=\"{XmlText.Attr(font)}\"/>", LookOrder);
        });
    }

    private string Patched(string piece, Action<XmlPatch, XElem> change)
    {
        if (piece.EndsWith("/>", StringComparison.Ordinal) && TagText.EndOfStart(piece) == piece.Length)
            piece = $"{piece.AsSpan(0, piece.Length - 2).TrimEnd()}></{piece[1..piece.AsSpan().IndexOfAny(" />\r\n\t")]}>"; // several things can go inside
        var full = _open + piece + Close;
        var root = XmlParser.Parse(full);
        var p = new XmlPatch(full, root, charts: false);
        change(p, root.Children[0]);
        return p.Apply()[_open.Length..^Close.Length];
    }

    /// <summary>Changes the look of the letters between two places, and of the ends of paragraphs that are inside.</summary>
    public DrawingText Format(TextSpot from, TextSpot to, LetterChange change)
    {
        if (to < from) (from, to) = (to, from);
        (from, to) = (Settled(from, forward: false), Settled(to));
        var all = Paragraphs.ToArray();
        for (var i = from.Paragraph; i <= to.Paragraph; i++)
        {
            var p = all[i];
            int a = i == from.Paragraph ? from.Offset : 0, b = i == to.Paragraph ? to.Offset : p.Text.Length;
            List<ShapeTextPart> parts = [];
            var at = 0;
            foreach (var part in p.Parts)
            {
                int start = at, end = at += part.Text.Length;
                int x = Math.Max(a, start), y = Math.Min(b, end);
                if (y <= x || part.Kind == ShapeTextPartKind.Other)
                {
                    parts.Add(part);
                    continue;
                }
                var look = Changed(Clean(part.Look), change);
                if (look == part.Look) parts.Add(part);
                else if (part.Kind == ShapeTextPartKind.Field)
                    parts.Add(part with { Look = look, Xml = part.Look.Length > 0 ? ReplaceFirst(part.Xml!, part.Look, look) : part.Xml!.Insert(TagText.EndOfStart(part.Xml), look) });
                else if (part.Kind == ShapeTextPartKind.Break) parts.Add(new ShapeTextPart(ShapeTextPartKind.Break, "\n", look));
                else
                {
                    if (x > start) parts.Add(new ShapeTextPart(ShapeTextPartKind.Run, part.Text[..(x - start)], Clean(part.Look)));
                    Add(new ShapeTextPart(ShapeTextPartKind.Run, part.Text[(x - start)..(y - start)], look));
                    if (y < end) parts.Add(new ShapeTextPart(ShapeTextPartKind.Run, part.Text[(y - start)..], Clean(part.Look)));
                }
            }
            // the end of a paragraph has a look too: it is seen when the paragraph is empty
            var tail = p.End;
            if (b == p.Text.Length && (p.Text.Length == 0 || tail.Length > 0 && (i < to.Paragraph || a == 0))) tail = AsEnd(Changed(Renamed(tail, "endParaRPr", "rPr"), change));
            if (tail != p.End || !parts.SequenceEqual(p.Parts)) all[i] = new ShapeTextParagraph(p.Properties, parts, tail, null, p.After);

            void Add(ShapeTextPart next)
            {
                if (parts.Count > 0 && parts[^1] is { Kind: ShapeTextPartKind.Run, Xml: null } before && before.Look == next.Look) parts[^1] = before with { Text = before.Text + next.Text };
                else parts.Add(next);
            }
        }
        return With(all);

        static string ReplaceFirst(string s, string old, string now) => s.IndexOf(old, StringComparison.Ordinal) is >= 0 and var i ? string.Concat(s.AsSpan(0, i), now, s.AsSpan(i + old.Length)) : s;
    }

    /// <summary>Its place in the levels of a list, 0-based.</summary>
    public int LevelOf(int paragraph) => Paragraphs[paragraph].Properties is { Length: > 0 } p ? XmlParser.Parse(_open + p + Close).Children[0].Int("lvl") ?? 0 : 0;

    public bool IsNumbered(int paragraph) => Paragraphs[paragraph].Properties.Contains("buAutoNum", StringComparison.Ordinal);

    /// <summary>"l", "ctr", "r" or "just" for whole paragraphs.</summary>
    public DrawingText Align(int first, int last, string how) => Paragraph(first, last, p => TagText.Set(p, "algn", how));

    private DrawingText Paragraph(int first, int last, Func<string, string> change)
    {
        var all = Paragraphs.ToArray();
        for (var i = first; i <= last; i++)
        {
            var now = change(all[i].Properties.Length > 0 ? all[i].Properties : $"<{_prefix}pPr/>");
            if (now != all[i].Properties) all[i] = new ShapeTextParagraph(now, all[i].Parts, all[i].End, null, all[i].After);
        }
        return With(all);
    }

    public bool HasBullet(int paragraph) => Paragraphs[paragraph].Properties is { Length: > 0 } p && Bullets.Any(b => p.Contains(b[2..], StringComparison.Ordinal));

    /// <summary>The paragraph stops being a point of a list.</summary>
    public DrawingText WithoutBullet(int paragraph) => Paragraph(paragraph, paragraph, p => TagText.Set(TagText.Set(Patched(p, (patch, e) =>
    {
        foreach (var c in e.Children)
            if (Bullets.Contains(c.Name)) patch.Replace(c, "<a:buNone/>");
    }), "marL", null), "indent", null));
}
