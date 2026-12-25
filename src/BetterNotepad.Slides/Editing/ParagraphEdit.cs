using System.Collections.Immutable;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Editing;

/// <summary>Edits of single paragraphs and of a text's paragraphs as pure functions: spans go on covering the text, objects move along.</summary>
internal static class ParagraphEdit
{
    private static TextParagraph Make(TextParagraph of, string text, List<TextSpan> spans, ImmutableArray<TextObjectAt> objects) => new(text, [.. spans], objects, of.Props, of.EndProps);

    private static void Add(List<TextSpan> spans, int end, RunProps props)
    {
        var from = spans.Count > 0 ? spans[^1].End : 0;
        if (end <= from) return;
        if (spans.Count > 0 && spans[^1].Props.Equals(props)) spans[^1] = new TextSpan(end, spans[^1].Props);
        else spans.Add(new TextSpan(end, props));
    }

    public static TextParagraph Insert(TextParagraph p, int at, string text, RunProps props)
    {
        if (text.Length == 0) return p;
        return Insert(p, at, new TextParagraph(text, [new TextSpan(text.Length, props)], [], ParaProps.Empty, RunProps.Empty));
    }

    /// <summary>Puts the content of another paragraph into this one; arrangement and end stay this one's.</summary>
    public static TextParagraph Insert(TextParagraph p, int at, TextParagraph what)
    {
        if (what.Length == 0) return p;
        var spans = new List<TextSpan>(p.Spans.Length + what.Spans.Length + 1);
        foreach (var s in p.Spans) Add(spans, Math.Min(s.End, at), s.Props);
        foreach (var s in what.Spans) Add(spans, at + s.End, s.Props);
        foreach (var s in p.Spans)
            if (s.End > at) Add(spans, s.End + what.Length, s.Props);
        ImmutableArray<TextObjectAt> objects = p.Objects.IsEmpty && what.Objects.IsEmpty ? []
            : [.. p.Objects.Where(o => o.Offset < at), .. what.Objects.Select(o => o with { Offset = o.Offset + at }), .. p.Objects.Where(o => o.Offset >= at).Select(o => o with { Offset = o.Offset + what.Length })];
        return Make(p, p.Text.Insert(at, what.Text), spans, objects);
    }

    public static TextParagraph Insert(TextParagraph p, int at, TextObject o, RunProps props) =>
        Insert(p, at, new TextParagraph("\uFFFC", [new TextSpan(1, props)], [new TextObjectAt(0, o)], ParaProps.Empty, RunProps.Empty));

    /// <summary>What a stretch holds, as a paragraph with the same arrangement.</summary>
    public static TextParagraph Slice(TextParagraph p, int from, int to)
    {
        if (from <= 0 && to >= p.Length) return p;
        var spans = new List<TextSpan>();
        foreach (var s in p.Spans) Add(spans, Math.Min(s.End, to) - from, s.Props);
        return Make(p, p.Text[from..to], spans, p.Objects.IsEmpty ? [] : [.. p.Objects.Where(o => o.Offset >= from && o.Offset < to).Select(o => o with { Offset = o.Offset - from })]);
    }

    /// <summary>A paragraph that loses all its text keeps the look of its first character for what is typed next.</summary>
    public static TextParagraph Delete(TextParagraph p, int from, int to)
    {
        if (to <= from) return p;
        var spans = new List<TextSpan>();
        foreach (var s in p.Spans) Add(spans, s.End <= from ? s.End : s.End <= to ? from : s.End - (to - from), s.Props);
        var rest = Make(p, p.Text.Remove(from, to - from), spans, p.Objects.IsEmpty ? [] : [.. p.Objects.Where(o => o.Offset < from), .. p.Objects.Where(o => o.Offset >= to).Select(o => o with { Offset = o.Offset - (to - from) })]);
        return rest.Length > 0 ? rest : new TextParagraph("", [], [], p.Props, PropsEdit.WithoutLinks(p.PropsAt(from)));
    }

    public static TextParagraph With(TextParagraph p, ParaProps props) => props.Equals(p.Props) ? p : new TextParagraph(p.Text, p.Spans, p.Objects, props, p.EndProps);

    public static TextParagraph WithEnd(TextParagraph p, RunProps end) => end.Equals(p.EndProps) ? p : new TextParagraph(p.Text, p.Spans, p.Objects, p.Props, end);

    /// <summary>Text of the same length in its place.</summary>
    public static TextParagraph WithSameLength(TextParagraph p, string text) => text == p.Text ? p : new TextParagraph(text, p.Spans, p.Objects, p.Props, p.EndProps);

    /// <summary>Changes the formatting of a stretch; of the paragraph's end too when it reaches there.</summary>
    public static TextParagraph Map(TextParagraph p, int from, int to, Func<RunProps, RunProps> change, bool end)
    {
        var spans = new List<TextSpan>(p.Spans.Length + 2);
        foreach (var s in p.Spans)
        {
            var start = spans.Count > 0 ? spans[^1].End : 0;
            if (s.End <= from || start >= to)
            {
                Add(spans, s.End, s.Props);
                continue;
            }
            Add(spans, Math.Max(start, from), s.Props);
            Add(spans, Math.Min(s.End, to), change(s.Props));
            Add(spans, s.End, s.Props);
        }
        var props = end ? change(p.EndProps) : p.EndProps;
        return props.Equals(p.EndProps) && spans.Count == p.Spans.Length && spans.SequenceEqual(p.Spans) ? p : new TextParagraph(p.Text, [.. spans], p.Objects, p.Props, props);
    }

    // ───────────── texts ─────────────

    /// <summary>The text without a stretch; what is left of the first and the last paragraph becomes one.</summary>
    public static TextBody Delete(TextBody body, TextPosition start, TextPosition end)
    {
        if (start >= end) return body;
        TextParagraph first = body.Paragraphs[start.Paragraph], last = body.Paragraphs[end.Paragraph];
        if (start.Paragraph == end.Paragraph) return body.With(start.Paragraph, Delete(first, start.Offset, end.Offset));
        var tail = Slice(last, end.Offset, last.Length);
        // an emptied first paragraph gives its place away with its bullet
        var joined = start.Offset == 0 && tail.Length > 0 ? tail : Insert(Slice(first, 0, start.Offset), start.Offset, tail);
        if (joined.Length == 0) joined = new TextParagraph("", [], [], first.Props, first.Length > 0 ? PropsEdit.WithoutLinks(first.PropsAt(0)) : first.EndProps);
        else if (start.Offset > 0) joined = WithEnd(joined, last.EndProps);
        return body.With([.. body.Paragraphs.Take(start.Paragraph), joined, .. body.Paragraphs.Skip(end.Paragraph + 1)]);
    }

    /// <summary>Puts paragraphs in at a place: the first joins what stands before it, the last what stands behind.</summary>
    public static (TextBody Body, TextPosition End) Insert(TextBody body, TextPosition at, ImmutableArray<TextParagraph> what)
    {
        var p = body.Paragraphs[at.Paragraph];
        if (what.IsEmpty) return (body, at);
        if (what.Length == 1) return (body.With(at.Paragraph, Insert(p, at.Offset, what[0])), at.At(at.Offset + what[0].Length));
        var head = Slice(p, 0, at.Offset);
        var first = at.Offset == 0 ? what[0] : Insert(head, at.Offset, what[0]);
        var last = Insert(what[^1], what[^1].Length, Slice(p, at.Offset, p.Length));
        if (at.Offset < p.Length || what[^1].EndProps.Xml.Length == 0) last = WithEnd(last, p.EndProps);
        return (body.With([.. body.Paragraphs.Take(at.Paragraph), first, .. what.Skip(1).Take(what.Length - 2), last, .. body.Paragraphs.Skip(at.Paragraph + 1)]), new TextPosition(at.Text, at.Paragraph + what.Length - 1, what[^1].Length));
    }

    /// <summary>What a stretch of a text holds.</summary>
    public static ImmutableArray<TextParagraph> Slice(TextBody body, TextPosition start, TextPosition end)
    {
        if (start.Paragraph == end.Paragraph) return [Slice(body.Paragraphs[start.Paragraph], start.Offset, end.Offset)];
        var first = body.Paragraphs[start.Paragraph];
        return [Slice(first, start.Offset, first.Length), .. body.Paragraphs.Skip(start.Paragraph + 1).Take(end.Paragraph - start.Paragraph - 1), Slice(body.Paragraphs[end.Paragraph], 0, end.Offset)];
    }
}
