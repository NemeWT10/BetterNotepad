using System.Collections.Immutable;
using System.Text;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Slides.Model;

/// <summary>Text up to (not including) <see cref="End"/> with one formatting; it starts where the previous span ends.</summary>
public readonly record struct TextSpan(int End, RunProps Props);

/// <summary>Something that sits in the text like a character: a field, an equation.</summary>
public abstract class TextObject
{
    private Fragment? _fragment;

    /// <summary>The element as it stands in the paragraph.</summary>
    public required string Xml { get; init; }

    public XElem Element => (_fragment ??= Fragment.Parse(Xml)).Element;
}

/// <summary>
/// A slide number, date or other text the program keeps up to date (a:fld). Its formatting is that of its span; <see cref="Shown"/>
/// is what the file last showed.
/// </summary>
public sealed class FieldObject : TextObject
{
    /// <summary>"slidenum", "datetime1"… "datetime13", "datetimeFigureOut", "footer"….</summary>
    public required string Type { get; init; }
    public required string Shown { get; init; }

    public bool IsSlideNumber => Type == "slidenum";
    public bool IsDate => Type.StartsWith("datetime", StringComparison.Ordinal);
}

/// <summary>An equation (a14:m); <see cref="Math"/> is the m:oMath or m:oMathPara inside.</summary>
public sealed class EquationObject : TextObject
{
    public XElem? Math => Element.Name is "m:oMath" or "m:oMathPara" ? Element : Element.Descendants().FirstOrDefault(static d => d.Name is "m:oMathPara" or "m:oMath");

    /// <summary>On a line of its own.</summary>
    public bool Display => Math?.Name == "m:oMathPara";
}

/// <summary>Content of a paragraph this app does not know; kept, takes no space.</summary>
public sealed class UnknownText : TextObject;

public readonly record struct TextObjectAt(int Offset, TextObject Object);

/// <summary>
/// A paragraph of a shape's text. Immutable. <see cref="Text"/> holds the characters the caret can stand between: line breaks are
/// "\n", every <see cref="Object"/> character has its entry in <see cref="Objects"/>, spans cover the text without gaps.
/// </summary>
public sealed class TextParagraph
{
    public const char Object = '\uFFFC', LineBreak = '\n', Tab = '\t';

    private sealed record Content(string Text, ImmutableArray<TextSpan> Spans, ImmutableArray<TextObjectAt> Objects, ParaProps Props, RunProps End);

    private readonly Fragment? _source;
    private Content? _content;
    private string? _xml;

    /// <summary>A paragraph as it stands in the file.</summary>
    internal TextParagraph(Fragment source) => _source = source;

    /// <summary>A new or changed one.</summary>
    internal TextParagraph(string text, ImmutableArray<TextSpan> spans, ImmutableArray<TextObjectAt> objects, ParaProps props, RunProps end) => _content = new Content(text, spans, objects, props, end);

    public static readonly TextParagraph Empty = new("", [], [], ParaProps.Empty, RunProps.Empty);

    private Content Read
    {
        get
        {
            if (_content is { } c) return c;
            Interlocked.CompareExchange(ref _content, ReadContent(_source!), null);
            return _content;
        }
    }

    public string Text => Read.Text;

    /// <summary>Ascending ends; the last equals the text length. Empty for an empty paragraph.</summary>
    public ImmutableArray<TextSpan> Spans => Read.Spans;

    public ImmutableArray<TextObjectAt> Objects => Read.Objects;

    public ParaProps Props => Read.Props;

    /// <summary>Formatting of the end of the paragraph (a:endParaRPr): what typing into an empty paragraph uses, also its height.</summary>
    public RunProps EndProps => Read.End;

    /// <summary>0 … 8.</summary>
    public int Level => Props.Level;

    public int Length => Text.Length;

    /// <summary>The a:p as it is saved.</summary>
    public string Xml => _xml ??= _source is { } s ? s.Xml : Write();

    /// <summary>The text with fields as last shown, equations left out.</summary>
    public string PlainText
    {
        get
        {
            if (Objects.IsEmpty) return Text;
            var sb = new StringBuilder();
            var at = 0;
            foreach (var (offset, o) in Objects)
            {
                sb.Append(Text, at, offset - at).Append(o is FieldObject f ? f.Shown : "");
                at = offset + 1;
            }
            return sb.Append(Text, at, Text.Length - at).ToString();
        }
    }

    public RunProps PropsAt(int offset)
    {
        foreach (var s in Spans)
            if (offset < s.End) return s.Props;
        return Spans.IsEmpty ? EndProps : Spans[^1].Props;
    }

    /// <summary>What typed text at this place looks like: as the character before it, at the start as the one after.</summary>
    public RunProps TypingProps(int offset) => PropsAt(offset > 0 ? offset - 1 : 0);

    public TextObject? ObjectAt(int offset)
    {
        foreach (var o in Objects)
            if (o.Offset == offset) return o.Object;
        return null;
    }

    public override string ToString() => Text.Length > 60 ? Text[..60] + "…" : Text;

    // ───────────── reading and writing ─────────────

    private static Content ReadContent(Fragment f)
    {
        var text = new StringBuilder();
        var spans = new List<TextSpan>();
        var objects = new List<TextObjectAt>();
        ParaProps props = ParaProps.Empty;
        RunProps end = RunProps.Empty;
        RunProps? last = null;
        foreach (var c in f.Element.Children)
            switch (c.Name)
            {
                case "a:pPr": props = ParaProps.From(f.Slice(c)); break;
                case "a:endParaRPr": end = RunProps.From(f.Slice(c)); break;
                case "a:r": Add(Characters(c.Child("a:t")?.Text ?? ""), Props(c)); break;
                case "a:br": Add("\n", Props(c)); break;
                case "a:fld":
                    objects.Add(new TextObjectAt(text.Length, new FieldObject { Xml = f.Slice(c), Type = c["type"] ?? "", Shown = Characters(c.Child("a:t")?.Text ?? "") }));
                    Add("\uFFFC", Props(c));
                    break;
                default:
                    objects.Add(new TextObjectAt(text.Length, c.Name == "a14:m" || c.Descendant("a14:m") is not null ? new EquationObject { Xml = f.Slice(c) } : new UnknownText { Xml = f.Slice(c) }));
                    Add("\uFFFC", last ?? RunProps.Empty);
                    break;
            }
        return new Content(text.ToString(), [.. spans], [.. objects], props, end);

        RunProps Props(XElem run)
        {
            if (run.Child("a:rPr") is not { } e) return RunProps.Empty;
            var xml = f.Slice(e);
            return last?.Xml == xml ? last : RunProps.From(xml);
        }

        void Add(string s, RunProps p)
        {
            last = p;
            if (s.Length == 0) return;
            text.Append(s);
            if (spans.Count > 0 && spans[^1].Props.Equals(p)) spans[^1] = new TextSpan(text.Length, spans[^1].Props);
            else spans.Add(new TextSpan(text.Length, p));
        }

        // one character stays one position; the object character of a text would look like an object
        static string Characters(string s) => s.AsSpan().IndexOfAny('\r', '\n', '\uFFFC') < 0 ? s : s.Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ').Replace('\uFFFC', ' ');
    }

    private string Write()
    {
        var c = _content!;
        var sb = new StringBuilder("<a:p>").Append(c.Props.Xml);
        var at = 0;
        var next = 0;
        foreach (var (end, props) in c.Spans)
        {
            var from = at;
            for (; at < end; at++)
            {
                var ch = c.Text[at];
                if (ch is not (LineBreak or Object)) continue;
                Run(from, at, props);
                from = at + 1;
                if (ch == LineBreak) sb.Append(props.Xml.Length == 0 ? "<a:br/>" : "<a:br>" + props.Xml + "</a:br>");
                else
                {
                    while (next < c.Objects.Length && c.Objects[next].Offset < at) next++;
                    if (next < c.Objects.Length && c.Objects[next].Offset == at) sb.Append(c.Objects[next].Object is FieldObject f ? Field(f, props) : c.Objects[next].Object.Xml);
                }
            }
            Run(from, end, props);
        }
        return sb.Append(c.End.As("a:endParaRPr")).Append("</a:p>").ToString();

        void Run(int from, int to, RunProps props)
        {
            if (to > from) sb.Append("<a:r>").Append(props.Xml).Append("<a:t>").Append(XmlText.Content(c.Text[from..to])).Append("</a:t></a:r>");
        }

        // the formatting may have changed since the field was read
        static string Field(FieldObject f, RunProps props)
        {
            var of = new Fragment(f.Xml, f.Element);
            var own = of.Element.Child("a:rPr");
            if ((own is null ? "" : of.Slice(own)) == props.Xml) return f.Xml;
            var edit = new XmlEdit(of);
            edit.Set(of.Element, "a:rPr", props.Xml.Length == 0 ? null : props.Xml, ["a:rPr", "a:pPr", "a:t"]);
            return edit.Apply();
        }
    }
}

public enum AutofitKind : byte
{
    /// <summary>Text may run over the shape.</summary>
    None,
    /// <summary>The text is made smaller to fit; the file says by how much.</summary>
    Shrink,
    /// <summary>The shape grows with its text.</summary>
    Grow,
}

/// <summary>
/// All text of a shape or table cell: its settings (a:bodyPr), its own styles by level (a:lstStyle) and its paragraphs. Immutable.
/// </summary>
public sealed class TextBody
{
    private readonly Fragment _frame;
    private readonly int _from, _to;
    private readonly bool _whole;
    private string? _xml;

    private TextBody(Fragment frame, int from, int to, ImmutableArray<TextParagraph> paragraphs, bool whole) => (_frame, _from, _to, Paragraphs, _whole) = (frame, from, to, paragraphs, whole);

    /// <summary>At least one.</summary>
    public ImmutableArray<TextParagraph> Paragraphs { get; }

    /// <summary>a:bodyPr.</summary>
    public XElem? Properties => _frame.Element.Child("a:bodyPr");

    /// <summary>a:lstStyle.</summary>
    public XElem? ListStyle => _frame.Element.Child("a:lstStyle");

    internal Fragment Frame => _frame;

    /// <summary>The element as it is saved.</summary>
    public string Xml => _xml ??= _whole ? _frame.Xml : Compose();

    /// <summary>Paragraphs as lines.</summary>
    public string PlainText => Paragraphs.Length == 1 ? Paragraphs[0].PlainText : string.Join('\n', Paragraphs.Select(static p => p.PlainText));

    public bool IsEmpty => Paragraphs.Length == 1 && Paragraphs[0].Length == 0;

    /// <summary>The text has a formula in it: such a shape is saved with a stand-in for older programs.</summary>
    public bool HasEquation => Paragraphs.Any(static p => p.Objects.Any(static o => o.Object is EquationObject));

    internal static TextBody Read(Fragment f)
    {
        var e = f.Element;
        if (e.ContentStart == e.End)
        {
            // <p:txBody/>
            var tag = f.Xml[..^2].TrimEnd();
            var end = tag.IndexOfAny([' ', '\t', '\r', '\n']);
            f = Fragment.Parse($"{tag}><a:bodyPr/><a:lstStyle/></{(end < 0 ? tag[1..] : tag[1..end])}>");
            e = f.Element;
        }
        List<TextParagraph> list = [];
        int from = -1, to = -1;
        foreach (var c in e.Children)
        {
            if (c.Name != "a:p") continue;
            list.Add(new TextParagraph(new Fragment(f.Source, c)));
            if (from < 0) from = c.Start;
            to = c.End;
        }
        return list.Count > 0 ? new TextBody(f, from, to, [.. list], true) : new TextBody(f, e.ContentEnd, e.ContentEnd, [TextParagraph.Empty], false);
    }

    /// <summary>The same settings with other paragraphs.</summary>
    internal TextBody With(ImmutableArray<TextParagraph> paragraphs) => new(_frame, _from, _to, paragraphs.IsEmpty ? [TextParagraph.Empty] : paragraphs, false);

    internal TextBody With(int index, TextParagraph paragraph) => With(Paragraphs.SetItem(index, paragraph));

    /// <summary>Changes settings or styles; the paragraphs stay the same objects.</summary>
    internal TextBody Change(Action<XmlEdit, XElem> change)
    {
        var edit = new XmlEdit(_frame);
        change(edit, _frame.Element);
        if (!edit.Any) return this;
        edit.Replace(_from, _to, "<a:p/>", last: true);
        var f = Fragment.Parse(edit.Apply());
        var p = f.Element.Child("a:p")!;
        return new TextBody(f, p.Start, p.End, Paragraphs, false);
    }

    private string Compose()
    {
        var sb = new StringBuilder();
        sb.Append(_frame.Source, _frame.Element.Start, _from - _frame.Element.Start);
        foreach (var p in Paragraphs) sb.Append(p.Xml);
        return sb.Append(_frame.Source, _to, _frame.Element.End - _to).ToString();
    }
}
