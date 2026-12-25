using System.Collections.Immutable;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Word.Model;

/// <summary>
/// The text of one text box or shape inside a drawing. Immutable. Its blocks remember where they stand in the XML they were read
/// from, so an untouched paragraph of an edited box is written back letter for letter.
/// </summary>
public sealed class BoxText
{
    private readonly PartText _source;
    private readonly SourceSpan _content;
    private readonly Block[] _original;

    internal BoxText(PartText source, SourceSpan content, Block[] original, ImmutableArray<Block> blocks)
    {
        (_source, _content, _original, Blocks) = (source, content, original, blocks);
    }

    public ImmutableArray<Block> Blocks { get; }

    internal BoxText With(ImmutableArray<Block> blocks) => new(_source, _content, _original, blocks);

    /// <summary>The inside of its w:txbxContent.</summary>
    internal string Write(bool strict)
    {
        var o = new StringBuilder();
        new StoryWriter(_source, strict).Blocks(o, [.. Blocks], _original, _content.Start, _content.End);
        // a box without a paragraph makes the file a damaged one
        return o.ToString() is { Length: > 0 } s ? s : "<w:p/>";
    }
}

/// <summary>
/// The XML of a drawing as it was read or last rewritten, with the places where text of its boxes stands in it. Shared by all versions
/// of the drawing that differ only in that text.
/// </summary>
internal sealed class DrawingTemplate
{
    /// <summary>A place for text: that of a text box or shape in the drawing.</summary>
    /// <param name="Content">Its w:txbxContent; null = a shape nobody wrote into yet.</param>
    /// <param name="Shape">The wps:wsp, or the v:textbox of an old drawing.</param>
    /// <param name="Body">Where its wps:bodyPr begins: new text goes in front of it.</param>
    /// <param name="Chain">The number text boxes linked with this one know it by; the text goes on in them.</param>
    /// <param name="Outer">The old shape around a v:textbox.</param>
    internal sealed record Slot(XElem? Content, XElem Shape, int Body, string? Chain, XElem? Outer = null)
    {
        /// <summary>The same text once more for older programs (mc:Fallback).</summary>
        public XElem? Copy { get; set; }
    }

    /// <summary>A text box that shows how the text of another one goes on.</summary>
    internal readonly record struct Follower(XElem Shape, string Chain, int Number);

    private readonly List<(XElem Element, int From, int To)> _fallbacks = [];

    public DrawingTemplate(string raw)
    {
        Text = new PartText(Fragment.Wrap(raw));
        Shell = XmlParser.Parse(Text.Text).Children[0];
        var slots = new List<Slot>();
        var followers = new List<Follower>();
        Walk(Shell, null, slots, followers);
        Slots = [.. slots];
        Followers = [.. followers];
        Boxes = [.. Slots.Select(Read)];
    }

    public PartText Text { get; }

    /// <summary>The drawing itself. The text in it may be an older one, everything around is right.</summary>
    public XElem Shell { get; }

    /// <summary>The copies for older programs.</summary>
    public IEnumerable<XElem> Fallbacks => _fallbacks.Select(static f => f.Element);

    public Slot[] Slots { get; }
    public Follower[] Followers { get; }

    /// <summary>What stands in <see cref="Text"/>. Set anew only before anybody else sees the template.</summary>
    public ImmutableArray<BoxText> Boxes { get; internal set; }

    /// <summary>A look at the letters: most drawings are pictures and have no place for text.</summary>
    public static bool HasPlaces(string raw) => raw.Contains("txbxContent", StringComparison.Ordinal) || raw.Contains("bodyPr", StringComparison.Ordinal);

    private void Walk(XElem e, XElem? parent, List<Slot> slots, List<Follower> followers)
    {
        switch (e.Name)
        {
            case "mc:AlternateContent":
                // the same choice as the one that is drawn
                var choice = e.ChildrenNamed("mc:Choice").FirstOrDefault(static c => (c["Requires"] ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries).All(Namespaces.Understands));
                var fallback = e.Child("mc:Fallback");
                if (choice is null)
                {
                    if (fallback is not null) Inside(fallback);
                    return;
                }
                var from = slots.Count;
                Inside(choice);
                if (fallback is null) return;
                var copies = new List<XElem>();
                Copies(fallback, copies);
                // boxes that only show how another one goes on are empty in the old way of writing
                var own = slots.Skip(from).Where(static s => s.Content is not null).ToList();
                if (copies.Count == own.Count || copies.Count == own.Count + followers.Count && followers.Count > 0 && copies.RemoveAll(static c => c.Children.Count == 0) == followers.Count)
                    for (var i = 0; i < own.Count && i < copies.Count; i++) own[i].Copy = copies[i];
                _fallbacks.Add((fallback, from, slots.Count));
                return;
            case "wps:wsp":
                var box = e.Child("wps:txbx");
                if (e.Child("wps:linkedTxbx") is { } linked)
                {
                    if (linked["id"] is { } chain) followers.Add(new Follower(e, chain, linked.Int("seq") ?? 1));
                }
                // lines and connectors carry no text
                else if (box?.Child("w:txbxContent") is { } content) slots.Add(new Slot(content, e, 0, box["id"]));
                else if (box is null && e.Child("wps:cNvCnPr") is null && e.Child("wps:bodyPr") is { } body) slots.Add(new Slot(null, e, body.Start, null));
                return;
            case "v:textbox":
                if (e.Child("w:txbxContent") is { } old) slots.Add(new Slot(old, e, 0, null, parent));
                return;
            case "w:txbxContent": return;
        }
        Inside(e);

        void Inside(XElem x)
        {
            foreach (var c in x.Children) Walk(c, x, slots, followers);
        }

        static void Copies(XElem x, List<XElem> into)
        {
            foreach (var c in x.Children)
                if (c.Name == "w:txbxContent") into.Add(c);
                else Copies(c, into);
        }
    }

    private BoxText Read(Slot s)
    {
        var blocks = s.Content is null ? [] : new StoryReader(Text, new PropPool()).ReadAll(s.Content);
        var original = blocks.ToArray();
        // Word begins the text of a shape in the middle
        if (blocks.Count == 0 || blocks[^1] is not Paragraph) blocks.Add(new Paragraph { Text = "", Runs = [], Implied = true, Props = s.Content is null ? new ParaProps { Align = ParaAlign.Center } : ParaProps.Empty });
        return new BoxText(Text, s.Content is { } c ? new SourceSpan(c.ContentStart, c.ContentEnd) : default, original, [.. blocks]);
    }

    /// <summary>The raw XML with other text in its boxes.</summary>
    public string Compose(ImmutableArray<BoxText> now, bool strict)
    {
        var edits = new List<(int Start, int End, string With)>();
        var changed = new bool[Slots.Length];
        for (var i = 0; i < Slots.Length; i++)
        {
            if (now[i].Blocks == Boxes[i].Blocks) continue;
            changed[i] = true;
            var inside = now[i].Write(strict);
            if (Slots[i].Content is { } c)
            {
                Put(c, inside);
                if (Slots[i].Copy is { } copy) Put(copy, inside);
            }
            else edits.Add((Slots[i].Body, Slots[i].Body, "<wps:txbx><w:txbxContent>" + inside + "</w:txbxContent></wps:txbx>"));
        }
        // a copy for older programs that cannot be kept in step would show the old text
        foreach (var (e, from, to) in _fallbacks)
            if (Enumerable.Range(from, to - from).Any(i => changed[i] && Slots[i].Copy is null))
            {
                edits.RemoveAll(x => x.Start >= e.Start && x.End <= e.End);
                edits.Add((e.Start, e.End, ""));
            }
        var text = Text.Text;
        var sb = new StringBuilder(text.Length + 256);
        var at = Shell.Start;
        foreach (var (start, end, with) in edits.OrderBy(static e => e.Start))
        {
            sb.Append(text, at, start - at).Append(with);
            at = end;
        }
        return sb.Append(text, at, Shell.End - at).ToString();

        void Put(XElem c, string inside)
        {
            if (c.ContentStart < c.End)
            {
                edits.Add((c.ContentStart, c.ContentEnd, inside));
                return;
            }
            // <w:txbxContent/>
            var tag = Text.Text[c.Start..c.End];
            var name = tag[1..tag.IndexOfAny([' ', '/', '>', '\t', '\r', '\n'])];
            edits.Add((c.Start, c.End, tag[..^2] + ">" + inside + "</" + name + ">"));
        }
    }
}

/// <summary>A picture, shape, chart, text box or anything drawn: w:drawing, w:pict, w:object or an mc:AlternateContent with one of them.</summary>
public sealed class DrawingObject : InlineObject
{
    private static long _last;

    private XElem? _xml;
    private string? _raw;
    private DrawingTemplate? _template;
    private ImmutableArray<BoxText> _boxes;

    public DrawingObject() => Id = Interlocked.Increment(ref _last);

#pragma warning disable CS8618 // the raw XML is made when it is asked for
    [System.Diagnostics.CodeAnalysis.SetsRequiredMembers]
    private DrawingObject(long id, DrawingTemplate template, ImmutableArray<BoxText> boxes) => (Id, _template, _boxes) = (id, template, boxes);
#pragma warning restore CS8618

    /// <summary>The same for all versions of one drawing, another one for every copy: the text of its boxes is known by it.</summary>
    internal long Id { get; private init; }

    public override required string Raw
    {
        get => _raw ??= _template!.Compose(_boxes, strict: false);
        init => _raw = value;
    }

    /// <summary>The parsed element (parsed on first use, then kept).</summary>
    public XElem Xml => _template is not null && !IsTextChanged ? _template.Shell : _xml ??= XmlParser.Parse(Fragment.Wrap(Raw)).Children[0];

    /// <summary>The parsed element as far as it is not text of its boxes, which may be an older one. Costs nothing after each key press.</summary>
    internal XElem Shell => _template is not null || HasPlaces ? Template.Shell : Xml;

    /// <summary>The element as it goes into a file of the strict kind.</summary>
    internal string Write(bool strict) => strict && IsTextChanged ? _template!.Compose(_boxes, true) : Raw;

    internal DrawingTemplate Template
    {
        get
        {
            // the layout reads in the background: whoever is first wins, so that blocks are the same objects everywhere
            if (_template is null) Interlocked.CompareExchange(ref _template, new DrawingTemplate(_raw!), null);
            return _template;
        }
    }

    /// <summary>The texts of the boxes and shapes in it, in the order of the file. Shapes without text have an empty one.</summary>
    public ImmutableArray<BoxText> Boxes => !_boxes.IsDefault ? _boxes : HasPlaces ? Template.Boxes : [];

    private bool? _hasPlaces;

    /// <summary>Has it boxes, or shapes somebody could write into? A look at the letters, once: most drawings are pictures.</summary>
    internal bool HasPlaces => _template is not null || (_hasPlaces ??= DrawingTemplate.HasPlaces(_raw!));

    /// <summary>Text was written into it since it was read (or last rewritten).</summary>
    internal bool IsTextChanged
    {
        get
        {
            if (_boxes.IsDefault || _template is null) return false;
            for (var i = 0; i < _boxes.Length; i++)
                if (_boxes[i].Blocks != _template.Boxes[i].Blocks) return true;
            return false;
        }
    }

    /// <summary>Is there really text (or was some), not only a place for it?</summary>
    internal bool HasText(int box) => Template.Slots[box].Content is not null || Boxes[box].Blocks != Template.Boxes[box].Blocks;

    internal DrawingObject WithText(int box, ImmutableArray<Block> blocks) => new(Id, Template, Boxes.SetItem(box, Boxes[box].With(blocks)));

    /// <summary>The same drawing with other XML (size, fill, place). Text that stayed the same stays the same blocks.</summary>
    internal DrawingObject Rewritten(string raw)
    {
        if (!HasPlaces || !DrawingTemplate.HasPlaces(raw)) return new DrawingObject { Raw = raw, Id = Id };
        var template = new DrawingTemplate(raw);
        if (template.Slots.Length != Template.Slots.Length) return new DrawingObject { Raw = raw, Id = Id };
        var boxes = Boxes;
        for (var i = 0; i < boxes.Length; i++)
        {
            var same = template.Slots[i].Content is { } c ? HasText(i) && template.Text.Text.AsSpan(c.ContentStart, c.ContentEnd - c.ContentStart).SequenceEqual(Boxes[i].Write(false)) : !HasText(i);
            if (!same) return new DrawingObject { Raw = raw, Id = Id };
        }
        template.Boxes = boxes;
        return new DrawingObject(Id, template, boxes) { _raw = raw };
    }
}
