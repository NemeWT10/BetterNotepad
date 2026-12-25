using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;

namespace BetterNotepad.Word.Reading;

/// <summary>Turns the XML of one part into blocks: paragraphs with their text, spans, objects and marks, tables, markers.</summary>
internal sealed class StoryReader(PartText part, PropPool pool)
{
    private readonly PropsReader _props = new(part, pool);

    /// <summary>
    /// Fields may begin in one paragraph and end in another (a table of contents): the ids of the open ones. Negative = a field whose
    /// code did not fit in one paragraph: all its pieces are kept as they are.
    /// </summary>
    private readonly Stack<int> _openFields = new();
    private int _nextPair = 1;

    public StoryReader(string source, PropPool pool) : this(new PartText(source), pool)
    {
    }

    public PropsReader Props => _props;

    // ───────────── blocks ─────────────

    /// <summary>The blocks of a container whose children are given one by one.</summary>
    public void Read(XElem e, List<Block> into)
    {
        switch (e.Name)
        {
            case "w:p": into.Add(ReadParagraph(e)); break;
            case "w:tbl": into.Add(ReadTable(e)); break;
            case "w:sdt" or "w:customXml" or "w:ins" or "w:moveTo" or "w:smartTag":
            {
                var content = e.Name == "w:sdt" ? e.Child("w:sdtContent") : e;
                if (content is null || content.ContentStart == content.End)
                {
                    into.Add(Marker(e));
                    break;
                }
                var pair = _nextPair++;
                var start = InsideStart(content);
                into.Add(new MarkerBlock { Raw = part.Cut(e.Start, start), Kind = e.Local, Pair = pair, Source = new SourceSpan(e.Start, start) });
                foreach (var c in content.Children)
                    if (c.Start >= start) Read(c, into);
                into.Add(new MarkerBlock { Raw = part.Cut(content.ContentEnd, e.End), Kind = e.Local, Pair = pair, IsEnd = true, Source = new SourceSpan(content.ContentEnd, e.End) });
                break;
            }
            case "m:oMathPara" or "m:oMath":
                into.Add(new Paragraph
                {
                    Text = "\uFFFC", Runs = [new RunSpan(1, RunProps.Empty)], Source = new SourceSpan(e.Start, e.End),
                    Objects = [new ObjectAt(0, new MathObject { Raw = _props.Raw(e), Display = e.Name == "m:oMathPara" })],
                });
                break;
            case "w:proofErr": break;
            default: into.Add(Marker(e)); break;
        }
    }

    private MarkerBlock Marker(XElem e) => new()
    {
        Raw = _props.Raw(e), Kind = e.Local, Source = new SourceSpan(e.Start, e.End), IsEnd = e.Name is "w:bookmarkEnd" or "w:commentRangeEnd", Id = e.Int("w:id") ?? 0, Name = e["w:name"],
    };

    /// <summary>Where the content of a wrapper begins: after its own properties (w:customXmlPr, w:smartTagPr), which belong to its start.</summary>
    private static int InsideStart(XElem content) => content.Children is [{ Name: "w:customXmlPr" or "w:smartTagPr" } pr, ..] ? pr.End : content.ContentStart;

    public List<Block> ReadAll(XElem container, params ReadOnlySpan<string> skip)
    {
        var list = new List<Block>(container.Children.Count);
        foreach (var c in container.Children)
            if (!skip.Contains(c.Name)) Read(c, list);
        return list;
    }

    public Table ReadTable(XElem e)
    {
        var rows = new List<TableRow>();
        foreach (var r in Unwrapped(e, "w:tr"))
        {
            var cells = new List<TableCell>();
            foreach (var c in Unwrapped(r, "w:tc"))
            {
                var blocks = ReadAll(c, "w:tcPr");
                if (blocks.Count == 0 || blocks[^1] is not Paragraph) blocks.Add(new Paragraph { Text = "", Runs = [], Implied = true });
                cells.Add(new TableCell { Props = _props.Cell(c.Child("w:tcPr")), Blocks = [.. blocks], Source = new SourceSpan(c.Start, c.End) });
            }
            if (cells.Count == 0) continue;
            rows.Add(new TableRow { Props = _props.Row(r.Child("w:trPr"), r.Child("w:tblPrEx")), Cells = [.. cells], Attributes = AttributesOf(r), Source = new SourceSpan(r.Start, r.End) });
        }
        return new Table
        {
            Props = _props.Table(e.Child("w:tblPr")), Rows = [.. rows], Source = new SourceSpan(e.Start, e.End),
            Grid = e.Child("w:tblGrid") is { } g ? [.. g.ChildrenNamed("w:gridCol").Select(c => c.Int("w:w") ?? 0)] : [],
        };
    }

    /// <summary>Rows / cells also inside content controls and revision wrappers.</summary>
    public static IEnumerable<XElem> Unwrapped(XElem e, string name)
    {
        foreach (var c in e.Children)
        {
            if (c.Name == name) yield return c;
            else if (c.Name is "w:sdt" or "w:sdtContent" or "w:customXml" or "w:ins" or "w:moveTo" or "w:smartTag")
                foreach (var x in Unwrapped(c, name)) yield return x;
        }
    }

    /// <summary>The attributes of a start tag as written (without namespace declarations it may carry), null when there are none.</summary>
    private string? AttributesOf(XElem e)
    {
        if (e.Attrs.Length == 0) return null;
        var tag = part.Text.AsSpan(e.Start, e.ContentStart - e.Start);
        var from = tag.IndexOfAny(" \t\r\n");
        if (from < 0) return null;
        var s = tag[from..].TrimEnd("/>").Trim().ToString();
        return s.Contains("xmlns", StringComparison.Ordinal) ? null : s;
    }

    // ───────────── paragraphs ─────────────

    private sealed class Builder
    {
        public readonly StringBuilder Text = new();
        public readonly List<RunSpan> Runs = [];
        public readonly List<ObjectAt> Objects = [];
        public readonly List<MarkAt> Marks = [];

        /// <summary>Collecting a field's code (from "begin" to "separate"): the XML so far, the instruction, nested depth.</summary>
        public StringBuilder? Code;
        public StringBuilder? Instruction;
        public int CodeDepth;
        public bool CodeLocked;

        public void Add(ReadOnlySpan<char> s, RunProps p)
        {
            if (s.Length == 0) return;
            Text.Append(s);
            if (Runs.Count > 0 && ReferenceEquals(Runs[^1].Props, p)) Runs[^1] = new RunSpan(Text.Length, p);
            else Runs.Add(new RunSpan(Text.Length, p));
        }

        public void Add(char c, RunProps p) => Add([c], p);

        public void Add(InlineObject o, RunProps p)
        {
            Objects.Add(new ObjectAt(Text.Length, o));
            Add(Paragraph.Object, p);
        }

        public void Mark(InlineMark m) => Marks.Add(new MarkAt(Text.Length, m));
    }

    private Paragraph ReadParagraph(XElem e)
    {
        var b = new Builder();
        var ppr = e.Child("w:pPr");
        foreach (var c in e.Children)
            if (c.Name != "w:pPr") ReadInline(c, b);
        if (b.Code is not null) CloseCode(b, null); // the code goes on in the next paragraph: kept as it is
        return new Paragraph
        {
            Text = b.Text.ToString(), Runs = [.. b.Runs], Objects = [.. b.Objects], Marks = [.. b.Marks], Props = _props.Para(ppr), MarkProps = _props.Run(ppr?.Child("w:rPr")),
            Section = ppr?.Child("w:sectPr") is { } s ? _props.Section(s) : null, Attributes = AttributesOf(e), Source = new SourceSpan(e.Start, e.End),
        };
    }

    private void ReadInline(XElem e, Builder b)
    {
        switch (e.Name)
        {
            case "w:r": ReadRun(e, b); break;
            case "w:hyperlink":
            {
                if (e.ContentStart == e.End) break;
                var pair = _nextPair++;
                b.Mark(new InlineMark
                {
                    Kind = MarkKind.LinkStart, Raw = part.Cut(e.Start, e.ContentStart), Id = pair, Value = e["r:id"] is { } rid ? "rel:" + rid + (e["w:anchor"] is { } an ? "#" + an : "") : "#"
                        + e["w:anchor"],
                });
                foreach (var c in e.Children) ReadInline(c, b);
                b.Mark(new InlineMark { Kind = MarkKind.LinkEnd, Raw = part.Cut(e.ContentEnd, e.End), Id = pair });
                break;
            }
            case "w:fldSimple":
            {
                var id = _nextPair++;
                b.Mark(new InlineMark { Kind = MarkKind.FieldStart, Raw = StartTag(e), Id = id, Value = e["w:instr"] ?? "", Locked = e.Bool("w:fldLock") ?? false });
                foreach (var c in e.Children)
                    if (c.Name != "w:fldData") ReadInline(c, b);
                // nothing between start and end, neither text nor marks: the number gets its place
                if (b.Marks[^1] is { } last && last.Mark.Id == id && last.Offset == b.Text.Length && IsLive(e["w:instr"] ?? "")) b.Add("1", RunProps.Empty);
                b.Mark(new InlineMark { Kind = MarkKind.FieldEnd, Raw = e.ContentStart == e.End ? "</" + part.Text[(e.Start + 1)..NameEnd(e.Start + 1)] + ">" : part.Cut(e.ContentEnd, e.End),
                    Id = id });
                break;
            }
            case "w:ins" or "w:moveTo" or "w:smartTag" or "w:customXml" or "w:dir" or "w:bdo" or "w:sdt":
            {
                var content = e.Name == "w:sdt" ? e.Child("w:sdtContent") : e;
                if (content is null || content.ContentStart == content.End)
                {
                    b.Mark(new InlineMark { Kind = MarkKind.Raw, Raw = _props.Raw(e) });
                    break;
                }
                var pair = _nextPair++;
                var start = InsideStart(content);
                b.Mark(new InlineMark { Kind = MarkKind.WrapStart, Raw = part.Cut(e.Start, start), Id = pair, Value = e.Local });
                foreach (var c in content.Children)
                    if (c.Start >= start) ReadInline(c, b);
                b.Mark(new InlineMark { Kind = MarkKind.WrapEnd, Raw = part.Cut(content.ContentEnd, e.End), Id = pair, Value = e.Local });
                break;
            }
            case "w:bookmarkStart":
                b.Mark(new InlineMark { Kind = MarkKind.BookmarkStart, Raw = _props.Raw(e), Id = e.Int("w:id") ?? 0, Value = e["w:name"] });
                break;
            case "w:bookmarkEnd":
                b.Mark(new InlineMark { Kind = MarkKind.BookmarkEnd, Raw = _props.Raw(e), Id = e.Int("w:id") ?? 0 });
                break;
            case "w:commentRangeStart":
                b.Mark(new InlineMark { Kind = MarkKind.CommentStart, Raw = _props.Raw(e), Id = e.Int("w:id") ?? 0 });
                break;
            case "w:commentRangeEnd":
                b.Mark(new InlineMark { Kind = MarkKind.CommentEnd, Raw = _props.Raw(e), Id = e.Int("w:id") ?? 0 });
                break;
            case "m:oMath" or "m:oMathPara":
                b.Add(new MathObject { Raw = _props.Raw(e), Display = e.Name == "m:oMathPara" }, RunProps.Empty);
                break;
            case "w:proofErr": break;
            default:
                // deleted and moved-away text, permissions, sub-documents…
                b.Mark(new InlineMark { Kind = MarkKind.Raw, Raw = _props.Raw(e) });
                break;
        }
    }

    /// <summary>The start tag, opened when the element is written as one empty tag.</summary>
    private string StartTag(XElem e)
    {
        var tag = part.Cut(e.Start, e.ContentStart);
        return e.ContentStart == e.End ? tag[..^2].TrimEnd() + ">" : tag;
    }

    private int NameEnd(int at)
    {
        while (part.Text[at] is not (' ' or '>' or '/' or '\t' or '\r' or '\n')) at++;
        return at;
    }

    private void ReadRun(XElem r, Builder b)
    {
        var rpr = r.Child("w:rPr");
        var p = _props.Run(rpr);
        foreach (var c in r.Children)
        {
            if (c.Name == "w:rPr") continue;
            if (c.Name == "w:fldChar" || b.Code is not null)
            {
                ReadFieldPart(c, rpr, p, b);
                continue;
            }
            ReadRunContent(c, rpr, p, b);
        }
    }

    private string OneRun(XElem content, XElem? rpr) => string.Concat("<w:r>", rpr is null ? "" : _props.Raw(rpr), _props.Raw(content), "</w:r>");

    /// <summary>begin … code … separate … result … end: the code becomes one mark, the result stays ordinary text.</summary>
    private void ReadFieldPart(XElem c, XElem? rpr, RunProps p, Builder b)
    {
        var type = c.Name == "w:fldChar" ? c["w:fldCharType"] : null;
        if (b.Code is not null)
        {
            var before = b.Code.Length;
            b.Code.Append(OneRun(c, rpr));
            switch (type)
            {
                case "end" when b.CodeDepth == 0 && IsLive(b.Instruction!.ToString()):
                    // written without a result, which Word works out itself: it gets the place its number stands at
                    b.Code.Length = before;
                    b.Code.Append("<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>");
                    CloseCode(b, false);
                    b.Add("1", p);
                    b.Mark(new InlineMark { Kind = MarkKind.FieldEnd, Raw = OneRun(c, rpr), Id = _openFields.Pop() });
                    break;
                case "begin": b.CodeDepth++; break;
                case "end" when b.CodeDepth > 0: b.CodeDepth--; break;
                case "separate" when b.CodeDepth == 0: CloseCode(b, false); break;
                case "end":
                    CloseCode(b, true); // no result at all
                    break;
                case null when b.CodeDepth == 0 && c.Name is "w:instrText": b.Instruction!.Append(c.Text); break;
            }
            return;
        }
        switch (type)
        {
            case "begin":
                b.Code = new StringBuilder(OneRun(c, rpr));
                b.Instruction = new StringBuilder();
                b.CodeDepth = 0;
                b.CodeLocked = c.Bool("w:fldLock") ?? false;
                break;
            case "end" when _openFields.TryPop(out var id):
                b.Mark(new InlineMark { Kind = id < 0 ? MarkKind.Raw : MarkKind.FieldEnd, Raw = OneRun(c, rpr), Id = Math.Abs(id), Value = id < 0 ? "field" : null });
                break;
            default:
                b.Mark(new InlineMark { Kind = MarkKind.Raw, Raw = OneRun(c, rpr), Value = "field" });
                break;
        }
    }

    /// <summary><paramref name="ended"/>: false = a result follows, true = the field ended without one, null = the paragraph ended inside the code.</summary>
    private static bool IsLive(string instruction) => instruction.Trim().Split(' ', '\\')[0].ToUpperInvariant() is "PAGE" or "NUMPAGES" or "SECTIONPAGES" or "SECTION";

    private void CloseCode(Builder b, bool? ended)
    {
        var id = _nextPair++;
        b.Mark(ended is null ? new InlineMark { Kind = MarkKind.Raw, Raw = b.Code!.ToString(), Id = id, Value = "field" }
            : new InlineMark { Kind = MarkKind.FieldStart, Raw = b.Code!.ToString(), Id = id, Value = b.Instruction!.ToString(), Locked = b.CodeLocked });
        if (ended == false) _openFields.Push(id);
        else if (ended is null)
            for (var i = 0; i <= b.CodeDepth; i++) _openFields.Push(-id);
        else if (ended == true) b.Mark(new InlineMark { Kind = MarkKind.FieldEnd, Raw = "", Id = id });
        b.Code = b.Instruction = null;
    }

    private void ReadRunContent(XElem c, XElem? rpr, RunProps p, Builder b)
    {
        switch (c.Name)
        {
            case "w:t":
            {
                var t = c.Text;
                if (c["xml:space"] != "preserve") t = t.Trim(' ', '\t', '\r', '\n');
                if (t.AsSpan().IndexOfAny("\r\n\t") >= 0) t = t.Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ');
                // written as a character it is a hyphen that shows and does not part the word; only w:softHyphen is an optional one
                b.Add(t.Replace(Paragraph.Object, '\uFFFD').Replace(Paragraph.SoftHyphen, Paragraph.NoBreakHyphen), p);
                break;
            }
            case "w:tab": b.Add(Paragraph.Tab, p); break;
            case "w:br":
                b.Add(c["w:type"] switch { "page" => Paragraph.PageBreak, "column" => Paragraph.ColumnBreak, _ => Paragraph.LineBreak }, p);
                break;
            case "w:cr": b.Add(Paragraph.LineBreak, p); break;
            case "w:noBreakHyphen": b.Add(Paragraph.NoBreakHyphen, p); break;
            case "w:softHyphen": b.Add(Paragraph.SoftHyphen, p); break;
            case "w:sym":
                if (int.TryParse(c["w:char"], System.Globalization.NumberStyles.AllowHexSpecifier, System.Globalization.CultureInfo.InvariantCulture, out var code) && code is > 0 and < 0xFFFC)
                    b.Add((char)code, c["w:font"] is { } font ? pool.Share(p with { Fonts = WFonts.All(font) }) : p);
                break;
            case "w:drawing" or "w:pict" or "w:object" or "mc:AlternateContent":
                b.Add(new DrawingObject { Raw = _props.Raw(c) }, p);
                break;
            case "w:footnoteReference" or "w:endnoteReference":
                b.Add(new NoteReference { Raw = _props.Raw(c), Id = c.Int("w:id") ?? 0, Endnote = c.Name == "w:endnoteReference", CustomMark = c.Bool("w:customMarkFollows") ?? false }, p);
                break;
            case "w:footnoteRef" or "w:endnoteRef":
                b.Add(new NoteNumber { Raw = _props.Raw(c), Endnote = c.Name == "w:endnoteRef" }, p);
                break;
            case "w:commentReference":
                b.Mark(new InlineMark { Kind = MarkKind.CommentReference, Raw = OneRun(c, rpr), Id = c.Int("w:id") ?? 0 });
                break;
            case "w:ptab":
                b.Add(new AbsoluteTab { Raw = _props.Raw(c), Align = c["w:alignment"] ?? "left", RelativeTo = c["w:relativeTo"] ?? "margin", Leader = c["w:leader"] is "none" ? null : c["w:leader"] }, p);
                break;
            case "w:ruby":
                b.Add(new UnknownObject { Raw = _props.Raw(c), Shown = c.Child("w:rubyBase") is { } rb ? string.Concat(rb.Descendants().Where(x => x.Name == "w:t").Select(x => x.Text)) : "" }, p);
                break;
            case "w:lastRenderedPageBreak": break;
            default: // annotationRef, dates, delText outside of a deletion…
                b.Mark(new InlineMark { Kind = MarkKind.Raw, Raw = OneRun(c, rpr), Value = c.Name is "w:instrText" ? "field" : c.Local });
                break;
        }
    }
}
