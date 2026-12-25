using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;

namespace BetterNotepad.Word.Writing;

/// <summary>
/// Writes blocks back into the XML they came from. Untouched ones are copied as their slice with whatever stood between them; a
/// changed table keeps everything around the changed cells; a changed paragraph is written anew, but its properties stay as they
/// were when only its text changed. Collects the prefixes the new XML uses so that the part can declare them.
/// </summary>
internal sealed class StoryWriter(PartText part, bool strict)
{
    private readonly PropsWriter _props = new(strict);

    /// <summary>Prefixes used by generated XML.</summary>
    public HashSet<string> Used { get; } = new(StringComparer.Ordinal);

    private string Text => part.Text;

    /// <summary>Registers what a generated piece needs.</summary>
    public string Made(string xml) => PartEdit.Made(part, xml, Used);

    public string Section(SectionProps s) => Made(_props.Section(s));

    // ───────────── blocks ─────────────

    /// <summary>
    /// The inside of a container: <paramref name="now"/> in place of <paramref name="original"/>, which lies between
    /// <paramref name="from"/> and <paramref name="to"/>.
    /// </summary>
    public void Blocks(StringBuilder o, IReadOnlyList<Block> now, IReadOnlyList<Block> original, int from, int to)
    {
        var place = new Dictionary<int, int>(original.Count);
        var count = 0;
        foreach (var b in original)
            if (b.Origin.Exists) place[b.Origin.Start] = count++;
        int last = -1, end = from;
        foreach (var b in now)
        {
            var i = b.Origin.Exists && place.TryGetValue(b.Origin.Start, out var n) && n > last ? n : -1;
            if (i == last + 1) o.Append(Text, end, b.Origin.Start - end);
            Block(o, b);
            if (i < 0) continue;
            last = i;
            end = b.Origin.End;
        }
        if (last == count - 1) o.Append(Text, end, to - end);
    }

    private void Block(StringBuilder o, Block b)
    {
        if (b.Source.Exists)
        {
            o.Append(Text, b.Source.Start, b.Source.End - b.Source.Start);
            return;
        }
        switch (b)
        {
            case Paragraph p:
                if (!p.Implied) o.Append(OnlyDrawings(p) ?? Made(Paragraph(p)));
                break;
            case Table t: Table(o, t); break;
            case MarkerBlock m: o.Append(Made(m.Raw)); break;
        }
    }

    // ───────────── tables ─────────────

    private readonly record struct Edit(int Start, int End, string With);

    private string Splice(int from, int to, List<Edit> edits)
    {
        var sb = new StringBuilder();
        var at = from;
        foreach (var e in edits.OrderBy(e => e.Start).ThenBy(e => e.End > e.Start)) // what is put in at a place comes before what is replaced there
        {
            sb.Append(Text, at, e.Start - at).Append(e.With);
            at = e.End;
        }
        return sb.Append(Text, at, to - at).ToString();
    }

    private void Table(StringBuilder o, Table t)
    {
        if (t.Origin.Exists && part.ElementAt(t.Origin.Start) is { Name: "w:tbl" } e && Patched(t, e) is { } patched)
        {
            o.Append(patched);
            return;
        }
        o.Append(Made("<w:tbl>" + _props.Table(t.Props) + PropsWriter.Grid(t.Grid)));
        foreach (var r in t.Rows) Row(o, r, null, null);
        o.Append("</w:tbl>");
    }

    /// <summary>The original table with only the changed rows and cells replaced; null when rows were moved around or wrappers would be left empty.</summary>
    private string? Patched(Table t, XElem e)
    {
        var was = new StoryReader(part, new PropPool()).ReadTable(e);
        var elements = StoryReader.Unwrapped(e, "w:tr").ToDictionary(r => r.Start);
        if (Steps(t.Rows.Select(r => r.Origin), was.Rows.Select(r => r.Source), out var order) is false) return null;
        if (was.Rows.Length != order.Count(i => i >= 0) && e.Children.Any(c => c.Name is not ("w:tr" or "w:tblPr" or "w:tblGrid"))) return null;
        var edits = new List<Edit>();
        var head = e.Child("w:tblPr") is { } pr ? new SourceSpan(pr.Start, pr.End) : new SourceSpan(e.ContentStart, e.ContentStart);
        if (t.Props != was.Props) edits.Add(new Edit(head.Start, head.End, Made(_props.Table(t.Props))));
        if (!t.Grid.AsSpan().SequenceEqual(was.Grid))
            edits.Add(e.Child("w:tblGrid") is { } g ? new Edit(g.Start, g.End, Made(PropsWriter.Grid(t.Grid))) : new Edit(head.End, head.End, Made(PropsWriter.Grid(t.Grid))));
        Children(t.Rows.Length, order, [.. was.Rows.Select(r => r.Source)], e.ContentEnd, edits, k => t.Rows[k].Source.Exists, (sb, k, i) =>
            Row(sb, t.Rows[k], i < 0 ? null : elements[was.Rows[i].Source.Start], i < 0 ? null : was.Rows[i]));
        return Splice(e.Start, e.End, edits);
    }

    /// <summary>Which original each present child comes from (-1 = new); false when their order changed.</summary>
    private static bool Steps(IEnumerable<SourceSpan> now, IEnumerable<SourceSpan> was, out List<int> order)
    {
        var place = was.Select((s, i) => (s.Start, i)).ToDictionary(x => x.Start, x => x.i);
        order = [];
        var last = -1;
        foreach (var s in now)
        {
            var i = s.Exists && place.TryGetValue(s.Start, out var n) ? n : -1;
            if (i >= 0 && i <= last) return false;
            if (i >= 0) last = i;
            order.Add(i);
        }
        return true;
    }

    /// <summary>The edits that turn the original children of a table or row into the present ones.</summary>
    private static void Children(int count, List<int> order, SourceSpan[] was, int contentEnd, List<Edit> edits, Func<int, bool> untouched, Action<StringBuilder, int, int> write)
    {
        var kept = order.Where(i => i >= 0).ToHashSet();
        for (var i = 0; i < was.Length; i++)
            if (!kept.Contains(i)) edits.Add(new Edit(was[i].Start, was[i].End, ""));
        // new ones go right behind the one before them; at the start, in front of the first original
        var at = was.Length > 0 ? was[0].Start : contentEnd;
        for (var k = 0; k < count; k++)
        {
            var i = order[k];
            if (i >= 0 && untouched(k))
            {
                at = was[i].End;
                continue;
            }
            var sb = new StringBuilder();
            write(sb, k, i);
            edits.Add(i < 0 ? new Edit(at, at, sb.ToString()) : new Edit(was[i].Start, was[i].End, sb.ToString()));
            if (i >= 0) at = was[i].End;
        }
    }

    private void Row(StringBuilder o, TableRow r, XElem? e, TableRow? was)
    {
        if (r.Source.Exists)
        {
            o.Append(Text, r.Source.Start, r.Source.End - r.Source.Start);
            return;
        }
        if (e is not null && was is not null && Steps(r.Cells.Select(c => c.Origin), was.Cells.Select(c => c.Source), out var order)
            && (was.Cells.Length == order.Count(i => i >= 0) || e.Children.All(c => c.Name is "w:tc" or "w:trPr" or "w:tblPrEx")))
        {
            var edits = new List<Edit>();
            if (r.Props != was.Props)
            {
                foreach (var pr in e.Children.Where(c => c.Name is "w:trPr" or "w:tblPrEx")) edits.Add(new Edit(pr.Start, pr.End, ""));
                edits.Insert(0, new Edit(e.ContentStart, e.ContentStart, Made(_props.Row(r.Props))));
            }
            var elements = StoryReader.Unwrapped(e, "w:tc").ToDictionary(c => c.Start);
            Children(r.Cells.Length, order, [.. was.Cells.Select(c => c.Source)], e.ContentEnd, edits, k => r.Cells[k].Source.Exists, (sb, k, i) =>
                Cell(sb, r.Cells[k], i < 0 ? null : elements[was.Cells[i].Source.Start], i < 0 ? null : was.Cells[i]));
            o.Append(Splice(e.Start, e.End, edits));
            return;
        }
        o.Append(Made((r.Attributes is null ? "<w:tr>" : "<w:tr " + r.Attributes + ">") + _props.Row(r.Props)));
        foreach (var c in r.Cells) Cell(o, c, null, null);
        o.Append("</w:tr>");
    }

    private void Cell(StringBuilder o, TableCell c, XElem? e, TableCell? was)
    {
        if (c.Source.Exists)
        {
            o.Append(Text, c.Source.Start, c.Source.End - c.Source.Start);
            return;
        }
        if (e is not null && was is not null && e.ContentStart < e.End)
        {
            var pr = e.Child("w:tcPr");
            o.Append(Text, e.Start, e.ContentStart - e.Start);
            if (c.Props == was.Props) o.Append(Text, e.ContentStart, (pr?.End ?? e.ContentStart) - e.ContentStart);
            else o.Append(Made(_props.Cell(c.Props)));
            Blocks(o, c.Blocks, was.Blocks, pr?.End ?? e.ContentStart, e.ContentEnd);
            CloseCell(o, c);
            o.Append(Text, e.ContentEnd, e.End - e.ContentEnd);
            return;
        }
        o.Append(Made("<w:tc>" + _props.Cell(c.Props)));
        Blocks(o, c.Blocks, [], 0, 0);
        CloseCell(o, c);
        o.Append("</w:tc>");
    }

    /// <summary>Word calls a file damaged when a cell does not end with a paragraph.</summary>
    private void CloseCell(StringBuilder o, TableCell c)
    {
        if (c.Blocks.Length == 0 || c.Blocks[^1] is Paragraph { Implied: true }) o.Append(Made("<w:p/>"));
    }

    // ───────────── paragraphs ─────────────

    private string RawOf(InlineObject o) => o is DrawingObject d ? d.Write(strict) : o.Raw;

    /// <summary>
    /// A paragraph in which only drawings are different (text of a box, a size) keeps everything else letter for letter. Null = more
    /// than that changed.
    /// </summary>
    private string? OnlyDrawings(Paragraph p)
    {
        if (!p.Origin.Exists || !Array.Exists(p.Objects, static o => o.Object is DrawingObject)) return null;
        if (part.ElementAt(p.Origin.Start) is not { Name: "w:p" } e || e.ContentStart == e.End) return null;
        var was = new List<Block>();
        new StoryReader(part, new PropPool()).Read(e, was);
        if (was is not [Paragraph q] || q.Text != p.Text || q.Attributes != p.Attributes || q.Props != p.Props || q.MarkProps != p.MarkProps || q.Section?.Raw != p.Section?.Raw || (q.Section is null) != (p.Section is null)
            || !q.Runs.AsSpan().SequenceEqual(p.Runs) || q.Objects.Length != p.Objects.Length || q.Marks.Length != p.Marks.Length) return null;
        for (var i = 0; i < q.Marks.Length; i++)
            if (q.Marks[i].Offset != p.Marks[i].Offset || q.Marks[i].Mark.Kind != p.Marks[i].Mark.Kind || q.Marks[i].Mark.Raw != p.Marks[i].Mark.Raw) return null;
        var places = new Queue<XElem>(Drawings(e));
        var edits = new List<Edit>();
        for (var i = 0; i < q.Objects.Length; i++)
        {
            string old = q.Objects[i].Object.Raw, now = RawOf(p.Objects[i].Object);
            if (q.Objects[i].Object is not DrawingObject)
            {
                if (old != now) return null;
                continue;
            }
            // the elements come in the order of the objects; what does not match is something this reading does not know
            XElem? place = null;
            while (place is null && places.TryDequeue(out var next))
                if (part.Cut(next) == old) place = next;
            if (place is null) return null;
            if (old != now) edits.Add(new Edit(place.Start, place.End, Made(now)));
        }
        return Splice(e.Start, e.End, edits);

        static IEnumerable<XElem> Drawings(XElem x)
        {
            foreach (var c in x.Children)
                if (c.Name is "w:drawing" or "w:pict" or "w:object" or "mc:AlternateContent") yield return c;
                else
                    foreach (var inner in Drawings(c)) yield return inner;
        }
    }

    private string Paragraph(Paragraph p)
    {
        var sb = new StringBuilder(p.Text.Length + 200);
        sb.Append("<w:p");
        if (p.Attributes is not null) sb.Append(' ').Append(p.Attributes);
        sb.Append('>').Append(ParaProps(p));
        Content(sb, p);
        return sb.Append("</w:p>").ToString();
    }

    private string ParaProps(Paragraph p)
    {
        if (p.Origin.Exists && part.ElementAt(p.Origin.Start) is { Name: "w:p" } e && e.Child("w:pPr") is { } ppr)
        {
            var read = new PropsReader(part, new PropPool());
            var section = ppr.Child("w:sectPr") is { } s ? read.Raw(s) : null;
            if (read.Para(ppr) == p.Props && read.Run(ppr.Child("w:rPr")) == p.MarkProps && section == p.Section?.Raw && (p.Section is null) == (section is null)) return part.Cut(ppr);
        }
        return _props.Para(p.Props, p.MarkProps, p.Section);
    }

    /// <summary>Runs, objects and marks in document order. Marks standing at the same offset as a run's start come before it.</summary>
    private void Content(StringBuilder sb, Paragraph p)
    {
        int at = 0, span = 0, mark = 0, obj = 0;
        var marks = p.Marks;
        while (true)
        {
            while (mark < marks.Length && marks[mark].Offset <= at) sb.Append(marks[mark++].Mark.Raw);
            if (at >= p.Text.Length) break;
            while (p.Runs[span].End <= at) span++;
            var end = p.Runs[span].End;
            if (mark < marks.Length && marks[mark].Offset < end) end = marks[mark].Offset;
            // an equation stands next to runs, not inside of one
            while (obj < p.Objects.Length && p.Objects[obj].Offset < at) obj++;
            if (obj < p.Objects.Length && p.Objects[obj].Offset == at && p.Objects[obj].Object is MathObject math)
            {
                sb.Append(math.Raw);
                at++;
                continue;
            }
            for (var k = obj; k < p.Objects.Length && p.Objects[k].Offset < end; k++)
                if (p.Objects[k].Object is MathObject)
                {
                    end = p.Objects[k].Offset;
                    break;
                }
            Run(sb, p, at, end, p.Runs[span].Props, ref obj);
            at = end;
        }
    }

    private void Run(StringBuilder sb, Paragraph p, int from, int to, RunProps props, ref int obj)
    {
        sb.Append("<w:r>").Append(_props.Run(props));
        var text = p.Text;
        var start = from;
        for (var i = from; i < to; i++)
        {
            var c = text[i];
            var special = c is Model.Paragraph.Object or Model.Paragraph.Tab or Model.Paragraph.LineBreak or Model.Paragraph.PageBreak or Model.Paragraph.ColumnBreak or Model.Paragraph.NoBreakHyphen
                or Model.Paragraph.SoftHyphen || (IsSymbol(c) && props.Fonts?.Ascii is not null);
            if (!special) continue;
            Plain(sb, text, start, i);
            start = i + 1;
            switch (c)
            {
                case Model.Paragraph.Tab: sb.Append("<w:tab/>"); break;
                case Model.Paragraph.LineBreak: sb.Append("<w:br/>"); break;
                case Model.Paragraph.PageBreak: sb.Append("<w:br w:type=\"page\"/>"); break;
                case Model.Paragraph.ColumnBreak: sb.Append("<w:br w:type=\"column\"/>"); break;
                case Model.Paragraph.NoBreakHyphen: sb.Append("<w:noBreakHyphen/>"); break;
                case Model.Paragraph.SoftHyphen: sb.Append("<w:softHyphen/>"); break;
                case Model.Paragraph.Object:
                    while (obj < p.Objects.Length && p.Objects[obj].Offset < i) obj++;
                    if (obj < p.Objects.Length && p.Objects[obj].Offset == i) sb.Append(RawOf(p.Objects[obj].Object));
                    break;
                default:
                    sb.Append("<w:sym w:font=\"").Append(XmlText.Attr(props.Fonts!.Ascii!)).Append("\" w:char=\"").Append(((int)c).ToString("X4", CultureInfo.InvariantCulture)).Append("\"/>");
                    break;
            }
        }
        Plain(sb, text, start, to);
        sb.Append("</w:r>");
    }

    /// <summary>The range symbol fonts (Symbol, Wingdings) live in.</summary>
    private static bool IsSymbol(char c) => c is >= '\uF000' and <= '\uF0FF';

    private static void Plain(StringBuilder sb, string text, int from, int to)
    {
        if (from >= to) return;
        var s = XmlText.Content(text[from..to]);
        var space = text[from] == ' ' || text[to - 1] == ' ';
        sb.Append(space ? "<w:t xml:space=\"preserve\">" : "<w:t>").Append(s).Append("</w:t>");
    }
}
