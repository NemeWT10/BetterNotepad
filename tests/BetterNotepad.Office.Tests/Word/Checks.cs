using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Editing;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using BetterNotepad.Word.Writing;

namespace BetterNotepad.Office.Tests.Word;

/// <summary>Writes a document as text so that two can be compared whatever numbers their pairs have.</summary>
internal static class ModelDump
{
    private static readonly PropsWriter Props = new();

    public static string Of(WordDocument d)
    {
        var sb = new StringBuilder();
        // a header no section shows any more is not saved
        var shown = Sections(d).SelectMany(s => s.Headers).Select(h => new StoryId(h.Footer ? StoryKind.Footer : StoryKind.Header, h.RelId)).ToHashSet();
        foreach (var s in d.AllStories())
        {
            if (d.Outside(s.Id) is { Kind: StoryKind.Header or StoryKind.Footer } header && !shown.Contains(header)) continue;
            if (s.NoteType is not null) continue; // the separators come with a new part
            sb.Append("== ").Append(s.Id.Kind).Append(' ').Append(s.Id.Kind == StoryKind.TextBox ? s.Id.Key[s.Id.Key.IndexOf('.')..] : s.Id.Key).Append(' ').Append(s.NoteType).AppendLine();
            Blocks(sb, s.Blocks, "", []);
        }
        sb.AppendLine(Props.Section(d.LastSection with { Raw = null }));
        foreach (var c in d.Comments.Values.OrderBy(c => c.Id)) sb.AppendLine(c.ToString());
        foreach (var s in d.Styles.All.OrderBy(s => s.Id,
            StringComparer.Ordinal)) sb.AppendLine($"style {s.Id} {s.Kind} {s.Name} {s.BasedOn} {s.Next} {s.Link} {Props.Para(s.Para)} {Props.Run(s.Run)}");
        return sb.ToString();
    }

    private static IEnumerable<SectionProps> Sections(WordDocument d) => d.Body.Blocks.OfType<Paragraph>().Where(p => p.Section is not null).Select(p => p.Section!).Append(d.LastSection);

    private static void Blocks(StringBuilder sb, IEnumerable<Block> blocks, string indent, Dictionary<(char, int), int> ids)
    {
        foreach (var b in blocks)
            switch (b)
            {
                case Paragraph { Implied: true }: break;
                case Paragraph p:
                    sb.Append(indent).Append("P ").Append(Plain(Props.Para(p.Props, p.MarkProps, p.Section is null ? null : p.Section with { Raw = null }))).Append(" [").Append(p.Text.Replace('\n',
                        '¶')).Append("] ");
                    foreach (var (end, props) in Spans(p)) sb.Append(end).Append(Plain(props)).Append(' ');
                    foreach (var o in p.Objects) sb.Append(" @").Append(o.Offset).Append(o.Object.GetType().Name).Append(Plain(o.Object.Raw));
                    foreach (var m in p.Marks) sb.Append(" ^").Append(m.Offset).Append(m.Mark.Kind).Append(Id(m.Mark)).Append(m.Mark.Value).Append(Plain(m.Mark.Raw));
                    sb.AppendLine();
                    break;
                case Table t:
                    sb.Append(indent).Append("T ").Append(Plain(Props.Table(t.Props))).Append(string.Join(',', t.Grid)).AppendLine();
                    foreach (var r in t.Rows)
                    {
                        sb.Append(indent).Append(" R ").AppendLine(Plain(Props.Row(r.Props)));
                        foreach (var c in r.Cells)
                        {
                            sb.Append(indent).Append("  C ").AppendLine(Plain(Props.Cell(c.Props)));
                            Blocks(sb, c.Blocks, indent + "    ", ids);
                        }
                    }
                    break;
                case MarkerBlock m: sb.Append(indent).Append("M ").Append(m.Kind).Append(m.IsEnd).Append(Plain(m.Raw)).AppendLine(); break;
            }

        string Id(InlineMark m)
        {
            if (ParaEdit.KeyOf(m) is not { } key || key.Kind is 'b' or 'c') return m.Kind == MarkKind.Raw ? " " : m.Id + " ";
            if (!ids.TryGetValue(key, out var n)) ids[key] = n = ids.Count + 1;
            return "#" + n + " ";
        }
    }

    /// <summary>Spans joined where nothing differs; the formatting of an equation's place is not saved.</summary>
    private static List<(int End, string Props)> Spans(Paragraph p)
    {
        var list = new List<(int End, string Props)>();
        var math = p.Objects.Where(o => o.Object is MathObject).Select(o => o.Offset).ToHashSet();
        var from = 0;
        foreach (var r in p.Runs)
        {
            var props = Props.Run(r.Props);
            for (var i = from; i < r.End; i++)
            {
                var one = math.Contains(i) ? "(math)" : props;
                if (list.Count > 0 && list[^1].Props == one) list[^1] = (i + 1, one);
                else list.Add((i + 1, one));
            }
            from = r.End;
        }
        return list;
    }

    /// <summary>A piece carries namespace declarations only where the file made them necessary.</summary>
    private static string Plain(string raw) => Regex.Replace(raw, " xmlns(:\\w+)?=\"[^\"]*\"", "");
}

/// <summary>What must hold for every document whatever was done to it.</summary>
internal static class Invariants
{
    public static void Check(WordDocument d, IReadOnlySet<string>? knownLoose = null)
    {
        var boxes = new HashSet<StoryId>();
        foreach (var s in d.AllStories())
        {
            var where = $"{s.Id.Kind} {s.Id.Key}";
            if (s.Id.Kind == StoryKind.TextBox)
            {
                Assert.True(boxes.Add(s.Id), where + ": two drawings with the same number");
                Assert.True(d.Get(s.Id) is { } same && same.Blocks == s.Blocks && d.HostOf(s.Id) is { } host && d.IsValid(host), where + " is not found by its name");
            }
            Container(s.Blocks, where);
            foreach (var l in Loose(s)) Assert.True(knownLoose?.Contains(l) == true, $"{where}: {l} has lost its other end");
            var origins = new HashSet<int>();
            foreach (var b in s.Blocks)
                if (b.Origin.Exists) Assert.True(origins.Add(b.Origin.Start), $"{where}: a block is there twice");
            foreach (var (path, p) in BlockTree.Paragraphs(s.Blocks, BlockPath.Root))
            {
                foreach (var o in p.Objects)
                    if (o.Object is NoteReference n) Assert.True(d.Stories.ContainsKey(n.Endnote ? StoryId.Endnote(n.Id) : StoryId.Footnote(n.Id)), $"{where} {path}: note {n.Id} has no text");
                foreach (var m in p.Marks)
                    if (m.Mark.Kind is MarkKind.CommentReference) Assert.True(d.Comments.ContainsKey(m.Mark.Id) && d.Stories.ContainsKey(StoryId.Comment(m.Mark.Id)),
                        $"{where} {path}: comment {m.Mark.Id} has no text");
            }
        }
        foreach (var c in d.Comments.Keys) Assert.True(d.Stories.ContainsKey(StoryId.Comment(c)));
    }

    /// <summary>Starts without an end and the other way round (files may come with some).</summary>
    public static HashSet<string> Loose(WordDocument d) => [.. d.AllStories().SelectMany(Loose)];

    private static List<string> Loose(Story s)
    {
        var open = new HashSet<string>();
        var loose = new List<string>();
        Walk(s.Blocks);
        loose.AddRange(open.Select(o => "start " + o));
        return loose;

        void Walk(IEnumerable<Block> blocks)
        {
            foreach (var b in blocks)
                switch (b)
                {
                    case Paragraph p:
                        foreach (var m in p.Marks)
                            if (ParaEdit.KeyOf(m.Mark) is { } key) One($"{key.Kind}{key.Id}", ParaEdit.IsStart(m.Mark));
                        break;
                    case MarkerBlock { Pair: not 0 } m: One("s" + m.Pair, !m.IsEnd); break;
                    case MarkerBlock { Kind: "bookmarkStart" or "bookmarkEnd" } m: One("b" + m.Id, !m.IsEnd); break;
                    case MarkerBlock { Kind: "commentRangeStart" or "commentRangeEnd" } m: One("c" + m.Id, !m.IsEnd); break;
                    case Table t:
                        foreach (var r in t.Rows)
                            foreach (var c in r.Cells) Walk(c.Blocks);
                        break;
                }
        }

        void One(string key, bool start)
        {
            if (start ? !open.Add(key) : !open.Remove(key)) loose.Add((start ? "start " : "end ") + key);
        }
    }

    private static void Container(IReadOnlyList<Block> blocks, string where)
    {
        Assert.True(blocks.Count > 0, where + " is empty");
        Assert.True(blocks[^1] is Paragraph, where + " does not end with a paragraph");
        var open = new Stack<int>();
        for (var i = 0; i < blocks.Count; i++)
            switch (blocks[i])
            {
                case Paragraph p: Check(p, $"{where}.{i}"); break;
                case MarkerBlock { Pair: not 0 } m:
                    if (!m.IsEnd) open.Push(m.Pair);
                    else Assert.True(open.TryPop(out var o) && o == m.Pair, $"{where}.{i}: wrappers cross");
                    break;
                case Table t:
                    Assert.True(t.Rows.Length > 0, $"{where}.{i}: no rows");
                    for (var r = 0; r < t.Rows.Length; r++)
                    {
                        Assert.True(t.Rows[r].Cells.Length > 0, $"{where}.{i}.{r}: no cells");
                        for (var c = 0; c < t.Rows[r].Cells.Length; c++) Container(t.Rows[r].Cells[c].Blocks, $"{where}.{i}.{r}.{c}");
                    }
                    break;
            }
        Assert.True(open.Count == 0, where + ": a wrapper is not closed");
    }

    private static void Check(Paragraph p, string where)
    {
        var at = 0;
        foreach (var r in p.Runs)
        {
            Assert.True(r.End > at, where + ": empty span");
            at = r.End;
        }
        Assert.True(at == p.Text.Length, $"{where}: spans cover {at} of {p.Text.Length}");
        var places = Enumerable.Range(0, p.Text.Length).Where(i => p.Text[i] == Paragraph.Object).ToList();
        Assert.True(p.Objects.Select(o => o.Offset).SequenceEqual(places), $"{where}: objects at {string.Join(',', p.Objects.Select(o => o.Offset))}, characters at {string.Join(',', places)}");
        var last = 0;
        var open = new Stack<(char, int)>();
        foreach (var m in p.Marks)
        {
            Assert.True(m.Offset >= last && m.Offset <= p.Text.Length, where + $": marks out of order in \"{p.Text}\": " + string.Join(", ", p.Marks.Select(x =>
                $"{x.Offset} {x.Mark.Kind} {x.Mark.Id} {x.Mark.Value}")));
            last = m.Offset;
            if (!ParaEdit.IsTag(m.Mark)) continue;
            var key = ParaEdit.KeyOf(m.Mark)!.Value;
            if (ParaEdit.IsStart(m.Mark)) open.Push(key);
            else Assert.True(open.TryPop(out var o) && o == key, where + ": tags cross");
        }
        Assert.True(open.Count == 0, where + ": a tag is not closed");
        Assert.True(ReferenceEquals(p, ParaEdit.Uncross(p)), where + ": a field crosses a link, Word would refuse the file");
    }

    /// <summary>Saves, reads the file again and compares; every XML part must be well formed and every link lead somewhere.</summary>
    public static byte[] SavesAndReads(WordDocument d, OfficePackage package)
    {
        var bytes = WordWriter.Save(d, package);
        using var saved = OfficePackage.Open(bytes);
        foreach (var part in saved.PartNames)
        {
            if (part.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || part.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) WellFormed(part, saved.ReadBytes(part));
            if (part.EndsWith(".rels", StringComparison.Ordinal) || part == "[Content_Types].xml") continue;
            foreach (var r in saved.RelsOf(part))
                if (!r.External) Assert.True(saved.Exists(r.Target) || !package.IsAddedRel(part, r.Id), $"{part} links to {r.Target}, which is not there");
        }
        Same(ModelDump.Of(d), ModelDump.Of(WordReader.Read(saved)));
        return bytes;
    }

    /// <summary>A strict reader's opinion: tags closed, prefixes declared.</summary>
    private static void WellFormed(string part, byte[] data)
    {
        try
        {
            using var r = System.Xml.XmlReader.Create(new MemoryStream(data));
            while (r.Read())
                if (r.NodeType == System.Xml.XmlNodeType.Element && r.GetAttribute("Ignorable", Namespaces.Mc) is { } i)
                    foreach (var p in i.Split(' ', StringSplitOptions.RemoveEmptyEntries)) Assert.True(r.LookupNamespace(p) is not null, $"{part}: ignorable prefix {p} is not declared");
        }
        catch (System.Xml.XmlException e)
        {
            Assert.Fail($"{part}: {e.Message}");
        }
    }

    /// <summary>Two dumps; shows the first line that differs from a little before the difference on.</summary>
    public static void Same(string a, string b)
    {
        if (a == b) return;
        string[] x = a.Split('\n'), y = b.Split('\n');
        for (var i = 0; i < Math.Max(x.Length, y.Length); i++)
        {
            string l = i < x.Length ? x[i] : "", r = i < y.Length ? y[i] : "";
            if (l == r) continue;
            var at = 0;
            while (at < l.Length && at < r.Length && l[at] == r[at]) at++;
            at = Math.Max(0, at - 60);
            Assert.Fail($"line {i + 1}, character {at}:\n  {l[Math.Min(at, l.Length)..Math.Min(l.Length, at + 300)]}\n  {r[Math.Min(at, r.Length)..Math.Min(r.Length, at + 300)]}");
        }
    }
}
