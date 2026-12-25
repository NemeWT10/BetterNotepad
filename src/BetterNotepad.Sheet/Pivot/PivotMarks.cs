using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Writing;

namespace BetterNotepad.Sheet.Pivots;

/// <summary>What a format, a rule or a chart of the file says about one field: some of its items (none = all), or some value fields by their names.</summary>
internal sealed record PivotMarkRef(int Field, Seq<int> Items, Seq<string> Values);

/// <summary>
/// A format, conditional format or chart format that belongs to a part of a report ("the sums of North"). The file names items by their
/// places in the lists; here they are those of the cache, so they stay right whatever is sorted, refreshed or moved.
/// </summary>
internal sealed record PivotMark(string List, string Xml, Seq<PivotMarkRef> Refs)
{
    private const string ValuesField = "4294967294";

    public static readonly string[] Lists = ["x:formats", "x:conditionalFormats", "x:chartFormats"];

    public int? Priority => new PivotSlice(Xml).Element.Int("priority");

    /// <summary>Fields named by areas and their references, in the order they stand.</summary>
    private static IEnumerable<(XElem Element, bool IsArea)> Named(XElem e)
    {
        foreach (var d in e.Descendants())
            if (d.Name == "x:pivotArea" && d["field"] is not null) yield return (d, true);
            else if (d.Name == "x:reference") yield return (d, false);
    }

    /// <param name="item">The item at a place of the list of a field, -1 = none.</param>
    public static Seq<PivotMark> Read(XElem root, string xml, IReadOnlyList<PivotValueField> values, Func<int, int, int> item, int fields)
    {
        var marks = new List<PivotMark>();
        foreach (var list in Lists)
            foreach (var e in root.Child(list)?.Children ?? [])
            {
                var refs = new List<PivotMarkRef>();
                var good = true;
                foreach (var (n, _) in Named(e))
                {
                    var isValue = n["field"] is ValuesField or "-2";
                    var places = n.ChildrenNamed("x:x").Select(x => x.Int("v") ?? 0).ToArray();
                    if (isValue)
                    {
                        good &= Array.TrueForAll(places, p => (uint)p < (uint)values.Count);
                        refs.Add(new PivotMarkRef(PivotTable.Values, default, Seq<string>.Of(places.Where(p => (uint)p < (uint)values.Count).Select(p => values[p].Name))));
                        continue;
                    }
                    var field = n.Int("field") ?? -1;
                    var items = (uint)field < (uint)fields ? places.Select(p => item(field, p)).ToArray() : [];
                    good &= (uint)field < (uint)fields && Array.TrueForAll(items, i => i >= 0);
                    refs.Add(new PivotMarkRef(field, Seq<int>.Of(items), default));
                }
                if (good) marks.Add(new PivotMark(list, xml[e.Start..e.End], Seq<PivotMarkRef>.Of(refs)));
            }
        return Seq<PivotMark>.Of(marks);
    }

    /// <summary>With other numbers for fields and items; null when something it names is gone.</summary>
    public PivotMark? Follow(Func<int, int> field, Func<int, int, int> item)
    {
        foreach (var r in Refs)
            if (r.Field >= 0 && (field(r.Field) < 0 || r.Items.IndexOf(i => item(r.Field, i) < 0) >= 0)) return null;
        return this with { Refs = Refs.Map(r => r.Field < 0 ? r : r with { Field = field(r.Field), Items = r.Items.Map(i => item(r.Field, i)) }) };
    }

    public PivotMark Renamed(string old, string now) => Refs.IndexOf(r => r.Values.IndexOf(v => v == old) >= 0) < 0 ? this : this with { Refs = Refs.Map(r => r with { Values = r.Values.Map(v => v == old ? now : v) }) };

    /// <summary>As the file names it now; null when an item or a value field is not in the table any more.</summary>
    public string? Write(PivotTable t)
    {
        var slice = new PivotSlice(Xml);
        var named = Named(slice.Element).ToArray();
        if (named.Length != Refs.Count) return Xml;
        var edits = new List<(XElem Element, string Text)>();
        for (var i = 0; i < named.Length; i++)
        {
            var (e, isArea) = named[i];
            var r = Refs[i];
            if (isArea)
            {
                if (r.Field >= 0) edits.Add((e, ""));
                continue;
            }
            var places = r.Field < 0 ? ((IEnumerable<string>)r.Values).Select(v => t.ValueFields.IndexOf(x => x.Name == v)).ToArray() : ((IEnumerable<int>)r.Items).Select(x => t.Fields[r.Field].IndexOf(x)).ToArray();
            if (Array.IndexOf(places, -1) >= 0) return null;
            var prefix = slice.Text.AsSpan(e.Start + 1, e.ContentStart - e.Start - 1).IndexOf("reference") is > 0 and var p ? slice.Text.Substring(e.Start + 1, p) : "";
            var tag = StartTag.Parse(slice.Text[e.Start..e.ContentStart]).Set("field", r.Field < 0 ? ValuesField : r.Field.ToString()).Set("count", places.Length);
            var rest = string.Concat(e.Children.Where(c => c.Name != "x:x").Select(c => slice[c]));
            edits.Add((e, places.Length == 0 && rest.Length == 0 ? tag.Write(true) : tag.Write(false) + string.Concat(places.Order().Select(x => x == 0 ? $"<{prefix}x v=\"0\"/>" : $"<{prefix}x v=\"{x}\"/>")) + rest + tag.End));
        }
        // from the end, so places before stay right; the start tag of an area goes last, its references lie inside of it
        var sb = new StringBuilder(slice.Text);
        foreach (var (e, text) in edits.Where(x => x.Text.Length > 0).OrderByDescending(x => x.Element.Start)) sb.Remove(e.Start, e.End - e.Start).Insert(e.Start, text);
        var now = sb.ToString();
        var made = new PivotSlice(now[slice.Element.Start..(slice.Element.End + now.Length - slice.Text.Length)]);
        for (var i = named.Length - 1; i >= 0; i--)
        {
            if (!named[i].IsArea || Refs[i].Field < 0) continue;
            var e = Named(made.Element).ElementAt(i).Element;
            var tag = StartTag.Parse(made.Text[e.Start..e.ContentStart]).Set("field", Refs[i].Field).Write(e.ContentStart == e.End);
            made = new PivotSlice(string.Concat(made.Text.AsSpan(made.Element.Start, e.Start - made.Element.Start), tag, made.Text.AsSpan(e.ContentStart, made.Element.End - e.ContentStart)));
        }
        return made[made.Element];
    }

    // ───────────── which cells it means ─────────────

    /// <summary>The cells with values a conditional format belongs to; <paramref name="body"/> = where the first of them is.</summary>
    public Seq<CellRange> Cells(PivotTable t, PivotLines lines, CellRef body)
    {
        var slice = new PivotSlice(Xml);
        var named = Named(slice.Element).ToArray();
        var found = new List<CellRange>();
        var next = 0;
        foreach (var area in slice.Element.Descendants().Where(d => d.Name == "x:pivotArea"))
        {
            var refs = new List<PivotMarkRef>();
            foreach (var (e, isArea) in named)
                if (e.Start >= area.Start && e.End <= area.End)
                {
                    if (!isArea) refs.Add(Refs[next]);
                    next++;
                }
            var rows = Lines(t, lines.Rows, t.RowFields, refs, area.Bool("grandRow") == true, area.Bool("grandCol") == true);
            var columns = Lines(t, lines.Columns, t.ColumnFields, refs, area.Bool("grandCol") == true, area.Bool("grandRow") == true);
            foreach (var (top, bottom) in Runs(rows))
                foreach (var (left, right) in Runs(columns)) found.Add(new CellRange(body.Row + top, body.Column + left, body.Row + bottom, body.Column + right));
        }
        return Seq<CellRange>.Of(found.Distinct());
    }

    private static bool[] Lines(PivotTable t, IReadOnlyList<PivotLine> lines, Seq<int> axis, List<PivotMarkRef> refs, bool onlyTotal, bool otherTotal)
    {
        var mine = refs.Where(r => r.Field >= 0 && axis.IndexOf(f => f == r.Field) >= 0).ToArray();
        var free = !refs.Exists(r => r.Field >= 0) && !onlyTotal && !otherTotal;
        var names = refs.Where(r => r.Field == PivotTable.Values).SelectMany(r => (IEnumerable<string>)r.Values).ToHashSet();
        var here = axis.IndexOf(f => f == PivotTable.Values) >= 0;
        return [.. lines.Select(l =>
        {
            if (here && names.Count > 0 && l.Value >= 0 && !names.Contains(t.ValueFields[l.Value].Name)) return false;
            if (free) return true;
            if (onlyTotal) return l.Kind == PivotLineKind.GrandTotal;
            // exactly the level that is named: the sums of North are not those of its towns
            var items = ((IEnumerable<PivotCoordinate>)l.Items).Where(i => i.Item >= 0).ToArray();
            if (mine.Length == 0) return axis.IndexOf(f => f >= 0) < 0 || l.Kind == PivotLineKind.GrandTotal || !otherTotal;
            return l.Kind is not (PivotLineKind.GrandTotal or PivotLineKind.Blank) && items.Length == mine.Length && Array.TrueForAll(mine, r => Array.Exists(items, i => i.Field == r.Field && (r.Items.Count == 0 || r.Items.IndexOf(x => x == i.Item) >= 0)));
        })];
    }

    private static IEnumerable<(int From, int To)> Runs(bool[] all)
    {
        for (var i = 0; i < all.Length; i++)
        {
            if (!all[i]) continue;
            var from = i;
            while (i + 1 < all.Length && all[i + 1]) i++;
            yield return (from, i);
        }
    }
}
