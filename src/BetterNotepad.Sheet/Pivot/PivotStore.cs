using System.Text;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Sheet;

/// <summary>What a workbook keeps for its pivot tables; nothing of it is made for a workbook without any.</summary>
public sealed partial class Workbook
{
    /// <summary>The caches of the file by their part.</summary>
    private Dictionary<string, PivotCache>? _pivotCaches;
    private int _lastPivot;

    internal int NewPivotKey() => ++_lastPivot;

    // parts that a saving took out can still be asked for: undo may have brought back what shows them

    internal bool HasPart(string part) => Package.Exists(part) || Attic.ContainsKey(part);

    internal string PartText(string part) => Package.Exists(part) || !Attic.TryGetValue(part, out var s) ? Package.ReadText(part) : Encoding.UTF8.GetString(s.Data);

    internal byte[] PartBytes(string part) => Package.Exists(part) || !Attic.TryGetValue(part, out var s) ? Package.ReadBytes(part) : s.Data;

    internal IReadOnlyList<Relationship> PartRels(string part) => Package.Exists(part) ? Package.RelsOf(part) : Attic.TryGetValue(part, out var s) ? s.Rels : [];

    /// <summary>The cache a pivot table of the file reads, the same object for all that share it.</summary>
    private PivotCache PivotCacheOf(string part, int id)
    {
        lock (Package)
        {
            _pivotCaches ??= new(StringComparer.OrdinalIgnoreCase);
            return _pivotCaches.TryGetValue(part, out var known) ? known : _pivotCaches[part] = PivotReader.Cache(this, part, id);
        }
    }

    /// <summary>The definition of a pivot table of the file with its lines; null when it is damaged.</summary>
    internal Lazy<PivotState?> LoadPivot(string part, int tab)
    {
        var key = NewPivotKey();
        if (Package.RelsOf(part).FirstOrDefault(r => r is { Kind: "pivotCacheDefinition", External: false }) is { } link)
            lock (_cacheParts) _cacheParts.Add(link.Target);
        return new Lazy<PivotState?>(() =>
        {
            try
            {
                var xml = PartText(part);
                var e = XmlParser.Parse(xml);
                var cache = PartRels(part).FirstOrDefault(r => r is { Kind: "pivotCacheDefinition", External: false })?.Target;
                if (cache is null || !HasPart(cache)) return null;
                var t = PivotReader.Table(this, xml, PivotCacheOf(cache, e.Int("cacheId") ?? 0), key);
                if (SlicedFields(tab, t.Name, t.Cache) is { Count: > 0 } sliced)
                {
                    t = t with { Sliced = sliced };
                    t.SetSource(xml);
                }
                var place = e.Child("x:location")!;
                return Sound(new PivotState(t, new PivotLines
                {
                    Rows = PivotReader.Lines(e.Child("x:rowItems"), t.RowFields, t), Columns = PivotReader.Lines(e.Child("x:colItems"), t.ColumnFields, t), HeaderRows = place.Int("firstDataRow") ?? 1, FirstHeaderRow = place.Int("firstHeaderRow") ?? 0,
                    LabelColumns = place.Int("firstDataCol") ?? 1, PageRows = place.Int("rowPageCount") ?? 0, PageColumns = place.Int("colPageCount") ?? 0,
                }));
            }
            catch (Exception e) when (e is InvalidDataException or ArgumentException or FormatException or OverflowException or IndexOutOfRangeException or NullReferenceException or KeyNotFoundException or InvalidOperationException)
            {
                return null; // its cells are shown as they are
            }
        });
    }

    /// <summary>Everything that asks about a report relies on this: lines name fields and items there are.</summary>
    private static PivotState Sound(PivotState s)
    {
        var (t, c) = (s.Table, s.Table.Cache);
        var places = ((IEnumerable<int>)t.RowFields).Concat(t.ColumnFields).ToArray();
        if (places.Distinct().Count() < places.Length) throw new InvalidDataException("A field of a pivot table stands in two places.");
        for (var i = 0; i < t.Fields.Count; i++)
        {
            var axis = t.RowFields.IndexOf(f => f == i) >= 0 ? PivotAxis.Row : t.ColumnFields.IndexOf(f => f == i) >= 0 ? PivotAxis.Column : t.PageFields.IndexOf(p => p.Field == i) >= 0 ? PivotAxis.Page : PivotAxis.None;
            if (axis != t.Fields[i].Axis) throw new InvalidDataException("A field of a pivot table says it stands elsewhere.");
            foreach (var x in t.Fields[i].Items)
                if (x.Item < 0 || !Has(i, x.Item)) throw new InvalidDataException("A field of a pivot table lists an item that is not there.");
        }
        foreach (var l in s.Lines.Rows.Concat(s.Lines.Columns))
        {
            if (l.Kind is PivotLineKind.Subtotal or PivotLineKind.Heading && l.Items.Count == 0 && t.ValueFields.Count < 2) throw new InvalidDataException("A line of a pivot table has no item.");
            foreach (var (field, item) in l.Items)
                if (!Has(field, item)) throw new InvalidDataException("A line of a pivot table names an item that is not there.");
        }
        return s;

        bool Has(int field, int item) => (uint)field < (uint)c.Fields.Count && (item < 0 || c.Fields[field] is var f && (f.Group is not null ? item < f.Groups.Count : f.Listed.Count == 0 || item < f.Listed.Count));
    }

    /// <summary>A number for a cache no other one has, in the file or here.</summary>
    internal int FreeCacheId()
    {
        var used = (Package.ReadXml(MainPart)?.Child("x:pivotCaches")?.Children ?? []).Select(c => c.Int("cacheId") ?? 0).Concat(PivotTables.Select(p => p.Table.Cache.Id)).DefaultIfEmpty(0).Max();
        return _lastCache = Math.Max(_lastCache, used) + 1;
    }

    private int _lastCache;

    private Dictionary<int, string>? _formatCodes;
    private object? _formatCodesOf;

    /// <summary>The code of a number format by its number in the file; "General" for one nobody defined.</summary>
    internal string FormatCode(int id)
    {
        if (id == 0) return "General";
        if (Package.PartByKind(MainPart, "styles") is { } part && !Equals(_formatCodesOf, Package.VersionOf(part)))
        {
            _formatCodes = [];
            foreach (var n in Package.ReadXml(part)?.Child("x:numFmts")?.Children ?? [])
                if (n.Int("numFmtId") is { } i && n["formatCode"] is { } code) _formatCodes[i] = code;
            _formatCodesOf = Package.VersionOf(part);
        }
        return _formatCodes?.GetValueOrDefault(id) ?? NumberFormats.BuiltIn(id, SheetCulture.English);
    }

    // ───────────── asking ─────────────

    /// <summary>All pivot tables of the sheets loaded so far.</summary>
    public IEnumerable<PivotPlace> PivotTables
    {
        get
        {
            foreach (var s in _sheets)
                foreach (var p in (IEnumerable<PivotArea>)s.Pivots)
                    if (p.Table is { } t) yield return new PivotPlace(s, t, p.Range);
        }
    }

    /// <summary>The present state of a pivot table by <see cref="PivotTable.Key"/>; null when it is gone.</summary>
    public PivotPlace? Pivot(int key) => PivotTables.FirstOrDefault(p => p.Table.Key == key);

    /// <summary>The rows and columns of a pivot table as they stand on its sheet.</summary>
    public PivotReport? PivotReport(int key)
    {
        foreach (var s in _sheets)
            foreach (var p in s.Pivots)
                if (p.State?.Value is { } state && state.Table.Key == key) return Pivots.PivotReport.Of(p, state);
        return null;
    }
}

public sealed partial class Worksheet
{
    /// <summary>The pivot table over a cell (its page filters count); null also for one whose description is damaged.</summary>
    public PivotTable? PivotAt(int row, int column) => PivotAreaAt(row, column)?.Table;

    internal PivotArea? PivotAreaAt(int row, int column)
    {
        foreach (var p in Pivots)
        {
            if (p.Range.Contains(row, column)) return p;
            // page filters side by side reach further than the table
            if (p.Layout is { PageFieldRows: > 0 } l && p.PageRows > 0 && row >= p.Range.Top && row < p.Range.Top + l.PageFieldRows && column > p.Range.Right && column < p.Range.Left + (l.PageFields + l.PageFieldRows - 1) / l.PageFieldRows * 3 - 1) return p;
        }
        return null;
    }

    /// <summary>What a cell of a pivot table is; null outside.</summary>
    public PivotCell? PivotCellAt(int row, int column) => PivotAreaAt(row, column) is { State.Value: { } state } p ? BetterNotepad.Sheet.Pivots.PivotReport.Of(p, state).CellAt(state.Table, row, column) : null;

    public Seq<SheetSlicer> Slicers { get; internal set; }
    public Seq<SheetTimeline> Timelines { get; internal set; }
}
