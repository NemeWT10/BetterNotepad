using System.Runtime.InteropServices;

namespace BetterNotepad.Sheet.Formulas;

/// <summary>A cell of a workbook.</summary>
public readonly record struct CellAddress(int Sheet, int Row, int Column);

/// <summary>
/// Calculation of one workbook. Nothing is read until the first change: then the dependencies of all formulas are recorded, and from
/// there on a change computes only what depends on it. Every change has to be reported, also changes made while nothing was computed
/// yet, because values read before are kept for repeated reads. Not thread-safe: one caller at a time, and the workbook must not change while it runs.
/// </summary>
public sealed partial class CalcEngine : IEvaluationHost
{
    private enum State : byte
    {
        Clean,
        Dirty,
        /// <summary>Begun, computed again once what it reads is there: an ancestor of whatever runs now.</summary>
        Waiting,
        /// <summary>Part of a circle whose other members are still being looked for.</summary>
        InCircle,
    }

    /// <summary>One formula of the workbook. Small, because there can be hundreds of thousands.</summary>
    private sealed class Formula(CellAddress at, ParsedFormula parsed)
    {
        public readonly CellAddress At = at;
        public readonly ParsedFormula Parsed = parsed;
        /// <summary>Only array and dynamic formulas have one.</summary>
        public Spill? Spill;
        /// <summary>Order in which it was begun, and the earliest unfinished formula it leads back to.</summary>
        public int Index, Low;
        /// <summary>The recalculation it was computed in last, and how often it was.</summary>
        public ushort Run;
        public byte Times;
        public State State;
        /// <summary>The stored result stays: another workbook is needed or a function that is not built in.</summary>
        public bool Frozen;
        /// <summary>Replaced or deleted; lists still holding it drop it when they meet it.</summary>
        public bool Dead;

        public CellRange Cells => Spill?.Area ?? new CellRange(At.Row, At.Column, At.Row, At.Column);
    }

    /// <summary>The cells an array or dynamic formula fills.</summary>
    private sealed class Spill
    {
        public FormulaMode Mode;
        public CellRange Area;
        /// <summary>The cells a blocked (#SPILL!) formula would fill.</summary>
        public CellRange? Wanted;
        /// <summary>Its cells turned out to lead back to it when it was computed last.</summary>
        public bool ReadsItself;
        /// <summary>Set while its area or wanted area is in the index; a new one is made whenever they change.</summary>
        public Place? Placed;
    }

    /// <summary>One entry of the spill index.</summary>
    private sealed class Place(Formula formula, bool blocked)
    {
        public readonly Formula Formula = formula;
        public readonly bool Blocked = blocked;
        public bool Gone;
    }

    /// <summary>Formulas reading the same cell or range: most have one reader, so a list is made only for the second.</summary>
    private struct Readers
    {
        private object? _one;

        public void Add(Formula f)
        {
            if (_one is null || _one is Formula { Dead: true }) _one = f;
            else if (_one is List<Formula> list)
            {
                if (list[^1] != f) list.Add(f);
            }
            else if (_one != f) _one = new List<Formula>(2) { (Formula)_one, f };
        }

        public bool IsEmpty => _one is null;

        public void Visit(Action<Formula> visit)
        {
            if (_one is Formula f)
            {
                if (f.Dead) _one = null;
                else visit(f);
            }
            else if (_one is List<Formula> list)
            {
                var kept = 0;
                for (var i = 0; i < list.Count; i++)
                {
                    if (list[i].Dead) continue;
                    if (kept != i) list[kept] = list[i];
                    visit(list[kept++]);
                }
                if (kept == 0) _one = null;
                else if (kept < list.Count) list.RemoveRange(kept, list.Count - kept);
            }
        }
    }

    /// <summary>A range some formulas read.</summary>
    private sealed class AreaNode(Area area)
    {
        public readonly Area Area = area;
        public Readers Readers;
        public bool Dead;
    }

    private readonly ICellSource _source;
    private readonly Evaluator _evaluator;
    private readonly FormulaCache _cache = new();
    private readonly Dictionary<long, Formula> _formulas = [];
    private readonly Dictionary<long, Readers> _singles = [];
    private readonly Dictionary<Area, AreaNode> _areas = [];
    private readonly RangeIndex<AreaNode> _areaIndex = new(a => !a.Dead);
    private readonly RangeIndex<Place> _spills = new(p => !p.Gone);
    private readonly RangeIndex<Place> _blocked = new(p => !p.Gone);
    private int _spillCount;
    private readonly CellBits _placed = new();
    private readonly CellBits _dirty = new();
    private readonly HashSet<Formula> _volatile = [];
    /// <summary>Formulas whose result depends on which rows are hidden.</summary>
    private readonly HashSet<Formula> _seesHidden = [];
    private readonly HashSet<CellAddress> _circular = [];
    private readonly Func<Node, int, Reads> _collect;
    private bool _built;

    public CalcEngine(ICellSource source, CalcOptions? options = null)
    {
        _source = source;
        _evaluator = new Evaluator(source, options ?? new CalcOptions(), this);
        _collect = Collect;
        _reach = Reach;
    }

    /// <summary>True once the dependencies are recorded (after the first change).</summary>
    public bool IsBuilt => _built;

    public int FormulaCount => _formulas.Count;

    /// <summary>Formulas found to depend on themselves; every member of a circle is here and shows 0 (unless the workbook iterates).</summary>
    public IReadOnlyCollection<CellAddress> CircularReferences => _circular;

    /// <summary>Formulas waiting to be computed (after a cancelled run, or with <see cref="Invalidate"/>).</summary>
    public int PendingCount => _dirty.Count;

    /// <summary>A cell got a new value or formula (or lost it). Call after the workbook holds the new content, then <see cref="Recalculate"/>.</summary>
    public void CellChanged(int sheet, int row, int column) => RangeChanged(sheet, new CellRange(row, column, row, column));

    /// <summary>A block of cells changed (paste, clear, fill).</summary>
    public void RangeChanged(int sheet, CellRange range)
    {
        Forget();
        Build();
        if ((long)range.Rows * range.Columns <= 64)
        {
            for (var r = range.Top; r <= range.Bottom; r++)
                for (var c = range.Left; c <= range.Right; c++) Update(sheet, r, c);
        }
        else
        {
            var cells = new HashSet<(int, int)>();
            _placed.ForEach(sheet, range, (r, c) => cells.Add((r, c)) || true);
            _source.ForEachFormulaIn(sheet, range, (_, r, c, _) => cells.Add((r, c)));
            foreach (var (r, c) in cells) Update(sheet, r, c);
        }
        SpillsTouched(sheet, range);
        Propagate(sheet, range);
    }

    /// <summary>Rows were hidden or shown, by hand or by a filter: only SUBTOTAL and AGGREGATE care.</summary>
    public void RowsHidden(int sheet, int top, int bottom)
    {
        Forget();
        Build();
        _hiddenOnly = _seesHidden.Count > 0;
        if (_hiddenOnly) Propagate(sheet, new CellRange(top, 0, bottom, CellRef.MaxColumns - 1));
    }

    /// <summary>
    /// Rows or columns moved, sheets were added, removed or renamed, names or tables changed: everything is read again and waits for
    /// the next recalculation.
    /// </summary>
    public void StructureChanged()
    {
        Clear();
        Invalidate();
    }

    /// <summary>Marks every formula for the next recalculation.</summary>
    public void Invalidate()
    {
        Forget();
        Build();
        foreach (var f in _formulas.Values) MarkDirty(f);
    }

    /// <summary>Computes everything again.</summary>
    public void RecalculateAll(CancellationToken cancel = default)
    {
        Invalidate();
        Recalculate(cancel);
    }

    /// <summary>
    /// Computes a formula that is not stored in a cell (conditional formatting, validation lists, chart titles) as if it stood at the cell.
    /// Relative references are taken as anchored at (anchorRow, anchorColumn).
    /// </summary>
    public CellValue Evaluate(string formula, int sheet, int row, int column, bool asArray = false, int anchorRow = -1, int anchorColumn = -1)
    {
        var parsed = _cache.Get(formula.StartsWith('=') ? formula[1..] : formula, anchorRow < 0 ? row : anchorRow, anchorColumn < 0 ? column : anchorColumn);
        if (parsed.Tree is null) return CellValue.Of(CellError.Name);
        _evaluator.Set(sheet, row, column, asArray);
        return _evaluator.Result(parsed.Tree);
    }

    /// <summary>Lets go of values kept to answer repeated reads quickly (a hidden tab). They come back by themselves.</summary>
    public void Trim() => Forget();

    /// <summary>The cells a formula showing #SPILL! would fill; null when it is not blocked.</summary>
    public CellRange? WantedCells(int sheet, int row, int column) => _formulas.TryGetValue(Key(sheet, row, column), out var f) ? f.Spill?.Wanted : null;

    /// <summary>Which members of circles a formula reads.</summary>
    internal List<CellAddress> CircularPrecedents(CellAddress at)
    {
        var found = new List<CellAddress>();
        if (!_formulas.TryGetValue(Key(at.Sheet, at.Row, at.Column), out var f) || f.Parsed.Tree is null) return found;
        var areas = Areas(f.Parsed.ReadsOn(at.Sheet, _collect), at.Sheet, at.Row, at.Column).ToList();
        foreach (var c in _circular)
            if (_formulas.TryGetValue(Key(c.Sheet, c.Row, c.Column), out var other) && areas.Exists(a => a.Sheet == c.Sheet && a.Range.Intersects(other.Spill?.Wanted ?? other.Cells))) found.Add(c);
        return found;
    }

    // ---- the graph ----

    private static long Key(int sheet, int row, int column) => (long)sheet << 40 | (long)row << 16 | (uint)column;

    private void Clear()
    {
        _formulas.Clear();
        _singles.Clear();
        _areas.Clear();
        _areaIndex.Clear();
        _spills.Clear();
        _blocked.Clear();
        _spillCount = 0;
        _placed.Clear();
        _dirty.Clear();
        _volatile.Clear();
        _seesHidden.Clear();
        _circular.Clear();
        _cache.Clear();
        _evaluator.NameCache.Clear();
        _built = false;
    }

    /// <summary>Records the dependencies of every formula. Done once, at the first change.</summary>
    private void Build()
    {
        if (_built) return;
        _built = true;
        var templates = new Dictionary<object, ParsedFormula>(ReferenceEqualityComparer.Instance);
        if (_source.ForEachTemplate((sheet, row, column, template, text, templateRow, templateColumn) =>
            {
                ParsedFormula? parsed;
                if (template is null) parsed = _cache.Get(text, row, column);
                else if (!templates.TryGetValue(template, out parsed)) templates[template] = parsed = _cache.Get(text, templateRow, templateColumn);
                // Where a reference would lie outside the sheet the formula really reads otherwise (#REF!).
                if (parsed.Tree is not null && Leaves(parsed.ReadsOn(sheet, _collect), row, column) && _source.Formula(sheet, row, column) is { } own) parsed = _cache.Get(own, row, column);
                Add(sheet, row, column, parsed, false);
            })) return;
        _source.ForEachFormula((sheet, row, column, text) => Add(sheet, row, column, _cache.Get(text, row, column), false));
    }

    private static bool Leaves(Reads reads, int row, int column)
    {
        foreach (var r in reads.Ranges)
            if (Out(r.Ref, r.Ref.A) || Out(r.Ref, r.Ref.B) || r.To is { } to && (Out(to, to.A) || Out(to, to.B))) return true;
        return false;

        bool Out(RefInfo i, RefPart p) => !p.RowAbsolute && i.Kind != RefKind.Columns && (uint)(p.Row + row) >= CellRef.MaxRows || !p.ColumnAbsolute && i.Kind != RefKind.Rows && (uint)(p.Column + column) >= CellRef.MaxColumns;
    }

    private Formula Add(int sheet, int row, int column, ParsedFormula parsed, bool typed)
    {
        var f = new Formula(new CellAddress(sheet, row, column), parsed);
        var mode = _source.Mode(sheet, row, column, out var area);
        if (mode != FormulaMode.Normal)
        {
            f.Spill = new Spill { Mode = mode, Area = area };
            PlaceSpill(f);
        }
        _formulas[Key(sheet, row, column)] = f;
        _placed.Add(sheet, row, column);
        if (f.Parsed.Tree is null)
        {
            f.Frozen = !typed;
            return f;
        }
        var reads = f.Parsed.ReadsOn(sheet, _collect);
        // What cannot be computed here keeps the result it came with; only a freshly typed unknown function shows #NAME?.
        f.Frozen = reads.External || reads.Unknown && !typed;
        if (reads.Volatile) _volatile.Add(f);
        if (reads.SeesHiddenRows) _seesHidden.Add(f);
        foreach (var read in Areas(reads, sheet, row, column)) Watch(f, read);
        return f;
    }

    /// <summary>What a formula reads when it stands at a cell.</summary>
    private IEnumerable<Area> Areas(Reads reads, int sheet, int row, int column)
    {
        foreach (var r in reads.Ranges)
        {
            var range = Absolute(r.Ref, row, column);
            if (r.To is { } to) range = range.Union(Absolute(to, row, column));
            for (var s = r.FirstSheet; s <= r.LastSheet; s++) yield return new Area(s, range);
        }
        foreach (var s in reads.Tables)
            if ((s.Table is null ? _source.TableAt(sheet, row, column) : _source.TableByName(s.Table)) is { } table && Evaluator.TableArea(table, s, row) is { } cells) yield return cells;
        foreach (var t in reads.WholeTables) yield return new Area(t.Sheet, t.Range);
    }

    private void Remove(Formula f)
    {
        f.Dead = true;
        _formulas.Remove(Key(f.At.Sheet, f.At.Row, f.At.Column));
        _placed.Remove(f.At.Sheet, f.At.Row, f.At.Column);
        _dirty.Remove(f.At.Sheet, f.At.Row, f.At.Column);
        _volatile.Remove(f);
        _seesHidden.Remove(f);
        _circular.Remove(f.At);
        Unplace(f);
    }

    private void Update(int sheet, int row, int column)
    {
        if (_formulas.TryGetValue(Key(sheet, row, column), out var old))
        {
            Remove(old);
            if (!old.Cells.IsSingle)
            {
                Propagate(sheet, old.Cells);
                Unblock(old, old.Cells);
            }
        }
        if (_source.Formula(sheet, row, column) is { } text) MarkDirty(Add(sheet, row, column, _cache.Get(text, row, column), true));
    }

    private void MarkDirty(Formula f)
    {
        if (f.Frozen || f.State is State.Waiting or State.InCircle || f.Times >= MaxTimes && f.Run == _run && _running) return;
        f.State = State.Dirty;
        _dirty.Add(f.At.Sheet, f.At.Row, f.At.Column);
    }

    /// <summary>Keeps the index of filled and wanted cells in step with the formula.</summary>
    private void PlaceSpill(Formula f)
    {
        Unplace(f);
        var s = f.Spill!;
        if (s.Wanted is { } wanted) _blocked.Add(f.At.Sheet, wanted, s.Placed = new Place(f, true));
        else if (!s.Area.IsSingle)
        {
            _spills.Add(f.At.Sheet, s.Area, s.Placed = new Place(f, false));
            _spillCount++;
        }
    }

    private void Unplace(Formula f)
    {
        if (f.Spill is not { Placed: { } place } s) return;
        place.Gone = true;
        if (!place.Blocked) _spillCount--;
        s.Placed = null;
    }

    private static CellRange Absolute(RefInfo info, int row, int column)
    {
        var at = References.Resolve(info, row, column);
        return at.Kind switch
        {
            RefKind.Columns => new CellRange(0, Math.Min(at.A.Column, at.B.Column), CellRef.MaxRows - 1, Math.Max(at.A.Column, at.B.Column)),
            RefKind.Rows => new CellRange(Math.Min(at.A.Row, at.B.Row), 0, Math.Max(at.A.Row, at.B.Row), CellRef.MaxColumns - 1),
            RefKind.Cell => new CellRange(at.A.Row, at.A.Column, at.A.Row, at.A.Column),
            _ => CellRange.Between(new CellRef(at.A.Row, at.A.Column), new CellRef(at.B.Row, at.B.Column)),
        };
    }

    /// <summary>Finds what a tree reads when it stands on a sheet.</summary>
    private Reads Collect(Node tree, int sheet)
    {
        var result = new Reads();
        var ranges = new List<ReadRange>();
        var tables = new List<StructuredNode>();
        var whole = new List<TableInfo>();
        var names = new HashSet<(string, int)>();
        var work = new Stack<Node>();
        work.Push(tree);
        while (work.TryPop(out var node))
            switch (node)
            {
                case RefNode r: Range(r.Ref, null); break;
                case BinaryNode { Code: ':', Left: RefNode a, Right: RefNode b } when b.Ref.Sheet is null || b.Ref.Sheet == a.Ref.Sheet: Range(a.Ref, b.Ref); break;
                case NameNode n: Name(n); break;
                case StructuredNode s: tables.Add(s); break;
                case CallNode c:
                    if (c.Function is { } def)
                    {
                        result.Volatile |= def.Volatile;
                        result.SeesHiddenRows |= def.Name is "SUBTOTAL" or "AGGREGATE";
                        result.Unknown |= def.Name == "GETPIVOTDATA" && !_source.HasReadablePivots;
                    }
                    else if (_source.DefinedName(c.Name, sheet) is not null) Name(new NameNode(null, c.Name));
                    else if (c.Name != "TABLE") result.Unknown |= !IsBound(tree, c.Name);
                    foreach (var a in c.Arguments) work.Push(a);
                    break;
                default:
                    foreach (var child in FormulaText.Children(node)) work.Push(child);
                    break;
            }
        result.Ranges = [.. ranges.Distinct()];
        result.Tables = [.. tables];
        result.WholeTables = [.. whole];
        return result;

        void Range(RefInfo r, RefInfo? to)
        {
            if (r.Book is not null || to?.Book is not null)
            {
                // Computed with what the file remembers; without that the result stays.
                result.External |= to is not null || r.LastSheet is not null || !_source.KnowsLinked(r.Book!, r.Sheet);
                return;
            }
            if (r.Kind == RefKind.Invalid || to?.Kind == RefKind.Invalid) return;
            var first = r.Sheet is null ? sheet : _source.SheetIndex(r.Sheet);
            var last = r.LastSheet is null ? first : _source.SheetIndex(r.LastSheet);
            if (first >= 0 && last >= 0) ranges.Add(new ReadRange(r, Math.Min(first, last), Math.Max(first, last), to));
        }

        void Name(NameNode n)
        {
            var on = n.Sheet is null ? sheet : _source.SheetIndex(n.Sheet);
            if (on < 0 || !names.Add((n.Name.ToUpperInvariant(), on))) return;
            if (_source.DefinedName(n.Name, on) is { } text)
            {
                if (_evaluator.NameCache.Get(text) is { } inner) work.Push(inner);
                // Inside of a name of the workbook another one may be meant.
                if (_source.IsSheetName(n.Name, on) && _source.DefinedName(n.Name, -1) is { } common && _evaluator.NameCache.Get(common) is { } other) work.Push(other);
            }
            else if (_source.TableByName(n.Name) is { } table) whole.Add(table);
        }
    }

    /// <summary>True when LET or LAMBDA somewhere in the formula gives the name a meaning.</summary>
    private static bool IsBound(Node tree, string name)
    {
        var work = new Stack<Node>();
        work.Push(tree);
        while (work.TryPop(out var node))
        {
            if (node is CallNode { Name: "LET" or "LAMBDA" } c)
                foreach (var a in c.Arguments)
                    if (a is NameNode n && string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase)) return true;
            foreach (var child in FormulaText.Children(node)) work.Push(child);
        }
        return false;
    }

    private void Watch(Formula f, Area area)
    {
        if (area.Range.IsSingle)
        {
            CollectionsMarshal.GetValueRefOrAddDefault(_singles, Key(area.Sheet, area.Range.Top, area.Range.Left), out _).Add(f);
            return;
        }
        if (!_areas.TryGetValue(area, out var node))
        {
            _areas[area] = node = new AreaNode(area);
            _areaIndex.Add(area.Sheet, area.Range, node);
        }
        node.Readers.Add(f);
    }

    /// <summary>
    /// Typing over cells a formula filled (or into the place a blocked one wants) makes the formula compute again. The cells it
    /// had filled are given up first, so that what was typed counts as somebody else's.
    /// </summary>
    private void SpillsTouched(int sheet, CellRange range)
    {
        var found = new List<Place>();
        if (_spillCount > 0) _spills.Find(sheet, range, found);
        foreach (var place in found)
        {
            var f = place.Formula;
            if (f.Spill!.Mode != FormulaMode.Dynamic || f.State == State.Dirty && f.Cells.IsSingle) continue;
            var before = f.Cells;
            if (!range.Contains(f.At.Row, f.At.Column)) _source.SetResult(sheet, f.At.Row, f.At.Column, CellValue.Of(CellError.Spill));
            f.Spill.Area = new CellRange(f.At.Row, f.At.Column, f.At.Row, f.At.Column);
            PlaceSpill(f);
            MarkDirty(f);
            Propagate(sheet, before);
        }
        found.Clear();
        _blocked.Find(sheet, range, found);
        foreach (var place in found)
        {
            MarkDirty(place.Formula);
            Propagate(sheet, place.Formula.Cells);
        }
    }

    // ---- what is out of date ----

    private readonly Queue<Area> _queue = new();
    private readonly List<AreaNode> _touched = [];
    private readonly Action<Formula> _reach;
    private Formula? _origin;
    private bool _reachedOrigin;
    /// <summary>The first step reaches only formulas that care about hidden rows.</summary>
    private bool _hiddenOnly;

    /// <summary>
    /// Marks everything that reads the range, directly or through other formulas. What reads a formula that is already marked is marked
    /// too (or did not need it), so marked ones are not followed again.
    /// </summary>
    private void Propagate(int sheet, CellRange range)
    {
        _queue.Enqueue(new Area(sheet, range));
        while (_queue.TryDequeue(out var area))
        {
            var (s, r) = (area.Sheet, area.Range);
            if (r.IsSingle) ReadersOf(Key(s, r.Top, r.Left));
            else if ((long)r.Rows * r.Columns <= _singles.Count)
            {
                for (var row = r.Top; row <= r.Bottom; row++)
                    for (var column = r.Left; column <= r.Right; column++) ReadersOf(Key(s, row, column));
            }
            else
                foreach (var key in _singles.Keys)
                    if ((int)(key >> 40) == s && r.Contains((int)(key >> 16) & 0xFFFFFF, (int)(key & 0xFFFF))) ReadersOf(key);
            _touched.Clear();
            _areaIndex.Find(s, r, _touched);
            foreach (var node in _touched)
            {
                node.Readers.Visit(_reach);
                if (!node.Readers.IsEmpty) continue;
                node.Dead = true;
                _areas.Remove(node.Area);
            }
            _hiddenOnly = false;
        }

        void ReadersOf(long key)
        {
            ref var readers = ref CollectionsMarshal.GetValueRefOrNullRef(_singles, key);
            if (!System.Runtime.CompilerServices.Unsafe.IsNullRef(ref readers)) readers.Visit(_reach);
        }
    }

    private void Reach(Formula f)
    {
        if (f == _origin) { _reachedOrigin = true; return; }
        if (f.Frozen || f.State != State.Clean || _hiddenOnly && !_seesHidden.Contains(f)) return;
        MarkDirty(f);
        if (f.State == State.Dirty) _queue.Enqueue(new Area(f.At.Sheet, f.Cells));
    }
}
