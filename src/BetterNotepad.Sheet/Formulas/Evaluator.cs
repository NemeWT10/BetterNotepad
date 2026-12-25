using System.Globalization;
using System.Runtime.CompilerServices;

namespace BetterNotepad.Sheet.Formulas;

/// <summary>What the calculation engine tells an evaluation about cells that are still to be computed.</summary>
internal interface IEvaluationHost
{
    /// <summary>A range is about to be read.</summary>
    void Require(in Area area);

    /// <summary>The cells a dynamic formula at this place filled, null when there is none.</summary>
    CellRange? SpillOf(int sheet, int row, int column);

    /// <summary>Rows × columns of a range, possibly from a cache kept for one recalculation.</summary>
    CellValue[,]? Cached(in Area area, CellValue[,]? store);

    /// <summary>Sum, count, least and greatest of a block of cells.</summary>
    Tally Tally(in Area area);
}

/// <summary>Computes one formula: walks the tree with Excel's conversions, broadcasting and implicit intersection.</summary>
internal sealed partial class Evaluator(ICellSource source, CalcOptions options, IEvaluationHost? host = null)
{
    /// <summary>The characters a cell holds.</summary>
    private const int MaxText = 32767;
    private const int MaxCells = 4_000_000, MaxCallDepth = 3000;
    private int _depth, _names, _calls;
    /// <summary>The operator a formula ends with. Only its result is cleaned of rounding noise: 0.1+0.2-0.3 is 0, (0.1+0.2-0.3) and 0.1+0.2-0.3+0 are not.</summary>
    private BinaryNode? _last;

    public CancellationToken Cancel { get; set; }

    public ICellSource Source { get; } = source;
    public CalcOptions Options { get; } = options;
    public IEvaluationHost? Host { get; } = host;

    public int Sheet;
    public int Row;
    public int Column;
    /// <summary>In array formulas and array arguments ranges broadcast; otherwise a range where one value is wanted means the cell in the same row or column.</summary>
    public bool ArrayMode;
    public Scope? Scope;

    public bool Date1904 => Source.Date1904;

    public void Set(int sheet, int row, int column, bool arrayMode)
    {
        Sheet = sheet;
        Row = row;
        Column = column;
        ArrayMode = arrayMode;
        Scope = null;
        _depth = _names = 0;
        _inBookName = false;
    }

    /// <summary>The last formula met something that is not computed here (<see cref="Formulas.Outside"/>); a result it had stays.</summary>
    public bool KeepsStored { get; private set; }

    /// <summary>The result of a whole formula: a value, or an array for dynamic formulas.</summary>
    public CellValue Result(Node node)
    {
        _last = node as BinaryNode;
        KeepsStored = false;
        try
        {
            var o = Eval(node);
            if (o.Lambda is not null) return CellValue.Of(CellError.Calc);
            var v = Value(o);
            // A whole column has room only from the first row on, a whole row only from the first column on.
            if (ArrayMode && o.Ref is { Areas: [{ Range: var all }] } && (all.Rows == CellRef.MaxRows && Row > 0 || all.Columns == CellRef.MaxColumns && Column > 0)) return CellValue.Of(CellError.Spill);
            if (v.Kind == ValueKind.Array)
            {
                var a = v.Array;
                if (!ArrayMode) return Plain(a[0, 0]);
                return a.Length == 1 ? Plain(a[0, 0]) : v;
            }
            return Plain(v);
        }
        catch (EvalError e) { return CellValue.Of(e.Error); }
        catch (NotComputed)
        {
            KeepsStored = true;
            return CellValue.Of(CellError.NA);
        }
        catch (Exception e) when (IsArithmetic(e)) { return CellValue.Of(CellError.Value); }

        static CellValue Plain(CellValue v) => v.IsEmpty ? CellValue.Of(0.0) : v;
    }

    public Operand Eval(Node node)
    {
        switch (node)
        {
            case NumberNode n: return n.Value;
            case TextNode t: return t.Value;
            case BoolNode b: return b.Value;
            case ErrorNode e: return e.Error;
            case MissingNode: return Operand.Missing;
            case RefNode r: return Reference(r.Ref);
            case ParenNode p: return Eval(p.Inner);
            case ArrayNode a: return a.Values;
            case NameNode n: return Name(n);
            case StructuredNode s: return Structured(s);
            case UnaryNode u: return Unary(u);
            case BinaryNode b: return Binary(b);
            case CallNode c: return Call(c);
            case InvokeNode i:
            {
                var target = Eval(i.Target);
                if (target.Lambda is not { } lambda) return target.Value.IsError ? target.Value : CellError.Ref;
                return Invoke(lambda, EvalArguments(i.Arguments));
            }
            default: return CellError.Value;
        }
    }

    private Operand[] EvalArguments(Node[] nodes)
    {
        var args = new Operand[nodes.Length];
        for (var i = 0; i < args.Length; i++) args[i] = Eval(nodes[i]);
        return args;
    }

    public Operand Invoke(Lambda lambda, Operand[] args)
    {
        if (lambda.BuiltIn is { } builtIn) return Apply(builtIn, args);
        if (args.Length > lambda.Parameters.Length || args.Length < lambda.Required) return CellError.Value;
        if ((++_calls & 1023) == 0) Cancel.ThrowIfCancellationRequested();
        if (++_depth > MaxCallDepth || !RuntimeHelpers.TryEnsureSufficientExecutionStack()) throw new EvalError(CellError.Num);
        var (saved, inBookName) = (Scope, _inBookName);
        _inBookName = lambda.OfBook;
        var scope = lambda.Scope;
        for (var i = 0; i < lambda.Parameters.Length; i++)
            scope = new Scope(lambda.Parameters[i], i < args.Length ? args[i] : Operand.Missing, scope);
        Scope = scope;
        try { return Eval(lambda.Body); }
        finally
        {
            (Scope, _inBookName) = (saved, inBookName);
            _depth--;
        }
    }

    private Operand Call(CallNode c)
    {
        if (c.Function is not { } f)
        {
            if (c is { Name: "TABLE", Arguments: [NumberNode kind, ..] }) return WhatIfTable((int)kind.Value, c.Arguments);
            // Not a built-in: a LAMBDA bound by LET or stored in a defined name.
            var named = Name(new NameNode(null, c.Name));
            return named.Lambda is { } lambda ? Invoke(lambda, EvalArguments(c.Arguments)) : CellError.Name;
        }
        if (++_depth > MaxCallDepth || !RuntimeHelpers.TryEnsureSufficientExecutionStack()) throw new EvalError(CellError.Num);
        try
        {
            if (f.Lazy is { } lazy) return lazy(this, c.Arguments);
            var args = c.Arguments.Length == 0 ? [] : new Operand[c.Arguments.Length];
            var lift = false;
            CellValue? failed = null;
            var failedAt = 0;
            var mode = ArrayMode;
            for (var i = 0; i < args.Length; i++)
            {
                var kind = f.Spec[Math.Min(i, f.Spec.Length - 1)];
                var flag = kind is 'B' or 'W';
                var single = FunctionDef.IsSingle(kind);
                ArrayMode = mode || kind == 'A';
                var o = Eval(c.Arguments[i]);
                if (kind == 'C' && ArrayMode && o.Ref is { Areas: [{ Range.IsSingle: false } block] }) o = new Operand(new RefValue(block with { Range = new CellRange(block.Range.TopLeft) }));
                if (o.IsMissing)
                {
                    if (f.IsAddIn && (i < f.Min && !(f.Name == "ACCRINT" && i == 4) || f.Name == "ERF")) { o = CellValue.Of(CellError.NA); if (!f.IsSingleAt(i)) { ArrayMode = mode; return o; } }
                    else if (!f.SkipsMissing && !f.IsAddIn) o = CellValue.Empty;
                }
                // Functions that came as an add-in take no ranges for single values.
                else if (f.IsAddIn && single && o.Ref is { IsSingleCell: false }) o = CellError.Value;
                else if (f.IsAddIn && kind == 'R' && o.Ref is null && o.Value.Kind == ValueKind.Bool) { ArrayMode = mode; return CellError.Value; }
                if (single && !o.IsMissing && !(f.AcceptsErrors && o.Lambda is not null))
                {
                    var v = Value(o);
                    if (kind == 'B' && v.Kind == ValueKind.Text)
                    {
                        v = TryBoolean(v.Text, out var said) ? CellValue.Of(said) : CellValue.Of(CellError.Value);
                    }
                    if (f.IsAddIn && !flag && v.Kind == ValueKind.Bool) v = CellValue.Of(CellError.Value);
                    if (v.Kind == ValueKind.Array) lift = true;
                    else if (v.IsError && !f.AcceptsErrors && failed is null) (failed, failedAt) = (v, i);
                    o = v;
                }
                args[i] = o;
            }
            ArrayMode = mode;
            if (f.TakesGrids && Array.Exists(args, x => x.Grid is not null)) return Lift(f, args);
            // With an array among the arguments an error is one of its size.
            if (lift) return Lift(f, args);
            if (failed is not { } error) return Run(f, args);
            // Arguments are read from left to right: ROUND("x",#N/A) is #VALUE!.
            return f.ReadsInOrder && Array.Exists(args[..failedAt], x => x.Ref is null && x.Value.Kind is ValueKind.Text or ValueKind.Number) && !Array.Exists(args[(failedAt + 1)..], x => x.Value.Kind == ValueKind.Number && x.Value.Number == 0) && Run(f, args) is { Ref: null, Grid: null, Value: { IsError: true } first } ? first : error;
        }
        catch (EvalError e) { return e.Error; }
        finally { _depth--; }
    }

    /// <summary>A data table: its formulas computed again and again with the values along its edges in the input cells.</summary>
    private Operand WhatIfTable(int kind, Node[] a)
    {
        var places = new Area[6];
        for (var i = 1; i < 6; i++)
        {
            if (Eval(a[i]).Ref is not { Areas: [var area] }) return CellError.Ref;
            places[i] = area;
        }
        Area formulas = places[3], above = places[4], beside = places[5];
        CellValue[,] across = Read(above, 1, above.Range.Columns), down = Read(beside, beside.Range.Rows, 1);
        Read(formulas, formulas.Range.Rows, formulas.Range.Columns); // what they depend on is up to date now
        var result = NewArray(beside.Range.Rows, above.Range.Columns);
        var source = new Editing.WhatIfSource(Source);
        var engine = new CalcEngine(source, Options);
        CellValue? first = null, second = null;
        for (var i = 0; i < result.GetLength(0); i++)
            for (var j = 0; j < result.GetLength(1); j++)
            {
                Put(places[1], kind == 0 ? Element(CellValue.Of(down), i, 0) : Element(CellValue.Of(across), 0, j), ref first);
                if (kind == 2) Put(places[2], Element(CellValue.Of(down), i, 0), ref second);
                result[i, j] = Single(engine.Compute(formulas.Sheet, formulas.Range.Top + (kind == 1 ? i : 0), formulas.Range.Left + (kind == 0 ? j : 0), Cancel));
            }
        return result;

        void Put(Area input, CellValue value, ref CellValue? now)
        {
            if (now is { } same && same == value) return;
            now = value;
            source.Set(input.Sheet, input.Range.Top, input.Range.Left, value);
            engine.CellChanged(input.Sheet, input.Range.Top, input.Range.Left);
        }
    }

    /// <summary>Calls a function with arguments that are there already.</summary>
    private Operand Apply(FunctionDef f, Operand[] args)
    {
        if (args.Length < f.Min || args.Length > f.Max) return CellError.Value;
        var lift = false;
        var given = (Operand[])args.Clone();
        for (var i = 0; i < args.Length; i++)
        {
            if (!f.IsSingleAt(i)) continue;
            var v = Value(args[i]);
            if (v.IsError && !f.AcceptsErrors) return v;
            lift |= v.Kind == ValueKind.Array;
            given[i] = v;
        }
        return lift ? Lift(f, given) : Run(f, given);
    }

    private Operand Run(FunctionDef f, Operand[] args)
    {
        try { return f.Body!(this, args); }
        catch (EvalError e) { return e.Error; }
        catch (OverflowException) { return CellError.Num; }
        catch (DivideByZeroException) { return CellError.Div0; }
        catch (Exception e) when (IsArithmetic(e)) { return CellError.Value; }
    }

    /// <summary>A formula never brings the calculation down: what goes wrong inside a function is an error value (a cancelled run and a full memory are not its fault).</summary>
    private static bool IsArithmetic(Exception e) => e is not (OperationCanceledException or OutOfMemoryException or EvalError or NotComputed);

    /// <summary>A function of single values called with arrays: once per element.</summary>
    private Operand Lift(FunctionDef f, Operand[] args)
    {
        int rows = 1, columns = 1;
        for (var i = 0; i < args.Length; i++)
            if (args[i].Grid is { } g) (rows, columns) = (Math.Max(rows, g.Cells.GetLength(0)), Math.Max(columns, g.Cells.GetLength(1)));
            else if (f.IsSingleAt(i) && args[i].Value.Kind == ValueKind.Array)
            {
                rows = Math.Max(rows, args[i].Value.Array.GetLength(0));
                columns = Math.Max(columns, args[i].Value.Array.GetLength(1));
            }
        var result = NewArray(rows, columns);
        var references = f.GivesReference ? new Operand[rows, columns] : null;
        var one = new Operand[args.Length];
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < columns; c++)
            {
                CellValue? error = null;
                for (var i = 0; i < args.Length; i++)
                {
                    one[i] = args[i];
                    if (args[i].Grid is { } g)
                    {
                        int row = g.Cells.GetLength(0) == 1 ? 0 : r, column = g.Cells.GetLength(1) == 1 ? 0 : c;
                        one[i] = row < g.Cells.GetLength(0) && column < g.Cells.GetLength(1) ? g.Cells[row, column] : CellError.NA;
                        if (one[i].Ref is null) error ??= one[i].Value;
                        continue;
                    }
                    if (!f.IsSingleAt(i) || args[i].IsMissing) continue;
                    var v = Element(args[i].Value, r, c);
                    if (v.IsError && !f.AcceptsErrors) error ??= v;
                    one[i] = v;
                }
                if (references is not null) references[r, c] = error is { } e ? e : Run(f, one);
                else result[r, c] = error ?? Single(Run(f, one));
            }
        return references is null ? result : new Operand(new RefGrid(references));
    }

    public CellValue[,] NewArray(int rows, int columns)
    {
        if (rows <= 0 || columns <= 0) throw new EvalError(CellError.Calc);
        if ((long)rows * columns > MaxCells) throw new EvalError(CellError.Num);
        return new CellValue[rows, columns];
    }

    /// <summary>Element of a broadcast value: single rows and columns repeat, what is out of reach is #N/A.</summary>
    public static CellValue Element(in CellValue v, int r, int c)
    {
        if (v.Kind != ValueKind.Array) return v;
        var a = v.Array;
        var rows = a.GetLength(0);
        var columns = a.GetLength(1);
        if (rows == 1) r = 0;
        if (columns == 1) c = 0;
        return r < rows && c < columns ? a[r, c] : CellValue.Of(CellError.NA);
    }

    // ---- references ----

    private Operand Reference(RefInfo info)
    {
        if (info.Kind == RefKind.Invalid) return CellError.Ref;
        var r = References.Resolve(info, Row, Column);
        var range = r.Kind switch
        {
            RefKind.Columns => new CellRange(0, Math.Min(r.A.Column, r.B.Column), CellRef.MaxRows - 1, Math.Max(r.A.Column, r.B.Column)),
            RefKind.Rows => new CellRange(Math.Min(r.A.Row, r.B.Row), 0, Math.Max(r.A.Row, r.B.Row), CellRef.MaxColumns - 1),
            RefKind.Cell => new CellRange(r.A.Row, r.A.Column, r.A.Row, r.A.Column),
            _ => CellRange.Between(new CellRef(r.A.Row, r.A.Column), new CellRef(r.B.Row, r.B.Column)),
        };
        // Cells of another workbook are values, not a reference: SUMIF and OFFSET do not take them, as in Excel while that workbook is closed.
        if (info.Book is not null)
            return Source.ReadLinked(info.Book, info.Sheet, range) is { } linked ? linked.Length == 1 ? linked[0, 0] : linked : CellError.Ref;
        var first = r.Sheet is null ? Sheet : Source.SheetIndex(r.Sheet);
        if (first < 0) return CellError.Ref;
        if (r.Trim != RefTrim.None && r.LastSheet is null) return Trimmed(new Area(first, range), r.Trim, r.Trim) is { } filled ? new Operand(new RefValue(filled)) : CellError.Ref;
        if (r.LastSheet is null) return new Operand(new RefValue(new Area(first, range)));
        var last = Source.SheetIndex(r.LastSheet);
        if (last < 0) return CellError.Ref;
        if (last < first) (first, last) = (last, first);
        var areas = new Area[last - first + 1];
        for (var i = 0; i < areas.Length; i++) areas[i] = new Area(first + i, range);
        return new Operand(new RefValue(areas));
    }

    /// <summary>A range without the empty rows and columns at its edges; null when nothing is left.</summary>
    public Area? Trimmed(Area area, RefTrim rows, RefTrim columns)
    {
        Host?.Require(area);
        int top = int.MaxValue, left = int.MaxValue, bottom = -1, right = -1;
        Source.ForEach(area.Sheet, area.Range, (int r, int c, in CellValue v) =>
        {
            if (v.IsEmpty) return;
            (top, bottom) = (Math.Min(top, r), Math.Max(bottom, r));
            (left, right) = (Math.Min(left, c), Math.Max(right, c));
        });
        if (bottom < 0) return null;
        var range = area.Range;
        return new Area(area.Sheet, new CellRange((rows & RefTrim.Leading) != 0 ? top : range.Top, (columns & RefTrim.Leading) != 0 ? left : range.Left,
            (rows & RefTrim.Trailing) != 0 ? bottom : range.Bottom, (columns & RefTrim.Trailing) != 0 ? right : range.Right));
    }

    /// <summary>What is computed stands in a name of the whole workbook.</summary>
    private bool _inBookName;

    public bool InBookName => _inBookName;

    private Operand Name(NameNode n)
    {
        if (n.Sheet is null)
            for (var s = Scope; s is not null; s = s.Parent)
                if (string.Equals(s.Name, n.Name, StringComparison.OrdinalIgnoreCase)) return s.Value;
        var sheet = n.Sheet is null ? Sheet : Source.SheetIndex(n.Sheet);
        if (sheet < 0) return CellError.Ref;
        // A name of the whole workbook sees the names of the workbook first, not those of the sheet it is used on.
        var text = _inBookName && n.Sheet is null ? Source.DefinedName(n.Name, -1) : null;
        var ofBook = text is not null;
        if (text is null)
        {
            text = Source.DefinedName(n.Name, sheet);
            ofBook = text is not null && !Source.IsSheetName(n.Name, sheet);
        }
        if (text is null && n.Sheet is null && FunctionLibrary.Find(n.Name) is { Body: not null } passed && Parser.StripPrefix(n.Name).Equals(passed.Name, StringComparison.OrdinalIgnoreCase)) return new Operand(new Lambda([], n, null) { BuiltIn = passed });
        if (text is null)
        {
            // A table's name alone means its data.
            return Source.TableByName(n.Name) is not null ? Structured(new StructuredNode(n.Name, TablePart.None, null, null)) : CellError.Name;
        }
        if (NameCache.Get(text) is not { } tree) return CellError.Name;
        // Names that lead back to themselves; a LAMBDA calling itself by its name is long done here.
        if (_names >= 64) throw new EvalError(CellError.Name);
        _names++;
        var (scope, inBookName, mode) = (Scope, _inBookName, ArrayMode);
        (Scope, _inBookName, ArrayMode) = (null, ofBook, true); // a name computes with whole ranges, whoever asks
        try { return Eval(tree); }
        finally
        {
            (Scope, _inBookName, ArrayMode) = (scope, inBookName, mode);
            _names--;
        }
    }

    public readonly ParsedTexts NameCache = new();

    private Operand Structured(StructuredNode s)
    {
        var table = s.Table is null ? TableAt(Sheet, Row, Column) : Source.TableByName(s.Table);
        if (table is null) return CellError.Ref;
        if (TableArea(table, s, Row) is { } area) return new Operand(new RefValue(area));
        // "this row" beside the table is no broken reference, only no value
        return (s.Parts & TablePart.ThisRow) != 0 && TableArea(table, s, table.Range.Top + (table.HasHeader ? 1 : 0)) is not null ? CellError.Value : CellError.Ref;
    }

    /// <summary>The cells a structured reference picks, null when it names nothing.</summary>
    internal static Area? TableArea(TableInfo table, StructuredNode s, int formulaRow)
    {
        var range = table.Range;
        int left = range.Left, right = range.Right;
        if (s.FirstColumn is { } first)
        {
            var a = IndexOf(first);
            var b = s.LastColumn is { } last ? IndexOf(last) : a;
            if (a < 0 || b < 0) return null;
            left = range.Left + Math.Min(a, b);
            right = range.Left + Math.Max(a, b);
        }
        var dataTop = range.Top + (table.HasHeader ? 1 : 0);
        var dataBottom = range.Bottom - (table.HasTotals ? 1 : 0);
        int top = dataTop, bottom = dataBottom;
        if ((s.Parts & TablePart.ThisRow) != 0)
        {
            if (formulaRow < dataTop || formulaRow > dataBottom) return null;
            top = bottom = formulaRow;
        }
        else if ((s.Parts & TablePart.All) != 0) { top = range.Top; bottom = range.Bottom; }
        else if (s.Parts != TablePart.None)
        {
            var data = (s.Parts & TablePart.Data) != 0;
            var headers = (s.Parts & TablePart.Headers) != 0 && table.HasHeader;
            var totals = (s.Parts & TablePart.Totals) != 0 && table.HasTotals;
            if (!data && !headers && !totals) return null;
            top = headers ? range.Top : data ? dataTop : range.Bottom;
            bottom = totals ? range.Bottom : data ? dataBottom : range.Top;
        }
        return bottom < top ? null : new Area(table.Sheet, new CellRange(top, left, bottom, right));

        int IndexOf(string name)
        {
            for (var i = 0; i < table.Columns.Count; i++)
                if (string.Equals(table.Columns[i], name, StringComparison.OrdinalIgnoreCase)) return i;
            return -1;
        }
    }

    private TableInfo? TableAt(int sheet, int row, int column) => Source.TableAt(sheet, row, column);

    // ---- reading ----

    /// <summary>The value of an operand: references become the cell, the intersecting cell or an array.</summary>
    public CellValue Value(in Operand o)
    {
        if (o.Grid is { } grid)
        {
            var shown = NewArray(grid.Cells.GetLength(0), grid.Cells.GetLength(1));
            for (var r1 = 0; r1 < shown.GetLength(0); r1++)
                for (var c1 = 0; c1 < shown.GetLength(1); c1++) shown[r1, c1] = grid.Cells[r1, c1].Ref is null ? grid.Cells[r1, c1].Value : CellValue.Of(CellError.Value);
            return CellValue.Of(shown);
        }
        if (o.Ref is not { } r) return o.Lambda is null ? o.Value : CellValue.Of(CellError.Calc);
        if (r.Areas.Length != 1) return CellValue.Of(CellError.Value);
        var area = r.Areas[0];
        if (area.Range.IsSingle) return Cell(area.Sheet, area.Range.Top, area.Range.Left);
        return ArrayMode ? CellValue.Of(Read(area)) : Intersect(area);
    }

    /// <summary>One value: the first element of an array.</summary>
    public CellValue Single(in Operand o)
    {
        var v = Value(o);
        return v.Kind == ValueKind.Array ? v.Array[0, 0] : v;
    }

    private CellValue Intersect(in Area a)
    {
        var range = a.Range;
        if (range.Left == range.Right && Row >= range.Top && Row <= range.Bottom) return Cell(a.Sheet, Row, range.Left);
        if (range.Top == range.Bottom && Column >= range.Left && Column <= range.Right) return Cell(a.Sheet, range.Top, Column);
        return CellValue.Of(CellError.Value);
    }

    public CellValue Cell(int sheet, int row, int column)
    {
        Host?.Require(new Area(sheet, new CellRange(row, column, row, column)));
        return Source.Value(sheet, row, column);
    }

    /// <summary>The size a range is read with: large ones end where the sheet's content ends.</summary>
    public (int Rows, int Columns) Extent(in Area a)
    {
        var range = a.Range;
        int rows = range.Rows, columns = range.Columns;
        if ((long)rows * columns <= 10000) return (rows, columns);
        var used = Source.Used(a.Sheet);
        if (used is not { } u) return (1, 1);
        return (Math.Max(1, Math.Min(range.Bottom, u.Bottom) - range.Top + 1), Math.Max(1, Math.Min(range.Right, u.Right) - range.Left + 1));
    }

    /// <summary>A range as an array.</summary>
    public CellValue[,] Read(in Area a)
    {
        var (rows, columns) = Extent(a);
        return Read(a, rows, columns);
    }

    public CellValue[,] Read(in Area a, int rows, int columns)
    {
        Host?.Require(a);
        var key = new Area(a.Sheet, new CellRange(a.Range.Top, a.Range.Left, a.Range.Top + rows - 1, a.Range.Left + columns - 1));
        if ((long)rows * columns > 256 && Host?.Cached(key, null) is { } cached) return cached;
        var values = NewArray(rows, columns);
        int top = a.Range.Top, left = a.Range.Left;
        Source.ForEach(a.Sheet, key.Range, (int r, int c, in CellValue v) => values[r - top, c - left] = v);
        if ((long)rows * columns > 256) Host?.Cached(key, values);
        return values;
    }

    /// <summary>The totals of a block of cells, going on from a block above it that was summed before.</summary>
    public Tally Tally(in Area a)
    {
        Host?.Require(a);
        if (Host is not null) return Host.Tally(a);
        var t = new Tally();
        Source.ForEach(a.Sheet, a.Range, (int _, int _, in CellValue v) => t.Add(v));
        return t;
    }

    /// <summary>Visits the non-empty values of a reference, the elements of an array or the single value.</summary>
    public void Each(in Operand o, Action<CellValue> visit)
    {
        if (o.Grid is { } grid)
        {
            foreach (var cell in grid.Cells) Each(cell, visit);
            return;
        }
        if (o.Ref is { } r)
        {
            foreach (var a in r.Areas)
            {
                Host?.Require(a);
                Source.ForEach(a.Sheet, a.Range, (int _, int _, in CellValue v) => visit(v));
            }
        }
        else if (o.Value.Kind == ValueKind.Array)
            foreach (var v in o.Value.Array) visit(v);
        else visit(o.Value);
    }

    /// <summary>The numbers of arguments as SUM sees them: from references and arrays only numbers, typed arguments converted. Errors end the call.</summary>
    public void Numbers(Operand[] args, Action<double> visit, int from = 0)
    {
        // Values given directly are read before ranges, so their error is the one that shows.
        if (args.Length - from > 1)
            for (var i = from; i < args.Length; i++)
                if (args[i].Ref is null && args[i].Value.Kind is ValueKind.Text or ValueKind.Error) Number(args[i].Value);
        for (var i = from; i < args.Length; i++) Numbers(args[i], visit);
    }

    public void Numbers(in Operand o, Action<double> visit)
    {
        if (o.IsMissing) return;
        if (o.Ref is not null || o.Grid is not null || o.Value.Kind == ValueKind.Array)
            Each(o, v =>
            {
                if (v.Kind == ValueKind.Number) visit(v.Number);
                else if (v.IsError) throw new EvalError(v.Error);
            });
        else visit(Number(o.Value));
    }

    public List<double> NumberList(Operand[] args, int from = 0)
    {
        var list = new List<double>();
        Numbers(args, list.Add, from);
        return list;
    }

    // ---- conversions ----

    public double Number(in CellValue v)
    {
        switch (v.Kind)
        {
            case ValueKind.Number or ValueKind.Bool: return v.Number;
            case ValueKind.Empty: return 0;
            case ValueKind.Error: throw new EvalError(v.Error);
            case ValueKind.Text:
                return TryNumber(v.Text, out var d) ? d : throw new EvalError(CellError.Value);
            default: return Number(v.Array[0, 0]);
        }
    }

    public string Text(in CellValue v) => v.Kind switch
    {
        ValueKind.Number => Values.NumberText(v.Number, Options.DecimalSeparator),
        ValueKind.Text => v.Text,
        ValueKind.Bool => v.Bool ? Options.Polish ? "PRAWDA" : "TRUE" : Options.Polish ? "FAŁSZ" : "FALSE",
        ValueKind.Error => throw new EvalError(v.Error),
        ValueKind.Array => Text(v.Array[0, 0]),
        _ => "",
    };

    public bool Boolean(in CellValue v) => v.Kind switch
    {
        ValueKind.Number or ValueKind.Bool => v.Number != 0,
        ValueKind.Empty => false,
        ValueKind.Error => throw new EvalError(v.Error),
        ValueKind.Array => Boolean(v.Array[0, 0]),
        _ => TryBoolean(v.Text, out var b) ? b : throw new EvalError(CellError.Value),
    };

    public bool TryNumber(string text, out double value) => Values.TryParseNumber(text, Options, Date1904, out value);

    /// <summary>The words for true and false of the user's language; those of another are just text.</summary>
    public bool TryBoolean(string text, out bool value)
    {
        value = text.Equals(Options.Polish ? "PRAWDA" : "TRUE", StringComparison.OrdinalIgnoreCase);
        return value || text.Equals(Options.Polish ? "FAŁSZ" : "FALSE", StringComparison.OrdinalIgnoreCase);
    }

    public string ErrorText(CellError e) => CellValue.ErrorText(e, Options.Polish);

    // ---- operators ----

    private Operand Unary(UnaryNode u)
    {
        switch (u.Operator)
        {
            case '@':
            {
                var o = Eval(u.Operand);
                if (o.Ref is { } r) return r.Areas.Length == 1 ? r.Areas[0].Range.IsSingle ? o : Intersect(r.Areas[0]) : CellError.Value;
                return o.Value.Kind == ValueKind.Array ? o.Value.Array[0, 0] : o.Value;
            }
            case '#':
            {
                var o = Eval(u.Operand);
                if (o.Ref is not { IsSingleCell: true } r) return o.Value.IsError ? o.Value : CellError.Ref;
                return Spill(r.Areas[0]);
            }
            case '+': return Value(Eval(u.Operand));
            default:
            {
                var v = Value(Eval(u.Operand));
                var percent = u.Operator == '%';
                return Map(v, x => x.IsError ? x : Convert(x, percent));
            }
        }

        CellValue Convert(in CellValue x, bool percent)
        {
            try { return CellValue.Of(percent ? Number(x) / 100 : -Number(x)); }
            catch (EvalError e) { return CellValue.Of(e.Error); }
        }
    }

    /// <summary>The range spilled from a cell (A1#).</summary>
    public Operand Spill(in Area anchor)
    {
        Host?.Require(anchor);
        var range = Host?.SpillOf(anchor.Sheet, anchor.Range.Top, anchor.Range.Left);
        if (range is null && Source.Mode(anchor.Sheet, anchor.Range.Top, anchor.Range.Left, out var area) != FormulaMode.Normal) range = area;
        return range is { } s ? new Operand(new RefValue(new Area(anchor.Sheet, s))) : CellError.Ref;
    }

    /// <summary>"a+b+c+…" nests to the left as deep as it is long, so that side is followed in a loop.</summary>
    private Operand Binary(BinaryNode b)
    {
        if (b.Left is not BinaryNode) return b.OnReferences ? Join(b, Eval(b.Left)) : Operate(b, Value(Eval(b.Left)));
        var chain = new Stack<BinaryNode>();
        Node first = b;
        while (first is BinaryNode next)
        {
            chain.Push(next);
            first = next.Left;
        }
        var left = Eval(first);
        while (chain.TryPop(out var node)) left = node.OnReferences ? Join(node, left) : Operate(node, Value(left));
        return left;
    }

    private Operand Operate(BinaryNode b, in CellValue x)
    {
        var y = Value(Eval(b.Right));
        var op = ReferenceEquals(b, _last) && b.Code is '+' or '-' ? b.Code | Cleaned : b.Code;
        if (x.Kind != ValueKind.Array && y.Kind != ValueKind.Array) return Apply(op, x, y);
        int rows = 1, columns = 1;
        if (x.Kind == ValueKind.Array) (rows, columns) = (x.Array.GetLength(0), x.Array.GetLength(1));
        if (y.Kind == ValueKind.Array) (rows, columns) = (Math.Max(rows, y.Array.GetLength(0)), Math.Max(columns, y.Array.GetLength(1)));
        var result = NewArray(rows, columns);
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < columns; c++) result[r, c] = Apply(op, Element(x, r, c), Element(y, r, c));
        return result;
    }

    public CellValue Map(in CellValue v, Func<CellValue, CellValue> f)
    {
        if (v.Kind != ValueKind.Array) return f(v);
        var a = v.Array;
        var result = new CellValue[a.GetLength(0), a.GetLength(1)];
        for (var r = 0; r < a.GetLength(0); r++)
            for (var c = 0; c < a.GetLength(1); c++) result[r, c] = f(a[r, c]);
        return CellValue.Of(result);
    }

    private const int Cleaned = 1 << 30;

    /// <summary>What is joined to more than a cell holds loses its end.</summary>
    public static string Cut(string s) => s.Length > MaxText ? s[..MaxText] : s;

    /// <summary>The result of an operator: what is too small for all its digits is 0.</summary>
    private static CellValue Normal(double v) => CellValue.Of(Math.Abs(v) < 2.2250738585072014E-308 ? 0 : v);

    /// <summary>A number, or the error that stands there or comes from text that is none. Without exceptions, which are slow by the thousand.</summary>
    private bool TryNumber(in CellValue v, out double number, out CellValue error)
    {
        error = v;
        number = v.Number;
        switch (v.Kind)
        {
            case ValueKind.Number or ValueKind.Bool or ValueKind.Empty: return true;
            case ValueKind.Text when TryNumber(v.Text, out number): return true;
            case ValueKind.Text: error = CellValue.Of(CellError.Value); return false;
            default: return false;
        }
    }

    private CellValue Apply(int op, in CellValue a, in CellValue b)
    {
        if (op is ('+' | Cleaned) or ('-' | Cleaned) or '+' or '-' or '*' or '/' or '^')
        {
            // What stands left is read first: "x"+1/0 is #VALUE!.
            double x, y;
            if (a.Kind == ValueKind.Number && b.Kind == ValueKind.Number) (x, y) = (a.Number, b.Number);
            else if (!TryNumber(a, out x, out var error) || !TryNumber(b, out y, out error)) return error;
            return op switch
            {
                '+' => Normal(x + y), '-' => Normal(x - y), '*' => Normal(x * y), '/' => y == 0 ? CellValue.Of(CellError.Div0) : Normal(x / y),
                '^' => Power(x, y), '+' | Cleaned => CellValue.Of(Values.Add(x, y)), _ => CellValue.Of(Values.Add(x, -y)),
            };
        }
        if (a.IsError) return a;
        try
        {
            if (b.IsError) return b;
            switch (op)
            {
                case '&': return CellValue.Of(Cut(Text(a) + Text(b)));
                case '=': return CellValue.Of(Values.Compare(a, b) == 0);
                case BinaryNode.NotEqual: return CellValue.Of(Values.Compare(a, b) != 0);
                case '<': return CellValue.Of(Values.Compare(a, b) < 0);
                case '>': return CellValue.Of(Values.Compare(a, b) > 0);
                case BinaryNode.LessEqual: return CellValue.Of(Values.Compare(a, b) <= 0);
                case BinaryNode.GreaterEqual: return CellValue.Of(Values.Compare(a, b) >= 0);
                default: return CellValue.Of(CellError.Value);
            }
        }
        catch (EvalError e) { return CellValue.Of(e.Error); }
    }

    public static CellValue Power(double a, double b)
    {
        if (a == 0) return b == 0 ? CellValue.Of(CellError.Num) : b < 0 ? CellValue.Of(CellError.Div0) : CellValue.Of(0.0);
        var r = Math.Pow(a, b);
        if (double.IsNaN(r) && a < 0)
        {
            // An odd root of a negative number is real: (-8)^(1/3).
            var n = 1 / b;
            var rounded = Math.Round(n);
            if (Math.Abs(n - rounded) < 1e-12 && Math.Abs(rounded % 2) == 1) r = -Math.Pow(-a, b);
        }
        return CellValue.Of(r);
    }

    private Operand Join(BinaryNode b, in Operand x)
    {
        var y = Eval(b.Right);
        if (x.Ref is not { } l) return x.Value.IsError ? x.Value : CellError.Value;
        if (y.Ref is not { } r) return y.Value.IsError ? y.Value : CellError.Value;
        if (b.Operator == ",") return new Operand(new RefValue([.. l.Areas, .. r.Areas]));
        if (b.Operator == " " && (l.Areas.Length > 1 || r.Areas.Length > 1))
        {
            var common = new List<Area>();
            foreach (var p in l.Areas)
                foreach (var q in r.Areas)
                    if (p.Sheet == q.Sheet && p.Range.Intersects(q.Range)) common.Add(new Area(p.Sheet, Common(p.Range, q.Range)));
            return common.Count == 0 ? CellError.Null : new Operand(new RefValue([.. common]));
        }
        if (l.Areas.Length != 1 || r.Areas.Length != 1) return CellError.Value;
        Area a = l.Areas[0], c = r.Areas[0];
        // In "Sheet2!A1:B2" the second corner has no sheet of its own and follows the first.
        if (a.Sheet != c.Sheet) return CellError.Value;
        if (b.Operator == ":") return new Operand(new RefValue(new Area(a.Sheet, a.Range.Union(c.Range))));
        if (!a.Range.Intersects(c.Range)) return CellError.Null;
        return new Operand(new RefValue(new Area(a.Sheet, Common(a.Range, c.Range))));

        static CellRange Common(CellRange p, CellRange q) => new(Math.Max(p.Top, q.Top), Math.Max(p.Left, q.Left), Math.Min(p.Bottom, q.Bottom), Math.Min(p.Right, q.Right));
    }

    public string? FormatNumber(double value, string format) => Source.FormatNumber(value, format);

    public static CultureInfo Invariant => CultureInfo.InvariantCulture;
}

/// <summary>Trees of formula texts that are read over and over (defined names, conditional formats).</summary>
internal sealed class ParsedTexts
{
    private readonly Dictionary<string, Node?> _trees = new(StringComparer.Ordinal);

    public void Clear() => _trees.Clear();

    public Node? Get(string text)
    {
        if (_trees.TryGetValue(text, out var tree)) return tree;
        try { tree = Parser.ParseName(text); }
        catch (FormulaException) { tree = null; }
        if (_trees.Count > 10000) _trees.Clear();
        _trees[text] = tree;
        return tree;
    }
}
