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
    private const int MaxCells = 4_000_000, MaxCallDepth = 3000;
    private int _depth, _names, _calls;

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
    }

    /// <summary>The result of a whole formula: a value, or an array for dynamic formulas.</summary>
    public CellValue Result(Node node)
    {
        try
        {
            var o = Eval(node);
            if (o.Lambda is not null) return CellValue.Of(CellError.Calc);
            var v = Value(o);
            if (v.Kind == ValueKind.Array)
            {
                var a = v.Array;
                if (!ArrayMode) return Plain(a[0, 0]);
                return a.Length == 1 ? Plain(a[0, 0]) : v;
            }
            return Plain(v);
        }
        catch (EvalError e) { return CellValue.Of(e.Error); }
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
        var saved = Scope;
        var scope = lambda.Scope;
        for (var i = 0; i < lambda.Parameters.Length; i++)
            scope = new Scope(lambda.Parameters[i], i < args.Length ? args[i] : new Operand(Omitted), scope);
        Scope = scope;
        try { return Eval(lambda.Body); }
        finally
        {
            Scope = saved;
            _depth--;
        }
    }

    /// <summary>Marks a LAMBDA parameter that was not passed; reads as #VALUE!.</summary>
    public static readonly CellValue Omitted = CellValue.Of(CellError.Value);

    private Operand Call(CallNode c)
    {
        if (c.Function is not { } f)
        {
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
            var mode = ArrayMode;
            for (var i = 0; i < args.Length; i++)
            {
                var kind = f.Spec[Math.Min(i, f.Spec.Length - 1)];
                var flag = kind is 'B' or 'W';
                var single = flag || kind == 'S';
                ArrayMode = mode || kind == 'A';
                var o = Eval(c.Arguments[i]);
                if (o.IsMissing)
                {
                    if (f.IsAddIn && i < f.Min) { ArrayMode = mode; return CellError.NA; }
                    if (!f.SkipsMissing && !f.IsAddIn) o = CellValue.Empty;
                }
                else if (f.IsAddIn && single && o.Ref is { IsSingleCell: false }) { ArrayMode = mode; return CellError.Value; }
                else if (f.IsAddIn && kind == 'R' && o.Ref is null && o.Value.Kind == ValueKind.Bool) { ArrayMode = mode; return CellError.Value; }
                if (single && !o.IsMissing)
                {
                    var v = Value(o);
                    if (kind == 'B' && v.Kind == ValueKind.Text)
                    {
                        if (!TryBoolean(v.Text, out var said)) { ArrayMode = mode; return CellError.Value; }
                        v = CellValue.Of(said);
                    }
                    if (f.IsAddIn && !flag && v.Kind == ValueKind.Bool) { ArrayMode = mode; return CellError.Value; }
                    if (v.Kind == ValueKind.Array) lift = true;
                    else if (v.IsError && !f.AcceptsErrors) { ArrayMode = mode; return v; }
                    o = v;
                }
                args[i] = o;
            }
            ArrayMode = mode;
            return lift ? Lift(f, args) : Run(f, args);
        }
        catch (EvalError e) { return e.Error; }
        finally { _depth--; }
    }

    /// <summary>Calls a function with arguments that are there already.</summary>
    private Operand Apply(FunctionDef f, Operand[] args)
    {
        if (args.Length < f.Min || args.Length > f.Max) return CellError.Value;
        var lift = false;
        var given = (Operand[])args.Clone();
        for (var i = 0; i < args.Length; i++)
        {
            if (f.Spec[Math.Min(i, f.Spec.Length - 1)] is not ('S' or 'B' or 'W')) continue;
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
    private static bool IsArithmetic(Exception e) => e is not (OperationCanceledException or OutOfMemoryException or EvalError);

    /// <summary>A function of single values called with arrays: once per element.</summary>
    private Operand Lift(FunctionDef f, Operand[] args)
    {
        int rows = 1, columns = 1;
        for (var i = 0; i < args.Length; i++)
            if (f.Spec[Math.Min(i, f.Spec.Length - 1)] is 'S' or 'B' or 'W' && args[i].Value.Kind == ValueKind.Array)
            {
                rows = Math.Max(rows, args[i].Value.Array.GetLength(0));
                columns = Math.Max(columns, args[i].Value.Array.GetLength(1));
            }
        var result = NewArray(rows, columns);
        var one = new Operand[args.Length];
        for (var r = 0; r < rows; r++)
            for (var c = 0; c < columns; c++)
            {
                CellValue? error = null;
                for (var i = 0; i < args.Length; i++)
                {
                    one[i] = args[i];
                    if (f.Spec[Math.Min(i, f.Spec.Length - 1)] is not ('S' or 'B' or 'W')) continue;
                    var v = Element(args[i].Value, r, c);
                    if (v.IsError && !f.AcceptsErrors) error ??= v;
                    one[i] = v;
                }
                result[r, c] = error ?? Single(Run(f, one));
            }
        return result;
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
        if (info.Book is not null) return CellError.Ref;
        var r = References.Resolve(info, Row, Column);
        var range = r.Kind switch
        {
            RefKind.Columns => new CellRange(0, Math.Min(r.A.Column, r.B.Column), CellRef.MaxRows - 1, Math.Max(r.A.Column, r.B.Column)),
            RefKind.Rows => new CellRange(Math.Min(r.A.Row, r.B.Row), 0, Math.Max(r.A.Row, r.B.Row), CellRef.MaxColumns - 1),
            RefKind.Cell => new CellRange(r.A.Row, r.A.Column, r.A.Row, r.A.Column),
            _ => CellRange.Between(new CellRef(r.A.Row, r.A.Column), new CellRef(r.B.Row, r.B.Column)),
        };
        if (r.Sheet is null) return new Operand(new RefValue(new Area(Sheet, range)));
        var first = Source.SheetIndex(r.Sheet);
        if (first < 0) return CellError.Ref;
        if (r.LastSheet is null) return new Operand(new RefValue(new Area(first, range)));
        var last = Source.SheetIndex(r.LastSheet);
        if (last < 0) return CellError.Ref;
        if (last < first) (first, last) = (last, first);
        var areas = new Area[last - first + 1];
        for (var i = 0; i < areas.Length; i++) areas[i] = new Area(first + i, range);
        return new Operand(new RefValue(areas));
    }

    private Operand Name(NameNode n)
    {
        if (n.Sheet is null)
            for (var s = Scope; s is not null; s = s.Parent)
                if (string.Equals(s.Name, n.Name, StringComparison.OrdinalIgnoreCase)) return s.Value;
        var sheet = n.Sheet is null ? Sheet : Source.SheetIndex(n.Sheet);
        if (sheet < 0) return CellError.Ref;
        var text = Source.DefinedName(n.Name, sheet);
        if (text is null && n.Sheet is null && FunctionLibrary.Find(n.Name) is { Body: not null } passed) return new Operand(new Lambda([], n, null) { BuiltIn = passed });
        if (text is null)
        {
            // A table's name alone means its data.
            return Source.TableByName(n.Name) is not null ? Structured(new StructuredNode(n.Name, TablePart.None, null, null)) : CellError.Name;
        }
        if (NameCache.Get(text) is not { } tree) return CellError.Name;
        // Names that lead back to themselves; a LAMBDA calling itself by its name is long done here.
        if (_names >= 64) throw new EvalError(CellError.Name);
        _names++;
        var scope = Scope;
        Scope = null;
        try { return Eval(tree); }
        finally
        {
            Scope = scope;
            _names--;
        }
    }

    public readonly ParsedTexts NameCache = new();

    private Operand Structured(StructuredNode s)
    {
        var table = s.Table is null ? TableAt(Sheet, Row, Column) : Source.TableByName(s.Table);
        if (table is null) return CellError.Ref;
        return TableArea(table, s, Row) is { } area ? new Operand(new RefValue(area)) : CellError.Ref;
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
        for (var i = from; i < args.Length; i++) Numbers(args[i], visit);
    }

    public void Numbers(in Operand o, Action<double> visit)
    {
        if (o.IsMissing) return;
        if (o.Ref is not null || o.Value.Kind == ValueKind.Array)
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
        var op = b.Code;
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

    private CellValue Apply(int op, in CellValue a, in CellValue b)
    {
        if (a.IsError) return a;
        if (b.IsError) return b;
        try
        {
            switch (op)
            {
                case '+': return CellValue.Of(Values.Add(Number(a), Number(b)));
                case '-': return CellValue.Of(Values.Add(Number(a), -Number(b)));
                case '*': return CellValue.Of(Number(a) * Number(b));
                case '/':
                {
                    double n = Number(a), d = Number(b);
                    return d == 0 ? CellValue.Of(CellError.Div0) : CellValue.Of(n / d);
                }
                case '^': return Power(Number(a), Number(b));
                case '&':
                {
                    var s = Text(a) + Text(b);
                    return s.Length > 32767 ? CellValue.Of(CellError.Value) : CellValue.Of(s);
                }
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

    public string FormatNumber(double value, string format) => Source.FormatNumber(value, format);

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
        try { tree = Parser.Parse(text.StartsWith('=') ? text[1..] : text); }
        catch (FormulaException) { tree = null; }
        if (_trees.Count > 10000) _trees.Clear();
        _trees[text] = tree;
        return tree;
    }
}
