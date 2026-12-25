namespace BetterNotepad.Sheet.Formulas;

/// <summary>Why a cell shows an error, for somebody who writes no formulas for a living.</summary>
/// <param name="Error">The error; null when the cell is part of a circle instead (it shows 0).</param>
/// <param name="Origin">The cell where the error began; the asked cell itself when it began there.</param>
/// <param name="Path">From the asked cell to the origin, both included. For a circle: its cells in the order in which each reads the next.</param>
/// <param name="Part">The piece of the origin's formula that fails, in the user's language ("" when the error was typed in).</param>
/// <param name="English">One sentence.</param>
/// <param name="Polish">The same in Polish.</param>
public sealed record ErrorExplanation(CellError? Error, CellAddress Origin, IReadOnlyList<CellAddress> Path, string Part, string English, string Polish)
{
    public bool IsCircle => Error is null;

    public string In(bool polish) => polish ? Polish : English;
}

/// <summary>
/// Follows an error back to the cell it comes from, finds the part of that cell's formula that fails and says in one sentence what is
/// wrong with it. Computes parts of formulas again, so ask only for the cell the user points at. Not while a calculation runs.
/// </summary>
public sealed partial class ErrorExplainer
{
    private const int MaxSteps = 500, MaxCells = 200_000;

    private readonly ICellSource _source;
    private readonly CalcOptions _options;
    private readonly CalcEngine? _engine;
    private readonly Evaluator _evaluator;
    private readonly FormulaCache _cache = new();
    /// <summary>The sheet of the cell asked about: cells of other sheets are named with theirs.</summary>
    private int _home;

    /// <param name="engine">The workbook's engine: knows circles and the cells a blocked spill wants. Without it only errors are explained.</param>
    public ErrorExplainer(ICellSource source, CalcOptions? options = null, CalcEngine? engine = null)
    {
        _source = source;
        _options = options ?? new CalcOptions();
        _engine = engine;
        _evaluator = new Evaluator(source, _options);
    }

    /// <summary>Null when there is nothing to explain.</summary>
    public ErrorExplanation? Explain(int sheet, int row, int column)
    {
        _home = sheet;
        var at = new CellAddress(sheet, row, column);
        if (_engine?.CircularReferences.Contains(at) == true) return Circle(at);
        var value = _source.Value(sheet, row, column);
        if (!value.IsError) return null;
        var error = value.Error;
        var path = new List<CellAddress> { at };
        var seen = new HashSet<CellAddress> { at };
        while (true)
        {
            var here = path[^1];
            if (_source.Formula(here.Sheet, here.Row, here.Column) is not { } text)
            {
                // Filled by a formula elsewhere, or an error typed or imported as a value.
                if (_source.ArrayAnchor(here.Sheet, here.Row, here.Column) is { } anchor && new CellAddress(here.Sheet, anchor.Row, anchor.Column) is var from && seen.Add(from)) { path.Add(from); continue; }
                return new ErrorExplanation(error, here, path, "", $"{Cell(here)} holds the error {Error(error, false)} as a value, not as the result of a formula.",
                    $"{Cell(here)} zawiera błąd {Error(error, true)} wpisany jako wartość, a nie wynik formuły.");
            }
            if (_cache.Get(text, here.Row, here.Column).Tree is not { } tree)
                return new ErrorExplanation(error, here, path, text, "The formula cannot be read; look for a missing parenthesis or quotation mark.", "Formuły nie da się odczytać; sprawdź, czy nie brakuje nawiasu albo cudzysłowu.");
            Set(here);
            var (part, next) = Find(tree, error);
            if (next is { } cell && path.Count < MaxSteps && seen.Add(cell)) { path.Add(cell); continue; }
            Set(here);
            var (english, polish) = (Describe(part, error, here, false), Describe(part, error, here, true));
            return new ErrorExplanation(error, here, path, FormulaText.Print(part, Locale(_options.Polish), here.Row, here.Column), english, polish);
        }
    }

    private void Set(CellAddress at) => _evaluator.Set(at.Sheet, at.Row, at.Column, _source.Mode(at.Sheet, at.Row, at.Column, out _) != FormulaMode.Normal);

    private FormulaLocale Locale(bool polish) => FormulaLocale.For(polish, _options.DecimalSeparator == ',');

    // ---- where it comes from ----

    private Operand Eval(Node node)
    {
        try { return _evaluator.Eval(node); }
        catch (EvalError e) { return e.Error; }
        catch (NotComputed) { return CellError.NA; }
        catch (Exception e) when (e is not (OutOfMemoryException or OperationCanceledException)) { return CellError.Value; }
    }

    private CellValue Value(Node node, bool asArray = false)
    {
        var mode = _evaluator.ArrayMode;
        _evaluator.ArrayMode |= asArray;
        try { return _evaluator.Value(Eval(node)); }
        catch (EvalError e) { return CellValue.Of(e.Error); }
        finally { _evaluator.ArrayMode = mode; }
    }

    private static bool Fails(in CellValue v, CellError error)
    {
        if (v.Kind != ValueKind.Array) return v.IsError && v.Error == error;
        foreach (var x in v.Array)
            if (x.IsError && x.Error == error) return true;
        return false;
    }

    /// <summary>The smallest part of the formula that gives the error, or the cell the part takes it from.</summary>
    private (Node Part, CellAddress? Next) Find(Node node, CellError error)
    {
        switch (node)
        {
            case ParenNode p: return Find(p.Inner, error);
            case UnaryNode { Operator: not '#' } u when Fails(Value(u.Operand), error): return Find(u.Operand, error);
            case BinaryNode { OnReferences: false } b:
                // The left side is a loop: long sums nest deeply.
                var chain = new Stack<BinaryNode>();
                Node first = b;
                while (first is BinaryNode { OnReferences: false } inner) { chain.Push(inner); first = inner.Left; }
                if (Fails(Value(first), error)) return Find(first, error);
                foreach (var x in chain)
                {
                    if (Fails(Value(x.Right), error)) return Find(x.Right, error);
                    if (chain.Count < 50 && Fails(Value(x), error)) return (x, null);
                }
                return (b, null);
            case CallNode c when c.Function is not null: return FindIn(c, error);
            case CallNode or InvokeNode: return (node, FirstError(node, error));
            default: return (node, ErrorIn(Eval(node), error));
        }
    }

    private (Node Part, CellAddress? Next) FindIn(CallNode c, CellError error)
    {
        var a = c.Arguments;
        switch (c.Name)
        {
            case "LET" or "LAMBDA" or "MAP" or "REDUCE" or "SCAN" or "BYROW" or "BYCOL" or "MAKEARRAY": return (c, FirstError(c, error));
            case "IF" when a.Length > 1:
            {
                var test = Value(a[0]);
                if (Fails(test, error)) return Find(a[0], error);
                if (test.Kind is ValueKind.Number or ValueKind.Bool or ValueKind.Empty) return Find(test.Number != 0 ? a[1] : a.Length > 2 ? a[2] : a[0], error);
                break;
            }
            case "IFERROR" or "IFNA": return Fails(Value(a[0]), error) && !(c.Name == "IFERROR" || error == CellError.NA) ? Find(a[0], error) : Find(a[1], error);
            case "VLOOKUP" or "HLOOKUP" or "LOOKUP" or "MATCH" or "XMATCH" or "XLOOKUP":
                if (Fails(Value(a[0]), error)) return Find(a[0], error);
                return (c, ErrorIn(Eval(c), error) ?? FoundCell(c, error));
        }
        for (var i = 0; i < a.Length; i++)
            if (Matters(c.Name, i, a.Length) && Fails(Value(a[i], true), error)) return Find(a[i], error);
        // INDEX, OFFSET, CHOOSE… hand on a cell that holds the error.
        return (c, ErrorIn(Eval(c), error));
    }

    /// <summary>False for arguments whose errors the function passes over.</summary>
    private static bool Matters(string function, int argument, int count) => function switch
    {
        "COUNT" or "COUNTA" or "COUNTBLANK" or "COUNTIF" or "COUNTIFS" => false,
        "SUMIF" or "AVERAGEIF" => count > 2 ? argument == 2 : argument == 0,
        "SUMIFS" or "AVERAGEIFS" or "MINIFS" or "MAXIFS" => argument == 0,
        "INDEX" or "OFFSET" => argument > 0,
        _ => true,
    };

    /// <summary>The cell VLOOKUP and HLOOKUP found, when it is the one with the error.</summary>
    private CellAddress? FoundCell(CallNode c, CellError error)
    {
        if (c.Name is not ("VLOOKUP" or "HLOOKUP") || Eval(c.Arguments[1]).Ref is not { Areas: [var area] }) return null;
        var line = c.Name == "VLOOKUP" ? area.Range with { Right = area.Range.Left } : area.Range with { Bottom = area.Range.Top };
        var kind = c.Arguments.Length > 3 && !IsTrue(Value(c.Arguments[3])) ? 0 : 1;
        var place = Value(new CallNode("MATCH", [c.Arguments[0], Written(area.Sheet, line), new NumberNode(kind)]) { Function = FunctionLibrary.Find("MATCH") });
        var index = Value(c.Arguments[2]);
        if (place.Kind != ValueKind.Number || index.Kind != ValueKind.Number) return null;
        int at = (int)place.Number - 1, other = (int)index.Number - 1;
        var cell = c.Name == "VLOOKUP" ? new CellAddress(area.Sheet, line.Top + at, area.Range.Left + other) : new CellAddress(area.Sheet, area.Range.Top + other, line.Left + at);
        return area.Range.Contains(cell.Row, cell.Column) && Fails(_source.Value(cell.Sheet, cell.Row, cell.Column), error) ? cell : null;
    }

    private static bool IsTrue(in CellValue v) => v.Kind is ValueKind.Number or ValueKind.Bool && v.Number != 0;

    private RefNode Written(int sheet, CellRange r) => new(new RefInfo(null, _source.SheetName(sheet), null, RefKind.Range, new RefPart(r.Top, r.Left, true, true), new RefPart(r.Bottom, r.Right, true, true)));

    /// <summary>The first cell of a reference that shows the error.</summary>
    private CellAddress? ErrorIn(in Operand o, CellError error)
    {
        if (o.Ref is not { } r) return null;
        CellAddress? found = null;
        foreach (var a in r.Areas)
        {
            var left = MaxCells;
            _source.ForEach(a.Sheet, a.Range, (int row, int column, in CellValue v) =>
            {
                if (found is null && left-- > 0 && v.IsError && v.Error == error) found = new CellAddress(a.Sheet, row, column);
            });
            if (found is not null) break;
        }
        return found;
    }

    /// <summary>For parts that cannot be computed on their own (inside LET and LAMBDA): any reference in them that shows the error.</summary>
    private CellAddress? FirstError(Node node, CellError error)
    {
        var work = new Stack<Node>();
        work.Push(node);
        while (work.TryPop(out var n))
        {
            if (n is RefNode or StructuredNode && ErrorIn(Eval(n), error) is { } cell) return cell;
            foreach (var child in FormulaText.Children(n)) work.Push(child);
        }
        return null;
    }

    // ---- circles ----

    private ErrorExplanation Circle(CellAddress start)
    {
        var members = _engine!.CircularReferences;
        // The shortest way back to the start.
        var cameFrom = new Dictionary<CellAddress, CellAddress>();
        var queue = new Queue<CellAddress>();
        queue.Enqueue(start);
        CellAddress? last = null;
        while (last is null && queue.TryDequeue(out var here))
            foreach (var next in _engine.CircularPrecedents(here))
            {
                if (next == start) { last = here; break; }
                if (members.Contains(next) && cameFrom.TryAdd(next, here)) queue.Enqueue(next);
            }
        var path = new List<CellAddress>();
        for (var at = last ?? start; at != start; at = cameFrom[at]) path.Add(at);
        path.Add(start);
        path.Reverse();
        // Through INDIRECT and the like the way is not written down; then all known members are listed.
        if (last is null) path = [start, .. members.Where(m => m != start).OrderBy(m => (m.Sheet, m.Row, m.Column))];
        var text = _source.Formula(start.Sheet, start.Row, start.Column) ?? "";
        if (path.Count == 1)
            return new ErrorExplanation(null, start, path, text, $"The formula in {Cell(start)} uses its own result, so it cannot be computed.", $"Formuła w {Cell(start)} korzysta z własnego wyniku, więc nie da się jej policzyć.");
        const int shown = 8;
        var list = string.Join(" → ", path.Take(shown).Select(Cell)) + (path.Count > shown ? " → …" : "") + " → " + Cell(start);
        return new ErrorExplanation(null, start, path, text, $"These cells depend on each other in a circle: {list}. Change one of the formulas so that it does not lead back.",
            $"Te komórki zależą od siebie w kółko: {list}. Zmień jedną z formuł tak, żeby nie wracała do początku.");
    }
}
