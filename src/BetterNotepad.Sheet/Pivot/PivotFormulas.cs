using System.Runtime.CompilerServices;
using System.Text;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Sheet.Pivots;

/// <summary>A name in the formula of a calculated field or item, and where it stands in the text.</summary>
internal readonly record struct PivotName(int Start, int End, int Field, int Item);

/// <summary>
/// Formulas of calculated fields (names of fields: Sales*0.23) and calculated items (names of items: North+'South East', Region[1]).
/// Before the normal parser reads them the names become plain words, so they may hold any characters.
/// </summary>
internal static class PivotFormulas
{
    private const string Word = "_pivotname";
    private const int MaxDepth = 32;

    /// <summary>Formulas once read, for as long as the cache lives.</summary>
    private static readonly ConditionalWeakTable<PivotCache, Dictionary<(string, int), (Node? Node, PivotName[] Names)>> Read = [];

    // ───────────── names ─────────────

    /// <summary>
    /// The names in a formula: of fields when <paramref name="itemsOf"/> is -1, else of the items of that field. Names nobody knows come
    /// with -1. <paramref name="text"/> gives the shown name of an item.
    /// </summary>
    public static List<PivotName> Names(string formula, PivotCache cache, int itemsOf)
    {
        var list = new List<PivotName>();
        for (var i = 0; i < formula.Length;)
        {
            var c = formula[i];
            if (c == '"')
            {
                i = formula.IndexOf('"', i + 1) is >= 0 and var close ? close + 1 : formula.Length;
                continue;
            }
            if (char.IsAsciiDigit(c) || c == '.')
            {
                while (i < formula.Length && (char.IsAsciiDigit(formula[i]) || formula[i] == '.' || (formula[i] is 'E' or 'e' && i + 1 < formula.Length && (char.IsAsciiDigit(formula[i + 1]) || formula[i + 1] is '+' or '-')) || (formula[i] is '+' or '-' && formula[i - 1] is 'E' or 'e'))) i++;
                continue;
            }
            if (c != '\'' && !Tokenizer.IsNameStart(c) && c != '#')
            {
                i++;
                continue;
            }
            var start = i;
            var name = Part(formula, ref i, cache, itemsOf);
            if (name.Length == 0)
            {
                i = Math.Max(i, start + 1);
                continue;
            }
            // Region[North], 'Region'[1]
            if (i < formula.Length && formula[i] == '[')
            {
                i++;
                var inside = i;
                var item = Part(formula, ref i, cache, itemsOf < 0 ? cache.FieldIndex(name) : itemsOf);
                if (item.Length == 0)
                {
                    while (i < formula.Length && formula[i] != ']') i++;
                    item = formula[inside..i].Trim();
                }
                while (i < formula.Length && formula[i] != ']') i++;
                if (i < formula.Length) i++;
                var field = cache.FieldIndex(name);
                var at = field < 0 ? -1 : ItemOf(cache, field, item);
                if (at < 0 && field >= 0 && item.Length > 0 && int.TryParse(item, out var place) && item[0] is not ('+' or '-')) at = -2 - place; // by its place in the table
                list.Add(new PivotName(start, i, field, at));
                continue;
            }
            if (i < formula.Length && formula[i] == '(' && formula[start] != '\'') continue; // a function
            if (name.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || name.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) continue;
            if (name[0] == '#' && CellValue.ParseError(name) is not null) continue;
            list.Add(itemsOf < 0 ? new PivotName(start, i, cache.FieldIndex(name), -1) : new PivotName(start, i, itemsOf, ItemOf(cache, itemsOf, name)));
        }
        return list;
    }

    /// <summary>One name: in quotes, or as far as a known one reaches, or one word.</summary>
    private static string Part(string f, ref int i, PivotCache cache, int itemsOf)
    {
        if (i >= f.Length) return "";
        if (f[i] == '\'')
        {
            var sb = new StringBuilder();
            for (i++; i < f.Length; i++)
            {
                if (f[i] == '\'')
                {
                    if (i + 1 >= f.Length || f[i + 1] != '\'') break;
                    i++;
                }
                sb.Append(f[i]);
            }
            i = Math.Min(f.Length, i + 1);
            return sb.ToString();
        }
        var longest = "";
        foreach (var known in itemsOf < 0 ? ((IEnumerable<PivotCacheField>)cache.Fields).Select(x => x.Name) : cache.Items(itemsOf).Select(v => PivotTexts.Of(v, cache.Region)))
            if (known.Length > longest.Length && string.Compare(f, i, known, 0, known.Length, StringComparison.OrdinalIgnoreCase) == 0 && (i + known.Length == f.Length || !Tokenizer.IsNameChar(f[i + known.Length]) || !Tokenizer.IsNameChar(known[^1]))) longest = known;
        if (longest.Length > 0)
        {
            i += longest.Length;
            return longest;
        }
        var start = i;
        if (f[i] == '#') i++;
        while (i < f.Length && (Tokenizer.IsNameChar(f[i]) || f[i] is '/' or '!' && f[start] == '#')) i++;
        return f[start..i];
    }

    private static int ItemOf(PivotCache cache, int field, string name)
    {
        var items = cache.Items(field);
        for (var i = 0; i < items.Count; i++)
            if (string.Equals(PivotTexts.Of(items[i], cache.Region), name, StringComparison.OrdinalIgnoreCase)) return i;
        return -1;
    }

    /// <summary>A name as it has to stand in a formula: in quotes unless it is one plain word.</summary>
    public static string Quote(string name)
    {
        var plain = name.Length > 0 && Tokenizer.IsNameStart(name[0]) && !name.Any(c => !Tokenizer.IsNameChar(c)) && CellRef.Parse(name) is null;
        return plain ? name : "'" + name.Replace("'", "''") + "'";
    }

    private static string WithWords(string formula, IReadOnlyList<PivotName> names)
    {
        var sb = new StringBuilder();
        var copied = 0;
        for (var i = 0; i < names.Count; i++)
        {
            sb.Append(formula, copied, names[i].Start - copied).Append(' ').Append(Word).Append(i).Append(' ');
            copied = names[i].End;
        }
        return sb.Append(formula, copied, formula.Length - copied).ToString();
    }

    /// <summary>
    /// What the user typed ("=Sales*0,23") in the form of the file. Throws <see cref="PivotRefusal.FormulaInvalid"/> with the word nobody
    /// knows, or for anything a formula of a pivot table cannot have (references, unknown functions).
    /// </summary>
    public static string ToFile(string typed, PivotCache cache, int itemsOf, FormulaLocale locale)
    {
        typed = typed.Trim();
        if (typed.StartsWith('=')) typed = typed[1..].Trim();
        var names = Names(typed, cache, itemsOf);
        var owner = itemsOf < 0 ? "" : Quote(cache.Fields[itemsOf].Name);
        foreach (var n in names)
            if (itemsOf < 0 ? n.Field < 0 || n.Item != -1 : n.Field != itemsOf || n.Item == -1) throw new PivotException(PivotRefusal.FormulaInvalid, name: typed[n.Start..n.End]);
        string file;
        try
        {
            file = FormulaText.ToFile(WithWords(typed, names), locale, null, _ => false);
            Check(Parser.Parse(file));
        }
        catch (FormulaException e)
        {
            throw new PivotException(PivotRefusal.FormulaInvalid, name: e.Message);
        }
        for (var i = names.Count - 1; i >= 0; i--)
        {
            var n = names[i];
            var name = itemsOf < 0 ? Quote(cache.Fields[n.Field].Name) : n.Item >= 0 ? $"{owner}[{Quote(PivotTexts.Of(cache.Items(n.Field)[n.Item], cache.Region))}]" : typed[n.Start..n.End];
            file = file.Replace(Word + i, name, StringComparison.OrdinalIgnoreCase);
        }
        return file.Trim();
    }

    private static void Check(Node n)
    {
        switch (n)
        {
            case RefNode or StructuredNode or ArrayNode or InvokeNode: throw new PivotException(PivotRefusal.FormulaInvalid);
            case NameNode x when !x.Name.StartsWith(Word, StringComparison.OrdinalIgnoreCase): throw new PivotException(PivotRefusal.FormulaInvalid, name: x.Name);
            case UnaryNode u: Check(u.Operand); break;
            case BinaryNode b: Check(b.Left); Check(b.Right); break;
            case ParenNode p: Check(p.Inner); break;
            case CallNode c:
                if (c.Function is null) throw new PivotException(PivotRefusal.FormulaInvalid, name: c.Name);
                foreach (var a in c.Arguments) Check(a);
                break;
        }
    }

    // ───────────── computing ─────────────

    private static (Node? Node, PivotName[] Names) Parsed(PivotCache cache, string formula, int itemsOf)
    {
        var all = Read.GetOrCreateValue(cache);
        if (all.TryGetValue((formula, itemsOf), out var known)) return known;
        var names = Names(formula, cache, itemsOf).ToArray();
        Node? node;
        try
        {
            node = Parser.Parse(WithWords(formula, names));
        }
        catch (FormulaException)
        {
            node = null;
        }
        return all[(formula, itemsOf)] = (node, names);
    }

    /// <summary>The columns of the source a calculated field needs, also through other calculated fields.</summary>
    public static void Sources(PivotCache cache, int field, Func<int, int> found) => Sources(cache, field, found, 0);

    private static void Sources(PivotCache cache, int field, Func<int, int> found, int depth)
    {
        if (depth > MaxDepth || cache.Fields[field].Formula is not { } formula) return;
        foreach (var n in Parsed(cache, formula, -1).Names)
            if (n.Field < 0) continue;
            else if (cache.Fields[n.Field].IsCalculated) Sources(cache, n.Field, found, depth + 1);
            else found(n.Field);
    }

    /// <summary>The formula of a calculated field leads back to itself.</summary>
    public static bool IsCircular(PivotCache cache, int field)
    {
        var seen = new HashSet<int>();
        return Leads(field, 0);

        bool Leads(int f, int depth)
        {
            if (depth > MaxDepth) return true;
            foreach (var n in Names(cache.Fields[f].Formula ?? "", cache, -1))
                if (n.Field == field || (n.Field >= 0 && cache.Fields[n.Field].IsCalculated && seen.Add(n.Field) && Leads(n.Field, depth + 1))) return true;
            return false;
        }
    }

    /// <summary>A calculated field: its formula over the sums of the fields it names, whatever function the value field has.</summary>
    public static CellValue Field(PivotCache cache, int field, Func<int, PivotStats> sums) => Field(cache, field, sums, 0);

    private static CellValue Field(PivotCache cache, int field, Func<int, PivotStats> sums, int depth)
    {
        if (depth > MaxDepth) return CellValue.Of(CellError.Ref);
        return Evaluate(cache, cache.Fields[field].Formula ?? "", -1, n => n.Field < 0 ? CellValue.Of(CellError.Name) : cache.Fields[n.Field].IsCalculated ? Field(cache, n.Field, sums, depth + 1) : sums(n.Field).Result(PivotFunction.Sum));
    }

    /// <summary>The formula with a value for every name in it.</summary>
    public static CellValue Evaluate(PivotCache cache, string formula, int itemsOf, Func<PivotName, CellValue> value)
    {
        var (node, names) = Parsed(cache, formula, itemsOf);
        if (node is null) return CellValue.Of(CellError.Name);
        Scope? scope = null;
        for (var i = 0; i < names.Length; i++) scope = new Scope(Word + i, new Operand(value(names[i])), scope);
        var e = new Evaluator(NoCells.Instance, new CalcOptions { Polish = cache.Region.Culture.PolishTerms, DecimalSeparator = cache.Region.Culture.DecimalSeparator is [var c, ..] ? c : '.' });
        e.Set(0, 0, 0, false);
        e.Scope = scope;
        return e.Result(node);
    }

    /// <summary>There are no cells behind these formulas.</summary>
    private sealed class NoCells : ICellSource
    {
        public static readonly NoCells Instance = new();

        public int SheetIndex(string name) => -1;
        public string SheetName(int sheet) => "";
        public int SheetCount => 1;
        public CellValue Value(int sheet, int row, int column) => default;
        public void ForEach(int sheet, CellRange range, CellVisitor visit) { }
        public CellRange? Used(int sheet) => null;
        public string? DefinedName(string name, int fromSheet) => null;
        public TableInfo? TableByName(string name) => null;
        public bool IsRowHidden(int sheet, int row, bool onlyByFilter) => false;
        public string? Formula(int sheet, int row, int column) => null;
        public void SetResult(int sheet, int row, int column, CellValue value) { }
        public bool Date1904 => false;
        public string FormatNumber(double value, string format) => NumberFormats.Get(format).Format(value, SheetCulture.English).Text;
    }
}
