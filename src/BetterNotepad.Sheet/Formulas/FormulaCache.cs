using System.Text;

namespace BetterNotepad.Sheet.Formulas;

/// <summary>A cell or range a formula reads, still relative to the formula's cell. <see cref="To"/>: the other end of "A1:Data!B2" and the like.</summary>
internal readonly record struct ReadRange(RefInfo Ref, int FirstSheet, int LastSheet, RefInfo? To);

/// <summary>What a formula reads, collected once per tree and sheet: formulas filled down a column share it.</summary>
internal sealed class Reads
{
    public ReadRange[] Ranges = [];
    public StructuredNode[] Tables = [];
    public TableInfo[] WholeTables = [];
    public bool Volatile;
    /// <summary>Reads another workbook: the stored result stays.</summary>
    public bool External;
    /// <summary>Calls a function that is neither built in nor defined.</summary>
    public bool Unknown;
    /// <summary>SUBTOTAL and AGGREGATE: the result depends on which rows are hidden.</summary>
    public bool SeesHiddenRows;
}

/// <summary>A parsed formula; the tree is null when the text does not parse.</summary>
internal sealed class ParsedFormula(Node? tree)
{
    public readonly Node? Tree = tree;
    private Reads? _reads;
    private int _sheet;
    private Dictionary<int, Reads>? _more;

    public Reads ReadsOn(int sheet, Func<Node, int, Reads> collect)
    {
        if (_reads is null)
        {
            _sheet = sheet;
            return _reads = collect(Tree!, sheet);
        }
        if (_sheet == sheet) return _reads;
        _more ??= [];
        return _more.TryGetValue(sheet, out var r) ? r : _more[sheet] = collect(Tree!, sheet);
    }
}

/// <summary>Parsed formulas. Formulas that differ only by where they stand (filled down a column) share one tree.</summary>
internal sealed class FormulaCache
{
    private readonly Dictionary<string, ParsedFormula> _trees = new(StringComparer.Ordinal);
    private readonly Dictionary<string, ParsedFormula>.AlternateLookup<ReadOnlySpan<char>> _byKey;
    private readonly List<Token> _tokens = [];
    private char[] _key = new char[256];
    private int _length;

    public FormulaCache() => _byKey = _trees.GetAlternateLookup<ReadOnlySpan<char>>();

    public int Count => _trees.Count;

    public void Clear() => _trees.Clear();

    /// <summary>The tree of a file-form formula standing at a cell.</summary>
    public ParsedFormula Get(string text, int row, int column)
    {
        _tokens.Clear();
        Tokenizer.Tokenize(text, FormulaLocale.English, _tokens);
        _length = 0;
        var copied = 0;
        foreach (var t in _tokens)
        {
            if (t.Kind != TokenKind.Reference) continue;
            var r = t.Ref!;
            Put(text.AsSpan(copied, t.Start - copied));
            Put('\u0001');
            if (r.Book is not null || r.Sheet is not null)
            {
                Put(r.Book);
                Put('\u0002');
                Put(r.Sheet);
                Put('\u0002');
                Put(r.LastSheet);
            }
            Put((char)('\u0003' + (int)r.Kind));
            Corner(r.A);
            if (r.Kind != RefKind.Cell) Corner(r.B);
            copied = t.End;
        }
        Put(text.AsSpan(copied));
        var key = _key.AsSpan(0, _length);
        if (_byKey.TryGetValue(key, out var known)) return known;
        Node? tree;
        try { tree = Parser.Parse(text, _tokens, row, column, FormulaLocale.English); }
        catch (FormulaException) { tree = null; }
        return _trees[key.ToString()] = new ParsedFormula(tree);

        void Corner(RefPart p)
        {
            Put(p.RowAbsolute ? '$' : ':');
            Number(p.RowAbsolute ? p.Row : p.Row - row);
            Put(p.ColumnAbsolute ? '$' : ':');
            Number(p.ColumnAbsolute ? p.Column : p.Column - column);
        }
    }

    private void Put(ReadOnlySpan<char> s)
    {
        if (_length + s.Length + 2 > _key.Length) Array.Resize(ref _key, (_length + s.Length + 2) * 2);
        s.CopyTo(_key.AsSpan(_length));
        _length += s.Length;
    }

    private void Put(char c) => Put(new ReadOnlySpan<char>(in c));

    /// <summary>A number in two characters: shorter than digits, and only equality matters.</summary>
    private void Number(int n)
    {
        if (_length + 2 > _key.Length) Array.Resize(ref _key, _key.Length * 2);
        _key[_length++] = (char)(n & 0xFFFF);
        _key[_length++] = (char)(n >> 16 & 0xFFFF);
    }
}
