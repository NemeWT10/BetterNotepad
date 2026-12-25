using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Sheet;

/// <summary>
/// The cell formats of a workbook. Cells hold only a number into <see cref="this[int]"/>; equal formats share one. It only grows:
/// undo may point at any format used before, and saving writes just the new ones behind those of the file.
/// </summary>
public sealed class StyleTable
{
    private readonly List<CellStyle> _items = [];
    private readonly Dictionary<CellStyle, int> _index = [];
    private readonly List<NumberFormat> _formats = [];
    private readonly Lock _lock = new();
    private CellStyle[] _view = [];
    private NumberFormat[] _formatView = [];

    internal StyleTable(SheetCulture culture) => Culture = culture;

    internal SheetCulture Culture { get; }

    /// <summary>Formats 0…n-1 are the file's, in its order.</summary>
    internal int FileCount { get; set; }

    public int Count => _view.Length;

    public CellStyle this[int id] => (uint)id < (uint)_view.Length ? _view[id] : _view[0];

    /// <summary>The number format of a cell format, the regional ones resolved.</summary>
    public NumberFormat FormatOf(int id) => (uint)id < (uint)_formatView.Length ? _formatView[id] : _formatView[0];

    /// <summary>The code a style shows numbers with: the regional built-in ones (short date…) as the region writes them.</summary>
    public string CodeOf(CellStyle s) => s.BuiltInFormat is { } id && NumberFormats.IsRegional(id) ? NumberFormats.BuiltIn(id, Culture) : s.NumberFormat;

    /// <summary>The number of a format, added when it is new.</summary>
    public int Add(CellStyle style)
    {
        lock (_lock)
        {
            if (_index.TryGetValue(style, out var id)) return id;
            id = _items.Count;
            if (id > Storage.Cell.MaxStyle) return 0;
            Append(style);
            Publish();
            return id;
        }
    }

    internal void SetFileStyles(IEnumerable<CellStyle> styles)
    {
        foreach (var s in styles) Append(s);
        if (_items.Count == 0) Append(CellStyle.Default);
        FileCount = _items.Count;
        Publish();
    }

    private void Append(CellStyle s)
    {
        _index.TryAdd(s, _items.Count);
        _items.Add(s);
        _formats.Add(NumberFormats.Get(CodeOf(s)));
    }

    private void Publish()
    {
        // growing by one at a time stays cheap: styles are few, edits add at most one per different format in a range
        _view = [.. _items];
        _formatView = [.. _formats];
    }

    /// <summary>Named styles were made, changed or deleted since the last saving: the file's formats have to be compared with the ones here.</summary>
    internal bool NamesChanged { get; set; }

    /// <summary>
    /// Exchanges the named styles and the formats based on them, and gives the present ones for the way back. Cells keep their numbers;
    /// formats added after <paramref name="items"/> were taken stay.
    /// </summary>
    internal (CellStyle[] Items, Seq<NamedStyle> Named) Swap(CellStyle[] items, Seq<NamedStyle> named)
    {
        lock (_lock)
        {
            var now = (_items.GetRange(0, items.Length).ToArray(), Named);
            for (var i = 0; i < items.Length; i++)
            {
                if (_items[i].Equals(items[i])) continue;
                _items[i] = items[i];
                _formats[i] = NumberFormats.Get(CodeOf(items[i]));
            }
            _index.Clear();
            for (var i = 0; i < _items.Count; i++) _index.TryAdd(_items[i], i);
            Named = named;
            NamesChanged = true;
            Publish();
            return now;
        }
    }

    internal CellStyle[] Items => _view;

    /// <summary>The named styles; a cell format's <see cref="CellStyle.Named"/> points here. 0 is "Normal".</summary>
    public Seq<NamedStyle> Named { get; internal set; }

    /// <summary>The formats of rules and table styles, in the file's order.</summary>
    public Seq<DiffStyle> Diffs { get; internal set; }
    internal int FileDiffs { get; set; }

    /// <summary>Table styles the file defines itself.</summary>
    public Seq<TableStyle> TableStyles { get; internal set; }

    public string DefaultTableStyle { get; internal set; } = "TableStyleMedium2";

    /// <summary>The format of an unformatted cell: the font of the "Normal" style.</summary>
    public CellFont NormalFont => Named.Count > 0 ? Named[0].Style.Font : _view[0].Font;

    /// <summary>The style of a pivot table by name: the file's own or a built-in one.</summary>
    public TableStyle? PivotStyle(string? name)
    {
        if (name is null) return null;
        foreach (var s in TableStyles)
            if (string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)) return s;
        return BuiltInPivotStyles.Get(name);
    }

    /// <summary>A table style by name: the file's own or a built-in one.</summary>
    public TableStyle? TableStyle(string? name)
    {
        if (name is null) return null;
        foreach (var s in TableStyles)
            if (string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)) return s;
        return BuiltInTableStyles.Get(name);
    }
}

/// <summary>The parts of a table or pivot table a style can format.</summary>
public enum TableElement : byte
{
    Whole, ColumnStripe1, ColumnStripe2, RowStripe1, RowStripe2, LastColumn, FirstColumn, Header, Totals, FirstHeaderCell, LastHeaderCell, FirstTotalCell, LastTotalCell,
    // only pivot tables; the first, second and third level of grouping follow each other
    SubtotalColumn1, SubtotalColumn2, SubtotalColumn3, BlankRow, SubtotalRow1, SubtotalRow2, SubtotalRow3, ColumnSubheading1, ColumnSubheading2, ColumnSubheading3, RowSubheading1, RowSubheading2, RowSubheading3,
    PageLabel, PageValue,
}

/// <summary>One part of a table style; <see cref="Size"/> = rows or columns a stripe takes.</summary>
public sealed record TableStylePart(TableElement Part, DiffStyle Style, int Size = 1);

/// <summary>How tables look: a format for every part.</summary>
public sealed record TableStyle(string Name, Seq<TableStylePart> Parts)
{
    /// <summary>A style of the file may be meant for only one of the two.</summary>
    public bool ForTables { get; init; } = true;
    public bool ForPivots { get; init; } = true;

    public TableStylePart? this[TableElement p]
    {
        get
        {
            foreach (var x in Parts)
                if (x.Part == p) return x;
            return null;
        }
    }
}
