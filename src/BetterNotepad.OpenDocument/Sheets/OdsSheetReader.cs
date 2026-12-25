using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>
/// One table of a spreadsheet on its way to a sheet of the new workbook. Columns and rows are walked once, without a tree; everything that hangs on
/// cells (validations, conditions, comments, shapes) is collected on the way.
/// </summary>
internal sealed partial class OdsSheetReader
{
    private const int Rows = OdsReference.Rows, Columns = OdsReference.Columns;

    private enum CellKind : byte { Blank, Number, Text, Bool, Error, FormulaText }

    private struct Cell
    {
        public int Column, Count, Style;
        public CellKind Kind;
        /// <summary>A number as it stands in the file (its place there), or a worked out one when Length is 0.</summary>
        public int From, Length;
        public double Number;
        public int Text;
        public string? Formula;
        public int MatrixRows, MatrixColumns;
    }

    private readonly OdsReader _book;
    private readonly byte[] _data;
    private readonly XElem _table;
    private readonly OdsStyleReader _styles;
    private readonly OdfStyles _odf;
    private readonly Utf8Xml _cells = new(inPieces: true);
    private readonly List<OdsColumn> _columns = [];
    private readonly List<Cell> _row = [];
    private readonly OdsText _text = new();
    private readonly List<(int Row1, int Column1, int Row2, int Column2)> _merges = [];
    private readonly List<(int Row, int Column, string Address)> _links = [];
    private readonly List<int> _rowBreaks = [], _columnBreaks = [];
    private readonly OdsAreas _validated = new(), _mapped = new();
    private readonly List<(int Row, int Column, OdfXml Note)> _notes = [];
    private readonly Dictionary<int, (int Row, int Column)> _shapes = [];

    /// <summary>Styles of rows and columns already looked up.</summary>
    private readonly Dictionary<string, (double? Size, bool Fixed, bool Break)> _sizes = new(StringComparer.Ordinal);
    private readonly Dictionary<string, int>.AlternateLookup<ReadOnlySpan<byte>> _styleOf;

    private double _usualHeight = 12.8;
    private bool _usualFixed, _usualHidden;
    private int[] _columnStyles = [];
    private int _at, _lastRow = -1, _lastColumn = -1, _firstTitleRow = -1, _lastTitleRow = -1, _firstTitleColumn = -1, _lastTitleColumn = -1, _maxOutline, _maxColumnOutline;

    /// <param name="table">What is left of the table without its rows.</param>
    public OdsSheetReader(OdsReader book, XElem table, string name, int index)
    {
        (_book, _data, _table, Name, Index) = (book, book.Rows.Data, table, name, index);
        (_styles, _odf) = (book.CellStyles, book.Styles);
        Grid = new OdsGrid(book.Digit);
        // a row nobody described: as high as one line of the normal font
        _usualHeight = _styles.NormalFont.Size is var size && size <= 10 ? 12.8 : Math.Round(size * 2.64) / 2;
        _styleOf = new Dictionary<string, int>(OdsBytes.Comparer).GetAlternateLookup<ReadOnlySpan<byte>>();
    }

    public string Name { get; }
    public int Index { get; }
    public OdsGrid Grid { get; }

    /// <summary>Cells somebody wants to know the values of (charts, heads of tables), by area.</summary>
    public List<OdsWatched> Watched { get; } = [];

    // ───────────── walking ─────────────

    public void Walk(int from, int to)
    {
        FindTail(from, to);
        var tags = new OdsTags(_data, from, to);
        int columnDepth = 0, rowDepth = 0, column = 0;
        var closed = new Stack<bool>();
        bool collapsed = false, titleRows = false;
        var columnsDone = false;
        while (tags.Next())
        {
            var name = tags.Name;
            if (!name.StartsWith("table:table-"u8)) { if (!tags.IsEnd && !tags.IsEmpty) tags.SkipElement(); continue; }
            name = name[12..];
            if (name.SequenceEqual("row"u8))
            {
                if (tags.IsEnd) continue;
                if (!columnsDone)
                {
                    columnsDone = true;
                    EndColumns(column);
                }
                var start = _at;
                Row(ref tags, rowDepth, closed.Contains(true), collapsed);
                collapsed = false;
                if (titleRows) (_firstTitleRow, _lastTitleRow) = (_firstTitleRow < 0 ? start : _firstTitleRow, Math.Min(_at, Rows) - 1);
                if (_at >= Rows) break;
            }
            else if (name.SequenceEqual("column"u8))
            {
                if (tags.IsEnd) continue;
                column = Column(ref tags, column, columnDepth, closed.Contains(true), collapsed);
                collapsed = false;
            }
            else if (name.SequenceEqual("row-group"u8) || name.SequenceEqual("column-group"u8))
            {
                ref var depth = ref name[0] == 'r' ? ref rowDepth : ref columnDepth;
                if (!tags.IsEnd)
                {
                    var shut = false;
                    while (tags.NextAttribute(out var n, out var v))
                        if (n.SequenceEqual("table:display"u8)) shut = v.SequenceEqual("false"u8);
                    if (tags.IsEmpty) continue;
                    depth++;
                    closed.Push(shut);
                }
                else if (depth > 0)
                {
                    depth--;
                    if (closed.Pop()) collapsed = true;
                }
            }
            else if (name.SequenceEqual("header-rows"u8)) titleRows = !tags.IsEnd && !tags.IsEmpty;
            else if (name.SequenceEqual("header-columns"u8))
            {
                if (!tags.IsEnd && _firstTitleColumn < 0) _firstTitleColumn = column;
                else if (tags.IsEnd) _lastTitleColumn = column - 1;
            }
            // table-rows, table-columns: nothing but a cover
        }
        if (!columnsDone) EndColumns(column);
        foreach (var w in Watched) w.Done();
    }

    /// <summary>
    /// The rows below the last used one are written as one row repeated to the end of the sheet. What they look like is what a sheet looks like
    /// where nobody touched it: their height becomes the usual one, their cells' styles those of the columns.
    /// </summary>
    private void FindTail(int from, int to)
    {
        var region = _data.AsSpan(from, to - from);
        var last = region.LastIndexOf("<table:table-row "u8);
        if (last < 0) return;
        var tags = new OdsTags(_data, from + last, to);
        tags.Next();
        var repeat = 1;
        while (tags.NextAttribute(out var n, out var v))
        {
            if (n.SequenceEqual("table:number-rows-repeated"u8)) repeat = OdsTags.Int(v, 1);
            else if (n.SequenceEqual("table:style-name"u8) && Size("table-row", Encoding.UTF8.GetString(v)) is var s && s.Size is { } points) (_usualHeight, _usualFixed) = (points, s.Fixed);
            else if (n.SequenceEqual("table:visibility"u8)) _usualHidden = !v.SequenceEqual("visible"u8);
        }
        if (repeat < 1000)
        {
            _usualHidden = false;
            return;
        }
        if (tags.IsEmpty) return;
        var styles = new List<(int Column, int Count, string Style)>();
        var column = 0;
        while (tags.Next() && !tags.IsEnd)
        {
            var (count, style) = (1, "");
            while (tags.NextAttribute(out var n, out var v))
                if (n.SequenceEqual("table:number-columns-repeated"u8)) count = OdsTags.Int(v, 1);
                else if (n.SequenceEqual("table:style-name"u8)) style = Encoding.UTF8.GetString(v);
            if (!tags.IsEmpty) return; // no blank rows
            count = Math.Clamp(count, 1, Columns);
            if (style.Length > 0) styles.Add((column, count, style));
            column += count;
            if (column >= Columns) break;
        }
        _tail = styles;
    }

    private List<(int Column, int Count, string Style)> _tail = [];

    private (double? Size, bool Fixed, bool Break) Size(string family, string? name)
    {
        if (name is null) return default;
        if (_sizes.TryGetValue(name, out var known)) return known;
        var props = family == "table-row" ? "style:table-row-properties" : "style:table-column-properties";
        var style = _odf.Find(family, name);
        var size = OdfUnits.Points(_odf.Get(style, props, family == "table-row" ? "style:row-height" : "style:column-width"));
        // a height that must only be reached is one the program chose
        var least = size is null && family == "table-row" ? OdfUnits.Points(_odf.Get(style, props, "style:min-row-height")) : null;
        return _sizes[name] = (size ?? least, least is null && _odf.Get(style, props, "style:use-optimal-row-height") != "true", _odf.Get(style, props, "fo:break-before") == "page");
    }

    // ───────────── columns ─────────────

    private int Column(ref OdsTags tags, int column, int depth, bool hidden, bool collapsed)
    {
        string? style = null, cell = null;
        var count = 1;
        while (tags.NextAttribute(out var n, out var v))
            if (n.SequenceEqual("table:style-name"u8)) style = Encoding.UTF8.GetString(v);
            else if (n.SequenceEqual("table:number-columns-repeated"u8)) count = OdsTags.Int(v, 1);
            else if (n.SequenceEqual("table:default-cell-style-name"u8)) cell = Encoding.UTF8.GetString(v);
            else if (n.SequenceEqual("table:visibility"u8)) hidden |= !v.SequenceEqual("visible"u8);
        if (column >= Columns) return column;
        var last = Math.Min(column + Math.Max(1, count), Columns) - 1;
        var (size, _, breaks) = Size("table-column", style);
        if (breaks && column > 0) _columnBreaks.Add(column);
        depth = Math.Min(depth, 7);
        _maxColumnOutline = Math.Max(_maxColumnOutline, depth);
        _columns.Add(new OdsColumn(column, last) { Width = size, StyleName = cell, Hidden = hidden, Outline = depth, Collapsed = collapsed });
        return last + 1;
    }

    /// <summary>All columns are known: their styles with what the untouched rows say.</summary>
    private void EndColumns(int count)
    {
        if (count < Columns) _columns.Add(new OdsColumn(count, Columns - 1));
        _columnStyles = new int[Columns];
        var names = new string?[Columns];
        foreach (var c in _columns) Array.Fill(names, c.StyleName, c.First, c.Last - c.First + 1);
        foreach (var (column, n, style) in _tail) Array.Fill(names, style, column, Math.Min(n, Columns - column));
        var list = new List<OdsColumn>();
        foreach (var c in _columns)
            for (var i = c.First; i <= c.Last;)
            {
                var end = i;
                while (end < c.Last && (names[end + 1] == names[i])) end++;
                list.Add(c with { First = i, Last = end, StyleName = names[i], Style = _styles.Of(names[i]), Break = false });
                i = end + 1;
            }
        _columns.Clear();
        _columns.AddRange(list);
        foreach (var c in _columns)
        {
            Array.Fill(_columnStyles, c.Style, c.First, c.Last - c.First + 1);
            if (_columns.Count > 0 && c.Last == Columns - 1 && c is { Width: { } w, Hidden: false }) Grid.ColumnWidth = w;
        }
        foreach (var c in _columns) Grid.AddColumns(c.First, c.Last, c.Hidden ? 0 : c.Width ?? Grid.ColumnWidth);
        Grid.RowHeight = _usualHidden ? 0 : _usualHeight;
    }

    // ───────────── rows ─────────────

    private int StyleOf(ReadOnlySpan<byte> name)
    {
        if (_styleOf.TryGetValue(name, out var at)) return at;
        var own = Encoding.UTF8.GetString(name);
        return _styleOf.Dictionary[own] = _styles.Of(own);
    }

    private void Row(ref OdsTags tags, int depth, bool hidden, bool collapsed)
    {
        string? style = null, rowCells = null;
        int count = 1, rowStyle = -1;
        while (tags.NextAttribute(out var n, out var v))
            if (n.SequenceEqual("table:style-name"u8)) style = _rowStyleName is { } last && OdsBytes.Same(v, last) ? last : _rowStyleName = Encoding.UTF8.GetString(v);
            else if (n.SequenceEqual("table:number-rows-repeated"u8)) count = OdsTags.Int(v, 1);
            else if (n.SequenceEqual("table:default-cell-style-name"u8)) (rowStyle, rowCells) = (StyleOf(v), Encoding.UTF8.GetString(v));
            else if (n.SequenceEqual("table:visibility"u8)) hidden |= !v.SequenceEqual("visible"u8);
        var row = _at;
        var end = (int)Math.Min(Rows, row + (long)Math.Max(1, count));
        _at = end;
        if (row >= Rows)
        {
            if (!tags.IsEmpty) tags.SkipElement();
            return;
        }
        _row.Clear();
        var used = tags.IsEmpty ? 0 : Cells(ref tags, row, end, rowStyle, rowCells);
        var (size, isFixed, breaks) = Size("table-row", style);
        if (breaks && row > 0) _rowBreaks.Add(row);
        depth = Math.Min(depth, 7);
        _maxOutline = Math.Max(_maxOutline, depth);
        var height = size ?? _usualHeight;
        Grid.AddRows(row, end - 1, hidden ? 0 : height);

        // a style from some cell to the last column is one of the row
        var whole = -1;
        if (_row.Count > 0 && _row[^1] is { Kind: CellKind.Blank, Formula: null } tail && tail.Column + tail.Count >= Columns && tail.Count >= 64 && IsUnlikeColumns(tail)) whole = tail.Style;
        else if (rowStyle >= 0) whole = rowStyle;

        var plain = height == _usualHeight && isFixed == _usualFixed && hidden == _usualHidden && depth == 0 && !collapsed && whole < 0;
        var blank = !_row.Exists(c => c.Kind != CellKind.Blank || c.Formula is not null || IsUnlikeColumns(c));
        if (blank && plain) return;
        // rows that were only written because they differ in nothing anybody sees: the end of the sheet
        if (blank && whole < 0 && end == Rows && end - row > 1000 && depth == 0 && hidden == _usualHidden) return;
        if (used > 0) (_lastRow, _lastColumn) = (Math.Max(_lastRow, end - 1), Math.Max(_lastColumn, used - 1));
        if (end - row > 1)
        {
            long width = 1;
            foreach (var c in _row) width += c.Kind == CellKind.Blank && !IsUnlikeColumns(c) ? 0 : c.Count;
            _book.Spend((end - row - 1) * width);
        }
        for (var r = row; r < end; r++)
        {
            _cells.Raw("<row r=\""u8).Int(r + 1).Raw("\""u8);
            if (whole >= 0) _cells.Raw(" s=\""u8).Int(whole).Raw("\" customFormat=\"1\""u8);
            if (height != _usualHeight || isFixed != _usualFixed || whole >= 0)
            {
                _cells.Raw(" ht=\""u8).Number(Math.Round(Math.Min(height, 409.5), 2)).Raw("\""u8);
                if (isFixed) _cells.Raw(" customHeight=\"1\""u8);
            }
            if (hidden) _cells.Raw(" hidden=\"1\""u8);
            if (depth > 0) _cells.Raw(" outlineLevel=\""u8).Int(depth).Raw("\""u8);
            if (collapsed && r == row) _cells.Raw(" collapsed=\"1\""u8);
            if (blank && whole < 0)
            {
                _cells.Raw("/>"u8);
                continue;
            }
            _cells.Raw(">"u8);
            foreach (ref var c in System.Runtime.InteropServices.CollectionsMarshal.AsSpan(_row)) Write(ref c, r, whole);
            _cells.Raw("</row>"u8);
        }
    }

    private string? _rowStyleName;

    /// <summary>The style of a blank cell that says nothing: it looks like its column, and a run may lie on columns of different looks.</summary>
    private const int AsColumns = -2;

    private bool IsUnlikeColumns(in Cell c)
    {
        if (c.Style == AsColumns) return false;
        var end = Math.Min(c.Column + c.Count, Columns);
        // most runs are short, and the long one at the end of a row lies on equal columns
        return _columnStyles.AsSpan(c.Column, end - c.Column).IndexOfAnyExcept(c.Style) >= 0;
    }

    private void Write(ref Cell c, int row, int whole)
    {
        var end = Math.Min(c.Column + c.Count, Columns);
        for (var column = c.Column; column < end; column++)
        {
            if (c.Kind == CellKind.Blank && c.Formula is null)
            {
                if (whole < 0 && c.Style == AsColumns) return;
                int style = c.Style == AsColumns ? _columnStyles[column] : c.Style, under = whole >= 0 ? whole : _columnStyles[column];
                if (under != style) _cells.Raw("<c r=\""u8).Cell(row, column).Raw("\" s=\""u8).Int(style).Raw("\"/>"u8);
                else if (whole >= 0 && c.Style != AsColumns) return;
                continue;
            }
            _cells.Raw("<c r=\""u8).Cell(row, column).Raw("\""u8);
            if (c.Style != 0) _cells.Raw(" s=\""u8).Int(c.Style).Raw("\""u8);
            _cells.Raw(c.Kind switch { CellKind.Text => " t=\"s\">"u8, CellKind.Bool => " t=\"b\">"u8, CellKind.Error => " t=\"e\">"u8, CellKind.FormulaText => " t=\"str\">"u8, _ => ">"u8 });
            if (c.Formula is { } f)
            {
                if (c.MatrixRows > 0) _cells.Raw("<f t=\"array\" ref=\""u8).Raw(OdsReference.Area(row, column, Math.Min(row + c.MatrixRows, Rows) - 1, Math.Min(column + c.MatrixColumns, Columns) - 1)).Raw("\">"u8);
                else _cells.Raw("<f>"u8);
                _cells.Raw(XmlText.Content(f)).Raw("</f>"u8);
            }
            switch (c.Kind)
            {
                case CellKind.Number when c.Length > 0: _cells.Raw("<v>"u8).Raw(_data.AsSpan(c.From, c.Length)).Raw("</v>"u8); break;
                case CellKind.Number: _cells.Raw("<v>"u8).Number(c.Number).Raw("</v>"u8); break;
                case CellKind.Text: _cells.Raw("<v>"u8).Int(c.Text).Raw("</v>"u8); break;
                case CellKind.Bool: _cells.Raw(c.Number != 0 ? "<v>1</v>"u8 : "<v>0</v>"u8); break;
                case CellKind.Error: _cells.Raw("<v>"u8).Raw(Errors[(int)c.Number]).Raw("</v>"u8); break;
                case CellKind.FormulaText: _cells.Raw("<v>"u8).Text(_book.Strings[c.Text]).Raw("</v>"u8); break;
            }
            _cells.Raw("</c>"u8);
        }
    }

    /// <summary>Errors a cell can show; the last one stands for those only LibreOffice has.</summary>
    private static readonly string[] Errors = ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"];

    // ───────────── cells ─────────────

    /// <summary>Reads the cells of a row; gives one past the last used column.</summary>
    private int Cells(ref OdsTags tags, int row, int end, int rowStyle, string? rowStyleName)
    {
        int column = 0, used = 0;
        while (tags.Next())
        {
            if (tags.IsEnd) return used; // the row
            var covered = tags.Name.SequenceEqual("table:covered-table-cell"u8);
            if (!covered && !tags.Name.SequenceEqual("table:table-cell"u8))
            {
                if (!tags.IsEmpty) tags.SkipElement();
                continue;
            }
            var c = new Cell { Column = column, Count = 1, Style = -1 };
            ReadOnlySpan<byte> type = default, value = default, text = default, formula = default, styleName = default, validation = default;
            var (spanColumns, spanRows, hasText) = (1, 1, false);
            var own = false;
            while (tags.NextAttribute(out var n, out var v))
            {
                if (n.StartsWith("table:"u8))
                {
                    n = n[6..];
                    if (n.SequenceEqual("style-name"u8)) styleName = v;
                    else if (n.SequenceEqual("number-columns-repeated"u8)) c.Count = Math.Clamp(OdsTags.Int(v, 1), 1, Columns);
                    else if (n.SequenceEqual("formula"u8)) formula = v;
                    else if (n.SequenceEqual("number-columns-spanned"u8)) spanColumns = OdsTags.Int(v, 1);
                    else if (n.SequenceEqual("number-rows-spanned"u8)) spanRows = OdsTags.Int(v, 1);
                    else if (n.SequenceEqual("number-matrix-columns-spanned"u8)) c.MatrixColumns = Math.Clamp(OdsTags.Int(v, 1), 1, Columns);
                    else if (n.SequenceEqual("number-matrix-rows-spanned"u8)) c.MatrixRows = Math.Clamp(OdsTags.Int(v, 1), 1, Rows);
                    else if (n.SequenceEqual("content-validation-name"u8)) validation = v;
                }
                else if (n.StartsWith("office:"u8) || n.StartsWith("calcext:"u8))
                {
                    var ext = n[0] == 'c';
                    n = n[(ext ? 8 : 7)..];
                    if (n.SequenceEqual("value-type"u8))
                    {
                        // LibreOffice says "string" for an error and the truth beside it
                        if (ext && !v.SequenceEqual("error"u8)) continue;
                        if (!own) type = v;
                        own |= ext;
                    }
                    else if (n.SequenceEqual("string-value"u8))
                    {
                        text = v;
                        hasText = true;
                    }
                    else if (n.EndsWith("value"u8)) value = v;
                }
            }
            if (column >= Columns)
            {
                if (!tags.IsEmpty) tags.SkipElement();
                if (!type.IsEmpty) _book.Losses.Add(LossKind.CellsOutside);
                continue;
            }
            if (c.Count > Columns - column) c.Count = Columns - column;
            c.Style = !styleName.IsEmpty ? StyleOf(styleName) : rowStyle >= 0 ? rowStyle : tags.IsEmpty && formula.IsEmpty && type.IsEmpty ? AsColumns : _columnStyles[column];
            if (!formula.IsEmpty)
            {
                c.Formula = _book.Formulas.Read(OdsTags.Decode(formula));
                if (c.Formula is null) _book.Losses.Add(LossKind.Formulas);
            }
            if (c.MatrixRows > 0 != c.MatrixColumns > 0) (c.MatrixRows, c.MatrixColumns) = (Math.Max(1, c.MatrixRows), Math.Max(1, c.MatrixColumns));

            var kind = Type(type);
            var isText = kind is ValueType.Text or ValueType.Error || (type.IsEmpty && !tags.IsEmpty);
            _text.Clear();
            var plain = default(ReadOnlySpan<byte>); // the only paragraph, when it is that simple
            var simple = false;
            if (!tags.IsEmpty)
                while (tags.Next() && !tags.IsEnd)
                {
                    if (tags.Name.SequenceEqual("text:p"u8) || tags.Name.SequenceEqual("text:h"u8))
                    {
                        if (!isText && !HasLink(tags))
                        {
                            if (!tags.IsEmpty) tags.SkipElement();
                            continue;
                        }
                        if (_text.Paragraphs == 0 && !simple && !tags.IsEmpty)
                        {
                            // nearly every cell: one paragraph with nothing but letters
                            var ahead = tags;
                            ahead.Next();
                            if (ahead.IsEnd && IsClean(_data.AsSpan(ahead.TextStart, ahead.Start - ahead.TextStart)))
                            {
                                plain = _data.AsSpan(ahead.TextStart, ahead.Start - ahead.TextStart);
                                simple = true;
                                tags = ahead;
                                continue;
                            }
                        }
                        if (simple)
                        {
                            _text.AddPlain(plain);
                            simple = false;
                        }
                        _text.Add(ref tags, _data);
                    }
                    else if (tags.Name.SequenceEqual("office:annotation"u8))
                    {
                        var start = tags.Start;
                        _notes.Add((row, column, _book.Fragment(start, tags.SkipElement())));
                    }
                    else
                    {
                        if (tags.Name.StartsWith("draw:"u8) || tags.Name.StartsWith("dr3d:"u8)) ShapesFrom(ref tags, row, column);
                        else if (!tags.IsEmpty) tags.SkipElement();
                    }
                }
            Value(ref c, kind, value, text, hasText, plain, simple, formula.IsEmpty);
            if (_text.Link is { } link && row < end) _links.Add((row, column, link));

            if ((spanColumns > 1 || spanRows > 1) && !covered)
                _merges.Add((row, column, (int)Math.Min(Rows, row + (long)Math.Max(1, spanRows)) - 1, (int)Math.Min(Columns, column + (long)Math.Max(1, spanColumns)) - 1));
            if (!validation.IsEmpty) _validated.Add(OdsTags.Decode(validation), row, column, end - 1, column + c.Count - 1);
            if (_book.HasMaps && (styleName.IsEmpty ? rowStyleName ?? NameOfColumn(column) : Encoding.UTF8.GetString(styleName)) is { } mapped && _book.IsMapped(mapped)) _mapped.Add(mapped, row, column, end - 1, column + c.Count - 1);
            if (c.Kind != CellKind.Blank || c.Formula is not null)
            {
                used = column + c.Count;
                foreach (var w in Watched)
                    if (row <= w.Row2 && end > w.Row1 && column <= w.Column2 && column + c.Count > w.Column1) w.Put(row, end - 1, column, column + c.Count - 1, ValueOf(c));
            }
            // blank cells in a row share one entry
            if (c.Kind == CellKind.Blank && c.Formula is null && _row.Count > 0 && _row[^1] is { Kind: CellKind.Blank, Formula: null } before && before.Style == c.Style && before.Column + before.Count == column)
                _row[^1] = before with { Count = before.Count + c.Count };
            else _row.Add(c);
            column += c.Count;
        }
        throw new InvalidDataException("The document is damaged: a row is not closed.");
    }

    private string? NameOfColumn(int column) => _columns.Find(c => c.First <= column && c.Last >= column)?.StyleName;

    private object? ValueOf(in Cell c) => c.Kind switch
    {
        CellKind.Number => c.Length > 0 && System.Buffers.Text.Utf8Parser.TryParse(_data.AsSpan(c.From, c.Length), out double d, out _) ? d : c.Number,
        CellKind.Bool => c.Number,
        CellKind.Text or CellKind.FormulaText => _book.Strings[c.Text],
        _ => null,
    };

    /// <summary>A number with a link in it: only then its text is of interest.</summary>
    private bool HasLink(in OdsTags tags)
    {
        if (tags.IsEmpty) return false;
        var ahead = tags;
        return ahead.Next() && !ahead.IsEnd && ahead.Name.SequenceEqual("text:a"u8);
    }

    private static bool IsClean(ReadOnlySpan<byte> s) => s.IndexOfAny((byte)'&', (byte)'\n', (byte)'\t') < 0 && s.IndexOf((byte)'\r') < 0 && s.IndexOf("  "u8) < 0 && (s.IsEmpty || s[0] != ' ');

    private void ShapesFrom(ref OdsTags tags, int row, int column)
    {
        if (_book.Rows.ShapeAt.TryGetValue(tags.Start, out var number)) _shapes[number] = (row, column);
        if (!tags.IsEmpty) tags.SkipElement();
    }

    private enum ValueType : byte { None, Number, Percentage, Currency, Date, Time, Bool, Text, Error }

    private static ValueType Type(ReadOnlySpan<byte> s) => s.IsEmpty ? ValueType.None : s.SequenceEqual("float"u8) ? ValueType.Number : s.SequenceEqual("string"u8) ? ValueType.Text : s.SequenceEqual("percentage"u8) ? ValueType.Percentage
        : s.SequenceEqual("currency"u8) ? ValueType.Currency : s.SequenceEqual("date"u8) ? ValueType.Date : s.SequenceEqual("time"u8) ? ValueType.Time : s.SequenceEqual("boolean"u8) ? ValueType.Bool : s.SequenceEqual("error"u8) ? ValueType.Error : ValueType.None;

    private void Value(ref Cell c, ValueType kind, ReadOnlySpan<byte> value, ReadOnlySpan<byte> text, bool hasText, ReadOnlySpan<byte> plain, bool simple, bool isEntered)
    {
        switch (kind)
        {
            case ValueType.Number or ValueType.Percentage or ValueType.Currency:
                if (IsNumber(value)) (c.Kind, c.From, c.Length) = (CellKind.Number, Place(value), value.Length);
                else if (value.IsEmpty) c.Kind = CellKind.Blank;
                else (c.Kind, c.Number) = (CellKind.Error, 5);
                if (kind != ValueType.Number) c.Style = _styles.WithFormat(c.Style, kind == ValueType.Percentage ? 10 : 4);
                return;
            case ValueType.Bool:
                (c.Kind, c.Number) = (CellKind.Bool, value.SequenceEqual("true"u8) ? 1 : 0);
                return;
            case ValueType.Time when OdfUnits.Duration(Encoding.UTF8.GetString(value)) is { } time:
                (c.Kind, c.Number) = (CellKind.Number, Math.Round(time.TotalDays - _book.TimeOffset, 14));
                c.Style = _styles.WithFormat(c.Style, time.TotalDays >= 1 ? 46 : 21);
                return;
            case ValueType.Date when _book.Serial(Encoding.UTF8.GetString(value)) is { } serial:
                (c.Kind, c.Number) = (CellKind.Number, serial);
                c.Style = _styles.WithFormat(c.Style, serial == Math.Floor(serial) ? 14 : 22);
                return;
            case ValueType.Error or ValueType.None or ValueType.Text or ValueType.Date or ValueType.Time:
                break;
        }
        if (kind == ValueType.None && !simple && _text.Paragraphs == 0 && !hasText) return;
        // the text: letters of the paragraphs, or what the attribute says when there are none
        string? own = null;
        int index;
        if (simple)
        {
            Span<char> buffer = plain.Length <= 512 ? stackalloc char[plain.Length] : new char[plain.Length];
            var letters = buffer[..Encoding.UTF8.GetChars(plain, buffer)];
            if (kind == ValueType.Error) own = letters.ToString();
            index = kind == ValueType.Error ? 0 : _book.Strings.Add(letters);
        }
        else if (_text.Paragraphs > 0)
        {
            own = _text.Text;
            var cell = c.Style;
            index = kind == ValueType.Error ? 0 : _text.IsRich && isEntered ? _book.Strings.AddRich(own, _text.ToRuns(s => _styles.RunFont(s, cell))) : _book.Strings.Add(own);
        }
        else
        {
            own = hasText ? OdsTags.Decode(text) : value.IsEmpty ? "" : OdsTags.Decode(value);
            index = kind == ValueType.Error ? 0 : _book.Strings.Add(own);
        }
        if (kind == ValueType.Error)
        {
            (c.Kind, c.Number) = (CellKind.Error, ErrorOf(hasText && !text.IsEmpty ? OdsTags.Decode(text) : own ?? "", own ?? ""));
            return;
        }
        (c.Kind, c.Text) = (c.Formula is null ? CellKind.Text : CellKind.FormulaText, index);
    }

    /// <summary>Which error a cell shows: "#DIV/0!", the same in Polish, or a number of LibreOffice ("Err:502").</summary>
    private static int ErrorOf(string text, string shown)
    {
        foreach (var s in new[] { text, shown })
        {
            var at = Array.IndexOf(Errors, s);
            if (at >= 0) return at;
            switch (s)
            {
                case "#DZIEL/0!": return 1;
                case "#ARG!": return 2;
                case "#ADR!": return 3;
                case "#NAZWA?": return 4;
                case "#LICZBA!": return 5;
                case "#N/D" or "#N/D!": return 6;
            }
            if (s.LastIndexOf(':') is >= 0 and var colon && int.TryParse(s.AsSpan(colon + 1), NumberStyles.None, CultureInfo.InvariantCulture, out var number))
                return number switch { 503 or 523 => 5, 521 => 0, 524 => 3, 525 or 501 or 509 or 510 => 4, 532 => 1, 32767 => 6, _ => 2 };
        }
        return 2;
    }

    private int Place(ReadOnlySpan<byte> inside) => (int)System.Runtime.CompilerServices.Unsafe.ByteOffset(ref _data[0], ref System.Runtime.InteropServices.MemoryMarshal.GetReference(inside));

    private static bool IsNumber(ReadOnlySpan<byte> s) => !s.IsEmpty && s.Length < 40 && s.IndexOfAnyExcept("0123456789.-+eE"u8) < 0 && System.Buffers.Text.Utf8Parser.TryParse(s, out double d, out var used) && used == s.Length && double.IsFinite(d);
}

/// <summary>An area of a sheet whose values are kept while the sheet is read.</summary>
internal sealed class OdsWatched(int row1, int column1, int row2, int column2)
{
    private const int Most = 1 << 20;

    private readonly Dictionary<(int Row, int Column), object?> _values = [];

    public int Row1 { get; } = row1;
    public int Column1 { get; } = column1;
    public int Row2 { get; } = row2;
    public int Column2 { get; } = column2;

    public bool IsDone { get; private set; }

    public void Done() => IsDone = true;

    public void Put(int row1, int row2, int column1, int column2, object? value)
    {
        for (var r = Math.Max(row1, Row1); r <= Math.Min(row2, Row2) && _values.Count < Most; r++)
            for (var c = Math.Max(column1, Column1); c <= Math.Min(column2, Column2); c++)
                _values[(r, c)] = value;
    }

    public object? this[int row, int column] => _values.GetValueOrDefault((row, column));
}

/// <summary>Strings found by their UTF-8 bytes.</summary>
internal static class OdsBytes
{
    public static readonly IEqualityComparer<string> Comparer = new Compare();

    public static bool Same(ReadOnlySpan<byte> bytes, string text)
    {
        if (bytes.Length < text.Length) return false;
        if (bytes.Length > text.Length) return bytes.Length <= text.Length * 3 && Encoding.UTF8.GetString(bytes) == text;
        for (var i = 0; i < bytes.Length; i++)
            if (bytes[i] != text[i] || bytes[i] > 127) return false;
        return true;
    }

    private sealed class Compare : IEqualityComparer<string>, IAlternateEqualityComparer<ReadOnlySpan<byte>, string>
    {
        public string Create(ReadOnlySpan<byte> alternate) => Encoding.UTF8.GetString(alternate);

        public bool Equals(ReadOnlySpan<byte> alternate, string other) => Same(alternate, other);

        public bool Equals(string? x, string? y) => x == y;

        public int GetHashCode(ReadOnlySpan<byte> alternate)
        {
            var hash = new HashCode();
            hash.AddBytes(alternate);
            return hash.ToHashCode();
        }

        public int GetHashCode(string s) => GetHashCode(Encoding.UTF8.GetBytes(s).AsSpan());
    }
}
