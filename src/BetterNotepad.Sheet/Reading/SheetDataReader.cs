using System.Runtime.CompilerServices;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet.Reading;

/// <summary>
/// Reads the XML of a sheet as a stream of UTF-8 bytes: the cells go straight into chunks of the <see cref="CellStore"/>, a chunk is
/// visible to others as soon as it is full. What stands before and after the cells is given back as text (small) for the normal
/// XML reader. An element that does not fit into the buffer is read again after more bytes came, so nothing is parsed twice.
/// </summary>
internal sealed class SheetDataReader(Worksheet sheet, Func<Memory<byte>, int> read, CancellationToken cancel)
{
    private const int Pad = 64;

    private readonly CellStore _store = sheet.Store;
    private readonly ExtraTable _extras = sheet.Extras;
    private byte[] _buf = new byte[(1 << 18) + Pad];
    private int _p, _end;
    private bool _eof;
    private int _prefix; // length of "x:" when the sheet's elements have a prefix

    // the chunk being filled
    private readonly RowData[] _rows = new RowData[Chunk.MaxRows];
    private Cell[] _cells = new Cell[4096];
    private int _start = -1, _rowCount, _used;
    private int _row = -1, _column;
    private bool _unsorted;
    private readonly Dictionary<int, FormulaTemplate> _shared = [];
    private readonly List<CellRange> _arrays = [];
    private readonly string?[] _recent = new string?[256];

    /// <summary>Called after every chunk with the number of rows that can be read.</summary>
    public Action<int>? RowsReady { get; init; }

    /// <summary>Called with everything before the cells as a complete document, before the first cell is read.</summary>
    public Action<string>? HeadReady { get; init; }

    /// <summary>Reads everything; gives the sheet's XML with an empty sheetData.</summary>
    public string Run()
    {
        var head = ReadHead(out var empty);
        if (head is null) return Encoding.UTF8.GetString(_buf, 0, _end); // no cells (a chart sheet)
        HeadReady?.Invoke(head + "</" + RootName(head) + ">");
        if (!empty) ReadRows();
        Flush();
        sheet.Arrays = Seq<CellRange>.Of(_arrays.Where(static a => !a.IsSingle));
        sheet.HadArrays = _arrays.Count > 0;
        return head + ReadTail();
    }

    private static string RootName(string head)
    {
        var i = 0;
        while (true)
        {
            i = head.IndexOf('<', i) + 1;
            if (head[i] == '?') continue;
            if (head[i] != '!') break;
            i = head.IndexOf("-->", i, StringComparison.Ordinal);
        }
        var e = i;
        while (head[e] is not (' ' or '>' or '/' or '\r' or '\n' or '\t')) e++;
        return head[i..e];
    }

    // ───────────── buffer ─────────────

    /// <summary>Keeps the bytes from <paramref name="from"/> on, moves them to the front and reads more behind them.</summary>
    private bool More(int from)
    {
        cancel.ThrowIfCancellationRequested();
        if (_eof) return false;
        var keep = _end - from;
        if (from > 0) Buffer.BlockCopy(_buf, from, _buf, 0, keep);
        else if (keep > _buf.Length - Pad - 4096) Array.Resize(ref _buf, _buf.Length * 2);
        _p = 0;
        _end = keep;
        while (_end < _buf.Length - Pad)
        {
            var n = read(_buf.AsMemory(_end, _buf.Length - Pad - _end));
            if (n <= 0)
            {
                _eof = true;
                break;
            }
            _end += n;
        }
        _buf.AsSpan(_end, Pad).Clear(); // zeros behind the end stop every loop
        return _end > keep;
    }

    private string? ReadHead(out bool empty)
    {
        empty = false;
        More(0);
        while (true)
        {
            var s = _buf.AsSpan(0, _end);
            var from = 0;
            while (s[from..].IndexOf("sheetData"u8) is >= 0 and var at)
            {
                at += from;
                from = at + 9;
                var lt = at - 1;
                while (lt > 0 && s[lt] != '<' && at - lt < 32 && s[lt] is not ((byte)' ' or (byte)'>')) lt--;
                if (lt < 0 || s[lt] != '<' || from >= s.Length || s[from] is not ((byte)'>' or (byte)'/' or (byte)' ')) continue;
                var close = s[from..].IndexOf((byte)'>');
                if (close < 0) break;
                close += from;
                empty = s[close - 1] == '/';
                _prefix = at - lt - 1;
                _p = close + 1;
                var head = Encoding.UTF8.GetString(s[..lt]);
                return (head.Length > 0 && head[0] == '\uFEFF' ? head[1..] : head) + "<" + Encoding.UTF8.GetString(s.Slice(lt + 1, _prefix)) + "sheetData/>";
            }
            if (!More(0)) return null;
        }
    }

    private string ReadTail()
    {
        while (More(_p) || !_eof) { }
        return Encoding.UTF8.GetString(_buf, _p, _end - _p);
    }

    // ───────────── rows ─────────────

    [MethodImpl(MethodImplOptions.AggressiveOptimization)] // one long run: no time to warm up
    private void ReadRows()
    {
        while (true)
        {
            // to the next tag
            while (_buf[_p] is (byte)' ' or (byte)'\r' or (byte)'\n' or (byte)'\t') _p++;
            if (_p >= _end - 1 - _prefix)
            {
                if (!More(_p)) throw Bad();
                continue;
            }
            if (_buf[_p] != '<') throw Bad();
            var start = _p;
            if (_buf[_p + 1] == '/')
            {
                // </sheetData>
                var close = _buf.AsSpan(_p, _end - _p).IndexOf((byte)'>');
                if (close < 0)
                {
                    if (!More(start)) throw Bad();
                    continue;
                }
                _p += close + 1;
                return;
            }
            if (_buf[_p + 1] == '!' || _buf[_p + 1] == '?')
            {
                var close = _buf.AsSpan(_p, _end - _p).IndexOf(_buf[_p + 1] == '!' ? "-->"u8 : "?>"u8);
                if (close < 0)
                {
                    if (!More(start)) throw Bad();
                    continue;
                }
                _p += close + 2 + (_buf[_p + 1] == '!' ? 1 : 0);
                continue;
            }
            RowData row = default;
            int number;
            int p;
            while ((p = RowTag(_p, ref row, out number)) < 0)
                if (!More(_p)) throw Bad();
            var empty = _buf[p - 2] == '/';
            _p = p;
            BeginRow(number > 0 ? number - 1 : _row + 1, row);
            if (empty) continue;
            while (true)
            {
                while (_buf[_p] is (byte)' ' or (byte)'\r' or (byte)'\n' or (byte)'\t') _p++;
                if (_p >= _end - 1 - _prefix)
                {
                    if (!More(_p)) throw Bad();
                    continue;
                }
                if (_buf[_p + 1] == '/')
                {
                    var q = _p + 2;
                    while (_buf[q] is not ((byte)'>' or 0)) q++;
                    if (_buf[q] == 0)
                    {
                        if (!More(_p)) throw Bad();
                        continue;
                    }
                    _p = q + 1;
                    break;
                }
                if (_buf[_p + 1 + _prefix] != 'c' || _buf[_p + 2 + _prefix] is not ((byte)' ' or (byte)'>' or (byte)'/' or (byte)'\r' or (byte)'\n' or (byte)'\t'))
                {
                    if (SkipElement()) continue; // extLst of a row
                    if (!More(_p)) throw Bad();
                    continue;
                }
                p = ReadCell(_p);
                if (p < 0)
                {
                    if (!More(_p)) throw Bad();
                    continue;
                }
                _p = p;
            }
            if (_unsorted) SortRow();
        }
    }

    private InvalidDataException Bad() => new($"The sheet {sheet.Name} is damaged (behind row {_row + 1}).");

    [MethodImpl(MethodImplOptions.AggressiveOptimization)] // one long run: no time to warm up
    private int RowTag(int p, ref RowData row, out int number)
    {
        var s = _buf;
        number = 0;
        row = default;
        row.Flags = RowFlags.Exists;
        p += 4 + _prefix; // <row
        int style = 0;
        var custom = false;
        while (true)
        {
            while (s[p] is (byte)' ' or (byte)'\r' or (byte)'\n' or (byte)'\t') p++;
            if (s[p] == '>') break;
            if (s[p] == '/')
            {
                if (s[p + 1] == 0) return -1;
                p++;
                break;
            }
            if (s[p] == 0) return -1;
            var n = p;
            while (s[p] is not ((byte)'=' or 0)) p++;
            if (s[p] == 0 || s[p + 1] == 0) return -1;
            var name = s.AsSpan(n, p - n);
            var quote = s[p + 1];
            var v = p += 2;
            while (s[p] != quote && s[p] != 0) p++;
            if (s[p] == 0) return -1;
            var value = s.AsSpan(v, p - v);
            p++;
            switch (name.Length)
            {
                case 1 when name[0] == 'r': number = Utf8Numbers.Int(value); break;
                case 1 when name[0] == 's': style = Utf8Numbers.Int(value) + 1; break;
                case 2 when name.SequenceEqual("ht"u8): row.Height = Utf8Numbers.TryParse(value, out var h) ? (float)h : 0; break;
                case 6 when name.SequenceEqual("hidden"u8): if (Utf8Numbers.Bool(value)) row.Flags |= RowFlags.Hidden; break;
                case 12 when name.SequenceEqual("customFormat"u8): custom = Utf8Numbers.Bool(value); break;
                case 12 when name.SequenceEqual("customHeight"u8): if (Utf8Numbers.Bool(value)) row.Flags |= RowFlags.CustomHeight; break;
                case 12 when name.SequenceEqual("outlineLevel"u8): row.Outline = (byte)Math.Clamp(Utf8Numbers.Int(value), 0, 7); break;
                case 9 when name.SequenceEqual("collapsed"u8): if (Utf8Numbers.Bool(value)) row.Flags |= RowFlags.Collapsed; break;
            }
        }
        if (custom) row.StyleId = style;
        return p + 1;
    }

    private void BeginRow(int row, RowData data)
    {
        if (row <= _row || row >= CellRef.MaxRows) throw Bad();
        if (_start >= 0 && (row - _start >= Chunk.MaxRows || row - (_start + _rowCount) > 32)) Flush();
        if (_start < 0)
        {
            _start = row;
            _rowCount = 0;
            _used = 0;
        }
        while (_start + _rowCount < row) _rows[_rowCount++] = default;
        data.Offset = _used;
        data.Source = row + 1;
        _rows[_rowCount++] = data;
        _row = row;
        _column = -1;
    }

    private void Flush()
    {
        if (_start < 0) return;
        _store.Append(new Chunk { Start = _start, RowCount = _rowCount, Rows = _rows.AsSpan(0, _rowCount).ToArray(), Cells = _cells.AsSpan(0, _used).ToArray(), Used = _used });
        _start = -1;
        RowsReady?.Invoke(_row + 1);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private void Add(in Cell c)
    {
        if (_used == _cells.Length) Array.Resize(ref _cells, _cells.Length * 2);
        _cells[_used++] = c;
        ref var r = ref _rows[_rowCount - 1];
        r.Count++;
        r.Capacity++;
    }

    /// <summary>Cells in a wrong order (never by Excel): the last one of a column counts.</summary>
    private void SortRow()
    {
        _unsorted = false;
        ref var r = ref _rows[_rowCount - 1];
        var sorted = new SortedDictionary<int, Cell>();
        foreach (var c in _cells.AsSpan(r.Offset, r.Count)) sorted[c.Column] = c;
        _used = r.Offset;
        r.Count = r.Capacity = 0;
        foreach (var c in sorted.Values) Add(c);
    }

    /// <summary>Behind an unknown element; false when its end is not in the buffer.</summary>
    private bool SkipElement()
    {
        var s = _buf.AsSpan(0, _end);
        var p = SkipElement(s, _p);
        if (p < 0) return false;
        _p = p;
        return true;
    }

    private static int SkipElement(ReadOnlySpan<byte> s, int p)
    {
        var depth = 0;
        while (true)
        {
            var lt = s[p..].IndexOf((byte)'<');
            if (lt < 0) return -1;
            p += lt;
            var gt = s[p..].IndexOf((byte)'>');
            if (gt < 0) return -1;
            if (s[p + 1] == '/') depth--;
            else if (s[p + gt - 1] != '/' && s[p + 1] is not ((byte)'!' or (byte)'?')) depth++;
            p += gt + 1;
            if (depth <= 0) return p;
        }
    }

    // ───────────── cells ─────────────

    private enum ValueType : byte { Number, Shared, Text, Bool, Error, Inline, Date }

    /// <summary>Reads &lt;c …&gt;…&lt;/c&gt; at p; gives the place behind it, -1 when its end is not in the buffer yet (nothing was stored then).</summary>
    [MethodImpl(MethodImplOptions.AggressiveOptimization)] // one long run: no time to warm up
    private int ReadCell(int p)
    {
        var s = _buf;
        p += 2 + _prefix;
        int column = _column + 1, style = 0, meta = 0, rich = 0;
        var type = ValueType.Number;
        string? attributes = null;
        while (true)
        {
            while (s[p] is (byte)' ' or (byte)'\r' or (byte)'\n' or (byte)'\t') p++;
            var c = s[p];
            if (c == '>') break;
            if (c == '/')
            {
                if (s[p + 1] == 0) return -1;
                // no value: only a format
                Place(column, new Cell(column, style, CellKind.Blank, 0));
                return p + 2;
            }
            if (c == 0) return -1;
            var n = p;
            while (s[p] is not ((byte)'=' or 0)) p++;
            if (s[p] == 0 || s[p + 1] == 0) return -1;
            var length = p - n;
            var quote = s[p + 1];
            var v = p += 2;
            while (s[p] != quote && s[p] != 0) p++;
            if (s[p] == 0) return -1;
            if (length == 1)
            {
                switch (s[n])
                {
                    case (byte)'r':
                        var col = 0;
                        for (var k = v; k < p && s[k] > '9'; k++) col = col * 26 + (s[k] & 0x1F);
                        column = col - 1;
                        break;
                    case (byte)'s':
                        for (var k = v; k < p; k++) style = style * 10 + s[k] - '0';
                        if ((uint)style > Cell.MaxStyle) style = 0;
                        break;
                    case (byte)'t':
                        type = s[v] switch
                        {
                            (byte)'s' => p - v == 1 ? ValueType.Shared : ValueType.Text,
                            (byte)'b' => ValueType.Bool, (byte)'e' => ValueType.Error, (byte)'i' => ValueType.Inline, (byte)'d' => ValueType.Date, _ => ValueType.Number,
                        };
                        break;
                }
            }
            else if (length == 2 && s[n] == 'c' && s[n + 1] == 'm') meta = Utf8Numbers.Int(s.AsSpan(v, p - v));
            else
            {
                if (length == 2 && s[n] == 'v' && s[n + 1] == 'm') rich = Utf8Numbers.Int(s.AsSpan(v, p - v));
                attributes += " " + Encoding.UTF8.GetString(s, n, p + 1 - n);
            }
            p++;
        }
        p++;
        if ((uint)column >= CellRef.MaxColumns) throw Bad();

        var cell = new Cell(column, style, CellKind.Blank, 0);
        CellExtra extra = default;
        var hasValue = false;
        while (true)
        {
            while (s[p] is (byte)' ' or (byte)'\r' or (byte)'\n' or (byte)'\t') p++;
            if (s[p] == 0) return -1;
            if (s[p] != '<') throw Bad();
            if (s[p + 1] == '/')
            {
                while (s[p] is not ((byte)'>' or 0)) p++;
                if (s[p] == 0) return -1;
                p++;
                break;
            }
            var tag = p + 1 + _prefix;
            if (p + _prefix + 8 >= _end && !_eof) return -1;
            if (s[tag] == 'v' && s[tag + 1] is (byte)'>' or (byte)' ' or (byte)'/')
            {
                hasValue = true;
                p = tag + 1;
                while (s[p] is not ((byte)'>' or 0)) p++;
                if (s[p] == 0) return -1;
                if (s[p - 1] == '/')
                {
                    p++;
                    continue;
                }
                var from = ++p;
                while (s[p] is not ((byte)'<' or 0)) p++;
                if (s[p] == 0) return -1;
                Value(ref cell, ref extra, type, s.AsSpan(from, p - from));
                while (s[p] is not ((byte)'>' or 0)) p++; // </v>
                if (s[p] == 0) return -1;
                p++;
            }
            else if (s[tag] == 'f' && s[tag + 1] is (byte)'>' or (byte)' ' or (byte)'/')
            {
                p = Formula(tag + 1, column, meta, ref extra);
                if (p < 0) return -1;
            }
            else if (s[tag] == 'i' && s[tag + 1] == 's')
            {
                var end = SkipElement(s.AsSpan(0, _end), p);
                if (end < 0) return -1;
                Inline(ref cell, s.AsSpan(p, end - p));
                p = end;
            }
            else
            {
                var end = SkipElement(s.AsSpan(0, _end), p);
                if (end < 0) return -1;
                p = end;
            }
        }
        if (rich > 0 && cell.Kind == CellKind.Error && sheet.Workbook.RichErrors.TryGetValue(rich, out var error)) cell.Number = (double)error;
        if (attributes is not null && extra.Info is null && extra.Formula is null) extra.Info = new CellAttributes(attributes);
        if (extra.Formula is not null || extra.Info is not null)
        {
            if (extra.Info is FormulaTemplate shared && shared.Row == _row && shared.Column == column) _shared[shared.FileIndex] = shared;
            if (extra.Info is ArrayFormula a) _arrays.Add(a.At(_row, column));
            cell.Extra = _extras.Add(extra);
            if (cell.Kind == CellKind.Blank && !hasValue && extra.HasFormula) sheet.Workbook.MissingResults = true;
        }
        else if (extra.Text is not null) cell.Number = sheet.Workbook.Strings.Add(extra.Text);
        Place(column, cell);
        return p;
    }

    private void Place(int column, in Cell cell)
    {
        if (column <= _column) _unsorted = true;
        _column = column;
        Add(cell);
    }

    [MethodImpl(MethodImplOptions.AggressiveOptimization)] // one long run: no time to warm up
    private void Value(ref Cell cell, ref CellExtra extra, ValueType type, ReadOnlySpan<byte> v)
    {
        switch (type)
        {
            case ValueType.Number:
                if (v.Length == 0) return;
                if (!Utf8Numbers.TryParse(v, out var d)) return;
                cell.Number = d;
                cell.Kind = CellKind.Number;
                break;
            case ValueType.Shared:
                cell.Number = Math.Max(0, Utf8Numbers.Int(v));
                cell.Kind = CellKind.Text;
                break;
            case ValueType.Text or ValueType.Inline:
                extra.Text = Recent(v);
                cell.Kind = CellKind.Text;
                break;
            case ValueType.Bool:
                cell.Number = Utf8Numbers.Bool(v) ? 1 : 0;
                cell.Kind = CellKind.Bool;
                break;
            case ValueType.Error:
                cell.Number = (double)(CellValue.ParseError(Encoding.UTF8.GetString(v)) ?? CellError.Value);
                cell.Kind = CellKind.Error;
                break;
            case ValueType.Date:
                if (DateTime.TryParse(Encoding.UTF8.GetString(v), System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.AdjustToUniversal, out var t))
                {
                    cell.Number = SheetDates.ToSerial(t, sheet.Workbook.Date1904);
                    cell.Kind = CellKind.Number;
                }
                break;
        }
    }

    /// <summary>Formula results repeat a lot ("yes", "no"): recent ones are shared.</summary>
    private string Recent(ReadOnlySpan<byte> v)
    {
        if (v.Length is 0 or > 40) return Utf8Numbers.Text(v);
        var h = v.Length;
        foreach (var b in v) h = h * 31 + b;
        ref var slot = ref _recent[h & 255];
        if (slot is not null && slot.Length <= v.Length && Utf8Same(slot, v)) return slot;
        return slot = Utf8Numbers.Text(v);

        static bool Utf8Same(string a, ReadOnlySpan<byte> b)
        {
            if (a.Length != b.Length) return false; // only plain ASCII without entities
            for (var i = 0; i < b.Length; i++)
                if (a[i] != b[i] || b[i] is (byte)'&' or (byte)'_') return false;
            return true;
        }
    }

    private void Inline(ref Cell cell, ReadOnlySpan<byte> xml)
    {
        cell.Kind = CellKind.Text;
        // <is><t>text</t></is>, nearly always
        var open = xml.IndexOf("t>"u8);
        if (open > 0 && xml[open - 1] is (byte)'<' or (byte)':' && xml[(open + 2)..].IndexOf((byte)'<') is >= 0 and var length && xml[(open + 2 + length)..].Count((byte)'<') == 2)
        {
            cell.Number = sheet.Workbook.Strings.Add(Utf8Numbers.Text(xml.Slice(open + 2, length)));
            return;
        }
        var text = Encoding.UTF8.GetString(xml);
        // the element's prefixes are declared at the root: a wrapper declares the usual ones
        var prefix = _prefix > 0 ? ":" + Encoding.UTF8.GetString(xml.Slice(1, _prefix - 1)) : "";
        var root = XmlParser.Parse($"<w xmlns{prefix}=\"{Namespaces.X}\">{text}</w>");
        var rich = SharedStringsReader.Item(root.Children[0]);
        cell.Number = rich.Rich is { } r ? sheet.Workbook.Strings.Add(r) : sheet.Workbook.Strings.Add(rich.Text);
    }

    /// <summary>&lt;f …&gt; behind its name.</summary>
    [MethodImpl(MethodImplOptions.AggressiveOptimization)] // one long run: no time to warm up
    private int Formula(int p, int column, int meta, ref CellExtra extra)
    {
        var s = _buf;
        var kind = (byte)0; // s(hared), a(rray), d(ataTable)
        int index = -1, attributesFrom = p;
        CellRange? range = null;
        while (true)
        {
            while (s[p] is (byte)' ' or (byte)'\r' or (byte)'\n' or (byte)'\t') p++;
            if (s[p] is (byte)'>' or (byte)'/') break;
            if (s[p] == 0) return -1;
            var n = p;
            while (s[p] is not ((byte)'=' or 0)) p++;
            if (s[p] == 0 || s[p + 1] == 0) return -1;
            var length = p - n;
            var quote = s[p + 1];
            var v = p += 2;
            while (s[p] != quote && s[p] != 0) p++;
            if (s[p] == 0) return -1;
            var value = s.AsSpan(v, p - v);
            if (length == 1 && s[n] == 't') kind = value.Length > 0 ? value[0] : (byte)0;
            else if (length == 2 && s[n] == 's') index = Utf8Numbers.Int(value);
            else if (length == 3 && s[n] == 'r' && s[n + 1] == 'e') range = CellRange.Parse(Encoding.ASCII.GetString(value));
            p++;
        }
        var attributesTo = p;
        var text = "";
        if (s[p] == '/') p += 2;
        else
        {
            var from = ++p;
            var end = s.AsSpan(p, _end - p).IndexOf((byte)'<');
            if (end < 0) return -1;
            p += end;
            text = Utf8Numbers.Text(s.AsSpan(from, p - from));
            while (s[p] is not ((byte)'>' or 0)) p++;
            if (s[p] == 0) return -1;
            p++;
        }
        if (p > _end) return -1;
        switch (kind)
        {
            case (byte)'s' when text.Length > 0:
                extra.Info = new FormulaTemplate(text, _row, column) { FileIndex = index, FileText = text, FileRange = range ?? new CellRange(_row, column, _row, column) };
                break;
            case (byte)'s':
                if (_shared.TryGetValue(index, out var shared)) extra.Info = shared;
                break;
            case (byte)'a':
                extra.Formula = text;
                extra.Info = new ArrayFormula { Rows = range?.Rows ?? 1, Columns = range?.Columns ?? 1, Dynamic = meta > 0 };
                break;
            case (byte)'d':
                extra.Info = new ArrayFormula { Rows = range?.Rows ?? 1, Columns = range?.Columns ?? 1, DataTable = Encoding.UTF8.GetString(s, attributesFrom, attributesTo - attributesFrom).Trim() };
                break;
            default:
                if (text.Length > 0) extra.Formula = text;
                break;
        }
        return p;
    }
}
