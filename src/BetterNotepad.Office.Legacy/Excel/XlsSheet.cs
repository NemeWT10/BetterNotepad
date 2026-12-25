using System.Globalization;
using System.Text;

namespace BetterNotepad.Office.Legacy.Excel;

/// <summary>An object floating over a sheet: its description, its text and, for a chart, where the chart starts.</summary>
internal sealed class XlsObject
{
    public int Kind, Id;
    public bool Printed = true, Locked = true;
    public string Text = "";
    public TextRun[] Runs = [];
    public int TextAlign, TextRotation;

    /// <summary>First and last record of the chart inside the sheet.</summary>
    public (int First, int Last)? Chart;
}

/// <summary>One worksheet: reads its records and writes the new part.</summary>
internal sealed partial class XlsSheet
{
    private enum Kind : byte { Blank, Number, Text, Shared, Bool, Error, Formula }

    /// <summary>A cell; a formula keeps the number of its record, and its text is made when the cell is written.</summary>
    private struct Cell
    {
        public int Row;
        public short Column, Format;
        public Kind Kind;
        public Kind Result;
        public double Number;
        public string? Text;
        public int Record;
    }

    private readonly record struct Row(int Height, int Flags, int Format);

    private readonly record struct Group(int Row1, int Row2, int Column1, int Column2, BiffRecord Record)
    {
        public bool Contains(int row, int column) => row >= Row1 && row <= Row2 && column >= Column1 && column <= Column2;
    }

    private readonly XlsBook _book;
    private readonly List<BiffRecord> _records;
    private readonly List<Cell> _cells = [];
    private readonly SortedDictionary<int, Row> _rows = [];
    private readonly Dictionary<(int, int), Group> _shared = [], _arrays = [], _tables = [];
    private readonly StringBuilder _columns = new(), _merged = new(), _selections = new();
    private readonly Dictionary<string, (string Rel, string Location, string Display, string Tip)> _links = new(StringComparer.Ordinal);
    private readonly List<byte[]> _drawing = [];

    private int? _defaultWidth, _baseWidth;
    private int _defaultHeight = 300, _defaultHeightFlags, _options = 0x04C1, _view = 0x00B6, _firstRow, _firstColumn, _gridColor = 64, _zoomLayout, _zoomNormal;
    private (int N, int D)? _zoom;
    private (int X, int Y, int Row, int Column, int Active)? _pane;
    private string? _tab;
    private int _mergedCount;

    /// <summary>What the sheet links to outside its own part.</summary>
    public List<(string Id, string Target)> Outside { get; } = [];

    public List<XlsObject> Objects { get; } = [];

    /// <summary>Comments: row, column, always shown, the number of the object with the text, author.</summary>
    public List<(int Row, int Column, bool Shown, int Object, string Author)> Notes { get; } = [];

    public byte[] Drawing => _drawing.Count == 0 ? [] : [.. _drawing.SelectMany(d => d)];

    public XlsSheet(XlsBook book, int position)
    {
        _book = book;
        var first = book.Records.BinarySearch(new BiffRecord(0, position + 4, 0), Comparer<BiffRecord>.Create((a, b) => a.At.CompareTo(b.At)));
        if (first < 0 || book.Records[first].Type != Biff.Bof) throw new InvalidDataException("A sheet is not where the workbook says.");
        _records = book.Records;
        Read(first + 1);
        if (!Sorted()) _cells.Sort((a, b) => a.Row != b.Row ? a.Row.CompareTo(b.Row) : a.Column != b.Column ? a.Column.CompareTo(b.Column) : a.Record.CompareTo(b.Record));
    }

    private bool Sorted()
    {
        for (var i = 1; i < _cells.Count; i++)
            if (_cells[i].Row < _cells[i - 1].Row || (_cells[i].Row == _cells[i - 1].Row && _cells[i].Column <= _cells[i - 1].Column)) return false;
        return true;
    }

    // ───────────── reading ─────────────

    private void Read(int first)
    {
        // where the shared formula, array or text that follows a formula belongs
        (int Row, int Column) target = default;
        for (var i = first; i < _records.Count; i++)
        {
            var record = _records[i];
            if (record.Type == Biff.Eof) return;
            if (record.Type == Biff.Bof)
            {
                var last = EndOfPart(i);
                if (Objects.Count > 0) Objects[^1].Chart = (i, last);
                i = last;
                continue;
            }
            var r = _book.Reader(record);
            switch (record.Type)
            {
                case Biff.Number: Add(r, Kind.Number, i, c => c with { Number = r.F64() }); break;
                case Biff.Rk: Add(r, Kind.Number, i, c => c with { Number = Rk(r.U32()) }); break;
                case Biff.LabelSst: Add(r, Kind.Shared, i, c => c with { Number = r.U32() }); break;
                case Biff.Label or Biff.RString: Add(r, Kind.Text, i, c => c with { Text = r.LongText() }); break;
                case Biff.Blank: Add(r, Kind.Blank, i, c => c); break;
                case Biff.BoolErr:
                    Add(r, Kind.Bool, i, c =>
                    {
                        var value = r.U8();
                        return c with { Number = value, Kind = r.U8() != 0 ? Kind.Error : Kind.Bool };
                    });
                    break;
                case Biff.MulRk or Biff.MulBlank:
                    int row = r.U16(), column = r.U16();
                    for (var n = (record.Length - 6) / (record.Type == Biff.MulRk ? 6 : 2); n > 0; n--, column++)
                    {
                        var format = (short)r.U16();
                        var number = record.Type == Biff.MulRk ? Rk(r.U32()) : 0;
                        if (column <= XlsXml.LastColumn)
                            _cells.Add(new Cell { Row = row, Column = (short)column, Format = format, Kind = record.Type == Biff.MulRk ? Kind.Number : Kind.Blank, Number = number, Record = i });
                    }
                    break;
                case Biff.Formula: target = ReadFormula(r, i); break;
                case Biff.String when _cells.Count > 0 && _cells[^1] is { Kind: Kind.Formula, Result: Kind.Text }:
                    _cells[^1] = _cells[^1] with { Text = r.LongText() };
                    break;
                case Biff.SharedFormula: _shared[target] = ReadGroup(r, record); break;
                case Biff.Array: _arrays[target] = ReadGroup(r, record); break;
                case Biff.Table: _tables[target] = ReadGroup(r, record); break;
                case Biff.Row:
                    var number2 = r.U16();
                    r.Skip(4);
                    var height = r.U16();
                    r.Skip(4);
                    int flags = r.U16(), look = r.U16();
                    _rows[number2] = new Row(height, flags | look << 16, look & 0xFFF);
                    break;
                case Biff.ColInfo: ReadColumn(r); break;
                case Biff.DefColWidth: _baseWidth = r.U16(); break;
                case Biff.StandardWidth: _defaultWidth = r.U16(); break;
                case Biff.DefaultRowHeight: (_defaultHeightFlags, _defaultHeight) = (r.U16(), r.U16()); break;
                case Biff.WsBool: _options = r.U16(); break;
                case Biff.SheetExt: ReadTab(r, record); break;
                case Biff.MergeCells:
                    for (var n = r.U16(); n > 0; n--)
                    {
                        _merged.Append($"<mergeCell ref=\"{XlsXml.Area(r.U16(), r.U16(), r.U16(), r.U16())}\"/>");
                        _mergedCount++;
                    }
                    break;
                case Biff.Window2:
                    (_view, _firstRow, _firstColumn, _gridColor) = (r.U16(), r.U16(), r.U16(), r.U16());
                    r.Skip(2);
                    if (r.Left >= 4) (_zoomLayout, _zoomNormal) = (r.U16(), r.U16());
                    break;
                case Biff.Scl: _zoom = (r.U16(), r.U16()); break;
                case Biff.Pane: _pane = (r.U16(), r.U16(), r.U16(), r.U16(), r.U16()); break;
                case Biff.Selection: ReadSelection(r); break;
                case Biff.HLink: ReadLink(r); break;
                case Biff.HLinkTooltip: ReadTip(r, record); break;
                case Biff.MsoDrawing:
                    _drawing.Add(_book.Data[record.At..record.End]);
                    MoreDrawing(ref i);
                    break;
                case Biff.Obj:
                    var o = new XlsObject();
                    if (r.U16() == 0x15)
                    {
                        r.Skip(2);
                        (o.Kind, o.Id) = (r.U16(), r.U16());
                        var how = r.U16();
                        (o.Printed, o.Locked) = ((how & 0x10) != 0, (how & 1) != 0);
                    }
                    Objects.Add(o);
                    MoreDrawing(ref i);
                    break;
                case Biff.Txo when Objects.Count > 0:
                    i = ReadObjectText(r, i, Objects[^1]);
                    MoreDrawing(ref i);
                    break;
                case Biff.Note:
                    int noteRow = r.U16(), noteColumn = r.U16(), noteFlags = r.U16(), id = r.U16();
                    Notes.Add((noteRow, noteColumn, (noteFlags & 2) != 0, id, r.LongText()));
                    break;
                default: ReadSettings(record, r, i); break;
            }
        }
    }

    /// <summary>Drawing data goes on behind an object or its text, in large drawings in records of another kind.</summary>
    private void MoreDrawing(ref int index)
    {
        while (index + 1 < _records.Count && _records[index + 1].Type == Biff.Continue) _drawing.Add(_book.Data[_records[++index].At.._records[index].End]);
    }

    /// <summary>The last record of a part inside this one (a chart).</summary>
    private int EndOfPart(int start)
    {
        var depth = 0;
        for (var i = start; i < _records.Count; i++)
        {
            if (_records[i].Type == Biff.Bof) depth++;
            else if (_records[i].Type == Biff.Eof && --depth == 0) return i;
        }
        return _records.Count - 1;
    }

    private void Add(BiffReader r, Kind kind, int record, Func<Cell, Cell> read)
    {
        int row = r.U16(), column = r.U16();
        var format = (short)r.U16();
        if (column > XlsXml.LastColumn) return;
        _cells.Add(read(new Cell { Row = row, Column = (short)column, Format = format, Kind = kind, Record = record }));
    }

    private static double Rk(uint rk)
    {
        var d = (rk & 2) != 0 ? (int)rk >> 2 : BitConverter.Int64BitsToDouble((long)(rk & 0xFFFFFFFC) << 32);
        return (rk & 1) != 0 ? d / 100 : d;
    }

    private (int, int) ReadFormula(BiffReader r, int index)
    {
        var c = new Cell { Row = r.U16(), Column = (short)r.U16(), Format = (short)r.U16(), Kind = Kind.Formula, Record = index };
        var value = r.Bytes(8);
        if (value[6] == 0xFF && value[7] == 0xFF)
        {
            c.Result = value[0] switch { 0 => Kind.Text, 1 => Kind.Bool, 2 => Kind.Error, _ => Kind.Text };
            c.Number = value[2];
            if (value[0] == 3) c.Text = "";
        }
        else (c.Result, c.Number) = (Kind.Number, BitConverter.ToDouble(value));
        if (c.Column is >= 0 and <= XlsXml.LastColumn) _cells.Add(c);
        r.Skip(6);
        return r.U16() >= 5 && r.U8() is 1 or 2 ? (r.U16(), r.U16()) : (c.Row, c.Column);
    }

    private static Group ReadGroup(BiffReader r, BiffRecord record) => new(r.U16(), r.U16(), r.U8(), r.U8(), record);

    private void ReadColumn(BiffReader r)
    {
        int first = r.U16(), last = Math.Min(r.U16(), XlsXml.LastColumn), width = r.U16(), format = _book.Styles.Format(r.U16()), flags = r.U16();
        if (first > last) return;
        for (var c = first; c <= last; c++) _pixels[c] = (flags & 1) != 0 ? 0 : Pixels(width);
        _columns.Append($"<col min=\"{first + 1}\" max=\"{last + 1}\" width=\"{XlsXml.Double(width / 256.0)}\"");
        if (format != 0) _columns.Append($" style=\"{format}\"");
        if ((flags & 1) != 0) _columns.Append(" hidden=\"1\"");
        if ((flags & 4) != 0) _columns.Append(" bestFit=\"1\"");
        if (width != (_defaultWidth ?? -1)) _columns.Append(" customWidth=\"1\"");
        if ((flags >> 8 & 7) != 0) _columns.Append($" outlineLevel=\"{flags >> 8 & 7}\"");
        if ((flags & 0x1000) != 0) _columns.Append(" collapsed=\"1\"");
        _columns.Append("/>");
    }

    private void ReadTab(BiffReader r, BiffRecord record)
    {
        r.Skip(16);
        var plain = (int)r.U32() & 0x7F;
        _tab = plain is >= 8 and < 64 ? _book.Styles.Indexed(plain) : null;
        if (record.Length < 40) return;
        r.Skip(4);
        int kind = r.I32();
        var value = r.U32();
        if (kind is 2 or 3) _tab = _book.Styles.Color(kind, value, r.F64()) ?? _tab;
    }

    private void ReadSelection(BiffReader r)
    {
        var pane = r.U8();
        int row = r.U16(), column = r.U16(), active = r.U16();
        var areas = new List<string>();
        for (var n = r.U16(); n > 0; n--) areas.Add(XlsXml.Area(r.U16(), r.U16(), r.U8(), r.U8()));
        if (areas.Count == 0) return;
        _selections.Append("<selection");
        if (_pane is not null && PaneName(pane) is { } name) _selections.Append($" pane=\"{name}\"");
        _selections.Append($" activeCell=\"{XlsXml.Cell(row, column)}\"").Append(active > 0 && active < areas.Count ? $" activeCellId=\"{active}\"" : "").Append($" sqref=\"{string.Join(' ', areas)}\"/>");
    }

    private static string? PaneName(int pane) => pane switch { 0 => "bottomRight", 1 => "topRight", 2 => "bottomLeft", _ => null };

    private int ReadObjectText(BiffReader r, int index, XlsObject o)
    {
        o.TextAlign = r.U16();
        o.TextRotation = r.U16();
        r.Skip(6);
        int length = r.U16(), runs = r.U16();
        if (length == 0) return index;
        // the text and its formatting stand in continuation records of their own
        var text = new StringBuilder();
        while (length > 0 && index + 1 < _records.Count && _records[index + 1].Type == Biff.Continue && _records[index + 1].Length > 1)
        {
            var part = _records[++index];
            var wide = (_book.Data[part.At] & 1) != 0;
            var take = Math.Min(length, (part.Length - 1) / (wide ? 2 : 1));
            text.Append((wide ? Encoding.Unicode : Encoding.Latin1).GetString(_book.Data, part.At + 1, take * (wide ? 2 : 1)));
            length -= take;
            if (take == 0) break;
        }
        o.Text = text.ToString();
        if (runs >= 8 && index + 1 < _records.Count && _records[index + 1].Type == Biff.Continue)
        {
            var part = _records[++index];
            var b = new BiffReader(_book.Data, part, single: true);
            var list = new List<TextRun>();
            for (var n = Math.Min(runs, part.Length) / 8 - 1; n > 0; n--)
            {
                list.Add(new TextRun(b.U16(), b.U16()));
                b.Skip(4);
            }
            o.Runs = [.. list];
        }
        return index;
    }

    // ───────────── measures, for what floats over the cells ─────────────

    private readonly Dictionary<int, double> _pixels = [];

    public double ColumnPixels(int column) => _pixels.TryGetValue(column, out var width) ? width
        : _defaultWidth is { } d ? Pixels(d) : Math.Ceiling(((_baseWidth ?? 8) * DigitWidth + 5) / 8.0) * 8;

    public double RowPoints(int row) => !_rows.TryGetValue(row, out var r) ? _defaultHeight / 20.0 : (r.Flags & 0x20) != 0 ? 0 : (r.Height & 0x8000) != 0 ? _defaultHeight / 20.0 : r.Height / 20.0;

    /// <summary>The width of a digit in the usual fonts (Arial 10, Calibri 11).</summary>
    private const int DigitWidth = 7;

    private static double Pixels(int width) => Math.Truncate((width * DigitWidth + 128 / DigitWidth) / 256.0);

    // ───────────── writing ─────────────

    /// <param name="tail">What other parts of the conversion add at the end: drawings, tables.</param>
    public byte[] ToXml(string tail, int index)
    {
        var bytes = new MemoryStream();
        using (var w = new StreamWriter(bytes, new UTF8Encoding(false), 1 << 16))
        {
            w.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
            WriteHead(w);
            w.Write("<sheetData>");
            WriteRows(w);
            w.Write("</sheetData>");
            WriteProtection(w);
            WriteFilter(w, index);
            if (_mergedCount > 0) w.Write($"<mergeCells count=\"{_mergedCount}\">{_merged}</mergeCells>");
            WriteConditions(w);
            WriteValidations(w);
            WriteLinks(w);
            WritePage(w);
            w.Write(tail);
            w.Write("</worksheet>");
        }
        return bytes.ToArray();
    }

    private void WriteHead(StreamWriter w)
    {
        var outline = ((_options & 0x20) != 0 ? " applyStyles=\"1\"" : "") + ((_options & 0x40) == 0 ? " summaryBelow=\"0\"" : "") + ((_options & 0x80) == 0 ? " summaryRight=\"0\"" : "");
        var properties = (_tab is null ? "" : $"<tabColor {_tab}/>") + (outline.Length == 0 ? "" : $"<outlinePr{outline}/>")
            + ((_options & 0x100) != 0 || (_options & 1) == 0 ? $"<pageSetUpPr{((_options & 1) == 0 ? " autoPageBreaks=\"0\"" : "")}{((_options & 0x100) != 0 ? " fitToPage=\"1\"" : "")}/>" : "");
        if (properties.Length > 0) w.Write($"<sheetPr{(HasFilter ? " filterMode=\"1\"" : "")}>{properties}</sheetPr>");
        else if (HasFilter) w.Write("<sheetPr filterMode=\"1\"/>");

        w.Write("<sheetViews><sheetView");
        if ((_view & 0x01) != 0) w.Write(" showFormulas=\"1\"");
        if ((_view & 0x02) == 0) w.Write(" showGridLines=\"0\"");
        if ((_view & 0x04) == 0) w.Write(" showRowColHeaders=\"0\"");
        if ((_view & 0x10) == 0) w.Write(" showZeros=\"0\"");
        if ((_view & 0x40) != 0) w.Write(" rightToLeft=\"1\"");
        if ((_view & 0x400) != 0) w.Write(" tabSelected=\"1\"");
        if ((_view & 0x80) == 0) w.Write(" showOutlineSymbols=\"0\"");
        if ((_view & 0x20) == 0 && _gridColor < 64) w.Write($" defaultGridColor=\"0\" colorId=\"{_gridColor}\"");
        if ((_view & 0x800) != 0) w.Write(" view=\"pageBreakPreview\"");
        if (_firstRow > 0 || _firstColumn > 0) w.Write($" topLeftCell=\"{XlsXml.Cell(_firstRow, Math.Min(_firstColumn, XlsXml.LastColumn))}\"");
        var zoom = _zoom is { D: > 0 } z ? (int)Math.Round(100.0 * z.N / z.D) : 100;
        if (zoom is >= 10 and <= 400 and not 100) w.Write($" zoomScale=\"{zoom}\"");
        if (_zoomNormal is >= 10 and <= 400) w.Write($" zoomScaleNormal=\"{_zoomNormal}\"");
        else if (zoom is >= 10 and <= 400 and not 100 && (_view & 0x800) == 0) w.Write($" zoomScaleNormal=\"{zoom}\"");
        if (_zoomLayout is >= 10 and <= 400) w.Write($" zoomScaleSheetLayoutView=\"{_zoomLayout}\"");
        w.Write(" workbookViewId=\"0\">");
        if (_pane is { } p && (p.X > 0 || p.Y > 0))
        {
            w.Write("<pane");
            if (p.X > 0) w.Write($" xSplit=\"{p.X}\"");
            if (p.Y > 0) w.Write($" ySplit=\"{p.Y}\"");
            w.Write($" topLeftCell=\"{XlsXml.Cell(p.Row, Math.Min(p.Column, XlsXml.LastColumn))}\"");
            var active = p.X == 0 ? 2 : p.Y == 0 ? 1 : p.Active;
            w.Write($" activePane=\"{PaneName(active) ?? "topLeft"}\"");
            if ((_view & 0x08) != 0) w.Write((_view & 0x100) != 0 ? " state=\"frozen\"" : " state=\"frozenSplit\"");
            w.Write("/>");
        }
        w.Write(_selections);
        w.Write("</sheetView></sheetViews>");

        w.Write("<sheetFormatPr");
        if (_baseWidth is { } b && b != 8) w.Write($" baseColWidth=\"{b}\"");
        if (_defaultWidth is { } d) w.Write($" defaultColWidth=\"{XlsXml.Double(d / 256.0)}\"");
        w.Write($" defaultRowHeight=\"{XlsXml.Double(_defaultHeight / 20.0)}\"");
        if ((_defaultHeightFlags & 1) != 0) w.Write(" customHeight=\"1\"");
        if ((_defaultHeightFlags & 2) != 0) w.Write(" zeroHeight=\"1\"");
        if ((_defaultHeightFlags & 4) != 0) w.Write(" thickTop=\"1\"");
        if ((_defaultHeightFlags & 8) != 0) w.Write(" thickBottom=\"1\"");
        var level = _rows.Count == 0 ? 0 : _rows.Values.Max(v => v.Flags & 7);
        if (level > 0) w.Write($" outlineLevelRow=\"{level}\"");
        w.Write("/>");
        if (_columns.Length > 0) w.Write($"<cols>{_columns}</cols>");
    }

    private void WriteRows(StreamWriter w)
    {
        var at = 0;
        using var rows = _rows.GetEnumerator();
        var hasRow = rows.MoveNext();
        while (at < _cells.Count || hasRow)
        {
            var number = at < _cells.Count ? _cells[at].Row : int.MaxValue;
            Row? row = null;
            if (hasRow && rows.Current.Key <= number)
            {
                (number, row) = (rows.Current.Key, rows.Current.Value);
                hasRow = rows.MoveNext();
            }
            var none = at >= _cells.Count || _cells[at].Row != number;
            var attributes = row is { } v ? RowAttributes(v) : "";
            if (none && attributes.Length == 0) continue;
            w.Write("<row r=\"");
            w.Write(number + 1);
            w.Write('"');
            w.Write(attributes);
            if (none)
            {
                w.Write("/>");
                continue;
            }
            w.Write('>');
            var last = -1;
            for (; at < _cells.Count && _cells[at].Row == number; at++)
            {
                if (at + 1 < _cells.Count && _cells[at + 1].Row == number && _cells[at + 1].Column == _cells[at].Column) continue; // a cell written twice: the later one counts
                if (_cells[at].Column <= last) continue;
                last = _cells[at].Column;
                WriteCell(w, _cells[at]);
            }
            w.Write("</row>");
        }
    }

    private string RowAttributes(Row row)
    {
        var sb = new StringBuilder();
        int flags = row.Flags & 0xFFFF, look = row.Flags >> 16;
        if ((flags & 0x80) != 0 && _book.Styles.Format(row.Format) is var format) sb.Append($" s=\"{format}\" customFormat=\"1\"");
        var height = row.Height & 0x7FFF;
        if ((row.Height & 0x8000) == 0 && (height != _defaultHeight || (flags & 0x40) != 0)) sb.Append($" ht=\"{XlsXml.Double(height / 20.0)}\"");
        if ((flags & 0x20) != 0) sb.Append(" hidden=\"1\"");
        if ((flags & 0x40) != 0) sb.Append(" customHeight=\"1\"");
        if ((flags & 7) != 0) sb.Append($" outlineLevel=\"{flags & 7}\"");
        if ((flags & 0x10) != 0) sb.Append(" collapsed=\"1\"");
        if ((look & 0x1000) != 0) sb.Append(" thickTop=\"1\"");
        if ((look & 0x2000) != 0) sb.Append(" thickBot=\"1\"");
        return sb.ToString();
    }

    private void WriteCell(StreamWriter w, in Cell c)
    {
        w.Write("<c r=\"");
        w.Write(XlsXml.Column(c.Column));
        w.Write(c.Row + 1);
        w.Write('"');
        var format = _book.Styles.Format(c.Format);
        if (format != 0) w.Write($" s=\"{format}\"");
        var kind = c.Kind == Kind.Formula ? c.Result : c.Kind;
        if (kind == Kind.Shared && c.Number >= _book.Texts.Count) kind = Kind.Blank;
        var formula = c.Kind == Kind.Formula ? FormulaXml(c) : "";
        // the result of a formula that was never calculated may be missing
        w.Write(kind switch
        {
            Kind.Shared => " t=\"s\"",
            Kind.Text when c.Kind == Kind.Formula => " t=\"str\"",
            Kind.Text => " t=\"inlineStr\"",
            Kind.Bool => " t=\"b\"",
            Kind.Error => " t=\"e\"",
            _ => "",
        });
        if (kind == Kind.Blank)
        {
            w.Write("/>");
            return;
        }
        w.Write('>');
        w.Write(formula);
        switch (kind)
        {
            case Kind.Number or Kind.Shared: w.Write($"<v>{XlsXml.Number(c.Number)}</v>"); break;
            case Kind.Bool: w.Write(c.Number != 0 ? "<v>1</v>" : "<v>0</v>"); break;
            case Kind.Error: w.Write($"<v>{XlsXml.Error((int)c.Number)}</v>"); break;
            case Kind.Text when c.Kind == Kind.Formula: w.Write($"<v>{XlsXml.Text(c.Text ?? "")}</v>"); break;
            case Kind.Text: w.Write($"<is><t{XlsXml.Space(c.Text ?? "")}>{XlsXml.Text(c.Text ?? "")}</t></is>"); break;
        }
        w.Write("</c>");
    }

    private readonly Dictionary<(int, int), int> _sharedNumbers = [];
    private int _sharedCount;

    private string FormulaXml(in Cell c)
    {
        var r = _book.Reader(_records[c.Record]);
        r.Skip(14);
        var always = (r.U16() & 1) != 0 ? " ca=\"1\"" : "";
        r.Skip(4);
        var length = r.U16();
        var tokens = r.Bytes(r.Left);
        if (length >= 5 && tokens is [1 or 2, ..] && tokens.Length >= 5)
        {
            var key = (tokens[1] | tokens[2] << 8, tokens[3] | tokens[4] << 8);
            if (tokens[0] == 1 && _shared.TryGetValue(key, out var shared) && shared.Contains(c.Row, c.Column)) return SharedXml(c, key, shared);
            if (tokens[0] == 1 && _arrays.TryGetValue(key, out var array)) return (c.Row, c.Column) == (array.Row1, array.Column1) ? ArrayXml(array, always, c.Result) : "";
            if (tokens[0] == 2 && _tables.TryGetValue(key, out var table)) return (c.Row, c.Column) == (table.Row1, table.Column1) ? TableXml(table) : "";
            return "";
        }
        if (IsLost(tokens, length, c.Result)) return "";
        return XlsFormula.ToText(_book, tokens, length, c.Row, c.Column) is { } text ? $"<f{always}{XlsXml.Space(text)}>{XlsXml.Text(text)}</f>" : "";
    }

    /// <summary>Formulas the old format cannot hold are kept as an error, with the last result: only that is worth something.</summary>
    private static bool IsLost(byte[] tokens, int length, Kind result) => length == 2 && tokens is [0x1C, ..] && result != Kind.Error;

    /// <summary>One text for many cells: written with the first of them, the others refer to it.</summary>
    private string SharedXml(in Cell c, (int, int) key, Group group)
    {
        if (_sharedNumbers.TryGetValue(key, out var number) && number >= 0) return $"<f t=\"shared\" si=\"{number}\"/>";
        var r = _book.Reader(group.Record);
        r.Skip(8);
        var length = r.U16();
        var tokens = r.Bytes(r.Left);
        if (XlsFormula.ToText(_book, tokens, length, c.Row, c.Column) is not { } text) return "";
        if (number == 0 && !_sharedNumbers.ContainsKey(key))
        {
            // on the larger sheet references over the edge do not come in on the other side: then every cell gets its own text
            XlsFormula.ToText(_book, tokens, length, group.Row1, group.Column1, out var wrapped1);
            XlsFormula.ToText(_book, tokens, length, group.Row2, group.Column2, out var wrapped2);
            _sharedNumbers[key] = wrapped1 || wrapped2 ? -1 : _sharedCount++;
            if (_sharedNumbers[key] >= 0)
                return $"<f t=\"shared\" ref=\"{XlsXml.Area(c.Row, group.Row2, Math.Min(group.Column1, (int)c.Column), group.Column2)}\" si=\"{_sharedNumbers[key]}\"{XlsXml.Space(text)}>{XlsXml.Text(text)}</f>";
        }
        return $"<f{XlsXml.Space(text)}>{XlsXml.Text(text)}</f>";
    }

    private string ArrayXml(Group group, string always, Kind result)
    {
        var r = _book.Reader(group.Record);
        r.Skip(12);
        var length = r.U16();
        var tokens = r.Bytes(r.Left);
        if (IsLost(tokens, length, result)) return "";
        return XlsFormula.ToText(_book, tokens, length, group.Row1, group.Column1) is { } text
            ? $"<f t=\"array\"{always} ref=\"{XlsXml.Area(group.Row1, group.Row2, group.Column1, group.Column2)}\"{XlsXml.Space(text)}>{XlsXml.Text(text)}</f>" : "";
    }

    private string TableXml(Group group)
    {
        var r = _book.Reader(group.Record);
        r.Skip(6);
        var flags = r.U16();
        string first = XlsXml.Cell(r.U16(), r.U16() & 0xFF), second = XlsXml.Cell(r.U16(), r.U16() & 0xFF);
        var two = (flags & 8) != 0;
        return $"<f t=\"dataTable\" ref=\"{XlsXml.Area(group.Row1, group.Row2, group.Column1, group.Column2)}\"" + (two ? " dt2D=\"1\"" : "") + ((flags & 4) != 0 || two ? " dtr=\"1\"" : "")
            + ((flags & 0x10) != 0 ? " del1=\"1\"" : "") + ((flags & 0x20) != 0 ? " del2=\"1\"" : "") + $" r1=\"{first}\"" + (two ? $" r2=\"{second}\"" : "") + "/>";
    }

    // ───────────── hyperlinks ─────────────

    private void ReadLink(BiffReader r)
    {
        var cells = XlsXml.Area(r.U16(), r.U16(), r.U16(), r.U16());
        r.Skip(16 + 4);
        var flags = r.U32();
        string Text(uint letters) => Zero(Encoding.Unicode.GetString(r.Bytes((int)Math.Min(letters, 65536) * 2)));
        var display = (flags & 0x10) != 0 ? Text(r.U32()) : "";
        if ((flags & 0x80) != 0) Text(r.U32()); // the frame of a web page
        var target = "";
        if ((flags & 0x101) == 0x101) target = Text(r.U32());
        else if ((flags & 1) != 0)
        {
            var kind = r.Guid();
            if (kind == new Guid("79EAC9E0-BAF9-11CE-8C82-00AA004BA90B")) target = Zero(Encoding.Unicode.GetString(r.Bytes((int)Math.Min(r.U32(), 65536))));
            else if (kind == new Guid("00000303-0000-0000-C000-000000000046"))
            {
                var up = r.U16();
                target = Zero(Encoding.Latin1.GetString(r.Bytes((int)Math.Min(r.U32(), 65536))));
                r.Skip(24);
                var size = r.U32();
                if (size > 6)
                {
                    var letters = r.U32();
                    r.Skip(2);
                    target = Encoding.Unicode.GetString(r.Bytes((int)Math.Min(letters, 65536)));
                }
                target = string.Concat(Enumerable.Repeat(@"..\", Math.Min(up, 32))) + target;
            }
            else return; // a kind of address nobody else understands
        }
        var location = (flags & 8) != 0 ? Text(r.U32()) : "";
        if (target.Length == 0 && location.Length == 0) return;
        var id = "";
        if (target.Length > 0)
        {
            id = Outside.Count.ToString(CultureInfo.InvariantCulture);
            Outside.Add(("", Address(target)));
        }
        _links[cells] = (id, location, display, "");
    }

    private static string Zero(string s) => s.IndexOf('\0') is >= 0 and var at ? s[..at] : s;

    /// <summary>A path or address in the form relationships ask for.</summary>
    internal static string Address(string target)
    {
        if (target.Length > 2 && (target[1] == ':' || target.StartsWith(@"\\", StringComparison.Ordinal)))
            return "file:///" + Uri.EscapeDataString(target).Replace("%5C", "\\").Replace("%3A", ":").Replace("%2F", "/");
        if (!target.Contains(':')) target = target.Replace('\\', '/');
        var sb = new StringBuilder();
        foreach (var c in target)
        {
            if (char.IsAsciiLetterOrDigit(c) || "-._~:/?#[]@!$&'()*+,;=%".Contains(c)) sb.Append(c);
            else sb.Append(char.IsSurrogate(c) ? "" : Uri.EscapeDataString(c.ToString()));
        }
        return sb.ToString();
    }

    private void ReadTip(BiffReader r, BiffRecord record)
    {
        r.Skip(2);
        var cells = XlsXml.Area(r.U16(), r.U16(), r.U16(), r.U16());
        if (_links.TryGetValue(cells, out var link)) _links[cells] = link with { Tip = Zero(Encoding.Unicode.GetString(r.Bytes(record.Length - 10))) };
    }

    private void WriteLinks(StreamWriter w)
    {
        if (_links.Count == 0) return;
        w.Write("<hyperlinks>");
        foreach (var (cells, link) in _links)
        {
            w.Write($"<hyperlink ref=\"{cells}\"");
            if (link.Rel.Length > 0) w.Write($" r:id=\"{Outside[int.Parse(link.Rel, CultureInfo.InvariantCulture)].Id}\"");
            if (link.Location.Length > 0) w.Write($" location=\"{XlsXml.Attr(link.Location)}\"");
            if (link.Tip.Length > 0) w.Write($" tooltip=\"{XlsXml.Attr(link.Tip)}\"");
            if (link.Display.Length > 0) w.Write($" display=\"{XlsXml.Attr(link.Display)}\"");
            w.Write("/>");
        }
        w.Write("</hyperlinks>");
    }
}
