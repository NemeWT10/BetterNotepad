using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formats;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>One sheet as a table:table. Rows and cells that say the same are written once with their number, to the end of the sheet.</summary>
internal sealed partial class OdsSheetWriter
{
    private readonly OdsWriter _book;
    private readonly Worksheet _s;
    private readonly OdsPageWriter _pages;
    private readonly string _name;
    private Utf8Xml _to = new();
    private readonly string[] _columnStyles = new string[CellRef.MaxColumns];
    private readonly Dictionary<(int Row, int Column), CellNote> _notes = [];
    private readonly Dictionary<(int Row, int Column), Hyperlink> _links = [];
    private readonly Dictionary<(int Row, int Column), string> _shapes = [];
    private readonly Dictionary<(int Row, int Column), CellRange> _arrays = [];

    /// <summary>Cells drawings, notes and links stand at, by row: such cells are written although they are blank.</summary>
    private readonly SortedDictionary<int, SortedSet<int>> _marked = [];

    /// <summary>Areas over cells: merged ones, and cell checks by the name of the check.</summary>
    private readonly List<(CellRange Range, string? Check)> _areas = [];

    public OdsSheetWriter(OdsWriter book, Worksheet sheet, OdsPageWriter pages)
    {
        (_book, _s, _pages) = (book, sheet, pages);
        _name = OdsFormulaWriter.Quoted(sheet.Name);
    }

    private OdfAutoStyles Auto => _book.Styles.Auto;

    public void Write(Utf8Xml to)
    {
        _to = to;
        var hidden = _s.Visibility != SheetVisibility.Visible;
        var tab = _book.Book.Palette.Resolve(_s.TabColor) is { } c ? $" table:tab-color=\"{OdfUnits.Color(c)}\"" : "";
        var style = Auto.Style("table", "ta", $"<style:table-properties table:display=\"{(hidden ? "false" : "true")}\" style:writing-mode=\"{(_s.View.RightToLeft ? "rl-tb" : "lr-tb")}\"{tab}/>", $" style:master-page-name=\"{_pages.Of(_s)}\"");
        var protection = _s.Protection is { Enabled: true } p ? p : null;
        to.Raw($"<table:table table:name=\"{XmlText.Attr(_s.Name)}\" table:style-name=\"{style}\"");
        if (protection is not null) to.Raw(" table:protected=\"true\"" + (protection.Key is { } k ? OdsPassword.Key(k.Algorithm is null ? k.Hash : null, k.Algorithm, k.Algorithm is null ? null : k.Hash, k.Salt, k.Spins.ToString(CultureInfo.InvariantCulture), _book.Losses) : ""));
        var print = _s.PrintArea;
        if (print.Count > 0) to.Raw($" table:print-ranges=\"{XmlText.Attr(string.Join(' ', ((IEnumerable<CellRange>)print).Select(r => OdsFormulaWriter.Address(_s.Name, r))))}\"");
        to.Raw(">");
        if (protection is not null)
        {
            string Is(string name, bool on) => on ? $" loext:{name}=\"true\"" : "";
            to.Raw($"<loext:table-protection{Is("select-protected-cells", protection.SelectLocked)}{Is("select-unprotected-cells", protection.SelectUnlocked)}{Is("insert-columns", protection.InsertColumns)}{Is("insert-rows", protection.InsertRows)}{Is("delete-columns", protection.DeleteColumns)}{Is("delete-rows", protection.DeleteRows)}{Is("use-autofilter", protection.AutoFilter)}{Is("use-pivot", protection.PivotTables)}/>");
        }
        Collect();
        to.Raw(Drawings());
        Columns();
        Rows();
        to.Raw(_book.NamesOf(_s)).Raw(Conditions()).Raw(Sparklines()).Raw("</table:table>");
    }

    private void Mark(int row, int column)
    {
        if (!_marked.TryGetValue(row, out var set)) _marked[row] = set = [];
        set.Add(column);
    }

    private void Collect()
    {
        foreach (var n in _s.Notes)
            if (_notes.TryAdd((n.Cell.Row, n.Cell.Column), n)) Mark(n.Cell.Row, n.Cell.Column);
        foreach (var l in _s.Hyperlinks)
            // a link over many cells is one of each; the blank ones have nothing to click on
            for (var r = l.Range.Top; r <= Math.Min(l.Range.Bottom, l.Range.Top + 9999); r++)
                for (var c = l.Range.Left; c <= Math.Min(l.Range.Right, l.Range.Left + 99); c++) _links.TryAdd((r, c), l);
        foreach (var a in _s.Arrays) _arrays.TryAdd((a.Top, a.Left), a);
        foreach (var m in _s.Merges) _areas.Add((m, null));
        foreach (var v in _s.Validations)
            if (Check(v) is { } name)
                foreach (var r in v.Ranges) _areas.Add((r, name));
        _areas.Sort(static (a, b) => a.Range.Top.CompareTo(b.Range.Top));
    }

    // ───────────── columns ─────────────

    private void Columns()
    {
        var breaks = new HashSet<int>((IEnumerable<int>)_s.Page.ColumnBreaks);
        var titles = _s.PrintTitleColumns;
        var cuts = new SortedSet<int> { 0, CellRef.MaxColumns };
        void Cut(int at)
        {
            if (at is > 0 and < CellRef.MaxColumns) cuts.Add(at);
        }
        foreach (var c in _s.Columns)
        {
            Cut(c.First);
            Cut(c.Last + 1);
        }
        foreach (var b in breaks)
        {
            Cut(b);
            Cut(b + 1);
        }
        if (titles is var (first, last))
        {
            Cut(first);
            Cut(last + 1);
        }
        var nest = new Nest(_to, "column");
        var edges = cuts.ToList();
        for (var i = 0; i + 1 < edges.Count; i++)
        {
            int from = edges[i], to = edges[i + 1] - 1;
            var info = _s.Column(from);
            var pixels = info is { Width: { } width } ? ColumnWidths.ToPixels(width, _s.Workbook.DigitWidth) : _s.DefaultColumnPixels;
            var cell = _book.Styles.Of(info?.Style ?? 0);
            Array.Fill(_columnStyles, cell, from, to - from + 1);
            nest.To(info?.Outline ?? 0, level => IsShut(from, CellRef.MaxColumns, level, c => (_s.Column(c)?.Outline ?? 0, _s.IsColumnHidden(c))), titles is var (a, b) && from >= a && from <= b);
            var style = Auto.Style("table-column", "co", $"<style:table-column-properties fo:break-before=\"{(breaks.Contains(from) ? "page" : "auto")}\" style:column-width=\"{OdfUnits.Pt(pixels * 0.75)}\"/>");
            _to.Raw($"<table:table-column table:style-name=\"{style}\"{(to > from ? $" table:number-columns-repeated=\"{to - from + 1}\"" : "")}{(info is { Hidden: true } ? " table:visibility=\"collapse\"" : "")} table:default-cell-style-name=\"{XmlText.Attr(cell)}\"/>");
        }
        nest.To(0, static _ => false, false);
    }

    /// <summary>A group is folded when nothing of it shows.</summary>
    private static bool IsShut(int from, int end, int level, Func<int, (int Outline, bool Hidden)> of)
    {
        for (var i = from; i < end; i++)
        {
            var (outline, hidden) = of(i);
            if (outline < level) break;
            if (!hidden) return false;
        }
        return true;
    }

    /// <summary>Opens and closes the groups and the repeated head around columns or rows.</summary>
    private sealed class Nest(Utf8Xml to, string kind)
    {
        private int _depth;
        private bool _inHead;

        /// <param name="isShut">Whether the group of a level that opens here is folded.</param>
        public void To(int depth, Func<int, bool> isShut, bool inHead)
        {
            if (_inHead && (!inHead || depth != _depth))
            {
                to.Raw($"</table:table-header-{kind}s>");
                _inHead = false;
            }
            for (; _depth > depth; _depth--) to.Raw($"</table:table-{kind}-group>");
            for (; _depth < depth; _depth++) to.Raw($"<table:table-{kind}-group{(isShut(_depth + 1) ? " table:display=\"false\"" : "")}>");
            if (inHead && !_inHead)
            {
                to.Raw($"<table:table-header-{kind}s>");
                _inHead = true;
            }
        }
    }

    // ───────────── rows ─────────────

    private void Rows()
    {
        var breaks = new HashSet<int>((IEnumerable<int>)_s.Page.RowBreaks);
        var titles = _s.PrintTitleRows;
        // where something changes that is not a cell
        var cuts = new SortedSet<int> { CellRef.MaxRows };
        void Cut(int at)
        {
            if (at < CellRef.MaxRows) cuts.Add(at);
        }
        foreach (var (r, _) in _areas)
        {
            Cut(r.Top);
            Cut(r.Top + 1);
            Cut(r.Bottom + 1);
        }
        foreach (var r in _marked.Keys)
        {
            Cut(r);
            Cut(r + 1);
        }
        foreach (var b in breaks)
        {
            Cut(b);
            Cut(b + 1);
        }
        if (titles is var (first, last))
        {
            Cut(first);
            Cut(last + 1);
        }
        var edges = cuts.ToArray();
        var store = _s.Store;
        var nest = new Nest(_to, "row");
        var open = new List<(CellRange Range, string? Check)>();
        int next = 0, edge = 0;
        for (var row = 0; row < CellRef.MaxRows;)
        {
            while (edges[edge] <= row) edge++;
            for (; next < _areas.Count && _areas[next].Range.Top <= row; next++) open.Add(_areas[next]);
            open.RemoveAll(a => a.Range.Bottom < row);
            var properties = store.Properties(row);
            var cells = store.Row(row);
            var end = row + 1;
            if (cells.IsEmpty && !_marked.ContainsKey(row))
            {
                // blank rows of the same height are one
                var limit = edges[edge];
                while (end < limit)
                {
                    var known = store.NextRow(end);
                    if (known < 0 || known >= limit)
                    {
                        if (properties.SameProperties(default) || known < 0 && properties.SameProperties(store.Properties(end))) end = limit;
                        break;
                    }
                    if (known > end)
                    {
                        if (!properties.SameProperties(default)) break;
                        end = known;
                        continue;
                    }
                    if (!store.Row(end).IsEmpty || !store.Properties(end).SameProperties(properties)) break;
                    end++;
                }
            }
            nest.To(properties.Outline, level => IsShut(row, CellRef.MaxRows, level, r => (_s.RowOutline(r), _s.IsRowHidden(r))), titles is var (a, b) && row >= a && row <= b);
            Row(row, end - row, properties, cells, open, breaks.Contains(row));
            row = end;
        }
        nest.To(0, static _ => false, false);
    }

    private readonly Dictionary<(double Height, bool Fixed, bool Break), string> _rowStyles = [];
    private readonly List<int> _stops = [];

    private void Row(int row, int count, in RowData properties, ReadOnlySpan<Cell> cells, List<(CellRange Range, string? Check)> areas, bool breaks)
    {
        var key = (_s.RowHeight(row), _s.HasRowHeight(row) ? _s.HasCustomHeight(row) : _s.Defaults.CustomHeight, breaks);
        if (!_rowStyles.TryGetValue(key, out var style))
            _rowStyles[key] = style = Auto.Style("table-row", "ro", $"<style:table-row-properties style:row-height=\"{OdfUnits.Pt(key.Item1)}\" style:use-optimal-row-height=\"{(key.Item2 ? "false" : "true")}\" fo:break-before=\"{(breaks ? "page" : "auto")}\"/>");
        _to.Raw("<table:table-row table:style-name=\""u8).Raw(style).Raw("\""u8);
        if (count > 1) _to.Raw(" table:number-rows-repeated=\""u8).Int(count).Raw("\""u8);
        if (_s.IsRowHidden(row)) _to.Raw(properties.Has(RowFlags.Filtered) ? " table:visibility=\"filter\">"u8 : " table:visibility=\"collapse\">"u8);
        else _to.Raw(">"u8);

        var marks = _marked.GetValueOrDefault(row);
        // columns where an area begins or ends
        _stops.Clear();
        foreach (var (r, _) in areas)
        {
            _stops.Add(r.Left);
            if (r.Check(row)) _stops.Add(r.Left + 1);
            _stops.Add(r.Right + 1);
        }
        if (marks is not null)
            foreach (var m in marks)
            {
                _stops.Add(m);
                _stops.Add(m + 1);
            }
        _stops.Sort();
        // a style of the whole row stands under blank cells
        var rowStyle = properties.StyleId > 0 ? _book.Styles.Of(properties.StyleId - 1) : null;
        int column = 0, at = 0, stop = 0;
        while (column < CellRef.MaxColumns)
        {
            while (stop < _stops.Count && _stops[stop] <= column) stop++;
            var limit = stop < _stops.Count ? Math.Min(_stops[stop], CellRef.MaxColumns) : CellRef.MaxColumns;
            if (at < cells.Length && cells[at].Column == column)
            {
                Cell(row, column, cells[at], areas, marks);
                at++;
                column++;
                continue;
            }
            if (at < cells.Length) limit = Math.Min(limit, cells[at].Column);
            var marked = marks?.Contains(column) == true;
            var (tag, attributes) = Around(row, column, areas);
            _to.Raw(tag);
            if (limit - column > 1) _to.Raw(" table:number-columns-repeated=\""u8).Int(limit - column).Raw("\""u8);
            if (rowStyle is not null && rowStyle != _columnStyles[column]) _to.Raw(" table:style-name=\""u8).Raw(XmlText.Attr(rowStyle)).Raw("\""u8);
            _to.Raw(attributes);
            if (marked)
            {
                _to.Raw(">"u8);
                Marks(row, column);
                _to.Raw(tag.StartsWith("<table:c", StringComparison.Ordinal) ? "</table:covered-table-cell>"u8 : "</table:table-cell>"u8);
            }
            else _to.Raw("/>"u8);
            column = limit;
        }
        _to.Raw("</table:table-row>"u8);
    }

    /// <summary>The element of a cell — one covered by a merged area has another name — and what areas over it add.</summary>
    private static (string Tag, string Attributes) Around(int row, int column, List<(CellRange Range, string? Check)> areas)
    {
        if (areas.Count == 0) return ("<table:table-cell", "");
        string tag = "<table:table-cell", attributes = "";
        foreach (var (r, check) in areas)
        {
            if (!r.Contains(row, column)) continue;
            if (check is not null) attributes += $" table:content-validation-name=\"{check}\"";
            else if (r.Top == row && r.Left == column) attributes += $" table:number-columns-spanned=\"{r.Columns}\" table:number-rows-spanned=\"{r.Rows}\"";
            else tag = "<table:covered-table-cell";
        }
        return (tag, attributes);
    }

    // ───────────── cells ─────────────

    private void Cell(int row, int column, in Cell cell, List<(CellRange Range, string? Check)> areas, SortedSet<int>? marks)
    {
        var (tag, attributes) = Around(row, column, areas);
        _to.Raw(tag);
        var maps = _s.Rules.Count == 0 ? "" : Maps(row, column);
        var style = maps.Length == 0 ? _book.Styles.Of(cell.Style) : _book.Styles.Of(cell.Style, maps);
        if (style != _columnStyles[column]) _to.Raw(" table:style-name=\""u8).Raw(XmlText.Attr(style)).Raw("\""u8);
        _to.Raw(attributes);
        var value = _s.Value(row, column);
        var formula = _s.Formula(row, column);
        if (formula is not null)
        {
            if (_book.Formulas.Write(formula, _s, row, column) is { } f)
            {
                _to.Raw(" table:formula=\""u8).Raw(XmlText.Attr(f)).Raw("\""u8);
                if (_arrays.TryGetValue((row, column), out var array)) _to.Raw($" table:number-matrix-columns-spanned=\"{array.Columns}\" table:number-matrix-rows-spanned=\"{array.Rows}\"");
            }
            else _book.Losses.Add(LossKind.Formulas);
        }
        var marked = marks?.Contains(column) == true;
        var link = _links.Count > 0 ? _links.GetValueOrDefault((row, column)) : null;
        switch (value.Kind)
        {
            case ValueKind.Number: Number(value.Number, cell.Style); break;
            case ValueKind.Bool: _to.Raw(value.Bool ? " office:value-type=\"boolean\" office:boolean-value=\"true\" calcext:value-type=\"boolean\""u8 : " office:value-type=\"boolean\" office:boolean-value=\"false\" calcext:value-type=\"boolean\""u8); break;
            // LibreOffice knows no type for errors in OpenDocument's own words
            case ValueKind.Error: _to.Raw(" office:value-type=\"string\" office:string-value=\"\" calcext:value-type=\"error\""u8); break;
            case ValueKind.Text:
                _to.Raw(" office:value-type=\"string\""u8);
                if (formula is not null) _to.Raw(" office:string-value=\""u8).Raw(XmlText.Attr(value.Text).Replace("\n", "&#10;")).Raw("\""u8);
                _to.Raw(" calcext:value-type=\"string\""u8);
                break;
            default:
                if (!marked)
                {
                    _to.Raw("/>"u8);
                    return;
                }
                break;
        }
        _to.Raw(">"u8);
        if (marked) Marks(row, column);
        if (value.Kind == ValueKind.Text) Text(row, column, value.Text, formula is null ? _s.RichText(row, column) : null, cell.Style, link);
        else if (!value.IsEmpty)
        {
            var shown = value.Kind == ValueKind.Error ? CellValue.ErrorText(value.Error) : _s.Text(row, column).Text;
            _to.Raw("<text:p>"u8);
            Open(link);
            Letters(shown, true);
            if (link is not null) _to.Raw("</text:a>"u8);
            _to.Raw("</text:p>"u8);
        }
        _to.Raw(tag[7] == 'c' ? "</table:covered-table-cell>"u8 : "</table:table-cell>"u8);
    }

    private enum NumberKind : byte { Unknown, Number, Percent, Currency, Date, Time }

    private NumberKind[] _kinds = [];

    private NumberKind KindOf(int style)
    {
        if (style >= _kinds.Length) Array.Resize(ref _kinds, Math.Max(style + 1, _s.Workbook.Styles.Count));
        ref var kind = ref _kinds[style];
        if (kind != NumberKind.Unknown) return kind;
        var f = _s.Workbook.Styles.FormatOf(style);
        return kind = f.Category switch
        {
            FormatCategory.Percent => NumberKind.Percent, FormatCategory.Currency or FormatCategory.Accounting when f.Code.Contains("[$", StringComparison.Ordinal) || f.Code.Contains('$') || f.Code.Contains('€') => NumberKind.Currency, FormatCategory.Date => NumberKind.Date,
            FormatCategory.Time => NumberKind.Time, _ => f.IsDate ? NumberKind.Date : NumberKind.Number,
        };
    }

    private void Number(double v, int style)
    {
        var kind = KindOf(style);
        // what is no date for either program stays a number
        if (kind == NumberKind.Date && (v < 1 && !_s.Workbook.Date1904 || v < 0 || v >= 2958466)) kind = NumberKind.Number;
        if (kind == NumberKind.Time && (v < 0 || v > 1e7)) kind = NumberKind.Number;
        switch (kind)
        {
            case NumberKind.Date:
            {
                var date1904 = _s.Workbook.Date1904;
                // before March 1900 Excel is one day off
                var days = date1904 ? v + 1462 : v is >= 1 and < 60 ? v + 1 : v;
                if (days - Math.Floor(days) > 1 - 1e-9) days = Math.Ceiling(days);
                var date = DateTime.FromOADate(Math.Floor(days));
                var ticks = (long)Math.Round((days - Math.Floor(days)) * TimeSpan.TicksPerDay / 100) * 100;
                _to.Raw(" office:value-type=\"date\" office:date-value=\""u8).Raw(!date1904 && Math.Floor(v) == 60 ? "1900-02-29" : date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
                if (ticks > 0) _to.Raw(new TimeSpan(ticks).ToString(ticks % TimeSpan.TicksPerSecond == 0 ? "'T'hh':'mm':'ss" : "'T'hh':'mm':'ss'.'FFFFFFF", CultureInfo.InvariantCulture));
                _to.Raw("\" calcext:value-type=\"date\""u8);
                return;
            }
            case NumberKind.Time:
            {
                var ticks = (long)Math.Round(v * TimeSpan.TicksPerDay / 10) * 10;
                var t = new TimeSpan(ticks);
                _to.Raw(" office:value-type=\"time\" office:time-value=\"PT"u8).Int((int)Math.Floor(t.TotalHours)).Raw("H"u8).Raw(t.Minutes.ToString("00", CultureInfo.InvariantCulture)).Raw("M"u8)
                    .Raw((t.Seconds + ticks % TimeSpan.TicksPerSecond / (double)TimeSpan.TicksPerSecond).ToString("00.#######", CultureInfo.InvariantCulture)).Raw("S\" calcext:value-type=\"time\""u8);
                return;
            }
        }
        _to.Raw(kind switch { NumberKind.Percent => " office:value-type=\"percentage\" office:value=\""u8, NumberKind.Currency => " office:value-type=\"currency\" office:value=\""u8, _ => " office:value-type=\"float\" office:value=\""u8 }).Number(v)
            .Raw(kind switch { NumberKind.Percent => "\" calcext:value-type=\"percentage\""u8, NumberKind.Currency => "\" calcext:value-type=\"currency\""u8, _ => "\" calcext:value-type=\"float\""u8 });
    }

    private void Open(Hyperlink? link)
    {
        if (link is null) return;
        var address = link.Target ?? "";
        if (link.Location is { Length: > 0 } place) address += "#" + Place(place);
        _to.Raw("<text:a xlink:href=\""u8).Raw(XmlText.Attr(address)).Raw("\" xlink:type=\"simple\""u8);
        if (link.Tooltip is { Length: > 0 } tip) _to.Raw($" office:title=\"{XmlText.Attr(tip)}\"");
        _to.Raw(">"u8);
    }

    /// <summary>"'My sheet'!A5" → "'My sheet'.A5"; a name stays.</summary>
    internal static string Place(string place) => place.LastIndexOf('!') is > 0 and var mark ? place[..mark] + "." + place[(mark + 1)..].Replace("$", "") : place;

    private readonly StringBuilder _letters = new();

    /// <summary>Letters with their blanks as elements where a reader would drop them.</summary>
    private void Letters(ReadOnlySpan<char> text, bool start)
    {
        if (!text.ContainsAny("\t\r") && text.IndexOf("  ") < 0 && (text.IsEmpty || !(start && text[0] == ' ') && text[^1] != ' '))
        {
            if (text.ContainsAny("<>&") || text.ContainsAnyInRange('\0', '\u001F')) _to.Raw(XmlText.Content(text.ToString()));
            else _to.Raw(text);
            return;
        }
        _letters.Clear();
        OdfXml.AppendText(_letters, text, ref start);
        _to.Raw(_letters.ToString());
    }

    private void Text(int row, int column, string text, RichText? rich, int style, Hyperlink? link)
    {
        if (rich is null)
        {
            foreach (var line in text.AsSpan().Split('\n'))
            {
                _to.Raw("<text:p>"u8);
                Open(link);
                Letters(text.AsSpan()[line].TrimEnd('\r'), true);
                if (link is not null) _to.Raw("</text:a>"u8);
                _to.Raw("</text:p>"u8);
            }
            return;
        }
        var font = _s.Workbook.Styles[style].Font;
        Pieces(rich, f => _book.Styles.OfPiece(f, font), link);
    }

    /// <summary>Text with several looks as paragraphs.</summary>
    private void Pieces(RichText rich, Func<CellFont?, string> style, Hyperlink? link)
    {
        _to.Raw("<text:p>"u8);
        Open(link);
        var start = true;
        foreach (var run in rich.Runs)
        {
            var name = style(run.Font);
            var first = true;
            foreach (var line in run.Text.AsSpan().Split('\n'))
            {
                if (!first)
                {
                    if (link is not null) _to.Raw("</text:a>"u8);
                    _to.Raw("</text:p><text:p>"u8);
                    Open(link);
                    start = true;
                }
                first = false;
                var piece = run.Text.AsSpan()[line].TrimEnd('\r');
                if (piece.IsEmpty) continue;
                if (name.Length > 0) _to.Raw("<text:span text:style-name=\""u8).Raw(name).Raw("\">"u8);
                Letters(piece, start);
                if (name.Length > 0) _to.Raw("</text:span>"u8);
                start = false;
            }
        }
        if (link is not null) _to.Raw("</text:a>"u8);
        _to.Raw("</text:p>"u8);
    }

    // ───────────── notes ─────────────

    private void Marks(int row, int column)
    {
        if (_notes.TryGetValue((row, column), out var note)) Note(note);
        if (_shapes.TryGetValue((row, column), out var shapes)) _to.Raw(shapes);
    }

    private void Note(CellNote note)
    {
        var place = "";
        if (note.Anchor.Count == 8)
        {
            var a = note.Anchor.Span;
            double left = _s.ColumnLeft(a[0]) + a[1], top = _s.RowTop(a[2]) + a[3], right = _s.ColumnLeft(a[4]) + a[5], bottom = _s.RowTop(a[6]) + a[7];
            if (right > left && bottom > top) place = $" svg:x=\"{OdfUnits.Pt(left * 0.75)}\" svg:y=\"{OdfUnits.Pt(top * 0.75)}\" svg:width=\"{OdfUnits.Pt((right - left) * 0.75)}\" svg:height=\"{OdfUnits.Pt((bottom - top) * 0.75)}\"";
        }
        var thread = note.IsConversation ? _s.ThreadAt(note.Cell.Row, note.Cell.Column) : [];
        var author = thread.Count > 0 ? thread[0].Author : note.Author;
        _to.Raw($"<office:annotation{(note.Visible ? " office:display=\"true\"" : "")}{place}>{(author.Length > 0 ? $"<dc:creator>{XmlText.Content(author)}</dc:creator>" : "")}{(thread.Count > 0 && thread[0].Time is { } time ? $"<dc:date>{time.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture)}</dc:date>" : "")}");
        if (thread.Count > 0)
        {
            // answers become part of the text
            if (thread.Count > 1) _book.Losses.Add(LossKind.CommentReplies);
            for (var i = 0; i < thread.Count; i++)
                foreach (var line in ((i == 0 ? "" : thread[i].Author + ": ") + thread[i].Text).Split('\n'))
                {
                    _to.Raw("<text:p>"u8);
                    Letters(line, true);
                    _to.Raw("</text:p>"u8);
                }
        }
        else Pieces(note.Text, f => _book.Styles.OfPiece(f, CellFont.Default with { Size = 0 }), null);
        _to.Raw("</office:annotation>"u8);
    }
}

file static class Ranges
{
    /// <summary>In its first row the first cell of an area says how large it is.</summary>
    public static bool Check(this CellRange r, int row) => r.Top == row;
}
