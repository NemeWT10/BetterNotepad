namespace BetterNotepad.Sheet.Pivots;

/// <summary>What a cell of a report gets.</summary>
internal struct PivotGridCell
{
    public CellValue Value;
    /// <summary>A number format with its number in the file when it is a built-in one; null = General.</summary>
    public string? Format;
    public int? FormatId;
    /// <summary>Labels of the compact form stand on the left, as far in as their level.</summary>
    public bool Left;
    public int Indent;
    /// <summary>With merged labels names stand in the middle, those of items also from top to bottom.</summary>
    public bool Center, Middle;
    public readonly CellAlignment Alignment => Center ? Middle ? Both : Middling : Left ? Indent == 0 ? Lefts : Lefts with { Indent = Indent } : CellAlignment.Default;
    private static readonly CellAlignment Lefts = new() { Horizontal = HorizontalAlign.Left }, Middling = new() { Horizontal = HorizontalAlign.Center }, Both = new() { Horizontal = HorizontalAlign.Center, Vertical = VerticalAlign.Center, Wrap = true };
    /// <summary>An arrow with a filter list belongs to the cell.</summary>
    public bool Button;
    /// <summary>The cell belongs to the report although it holds nothing.</summary>
    public bool Exists;
}

/// <summary>The cells of a report as Excel fills them: labels, names, values with their formats.</summary>
internal sealed class PivotGrid
{
    /// <summary>Without the page filters; rows first.</summary>
    public required PivotGridCell[,] Cells { get; init; }
    public int Height => Cells.GetLength(0);
    public int Width => Cells.GetLength(1);
    /// <summary>Name and chosen item of the page filters, by the row and column of the block above the table.</summary>
    public required List<(int Row, int Column, PivotGridCell Cell)> Pages { get; init; }

    /// <summary>Merged labels, by rows and columns of <see cref="Cells"/>.</summary>
    public required List<CellRange> Merges { get; init; }

    /// <summary>The size of a report without any field: Excel keeps this much for its picture.</summary>
    public const int EmptyRows = 18, EmptyColumns = 3;

    public static PivotGrid Of(PivotResult r) => new Maker(r).Make();

    private sealed class Maker(PivotResult r)
    {
        private readonly PivotTable _t = r.Table;
        private readonly PivotLines _l = r.Lines;
        private readonly PivotWords _words = r.Table.Cache.Words;
        private PivotGridCell[,] _cells = new PivotGridCell[0, 0];

        private bool HasValues => _t.ValueFields.Count > 0;

        public PivotGrid Make()
        {
            var fields = _t.RowFields.Count + _t.ColumnFields.Count + _t.ValueFields.Count;
            if (fields == 0) _cells = _t.PageFields.Count > 0 ? new PivotGridCell[1, 1] : new PivotGridCell[EmptyRows, EmptyColumns];
            else
            {
                _cells = new PivotGridCell[_l.HeaderRows + (HasValues || _t.RowFields.Count > 0 ? _l.Rows.Count : 0), Math.Max(1, _l.LabelColumns + (HasValues || _t.ColumnFields.Count > 0 ? _l.Columns.Count : 0))];
                Header();
                Columns();
                Rows();
                if (HasValues) Values();
                if (_t.Options.MergeLabels) Merge();
            }
            return new PivotGrid { Cells = _cells, Pages = Pages(), Merges = _merges };
        }

        private readonly List<CellRange> _merges = [];

        /// <summary>"Merge and center cells with labels": an outer item over all lines of its group, totals over the rest of the labels.</summary>
        private void Merge()
        {
            for (var row = 0; row < _cells.GetLength(0); row++)
                for (var column = 0; column < _cells.GetLength(1); column++)
                {
                    if (row >= _l.HeaderRows && (column >= _l.LabelColumns || _t.Form == PivotForm.Compact)) continue;
                    ref var c = ref _cells[row, column];
                    (c.Center, c.Left, c.Indent) = (true, false, 0);
                    c.Middle = !c.Value.IsEmpty && !c.Button && (row >= _l.HeaderRows ? _t.Form == PivotForm.Tabular : column >= _l.LabelColumns);
                }
            for (var i = 0; i < _l.Columns.Count && _t.ColumnFields.Count > 0; i++)
            {
                var l = _l.Columns[i];
                var column = _l.LabelColumns + i;
                if (l.Kind is PivotLineKind.GrandTotal or PivotLineKind.Subtotal) Add(_l.FirstHeaderRow + l.Level, column, _l.HeaderRows - 1, column);
                else
                    for (var k = l.Repeats; k < l.Level; k++) Add(_l.FirstHeaderRow + k, column, _l.FirstHeaderRow + k, _l.LabelColumns + End(_l.Columns, i, k));
            }
            for (var i = 0; i < _l.Rows.Count && _t.RowFields.Count > 0 && _t.Form == PivotForm.Tabular; i++)
            {
                var l = _l.Rows[i];
                var row = _l.HeaderRows + i;
                if (l.Kind is PivotLineKind.GrandTotal or PivotLineKind.Subtotal) Add(row, PivotEngine.LabelPlace(_t, l.Level).Column, row, _l.LabelColumns - 1);
                else if (l.Kind == PivotLineKind.Item)
                    for (var k = l.Repeats; k < l.Level; k++)
                        if (PivotEngine.LabelPlace(_t, k).Column is var at && PivotEngine.LabelPlace(_t, k + 1).Column > at) Add(row, at, _l.HeaderRows + End(_l.Rows, i, k), at);
            }

            void Add(int top, int left, int bottom, int right)
            {
                if (bottom > top || right > left) _merges.Add(new CellRange(top, left, bottom, right));
            }

            // the last line of the group that repeats the item at a level
            static int End(IReadOnlyList<PivotLine> lines, int from, int level)
            {
                var i = from;
                while (i + 1 < lines.Count && lines[i + 1].Repeats > level && (lines[i + 1].Kind != PivotLineKind.Subtotal || lines[i + 1].Level > level)) i++;
                return i;
            }
        }

        private void Text(int row, int column, string text, bool button = false)
        {
            if (row >= _cells.GetLength(0) || column >= _cells.GetLength(1)) return; // everything is filtered away
            ref var c = ref _cells[row, column];
            (c.Value, c.Button, c.Exists) = (CellValue.Of(text), button, true);
        }

        /// <summary>Labels have the format of their field, also those that are texts.</summary>
        private void Format(int row, int column, int field)
        {
            if (field == PivotTable.Values || _t.Fields[field] is not { NumberFormat: { } code } f || code == "General" || row >= _cells.GetLength(0) || column >= _cells.GetLength(1)) return;
            (_cells[row, column].Format, _cells[row, column].FormatId) = (code, f.FormatId);
        }

        // ───────────── names ─────────────

        private bool SeveralValues => _t.ValueFields.Count > 1;

        private void Header()
        {
            var last = _l.HeaderRows - 1;
            // one value field: its name stands in the corner, or over its values when there is nothing on the columns
            if (_t.ValueFields.Count == 1)
                if (_t.ColumnFields.Count == 0) Text(last, _l.LabelColumns, _t.ValueFields[0].Name);
                // without fields on the rows it is the name of the only line
                else if (_t.RowFields.Count == 0) Text(_l.HeaderRows, 0, _t.ValueFields[0].Name);
                else Text(0, 0, _t.ValueFields[0].Name, true);
            if (_t.Options.ShowHeaders)
            {
                if (_t.ColumnFields.Count > 0 && _l.FirstHeaderRow > 0)
                    if (_t.Form == PivotForm.Compact && _t.ColumnFields.IndexOf(f => f != PivotTable.Values) >= 0) Text(0, _l.LabelColumns, _t.Options.ColumnCaption ?? _words.ColumnLabels, true);
                    else
                        for (var k = 0; k < Math.Min(_t.ColumnFields.Count, _l.Columns.Count); k++) Text(0, _l.LabelColumns + k, _t.NameOf(_t.ColumnFields[k]), true);
                var column = -1;
                for (var k = 0; k < _t.RowFields.Count; k++)
                {
                    var at = PivotEngine.LabelPlace(_t, k).Column;
                    if (at == column) continue;
                    column = at;
                    var name = at == 0 && _t.Form == PivotForm.Compact && _t.RowFields.IndexOf(f => f != PivotTable.Values) >= 0 ? _t.Options.RowCaption ?? _words.RowLabels : _t.NameOf(_t.RowFields[k]);
                    Text(last, at, name, true);
                }
            }
        }

        private string Total(PivotLine l) => SeveralValues && (_t.RowFields.IndexOf(f => f == PivotTable.Values) >= 0 == _isRow) ? string.Format(_words.TotalOf, _t.ValueFields[l.Value].Name) : _t.Options.GrandTotalCaption ?? _words.GrandTotal;

        private bool _isRow;

        private string Subtotal(PivotLine l, Seq<int> axis)
        {
            var item = l.Items[^1];
            var f = _t.Fields[item.Field];
            var name = _t.ItemText(item.Field, item.Item);
            var values = axis.IndexOf(x => x == PivotTable.Values);
            // a subtotal for each value field when the values stand further in
            if (values > l.Level && SeveralValues) return name + " " + (l.Function is { } own ? _words.ValueName(own, _t.NameOf(_t.ValueFields[l.Value].Field)) : _t.ValueFields[l.Value].Name);
            if (l.Function is { } function) return name + " " + _words.FunctionTotals[(int)function];
            return f.SubtotalCaption ?? string.Format(_words.SubtotalOf, name);
        }

        private void Item(int row, int column, PivotCoordinate at)
        {
            if (at.Field == PivotTable.Values)
            {
                Text(row, column, _t.ValueFields[at.Item].Name);
                return;
            }
            Format(row, column, at.Field);
            ref var c = ref _cells[row, column];
            c.Exists = true;
            var f = _t.Fields[at.Field];
            var v = _t.Cache.Items(at.Field)[at.Item];
            if (f.Items[f.IndexOf(at.Item)].Caption is { } own) c.Value = CellValue.Of(own);
            else if (v.IsNumeric)
            {
                c.Value = v.Cell;
                // dates of a column without a format are still dates
                if (v.Kind == PivotValueKind.Date && c.Format is null) (c.Format, c.FormatId) = (NumberFormats.BuiltIn(14, SheetCulture.English), 14);
            }
            else c.Value = v.Kind == PivotValueKind.Text ? v.Cell : CellValue.Of(_t.ItemText(at.Field, at.Item));
        }

        // ───────────── labels ─────────────

        private void Columns()
        {
            _isRow = false;
            if (_t.ColumnFields.Count == 0) return;
            for (var i = 0; i < _l.Columns.Count; i++)
            {
                var l = _l.Columns[i];
                var column = _l.LabelColumns + i;
                if (l.Kind == PivotLineKind.GrandTotal)
                {
                    Text(_l.FirstHeaderRow, column, Total(l));
                    Format(_l.FirstHeaderRow, column, _t.ColumnFields[0]);
                }
                else if (l.Kind == PivotLineKind.Subtotal)
                {
                    Text(_l.FirstHeaderRow + l.Level, column, Subtotal(l, _t.ColumnFields));
                    Format(_l.FirstHeaderRow + l.Level, column, _t.ColumnFields[l.Level]);
                }
                else
                {
                    var path = l.Path(_t.ColumnFields);
                    for (var k = l.Repeats; k < path.Count; k++) Item(_l.FirstHeaderRow + k, column, path[k]);
                }
            }
        }

        private void Rows()
        {
            _isRow = true;
            if (_t.RowFields.Count == 0) return;
            for (var i = 0; i < _l.Rows.Count; i++)
            {
                var l = _l.Rows[i];
                var row = _l.HeaderRows + i;
                if (l.Kind == PivotLineKind.Blank)
                {
                    var (at, further) = PivotEngine.LabelPlace(_t, l.Level);
                    Align(row, at, further);
                    continue;
                }
                if (l.Kind == PivotLineKind.GrandTotal)
                {
                    Text(row, 0, Total(l));
                    Format(row, 0, _t.RowFields[0]);
                    Align(row, 0, 0);
                    continue;
                }
                var path = l.Path(_t.RowFields);
                for (var k = 0; k < path.Count; k++)
                {
                    var (column, indent) = PivotEngine.LabelPlace(_t, k);
                    if (l.Kind == PivotLineKind.Subtotal && k == l.Level)
                    {
                        Text(row, column, Subtotal(l, _t.RowFields));
                        Format(row, column, _t.RowFields[k]);
                        Align(row, column, indent);
                    }
                    else if (path[k] is { Field: >= 0, Item: < 0 }) continue;
                    else if (k >= l.Repeats || (path[k].Field != PivotTable.Values && path[k].Item >= 0 && _t.Fields[path[k].Field].RepeatLabels && column < PivotEngine.LabelPlace(_t, l.Level).Column))
                    {
                        Item(row, column, path[k]);
                        // names of values with no field beside them stand as they are
                        if (path[k].Field != PivotTable.Values || _t.OutlineValues || _t.RowFields.Count > 1) Align(row, column, indent);
                    }
                }
            }
        }

        private void Align(int row, int column, int indent)
        {
            if (_t.Form != PivotForm.Compact || row >= _cells.GetLength(0) || column >= _cells.GetLength(1)) return;
            (_cells[row, column].Left, _cells[row, column].Indent) = (true, indent);
        }

        // ───────────── values ─────────────

        private void Values()
        {
            var valuesInRows = _t.RowFields.IndexOf(f => f == PivotTable.Values) >= 0;
            for (var i = 0; i < _l.Rows.Count; i++)
                for (var k = 0; k < _l.Columns.Count; k++)
                {
                    PivotLine row = _l.Rows[i], column = _l.Columns[k];
                    ref var c = ref _cells[_l.HeaderRows + i, _l.LabelColumns + k];
                    var index = valuesInRows ? row.Value : column.Value;
                    var v = _t.ValueFields[index];
                    if (v.NumberFormat is { } code && code != "General") (c.Format, c.FormatId) = (code, v.FormatId);
                    c.Exists = true;
                    if (!PivotAnswers.ShowsValues(_t, row, true) || !PivotAnswers.ShowsValues(_t, column, false)) continue;
                    c.Value = Shown(PivotShow.Value(r, i, k, index));
                }
        }

        private CellValue Shown(CellValue v)
        {
            var o = _t.Options;
            if (v.IsEmpty) return !o.ShowEmptyText ? CellValue.Of(0.0) : o.EmptyText is { Length: > 0 } text ? Typed(text) : default;
            return v.IsError && o.ShowErrorText ? o.ErrorText is { Length: > 0 } error ? Typed(error) : default : v;
        }

        /// <summary>A text for empty cells that is a number becomes one.</summary>
        private static CellValue Typed(string text) => CellValue.Of(text);

        // ───────────── page filters ─────────────

        private List<(int, int, PivotGridCell)> Pages()
        {
            var list = new List<(int, int, PivotGridCell)>();
            for (var i = 0; i < _t.PageFields.Count; i++)
            {
                var p = _t.PageFields[i];
                var (row, column) = _t.Options.PageOverThenDown ? (i / _l.PageColumns, i % _l.PageColumns) : (i % _l.PageRows, i / _l.PageRows);
                list.Add((row, column * 3, new PivotGridCell { Value = CellValue.Of(_t.NameOf(p.Field)), Button = true, Exists = true }));
                var cell = new PivotGridCell { Exists = true };
                var f = _t.Fields[p.Field];
                if (p.Item >= 0)
                {
                    var v = _t.Cache.Items(p.Field)[p.Item];
                    cell.Value = v.IsNumeric && f.Items[f.IndexOf(p.Item)].Caption is null ? v.Cell : CellValue.Of(_t.ItemText(p.Field, p.Item));
                    cell.Left = v.IsNumeric;
                    if (v.IsNumeric && f.NumberFormat is { } code && code != "General") (cell.Format, cell.FormatId) = (code, f.FormatId);
                }
                else cell.Value = CellValue.Of(f.SeveralPageItems && f.HasHidden ? _words.Several : _words.All);
                list.Add((row, column * 3 + 1, cell));
            }
            return list;
        }
    }
}
