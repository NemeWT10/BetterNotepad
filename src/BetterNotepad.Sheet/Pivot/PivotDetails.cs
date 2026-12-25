using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.Sheet;

/// <summary>From a report to its data: details of a value, a sheet for each item of a page filter, typing into labels.</summary>
public sealed partial class WorkbookEditor
{
    /// <summary>The rows of the source behind a value, as a table on a new sheet (a double click on the value).</summary>
    public Worksheet ShowPivotDetails(Worksheet s, int row, int column)
    {
        if (s.PivotAreaAt(row, column)?.State?.Value is not { } known) throw new PivotException(PivotRefusal.NoDetails);
        var (_, at, state) = Find(known.Table);
        var t = state.Table;
        var cell = s.PivotCellAt(row, column);
        if (cell?.Kind != PivotCellKind.Value || cell.Row?.Kind == PivotLineKind.Blank || !t.Options.AllowDetails) throw new PivotException(PivotRefusal.NoDetails, name: t.Name);
        if (!t.Cache.HasRecords) throw new PivotException(PivotRefusal.NoRecords, name: t.Name);
        foreach (var c in ((IEnumerable<PivotCoordinate>?)cell.Row?.Items ?? []).Concat((IEnumerable<PivotCoordinate>?)cell.Column?.Items ?? []))
            if (t.Cache.CalculatedItems.IndexOf(x => x.Field == c.Field && x.Item == c.Item) >= 0) throw new PivotException(PivotRefusal.NoDetails, name: t.ItemText(c.Field, c.Item));
        var result = PivotEngine.Compute(t);
        var area = s.Pivots[at];
        int r = row - area.Range.Top - area.PageRows - state.Lines.HeaderRows, k = column - area.Range.Left - state.Lines.LabelColumns;
        if ((uint)r >= (uint)result.RowNodes.Length || (uint)k >= (uint)result.ColumnNodes.Length) throw new PivotException(PivotRefusal.NoDetails, name: t.Name);
        var records = result.Cube.RecordsOf(result.RowNodes[r], result.ColumnNodes[k]).ToArray();
        if (records.Length == 0) throw new PivotException(PivotRefusal.NoDetails, name: t.Name);
        if (records.Length >= CellRef.MaxRows) throw new PivotException(PivotRefusal.OutOfSheet, name: t.Name);

        Worksheet made = null!;
        Edit("Edit.PivotDetails", null, () =>
        {
            made = AddSheet(s.Index);
            var day = _book.Styles.Add(PivotFormats.With(_book.Styles[0], _book.FormatCode(14), 14));
            var time = _book.Styles.Add(PivotFormats.With(_book.Styles[0], _book.FormatCode(22), 22));
            var fields = Enumerable.Range(0, t.Cache.Fields.Count).Where(f => t.Cache.Fields[f].Column >= 0).ToArray();
            var columns = fields.Select(f => t.Cache.Records!.Columns[t.Cache.Fields[f].Column]).ToArray();
            for (var c = 0; c < fields.Length; c++) Put(made, 0, CellOf(made, c, 0, CellValue.Of(t.Cache.Fields[fields[c]].Name)));
            for (var i = 0; i < records.Length; i++)
                for (var c = 0; c < columns.Length; c++)
                {
                    var v = columns[c][records[i]];
                    if (v.Kind != PivotValueKind.Blank) Put(made, i + 1, CellOf(made, c, v.Kind != PivotValueKind.Date ? 0 : v.Number == Math.Floor(v.Number) ? day : time, v.Cell));
                }
            var range = new CellRange(0, 0, records.Length, fields.Length - 1);
            CreateTable(made, range, true);
            FitPivotColumns(made, range);
        });
        return made;
    }

    /// <summary>"Show Report Filter Pages": a sheet with a copy of the pivot table for each item of a page filter.</summary>
    public IReadOnlyList<Worksheet> ShowPivotPages(PivotTable table, int field)
    {
        var (s, i, state) = Find(table);
        var t = state.Table;
        if (t.PageFields.IndexOf(p => p.Field == field) < 0) throw new PivotException(PivotRefusal.NothingToDo, name: t.Name);
        if (!t.Cache.HasRecords) throw new PivotException(PivotRefusal.NoRecords, name: t.Name);
        var items = t.ItemsOf(field).Where(x => x is { Shown: true, Missing: false }).ToArray();
        if (items.Length == 0) throw new PivotException(PivotRefusal.NothingToDo, name: t.Name);
        var made = new List<Worksheet>();
        var corner = new CellRef(s.Pivots[i].Range.Top + s.Pivots[i].PageRows, s.Pivots[i].Range.Left);
        Edit("Edit.PivotPages", null, () =>
        {
            foreach (var item in items)
            {
                var sheet = AddSheet(s.Index, SheetNameFor(item.Text));
                var copy = t with { Key = _book.NewPivotKey(), Name = FreePivotName(sheet) };
                AddPivot(copy.SelectPage(field, item.Item), sheet, corner, null);
                // a slicer of the page field itself would undo the choice
                if (!t.KeepsItems(field)) ShareFilters(t.Key, copy.Key);
                made.Add(sheet);
            }
        });
        return made;
    }

    /// <summary>A free sheet name as near to a text as it can be.</summary>
    private string SheetNameFor(string text)
    {
        var name = string.Concat(text.Select(c => c is ':' or '\\' or '/' or '?' or '*' or '[' or ']' || char.IsControl(c) ? '_' : c)).Trim().Trim('\'');
        if (name.Length > 31) name = name[..31];
        if (name.Length > 0 && CheckSheetName(name) is null) return name;
        if (name.Length == 0) return FreeSheetName();
        for (var n = 2;; n++)
        {
            var next = $"{name[..Math.Min(name.Length, 26)]} ({n})";
            if (CheckSheetName(next) is null) return next;
        }
    }

    /// <summary>
    /// Typing into a cell of a report: another name for an item, a field, a value field or the totals; the name of another item puts
    /// that one here; a page filter takes the name of an item. Values cannot be typed.
    /// </summary>
    public void TypeInPivot(Worksheet s, int row, int column, string text)
    {
        if (s.PivotAreaAt(row, column)?.State?.Value is not { } known || s.PivotCellAt(row, column) is not { } cell) throw new PivotException(PivotRefusal.CellNotEditable);
        var t = known.Table;
        var refused = new PivotException(PivotRefusal.CellNotEditable, name: t.Name);
        if (text == s.Text(row, column).Text) return;
        if (cell.Kind is PivotCellKind.Empty or PivotCellKind.Value) throw refused;
        if (string.IsNullOrWhiteSpace(text) || text.Length > 255) throw new PivotException(PivotRefusal.NameInvalid, name: text);
        var line = cell.Row ?? cell.Column;
        SetPivot(cell.Kind switch
        {
            PivotCellKind.PageValue => Page(),
            PivotCellKind.PageLabel => Named(cell.Field),
            PivotCellKind.ValueHeader => Value(cell.Value),
            PivotCellKind.RowHeader or PivotCellKind.ColumnHeader => Header(),
            _ when line?.Kind == PivotLineKind.GrandTotal => Total(),
            _ when line?.Kind == PivotLineKind.Subtotal && cell.Field == line.Items[^1].Field && cell.Expanded is null && !IsLabel() => Subtotal(),
            _ => Item(),
        });

        PivotTable Page()
        {
            if (Same(text, t.Cache.Words.All)) return t.SelectPage(cell.Field, -1);
            var found = t.ItemsOf(cell.Field).Where(x => Same(x.Text, text)).ToArray();
            return found.Length > 0 ? t.SelectPage(cell.Field, found[0].Item) : throw new PivotException(PivotRefusal.NameInvalid, name: text);
        }

        PivotTable Named(int field)
        {
            if (field < 0) return t with { Options = t.Options with { ValuesCaption = text } };
            CheckFieldName(t, text, field);
            if (t.ValueFields.IndexOf(v => Same(v.Name, text)) >= 0) throw new PivotException(PivotRefusal.NameTaken, name: text);
            return t.With(field, f => f with { Caption = text == t.Cache.Fields[field].Name ? null : text });
        }

        PivotTable Header() => t.Form != PivotForm.Compact ? Named(cell.Field)
            : t with { Options = cell.Kind == PivotCellKind.RowHeader ? t.Options with { RowCaption = text } : t.Options with { ColumnCaption = text } };

        PivotTable Value(int index)
        {
            if (index < 0) return Named(PivotTable.Values);
            // over several values stands their name, over totals "Total Sum of …"
            if (line?.Kind is PivotLineKind.GrandTotal or PivotLineKind.Subtotal && s.Text(row, column).Text != t.ValueFields[index].Name) throw refused;
            for (var i = 0; i < t.Fields.Count; i++)
                if (Same(t.NameOf(i), text)) throw new PivotException(PivotRefusal.NameTaken, name: text);
            if (Enumerable.Range(0, t.ValueFields.Count).Any(i => i != index && Same(t.ValueFields[i].Name, text))) throw new PivotException(PivotRefusal.NameTaken, name: text);
            return t.WithValue(index, v => v with { Name = text });
        }

        PivotTable Total() => t.ValueFields.Count > 1 && s.Text(row, column).Text != (t.Options.GrandTotalCaption ?? t.Cache.Words.GrandTotal) ? throw refused : t with { Options = t.Options with { GrandTotalCaption = text } };

        // a name for the automatic or only subtotal of this field; with several functions each has its own
        PivotTable Subtotal() => line!.Function is not null || line.Value >= 0 && t.ValueFields.Count > 1 ? throw refused : t.With(cell.Field, f => f with { SubtotalCaption = text });

        bool IsLabel() => s.Text(row, column).Text == t.ItemText(cell.Field, cell.Item);

        PivotTable Item()
        {
            if (cell.Field < 0) throw refused;
            var f = t.Fields[cell.Field];
            int from = f.IndexOf(cell.Item);
            if (from < 0) throw refused;
            for (var i = 0; i < f.Items.Count; i++)
                if (i != from && Same(t.ItemText(cell.Field, f.Items[i].Item), text)) return t.MoveItem(cell.Field, f.Items[i].Item, from);
            var plain = PivotTexts.Of(t.Cache.Items(cell.Field)[cell.Item], t.Cache.Region, f.NumberFormat);
            return t.With(cell.Field, x => x with { Items = x.Items.SetAt(from, x.Items[from] with { Caption = text == plain ? null : text }) });
        }
    }
}
