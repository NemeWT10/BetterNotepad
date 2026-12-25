using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

/// <summary>Tables: making, growing, totals, style, back to a range; pictures and other drawings.</summary>
public sealed partial class WorkbookEditor
{
    private void ReplaceTable(Worksheet s, SheetTable old, SheetTable now)
    {
        var i = s.Tables.IndexOf(t => t.Id == old.Id);
        if (i < 0) return;
        var before = s.Tables[i];
        SetTables(s, s.Tables.SetAt(i, now));
        // formulas that name it read other cells now
        if ((before.Range, before.HasHeader, before.HasTotals) != (now.Range, now.HasHeader, now.HasTotals)) RecalculateUsers(now.Name);
    }

    /// <summary>The table a formula belongs to that is typed into a cell: the one it stands in, or the one that grows over the cell by it.</summary>
    private static SheetTable? TableFor(Worksheet s, int row, int column)
    {
        if (s.TableAt(row, column) is { } own) return own;
        foreach (var t in s.Tables)
            if (column == t.Range.Right + 1 && row >= t.Body.Top && row <= t.Body.Bottom || !t.HasTotals && row == t.Range.Bottom + 1 && column >= t.Range.Left && column <= t.Range.Right) return t;
        return null;
    }

    internal string FreeTableName(string word, IEnumerable<SheetTable>? more = null)
    {
        var names = _book.Sheets.SelectMany(x => (IEnumerable<SheetTable>)x.Tables).Concat(more ?? []).Select(t => t.Name).Concat(((IEnumerable<DefinedName>)_book.Names).Select(n => n.Name)).ToHashSet(StringComparer.OrdinalIgnoreCase);
        for (var i = 1;; i++)
            if (!names.Contains(word + i)) return word + i;
    }

    /// <summary>Makes a table of a range (one cell: the block around it). Without a header a row for it is put in.</summary>
    public SheetTable CreateTable(Worksheet s, CellRange range, bool hasHeader, string? style = null)
    {
        SheetTable table = null!;
        Edit("Edit.CreateTable", s, () =>
        {
            if (range.IsSingle) range = CurrentRegion(s, range.Top, range.Left);
            range = Limit(s, range);
            KeepPivots(s, range);
            foreach (var t in s.Tables)
                if (t.Range.Intersects(range)) throw new SheetEditException(EditError.Table);
            foreach (var a in s.Arrays)
                if (a.Intersects(range) && !a.IsSingle) throw new SheetEditException(EditError.ArrayPart);
            if (s.Merges.IndexOf(m => m.Intersects(range)) >= 0) SetMerges(s, s.Merges.Where(m => !m.Intersects(range)));
            if (s.Filter is { } f && f.Range.Intersects(range)) ToggleFilter(s, f.Range);
            if (!hasHeader)
            {
                InsertCells(s, range with { Bottom = range.Top }, down: true);
                range = range with { Bottom = range.Bottom + 1 };
            }
            if (range.Rows == 1) range = range with { Bottom = range.Bottom + 1 };
            var word = _book.Culture.PolishTerms ? "Kolumna" : "Column";
            var columns = new List<TableColumn>();
            for (var c = range.Left; c <= range.Right; c++)
            {
                // headers are texts, all different
                var name = hasHeader ? HeaderText(s, range.Top, c) : "";
                if (name.Length == 0) name = columns.Exists(x => string.Equals(x.Name, word + (columns.Count + 1), StringComparison.OrdinalIgnoreCase)) ? FreeColumnName(columns, word) : word + (columns.Count + 1);
                var free = name;
                for (var i = 2; columns.Exists(x => string.Equals(x.Name, free, StringComparison.OrdinalIgnoreCase)); i++) free = name + i;
                columns.Add(new TableColumn(columns.Count + 1, free));
                if (s.Value(range.Top, c) is not { Kind: ValueKind.Text } v || v.Text != free || s.HasFormula(range.Top, c)) Put(s, range.Top, CellOf(s, c, CellAt(s, range.Top, c).Style, CellValue.Of(free)));
            }
            var id = _book.Sheets.SelectMany(x => (IEnumerable<SheetTable>)x.Tables).Select(t => t.Id).DefaultIfEmpty(0).Max() + 1;
            for (var i = 0; i < columns.Count; i++) columns[i] = columns[i] with { Formula = SharedFormula(s, range with { Top = range.Top + 1 }, range.Left + i) };
            table = new SheetTable(id, FreeTableName(_book.Culture.PolishTerms ? "Tabela" : "Table"), range, Seq<TableColumn>.Of(columns)) { StyleName = style ?? _book.Styles.DefaultTableStyle, Filter = new AutoFilter(range) };
            SetTables(s, s.Tables.Add(table));
        });
        return table;
    }

    /// <summary>Style name and the switches for stripes and first / last column.</summary>
    public void SetTableLook(Worksheet s, SheetTable table, string? style, bool rowStripes, bool columnStripes, bool firstColumn, bool lastColumn) => Edit("Edit.TableStyle", s, () =>
        ReplaceTable(s, table, table with { StyleName = style, RowStripes = rowStripes, ColumnStripes = columnStripes, FirstColumn = firstColumn, LastColumn = lastColumn }));

    public void RenameTable(Worksheet s, SheetTable table, string name) => Edit("Edit.RenameTable", s, () =>
    {
        if (!IsValidName(name)) throw new SheetEditException(EditError.InvalidName);
        if (_book.Table(name, out _) is { } other && other.Id != table.Id || _book.Name(name) is not null) throw new SheetEditException(EditError.NameTaken);
        var change = new RenameTable(table.Name, name);
        RewriteAll((f, sheet) => References.Adjust(f, sheet, change), f => !f.Contains(table.Name, StringComparison.OrdinalIgnoreCase));
        ReplaceTable(s, s.Tables[s.Tables.IndexOf(t => t.Id == table.Id)], s.Tables[s.Tables.IndexOf(t => t.Id == table.Id)] with { Name = name });
        Set(null, ChangeKind.None, () => _book.ChartChanges, v => _book.ChartChanges = v, _book.ChartChanges.Add(change)); // a pivot table may read it
    });

    /// <summary>Shows or takes away the totals row; a new one sums the last column of numbers.</summary>
    /// <summary>
    /// Shows or hides the heading of a table. Without it the names of the columns live on in the table and the filter goes; they come
    /// back above the data, and only when something stands there cells move down.
    /// </summary>
    public void SetHeaderRow(Worksheet s, SheetTable table, bool on) => Edit("Edit.HeaderRow", s, () =>
    {
        if (on == table.HasHeader) return;
        var r = table.Range;
        if (!on)
        {
            if (table.Filter is not null) ShowFiltered(s, table.Body);
            for (var c = r.Left; c <= r.Right; c++)
                if (!s.Value(r.Top, c).IsEmpty || s.HasFormula(r.Top, c)) Empty(s, r.Top, c);
            ReplaceTable(s, table, table with { HasHeader = false, Range = r with { Top = r.Top + 1 }, Filter = null });
            return;
        }
        var above = r with { Top = r.Top - 1, Bottom = r.Top - 1 };
        var free = above.Top >= 0 && s.Merges.IndexOf(m => m.Intersects(above)) < 0 && s.Tables.IndexOf(t => t.Range.Intersects(above)) < 0 && s.Pivots.IndexOf(p => p.Range.Intersects(above)) < 0;
        for (var c = r.Left; free && c <= r.Right; c++) free = s.Value(above.Top, c).IsEmpty && !s.HasFormula(above.Top, c) && s.ArrayAt(above.Top, c) is null;
        if (!free) InsertCells(s, r with { Bottom = r.Top }, down: true);
        var now = s.Tables[s.Tables.IndexOf(t => t.Id == table.Id)];
        var range = now.Range with { Top = now.Range.Top - 1 };
        now = now with { HasHeader = true, Range = range };
        ReplaceTable(s, table, now with { Filter = new AutoFilter(range with { Bottom = now.Body.Bottom }) });
        for (var i = 0; i < now.Columns.Count; i++) Put(s, range.Top, CellOf(s, range.Left + i, CellAt(s, range.Top, range.Left + i).Style, CellValue.Of(now.Columns[i].Name)));
    });

    public void SetTotalsRow(Worksheet s, SheetTable table, bool on) => Edit("Edit.TotalsRow", s, () =>
    {
        if (on == table.HasTotals) return;
        var r = table.Range;
        if (!on)
        {
            DeleteCells(s, r with { Top = r.Bottom }, up: true);
            var now = s.Tables[s.Tables.IndexOf(t => t.Id == table.Id)];
            ReplaceTable(s, now, now with { HasTotals = false, Range = r with { Bottom = r.Bottom - 1 } });
            return;
        }
        var below = r with { Top = r.Bottom + 1, Bottom = r.Bottom + 1 };
        var free = true;
        for (var c = r.Left; c <= r.Right; c++) free &= s.Value(below.Top, c).IsEmpty && !s.HasFormula(below.Top, c);
        if (!free) InsertCells(s, below, down: true);
        var columns = table.Columns;
        var last = columns.Count - 1;
        if (columns.IndexOf(c => c.Totals != TotalsFunction.None || c.TotalsLabel is not null) < 0)
        {
            var numbers = false;
            for (var row = table.Body.Top; row <= Math.Min(table.Body.Bottom, table.Body.Top + 50); row++) numbers |= s.Value(row, r.Right).Kind == ValueKind.Number;
            if (last > 0) columns = columns.SetAt(0, columns[0] with { TotalsLabel = _book.Culture.PolishTerms ? "Suma" : "Total" });
            columns = columns.SetAt(last, columns[last] with { Totals = numbers ? TotalsFunction.Sum : TotalsFunction.Count });
        }
        var next = table with { HasTotals = true, Range = r with { Bottom = r.Bottom + 1 }, Columns = columns };
        ReplaceTable(s, table, next);
        for (var i = 0; i < columns.Count; i++) WriteTotal(s, next, i);
    });

    public void SetTotalsFunction(Worksheet s, SheetTable table, int column, TotalsFunction function, string? label = null) => Edit("Edit.TotalsRow", s, () =>
    {
        var next = table with { Columns = table.Columns.SetAt(column, table.Columns[column] with { Totals = function, TotalsLabel = label, TotalsFormula = null }) };
        ReplaceTable(s, table, next);
        if (next.HasTotals) WriteTotal(s, next, column);
    });

    private void WriteTotal(Worksheet s, SheetTable t, int i)
    {
        int row = t.Range.Bottom, column = t.Range.Left + i;
        var c = t.Columns[i];
        var cell = CellAt(s, row, column);
        if (s.Store.TryGet(t.Body.Bottom, column, out var above) && _book.Styles[cell.Style] is { NumberFormat: "General" } style && _book.Styles[above.Style] is var up && c.Totals is not (TotalsFunction.None or TotalsFunction.Count or TotalsFunction.CountNumbers))
            cell.Style = _book.Styles.Add(style with { NumberFormat = up.NumberFormat, BuiltInFormat = up.BuiltInFormat });
        if (c.Totals != TotalsFunction.None)
        {
            var formula = c.Totals == TotalsFunction.Custom ? c.TotalsFormula ?? "" : TotalFormula(t, c, c.Totals);
            if (formula.Length > 0) SetFormulaText(s, row, cell, formula);
        }
        else if (c.TotalsLabel is { } label) Put(s, row, CellOf(s, column, cell.Style, CellValue.Of(label)));
        else Empty(s, row, column);
    }

    /// <summary>Makes normal cells of a table; its look stays as formats of the cells, references to it become plain ones.</summary>
    public void TableToRange(Worksheet s, SheetTable table) => Edit("Edit.TableToRange", s, () =>
    {
        if (table.Filter is not null) ShowFiltered(s, table.Body);
        var looks = new List<(int Row, int Column, CellStyle Style)>();
        for (var row = table.Range.Top; row <= table.Range.Bottom; row++)
            for (var c = table.Range.Left; c <= table.Range.Right; c++) looks.Add((row, c, new Conditional.TableLook(s).Over(s.Style(row, c), row, c)));
        RewriteAll((f, _, row) => PlainReferences(f, s, table, row), f => !f.Contains(table.Name, StringComparison.OrdinalIgnoreCase));
        SetTables(s, s.Tables.Where(t => t.Id != table.Id));
        foreach (var (row, c, style) in looks) Restyle(s, row, c, _ => style);
    });

    /// <summary>"Table1[Price]" → Sheet!$C$2:$C$9, "Table1[@Price]" → Sheet!$C5 in row 5.</summary>
    private static string PlainReferences(string formula, Worksheet s, SheetTable t, int row)
    {
        System.Text.StringBuilder? sb = null;
        var copied = 0;
        var info = new TableInfo(t.Name, s.Index, t.Range, [.. ((IEnumerable<TableColumn>)t.Columns).Select(c => c.Name)], t.HasHeader, t.HasTotals);
        foreach (var k in Tokenizer.Tokenize(formula))
        {
            if (k.Kind is not (Formulas.TokenKind.Structured or Formulas.TokenKind.Name)) continue;
            var text = k.In(formula);
            var bracket = text.IndexOf('[');
            if (!(bracket < 0 ? text : text[..bracket]).Equals(t.Name, StringComparison.OrdinalIgnoreCase)) continue;
            string plain;
            if (bracket < 0 || text[bracket..] is "[]") plain = SheetRef(s, t.Body);
            else
            {
                var node = Parser.Structured(text, 0);
                var ofRow = node.Parts.HasFlag(TablePart.ThisRow);
                if (Evaluator.TableArea(info, node, ofRow ? Math.Clamp(row, t.Body.Top, t.Body.Bottom) : row) is not { } area) plain = "#REF!";
                else if (ofRow)
                {
                    // the row goes along when the formula is copied
                    var kind = area.Range.IsSingle ? RefKind.Cell : RefKind.Range;
                    plain = ReferenceText.Write(new RefInfo(null, s.Name, null, kind, new RefPart(row, area.Range.Left, false, true), new RefPart(row, area.Range.Right, false, true)));
                }
                else plain = SheetRef(s, area.Range);
            }
            (sb ??= new System.Text.StringBuilder()).Append(formula, copied, k.Start - copied).Append(plain);
            copied = k.End;
        }
        return sb is null ? formula : sb.Append(formula, copied, formula.Length - copied).ToString();
    }

    /// <summary>Gives a table another range (its corner was dragged), counted without the totals; the header stays in its row, and the totals go along below.</summary>
    public void ResizeTable(Worksheet s, SheetTable table, CellRange range) => Edit("Edit.ResizeTable", s, () =>
    {
        if (!table.HasTotals)
        {
            Resize(s, table, range);
            return;
        }
        int old = table.Range.Bottom, now = range.Bottom + 1;
        if (now >= CellRef.MaxRows) throw new SheetEditException(EditError.OutOfSheet);
        if (now < table.Range.Top + (table.HasHeader ? 2 : 1)) throw new SheetEditException(EditError.Table);
        var with = range with { Bottom = now };
        foreach (var x in s.Tables)
            if (x.Id != table.Id && x.Range.Intersects(with)) throw new SheetEditException(EditError.Table);
        if (now != old)
        {
            // the row of totals changes places with those it passes
            var lines = Enumerable.Range(Math.Min(old, now), Math.Abs(old - now) + 1).ToList();
            int[] order = now < old ? [lines.Count - 1, .. Enumerable.Range(0, lines.Count - 1)] : [.. Enumerable.Range(1, lines.Count - 1), 0];
            Reorder(s, table.Range with { Top = lines[0], Bottom = lines[^1] }, lines, order, false);
        }
        Resize(s, table, with);
    });

    private void Resize(Worksheet s, SheetTable t, CellRange range)
    {
        if (range.Top != t.Range.Top || range.Left != t.Range.Left || range.Rows < 2) throw new SheetEditException(EditError.Table);
        KeepPivots(s, range);
        foreach (var x in s.Tables)
            if (x.Id != t.Id && x.Range.Intersects(range)) throw new SheetEditException(EditError.Table);
        var columns = ((IEnumerable<TableColumn>)t.Columns).Take(range.Columns).ToList();
        while (columns.Count < range.Columns)
        {
            var at = range.Left + columns.Count;
            var name = HeaderText(s, range.Top, at);
            if (name.Length == 0 || columns.Exists(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase))) name = FreeColumnName(columns, _book.Culture.PolishTerms ? "Kolumna" : "Column");
            columns.Add(new TableColumn(Math.Max(t.Columns.Count == 0 ? 0 : ((IEnumerable<TableColumn>)t.Columns).Max(c => c.Id), columns.Count == 0 ? 0 : columns.Max(c => c.Id)) + 1, name));
            if (t.HasHeader) Put(s, range.Top, CellOf(s, at, CellAt(s, range.Top, at).Style, CellValue.Of(name)));
        }
        ReplaceTable(s, t, t with { Range = range, Columns = Seq<TableColumn>.Of(columns), Filter = t.Filter is { } f ? f with { Range = range with { Bottom = t.HasTotals ? range.Bottom - 1 : range.Bottom }, Columns = f.Columns.Where(c => c.Column < range.Columns), Conditions = f.Conditions.Where(c => c.Column < range.Columns) } : null });
    }

    /// <summary>
    /// Typing right below or right beside a table makes it larger; a typed header renames the column; a formula typed into an empty
    /// column fills it.
    /// </summary>
    private void GrowTable(Worksheet s, int row, int column)
    {
        if (_guarded == s) return; // as in Excel
        foreach (var t in s.Tables)
        {
            var r = t.Range;
            if (t.HasHeader && row == r.Top && column >= r.Left && column <= r.Right) return; // see SyncTables
            var next = !t.HasTotals && row == r.Bottom + 1 && column >= r.Left && column <= r.Right ? r with { Bottom = row } : column == r.Right + 1 && row >= r.Top && row <= r.Bottom ? r with { Right = column } : r;
            if (next == r)
            {
                if (r.Contains(row, column) && row >= t.Body.Top && row <= t.Body.Bottom) FillCalculatedColumn(s, t, row, column);
                continue;
            }
            if (s.Pivots.IndexOf(p => p.Range.Intersects(next)) >= 0 || next.Bottom >= CellRef.MaxRows || next.Right >= CellRef.MaxColumns || s.Tables.IndexOf(x => x.Id != t.Id && x.Range.Intersects(next)) >= 0 || s.Merges.IndexOf(m => m.Intersects(next)) >= 0) return;
            // another filled cell right behind means the user is not writing a table
            if (next.Bottom > r.Bottom)
                for (var c = r.Left; c <= r.Right; c++)
                    if (c != column && !s.Value(row, c).IsEmpty) return;
            Resize(s, t, next);
            if (next.Bottom > r.Bottom && row > t.Body.Top) CopyItems(s, r with { Top = row - 1, Bottom = row - 1 }, s, new CellRef(row, r.Left), PasteParts.Rules | PasteParts.Validations);
            if (next.Bottom > r.Bottom)
                for (var c = r.Left; c <= r.Right; c++) // the new row looks and computes like the one above
                {
                    if (!s.Store.TryGet(row - 1, c, out var above)) continue;
                    if (c == column) Restyle(s, row, c, x => x.NumberFormat == "General" ? _book.Styles[above.Style] : x);
                    else CopyCell(s, above, row - 1, s, row, c, above.Extra != 0 && s.Extras[above.Extra].HasFormula && t.Columns[c - r.Left].Formula is not null ? PasteParts.Formulas | PasteParts.Formats : PasteParts.Formats);
                }
            else if (s.Tables[s.Tables.IndexOf(x => x.Id == t.Id)] is var wider && row >= wider.Body.Top && row <= wider.Body.Bottom) FillCalculatedColumn(s, wider, row, column);
            return;
        }
    }

    /// <summary>
    /// A table's definition repeats what its header and totals cells say, and Excel calls a file damaged where they differ. Whatever a
    /// command did to those cells (typing, clearing, pasting, filling…), the definition follows, and an empty header gets a name.
    /// </summary>
    private void SyncTables(UndoStep step)
    {
        if (step.Structure) return; // there the columns are handled themselves
        var touched = new HashSet<(Worksheet Sheet, int Table, int Column, bool Totals)>();
        foreach (var c in step.Changes)
            if (c is CellsChange { Sheet: { Tables.Count: > 0, Index: >= 0 } s } cells && (c.Kind & ChangeKind.Values) != 0)
                foreach (var (row, column) in cells.Places)
                    foreach (var t in s.Tables)
                        if (column >= t.Range.Left && column <= t.Range.Right && ((t.HasHeader && row == t.Range.Top) || (t.HasTotals && row == t.Range.Bottom))) touched.Add((s, t.Id, column - t.Range.Left, row != t.Range.Top));
        foreach (var (s, id, column, totals) in touched)
        {
            if (s.Tables.IndexOf(t => t.Id == id) is not (>= 0 and var i) || column >= s.Tables[i].Columns.Count) continue;
            if (totals) SyncTotal(s, s.Tables[i], column);
            else RenameColumn(s, s.Tables[i], column);
        }
    }

    /// <summary>Formulas that name a table there is no more have lost their cells. Left as they are, Excel would not open the file.</summary>
    private void ForgetTables(UndoStep step)
    {
        string[] gone = [.. step.TablesGone.Where(n => _book.Table(n, out _) is null)];
        step.TablesGone.Clear();
        if (gone.Length == 0) return;
        RewriteAll((f, _) => WithoutTables(f, gone), f => !Array.Exists(gone, n => f.Contains(n, StringComparison.OrdinalIgnoreCase)));
    }

    private static string WithoutTables(string formula, string[] gone)
    {
        System.Text.StringBuilder? sb = null;
        var copied = 0;
        foreach (var k in Tokenizer.Tokenize(formula))
        {
            if (k.Kind is not (Formulas.TokenKind.Structured or Formulas.TokenKind.Name)) continue;
            var text = k.In(formula);
            var bracket = text.IndexOf('[');
            if (!gone.Contains(bracket < 0 ? text : text[..bracket], StringComparer.OrdinalIgnoreCase)) continue;
            (sb ??= new System.Text.StringBuilder()).Append(formula, copied, k.Start - copied).Append("#REF!");
            copied = k.End;
        }
        return sb is null ? formula : sb.Append(formula, copied, formula.Length - copied).ToString();
    }

    private void SyncTotal(Worksheet s, SheetTable t, int i)
    {
        int row = t.Range.Bottom, column = t.Range.Left + i;
        var old = t.Columns[i];
        TableColumn now;
        if (s.Formula(row, column) is { } f)
        {
            // Excel's own totals are SUBTOTAL over the column; anything else is a formula of the user's
            var known = ((TotalsFunction[])[TotalsFunction.Sum, TotalsFunction.Average, TotalsFunction.Count, TotalsFunction.CountNumbers, TotalsFunction.Max, TotalsFunction.Min, TotalsFunction.StdDev, TotalsFunction.Var])
                .FirstOrDefault(x => string.Equals(f, TotalFormula(t, old, x), StringComparison.OrdinalIgnoreCase));
            now = old with { Totals = known == TotalsFunction.None ? TotalsFunction.Custom : known, TotalsFormula = known == TotalsFunction.None ? f : null, TotalsLabel = null };
        }
        else
        {
            var text = s.Value(row, column).IsEmpty ? null : HeaderText(s, row, column);
            now = old with { Totals = TotalsFunction.None, TotalsFormula = null, TotalsLabel = text };
            if (text is not null && s.Value(row, column) is not { Kind: ValueKind.Text }) Put(s, row, CellOf(s, column, CellAt(s, row, column).Style, CellValue.Of(text))); // there only texts are allowed
        }
        if (now != old) ReplaceTable(s, t, t with { Columns = t.Columns.SetAt(i, now) });
    }

    private static string TotalFormula(SheetTable t, TableColumn c, TotalsFunction function) => $"SUBTOTAL({function switch
    {
        TotalsFunction.Average => 101, TotalsFunction.CountNumbers => 102, TotalsFunction.Count => 103, TotalsFunction.Max => 104, TotalsFunction.Min => 105, TotalsFunction.StdDev => 107, TotalsFunction.Var => 110, _ => 109,
    }},{t.Name}[{System.Text.RegularExpressions.Regex.Replace(c.Name, @"[\[\]#'@]", "'$0")}])";

    /// <summary>What a cell says as a name: a text itself and not how a format shows it (@" pcs"), numbers and dates as shown.</summary>
    private static string HeaderText(Worksheet s, int row, int column) => (s.Value(row, column) is { Kind: ValueKind.Text } v ? v.Text : s.Text(row, column).Text).Trim();

    private void RenameColumn(Worksheet s, SheetTable t, int i)
    {
        var old = t.Columns[i].Name;
        var name = HeaderText(s, t.Range.Top, t.Range.Left + i);
        var columns = ((IEnumerable<TableColumn>)t.Columns).ToList();
        columns.RemoveAt(i);
        if (name.Length == 0) name = FreeColumnName(columns, _book.Culture.PolishTerms ? "Kolumna" : "Column");
        var free = name;
        for (var n = 2; columns.Exists(x => string.Equals(x.Name, free, StringComparison.OrdinalIgnoreCase)); n++) free = name + n;
        if (s.Value(t.Range.Top, t.Range.Left + i) is not { Kind: ValueKind.Text } v || v.Text != free) Put(s, t.Range.Top, CellOf(s, t.Range.Left + i, CellAt(s, t.Range.Top, t.Range.Left + i).Style, CellValue.Of(free)));
        if (free == old) return;
        ReplaceTable(s, t, t with { Columns = t.Columns.SetAt(i, t.Columns[i] with { Name = free }) });
        RewriteAll((f, sheet) => RenameColumnIn(f, t.Name, old, free, sheet == s.Name), f => !f.Contains('['));
    }

    private static string RenameColumnIn(string formula, string table, string from, string to, bool own)
    {
        System.Text.StringBuilder? sb = null;
        var copied = 0;
        foreach (var k in Tokenizer.Tokenize(formula))
        {
            if (k.Kind != Formulas.TokenKind.Structured) continue;
            var text = k.In(formula);
            var bracket = text.IndexOf('[');
            var name = text[..bracket];
            if (name.Length > 0 ? !name.Equals(table, StringComparison.OrdinalIgnoreCase) : !own) continue;
            var next = name + text[bracket..].Replace("[" + from + "]", "[" + to + "]", StringComparison.OrdinalIgnoreCase).Replace("[@" + from + "]", "[@" + to + "]", StringComparison.OrdinalIgnoreCase);
            if (next == text) continue;
            (sb ??= new System.Text.StringBuilder()).Append(formula, copied, k.Start - copied).Append(next);
            copied = k.End;
        }
        return sb is null ? formula : sb.Append(formula, copied, formula.Length - copied).ToString();
    }

    /// <summary>
    /// A formula typed into an empty column, or over the formula all cells of the column share, is meant for the whole column. Cells
    /// with contents of their own keep them, and then nothing spreads.
    /// </summary>
    private void FillCalculatedColumn(Worksheet s, SheetTable t, int row, int column)
    {
        if (!s.Store.TryGet(row, column, out var cell) || cell.Extra == 0 || s.FormulaOf(cell, row, column) is not { } f) return;
        var body = t.Body;
        var shared = t.Columns[column - t.Range.Left].Formula;
        for (var r = body.Top; r <= body.Bottom; r++)
            if (r != row && (s.Formula(r, column) is { } other ? shared is null || other != References.Offset(shared, r - body.Top, 0) : !s.Value(r, column).IsEmpty)) return;
        for (var r = body.Top; r <= body.Bottom; r++)
            if (r != row) CopyCell(s, cell, row, s, r, column, PasteParts.Formulas);
        ReplaceTable(s, t, t with { Columns = t.Columns.SetAt(column - t.Range.Left, t.Columns[column - t.Range.Left] with { Formula = References.Offset(f, body.Top - row, 0) }) });
    }

    /// <summary>The formula all cells of a column have, as it reads in the first one; null when they do not agree.</summary>
    private static string? SharedFormula(Worksheet s, CellRange body, int column)
    {
        if (s.Formula(body.Top, column) is not { } first || s.ArrayAt(body.Top, column) is { IsSingle: false }) return null;
        for (var r = body.Top + 1; r <= body.Bottom; r++)
            if (s.Formula(r, column) is not { } f || f != References.Offset(first, r - body.Top, 0)) return null;
        return first;
    }

    /// <summary>New rows inside a table compute what their columns compute.</summary>
    private void FillNewRows(Worksheet s, CellRange rows)
    {
        foreach (var t in s.Tables)
        {
            if (!t.Body.Intersects(rows)) continue;
            for (var i = 0; i < t.Columns.Count; i++)
            {
                var column = t.Range.Left + i;
                if (t.Columns[i].Formula is not { } f || column < rows.Left || column > rows.Right) continue;
                for (var row = Math.Max(rows.Top, t.Body.Top); row <= Math.Min(rows.Bottom, t.Body.Bottom); row++)
                    if (s.Value(row, column).IsEmpty && !s.HasFormula(row, column)) {
                        SetFormulaText(s, row, CellAt(s, row, column), References.Offset(f, row - t.Body.Top, 0));
                        _open!.After.Add((s, new CellRange(new CellRef(row, column))));
                    }
            }
        }
    }

    // ───────────── drawings ─────────────

    /// <summary>Puts a picture on the sheet with its corner at a cell; size in EMU. <paramref name="extension"/>: "png", "jpeg"…</summary>
    public SheetDrawing AddPicture(Worksheet s, byte[] data, string extension, AnchorPoint at, long width, long height, string? description = null)
    {
        extension = extension.TrimStart('.').ToLowerInvariant() is var x && x == "jpg" ? "jpeg" : x;
        var type = "image/" + (extension switch { "svg" => "svg+xml", "tif" => "tiff", "emf" => "x-emf", "wmf" => "x-wmf", _ => extension });
        return AddDrawing(s, "Edit.Picture", new DrawingAnchor(AnchorKind.OneCell, at, default, width, height) { EditAs = "oneCell" }, (owner, id) =>
        {
            var link = _book.LoosePart(owner, "image", "xl/media/image", "." + extension, data, type);
            var name = $"{(_book.Culture.PolishTerms ? "Obraz" : "Picture")} {id - 1}";
            return $"<xdr:pic><xdr:nvPicPr>{new Writing.StartTag("xdr:cNvPr").Set("id", id).Set("name", name).Set("descr", description).Write(true)}<xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed=\"{link}\"/>"
                + $"<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{width}\" cy=\"{height}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>";
        });
    }

    /// <summary>
    /// Puts a chart on the sheet (its XML comes from <see cref="Office.Charts.ChartBuilder.Build"/>). Its part can be read from
    /// <see cref="Workbook.Package"/> at once, by <see cref="SheetDrawing.Target"/> or by the link's id in <see cref="SheetDrawing.Part"/>.
    /// </summary>
    public SheetDrawing AddChart(Worksheet s, string chartXml, DrawingAnchor anchor, string name) => AddDrawing(s, "Edit.Chart", anchor, (owner, id) =>
        Office.Charts.ChartBuilder.SheetFrame(_book.LoosePart(owner, "chart", "xl/charts/chart", ".xml", System.Text.Encoding.UTF8.GetBytes(chartXml), Office.Charts.ChartBuilder.ContentType), id, name));

    /// <summary>Puts a shape on the sheet; <paramref name="shapeXml"/> gets the id for the new object and gives its xdr:sp or xdr:cxnSp (<see cref="Office.Drawing.ShapeBuilder.SheetShape"/>).</summary>
    public SheetDrawing AddShape(Worksheet s, Func<int, string> shapeXml, DrawingAnchor anchor) => AddDrawing(s, "Edit.Shape", anchor, (_, id) => shapeXml(id));

    /// <summary>Gives a chart another definition (kind, data, titles); undo brings the old one back.</summary>
    public SheetDrawing ReplaceChart(Worksheet s, SheetDrawing chart, string chartXml)
    {
        var next = chart;
        Edit("Edit.Chart", s, () =>
        {
            next = _book.LooseDrawing(chart.Anchor, owner => Office.Charts.ChartBuilder.SheetFrame(_book.LoosePart(owner, "chart", "xl/charts/chart", ".xml", System.Text.Encoding.UTF8.GetBytes(chartXml), Office.Charts.ChartBuilder.ContentType), chart.Id, chart.Name));
            ReplaceDrawing(s, chart, next);
        });
        return next;
    }

    private SheetDrawing AddDrawing(Worksheet s, string action, DrawingAnchor anchor, Func<string, int, string> content)
    {
        SheetDrawing d = null!;
        Edit(action, s, () =>
        {
            var id = ((IEnumerable<SheetDrawing>)s.Drawings).Select(x => x.Id).DefaultIfEmpty(1).Max() + 1;
            d = _book.LooseDrawing(anchor, owner => content(owner, id));
            SetDrawings(s, s.Drawings.Add(d));
        });
        return d;
    }

    /// <summary>Moves or resizes a drawing.</summary>
    public void SetAnchor(Worksheet s, SheetDrawing drawing, DrawingAnchor anchor) => Edit("Edit.MoveDrawing", s, () => ReplaceDrawing(s, drawing, drawing with { Anchor = anchor }));

    public void SetDescription(Worksheet s, SheetDrawing drawing, string? text) => Edit("Edit.Description", s, () => ReplaceDrawing(s, drawing, drawing with { Description = text }));

    public void DeleteDrawing(Worksheet s, SheetDrawing drawing) => Edit("Edit.DeleteDrawing", s, () =>
    {
        var i = s.Drawings.IndexOf(d => ReferenceEquals(d, drawing) || d.Id == drawing.Id);
        if (i >= 0) SetDrawings(s, s.Drawings.RemoveAt(i));
    });

    private void ReplaceDrawing(Worksheet s, SheetDrawing old, SheetDrawing now)
    {
        // numbers may be used twice in files of other programs
        var i = s.Drawings.IndexOf(d => ReferenceEquals(d, old));
        if (i < 0) i = s.Drawings.IndexOf(d => d.Id == old.Id);
        if (i >= 0) SetDrawings(s, s.Drawings.SetAt(i, now));
    }

    /// <summary>To the front (or the back) of all drawings.</summary>
    public void ReorderDrawing(Worksheet s, SheetDrawing drawing, bool front) => Edit("Edit.OrderDrawing", s, () =>
    {
        var i = s.Drawings.IndexOf(d => d.Id == drawing.Id);
        if (i < 0) return;
        var rest = s.Drawings.RemoveAt(i);
        SetDrawings(s, rest.Insert(front ? rest.Count : 0, s.Drawings[i]));
    });

    private void RewriteCharts(Worksheet renamed, RenameSheet change)
    {
        // charts keep formulas in parts of their own: they are changed when the file is written
        _ = renamed;
        Set(null, ChangeKind.Sheets, () => _book.ChartChanges, v => _book.ChartChanges = v, _book.ChartChanges.Add(change));
    }
}
