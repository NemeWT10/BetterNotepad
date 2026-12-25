using System.Globalization;
using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

[Flags]
public enum ClearParts { None = 0, Contents = 1, Formats = 2, Notes = 4, Hyperlinks = 8, All = 15 }

[Flags]
public enum BorderEdges { None = 0, Left = 1, Right = 2, Top = 4, Bottom = 8, InsideVertical = 16, InsideHorizontal = 32, DiagonalUp = 64, DiagonalDown = 128, Outline = 15, All = 63 }

[Flags]
public enum PasteParts { Formulas = 1, Values = 2, Formats = 4, ColumnWidths = 8, Rules = 16, Validations = 32, Merges = 64, Notes = 128, Links = 256,
    /// <summary>Only the number format of all formats; formats without the borders.</summary>
    NumberFormats = 512, NoBorders = 1024, Everything = Formulas | Formats | Rules | Validations | Merges | Notes | Links }

/// <summary>What pasting does with the numbers that are already there.</summary>
public enum PasteOperation : byte { None, Add, Subtract, Multiply, Divide }

/// <summary>Typing, clearing, formatting, copying and moving cells.</summary>
public sealed partial class WorkbookEditor
{
    // ───────────── typing ─────────────

    /// <summary>Off: typed and pasted text only becomes a number or date when nothing of it is lost (see <see cref="InputParser"/>). On: Excel's own behaviour.</summary>
    public bool ExcelLikeInput { get; set; }

    /// <summary>
    /// Takes typed text: a formula, number, full date, percent… A cell without a format gets the one that fits ("12%" → 0%). The result
    /// says what it was taken for, so a view can offer <see cref="KeepAsTyped(InputResult)"/> or <see cref="TakeLikeExcel"/> next to the
    /// cell. Text that is no valid formula throws <see cref="FormulaException"/> with the place of the mistake.
    /// </summary>
    public InputResult SetInput(Worksheet s, int row, int column, string text)
    {
        InputResult result = default;
        Edit("Edit.Typing", s, () => result = Input(s, row, column, text, ExcelLikeInput));
        return result;
    }

    /// <summary>The same input into all cells of the ranges (Ctrl+Enter): formulas move along.</summary>
    public InputResult SetInput(Worksheet s, Seq<CellRange> ranges, CellRef active, string text)
    {
        InputResult result = default;
        Edit("Edit.Typing", s, () =>
        {
            result = Input(s, active.Row, active.Column, text, ExcelLikeInput);
            var source = CellAt(s, active.Row, active.Column);
            foreach (var (row, column) in Cells(s, ranges))
                if (row != active.Row || column != active.Column) CopyCell(s, source, active.Row, s, row, column, PasteParts.Formulas);
        });
        return result;
    }

    /// <summary>A block of typed texts from a cell on (pasted from another program); null leaves a cell alone. Gives the cells whose text was changed or kept from being changed.</summary>
    public IReadOnlyList<InputResult> SetInputs(Worksheet s, CellRef at, string?[,] texts)
    {
        var results = new List<InputResult>();
        Edit("Edit.Paste", s, () =>
        {
            for (var r = 0; r < texts.GetLength(0) && at.Row + r < CellRef.MaxRows; r++)
                for (var c = 0; c < texts.GetLength(1) && at.Column + c < CellRef.MaxColumns; c++)
                    if (texts[r, c] is { } t && Input(s, at.Row + r, at.Column + c, t, ExcelLikeInput, formulasMayFail: true) is var x && (x.Changed || x.KeptFrom != InputKind.Text)) results.Add(x);
        });
        return results;
    }

    private InputResult Input(Worksheet s, int row, int column, string text, bool excelLike, bool formulasMayFail = false)
    {
        if (s.MergeAt(row, column) is { } m) (row, column) = (m.Top, m.Left);
        LeaveArray(s, new CellRange(row, column, row, column));
        var cell = CellAt(s, row, column);
        var result = new InputResult(s, new CellRef(row, column), text, InputKind.Text) { StyleBefore = cell.Style };
        if (text.Length == 0)
        {
            Empty(s, row, column);
            return result;
        }
        var format = _book.Styles.FormatOf(cell.Style);
        var p = InputParser.Parse(text, format, _book.Culture, _book.Date1904, careful: !excelLike);
        var style = _book.Styles[cell.Style];
        if (p.IsFormula)
        {
            string formula;
            try
            {
                formula = Formulas.FormulaText.ToFile(text[0] == '=' ? text[1..] : text, _book.FormulaLocale, TableFor(s, row, column)?.Name, name => _book.Table(name, out _) is not null);
            }
            catch (FormulaException) when (formulasMayFail)
            {
                p = new ParsedInput(CellValue.Of(text), QuotePrefix: true);
                goto value;
            }
            SetFormulaText(s, row, cell, formula);
            if (format.IsGeneral && FormatFor(s, row, formula) is { } f) Restyle(s, row, column, st => st with { NumberFormat = f.NumberFormat, BuiltInFormat = f.BuiltInFormat });
            GrowTable(s, row, column);
            return result with { Kind = InputKind.Formula };
        }
        value:
        if (p.QuotePrefix != style.QuotePrefix) style = style with { QuotePrefix = p.QuotePrefix };
        if (format.IsGeneral || p.Kind is not (InputKind.Text or InputKind.Number) && KindTyped(style.BuiltInFormat ?? NumberFormats.TypedId(style.NumberFormat)) is not InputKind.Number and var was && was != p.Kind)
        {
            if (p.BuiltInFormat is { } id) style = WithBuiltIn(style, id);
            else if (p.Format is { } code) style = style.WithFormat(code);
        }
        if (p.Value.Kind == ValueKind.Text && p.Value.Text.Contains('\n') && !style.Alignment.Wrap) style = style with { Alignment = style.Alignment with { Wrap = true } };
        Put(s, row, CellOf(s, column, _book.Styles.Add(style), p.Value));
        if (p.Value.Kind == ValueKind.Text && IsAddress(p.Value.Text) && s.HyperlinkAt(row, column) is null) Link(s, new CellRange(row, column, row, column), p.Value.Text);
        GrowTable(s, row, column);
        return result with { Kind = p.Kind, KeptFrom = p.KeptFrom, Changed = p.Kind != InputKind.Text && !SameText(s.Text(row, column).Text, text) };
    }

    /// <summary>
    /// What was typed gives formats like 0%, h:mm or # ?/?; another kind of input into such a cell changes the format again. One that was
    /// chosen by hand (0.00, yyyy-mm-dd) stays.
    /// </summary>
    private static InputKind KindTyped(int? format) => format switch
    {
        9 or 10 => InputKind.Percent, 11 => InputKind.Scientific, 12 or 13 => InputKind.Fraction, >= 14 and <= 17 or 22 => InputKind.Date, >= 18 and <= 21 or >= 45 and <= 47 => InputKind.Time, _ => InputKind.Number,
    };

    private static bool SameText(string a, string b) => a.Replace('\u00A0', ' ').Trim() == b.Replace('\u00A0', ' ').Trim();

    private CellStyle WithBuiltIn(CellStyle style, int id) => NumberFormats.IsMoney(id) ? style with { NumberFormat = NumberFormats.BuiltIn(id, _book.Culture), BuiltInFormat = null }
        : style with { NumberFormat = NumberFormats.BuiltIn(id, NumberFormats.IsRegional(id) && id is < 14 or > 22 ? _book.Culture : SheetCulture.English), BuiltInFormat = id };

    private static bool IsAddress(string t) =>
        t.Length < 2000 && !t.Contains(' ') && !t.Contains('\n') && (t.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || t.StartsWith("https://", StringComparison.OrdinalIgnoreCase)
            || t.StartsWith("www.", StringComparison.OrdinalIgnoreCase) || t.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase)) && t.Length > 7;

    /// <summary>Puts values as they are, keeping the formats.</summary>
    public void SetValue(Worksheet s, int row, int column, CellValue value) => Edit("Edit.Typing", s, () =>
    {
        LeaveArray(s, new CellRange(row, column, row, column));
        Put(s, row, CellOf(s, column, CellAt(s, row, column).Style, value));
    });

    public void SetValues(Worksheet s, CellRef at, CellValue[,] values) => Edit("Edit.Typing", s, () =>
    {
        LeaveArray(s, new CellRange(at.Row, at.Column, at.Row + values.GetLength(0) - 1, at.Column + values.GetLength(1) - 1));
        for (var r = 0; r < values.GetLength(0); r++)
            for (var c = 0; c < values.GetLength(1); c++) Put(s, at.Row + r, CellOf(s, at.Column + c, CellAt(s, at.Row + r, at.Column + c).Style, values[r, c]));
    });

    public void SetRichText(Worksheet s, int row, int column, RichText text) => Edit("Edit.Typing", s, () =>
    {
        LeaveArray(s, new CellRange(row, column, row, column));
        Put(s, row, new Cell(column, CellAt(s, row, column).Style, CellKind.Text, _book.Strings.Add(text)));
    });

    /// <summary>A formula in the file's form, without "=".</summary>
    public void SetFormula(Worksheet s, int row, int column, string formula) => Edit("Edit.Typing", s, () =>
    {
        LeaveArray(s, new CellRange(row, column, row, column));
        SetFormulaText(s, row, CellAt(s, row, column), formula);
    });

    /// <summary>One formula for a whole range (Ctrl+Shift+Enter), in the file's form.</summary>
    public void SetArrayFormula(Worksheet s, CellRange range, string formula) => Edit("Edit.ArrayFormula", s, () =>
    {
        LeaveArray(s, range);
        foreach (var m in s.Merges)
            if (m.Intersects(range)) throw new SheetEditException(EditError.MergedCells);
        foreach (var t in s.Tables)
            if (t.Range.Intersects(range) && !(range.IsSingle && t.Body.Contains(range.Top, range.Left))) throw new SheetEditException(EditError.Table);
        for (var r = range.Top; r <= range.Bottom; r++)
            for (var c = range.Left; c <= range.Right; c++) Empty(s, r, c);
        var cell = CellAt(s, range.Top, range.Left);
        cell.Extra = s.Extras.Add(new CellExtra { Formula = formula, Info = new ArrayFormula { Rows = range.Rows, Columns = range.Columns } });
        Put(s, range.Top, cell);
    });

    private void SetFormulaText(Worksheet s, int row, Cell cell, string formula)
    {
        var extra = new CellExtra { Formula = formula };
        if (SpillAnalysis.IsDynamic(formula)) extra.Info = new ArrayFormula { Dynamic = true };
        cell.Extra = s.Extras.Add(extra);
        cell.Kind = CellKind.Blank;
        cell.Number = 0;
        Put(s, row, cell);
    }

    private Cell CellOf(Worksheet s, int column, int style, in CellValue v)
    {
        _ = s;
        return v.Kind switch
        {
            ValueKind.Number => new Cell(column, style, CellKind.Number, v.Number),
            ValueKind.Text => new Cell(column, style, CellKind.Text, _book.Strings.Add(v.Text)),
            ValueKind.Bool => new Cell(column, style, CellKind.Bool, v.Bool ? 1 : 0),
            ValueKind.Error => new Cell(column, style, CellKind.Error, (double)v.Error),
            ValueKind.Array => CellOf(s, column, style, v.Array[0, 0]),
            _ => new Cell(column, style, CellKind.Blank, 0),
        };
    }

    /// <summary>
    /// Before cells inside array results change: part of an array formula cannot (throws), part of a spill can — the formula that
    /// filled it then says it has no room.
    /// </summary>
    private void LeaveArray(Worksheet s, CellRange range)
    {
        KeepPivots(s, range);
        if (s.Arrays.Count == 0) return;
        foreach (var a in s.Arrays)
        {
            if (!a.Intersects(range)) continue;
            if (!s.Store.TryGet(a.Top, a.Left, out var cell) || cell.Extra == 0 || s.Extras[cell.Extra].Info is not ArrayFormula info) continue;
            if (Covers(range, a)) continue;
            if (!info.Dynamic)
            {
                if (a.IsSingle) continue;
                throw new SheetEditException(EditError.ArrayPart);
            }
            if (range.Contains(a.Top, a.Left)) continue; // the formula itself goes, its results with it
            // a fresh copy of the formula without results: it is computed again after the edit
            cell.Extra = s.Extras.Add(new CellExtra { Formula = s.Extras[cell.Extra].Formula, Info = new ArrayFormula { Dynamic = true } });
            Put(s, a.Top, cell);
        }
    }

    /// <summary>Contents of pivot tables are not for editing.</summary>
    private static void KeepPivots(Worksheet s, CellRange range)
    {
        foreach (var p in s.Pivots)
            if (p.Range.Intersects(range)) throw new SheetEditException(EditError.Pivot);
    }

    /// <summary>The cell only shows a result a formula in another cell spilled into it (one inside <paramref name="with"/>, when given).</summary>
    internal static bool IsResult(Worksheet s, int row, int column, CellRange? with = null)
    {
        if (s.Arrays.Count == 0 || s.ArrayAt(row, column) is not { } a || (a.Top == row && a.Left == column) || with?.Contains(a.Top, a.Left) == false) return false;
        return s.Store.TryGet(a.Top, a.Left, out var c) && c.Extra != 0 && s.Extras[c.Extra].Info is ArrayFormula { Dynamic: true };
    }

    private static bool Covers(CellRange outer, CellRange inner) => outer.Top <= inner.Top && outer.Bottom >= inner.Bottom && outer.Left <= inner.Left && outer.Right >= inner.Right;

    // ───────────── clearing ─────────────

    public void Clear(Worksheet s, Seq<CellRange> ranges, ClearParts parts = ClearParts.Contents) => Edit("Edit.Clear", s, () =>
    {
        if ((parts & ClearParts.Formats) != 0) KeepLooks(s);
        foreach (var range in ranges)
        {
            if ((parts & ClearParts.Contents) != 0)
            {
                if (s.Pivots.Count > 0) // a whole one can go, with the cells it had merged
                {
                    var gone = ((IEnumerable<PivotArea>)s.Pivots).Where(p => Covers(range, p.Range)).ToArray();
                    if (gone.Length > 0) SetMerges(s, s.Merges.Where(m => !Array.Exists(gone, p => Covers(p.Range, m))));
                    DropPivots(s, p => Covers(range, p.Range));
                }
                LeaveArray(s, range);
                var places = new List<(int, int)>();
                for (var row = s.Store.NextRow(range.Top); row >= 0 && row <= range.Bottom; row = s.Store.NextRow(row + 1))
                    foreach (var c in s.Store.Row(row))
                        if (c.Column >= range.Left && c.Column <= range.Right && !c.IsPlainBlank) places.Add((row, c.Column));
                foreach (var (row, column) in places) Empty(s, row, column);
            }
            if ((parts & ClearParts.Formats) != 0)
            {
                Format(s, range, _ => CellStyle.Default);
                if (s.Rules.IndexOf(r => r.Ranges.IndexOf(x => x.Intersects(range)) >= 0) >= 0) SetRules(s, s.Rules.Map(r => Without(r.Ranges, range) is var left && left == r.Ranges ? r : left.Count == 0 ? null : r with { Ranges = left }));
                if (parts == ClearParts.All && s.Merges.IndexOf(m => m.Intersects(range)) >= 0) SetMerges(s, s.Merges.Where(m => !m.Intersects(range)));
            }
            if ((parts & ClearParts.Notes) != 0)
            {
                SetNotes(s, s.Notes.Where(n => !range.Contains(n.Cell.Row, n.Cell.Column)));
                SetComments(s, s.Comments.Where(n => !range.Contains(n.Cell.Row, n.Cell.Column)));
            }
            if ((parts & ClearParts.Hyperlinks) != 0) SetHyperlinks(s, s.Hyperlinks.Where(h => !h.Range.Intersects(range)));
            if (parts == ClearParts.All) SetValidations(s, s.Validations.Map(v => Without(v.Ranges, range) is var left && left == v.Ranges ? v : left.Count == 0 ? null : v with { Ranges = left }));
        }
    });

    /// <summary>Takes value and formula out; the format stays.</summary>
    private void Empty(Worksheet s, int row, int column)
    {
        if (!s.Store.TryGet(row, column, out var c)) return;
        if (c.Style == DefaultStyle(s, row, column)) Remove(s, row, column);
        else Put(s, row, new Cell(column, c.Style, CellKind.Blank, 0));
    }

    /// <summary>Ranges with a rectangle cut out.</summary>
    internal static Seq<CellRange> Without(Seq<CellRange> ranges, CellRange cut)
    {
        if (ranges.IndexOf(r => r.Intersects(cut)) < 0) return ranges;
        var list = new List<CellRange>();
        foreach (var r in ranges)
        {
            if (!r.Intersects(cut))
            {
                list.Add(r);
                continue;
            }
            int top = Math.Max(r.Top, cut.Top), bottom = Math.Min(r.Bottom, cut.Bottom);
            if (r.Top < cut.Top) list.Add(r with { Bottom = cut.Top - 1 });
            if (r.Left < cut.Left) list.Add(new CellRange(top, r.Left, bottom, cut.Left - 1));
            if (r.Right > cut.Right) list.Add(new CellRange(top, cut.Right + 1, bottom, r.Right));
            if (r.Bottom > cut.Bottom) list.Add(r with { Top = cut.Bottom + 1 });
        }
        return Seq<CellRange>.Of(list);
    }

    /// <summary>All places of the ranges; whole columns and rows only as far as the sheet is used.</summary>
    private static IEnumerable<(int Row, int Column)> Cells(Worksheet s, Seq<CellRange> ranges)
    {
        foreach (var r in ((IEnumerable<CellRange>)ranges).ToArray())
        {
            var area = Limit(s, r);
            for (var row = area.Top; row <= area.Bottom; row++)
                for (var c = area.Left; c <= area.Right; c++) yield return (row, c);
        }
    }

    private static CellRange Limit(Worksheet s, CellRange r)
    {
        var used = s.FormattedRange ?? new CellRange(0, 0, 0, 0);
        if (r.Top == 0 && r.Bottom == CellRef.MaxRows - 1) r = r with { Bottom = used.Bottom };
        if (r.Left == 0 && r.Right == CellRef.MaxColumns - 1) r = r with { Right = used.Right };
        return r;
    }

    // ───────────── formats ─────────────

    /// <summary>
    /// Changes the format of all cells of the ranges. Whole columns, rows and sheets change the format of the column or row, so it
    /// also counts for cells filled later.
    /// </summary>
    public void SetFormat(Worksheet s, Seq<CellRange> ranges, Func<CellStyle, CellStyle> change, string action = "Edit.Format") => Edit(action, s, () =>
    {
        foreach (var r in ranges) Format(s, r, change);
    });

    private void Restyle(Worksheet s, int row, int column, Func<CellStyle, CellStyle> change)
    {
        var c = CellAt(s, row, column);
        c.Style = _book.Styles.Add(change(_book.Styles[c.Style]));
        Put(s, row, c);
    }

    private void Format(Worksheet s, CellRange range, Func<CellStyle, CellStyle> change)
    {
        var map = new Dictionary<int, int>();
        int New(int id) => map.TryGetValue(id, out var n) ? n : map[id] = _book.Styles.Add(change(_book.Styles[id]));
        var store = s.Store;
        bool columns = range.Top == 0 && range.Bottom == CellRef.MaxRows - 1, rows = !columns && range.Left == 0 && range.Right == CellRef.MaxColumns - 1;
        if (!columns && !rows)
        {
            for (var row = range.Top; row <= range.Bottom; row++)
                for (var column = range.Left; column <= range.Right; column++)
                {
                    var c = CellAt(s, row, column);
                    c.Style = New(c.Style);
                    if (c.IsPlainBlank && c.Style == DefaultStyle(s, row, column)) Remove(s, row, column);
                    else Put(s, row, c);
                }
            return;
        }
        var cells = new List<(int Row, Cell Cell)>();
        for (var row = store.NextRow(range.Top); row >= 0 && row <= range.Bottom; row = store.NextRow(row + 1))
        {
            var here = store.Row(row);
            for (var i = CellStore.LowerBound(here, range.Left); i < here.Length && here[i].Column <= range.Right; i++) cells.Add((row, here[i]));
            // where a formatted row crosses the columns the row's format wins: those cells get one of their own
            if (columns && store.Properties(row).StyleId > 0 && range.Columns < CellRef.MaxColumns)
                for (var column = range.Left; column <= range.Right; column++)
                    if (CellStore.IndexOf(here, column) < 0) cells.Add((row, CellAt(s, row, column)));
        }
        if (rows)
        {
            // cells that show their column's format until now follow the row from now on
            foreach (var info in s.Columns)
                if (info.Style is not null)
                    for (var row = range.Top; row <= range.Bottom && range.Rows <= 4096; row++)
                        for (var column = info.First; column <= Math.Min(info.Last, info.First + 1023); column++)
                            if (!store.TryGet(row, column, out _) && store.Properties(row).StyleId == 0 && New(info.Style.Value) != New(0)) cells.Add((row, CellAt(s, row, column)));
            for (var row = range.Top; row <= range.Bottom; row++)
            {
                var id = New(store.Properties(row).StyleId is > 0 and var x ? x - 1 : 0) + 1;
                SetRow(s, row, (ref RowData r) => r.StyleId = id);
            }
        }
        else
        {
            SetColumns(s, EachColumn(s.Columns, range.Left, range.Right, c => c with { Style = New(c.Style ?? 0) is > 0 and var id ? id : null }));
            if (range.Columns == CellRef.MaxColumns)
                for (var row = store.NextRow(0); row >= 0; row = store.NextRow(row + 1))
                    if (store.Properties(row).StyleId is > 0 and var old)
                    {
                        var id = New(old - 1) + 1;
                        SetRow(s, row, (ref RowData r) => r.StyleId = id);
                    }
        }
        foreach (var (row, cell) in cells)
        {
            var c = cell;
            c.Style = New(c.Style);
            if (c.IsPlainBlank && c.Style == DefaultStyle(s, row, c.Column)) Remove(s, row, c.Column);
            else Put(s, row, c);
        }
    }

    /// <summary>Changes a stretch of columns; the list stays sorted, gaps get entries, equal neighbours become one.</summary>
    internal static Seq<ColumnInfo> EachColumn(Seq<ColumnInfo> columns, int first, int last, Func<ColumnInfo, ColumnInfo> change)
    {
        var list = new List<ColumnInfo>();
        var next = first; // the first column of the stretch not handled yet
        foreach (var c in columns)
        {
            if (c.Last < first || c.First > last)
            {
                if (c.First > last) Gap(last + 1);
                Add(c);
                continue;
            }
            if (c.First < first) Add(c with { Last = first - 1 });
            Gap(c.First);
            int from = Math.Max(c.First, first), to = Math.Min(c.Last, last);
            Add(change(c with { First = from, Last = to }));
            next = to + 1;
            if (c.Last > last) Add(c with { First = last + 1 });
        }
        Gap(last + 1);
        return Seq<ColumnInfo>.Of(list);

        void Gap(int before)
        {
            if (next >= before || next > last) return;
            Add(change(new ColumnInfo(next, Math.Min(before - 1, last))));
            next = before;
        }

        void Add(ColumnInfo c)
        {
            if (c.IsPlain) return;
            if (list.Count > 0 && list[^1].Last == c.First - 1 && list[^1] with { First = c.First, Last = c.Last } == c) list[^1] = list[^1] with { Last = c.Last };
            else list.Add(c);
        }
    }

    // the buttons of a tool bar: on when the active cell does not have it yet

    public void ToggleBold(Worksheet s, Seq<CellRange> ranges, CellRef active)
    {
        var on = !s.Style(active.Row, active.Column).Font.Bold;
        SetFormat(s, ranges, x => x with { Font = x.Font with { Bold = on } }, "Edit.Bold");
    }

    public void ToggleItalic(Worksheet s, Seq<CellRange> ranges, CellRef active)
    {
        var on = !s.Style(active.Row, active.Column).Font.Italic;
        SetFormat(s, ranges, x => x with { Font = x.Font with { Italic = on } }, "Edit.Italic");
    }

    public void ToggleUnderline(Worksheet s, Seq<CellRange> ranges, CellRef active, UnderlineKind kind = UnderlineKind.Single)
    {
        var to = s.Style(active.Row, active.Column).Font.Underline == kind ? UnderlineKind.None : kind;
        SetFormat(s, ranges, x => x with { Font = x.Font with { Underline = to } }, "Edit.Underline");
    }

    public void ToggleStrike(Worksheet s, Seq<CellRange> ranges, CellRef active)
    {
        var on = !s.Style(active.Row, active.Column).Font.Strike;
        SetFormat(s, ranges, x => x with { Font = x.Font with { Strike = on } }, "Edit.Strike");
    }

    public void ToggleWrap(Worksheet s, Seq<CellRange> ranges, CellRef active)
    {
        var on = !s.Style(active.Row, active.Column).Alignment.Wrap;
        SetFormat(s, ranges, x => x with { Alignment = x.Alignment with { Wrap = on, ShrinkToFit = !on && x.Alignment.ShrinkToFit } }, "Edit.Wrap");
    }

    /// <summary>A click on the pressed button goes back to the general alignment.</summary>
    public void ToggleAlignment(Worksheet s, Seq<CellRange> ranges, CellRef active, HorizontalAlign align)
    {
        var to = s.Style(active.Row, active.Column).Alignment.Horizontal == align ? HorizontalAlign.General : align;
        SetFormat(s, ranges, x => x with { Alignment = x.Alignment with { Horizontal = to, Indent = to is HorizontalAlign.Left or HorizontalAlign.Right or HorizontalAlign.Distributed ? x.Alignment.Indent : 0 } }, "Edit.Align");
    }

    /// <summary>Indent buttons: at least 0; a general alignment becomes left.</summary>
    public void ChangeIndent(Worksheet s, Seq<CellRange> ranges, int by) => SetFormat(s, ranges, x =>
    {
        var n = Math.Clamp(x.Alignment.Indent + by, 0, 250);
        return x with { Alignment = x.Alignment with { Indent = n, Horizontal = n > 0 && x.Alignment.Horizontal is not (HorizontalAlign.Left or HorizontalAlign.Right or HorizontalAlign.Distributed) ? HorizontalAlign.Left : x.Alignment.Horizontal } };
    }, "Edit.Indent");

    public void SetNumberFormat(Worksheet s, Seq<CellRange> ranges, string code) => SetFormat(s, ranges, x => x.WithFormat(code), "Edit.NumberFormat");

    /// <summary>One of the formats known by number (14 = short date of the region, 9 = percent…).</summary>
    public void SetNumberFormat(Worksheet s, Seq<CellRange> ranges, int builtIn) => SetFormat(s, ranges, x => WithBuiltIn(x, builtIn), "Edit.NumberFormat");

    /// <summary>"More / fewer decimals": a General number takes the decimals it shows as the start.</summary>
    public void ChangeDecimals(Worksheet s, Seq<CellRange> ranges, CellRef active, int by)
    {
        var code = _book.Styles.CodeOf(s.Style(active.Row, active.Column));
        if (NumberFormats.Get(code).IsGeneral)
        {
            var shown = s.Text(active.Row, active.Column).Text;
            var point = shown.IndexOf(_book.Culture.DecimalSeparator, StringComparison.Ordinal);
            var decimals = Math.Max(0, (point < 0 || shown.Contains('E') ? 0 : shown.Length - point - 1) + by);
            code = decimals == 0 ? "0" : "0." + new string('0', decimals);
        }
        else code = Formats.FormatCodes.WithDecimals(code, by);
        SetNumberFormat(s, ranges, code);
    }

    /// <summary>A named style: what it sets replaces the cells' own formats.</summary>
    public void ApplyNamedStyle(Worksheet s, Seq<CellRange> ranges, int named)
    {
        var n = _book.Styles.Named[named];
        SetFormat(s, ranges, x => (n.Applies == StyleParts.All ? n.Style with { QuotePrefix = x.QuotePrefix } : x with
        {
            Font = n.Applies.HasFlag(StyleParts.Font) ? n.Style.Font : x.Font, Fill = n.Applies.HasFlag(StyleParts.Fill) ? n.Style.Fill : x.Fill, Border = n.Applies.HasFlag(StyleParts.Border) ? n.Style.Border : x.Border,
            Alignment = n.Applies.HasFlag(StyleParts.Alignment) ? n.Style.Alignment : x.Alignment, NumberFormat = n.Applies.HasFlag(StyleParts.Number) ? n.Style.NumberFormat : x.NumberFormat,
            BuiltInFormat = n.Applies.HasFlag(StyleParts.Number) ? n.Style.BuiltInFormat : x.BuiltInFormat, Locked = n.Applies.HasFlag(StyleParts.Protection) ? n.Style.Locked : x.Locked,
        }) with { Named = named }, "Edit.Style");
    }

    /// <summary>
    /// Lines on edges of ranges as in Excel's border menu; a line of kind None takes them away. The touching edge of the neighbours is
    /// cleared, so the new line (or none) is what shows.
    /// </summary>
    public void SetBorders(Worksheet s, Seq<CellRange> ranges, BorderEdges edges, BorderLine line) => Edit("Edit.Borders", s, () =>
    {
        if (!line.IsSet) line = default;
        foreach (var range in ranges)
        {
            var r = Limit(s, range);
            for (var row = r.Top; row <= r.Bottom; row++)
                for (var column = r.Left; column <= r.Right; column++)
                {
                    bool left = edges.HasFlag(column == r.Left ? BorderEdges.Left : BorderEdges.InsideVertical), right = edges.HasFlag(column == r.Right ? BorderEdges.Right : BorderEdges.InsideVertical),
                        top = edges.HasFlag(row == r.Top ? BorderEdges.Top : BorderEdges.InsideHorizontal), bottom = edges.HasFlag(row == r.Bottom ? BorderEdges.Bottom : BorderEdges.InsideHorizontal),
                        up = edges.HasFlag(BorderEdges.DiagonalUp), down = edges.HasFlag(BorderEdges.DiagonalDown);
                    if (!(left || right || top || bottom || up || down)) continue;
                    Restyle(s, row, column, x =>
                    {
                        var b = x.Border;
                        bool u = up ? line.IsSet : b.DiagonalUp, d = down ? line.IsSet : b.DiagonalDown;
                        b = b with
                        {
                            Left = left ? line : b.Left, Right = right ? line : b.Right, Top = top ? line : b.Top, Bottom = bottom ? line : b.Bottom, DiagonalUp = u, DiagonalDown = d,
                            Diagonal = (up || down) && line.IsSet ? line : u || d ? b.Diagonal : default,
                        };
                        return x with { Border = b };
                    });
                }
            if (edges.HasFlag(BorderEdges.Left) && r.Left > 0) Neighbours(r with { Left = r.Left - 1, Right = r.Left - 1 }, b => b.Right.IsSet, b => b with { Right = default });
            if (edges.HasFlag(BorderEdges.Right) && r.Right < CellRef.MaxColumns - 1) Neighbours(r with { Left = r.Right + 1, Right = r.Right + 1 }, b => b.Left.IsSet, b => b with { Left = default });
            if (edges.HasFlag(BorderEdges.Top) && r.Top > 0) Neighbours(r with { Top = r.Top - 1, Bottom = r.Top - 1 }, b => b.Bottom.IsSet, b => b with { Bottom = default });
            if (edges.HasFlag(BorderEdges.Bottom) && r.Bottom < CellRef.MaxRows - 1) Neighbours(r with { Top = r.Bottom + 1, Bottom = r.Bottom + 1 }, b => b.Top.IsSet, b => b with { Top = default });
        }

        void Neighbours(CellRange area, Func<CellBorder, bool> has, Func<CellBorder, CellBorder> clear)
        {
            for (var row = area.Top; row <= area.Bottom; row++)
                for (var column = area.Left; column <= area.Right; column++)
                    if (has(s.Style(row, column).Border)) Restyle(s, row, column, x => x with { Border = clear(x.Border) });
        }
    });

    // ───────────── copying and moving ─────────────

    /// <summary>
    /// Copies cells to another place (also on another sheet), repeated until the target is full when that is a multiple of the source.
    /// Relative references move along. Rows a filter hides are left out: what is seen is pasted without gaps. With an operation the
    /// numbers are added to those already there (…); <paramref name="skipBlanks"/>: where the source is empty, what is there stays.
    /// </summary>
    public void Copy(Worksheet from, CellRange source, Worksheet to, CellRange target, PasteParts parts = PasteParts.Everything, bool transpose = false, PasteOperation operation = PasteOperation.None, bool skipBlanks = false)
    {
        from.WaitLoaded();
        Edit("Edit.Paste", to, () =>
        {
            if ((parts & (PasteParts.Formulas | PasteParts.Values)) == 0) KeepLooks(to);
            source = Limit(from, source);
            var seen = Shown(from, source);
            if (seen.Count == 0) return;
            var lines = seen.SelectMany(p => Enumerable.Range(p.Top, p.Rows)).ToArray();
            int rows = transpose ? source.Columns : lines.Length, columns = transpose ? lines.Length : source.Columns;
            var whole = target.Rows % rows == 0 && target.Columns % columns == 0 && target.Rows < CellRef.MaxRows && target.Columns < CellRef.MaxColumns;
            var area = whole ? target : new CellRange(target.Top, target.Left, target.Top + rows - 1, target.Left + columns - 1);
            if (area.Bottom >= CellRef.MaxRows || area.Right >= CellRef.MaxColumns) throw new SheetEditException(EditError.OutOfSheet);
            if ((parts & (PasteParts.Formulas | PasteParts.Values)) != 0)
            {
                KeepLocked(to, area);
                LeaveArray(to, area);
            }
            // everything is read before anything is written: source and target may overlap
            var cells = new Cell?[lines.Length, source.Columns];
            for (var r = 0; r < lines.Length; r++)
                for (var c = 0; c < source.Columns; c++)
                    cells[r, c] = from.Store.TryGet(lines[r], source.Left + c, out var x) && !(IsResult(from, lines[r], source.Left + c, source) && (parts & PasteParts.Formulas) != 0) ? x : new Cell(source.Left + c, DefaultStyle(from, lines[r], source.Left + c), CellKind.Blank, 0);
            // the other cells of an array formula get their values from its first one
            for (var r = 0; from.Arrays.Count > 0 && (parts & PasteParts.Formulas) != 0 && r < lines.Length; r++)
                for (var c = 0; c < source.Columns; c++)
                    if (from.ArrayAt(lines[r], source.Left + c) is { } a && Covers(source, a) && (a.Top != lines[r] || a.Left != source.Left + c)) cells[r, c] = new Cell(source.Left + c, cells[r, c]!.Value.Style, CellKind.Blank, 0);
            if ((parts & PasteParts.Merges) != 0) CopyMerges(from, seen, to, area, transpose);
            for (var row = area.Top; row <= area.Bottom; row++)
                for (var column = area.Left; column <= area.Right; column++)
                {
                    int r = (row - area.Top) % rows, c = (column - area.Left) % columns;
                    if (transpose) (r, c) = (c, r);
                    if (skipBlanks && IsBlank(from, cells[r, c]!.Value, lines[r])) continue;
                    if (operation != PasteOperation.None)
                    {
                        Compute(from, cells[r, c]!.Value, lines[r], to, row, column, parts, operation);
                        continue;
                    }
                    CopyCell(from, cells[r, c]!.Value, lines[r], to, row, column, parts, from.Arrays.Count > 0 && from.ArrayAt(lines[r], cells[r, c]!.Value.Column) is { } array && Covers(source, array));
                }
            for (var y = area.Top; y <= area.Bottom; y += rows)
                for (var x = area.Left; x <= area.Right; x += columns)
                    for (int i = 0, at = y; !transpose && i < seen.Count; at += seen[i++].Rows) CopyItems(from, seen[i], to, new CellRef(at, x), parts);
            if ((parts & PasteParts.ColumnWidths) != 0 && !transpose)
                for (var c = 0; c < area.Columns; c++)
                {
                    var info = from.Column(source.Left + c % columns);
                    SetColumns(to, EachColumn(to.Columns, area.Left + c, area.Left + c, i => i with { Width = info?.Width, CustomWidth = info?.CustomWidth ?? false }));
                }
        });
    }

    /// <summary>Cells that show what the source holds, now and later ("=Sheet1!A1").</summary>
    public void PasteLinks(Worksheet from, CellRange source, Worksheet to, CellRef at) => Edit("Edit.Paste", to, () =>
    {
        source = Limit(from, source);
        var lines = Shown(from, source).SelectMany(p => Enumerable.Range(p.Top, p.Rows)).ToArray();
        var area = new CellRange(at.Row, at.Column, at.Row + lines.Length - 1, at.Column + source.Columns - 1);
        if (lines.Length == 0) return;
        if (area.Bottom >= CellRef.MaxRows || area.Right >= CellRef.MaxColumns) throw new SheetEditException(EditError.OutOfSheet);
        KeepLocked(to, area);
        LeaveArray(to, area);
        var sheet = from == to ? "" : ReferenceText.Prefix(null, from.Name, null);
        var single = source.IsSingle;
        for (var r = 0; r < lines.Length; r++)
            for (var c = 0; c < source.Columns; c++)
            {
                var cell = new CellRef(lines[r], source.Left + c);
                SetFormulaText(to, at.Row + r, CellAt(to, at.Row + r, at.Column + c), sheet + (single ? $"${CellRef.ColumnName(cell.Column)}${cell.Row + 1}" : cell.ToString()));
            }
    });

    private static bool IsBlank(Worksheet s, in Cell c, int row) => s.ValueOf(c).IsEmpty && (c.Extra == 0 || s.FormulaOf(c, row, c.Column) is null);

    /// <summary>Pasting with an operation: numbers are computed at once, formulas get the other side written behind them. Texts take no part.</summary>
    private void Compute(Worksheet from, Cell source, int sourceRow, Worksheet to, int row, int column, PasteParts parts, PasteOperation operation)
    {
        if ((parts & PasteParts.Formats) != 0) CopyCell(from, source, sourceRow, to, row, column, parts & (PasteParts.Formats | PasteParts.NoBorders));
        CellValue add = from.ValueOf(source), here = to.Value(row, column);
        var typed = (parts & PasteParts.Formulas) != 0 && source.Extra != 0 && from.FormulaOf(source, sourceRow, source.Column) is { } f ? References.Offset(f, row - sourceRow, column - source.Column) : null;
        var own = to.Formula(row, column);
        if (typed is null && add.Kind is not (ValueKind.Number or ValueKind.Empty) || own is null && here.Kind is not (ValueKind.Number or ValueKind.Empty)) return;
        var sign = operation switch { PasteOperation.Add => '+', PasteOperation.Subtract => '-', PasteOperation.Multiply => '*', _ => '/' };
        if (typed is not null || own is not null)
        {
            string Side(string? formula, in CellValue v) => formula is not null ? "(" + formula + ")" : (v.IsEmpty ? 0 : v.Number).ToString("R", CultureInfo.InvariantCulture) is var n && n[0] == '-' ? "(" + n + ")" : n;
            SetFormulaText(to, row, CellAt(to, row, column), here.IsEmpty && own is null && operation == PasteOperation.Add ? typed! : Side(own, here) + sign + Side(typed, add));
            return;
        }
        double a = here.IsEmpty ? 0 : here.Number, b = add.IsEmpty ? 0 : add.Number;
        if (here.IsEmpty && add.IsEmpty) return;
        var result = operation switch { PasteOperation.Add => Values.Add(a, b), PasteOperation.Subtract => Values.Add(a, -b), PasteOperation.Multiply => a * b, _ => b == 0 ? double.NaN : a / b };
        Put(to, row, CellOf(to, column, CellAt(to, row, column).Style, double.IsNaN(result) ? CellValue.Of(CellError.Div0) : double.IsFinite(result) ? CellValue.Of(result) : CellValue.Of(CellError.Num)));
    }

    private void CopyMerges(Worksheet from, IReadOnlyList<CellRange> sources, Worksheet to, CellRange area, bool transpose)
    {
        KeepPivots(to, area);
        var list = new List<CellRange>();
        int all = sources.Sum(p => p.Rows), rows = transpose ? sources[0].Columns : all, columns = transpose ? all : sources[0].Columns, before = 0;
        foreach (var source in sources)
        {
            foreach (var m in from.Merges)
            {
                if (!Covers(source, m)) continue;
                for (var y = area.Top; y <= area.Bottom; y += rows)
                    for (var x = area.Left; x <= area.Right; x += columns)
                    {
                        int top = m.Top - source.Top + before, left = m.Left - source.Left;
                        list.Add(transpose ? new CellRange(y + left, x + top, y + left + m.Columns - 1, x + top + m.Rows - 1) : new CellRange(y + top, x + left, y + top + m.Rows - 1, x + left + m.Columns - 1));
                    }
            }
            before += source.Rows;
        }
        foreach (var m in to.Merges)
            if (m.Intersects(area) && !Covers(area, m)) throw new SheetEditException(EditError.MergedCells);
        var kept = to.Merges.Where(m => !m.Intersects(area));
        SetMerges(to, list.Count == 0 ? kept : Seq<CellRange>.Of(((IEnumerable<CellRange>)kept).Concat(list)));
    }

    /// <param name="whole">All cells of an array formula are copied, not only its first one.</param>
    private void CopyCell(Worksheet from, Cell source, int sourceRow, Worksheet to, int row, int column, PasteParts parts, bool whole = false)
    {
        var old = CellAt(to, row, column);
        var cell = old;
        if ((parts & (PasteParts.Formulas | PasteParts.Values)) != 0)
        {
            var value = from.ValueOf(source);
            var rich = source.Kind == CellKind.Text && (source.Extra == 0 || from.Extras[source.Extra].Text is null);
            cell = rich ? new Cell(column, old.Style, source.Kind, source.Number) : CellOf(to, column, old.Style, value);
            if ((parts & PasteParts.Formulas) != 0 && source.Extra != 0 && from.FormulaOf(source, sourceRow, source.Column) is { } f)
            {
                var info = from.Extras[source.Extra].Info;
                var extra = new CellExtra { Text = value.Kind == ValueKind.Text ? value.Text : null };
                if (info is FormulaTemplate t && from == to) extra.Info = t; // the same formula seen from another cell
                else extra.Formula = References.Offset(f, row - sourceRow, column - source.Column);
                if (info is ArrayFormula a) extra.Info = a.Dynamic || !whole ? a.Copy(empty: true) : a.Copy();
                cell = new Cell(column, old.Style, source.Kind, source.Kind == CellKind.Text ? 0 : source.Number, to.Extras.Add(extra));
            }
        }
        if ((parts & PasteParts.Formats) != 0)
        {
            // what may be changed on a protected sheet stays changeable
            cell.Style = to.Protection is { Enabled: true } && _book.Styles[old.Style] is var was && _book.Styles[source.Style] is var now && (now.Locked, now.FormulaHidden) != (was.Locked, was.FormulaHidden)
                ? _book.Styles.Add(now with { Locked = was.Locked, FormulaHidden = was.FormulaHidden }) : source.Style;
            if ((parts & PasteParts.NoBorders) != 0) cell.Style = _book.Styles.Add(_book.Styles[cell.Style] with { Border = _book.Styles[old.Style].Border });
        }
        else if ((parts & PasteParts.NumberFormats) != 0 && _book.Styles[source.Style] is var shown) cell.Style = _book.Styles.Add(_book.Styles[old.Style] with { NumberFormat = shown.NumberFormat, BuiltInFormat = shown.BuiltInFormat });
        if (cell.IsPlainBlank && cell.Style == DefaultStyle(to, row, column)) Remove(to, row, column);
        else Put(to, row, cell);
    }

    /// <summary>Ranges side by side or below each other as one.</summary>
    internal static Seq<CellRange> Joined(IEnumerable<CellRange> ranges)
    {
        var list = ranges.ToList();
        for (var i = 0; i < list.Count; i++)
            for (var j = 0; j < list.Count; j++)
            {
                if (i == j) continue;
                CellRange a = list[i], b = list[j];
                if (!(Covers(a, b) || a.Left == b.Left && a.Right == b.Right && b.Top <= a.Bottom + 1 && b.Bottom >= a.Top - 1 || a.Top == b.Top && a.Bottom == b.Bottom && b.Left <= a.Right + 1 && b.Right >= a.Left - 1)) continue;
                list[i] = a.Union(b);
                list.RemoveAt(j);
                (i, j) = (-1, list.Count); // begin again: it may touch others now
            }
        return Seq<CellRange>.Of(list);
    }

    /// <summary>Rules, validations and notes of the source for a copy at another place.</summary>
    private void CopyItems(Worksheet from, CellRange source, Worksheet to, CellRef at, PasteParts parts)
    {
        int dr = at.Row - source.Top, dc = at.Column - source.Left;
        var area = new CellRange(at.Row, at.Column, at.Row + source.Rows - 1, at.Column + source.Columns - 1);
        if (from == to && dr == 0 && dc == 0) return;
        if ((parts & PasteParts.Rules) != 0)
        {
            var add = Parts(from.Rules, r => r.Ranges).Select(p => Separate(p.Item) with { Ranges = p.Ranges, Extended = false, Formulas = Seq<string>.Of(((IEnumerable<string>)p.Item.Formulas).Select(f => Rebase(f, p.Item.Origin, p.Ranges))) }).ToArray();
            var kept = to.Rules.Map(r => Without(r.Ranges, area) is var left && left == r.Ranges ? r : left.Count == 0 ? null : r with { Ranges = left });
            // the same rule on more cells stays one rule
            var list = ((IEnumerable<ConditionalFormat>)kept).ToList();
            foreach (var a in add)
            {
                var same = from == to ? list.FindIndex(r => r.Kind == a.Kind && r.Priority == a.Priority && r.Style == a.Style) : -1;
                if (same >= 0) list[same] = list[same] with { Ranges = Joined(((IEnumerable<CellRange>)list[same].Ranges).Concat(a.Ranges)) };
                else list.Add(a);
            }
            if (add.Length > 0 || kept != to.Rules) SetRules(to, Seq<ConditionalFormat>.Of(list));
        }
        if ((parts & PasteParts.Validations) != 0)
        {
            var add = Parts(from.Validations, v => v.Ranges).Select(p => p.Item with { Ranges = p.Ranges, Formula1 = p.Item.Formula1 is { } x ? Rebase(x, OriginOf(p.Item.Ranges), p.Ranges) : null, Formula2 = p.Item.Formula2 is { } y ? Rebase(y, OriginOf(p.Item.Ranges), p.Ranges) : null }).ToArray();
            var kept = to.Validations.Map(v => Without(v.Ranges, area) is var left && left == v.Ranges ? v : left.Count == 0 ? null : v with { Ranges = left });
            if (add.Length > 0 || kept != to.Validations) SetValidations(to, Seq<DataValidation>.Of(((IEnumerable<DataValidation>)kept).Concat(add)));
        }
        if ((parts & PasteParts.Links) != 0)
        {
            var links = ((IEnumerable<Hyperlink>)from.Hyperlinks).Where(h => Covers(source, h.Range)).Select(h => h with { Range = new CellRange(h.Range.Top + dr, h.Range.Left + dc, h.Range.Bottom + dr, h.Range.Right + dc) }).ToArray();
            var kept = to.Hyperlinks.Where(h => !Covers(area, h.Range));
            if (links.Length > 0 || kept != to.Hyperlinks) SetHyperlinks(to, Join(kept, links));
        }
        if ((parts & PasteParts.Notes) != 0)
        {
            CellRef There(CellRef c) => new(c.Row + dr, c.Column + dc);
            var add = ((IEnumerable<CellNote>)from.Notes).Where(n => !n.IsConversation && source.Contains(n.Cell.Row, n.Cell.Column)).Select(n => n with { Cell = There(n.Cell), Anchor = default }).ToArray();
            var talks = Renumbered(((IEnumerable<ThreadedComment>)from.Comments).Where(c => source.Contains(c.Cell.Row, c.Cell.Column)), There);
            if (add.Length + talks.Length > 0)
            {
                SetComments(to, Join(to.Comments.Where(c => !area.Contains(c.Cell.Row, c.Cell.Column)), talks));
                var plain = talks.Select(c => c.Cell).Distinct().Select(c => PlainConversation(to.ThreadAt(c.Row, c.Column), null));
                SetNotes(to, Join(to.Notes.Where(n => !area.Contains(n.Cell.Row, n.Cell.Column)), add.Concat(plain)));
            }
        }

        IEnumerable<(T Item, Seq<CellRange> Ranges)> Parts<T>(Seq<T> items, Func<T, Seq<CellRange>> ranges)
        {
            foreach (var i in (IEnumerable<T>)items)
            {
                var parts = ((IEnumerable<CellRange>)ranges(i)).Where(r => r.Intersects(source)).Select(r => new CellRange(Math.Max(r.Top, source.Top) + dr, Math.Max(r.Left, source.Left) + dc, Math.Min(r.Bottom, source.Bottom) + dr, Math.Min(r.Right, source.Right) + dc)).ToArray();
                if (parts.Length > 0) yield return (i, parts);
            }
        }

        static string Rebase(string f, CellRef origin, Seq<CellRange> ranges)
        {
            int row = int.MaxValue, column = int.MaxValue;
            foreach (var r in ranges) (row, column) = (Math.Min(row, r.Top), Math.Min(column, r.Left));
            return References.Offset(f, row - origin.Row, column - origin.Column);
        }
    }

    /// <summary>
    /// Moves cells (cut and paste, dragging): formulas pointing at them follow, formulas pointing at what they cover lose it.
    /// </summary>
    public void Move(Worksheet from, CellRange source, Worksheet to, CellRef at)
    {
        from.WaitLoaded();
        Edit("Edit.Move", to, () =>
        {
            source = Limit(from, source);
            var target = new CellRange(at.Row, at.Column, at.Row + source.Rows - 1, at.Column + source.Columns - 1);
            if (target.Bottom >= CellRef.MaxRows || target.Right >= CellRef.MaxColumns) throw new SheetEditException(EditError.OutOfSheet);
            if (from == to && target == source) return;
            foreach (var m in from.Merges)
                if (m.Intersects(source) && !Covers(source, m)) throw new SheetEditException(EditError.MergedCells);
            foreach (var m in to.Merges)
                if (m.Intersects(target) && !Covers(target, m) && !(from == to && Covers(source, m))) throw new SheetEditException(EditError.MergedCells);
            foreach (var t in from.Tables)
                if (t.Range.Intersects(source) && !Covers(source, t.Range) && source.Intersects(t.Range with { Bottom = t.Range.Top })) throw new SheetEditException(EditError.Table);
            KeepLocked(from, source);
            KeepLocked(to, target);
            _guarded = null;
            // a whole pivot table moves along: it is not in the way of its own move
            var pivots = ((IEnumerable<PivotArea>)from.Pivots).Where(p => Covers(source, p.Range)).ToArray();
            SetPivots(from, from.Pivots.Where(p => !Covers(source, p.Range)));
            LeaveArray(from, source);
            LeaveArray(to, target);
            SetPivots(to, Join(to.Pivots, pivots.Select(p => p with { Range = new CellRange(p.Range.Top - source.Top + target.Top, p.Range.Left - source.Left + target.Left, p.Range.Bottom - source.Top + target.Top, p.Range.Right - source.Left + target.Left) })));
            if (pivots.Length > 0) _book.SlicersTouched = true;
            if (pivots.Length > 0 && from != to) foreach (var p in pivots) EachPivotChart(from.Name, p.Name, xml => Pivots.PivotCharts.WithSource(xml, to.Name, p.Name));
            _open!.Rewritten = true;
            foreach (var list in new[] { _open.Before, _open.After }) // formulas over parts of both places keep their text
            {
                list.Add((from, source));
                list.Add((to, target));
            }
            var cells = new List<(int Row, Cell Cell)>();
            for (var row = from.Store.NextRow(source.Top); row >= 0 && row <= source.Bottom; row = from.Store.NextRow(row + 1))
                foreach (var c in from.Store.Row(row))
                    if (c.Column >= source.Left && c.Column <= source.Right && !IsResult(from, row, c.Column)) cells.Add((row, c));
            var change = new MoveCells(from.Name, source, to.Name, at);
            // the formulas that move
            var moved = new List<(int Row, Cell Cell)>();
            foreach (var (row, c) in cells)
            {
                var cell = c;
                cell.Column = c.Column - source.Left + target.Left;
                if (c.Extra != 0)
                {
                    var x = from.Extras[c.Extra];
                    if (from.FormulaOf(c, row, c.Column) is { } f) x.Formula = References.Adjust(f, from.Name, change, to.Name);
                    x.Info = x.Info is ArrayFormula a ? a.Copy(empty: a.Dynamic)
                        : x.Info is CellAttributes ? x.Info : null;
                    cell.Extra = to.Extras.Add(x);
                }
                moved.Add((row - source.Top + target.Top, cell));
            }
            foreach (var (row, c) in cells) Remove(from, row, c.Column);
            if (from.Protection is { Enabled: true })
                foreach (var (row, c) in cells) // nothing on a protected sheet is locked by moving something away
                    Put(from, row, new Cell(c.Column, _book.Styles.Add(CellStyle.Default with { Locked = _book.Styles[c.Style].Locked, FormulaHidden = _book.Styles[c.Style].FormulaHidden }), CellKind.Blank, 0));
            // the others, seen from where they stand
            var (ruled, ruledChecks) = (from.Rules, from.Validations);
            RewriteAll((f, sheet) => References.Adjust(f, sheet, change), skip: null);
            for (var row = to.Store.NextRow(target.Top); row >= 0 && row <= target.Bottom; row = to.Store.NextRow(row + 1))
                foreach (var c in to.Store.Row(row).ToArray())
                    if (c.Column >= target.Left && c.Column <= target.Right) Remove(to, row, c.Column);
            foreach (var (row, c) in moved) Put(to, row, c);
            MoveItems(from, source, to, target, ruled, ruledChecks, change);
        });
    }

    /// <param name="ruled">The rules and checks with their formulas as they were before the move.</param>
    private void MoveItems(Worksheet from, CellRange source, Worksheet to, CellRange target, Seq<ConditionalFormat> ruled, Seq<DataValidation> ruledChecks, MoveCells change)
    {
        int dr = target.Top - source.Top, dc = target.Left - source.Left;
        CellRange By(CellRange r) => new(r.Top + dr, r.Left + dc, r.Bottom + dr, r.Right + dc);
        CellRef ByCell(CellRef c) => new(c.Row + dr, c.Column + dc);
        var merges = ((IEnumerable<CellRange>)from.Merges).Where(m => Covers(source, m)).ToArray();
        var links = ((IEnumerable<Hyperlink>)from.Hyperlinks).Where(h => Covers(source, h.Range)).ToArray();
        var notes = ((IEnumerable<CellNote>)from.Notes).Where(n => source.Contains(n.Cell.Row, n.Cell.Column)).ToArray();
        var comments = ((IEnumerable<ThreadedComment>)from.Comments).Where(n => source.Contains(n.Cell.Row, n.Cell.Column)).ToArray();
        var tables = ((IEnumerable<SheetTable>)from.Tables).Where(t => Covers(source, t.Range)).ToArray();
        var rules = ((IEnumerable<ConditionalFormat>)ruled).Where(r => r.Ranges.IndexOf(x => x.Intersects(source)) >= 0).ToArray();
        var validations = ((IEnumerable<DataValidation>)ruledChecks).Where(r => r.Ranges.IndexOf(x => x.Intersects(source)) >= 0).ToArray();
        SetMerges(from, from.Merges.Where(m => !Covers(source, m)));
        SetHyperlinks(from, from.Hyperlinks.Where(h => !Covers(source, h.Range)));
        SetNotes(from, from.Notes.Where(n => !source.Contains(n.Cell.Row, n.Cell.Column)));
        SetComments(from, from.Comments.Where(n => !source.Contains(n.Cell.Row, n.Cell.Column)));
        SetTables(from, from.Tables.Where(t => !Covers(source, t.Range)));
        if (rules.Length > 0) SetRules(from, KeepOf(from.Rules, ruled, r => r.Ranges, (r, left) => Part(r, left, from.Name) with { Ranges = left }));
        if (validations.Length > 0) SetValidations(from, KeepOf(from.Validations, ruledChecks, v => v.Ranges, (v, left) => CheckPart(v, left, from.Name) with { Ranges = left }));
        SetMerges(to, Join(to.Merges.Where(m => !m.Intersects(target)), merges.Select(By)));
        SetHyperlinks(to, Join(to.Hyperlinks.Where(h => !Covers(target, h.Range)), links.Select(h => h with { Range = By(h.Range) })));
        SetNotes(to, Join(to.Notes.Where(n => !target.Contains(n.Cell.Row, n.Cell.Column)), notes.Select(n => n with { Cell = ByCell(n.Cell), Anchor = default })));
        SetComments(to, Join(to.Comments.Where(n => !target.Contains(n.Cell.Row, n.Cell.Column)), comments.Select(n => n with { Cell = ByCell(n.Cell) })));
        SetTables(to, Join(to.Tables, tables.Select(t => t with { Range = By(t.Range), Filter = t.Filter is { } f ? f with { Range = By(f.Range) } : null })));
        if (rules.Length > 0) SetRules(to, Join(to.Rules, rules.Select(r => Part(from != to || Covers(source, r) ? r : Separate(r), Taken(r.Ranges), to.Name) with { Ranges = Inside(r.Ranges) })));
        if (validations.Length > 0) SetValidations(to, Join(to.Validations, validations.Select(v => CheckPart(v, Taken(v.Ranges), to.Name) with { Ranges = Inside(v.Ranges) })));

        Seq<CellRange> Taken(Seq<CellRange> ranges) => Seq<CellRange>.Of(((IEnumerable<CellRange>)ranges).Where(r => r.Intersects(source))
            .Select(r => new CellRange(Math.Max(r.Top, source.Top), Math.Max(r.Left, source.Left), Math.Min(r.Bottom, source.Bottom), Math.Min(r.Right, source.Right))));

        Seq<CellRange> Inside(Seq<CellRange> ranges) => Seq<CellRange>.Of(((IEnumerable<CellRange>)Taken(ranges)).Select(By));

        // what stays, read from its own first cell on; the lists have the same order
        Seq<T> KeepOf<T>(Seq<T> now, Seq<T> before, Func<T, Seq<CellRange>> ranges, Func<T, Seq<CellRange>, T> part) where T : class
        {
            var next = new List<T>(now.Count);
            for (var i = 0; i < now.Count; i++)
            {
                var left = Without(ranges(now[i]), source);
                if (left == ranges(now[i])) next.Add(now[i]);
                else if (left.Count > 0) next.Add(part(before[i], left));
            }
            return Seq<T>.Of(next);
        }

        // a part of a rule: its formulas say for the first cell of the part what they said for that cell before
        string Read(string f, CellRef origin, Seq<CellRange> part, string sheet) => OriginOf(part) is var o ? References.Adjust(References.Offset(f, o.Row - origin.Row, o.Column - origin.Column), from.Name, change, sheet) : f;

        ConditionalFormat Part(ConditionalFormat r, Seq<CellRange> part, string sheet) => Rule(r, f => Read(f, r.Origin, part, sheet));

        DataValidation CheckPart(DataValidation v, Seq<CellRange> part, string sheet)
        {
            var origin = OriginOf(v.Ranges);
            return v with { Formula1 = v.Formula1 is { } a ? Read(a, origin, part, sheet) : null, Formula2 = v.Formula2 is { } b ? Read(b, origin, part, sheet) : null };
        }
    }

    private static bool Covers(CellRange area, ConditionalFormat r) => r.Ranges.IndexOf(x => !Covers(area, x)) < 0;

    /// <summary>A rule that becomes two: the halves of a data bar in the file are joined by an id, which only one of them can keep.</summary>
    private static ConditionalFormat Separate(ConditionalFormat r) => r.DataBar is { ExtendedId: not null } b ? r with { DataBar = b with { ExtendedId = NewId() } } : r;

    private static string NewId() => "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}";

    private static Seq<T> Join<T>(Seq<T> a, IEnumerable<T> b) => b.ToArray() is { Length: > 0 } add ? Seq<T>.Of(((IEnumerable<T>)a).Concat(add)) : a;
}
