using BetterNotepad.Office;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Wpf.Selecting;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>Commands only the ribbon and dialogs have: tables, rules, page setup, going to special cells.</summary>
public sealed partial class WorkbookView
{
    public void ToggleAlignment(HorizontalAlign align) => Try(() => Editor.ToggleAlignment(Sheet!, SelectedShown, Selection!.Active, align));

    public void ChangeIndent(int by) => Try(() => Editor.ChangeIndent(Sheet!, SelectedShown, by));

    /// <summary>A named cell style ("Good", "Heading 1") for the selection.</summary>
    public void ApplyStyle(string name)
    {
        var i = _book?.Styles.Named.IndexOf(n => string.Equals(n.Name, name, StringComparison.OrdinalIgnoreCase)) ?? -1;
        if (i >= 0) Try(() => Editor.ApplyNamedStyle(Sheet!, SelectedShown, i));
    }

    public void HideSheet() => Try(() => Editor.SetVisibility(Sheet!, SheetVisibility.Hidden), cells: false);

    // ───────────── functions ─────────────

    private static readonly List<string> Recent = ["SUM", "AVERAGE", "IF", "COUNT", "MAX", "MIN", "VLOOKUP", "XLOOKUP"];

    /// <summary>English names of the functions used last.</summary>
    public IReadOnlyList<string> RecentFunctions => Recent;

    /// <summary>Puts a function with open brackets into the cell; its arguments are explained while they are typed.</summary>
    /// <param name="name">English or Polish name.</param>
    public void InsertFunction(string name)
    {
        if (FunctionCatalog.Find(name) is not { } f) return;
        Recent.Remove(f.Name);
        Recent.Insert(0, f.Name);
        if (Recent.Count > 12) Recent.RemoveAt(12);
        InsertText("=" + f.NameIn(Locale.Polish) + "()", caretBack: 1);
        UpdateHint();
    }

    // ───────────── tables ─────────────

    /// <summary>Makes a table of the selected cells or of the block around the active one.</summary>
    /// <param name="style">"TableStyleMedium2"…; null = the workbook's usual one.</param>
    public void MakeTable(string? style = null) => MakeTable(style, null);

    /// <param name="hasHeader">null = looks at the cells.</param>
    public void MakeTable(string? style, bool? hasHeader)
    {
        if (_state is null) return;
        var a = Selection!.Active;
        var range = Selection.IsSingleCell ? WorkbookEditor.CurrentRegion(Sheet!, a.Row, a.Column) : Selection.Current;
        Try(() => Editor.CreateTable(Sheet!, range, hasHeader ?? WorkbookEditor.HasHeader(Sheet!, range), style));
    }

    public void ChangeTable(Func<SheetTable, SheetTable> change)
    {
        if (Info?.Table is not { } t) return;
        var n = change(t);
        Try(() => Editor.SetTableLook(Sheet!, t, n.StyleName, n.RowStripes, n.ColumnStripes, n.FirstColumn, n.LastColumn));
    }

    public void RenameTable(string name)
    {
        if (Info?.Table is { } t && name != t.Name) Try(() => Editor.RenameTable(Sheet!, t, name));
    }

    public void ToggleTotals()
    {
        if (Info?.Table is { } t) Try(() => Editor.SetTotalsRow(Sheet!, t, !t.HasTotals));
    }

    /// <summary>Without its heading a table keeps the names of its columns for formulas; the filter goes with it.</summary>
    public void ToggleHeader()
    {
        if (Info?.Table is { } t) Try(() => Editor.SetHeaderRow(Sheet!, t, !t.HasHeader));
    }

    /// <summary>The table becomes ordinary cells again.</summary>
    public void ConvertTable()
    {
        if (Info?.Table is { } t) Try(() => Editor.TableToRange(Sheet!, t));
    }

    // ───────────── rules ─────────────

    /// <summary>Adds a conditional format for the selected cells.</summary>
    public void AddRule(ConditionalFormat rule) => Try(() => Editor.AddRule(Sheet!, rule with { Ranges = Selected }));

    public void ClearRules(bool onlySelection) => Try(() => Editor.ClearRules(Sheet!, onlySelection ? Selected : default));

    public void ClearValidation() => Try(() => Editor.SetValidation(Sheet!, new DataValidation(ValidationKind.Any, Selected)));

    // ───────────── groups ─────────────

    /// <summary>Folds or unfolds the group of rows (or columns) around the active cell.</summary>
    public void FoldGroup(bool fold)
    {
        if (_state is null) return;
        var sheet = Sheet!;
        var a = Selection!.Active;
        int Row(int i) => i < 0 ? 0 : sheet.RowOutline(i);
        int Column(int i) => i < 0 ? 0 : sheet.Column(i)?.Outline ?? 0;
        // the active cell stands in the group, or on the row that sums it up
        foreach (var at in new[] { a.Row, sheet.SummaryBelow ? a.Row - 1 : a.Row + 1 })
            if (Row(at) is > 0 and var level)
            {
                int first = at, last = at;
                while (Row(first - 1) >= level) first--;
                while (Row(last + 1) >= level) last++;
                Try(() => Editor.SetRowsCollapsed(sheet, first, last, fold));
                return;
            }
        foreach (var at in new[] { a.Column, sheet.SummaryRight ? a.Column - 1 : a.Column + 1 })
            if (Column(at) is > 0 and var level)
            {
                int first = at, last = at;
                while (Column(first - 1) >= level) first--;
                while (Column(last + 1) >= level) last++;
                Try(() => Editor.SetColumnsCollapsed(sheet, first, last, fold));
                return;
            }
    }

    // ───────────── page ─────────────

    public void SetPage(Func<PageSetup, PageSetup> change) => Try(() => Editor.SetPageSetup(Sheet!, change(Sheet!.Page)));

    public void SetPrintArea()
    {
        if (!Try(() => Editor.SetPrintArea(Sheet!, Selected))) return;
        ShowPrintArea();
    }

    public void ClearPrintArea()
    {
        if (!Try(() => Editor.SetPrintArea(Sheet!, default))) return;
        ShowPrintArea();
    }

    /// <summary>Page breaks above and left of the active cell.</summary>
    public void ChangeBreaks(bool add)
    {
        var a = Selection!.Active;
        SetPage(p =>
        {
            Seq<int> Changed(Seq<int> list, int at) => at == 0 ? list : add ? ((IEnumerable<int>)list).Append(at).Distinct().Order().ToArray() : list.Where(x => x != at);
            return p with { RowBreaks = Changed(p.RowBreaks, a.Row), ColumnBreaks = Changed(p.ColumnBreaks, a.Column) };
        });
    }

    /// <summary>Lines of the page breaks and around the print area; <paramref name="rows"/> / <paramref name="columns"/>: automatic breaks the print layout found.</summary>
    public void ShowPageBreaks(IReadOnlyList<int>? rows = null, IReadOnlyList<int>? columns = null)
    {
        _autoBreaks = (rows ?? [], columns ?? []);
        ShowPrintArea();
    }

    private (IReadOnlyList<int> Rows, IReadOnlyList<int> Columns) _autoBreaks = ([], []);

    private void ShowPrintArea()
    {
        if (Sheet is not { } s) return;
        var page = s.Page;
        _surface.RowBreaks = [.. page.RowBreaks.Span.ToArray().Select(i => (i, true)), .. _autoBreaks.Rows.Select(i => (i, false))];
        _surface.ColumnBreaks = [.. page.ColumnBreaks.Span.ToArray().Select(i => (i, true)), .. _autoBreaks.Columns.Select(i => (i, false))];
        List<CellRange> areas = [];
        foreach (var n in _book!.Names)
            if (ReferenceEquals(n.Sheet, s) && string.Equals(n.Name, DefinedName.PrintArea, StringComparison.OrdinalIgnoreCase))
                foreach (var t in Tokenizer.Tokenize(n.Formula))
                    if (t.Ref is { } reference && new Editing.TypedReference(0, 0, reference, 0).Range is { } r) areas.Add(r);
        _surface.PrintArea = areas;
        _surface.InvalidateOver();
    }

    // ───────────── special cells ─────────────

    /// <summary>Selects all cells of a kind inside the selection (one cell: the whole sheet): "formulas", "constants", "blanks", "comments".</summary>
    public void SelectSpecial(string what)
    {
        if (_state is not { } st || UsedArea is not { } used) return;
        var sheet = st.Content.Sheet;
        List<CellRange> found = [];
        void Add(int row, int column)
        {
            if (found.Count > 0 && found[^1] is var l && l.Bottom == row && l.Top == row && l.Right == column - 1) found[^1] = l with { Right = column };
            else found.Add(new CellRange(row, column, row, column));
        }
        var areas = Selection!.IsSingleCell ? [used] : SelectionModel.Disjoint(Selection.Ranges);
        foreach (var area in areas)
        {
            var r = new CellRange(Math.Max(area.Top, 0), Math.Max(area.Left, 0), Math.Min(area.Bottom, used.Bottom), Math.Min(area.Right, used.Right));
            if (r.Bottom < r.Top || r.Right < r.Left) continue;
            switch (what)
            {
                case "blanks":
                    for (var row = r.Top; row <= r.Bottom && found.Count < 20_000; row++)
                        for (var c = r.Left; c <= r.Right; c++)
                            if (!st.Content.HasContent(row, c)) Add(row, c);
                    break;
                case "comments":
                    foreach (var c in ((IEnumerable<CellNote>)sheet.Notes).Select(n => n.Cell).Concat(((IEnumerable<ThreadedComment>)sheet.Comments).Select(n => n.Cell)).Distinct().Order())
                        if (r.Contains(c.Row, c.Column)) Add(c.Row, c.Column);
                    break;
                default:
                    var formulas = what == "formulas";
                    sheet.ForEachCell(r, (in SheetCell c) =>
                    {
                        if (found.Count < 20_000 && c.HasFormula == formulas && (formulas || !c.Value.IsEmpty)) Add(c.Row, c.Column);
                    });
                    break;
            }
        }
        if (found.Count == 0)
        {
            Say("error.NothingToDo");
            return;
        }
        found = Stacked(found);
        Selection.Select(found, found[0].TopLeft);
        Reveal(found[0].TopLeft);
    }

    /// <summary>Equal pieces of rows below each other become one block, so a full column is one range.</summary>
    private static List<CellRange> Stacked(List<CellRange> rows)
    {
        var open = new Dictionary<(int, int), int>();
        List<CellRange> blocks = [];
        foreach (var r in rows)
        {
            if (open.TryGetValue((r.Left, r.Right), out var i) && blocks[i].Bottom == r.Top - 1) blocks[i] = blocks[i] with { Bottom = r.Bottom };
            else
            {
                open[(r.Left, r.Right)] = blocks.Count;
                blocks.Add(r);
            }
        }
        return blocks;
    }

    /// <summary>The next cell showing an error, row by row, from the start again after the last one.</summary>
    public void NextError()
    {
        if (_state is null || UsedArea is not { } used) return;
        var a = Selection!.Active;
        CellRef? first = null, next = null;
        Sheet!.ForEachCell(used, (in SheetCell c) =>
        {
            if (!c.Value.IsError || next is not null) return;
            var at = new CellRef(c.Row, c.Column);
            first ??= at;
            if (at.CompareTo(a) > 0) next = at;
        });
        if ((next ?? first) is not { } to)
        {
            Say("error.NothingToDo");
            return;
        }
        Selection.Select(to);
        Reveal(to);
    }

    /// <summary>To the next (1) or previous (-1) cell with a note or conversation.</summary>
    public void GoToNote(int step)
    {
        if (_state is null) return;
        var all = ((IEnumerable<CellNote>)Sheet!.Notes).Select(n => n.Cell).Concat(((IEnumerable<ThreadedComment>)Sheet.Comments).Select(c => c.Cell)).Distinct().Order().ToArray();
        if (all.Length == 0) return;
        var a = Selection!.Active;
        var to = step > 0 ? all.Where(c => c.CompareTo(a) > 0).DefaultIfEmpty(all[0]).First() : all.Where(c => c.CompareTo(a) < 0).DefaultIfEmpty(all[^1]).Last();
        Selection.Select(to);
        Reveal(to);
        ShowCard(to);
    }

    // ───────────── kept with the session ─────────────

    /// <summary>Sheet, selection, position and zoom as a short text for <see cref="RestoreState"/>.</summary>
    public string? CaptureState()
    {
        if (_state is not { } s) return null;
        FlushText();
        var top = TopLeft;
        return string.Join('|', s.Content.Sheet.Name.Replace("|", "%7C"), s.Selection.Current.ToString(), s.Selection.Active.ToString(), top.ToString(),
            Zoom.ToString("0.##", System.Globalization.CultureInfo.InvariantCulture));
    }

    /// <summary>Goes back to a captured state; one that no longer fits is ignored.</summary>
    public void RestoreState(string state)
    {
        var p = state.Split('|');
        if (_book is null || p.Length < 5 || _book.Sheet(p[0].Replace("%7C", "|")) is not { Visibility: SheetVisibility.Visible } sheet) return;
        ShowSheet(sheet);
        if (double.TryParse(p[4], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var zoom)) Zoom = zoom;
        if (CellRange.Parse(p[1]) is { } range) Selection!.Select(range, CellRef.Parse(p[2]));
        if (CellRef.Parse(p[3]) is { } top) ScrollTo(top);
        if (_state is not null) KeepScroll();
    }

    /// <summary>Writes selection, position and zoom of every sheet looked at into the workbook, so Excel opens it the same way (before saving).</summary>
    public void RememberView()
    {
        if (_book is null) return;
        KeepScroll();
        foreach (var (sheet, s) in _states)
            if (sheet.Index >= 0 && sheet.State == LoadState.Ready)
                _book.Editor.RememberView(sheet, new SheetSelection(s.Selection.Active, s.Selection.Ranges.ToArray()), s.Scroll.Length > 0 ? new CellRef(s.Scroll[^1].Row, s.Scroll[^1].Column)
                    : default, (int)Math.Round(s.Zoom * 100));
    }
}
