using System.Diagnostics;
using System.Text;
using System.Windows.Threading;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Wpf.Controls;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>Find and replace: cells are looked through in small pieces between other work, so typing never waits for a large sheet.</summary>
public sealed partial class WorkbookView
{
    /// <summary>What is looked for. "?" and "*" stand for one and any number of characters, "~" before them means the character itself.</summary>
    private sealed record Search(string Text, bool Case, bool Whole, bool Formulas, bool Book);

    private const int MostFound = 100_000;
    private FindBar? _find;
    private Search? _search;
    private readonly List<(Worksheet Sheet, CellRef Cell)> _found = [];
    private DispatcherOperation? _searching;
    private Action? _whenFound;
    private int _foundAt = -1;

    internal FindBar? Finder => _find;

    internal IReadOnlyList<(Worksheet Sheet, CellRef Cell)> Found => _found;

    public void OpenFind(bool replace)
    {
        if (_state is null) return;
        if (_find is null)
        {
            _find = new FindBar(_l, StepFind, ReplaceFound, CloseFind) { Pattern = _search?.Text ?? "", MatchCase = _search?.Case ?? false, WholeCell = _search?.Whole ?? false,
                InFormulas = _search?.Formulas ?? false, WholeBook = _search?.Book ?? false };
            _find.Changed += SearchAgain;
            _area.Children.Add(_find);
            OfficeMotion.Appear(_find.Child, -8);
        }
        _find.Open(replace && !_readOnly);
        if (_find.Pattern.Length > 0) SearchAgain();
    }

    public void CloseFind()
    {
        if (_find is null) return;
        _find.Stop();
        StopSearch();
        _area.Children.Remove(_find);
        _find = null;
        Focus();
    }

    private void StopSearch()
    {
        _searching?.Abort();
        _searching = null;
        _whenFound = null;
    }

    private void SearchAgain()
    {
        if (_find is null) return;
        StopSearch();
        _found.Clear();
        _foundAt = -1;
        _search = new Search(_find.Pattern, _find.MatchCase, _find.WholeCell, _find.InFormulas, _find.WholeBook);
        if (_search.Text.Length == 0)
        {
            _find.ShowCount("", false);
            return;
        }
        _find.ShowCount("…", false);
        Look(Places(_search).GetEnumerator());
    }

    /// <summary>Looks on for some milliseconds, then lets the keyboard and drawing go first.</summary>
    private void Look(IEnumerator<(Worksheet, CellRef)?> places)
    {
        var t = Stopwatch.GetTimestamp();
        while (places.MoveNext())
        {
            if (places.Current is { } at) _found.Add(at);
            if (_found.Count >= MostFound) break;
            if (Stopwatch.GetElapsedTime(t).TotalMilliseconds < 12) continue;
            ShowCount(more: true);
            _searching = Dispatcher.BeginInvoke(DispatcherPriority.Background, () => Look(places));
            return;
        }
        places.Dispose();
        _searching = null;
        ShowCount(more: false);
        var then = _whenFound;
        _whenFound = null;
        then?.Invoke();
    }

    private void ShowCount(bool more)
    {
        var n = _found.Count.ToString("N0", _l.Culture);
        _find?.ShowCount(_found.Count == 0 ? more ? "…" : _l["find.none"] : _foundAt >= 0 ? $"{(_foundAt + 1).ToString("N0", _l.Culture)} / {n}{(more ? "…" : "")}" : n + (more ? "…" : ""),
            _found.Count == 0 && !more);
    }

    /// <summary>All cells that match, row by row; null in between = nothing yet (so that the search can pause).</summary>
    private IEnumerable<(Worksheet, CellRef)?> Places(Search q)
    {
        var match = Matcher(q);
        var sheets = q.Book ? _book!.Sheets.Where(static s => s is { Visibility: SheetVisibility.Visible, Kind: SheetKind.Worksheet }).ToArray() : [Sheet!];
        // several selected cells: only they are looked through, as in Excel
        var only = !q.Book && Selection is { IsSingleCell: false } s0 ? Selecting.SelectionModel.Disjoint(s0.Ranges) : null;
        // equal texts are stored once: each is looked at once
        var known = new Dictionary<string, bool>(ReferenceEqualityComparer.Instance as IEqualityComparer<string>);
        const int step = 256;
        foreach (var sheet in sheets)
        {
            if (sheet.State != LoadState.Ready || sheet.UsedRange is not { } used) continue;
            var found = new List<CellRef>();
            for (var top = used.Top; top <= used.Bottom; top += step)
            {
                found.Clear();
                sheet.ForEachCell(new CellRange(top, used.Left, Math.Min(used.Bottom, top + step - 1), used.Right), (in SheetCell c) =>
                {
                    if (Matches(sheet, c)) found.Add(new CellRef(c.Row, c.Column));
                });
                yield return null;
                foreach (var c in found)
                    if (only is null || only.Any(r => r.Contains(c.Row, c.Column))) yield return (sheet, c);
            }
        }

        bool Matches(Worksheet sheet, in SheetCell c)
        {
            if (q.Formulas && c.HasFormula) return match(sheet.EditText(c.Row, c.Column));
            if (c.Value is { Kind: ValueKind.Text, Text: { } t })
            {
                if (!known.TryGetValue(t, out var is_)) known[t] = is_ = match(t);
                return is_;
            }
            if (c.Value.IsEmpty) return false;
            return match(q.Formulas ? sheet.EditText(c.Row, c.Column) : sheet.Text(c.Row, c.Column).Text);
        }
    }

    /// <summary>Tests a text; with wildcards through a pattern, plain texts directly.</summary>
    private static Func<string, bool> Matcher(Search q)
    {
        if (q.Text.IndexOfAny(['*', '?', '~']) < 0)
        {
            var how = q.Case ? StringComparison.CurrentCulture : StringComparison.CurrentCultureIgnoreCase;
            return q.Whole ? t => t.Equals(q.Text, how) : t => t.Contains(q.Text, how);
        }
        var r = Pattern(q);
        return r.IsMatch;
    }

    private static System.Text.RegularExpressions.Regex Pattern(Search q)
    {
        var p = new StringBuilder(q.Whole ? "^" : "");
        for (var i = 0; i < q.Text.Length; i++)
        {
            var c = q.Text[i];
            if (c == '~' && i + 1 < q.Text.Length && q.Text[i + 1] is '*' or '?' or '~') p.Append(System.Text.RegularExpressions.Regex.Escape(q.Text[++i].ToString()));
            else p.Append(c switch { '*' => q.Whole ? ".*" : ".*?", '?' => ".", _ => System.Text.RegularExpressions.Regex.Escape(c.ToString()) });
        }
        if (q.Whole) p.Append('$');
        // found by going forward only: no text can make it slow
        return new System.Text.RegularExpressions.Regex(p.ToString(),
            System.Text.RegularExpressions.RegexOptions.Singleline | System.Text.RegularExpressions.RegexOptions.NonBacktracking | (q.Case ? 0
            : System.Text.RegularExpressions.RegexOptions.IgnoreCase));
    }

    /// <summary>To the next (1) or previous (-1) result from the active cell on; works with the bar closed too.</summary>
    public void StepFind(int by)
    {
        if (_state is null || _search is not { Text.Length: > 0 }) return;
        if (_searching is not null)
        {
            _whenFound = () => StepFind(by); // the order is only known when all are found
            return;
        }
        if (_found.Count == 0) return;
        var here = (Sheet!.Index, Selection!.Active);
        // a selected area stays selected while going through it
        int Compare((Worksheet Sheet, CellRef Cell) f) => f.Sheet.Index != here.Index ? f.Sheet.Index.CompareTo(here.Index) : f.Cell.CompareTo(here.Active);
        var i = by > 0 ? _found.FindIndex(f => Compare(f) > 0) : _found.FindLastIndex(f => Compare(f) < 0);
        _foundAt = i >= 0 ? i : by > 0 ? 0 : _found.Count - 1;
        var (sheet, cell) = _found[_foundAt];
        if (sheet.Index < 0) return; // deleted meanwhile
        if (!ReferenceEquals(sheet, Sheet)) ShowSheet(sheet);
        if (Selection!.Ranges.Count == 1 && !Selection.IsSingleCell && Selection.Current.Contains(cell.Row, cell.Column)) Selection.Select(Selection.Current, cell);
        else Selection.Select(cell);
        Reveal(cell);
        ShowCount(more: false);
    }

    private void ReplaceFound(bool all)
    {
        if (_find is null || _search is not { Text.Length: > 0 } q) return;
        _find.Now();
        if (_searching is not null)
        {
            _whenFound = () => ReplaceFound(all);
            return;
        }
        if (_readOnly)
        {
            Say("error.readOnly");
            return;
        }
        if (all)
        {
            var n = 0;
            var places = _found.ToArray();
            if (Try(() =>
                {
                    using (Editor.Group("Edit.Replace"))
                        foreach (var (sheet, cell) in places)
                            if (ReplaceIn(sheet, cell, _search!, _find.With)) n++;
                })) Message?.Invoke(_l.Count("find.replaced", n), n == 0);
            SearchAgain();
            return;
        }
        // the cell in view is changed when it matches, then the next one comes
        var a = Selection!.Active;
        if (_found.Any(f => ReferenceEquals(f.Sheet, Sheet) && f.Cell == a)) Try(() => ReplaceIn(Sheet!, a, _search!, _find.With));
        SearchAgain();
        StepFind(1);
    }

    /// <summary>Changes what a cell holds (a formula when there is one) as if it were typed anew.</summary>
    private bool ReplaceIn(Worksheet sheet, CellRef cell, Search q, string with)
    {
        var text = sheet.EditText(cell.Row, cell.Column);
        var changed = q.Text.IndexOfAny(['*', '?', '~']) < 0
            ? q.Whole ? text.Equals(q.Text, q.Case ? StringComparison.CurrentCulture : StringComparison.CurrentCultureIgnoreCase) ? with : text
                : text.Replace(q.Text, with, q.Case ? StringComparison.CurrentCulture : StringComparison.CurrentCultureIgnoreCase)
            : Pattern(q).Replace(text, with.Replace("$", "$$", StringComparison.Ordinal));
        if (changed == text) return false; // found in what the cell shows, not in what it holds
        try
        {
            Editor.SetInput(sheet, cell.Row, cell.Column, changed);
            return true;
        }
        catch (Exception ex) when (ex is SheetEditException or FormulaException)
        {
            return false; // the formula would no longer be one: it stays
        }
    }
}
