using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Drawing;
using BetterNotepad.Tabular;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>
/// What is friendlier here than in Excel: conversions say so and can be taken back, numbers stored as text are found, pasted text is cut
/// by itself, errors explain themselves, merged cells come apart without losing anything, headers stay in view.
/// </summary>
public sealed partial class WorkbookView
{
    private bool _excelLike;
    private Chip? _chip, _columnChip;
    private CellRef _chipAt;
    private (Worksheet Sheet, int Column, CellRange Range, int Count)? _textNumbers;
    /// <summary>Columns whose note was closed: it does not come again.</summary>
    private readonly HashSet<(Worksheet, int)> _leftAsText = [];
    private int _textSearch;
    private bool _ownEdit;

    /// <summary>Typed and pasted text is converted as Excel does it (a setting of the app); otherwise only when nothing of it is lost.</summary>
    public bool ExcelLikeInput
    {
        get => _excelLike;
        set
        {
            _excelLike = value;
            if (_book is not null) _book.Editor.ExcelLikeInput = value;
        }
    }

    // ───────────── chips ─────────────

    internal Chip? CurrentChip => _chip;

    internal Chip? ColumnChip => _columnChip;

    private void ShowChip(CellRef at, string text, params (string Label, Action Run)[] actions)
    {
        CloseChip();
        _chipAt = at;
        _chip = new Chip(text, [.. actions.Select(a => (a.Label, (Action)(() =>
        {
            CloseChip();
            a.Run();
            if (!IsEditing) Focus();
        })))], _l["chip.close"], CloseChip);
        _overlay.Children.Add(_chip);
        PlaceChips();
    }

    private void CloseChip()
    {
        if (_chip is null) return;
        _overlay.Children.Remove(_chip);
        _chip = null;
    }

    /// <summary>Notes follow their cell while scrolling, and hide while it is out of view.</summary>
    private void PlaceChips()
    {
        if (_state is null) return;
        var l = _surface.Layout;
        var ppd = _surface.PixelsPerDip;
        PlacePasteChoice();
        if (_chip is { } chip)
        {
            var pixels = _surface.CellRect(_state.Content.MergeAt(_chipAt.Row, _chipAt.Column) ?? new CellRange(_chipAt));
            var (rows, columns) = (l.RowTrackOf(_chipAt.Row), l.ColumnTrackOf(_chipAt.Column));
            chip.Visibility = pixels.Bottom > rows.Start && pixels.Y < rows.End && pixels.Right > columns.Start && pixels.X < columns.End ? Visibility.Visible : Visibility.Hidden;
            chip.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            var cell = _surface.ToDips(pixels);
            double x = Mirrored ? cell.X - chip.DesiredSize.Width - 6 : cell.Right + 6, y = cell.Y + (Math.Min(cell.Height, 40) - chip.Height) / 2;
            // no room beside the cell: below it
            if (x + chip.DesiredSize.Width > l.Width / ppd || x < 0) (x, y) = (Math.Clamp(cell.X, 0, Math.Max(0, l.Width / ppd - chip.DesiredSize.Width - 4)), cell.Bottom + 3);
            Canvas.SetLeft(chip, Math.Round(x));
            Canvas.SetTop(chip, Math.Round(y));
        }
        if (_columnChip is { } top && _textNumbers is { } t)
        {
            // on the strip of column letters, where it hides no cell
            var pixels = _surface.CellRect(new CellRange(0, t.Column, 0, t.Column));
            var track = l.ColumnTrackOf(t.Column);
            top.Visibility = pixels.Right > track.Start && pixels.X < track.End ? Visibility.Visible : Visibility.Hidden;
            top.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
            var cell = _surface.ToDips(pixels);
            var strip = l.HeadingHeight / ppd;
            Canvas.SetLeft(top, Math.Round(Math.Clamp(Mirrored ? cell.X - top.DesiredSize.Width - 2 : cell.Right + 2, l.HeadingWidth / ppd,
                Math.Max(l.HeadingWidth / ppd, l.Width / ppd - top.DesiredSize.Width - 2))));
            Canvas.SetTop(top, Math.Max(0, Math.Round((strip - top.Height) / 2)));
        }
    }

    /// <summary>The next input ends what was said about the last one.</summary>
    private void ChipsAfter(WorkbookChangedEventArgs e)
    {
        if ((e.Kinds & (ChangeKind.Values | ChangeKind.Structure | ChangeKind.Sheets)) == 0) return;
        if (!_ownEdit) CloseChip();
        if (_textNumbers is { } t && e.Changes.Any(c => ReferenceEquals(c.Sheet, t.Sheet) && ((c.Kind & ChangeKind.Structure) != 0 || c.Range.Intersects(t.Range)))) CloseColumnChip();
    }

    // ───────────── what became of an input ─────────────

    /// <summary>Tells when a cell shows something else than was typed, or kept something Excel would have changed.</summary>
    private void Report(InputResult r)
    {
        if (!r.Changed && r.KeptFrom == InputKind.Text) return;
        if (r.Changed) ShowChip(r.Cell, _l["chip.changed." + NameOf(r.Kind)], (_l["chip.restore"], () => Own(() => Editor.KeepAsTyped(r))));
        else ShowChip(r.Cell, _l["chip.kept"], (_l["chip.take." + NameOf(r.KeptFrom)], () =>
        {
            InputResult now = default;
            if (Own(() => now = Editor.TakeLikeExcel(r))) Report(now);
        }));
    }

    private static string NameOf(InputKind k) => k switch { InputKind.Date => "date", InputKind.Time => "time", InputKind.Percent => "percent", InputKind.Currency => "currency",
        InputKind.Fraction => "fraction", InputKind.Scientific => "scientific", InputKind.Boolean => "logical", _ => "number" };

    /// <summary>An edit the note itself makes does not close the note that comes after it.</summary>
    private bool Own(Action edit)
    {
        _ownEdit = true;
        try
        {
            return Try(edit);
        }
        finally
        {
            _ownEdit = false;
        }
    }

    // ───────────── pasted text ─────────────

    /// <summary>Text of another program from the active cell on; how it was cut can be changed afterwards.</summary>
    private void PasteOutside(string text)
    {
        var sheet = Sheet!;
        var at = Selection!.Current.TopLeft;
        PasteResult? done = null;
        if (!Own(() => done = Editor.PasteText(sheet, at, text)) || done is not { } r) return;
        CloseChip();
        Selection.Select(r.Range);
        AfterPaste(sheet, r.Range, r.Separator is { } c and not '\t' ? c : null, r.Inputs, text);
    }

    private void AfterPaste(Worksheet sheet, CellRange range, char? separator, IReadOnlyList<InputResult> inputs, string? text)
    {
        var changed = inputs.Where(static i => i.Changed).ToArray();
        List<(string, Action)> actions = [];
        if (separator is not null && text is not null) actions.Add((_l["chip.separator.change"], () => ChooseSeparator(sheet, range.TopLeft, text)));
        if (changed.Length > 0)
            actions.Add((_l["chip.restore.values"], () => Own(() =>
            {
                using var _ = Editor.Group("Edit.KeepAsTyped");
                foreach (var i in changed) Editor.KeepAsTyped(i);
            })));
        if (actions.Count > 0) ShowChip(new CellRef(range.Top, range.Right), separator is { } c ? _l.Format("chip.separator", SeparatorName(c)) : _l.Count("chip.changed.values", changed.Length),
            [.. actions]);
        FindTextNumbers(range.Left, range.Right);
    }

    private string SeparatorName(char c) => c switch { ';' => _l["separator.semicolon"], ',' => _l["separator.comma"], '\t' => _l["separator.tab"], ' ' => _l["separator.space"], _ => $"„{c}”" };

    private void ChooseSeparator(Worksheet sheet, CellRef at, string text)
    {
        var menu = new ContextMenu { PlacementTarget = _surface };
        foreach (var c in new[] { ';', ',', '\t', ' ', '|' }) menu.Items.Add(Entry(char.ToUpper(SeparatorName(c)[0]) + SeparatorName(c)[1..], c));
        menu.Items.Add(new Separator());
        menu.Items.Add(Entry(_l["separator.none"], null));
        _separatorMenu = menu;
        Open(menu);

        MenuItem Entry(string label, char? c)
        {
            var i = new MenuItem { Header = label };
            i.Click += (_, _) => CutAgain(sheet, at, text, c);
            return i;
        }
    }

    private ContextMenu? _separatorMenu;

    internal ContextMenu? SeparatorMenu => _separatorMenu;

    /// <summary>The paste is taken back and done anew with another separator (null = whole lines).</summary>
    private void CutAgain(Worksheet sheet, CellRef at, string text, char? separator)
    {
        _separatorMenu = null;
        if (!ReferenceEquals(sheet, Sheet)) return;
        var rows = new List<string[]>();
        if (separator is { } c)
        {
            var t = new CsvTokenizer(text, CsvDialect.Default with { Delimiter = c });
            while (t.MoveNextRecord())
            {
                var row = new string[t.Fields.Length];
                for (var i = 0; i < row.Length; i++) row[i] = t.Value(i).Replace("\r\n", "\n");
                rows.Add(row);
            }
        }
        else rows.AddRange(text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n').Select(static l => new[] { l }));
        if (rows.Count > 1 && rows[^1] is [""]) rows.RemoveAt(rows.Count - 1);
        if (rows.Count == 0) return;
        var cells = new string?[rows.Count, rows.Max(static r => r.Length)];
        for (var r = 0; r < rows.Count; r++)
            for (var k = 0; k < cells.GetLength(1); k++) cells[r, k] = k < rows[r].Length ? rows[r][k] : "";
        IReadOnlyList<InputResult> inputs = [];
        if (!Own(() =>
            {
                Editor.Undo();
                inputs = Editor.SetInputs(sheet, at, cells);
            })) return;
        var range = Clamped(at, cells.GetLength(0), cells.GetLength(1));
        Selection!.Select(range);
        AfterPaste(sheet, range, separator, inputs, separator is null ? null : text);
        if (separator is null) ShowChip(new CellRef(range.Top, range.Right), _l["chip.separator.none"], (_l["chip.separator.change"], () => ChooseSeparator(sheet, at, text)));
    }

    // ───────────── numbers stored as text ─────────────

    /// <summary>Looks for numbers stored as text in some columns when there is time; the first column with several gets a note at its top.</summary>
    private void FindTextNumbers(int first, int last)
    {
        if (_state is null || _readOnly || Overlay is not null || Sheet is not { State: LoadState.Ready, Kind: SheetKind.Worksheet } sheet || UsedArea is not { } used) return;
        var search = ++_textSearch;
        var column = Math.Max(first, used.Left);
        last = Math.Min(last, Math.Min(used.Right, column + 60));
        Dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, Next);

        void Next()
        {
            for (; column <= last; column++)
            {
                if (search != _textSearch || _disposed || !ReferenceEquals(Sheet, sheet)) return;
                if (_leftAsText.Contains((sheet, column)) || sheet.IsColumnHidden(column)) continue;
                // a look at the beginning tells whether the whole column is worth reading
                if (Editor.NumbersInText(sheet, new CellRange(used.Top, column, Math.Min(used.Bottom, used.Top + 200), column)).Count >= 2)
                {
                    var range = new CellRange(used.Top, column, used.Bottom, column);
                    ShowTextNumbers(sheet, range, Editor.NumbersInText(sheet, range).Count);
                    return;
                }
                column++;
                Dispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, Next); // one column at a time: typing goes first
                return;
            }
        }
    }

    private void ShowTextNumbers(Worksheet sheet, CellRange range, int count)
    {
        CloseColumnChip();
        _textNumbers = (sheet, range.Left, range, count);
        _columnChip = new Chip(_l.Count("chip.text", count), [(_l["chip.text.convert"], () => ConvertToNumbers(range))], _l["chip.close"], () =>
        {
            _leftAsText.Add((sheet, range.Left));
            CloseColumnChip();
        });
        _overlay.Children.Add(_columnChip);
        PlaceChips();
    }

    private void CloseColumnChip()
    {
        _textSearch++;
        _textNumbers = null;
        if (_columnChip is null) return;
        _overlay.Children.Remove(_columnChip);
        _columnChip = null;
    }

    /// <summary>Texts that are numbers become numbers, in the selection (one cell: its column); what could mean two things stays and is told.</summary>
    public void ConvertToNumbers()
    {
        if (_state is null || UsedArea is not { } used) return;
        var r = Selection!.Current;
        ConvertToNumbers(Selection.IsSingleCell ? new CellRange(used.Top, r.Left, used.Bottom, r.Left) : r);
    }

    private void ConvertToNumbers(CellRange range)
    {
        ConvertResult? done = null;
        CloseColumnChip();
        if (!Try(() => done = Editor.ConvertToNumbers(Sheet!, range)) || done is not { } d) return;
        if (d.Converted.Count == 0 && d.Unclear.Count == 0)
        {
            Say("error.NothingToDo");
            return;
        }
        var text = _l.Count("convert.done", d.Converted.Count);
        if (d.Unclear.Count == 0)
        {
            Message?.Invoke(text, false);
            return;
        }
        // "1,234" beside "1.234": the user has to look
        Message?.Invoke(text + ". " + _l.Count("convert.unclear", d.Unclear.Count), true);
        Selection!.Select([.. d.Unclear.Take(2000).Select(static n => new CellRange(n.Cell))], d.Unclear[0].Cell);
        Reveal(d.Unclear[0].Cell);
    }

    // ───────────── merged cells, titles, headers ─────────────

    /// <summary>Merged cells come apart and every cell gets the value.</summary>
    public void UnmergeAndFill() => Try(() =>
    {
        using var _ = Editor.Group("Edit.UnmergeAndFill");
        foreach (var r in Selection!.Ranges) Editor.UnmergeAndFill(Sheet!, r);
    });

    /// <summary>A title in the middle of the selected columns without merging them.</summary>
    public void CenterTitle() => Try(() =>
    {
        var r = Selection!.Current;
        // only the title is selected: it spans the block below it
        if (Selection.IsSingleCell && WorkbookEditor.CurrentRegion(Sheet!, r.Top, r.Left) is { Columns: > 1 } block) r = new CellRange(r.Top, block.Left, r.Top, block.Right);
        Editor.CenterAcross(Sheet!, r);
        Selection.Select(r);
    });

    /// <summary>Sorts; merged cells in the way are named together with the way out.</summary>
    private void SortCells(CellRange range, IReadOnlyList<SortKey> keys, bool? hasHeader = null, bool matchCase = false)
    {
        var sheet = Sheet!;
        SortResult result = default;
        if (!Try(() => result = Editor.Sort(sheet, range, keys, hasHeader, matchCase)) || result.Done) return;
        if (result.Merged.Count == 0) return;
        ShowChip(Selection!.Active, _l["chip.merged.sort"], (_l["unmergeFill"], () => Try(() =>
        {
            using var _ = Editor.Group("Edit.Sort");
            foreach (var m in result.Merged) Editor.UnmergeAndFill(sheet, m);
            Editor.Sort(sheet, range, keys, hasHeader, matchCase);
        })));
    }

    /// <summary>After filter arrows came to data with merged cells: rows inside of them would vanish from the results.</summary>
    private void WarnOfMergedFilter()
    {
        var sheet = Sheet!;
        var a = Selection!.Active;
        if ((sheet.TableAt(a.Row, a.Column)?.Filter ?? sheet.Filter) is not { } f) return;
        var body = f.Range with { Top = Math.Min(f.Range.Bottom, f.Range.Top + 1) };
        var merged = ((IEnumerable<CellRange>)sheet.Merges).Where(m => m.Intersects(body)).ToArray();
        if (merged.Length == 0) return;
        ShowChip(a, _l["chip.merged.filter"], (_l["unmergeFill"], () => Try(() =>
        {
            using var _ = Editor.Group("Edit.UnmergeAndFill");
            foreach (var m in merged) Editor.UnmergeAndFill(sheet, m);
        })));
    }

    /// <summary>The row of headings above the data around the active cell stays in view; pressed again it scrolls like the others.</summary>
    public void FreezeHeader()
    {
        if (_state is null) return;
        if (IsFrozen)
        {
            Unfreeze();
            return;
        }
        var a = Selection!.Active;
        var data = WorkbookEditor.CurrentRegion(Sheet!, a.Row, a.Column);
        // on an empty cell: the first block of the sheet
        if (data.IsSingle && Sheet!.Value(a.Row, a.Column).IsEmpty && UsedArea is { } used) data = WorkbookEditor.CurrentRegion(Sheet, used.Top, used.Left);
        var l = _surface.Layout;
        // titles above it stay too while they leave room; else the frozen part begins with the headings
        var above = l.Rows.Offset(data.Top + 1) < l.Height * 0.3;
        Freeze(above ? data.Top + 1 : 1, 0, new CellRef(above ? 0 : data.Top, 0));
    }

    // ───────────── numbers that do not fit, errors ─────────────

    /// <summary>The number of a cell shows as ####.</summary>
    private bool IsCutNumber(CellRef c)
    {
        if (Sheet!.Value(c.Row, c.Column).Kind != ValueKind.Number || _state!.Content.MergeAt(c.Row, c.Column) is not null) return false;
        var look = _state.Content.Look(c.Row, c.Column);
        if (look is null || look.HideText) return false;
        return new BandPainter(_state.Content, _surface.Layout.Rows, _surface.Layout.Columns, _surface.Paper).ShownText(look, Sheet.ColumnPixels(c.Column)).StartsWith('#');
    }

    /// <summary>What is wrong in a cell with an error or in a circle, and where it began; null = nothing.</summary>
    internal ErrorExplanation? ErrorAt(CellRef c)
    {
        if (_book is null || Sheet is not { State: LoadState.Ready } s) return null;
        var engine = _book.Recalculator is EngineRecalculator r ? r.Engine : null;
        if (!s.Value(c.Row, c.Column).IsError && (engine is null || !s.HasFormula(c.Row, c.Column))) return null;
        try
        {
            return new ErrorExplainer(_book, new CalcOptions { DecimalSeparator = _book.Culture.DecimalSeparator is [var d, ..] ? d : '.' }, engine).Explain(s.Index, c.Row, c.Column);
        }
        catch (Exception ex) when (ex is FormulaException or InvalidOperationException or ArgumentException or OverflowException)
        {
            return null; // an odd formula of another program: the error itself is all there is to say
        }
    }

    /// <summary>To the cell where the error of the active one began.</summary>
    public void GoToErrorSource()
    {
        if (_state is null || ErrorAt(Selection!.Active) is not { } e) return;
        GoTo(_book!.Sheets[e.Origin.Sheet], new CellRange(e.Origin.Row, e.Origin.Column, e.Origin.Row, e.Origin.Column));
    }
}
