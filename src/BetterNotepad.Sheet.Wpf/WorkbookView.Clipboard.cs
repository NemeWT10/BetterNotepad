using System.IO;
using System.Windows;
using System.Windows.Media.Imaging;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Wpf.Exchange;
using BetterNotepad.Sheet.Wpf.Selecting;
using BetterNotepad.Sheet.Wpf.View;

namespace BetterNotepad.Sheet.Wpf;

public enum PasteKind
{
    All, Values, Formulas, Formats, Transposed,
    /// <summary>What another program copied, without its looks.</summary>
    Text,
    ValuesAndNumbers, ValuesAndFormats, FormulasAndNumbers, NoBorders, Notes, Validation, ColumnWidths, Links,
}

/// <summary>
/// Cut, copy, paste. Inside this program cells are taken from where they are (formulas follow, everything is kept); for others the
/// clipboard holds an HTML table and text with tabs.
/// </summary>
public sealed partial class WorkbookView
{
    /// <summary>Cells waiting to be pasted; the token on the clipboard tells whether they are still what was copied last.</summary>
    private sealed record Taken(Workbook Book, Worksheet Sheet, CellRange Range, bool Cut, string Token);

    private const string OwnFormat = "BetterNotepad.SheetCells";
    private const int MaxHtmlCells = 200_000;

    private Taken? _copied;

    public void Copy()
    {
        if (_text is not null) CopyText();
        else if (IsEditing) ActiveBox.Copy();
        else TakeCells(cut: false);
    }

    public void Cut()
    {
        if (_text is not null) CutText();
        else if (IsEditing) ActiveBox.Cut();
        else if (_readOnly) Say("error.readOnly");
        else TakeCells(cut: true);
    }

    private void TakeCells(bool cut)
    {
        if (_state is not { } s || _surface.SelectedObject is not null) return;
        var ranges = s.Selection.Ranges;
        if (ranges.Count > 1)
        {
            Say("error.multi");
            return;
        }
        var range = ranges[0];
        var token = Guid.NewGuid().ToString("N");
        var data = MakeData(s.Content, range);
        data.SetData(OwnFormat, token);
        try
        {
            _options.SetClipboard(data);
        }
        catch (System.Runtime.InteropServices.ExternalException)
        {
            return; // another program holds the clipboard
        }
        _copied = new Taken(_book!, s.Content.Sheet, range, cut, token);
        _options.Clips.Put(token, this, s.Content.Sheet, range);
        ShowCopied();
        _surface.March();
    }

    /// <summary>Text and HTML of a block, limited to the cells in use; rows and columns that are hidden stay behind.</summary>
    internal static DataObject MakeData(SheetContent content, CellRange range)
    {
        var used = content.Sheet.FormattedRange ?? new CellRange(range.TopLeft);
        if (SelectionModel.IsWholeColumns(range) || range.Bottom > used.Bottom + 100) range = range with { Bottom = Math.Max(range.Top, used.Bottom) };
        if (SelectionModel.IsWholeRows(range) || range.Right > used.Right + 100) range = range with { Right = Math.Max(range.Left, used.Right) };
        List<int> rows = [], columns = [];
        for (var r = range.Top; r >= 0 && r <= range.Bottom; r = content.Rows.Next(r))
            if (!content.Rows.IsHidden(r)) rows.Add(r);
        for (var c = range.Left; c >= 0 && c <= range.Right; c = content.Columns.Next(c))
            if (!content.Columns.IsHidden(c)) columns.Add(c);
        var data = new DataObject();
        var text = TabbedText.Write(content, rows, columns);
        data.SetData(DataFormats.UnicodeText, text);
        data.SetData(DataFormats.Text, text);
        if ((long)rows.Count * columns.Count <= MaxHtmlCells) data.SetData(DataFormats.Html, HtmlTable.Write(content, rows, columns));
        return data;
    }

    /// <summary>The dashed line around what was copied, on the sheet it is on.</summary>
    private void ShowCopied() => _surface.Copied = _painter is { } p && ReferenceEquals(p.Sheet, Sheet) ? [p.Range] : _copied is { } c && ReferenceEquals(c.Sheet, Sheet) ? [c.Range] : [];

    private void ClearCopied()
    {
        if (_copied is null) return;
        _copied = null;
        ShowCopied();
    }

    /// <summary>
    /// Copied cells go along when rows or columns are put in or taken out beside them. Only when they are deleted or their own content
    /// changes are they no longer what was copied: then the clipboard's text counts.
    /// </summary>
    private void ChangedUnderCopy(WorkbookChangedEventArgs e)
    {
        if (_copied is not { } c) return;
        var range = c.Range;
        foreach (var (sheet, shift) in e.Shifts)
        {
            if (!ReferenceEquals(sheet, c.Sheet)) continue;
            if (shift.Map(range) is not { } moved)
            {
                ClearCopied();
                return;
            }
            range = moved;
        }
        if (c.Sheet.Index < 0 || e.Shifts.Count == 0 && e.Changes.Any(x => ReferenceEquals(x.Sheet, c.Sheet) && (x.Kind & ChangeKind.Values) != 0 && x.Range.Intersects(range)))
        {
            ClearCopied();
            return;
        }
        if (range == c.Range) return;
        _copied = c with { Range = range };
        ShowCopied();
    }

    /// <summary>What waits was copied in this workbook, here or in another view of it.</summary>
    private bool HoldsOwnCells => Clipboarded() is { } d && d.GetDataPresent(OwnFormat) && d.GetData(OwnFormat) is string token
        && ((_options.Clips.ViewOf(token) is { _disposed: false, _book: { } its } view && ReferenceEquals(its, _book) ? view : this)._copied is { Cut: false } c && c.Token == token);

    /// <summary>What can be pasted now.</summary>
    public bool CanPaste
    {
        get
        {
            if (_readOnly || _state is null) return false;
            var d = Clipboarded();
            return d is not null && (d.GetDataPresent(OwnFormat) || d.GetDataPresent(DataFormats.UnicodeText) || d.GetDataPresent(DataFormats.Html) || d.GetDataPresent(DataFormats.Bitmap));
        }
    }

    private IDataObject? Clipboarded()
    {
        try
        {
            return _options.GetClipboard();
        }
        catch (System.Runtime.InteropServices.ExternalException)
        {
            return null;
        }
    }

    public void Paste(PasteKind kind = PasteKind.All) => Paste(kind, PasteOperation.None, skipBlanks: false, turned: false);

    /// <summary>With an operation, without the empty cells or with rows as columns: only for cells copied in this workbook.</summary>
    internal void Paste(PasteKind kind, PasteOperation operation, bool skipBlanks, bool turned)
    {
        if (_text is not null && PasteText(kind is PasteKind.Text or PasteKind.Values ? TextPaste.Plain : TextPaste.Usual)) return;
        if (IsEditing)
        {
            ActiveBox.Paste();
            return;
        }
        if (_state is null) return;
        if (_readOnly)
        {
            Say("error.readOnly");
            return;
        }
        var data = Clipboarded();
        var token = data?.GetDataPresent(OwnFormat) == true ? data.GetData(OwnFormat) as string : null;
        if (data is not null) _options.Clips.Forget(unless: token);
        if (_copied is not null && _copied.Token != token) ClearCopied(); // something else was copied meanwhile, here or in another program
        // another view of this workbook looks after what was copied in it: there is one copy for all of them
        var from = token is null ? null : _options.Clips.ViewOf(token) is { _disposed: false, _book: { } its } view && ReferenceEquals(its, _book) ? view : null;
        if (token is not null && (from?._copied ?? _copied) is { } own && own.Token == token) PasteOwn(own, kind, operation, skipBlanks, turned);
        else if (token is not null && from is null && _options.Clips.For(token) is { } cells) PasteForeign(cells, turned ? PasteKind.Transposed : kind);
        else if (data is not null) PasteData(data, turned ? PasteKind.Transposed : kind);
        else Say("error.paste");
    }

    private static PasteParts PartsOf(PasteKind k) => k switch
    {
        PasteKind.Values or PasteKind.Text => PasteParts.Values,
        PasteKind.Formulas => PasteParts.Formulas,
        PasteKind.Formats => PasteParts.Formats | PasteParts.Merges | PasteParts.Rules,
        PasteKind.ValuesAndNumbers => PasteParts.Values | PasteParts.NumberFormats,
        PasteKind.ValuesAndFormats => PasteParts.Values | PasteParts.Formats | PasteParts.Merges,
        PasteKind.FormulasAndNumbers => PasteParts.Formulas | PasteParts.NumberFormats,
        PasteKind.NoBorders => PasteParts.Everything | PasteParts.NoBorders,
        PasteKind.Notes => PasteParts.Notes,
        PasteKind.Validation => PasteParts.Validations,
        PasteKind.ColumnWidths => PasteParts.ColumnWidths,
        _ => PasteParts.Everything,
    };

    /// <summary>The cells a block of this size goes into: the selection when it is a multiple of it, else from the active corner on.</summary>
    private CellRange TargetOf(int rows, int columns)
    {
        var r = Selection!.Current;
        if (r.Rows % rows == 0 && r.Columns % columns == 0 && !(_state!.Content.MergeAt(r.Top, r.Left) == r)) return r;
        if (r.Rows == 1 && r.Columns > 1 && r.Columns % columns == 0) return r with { Bottom = Math.Min(CellRef.MaxRows - 1, r.Top + rows - 1) };
        if (r.Columns == 1 && r.Rows > 1 && r.Rows % rows == 0) return r with { Right = Math.Min(CellRef.MaxColumns - 1, r.Left + columns - 1) };
        return new CellRange(r.Top, r.Left, Math.Min(CellRef.MaxRows - 1, r.Top + rows - 1), Math.Min(CellRef.MaxColumns - 1, r.Left + columns - 1));
    }

    private void PasteOwn(Taken c, PasteKind kind, PasteOperation operation, bool skipBlanks, bool turned)
    {
        if (kind == PasteKind.All && WholePivot(c.Sheet, c.Range) is { } report)
        {
            if (PutPivot(report, Sheet!, Selection!.Current.TopLeft, copy: !c.Cut) && c.Cut)
            {
                ClearCopied();
                if (_options.Clips.ViewOf(c.Token) is { } source) source.ClearCopied();
            }
            return;
        }
        if (c.Cut)
        {
            var at = Selection!.Current.TopLeft;
            if (SelectionModel.IsWholeColumns(c.Range)) at = at with { Row = 0 };
            if (SelectionModel.IsWholeRows(c.Range)) at = at with { Column = 0 };
            if (!Try(() => Editor.Move(c.Sheet, c.Range, Sheet!, at))) return;
            ClearCopied();
            if (_options.Clips.ViewOf(c.Token) is { } other) other.ClearCopied();
            Selection.Select(new CellRange(at.Row, at.Column, Math.Min(CellRef.MaxRows - 1, at.Row + c.Range.Rows - 1), Math.Min(CellRef.MaxColumns - 1, at.Column + c.Range.Columns - 1)));
            return;
        }
        turned |= kind == PasteKind.Transposed;
        if (kind == PasteKind.Links)
        {
            var corner = Selection!.Current.TopLeft;
            if (Try(() => Editor.PasteLinks(c.Sheet, c.Range, Sheet!, corner))) Selection.Select(Clamped(corner, WorkbookEditor.Shown(c.Sheet, c.Range).Sum(static r => r.Rows), c.Range.Columns));
            return;
        }
        // rows a filter hides stay behind
        var rows = SelectionModel.IsWholeColumns(c.Range) ? c.Range.Rows : Math.Max(1, WorkbookEditor.Shown(c.Sheet, c.Range).Sum(static r => r.Rows));
        var target = TargetOf(turned ? c.Range.Columns : rows, turned ? rows : c.Range.Columns);
        if (SelectionModel.IsWholeColumns(c.Range)) target = target with { Top = 0, Bottom = CellRef.MaxRows - 1 };
        if (SelectionModel.IsWholeRows(c.Range)) target = target with { Left = 0, Right = CellRef.MaxColumns - 1 };
        if (Try(() => Editor.Copy(c.Sheet, c.Range, Sheet!, target, operation != PasteOperation.None ? PartsOf(kind) & (PasteParts.Formulas | PasteParts.Values | PasteParts.Formats | PasteParts.NoBorders) : PartsOf(kind), turned, operation, skipBlanks))) Selection!.Select(target);
    }

    /// <summary>Cells of another workbook open in this program: values, formulas and formats, with its colors as they looked there.</summary>
    private void PasteForeign(CopiedCells c, PasteKind kind)
    {
        var parts = PartsOf(kind);
        var turned = kind == PasteKind.Transposed;
        var at = Selection!.Current.TopLeft;
        var (range, to) = (c.Range, Sheet!);
        if (!Try(() =>
            {
                using var _ = Editor.Group("Edit.Paste");
                foreach (var x in c.Cells)
                {
                    int dr = x.Row - range.Top, dc = x.Column - range.Left, row = at.Row + (turned ? dc : dr), column = at.Column + (turned ? dr : dc);
                    if (row >= CellRef.MaxRows || column >= CellRef.MaxColumns) continue;
                    if ((parts & PasteParts.Formats) != 0) Editor.SetFormat(to, new[] { new CellRange(row, column, row, column) }, _ => x.Style);
                    if ((parts & PasteParts.Formulas) != 0 && x.Formula is { } f) Editor.SetFormula(to, row, column, References.Offset(f, row - x.Row, column - x.Column));
                    else if ((parts & (PasteParts.Formulas | PasteParts.Values)) != 0) Editor.SetValue(to, row, column, x.Value);
                }
                if ((parts & PasteParts.Merges) != 0 && !turned)
                    foreach (var m in c.Merges)
                        Editor.Merge(to, new CellRange(at.Row + m.Top - range.Top, at.Column + m.Left - range.Left, at.Row + m.Bottom - range.Top, at.Column + m.Right - range.Left));
            })) return;
        Selection.Select(new CellRange(at.Row, at.Column, Math.Min(CellRef.MaxRows - 1, at.Row + (turned ? range.Columns : range.Rows) - 1),
            Math.Min(CellRef.MaxColumns - 1, at.Column + (turned ? range.Rows : range.Columns) - 1)));
    }

    private void PasteData(IDataObject data, PasteKind kind)
    {
        PastedTable? table = null;
        if (kind is not (PasteKind.Text or PasteKind.Values) && data.GetDataPresent(DataFormats.Html) && data.GetData(DataFormats.Html) is string html) table = HtmlTable.Read(html);
        // a table in the middle of a text: as text everything comes, the table in its cells too
        if (table is { HasTextBeside: true } && kind != PasteKind.Formats && data.GetDataPresent(DataFormats.UnicodeText)) table = null;
        if (table is not null)
        {
            PasteTable(table, kind);
            return;
        }
        if (data.GetDataPresent(DataFormats.UnicodeText) && data.GetData(DataFormats.UnicodeText) is string { Length: > 0 } text)
        {
            var cells = kind == PasteKind.Transposed || !Selection!.IsSingleCell ? TabbedText.Read(text) : null;
            // one value goes into every selected cell, everything else is cut into cells by itself
            if (cells is not null && (kind == PasteKind.Transposed || cells is { Length: 1 })) PasteTexts(cells, kind == PasteKind.Transposed);
            else PasteOutside(text);
            return;
        }
        if (data.GetDataPresent(DataFormats.Bitmap) && data.GetData(DataFormats.Bitmap) is BitmapSource image)
        {
            var enc = new PngBitmapEncoder();
            enc.Frames.Add(BitmapFrame.Create(image));
            using var ms = new MemoryStream();
            enc.Save(ms);
            InsertPicture(ms.ToArray(), "png", image.PixelWidth, image.PixelHeight);
            return;
        }
        Say("error.paste");
    }

    private void PasteTexts(string?[,] cells, bool turned)
    {
        int rows = cells.GetLength(0), columns = cells.GetLength(1);
        if (rows == 0 || columns == 0) return;
        if (turned)
        {
            var other = new string?[columns, rows];
            for (var r = 0; r < rows; r++)
                for (var c = 0; c < columns; c++) other[c, r] = cells[r, c];
            (cells, rows, columns) = (other, columns, rows);
        }
        var at = Selection!.Current.TopLeft;
        // one value goes into every selected cell
        if (rows == 1 && columns == 1 && !Selection.IsSingleCell)
        {
            Try(() => Editor.SetInput(Sheet!, SelectedShown, Selection.Active, cells[0, 0] ?? ""));
            return;
        }
        if (Try(() => Editor.SetInputs(Sheet!, at, cells))) Selection.Select(Clamped(at, rows, columns));
    }

    private static CellRange Clamped(CellRef at, int rows, int columns) => new(at.Row, at.Column, Math.Min(CellRef.MaxRows - 1, at.Row + rows - 1),
        Math.Min(CellRef.MaxColumns - 1, at.Column + columns - 1));

    private void PasteTable(PastedTable t, PasteKind kind)
    {
        var at = Selection!.Current.TopLeft;
        var sheet = Sheet!;
        IReadOnlyList<InputResult> inputs = [];
        if (!Try(() =>
            {
                using var _ = Editor.Group("Edit.Paste");
                if (kind != PasteKind.Text && kind != PasteKind.Formulas)
                    for (var r = 0; r < t.Rows; r++)
                        for (var c = 0; c < t.Columns;)
                        {
                            // equal looks side by side are one edit
                            var look = t.Looks[r, c];
                            var end = c + 1;
                            while (end < t.Columns && Equals(t.Looks[r, end], look)) end++;
                            if (look is not null && at.Row + r < CellRef.MaxRows && at.Column + c < CellRef.MaxColumns)
                                Editor.SetFormat(sheet, new[] { new CellRange(at.Row + r, at.Column + c, at.Row + r, Math.Min(CellRef.MaxColumns, at.Column + end) - 1) }, look.Over);
                            c = end;
                        }
                if (kind != PasteKind.Formats) inputs = Editor.SetInputs(sheet, at, t.Texts);
                if (kind != PasteKind.Text)
                    foreach (var m in t.Merges)
                        if (at.Row + m.Bottom < CellRef.MaxRows && at.Column + m.Right < CellRef.MaxColumns) Editor.Merge(sheet,
                            new CellRange(at.Row + m.Top, at.Column + m.Left, at.Row + m.Bottom, at.Column + m.Right));
            })) return;
        Selection.Select(Clamped(at, t.Rows, t.Columns));
        AfterPaste(sheet, Clamped(at, t.Rows, t.Columns), null, inputs, null);
    }

    /// <summary>Ctrl + + while cells are waiting: room is made for them first. False when nothing (suitable) waits.</summary>
    private bool PasteInserting()
    {
        if (_copied is not { Cut: false } c || !ReferenceEquals(c.Book, _book)) return false;
        bool rows = SelectionModel.IsWholeRows(c.Range), columns = SelectionModel.IsWholeColumns(c.Range);
        if (!rows && !columns) return false;
        var at = Selection!.Current.TopLeft;
        var count = rows ? c.Range.Rows : c.Range.Columns;
        var target = rows ? new CellRange(at.Row, 0, at.Row + count - 1, CellRef.MaxColumns - 1) : new CellRange(0, at.Column, CellRef.MaxRows - 1, at.Column + count - 1);
        var source = c.Range;
        if (Try(() =>
            {
                using var _ = Editor.Group("Edit.InsertCells");
                if (rows)
                {
                    Editor.InsertRows(Sheet!, at.Row, count);
                    if (ReferenceEquals(c.Sheet, Sheet) && source.Top >= at.Row) source = source with { Top = source.Top + count, Bottom = source.Bottom + count };
                }
                else
                {
                    Editor.InsertColumns(Sheet!, at.Column, count);
                    if (ReferenceEquals(c.Sheet, Sheet) && source.Left >= at.Column) source = source with { Left = source.Left + count, Right = source.Right + count };
                }
                Editor.Copy(c.Sheet, source, Sheet!, target);
            })) Selection.Select(target);
        return true;
    }
}
