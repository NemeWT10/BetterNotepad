using BetterNotepad.Sheet.Editing;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Storage;

namespace BetterNotepad.Sheet;

/// <summary>Sheets themselves, names, views, and what lies on or beside cells: links, notes, validations, rules, page setup.</summary>
public sealed partial class WorkbookEditor
{
    // ───────────── sheets ─────────────

    private void SetSheets(List<Worksheet> next)
    {
        var old = _book.SheetList.ToArray();
        if (old.SequenceEqual(next)) return;
        _open!.Rewritten = true;
        foreach (var s in old.Union(next)) FindFeeling(s); // SHEETS(), sheets from … to, names
        _open.Changes.Add(new PropertyChange<Worksheet[]>(null, ChangeKind.Sheets, old, () => _book.SheetList.ToArray(), Put));
        Put([.. next]);

        void Put(Worksheet[] list)
        {
            _book.SheetList.Clear();
            _book.SheetList.AddRange(list);
            if (_book.IndexOf(_book.Active) < 0 || _book.Active.Visibility != SheetVisibility.Visible) _book.Active = _book.SheetList.Find(s => s.Visibility == SheetVisibility.Visible) ?? _book.SheetList[0];
        }
    }

    private void FindFeeling(Worksheet s, bool visibility = false)
    {
        s.WaitLoaded();
        FormulaTemplate? last = null;
        for (var row = s.Store.NextRow(0); row >= 0; row = s.Store.NextRow(row + 1))
            foreach (var c in s.Store.Row(row))
                if (c.Extra != 0 && Template(s, c.Extra, row, c.Column, ref last) is { } t && (visibility ? t.CountsVisible : t.FeelsStructure))
                {
                    _open!.Before.Add((s, new CellRange(row, c.Column, row, c.Column)));
                    _open.After.Add((s, new CellRange(row, c.Column, row, c.Column)));
                }
    }

    /// <summary>Why a name cannot be a sheet's, null when it can.</summary>
    public EditError? CheckSheetName(string name, Worksheet? sheet = null)
    {
        if (name.Length is 0 or > 31 || name.IndexOfAny(['\\', '/', '?', '*', '[', ']', ':']) >= 0 || name[0] == '\'' || name[^1] == '\'' || name.Equals("History", StringComparison.OrdinalIgnoreCase)) return EditError.InvalidName;
        return _book.Sheet(name) is { } other && other != sheet ? EditError.NameTaken : null;
    }

    /// <summary>A free name like Excel's: Sheet4 / Arkusz4.</summary>
    public string FreeSheetName()
    {
        var word = _book.Culture.PolishTerms ? "Arkusz" : "Sheet";
        for (var i = 1;; i++)
            if (_book.Sheet(word + i) is null) return word + i;
    }

    /// <summary>A new empty sheet at a place among the tabs, in front from now on.</summary>
    public Worksheet AddSheet(int at, string? name = null)
    {
        name ??= FreeSheetName();
        if (CheckSheetName(name) is { } error) throw new SheetEditException(error);
        var s = new Worksheet(_book, name, null) { Defaults = _book.Sheets.Count > 0 ? new SheetDefaults { RowHeight = _book.Sheets[0].Defaults.RowHeight } : new SheetDefaults() };
        s.Page = s.Page with { Paper = _book.UsualPaper };
        Edit("Edit.AddSheet", null, () =>
        {
            var list = _book.SheetList.ToList();
            list.Insert(Math.Clamp(at, 0, list.Count), s);
            SetSheets(list);
            SetActive(s);
        });
        return s;
    }

    private void SetActive(Worksheet s) => _book.Active = s;

    public void DeleteSheet(Worksheet s) => Edit("Edit.DeleteSheet", s, () =>
    {
        if (s.Visibility == SheetVisibility.Visible && _book.Sheets.Count(x => x.Visibility == SheetVisibility.Visible) < 2) throw new SheetEditException(EditError.LastVisibleSheet);
        if (s.Pivots.Count > 0) DropPivots(s, _ => true);
        foreach (var name in ((IEnumerable<Pivots.SheetSlicer>)s.Slicers).Select(x => x.Name).Concat(((IEnumerable<Pivots.SheetTimeline>)s.Timelines).Select(x => x.Name)).ToArray()) DeleteSlicer(s, name);
        var i = s.Index;
        var change = new DeleteSheet(s.Name, [.. _book.Sheets.Select(x => x.Name)]);
        SetNames(_book.Names.Where(n => n.Sheet != s));
        var tables = ((IEnumerable<SheetTable>)s.Tables).Select(t => t.Name).ToArray();
        _open!.TablesGone.UnionWith(tables);
        var next = _book.SheetList.ToList();
        next.RemoveAt(i);
        var active = _book.Active == s ? next.Skip(i).Concat(next.Take(i).Reverse()).First(x => x.Visibility == SheetVisibility.Visible) : _book.Active;
        SetSheets(next);
        SetActive(active);
        RewriteAll((f, sheet) => References.Adjust(f, sheet, change), f => !f.Contains('!') && !Array.Exists(tables, t => f.Contains(t, StringComparison.OrdinalIgnoreCase)));
    });

    public void RenameSheet(Worksheet s, string name) => Edit("Edit.RenameSheet", s, () =>
    {
        if (name == s.Name) return;
        if (CheckSheetName(name, s) is { } error) throw new SheetEditException(error);
        var change = new RenameSheet(s.Name, name);
        RewriteAll((f, sheet) => References.Adjust(f, sheet, change), f => !f.Contains('!'));
        Set(s, ChangeKind.Sheets, () => s.Name, v => s.Name = v, name);
        RewriteCharts(s, change);
    });

    /// <summary>Puts a sheet to another place among the tabs.</summary>
    public void MoveSheet(Worksheet s, int to) => Edit("Edit.MoveSheet", null, () =>
    {
        var list = _book.SheetList.ToList();
        string[] before = [.. list.Select(x => x.Name)];
        list.Remove(s);
        list.Insert(Math.Clamp(to, 0, list.Count), s);
        var change = new MoveSheet(s.Name, before, [.. list.Select(x => x.Name)]);
        SetSheets(list);
        if (!before.SequenceEqual(change.After)) RewriteAll((f, sheet) => References.Adjust(f, sheet, change), f => !f.Contains(':') || !f.Contains('!'));
    });

    /// <summary>A copy of a sheet with everything on it, named "Name (2)".</summary>
    public Worksheet CopySheet(Worksheet s, int at)
    {
        s.WaitLoaded();
        Worksheet copy = null!;
        Edit("Edit.CopySheet", null, () =>
        {
            var name = s.Name;
            for (var i = 2;; i++)
            {
                var suffix = $" ({i})";
                name = s.Name[..Math.Min(s.Name.Length, 31 - suffix.Length)] + suffix;
                if (_book.Sheet(name) is null) break;
            }
            copy = new Worksheet(_book, name, null) { Kind = s.Kind };
            // the copy's tables need names of their own, and its formulas mean them
            var id = _book.Sheets.SelectMany(x => (IEnumerable<SheetTable>)x.Tables).Select(t => t.Id).DefaultIfEmpty(0).Max();
            var tables = new List<SheetTable>();
            foreach (var t in s.Tables) tables.Add(t with { Id = ++id, Name = FreeTableName(t.Name.TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9'), tables), Part = null });
            var renames = tables.Select((t, i) => new RenameTable(s.Tables[i].Name, t.Name)).ToArray();
            string Own(string f)
            {
                foreach (var r in renames)
                    if (f.Contains(r.Table, StringComparison.OrdinalIgnoreCase)) f = References.Adjust(f, s.Name, r);
                return f;
            }
            for (var row = s.Store.NextRow(0); row >= 0; row = s.Store.NextRow(row + 1))
            {
                var cells = s.Store.Row(row).ToArray();
                for (var i = 0; i < cells.Length; i++)
                    if (cells[i].Extra != 0)
                    {
                        var x = s.Extras[cells[i].Extra];
                        if (x.Info is FormulaTemplate { FileIndex: >= 0 } t) x.Info = new FormulaTemplate(t.Text, t.Row, t.Column);
                        else if (x.Info is ArrayFormula a) x.Info = a.Copy();
                        if (renames.Length > 0 && s.FormulaOf(cells[i], row, cells[i].Column) is { } f && Own(f) is var own && own != f) x = new CellExtra { Formula = own, Text = x.Text, Info = x.Info as ArrayFormula };
                        cells[i].Extra = copy.Extras.Add(x);
                    }
                ref var r = ref copy.Store.RowRef(row, out _);
                var p = s.Store.Properties(row);
                (r.Height, r.StyleId, r.Outline, r.Flags) = (p.Height, p.StyleId, p.Outline, p.Flags | RowFlags.Dirty);
                copy.Store.SetRow(row, cells);
            }
            (copy.TabColor, copy.View, copy.Defaults, copy.Columns, copy.Merges) = (s.TabColor, s.View, s.Defaults, s.Columns, s.Merges);
            (copy.Page, copy.Protection, copy.SummaryBelow, copy.SummaryRight, copy.HadArrays, copy.Arrays) = (s.Page, s.Protection is { } sp ? sp with { } : null, s.SummaryBelow, s.SummaryRight, s.HadArrays, s.Arrays);
            // copies of the items have no XML of their own: they are written anew into the new part
            copy.Hyperlinks = Fresh(s.Hyperlinks, h => h with { });
            copy.Validations = Fresh(s.Validations, v => v with { Formula1 = v.Formula1 is { } a ? Own(a) : null, Formula2 = v.Formula2 is { } z ? Own(z) : null });
            copy.Rules = Fresh(s.Rules, r => Rule(r, Own) with { });
            copy.Comments = Seq<ThreadedComment>.Of(Renumbered(s.Comments, c => c));
            copy.Notes = Fresh(s.Notes, n => n.IsConversation && copy.ThreadAt(n.Cell.Row, n.Cell.Column) is { Count: > 0 } thread ? PlainConversation(thread, n) : n with { });
            copy.Sparklines = Fresh(s.Sparklines, g => g with { });
            copy.Drawings = Fresh(s.Drawings.Where(d => d.Kind is not (DrawingKind.Slicer or DrawingKind.Timeline)), d => d.Kind == DrawingKind.Chart ? _book.CopyChart(d, s.Name, name) : d with { });
            copy.Filter = s.Filter is { } filter ? filter with { } : null;
            copy.Tables = Seq<SheetTable>.Of(tables.Select(t => TableFormulas(t, Own)));
            copy.IsDirty = true;
            var list = _book.SheetList.ToList();
            list.Insert(Math.Clamp(at, 0, list.Count), copy);
            SetSheets(list);
            if (s.Pivots.Count + s.Slicers.Count + s.Timelines.Count > 0) CopyPivots(s, copy);
            // names of the sheet itself, and those of the workbook that point at it: the copy means its own cells by them
            var all = (IEnumerable<DefinedName>)_book.Names;
            SetNames(Join(_book.Names, all.Where(n => n.Sheet == s || n.Sheet is null && References.Adjust(n.Formula, s.Name, new RenameSheet(s.Name, name)) != n.Formula && !all.Any(o => o.Sheet == s && o.Name.Equals(n.Name, StringComparison.OrdinalIgnoreCase))).Select(n => n with { Sheet = copy, Formula = References.Adjust(n.Formula, s.Name, new RenameSheet(s.Name, name)) })));
            SetActive(copy);
        });
        return copy;

        static Seq<T> Fresh<T>(Seq<T> items, Func<T, T> make) => Seq<T>.Of(((IEnumerable<T>)items).Select(make));
    }

    public void SetTabColor(Worksheet s, SheetColor color) => Edit("Edit.TabColor", s, () => Set(s, ChangeKind.Sheets, () => s.TabColor, v => s.TabColor = v, color));

    public void SetVisibility(Worksheet s, SheetVisibility v) => Edit(v == SheetVisibility.Visible ? "Edit.ShowSheet" : "Edit.HideSheet", null, () =>
    {
        if (v != SheetVisibility.Visible && s.Visibility == SheetVisibility.Visible && _book.Sheets.Count(x => x.Visibility == SheetVisibility.Visible) < 2) throw new SheetEditException(EditError.LastVisibleSheet);
        Set(s, ChangeKind.Sheets, () => s.Visibility, x => s.Visibility = x, v);
        if (_book.Active.Visibility != SheetVisibility.Visible)
        {
            var i = s.Index;
            SetActive(_book.Sheets.Skip(i).Concat(_book.Sheets.Take(i).Reverse()).First(x => x.Visibility == SheetVisibility.Visible));
        }
    });

    // ───────────── view ─────────────

    /// <summary>Freezes the rows above and the columns left of a cell of the visible part; (0, 0) = no frozen panes.</summary>
    public void Freeze(Worksheet s, int rows, int columns, CellRef topLeft = default) => Edit("Edit.Freeze", s, () => SetView(s, s.View with
    {
        TopLeft = topLeft,
        Pane = rows == 0 && columns == 0 ? null : new SheetPane(PaneState.Frozen, columns, rows, new CellRef(topLeft.Row + rows, topLeft.Column + columns)) { Active = rows > 0 && columns > 0 ? "bottomRight" : rows > 0 ? "bottomLeft" : "topRight" },
        Selections = new[] { s.View.Selection with { Pane = rows > 0 && columns > 0 ? "bottomRight" : rows > 0 ? "bottomLeft" : columns > 0 ? "topRight" : "topLeft" } },
    }));

    /// <summary>Grid lines, headings, zeros, zoom…: everything of a view that belongs into the file and is worth a step.</summary>
    public void SetView(Worksheet s, SheetView view, string action = "Edit.View") => Edit(action, s, () => SetView(s, view));

    private void SetView(Worksheet s, SheetView v) => Set(s, ChangeKind.View, () => s.View, x => s.View = x, v);

    /// <summary>Remembers selection, scroll place and zoom for the next saving; this is no change of the document.</summary>
    public void RememberView(Worksheet s, SheetSelection selection, CellRef topLeft, int zoom)
    {
        _book.WaitForWriting();
        var others = s.View.Selections.Where(x => x.Pane != selection.Pane);
        s.View = s.View with { Selections = others.Add(selection), Zoom = zoom, TopLeft = s.View.Pane is null ? topLeft : s.View.TopLeft, Pane = s.View.Pane is { } p ? p with { TopLeft = topLeft } : null };
        s.Dirty |= ChangeKind.View;
    }

    public void SetPageSetup(Worksheet s, PageSetup page) => Edit("Edit.PageSetup", s, () => SetPage(s, page));

    /// <summary>
    /// Page breaks by hand: a page starts at each of these rows and columns (numbers on the sheet, 0 never counts). Dragging one is
    /// giving the list with another number in it.
    /// </summary>
    public void SetPageBreaks(Worksheet s, IEnumerable<int> rows, IEnumerable<int> columns) => Edit("Edit.PageBreaks", s, () =>
        SetPage(s, s.Page with { RowBreaks = [.. rows.Where(r => r is > 0 and < CellRef.MaxRows).Distinct().Order()], ColumnBreaks = [.. columns.Where(c => c is > 0 and < CellRef.MaxColumns).Distinct().Order()] }));

    /// <summary>Print area; empty = everything.</summary>
    public void SetPrintArea(Worksheet s, Seq<CellRange> ranges) => Edit("Edit.PrintArea", s, () => SetBuiltInName(s, DefinedName.PrintArea, ranges.Count == 0 ? null : string.Join(',', ((IEnumerable<CellRange>)ranges).Select(r => SheetRef(s, r)))));

    /// <summary>Rows and columns repeated on every page; null = none.</summary>
    public void SetPrintTitles(Worksheet s, (int First, int Last)? rows, (int First, int Last)? columns) => Edit("Edit.PrintTitles", s, () =>
    {
        var parts = new List<string>();
        if (columns is { } c) parts.Add(SheetRef(s, new CellRange(0, c.First, CellRef.MaxRows - 1, c.Last)));
        if (rows is { } r) parts.Add(SheetRef(s, new CellRange(r.First, 0, r.Last, CellRef.MaxColumns - 1)));
        SetBuiltInName(s, DefinedName.PrintTitles, parts.Count == 0 ? null : string.Join(',', parts));
    });

    private void SetBuiltInName(Worksheet s, string name, string? formula)
    {
        var names = _book.Names.Where(n => !(n.Sheet == s && n.Name.Equals(name, StringComparison.OrdinalIgnoreCase)));
        SetNames(formula is null ? names : names.Add(new DefinedName(name, formula, s)));
    }

    /// <summary>Locks or opens the structure of the workbook.</summary>
    public void SetWorkbookProtection(WorkbookProtection? p) => Edit("Edit.WorkbookProtection", null, () => Set(null, ChangeKind.Sheets, () => _book.Protection, x => _book.Protection = x, p));

    public void SetProtection(Worksheet s, SheetProtection? p) => Edit("Edit.Protection", s, () => Set(s, ChangeKind.Protection, () => s.Protection, x => s.Protection = x, p));

    // ───────────── names ─────────────

    /// <summary>Why a word cannot be a name for cells, null when it can.</summary>
    public static bool IsValidName(string name) =>
        name.Length is > 0 and <= 255 && (char.IsLetter(name[0]) || name[0] is '_' or '\\') && name.All(c => char.IsLetterOrDigit(c) || c is '_' or '.' or '\\' or '?') && CellRef.Parse(name) is null
        && !name.Equals("R", StringComparison.OrdinalIgnoreCase) && !name.Equals("C", StringComparison.OrdinalIgnoreCase) && !Tokenizer.IsBool(name, out _);

    /// <summary>Adds or replaces a name; <paramref name="old"/> = the one it takes the place of (formulas follow a new spelling).</summary>
    public void SetName(DefinedName name, DefinedName? old = null) => Edit("Edit.Name", null, () =>
    {
        if (!name.IsBuiltIn && !IsValidName(name.Name)) throw new SheetEditException(EditError.InvalidName);
        var same = _book.Names.IndexOf(n => n.Sheet == name.Sheet && n.Name.Equals(name.Name, StringComparison.OrdinalIgnoreCase));
        if (old is not null)
        {
            if (same >= 0 && !ReferenceEquals(_book.Names[same], old) && _book.Names[same] != old) throw new SheetEditException(EditError.NameTaken);
            if (!old.Name.Equals(name.Name, StringComparison.OrdinalIgnoreCase)) RewriteAll((f, _) => RenameIn(f, old.Name, name.Name), f => !f.Contains(old.Name, StringComparison.OrdinalIgnoreCase));
            same = _book.Names.IndexOf(n => n.Sheet == old.Sheet && n.Name.Equals(old.Name, StringComparison.OrdinalIgnoreCase));
        }
        SetNames(same >= 0 ? _book.Names.SetAt(same, name) : _book.Names.Add(name));
        RecalculateUsers(name.Name);
    });

    public void DeleteName(DefinedName name) => Edit("Edit.DeleteName", null, () =>
    {
        SetNames(_book.Names.Where(n => n != name));
        RecalculateUsers(name.Name);
    });

    /// <summary>Formulas that read a name (or a table), also by way of other names, are computed again.</summary>
    private void RecalculateUsers(params IEnumerable<string> changed)
    {
        var names = changed.ToList();
        if (names.Count == 0) return;
        for (var i = 0; i < names.Count; i++)
            foreach (var n in _book.Names)
                if (!names.Contains(n.Name, StringComparer.OrdinalIgnoreCase) && n.Formula.Contains(names[i], StringComparison.OrdinalIgnoreCase)) names.Add(n.Name);
        var known = new Dictionary<FormulaTemplate, bool>(ReferenceEqualityComparer.Instance); // formulas filled over many cells are looked at once
        foreach (var s in _book.Sheets)
        {
            s.WaitLoaded();
            for (var row = s.Store.NextRow(0); row >= 0; row = s.Store.NextRow(row + 1))
                foreach (var c in s.Store.Row(row))
                    if (c.Extra != 0 && Mentions(s.Extras[c.Extra]))
                    {
                        _open!.Rewritten = true;
                        var at = (s, new CellRange(row, c.Column, row, c.Column));
                        _open.Before.Add(at);
                        _open.After.Add(at);
                    }
        }

        bool Mentions(in CellExtra x)
        {
            if (x.Formula is { } own) return Any(own);
            if (x.Info is not FormulaTemplate t) return false;
            return known.TryGetValue(t, out var does) ? does : known[t] = Any(t.Text);
        }

        bool Any(string f) => names.Exists(n => f.Contains(n, StringComparison.OrdinalIgnoreCase));
    }

    private static string RenameIn(string formula, string from, string to)
    {
        var sb = new System.Text.StringBuilder(formula.Length + 8);
        foreach (var t in Tokenizer.Tokenize(formula))
        {
            var text = t.In(formula);
            if (t.Kind == Formulas.TokenKind.Name)
            {
                var bang = text.LastIndexOf('!');
                if (text.AsSpan(bang + 1).Equals(from, StringComparison.OrdinalIgnoreCase)) text = string.Concat(text.AsSpan(0, bang + 1), to);
            }
            sb.Append(text);
        }
        return sb.ToString();
    }

    // ───────────── links and notes ─────────────

    /// <summary>A link on cells, with Excel's look for links; an empty cell gets the address as its text.</summary>
    public void SetHyperlink(Worksheet s, Hyperlink link) => Edit("Edit.Hyperlink", s, () =>
    {
        SetHyperlinks(s, s.Hyperlinks.Where(h => !h.Range.Intersects(link.Range)).Add(link));
        if (s.Value(link.Range.Top, link.Range.Left).IsEmpty)
            Put(s, link.Range.Top, CellOf(s, link.Range.Left, CellAt(s, link.Range.Top, link.Range.Left).Style, CellValue.Of(link.Display ?? link.Target ?? link.Location ?? "")));
        Format(s, link.Range, LinkLook);
    });

    public void RemoveHyperlinks(Worksheet s, CellRange range) => Edit("Edit.RemoveHyperlink", s, () =>
    {
        var gone = ((IEnumerable<Hyperlink>)s.Hyperlinks).Where(h => h.Range.Intersects(range)).ToArray();
        SetHyperlinks(s, s.Hyperlinks.Where(h => !h.Range.Intersects(range)));
        var normal = _book.Styles.NormalFont;
        foreach (var h in gone) Format(s, h.Range, x => x with { Font = x.Font with { Underline = UnderlineKind.None, Color = normal.Color } });
    });

    private static CellStyle LinkLook(CellStyle s) => s with { Font = s.Font with { Underline = UnderlineKind.Single, Color = SheetColor.Theme(10) } };

    private void Link(Worksheet s, CellRange range, string address)
    {
        SetHyperlinks(s, s.Hyperlinks.Add(new Hyperlink(range) { Target = address.StartsWith("www.", StringComparison.OrdinalIgnoreCase) ? "http://" + address : address }));
        Format(s, range, LinkLook);
    }

    /// <summary>Adds or replaces the note of a cell; null text takes it away.</summary>
    public void SetNote(Worksheet s, CellRef cell, string? text, string author = "") => Edit(text is null ? "Edit.DeleteNote" : "Edit.Note", s, () =>
    {
        var at = s.Notes.IndexOf(n => n.Cell == cell);
        if (text is null)
        {
            if (at >= 0) SetNotes(s, s.Notes.RemoveAt(at));
            SetComments(s, s.Comments.Where(c => c.Cell != cell));
            return;
        }
        if (s.ThreadAt(cell.Row, cell.Column).Count > 0) throw new SheetEditException(EditError.HasComment);
        var rich = new RichText(new[] { new TextRun(text, new CellFont { Name = "Tahoma", Size = 9, Color = SheetColor.Indexed(81) }) });
        SetNotes(s, at >= 0 ? s.Notes.SetAt(at, s.Notes[at] with { Text = rich }) : s.Notes.Add(new CellNote(cell, author, rich)));
    });

    public void SetNoteVisible(Worksheet s, CellRef cell, bool visible) => Edit("Edit.Note", s, () => SetNotes(s, s.Notes.Map(n => n.Cell == cell && n.Visible != visible ? n with { Visible = visible } : n)));

    // ───────────── validations and rules ─────────────

    /// <summary>Sets the validation of ranges (kind Any without messages takes it away).</summary>
    public void SetValidation(Worksheet s, DataValidation v) => Edit("Edit.Validation", s, () =>
    {
        var list = s.Validations;
        foreach (var r in v.Ranges) list = list.Map(x => Without(x.Ranges, r) is var left && left == x.Ranges ? x : left.Count == 0 ? null : x with { Ranges = left });
        SetValidations(s, v is { Kind: ValidationKind.Any, Prompt: null, PromptTitle: null } ? list : list.Add(v));
    });

    /// <summary>A new rule, stronger than all others.</summary>
    public void AddRule(Worksheet s, ConditionalFormat rule) => Edit("Edit.Rule", s, () =>
        SetRules(s, Seq<ConditionalFormat>.Of(((IEnumerable<ConditionalFormat>)s.Rules).Select(r => r with { Priority = r.Priority + 1 }).Prepend(Modern(rule) with { Priority = 1 }))));

    /// <summary>Data bars made here have the settings of Excel 2010 and later: the zero line, bars as long as the cell.</summary>
    private static ConditionalFormat Modern(ConditionalFormat r) => r.DataBar is { ExtendedId: null } b
        ? r with { DataBar = b with { ExtendedId = NewId(), MinLength = 0, MaxLength = 100, NegativeColor = b.NegativeColor.IsSet ? b.NegativeColor : SheetColor.Rgb(0xFF0000), AxisColor = b.AxisColor.IsSet ? b.AxisColor : SheetColor.Rgb(0x000000) } } : r;

    /// <summary>All rules of a sheet as the rule manager leaves them; their order is their priority.</summary>
    public void SetRules(Worksheet s, IReadOnlyList<ConditionalFormat> rules) => Edit("Edit.Rules", s, () => SetRules(s, Seq<ConditionalFormat>.Of(rules.Select((r, i) => r.SourceXml is null && r.OriginXml is null ? Modern(r) with { Priority = i + 1 } : r.Priority == i + 1 ? r : r with { Priority = i + 1 }))));

    /// <summary>Takes rules off ranges (off the whole sheet without ranges).</summary>
    public void ClearRules(Worksheet s, Seq<CellRange> ranges = default) => Edit("Edit.ClearRules", s, () =>
    {
        var list = s.Rules;
        if (ranges.Count == 0) list = default;
        foreach (var r in ranges) list = list.Map(x => Without(x.Ranges, r) is var left && left == x.Ranges ? x : left.Count == 0 ? null : x with { Ranges = left });
        SetRules(s, list);
    });

    /// <summary>
    /// What a typed value breaks: the validation of the cell when it forbids the value, null when it is fine. A list may be a range,
    /// a name or typed values.
    /// </summary>
    public DataValidation? BrokenValidation(Worksheet s, int row, int column, CellValue value)
    {
        if (s.ValidationAt(row, column) is not { ShowError: true } v || v.Kind == ValidationKind.Any) return null;
        if (value.IsEmpty) return v.AllowBlank ? null : v;
        var origin = OriginOf(v.Ranges);
        CellValue Eval(string? f) => f is null ? default : _book.Recalculator.Evaluate(f, s.Index, origin, new CellRef(row, column), asArray: false);
        switch (v.Kind)
        {
            case ValidationKind.Custom: return Eval(v.Formula1) is { Kind: ValueKind.Bool or ValueKind.Number } b && b.Number != 0 ? null : v;
            case ValidationKind.List:
                var text = value.Kind == ValueKind.Text ? value.Text : s.Text(row, column).Text;
                foreach (var item in ListValues(s, v, new CellRef(row, column)))
                    if (string.Equals(item.Text, value.Kind == ValueKind.Text ? value.Text : text, v.Formula1?.StartsWith('"') == true ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase) || (item.Value.Kind == ValueKind.Number && item.Value == value)) return null;
                return v;
            default:
                double x;
                if (v.Kind == ValidationKind.TextLength) x = (value.Kind == ValueKind.Text ? value.Text : value.ToString()).Length;
                else if (value.Kind != ValueKind.Number || (v.Kind == ValidationKind.Whole && value.Number != Math.Floor(value.Number))) return v;
                else x = value.Number;
                CellValue a = Eval(v.Formula1), c = Eval(v.Formula2);
                if (a.Kind != ValueKind.Number) return null; // cannot be judged
                var ok = v.Operator switch
                {
                    CompareOp.Between => x >= a.Number && x <= c.Number, CompareOp.NotBetween => x < a.Number || x > c.Number, CompareOp.Equal => x == a.Number, CompareOp.NotEqual => x != a.Number,
                    CompareOp.Greater => x > a.Number, CompareOp.Less => x < a.Number, CompareOp.GreaterOrEqual => x >= a.Number, _ => x <= a.Number,
                };
                return ok ? null : v;
        }
    }

    /// <summary>The entries of a drop-down list.</summary>
    public IReadOnlyList<(string Text, CellValue Value)> ListValues(Worksheet s, DataValidation v, CellRef at)
    {
        if (v.Kind != ValidationKind.List || v.Formula1 is not { Length: > 0 } f) return [];
        var list = new List<(string, CellValue)>();
        if (f[0] == '"')
        {
            foreach (var item in f.Trim('"').Replace("\"\"", "\"").Split(',')) list.Add((item.Trim(), CellValue.Of(item.Trim())));
            return list;
        }
        // a plain range shows its cells as they look
        if (Tokenizer.Tokenize(References.Offset(f, at.Row - OriginOf(v.Ranges).Row, at.Column - OriginOf(v.Ranges).Column)) is [{ Kind: Formulas.TokenKind.Reference, Ref: { Book: null, LastSheet: null, Kind: not RefKind.Invalid } r }])
        {
            var on = r.Sheet is null ? s : _book.Sheet(r.Sheet);
            if (on is null) return [];
            on.WaitLoaded();
            var range = r.Kind switch { RefKind.Columns => new CellRange(0, r.A.Column, CellRef.MaxRows - 1, r.B.Column), RefKind.Rows => new CellRange(r.A.Row, 0, r.B.Row, CellRef.MaxColumns - 1), _ => new CellRange(r.A.Row, r.A.Column, r.B.Row, r.B.Column) };
            foreach (var (row, column) in Cells(on, new[] { range }))
                if (on.Value(row, column) is { IsEmpty: false } value) list.Add((on.Text(row, column).Text.Trim(), value));
            return list;
        }
        var result = _book.Recalculator.Evaluate(f, s.Index, OriginOf(v.Ranges), at, asArray: true);
        foreach (var x in result.Kind == ValueKind.Array ? result.Array.Cast<CellValue>() : [result])
            if (!x.IsEmpty && !x.IsError) list.Add((NumberFormats.Get("General").Format(x, _book.Culture).Text, x));
        return list;
    }
}
