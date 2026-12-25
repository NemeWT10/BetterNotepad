using System.Globalization;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet.Formulas;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>
/// Connects the ribbon's "sheet.*" commands to a <see cref="WorkbookView"/>. The view opens its forms itself; the app
/// adds commands of its own to the result (file pictures, spelling, printing).
/// </summary>
public static partial class SheetCommands
{
    private static readonly string[] Slots = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"];

    /// <summary>A color of the ribbon as a workbook keeps it: theme colors go on following the theme.</summary>
    public static SheetColor ToSheet(RibbonColor c) => Array.IndexOf(Slots, c.ThemeSlot) is >= 0 and var i ? SheetColor.Theme(i, c.Tint) : c.Color is { } rgb ? SheetColor.Rgb(rgb) : SheetColor.None;

    public static RibbonColor ToRibbon(SheetColor c, Palette p) => new(p.Resolve(c), c.Kind == ColorKind.Theme && c.Value < Slots.Length ? Slots[c.Value] : null, c.Tint);

    public static RibbonCommands Connect(WorkbookView v)
    {
        var r = new RibbonCommands();
        // settings of the page can be changed under the print view, everything else waits
        bool CanPage() => v.Sheet is not null && !v.IsReadOnly && !v.IsEditing;
        bool Can() => CanPage() && v.Overlay is null;
        bool Cells() => Can() && v.Info?.Drawing is null;
        // letters: those of the selected cells, or of the selected shape and what is written in it
        bool Texts() => Can() && v.CanFormatText;
        bool Letters() => Cells() || Texts();
        ShapeTextState? Shape() => v.TextState;
        void Letter(Func<CellFont, CellFont> cell, Func<LetterLook, LetterChange> shape)
        {
            if (v.CanFormatText) v.FormatText(shape);
            else v.SetFormat(s => s with { Font = cell(s.Font) });
        }
        void Switch(string what)
        {
            if (v.CanFormatText) v.ToggleText(what);
            else v.Format(what);
        }
        CellStyle Style() => v.Info?.Style ?? CellStyle.Default;
        void Set(Func<CellStyle, CellStyle> change) => v.SetFormat(change);
        void Dialogs(params string[] ids)
        {
            foreach (var id in ids) r.Add(id, () => v.RequestDialog(id["sheet.".Length..]), Cells);
        }

        // ── home ──
        r.Add("sheet.undo", v.Undo, () => v.CanUndo || v.IsEditing).Add("sheet.redo", v.Redo, () => v.CanRedo || v.IsEditing);
        r.Add("sheet.cut", v.Cut, Can).Add("sheet.copy", v.Copy, () => v.Sheet is not null).Add("sheet.paste", () => v.Paste(), Can);
        foreach (var (id, kind) in new[] { ("values", PasteKind.Values), ("formulas", PasteKind.Formulas), ("formats", PasteKind.Formats),
            ("transpose", PasteKind.Transposed) }) r.Add("sheet.paste." + id, () => v.Paste(kind), Can);
        r.Toggle("sheet.painter", () => v.StartPainter(), () => v.IsPainting, Cells);
        r.Add<string>("sheet.font", name => Letter(f => f with { Name = name, Scheme = FontScheme.None }, _ => new LetterChange { Font = name }),
            () => new RibbonState(Letters(), false, Shape() is { } t ? t.Font : Style().Font.Name));
        r.Add<double>("sheet.font.size", size => Letter(f => f with { Size = Math.Clamp(size, 1, 409) }, _ => new LetterChange { Size = size }),
            () => new RibbonState(Letters(), false, Shape() is { } t ? t.Size : Style().Font.Size));
        foreach (var (id, by) in new[] { ("grow", 1), ("shrink", -1) })
            r.Add("sheet.font." + id, () => Letter(f => f with { Size = NextSize(f.Size, by) }, l => new LetterChange { Size = NextSize(l.Size, by) }), Letters);
        r.Toggle("sheet.bold", () => Switch("bold"), () => Shape()?.Bold ?? Style().Font.Bold, Letters).Toggle("sheet.italic", () => Switch("italic"), () => Shape()?.Italic ?? Style().Font.Italic, Letters)
            .Toggle("sheet.strike", () => Switch("strike"), () => Shape()?.Strike ?? Style().Font.Strike, Letters);
        r.Toggle("sheet.underline", () => Switch("underline"), () => Shape() is { } t ? t.Underline is not (null or "none") : Style().Font.Underline != UnderlineKind.None, Letters);
        r.Add<string>("sheet.underline.style", k => Letter(f => f with { Underline = k == "double" ? UnderlineKind.Double : UnderlineKind.Single }, _ => new LetterChange { Underline = k == "double" ? "dbl" : "sng" }),
            () => new RibbonState(Letters(), false, Shape() is { } t ? t.Underline switch { "dbl" => "double", "sng" => "single", _ => null }
                : Style().Font.Underline switch { UnderlineKind.Double => "double", UnderlineKind.Single => "single", _ => null }));
        r.Add<RibbonColor>("sheet.fill", c => Set(s => s with { Fill = ToSheet(c) is { IsSet: true } f ? CellFill.Solid(f) : CellFill.None }),
            () => new RibbonState(Cells(), false, v.Book is { } b ? ToRibbon(Style().Fill.Foreground, b.Palette) : null));
        r.Add<RibbonColor>("sheet.font.color", c => Letter(f => f with { Color = ToSheet(c) is { IsSet: true } k ? k : SheetColor.Theme(1) }, _ => new LetterChange { Color = new ObjectColor(c.Color, c.ThemeSlot, c.Tint) }),
            () => new RibbonState(Letters(), false, Shape() is { } t ? t.Color is { } k ? new RibbonColor(k) : null : v.Book is { } b ? ToRibbon(Style().Font.Color, b.Palette) : null));

        var lineColor = SheetColor.Auto;
        var lastBorder = "bottom";
        void Border(string what)
        {
            lastBorder = what;
            BorderLine L(LineKind k) => new(k, lineColor);
            switch (what)
            {
                case "none": v.SetBorders(BorderEdges.All, default); break;
                case "all": v.SetBorders(BorderEdges.All, L(LineKind.Thin)); break;
                case "outside": v.SetBorders(BorderEdges.Outline, L(LineKind.Thin)); break;
                case "thick": v.SetBorders(BorderEdges.Outline, L(LineKind.Medium)); break;
                case "double": v.SetBorders(BorderEdges.Bottom, L(LineKind.Double)); break;
                case "thickbottom": v.SetBorders(BorderEdges.Bottom, L(LineKind.Medium)); break;
                case "topbottom": v.SetBorders(BorderEdges.Top | BorderEdges.Bottom, L(LineKind.Thin)); break;
                default: v.SetBorders(what switch { "top" => BorderEdges.Top, "left" => BorderEdges.Left, "right" => BorderEdges.Right, _ => BorderEdges.Bottom }, L(LineKind.Thin)); break;
            }
        }
        r.Add("sheet.borders", () => Border(lastBorder), Cells).Add<string>("sheet.borders.set", Border, () => new RibbonState(Cells()));
        r.Add<RibbonColor>("sheet.borders.color", c => lineColor = ToSheet(c) is { IsSet: true } x ? x : SheetColor.Auto,
            () => new RibbonState(Cells(), false, v.Book is { } b ? ToRibbon(lineColor, b.Palette) : null));

        foreach (var (id, a, how) in new[] { ("top", VerticalAlign.Top, "t"), ("middle", VerticalAlign.Center, "ctr"), ("bottom", VerticalAlign.Bottom, "b") })
            r.Toggle("sheet.valign." + id, () =>
            {
                if (v.CanFormatText) v.AnchorText(how);
                else Set(s => s with { Alignment = s.Alignment with { Vertical = a } });
            }, () => Shape() is { } t ? t.Anchor == how : Style().Alignment.Vertical == a, Letters);
        foreach (var (id, a, how) in new[] { ("left", HorizontalAlign.Left, "l"), ("center", HorizontalAlign.Center, "ctr"), ("right", HorizontalAlign.Right, "r") })
            r.Toggle("sheet.align." + id, () =>
            {
                if (v.CanFormatText) v.AlignText(how);
                else v.ToggleAlignment(a);
            }, () => Shape() is { } t ? t.Align == how : Style().Alignment.Horizontal == a, Letters);
        r.Add<string>("sheet.rotate.set", k => Set(s => s with { Alignment = s.Alignment with { Rotation = Turned(k) } }),
            () => new RibbonState(Cells(), false, new[] { "none", "up45", "down45", "stacked", "up90", "down90" }.FirstOrDefault(k => Turned(k) == Style().Alignment.Rotation)));
        r.Toggle("sheet.wrap", () => v.Format("wrap"), () => Style().Alignment.Wrap, Cells);
        r.Add("sheet.indent", () => v.ChangeIndent(1), Cells).Add("sheet.outdent", () => v.ChangeIndent(-1), Cells);
        r.Add("sheet.merge", () => v.Merge(center: true), Cells).Add("sheet.merge.across", () => v.Merge(center: false, across: true), Cells).Add("sheet.merge.cells", () => v.Merge(center: false),
            Cells).Add("sheet.unmerge", v.Unmerge, Cells);

        r.Add("sheet.unmergefill", v.UnmergeAndFill, () => Cells() && v.Info is { } i && ((IEnumerable<CellRange>)i.Sheet.Merges).Any(m =>
            i.Ranges.Any(x => x.Intersects(m)))).Add("sheet.centeracross", v.CenterTitle, Cells);
        r.Add("sheet.numbers.convert", v.ConvertToNumbers, Cells).Add("sheet.freeze.header", v.FreezeHeader, Can);
        r.Add<string>("sheet.numfmt", k => v.SetNumberFormat(CodeOf(k, v.Book!.Culture)), () => new RibbonState(Cells(), false, NameOf(v)));
        r.Add("sheet.numfmt.currency", () => v.SetNumberFormat(CodeOf("accounting", v.Book!.Culture)), Cells).Add("sheet.numfmt.percent", () => v.SetNumberFormat("0%"),
            Cells).Add("sheet.numfmt.thousands", () => v.SetNumberFormat("#,##0.00"), Cells);
        r.Add<string>("sheet.numfmt.currency.set", k => v.SetNumberFormat(k switch { "pln" => "#,##0.00\\ [$zł-415]", "eur" => "#,##0.00\\ [$€-1]", "usd" => "[$$-409]#,##0.00",
            "gbp" => "[$£-809]#,##0.00", _ => "[$CHF]\\ #,##0.00" }), () => new RibbonState(Cells()));
        r.Add("sheet.decimals.more", () => v.ChangeDecimals(1), Cells).Add("sheet.decimals.less", () => v.ChangeDecimals(-1), Cells);
        Dialogs("sheet.format.font", "sheet.format.align", "sheet.format.number", "sheet.format.border", "sheet.format.cells", "sheet.paste.dialog", "sheet.style.new");

        // ── styles ──
        ConnectRules(r, v, Cells);
        r.Choices("sheet.table.format.set", () => TableStyles(v)).Add<string>("sheet.table.format.set", v.MakeTable, () => new RibbonState(Cells() && v.Info?.Table is null));
        r.Choices("sheet.style", () => CellStyles(v)).Add<string>("sheet.style", v.ApplyStyle, () =>
            new RibbonState(Cells(), false, v.Book is { } b && Style().Named < b.Styles.Named.Count ? b.Styles.Named[Style().Named].Name : null));

        // ── cells ──
        r.Add("sheet.cells.insert", v.InsertSelected, Cells).Add("sheet.rows.insert", () => v.InsertLines(true), Cells).Add("sheet.columns.insert", () => v.InsertLines(false), Cells);
        r.Add("sheet.cells.delete", v.DeleteSelected, Cells).Add("sheet.rows.delete", () => v.DeleteLines(true), Cells).Add("sheet.columns.delete", () => v.DeleteLines(false), Cells);
        r.Add("sheet.sheet.insert", v.AddSheet, Can).Add("sheet.sheet.delete", v.DeleteSheet, () => Can() && v.Book!.Sheets.Count(s => s.Visibility == SheetVisibility.Visible) > 1);
        r.Add("sheet.row.height", () => v.RequestDialog("rowHeight"), Cells).Add("sheet.column.width", () => v.RequestDialog("columnWidth"), Cells).Add("sheet.row.autofit",
            () => v.SetRowHeight(null), Cells).Add("sheet.column.autofit", () => v.SetColumnWidth(null), Cells);
        r.Add("sheet.rows.hide", () => v.HideSelected(true, true), Cells).Add("sheet.rows.unhide", () => v.HideSelected(true, false), Cells).Add("sheet.columns.hide",
            () => v.HideSelected(false, true), Cells).Add("sheet.columns.unhide", () => v.HideSelected(false, false), Cells);
        r.Add("sheet.sheet.hide", v.HideSheet, () => Can() && v.Book!.Sheets.Count(s => s.Visibility == SheetVisibility.Visible) > 1).Add("sheet.sheet.unhide",
            () => v.RequestDialog("unhideSheet"), () => Can() && v.Book!.Sheets.Any(s => s.Visibility == SheetVisibility.Hidden));
        r.Add("sheet.sheet.rename", v.BeginRenameSheet, Can).Add("sheet.sheet.move", () => v.RequestDialog("moveSheet"), Can);
        r.Add<RibbonColor>("sheet.sheet.color.set", c => v.SetTabColor(ToSheet(c)), () => new RibbonState(Can(), false, v.Sheet is { } s ? ToRibbon(s.TabColor, s.Workbook.Palette) : null));

        // ── editing ──
        r.Add("sheet.sum", () => v.AutoSum(), Cells).Add<string>("sheet.sum.insert", f => v.AutoSum(f.ToUpperInvariant()), () => new RibbonState(Cells()));
        foreach (var d in Enum.GetValues<FillDirection>()) r.Add("sheet.fill." + d.ToString().ToLowerInvariant(), () => v.Fill(d), Cells);
        r.Add("sheet.fill.series", v.FillSeries, Cells).Add("sheet.fill.flash", v.FillByExample, Cells);
        foreach (var (id, parts) in new[] { ("all", ClearParts.All), ("formats", ClearParts.Formats), ("contents", ClearParts.Contents), ("comments", ClearParts.Notes),
            ("links", ClearParts.Hyperlinks) }) r.Add("sheet.clear." + id, () => v.ClearSelected(parts), Cells);
        r.Add("sheet.sort.asc", () => v.Sort(false), Cells).Add("sheet.sort.desc", () => v.Sort(true), Cells).Add("sheet.sort.dialog", () => v.RequestDialog("sortDialog"), Cells);
        r.Toggle("sheet.filter", v.ToggleFilter, () => v.Info is { } i && (i.Table is { } t ? t.Filter : i.Sheet.Filter) is not null, Cells);
        bool Filtered() => Cells() && v.Info is { } i && (i.Table is { } t ? t.Filter : i.Sheet.Filter) is { IsActive: true };
        r.Add("sheet.filter.clear", v.ClearFilter, Filtered).Add("sheet.filter.again", v.ReapplyFilter, Filtered);
        r.Add("sheet.find", () => v.RequestDialog("find")).Add("sheet.replace", () => v.RequestDialog("replace"), Can).Add("sheet.goto", () => v.RequestDialog("goTo"));
        foreach (var what in new[] { "formulas", "comments", "constants", "blanks" }) r.Add("sheet.select." + what, () => v.SelectSpecial(what), () => v.Sheet is not null && !v.IsEditing);

        // ── insert ──
        r.Add("sheet.table", () => v.RequestDialog("makeTable"), () => Cells() && v.Info?.Table is null);
        r.Add("sheet.link", () => v.RequestDialog("link"), Cells).Add("sheet.comment.new", () => v.RequestDialog("comment"), Cells);
        r.Add<string>("sheet.symbol.insert", s => v.InsertText(s), () => new RibbonState(v.Sheet is not null && !v.IsReadOnly));

        // ── page ──
        PageSetup Page() => v.Sheet?.Page ?? new PageSetup();
        void Paper(Func<PageSetup, PageSetup> change) => v.SetPage(change);
        r.Add<string>("sheet.margins.set", k => Paper(p => k switch { "wide" => p with { Left = 1, Right = 1, Top = 1, Bottom = 1, Header = 0.5, Footer = 0.5 },
            "narrow" => p with { Left = 0.25, Right = 0.25, Top = 0.75, Bottom = 0.75, Header = 0.3, Footer = 0.3 },
            _ => p with { Left = 0.7, Right = 0.7, Top = 0.75, Bottom = 0.75, Header = 0.3, Footer = 0.3 } }),
            () => new RibbonState(CanPage(), false, Page() is { Left: 1, Right: 1, Top: 1 } ? "wide" : Page() is { Left: 0.25, Right: 0.25 } ? "narrow"
                : Page() is { Left: 0.7, Right: 0.7, Top: 0.75 } ? "normal" : null));
        r.Add<string>("sheet.orientation.set", k => Paper(p => p with { Landscape = k == "landscape" }), () => new RibbonState(CanPage(), false, Page().Landscape ? "landscape" : "portrait"));
        (string Name, int Number)[] papers = [("letter", 1), ("legal", 5), ("a3", 8), ("a4", 9), ("a5", 11), ("b5", 13)];
        r.Add<string>("sheet.paper.set", k => Paper(p => p with { Paper = Array.Find(papers, x => x.Name == k).Number }),
            () => new RibbonState(CanPage(), false, Array.Find(papers, x => x.Number == Page().Paper).Name));
        r.Add("sheet.printarea.set", v.SetPrintArea, Cells).Add("sheet.printarea.clear", v.ClearPrintArea, CanPage);
        r.Add("sheet.break.insert", () => v.ChangeBreaks(add: true), Cells).Add("sheet.break.remove", () => v.ChangeBreaks(add: false), Cells).Add("sheet.break.reset",
            () => Paper(p => p with { RowBreaks = default, ColumnBreaks = default }), CanPage);
        r.Add<string>("sheet.scale.width", k => Paper(p => Fit(p, width: k, height: null)), () => new RibbonState(CanPage(), false, !Page().FitToPage || Page().FitWidth == 0 ? "auto"
            : Page().FitWidth.ToString(CultureInfo.InvariantCulture)));
        r.Add<string>("sheet.scale.height", k => Paper(p => Fit(p, width: null, height: k)), () =>
            new RibbonState(CanPage(), false, !Page().FitToPage || Page().FitHeight == 0 ? "auto" : Page().FitHeight.ToString(CultureInfo.InvariantCulture)));
        r.Add<double>("sheet.scale", x => Paper(p => p with { Scale = (int)Math.Clamp(Math.Round(x), 10, 400), FitToPage = false }),
            () => new RibbonState(CanPage() && !Page().FitToPage, false, (double)Page().Scale));
        r.Toggle("sheet.grid.show", () => v.ShowsGridLines = !v.ShowsGridLines, () => v.ShowsGridLines, CanPage).Toggle("sheet.headings.show", () => v.ShowsHeadings = !v.ShowsHeadings,
            () => v.ShowsHeadings, CanPage);
        r.Toggle("sheet.grid.print", () => Paper(p => p with { GridLines = !p.GridLines }), () => Page().GridLines, CanPage).Toggle("sheet.headings.print",
            () => Paper(p => p with { Headings = !p.Headings }), () => Page().Headings, CanPage);
        foreach (var (id, page) in new[] { ("sheet.paper.dialog", ""), ("sheet.page.dialog", ""), ("sheet.margins.dialog", ".margins"), ("sheet.headerfooter", ".header"),
            ("sheet.printtitles", ".sheet") }) r.Add(id, () => v.RequestDialog("pageSetup" + page), CanPage);

        // ── formulas ──
        r.Add("sheet.fn.insert", () => v.RequestDialog("insertFunction"), () => v.Sheet is not null && !v.IsReadOnly);
        foreach (var (id, category) in new (string, FunctionCategory)[] { ("financial", FunctionCategory.Financial), ("logical", FunctionCategory.Logical), ("text", FunctionCategory.Text),
            ("date", FunctionCategory.DateTime), ("lookup", FunctionCategory.Lookup), ("math", FunctionCategory.Math),
            ("statistical", FunctionCategory.Statistical), ("engineering", FunctionCategory.Engineering), ("information", FunctionCategory.Information), ("database", FunctionCategory.Database) })
            Functions("sheet.fn." + id + ".insert", () => FunctionCatalog.All.Where(f => f.Category == category));
        Functions("sheet.fn.recent.insert", () => v.RecentFunctions.Select(FunctionCatalog.Find).OfType<FunctionInfo>());
        r.Add("sheet.names", () => v.RequestDialog("names"), Can).Add("sheet.name.define", v.FocusNameBox, Cells).Add("sheet.name.create", () => v.RequestDialog("createNames"), Cells);
        r.Choices("sheet.name.insert", () => v.Book is not { } b ? [] : [.. ((IEnumerable<DefinedName>)b.Names).Where(n => !n.IsBuiltIn
            && !n.Hidden).Select(n => new RibbonChoice(n.Name, n.Name) { Detail = n.Formula })]).Add<string>("sheet.name.insert", n => v.InsertText(v.IsEditing ? n : "=" + n),
            () => new RibbonState(v.Sheet is not null && !v.IsReadOnly));
        r.Toggle("sheet.formulas.show", () => v.ShowsFormulas = !v.ShowsFormulas, () => v.ShowsFormulas, Can).Add("sheet.errors.next", v.NextError, Cells)
            .Add("sheet.errors.explain", v.ExplainError, Cells);
        r.Add<string>("sheet.calc.mode.set", m => v.SetManualCalculation(m == "manual"), () => new RibbonState(Can(), false, v.Book?.ManualCalculation == true ? "manual" : "auto"));
        r.Add("sheet.calc.now", v.Recalculate, Can).Add("sheet.calc.sheet", v.Recalculate, Can);

        // ── data, review ──
        Dialogs("sheet.textcolumns", "sheet.duplicates", "sheet.validation", "sheet.subtotal");
        r.Add("sheet.goalseek", () => v.RequestDialog("goalSeek"), Cells);
        r.Add("sheet.validation.circle", v.CircleInvalid, Cells).Add("sheet.validation.clear", v.ClearCircles, () => Cells() && v.HasCircles);
        r.Add("sheet.group.rows", () => v.GroupSelected(1), Cells).Add("sheet.ungroup.rows", () => v.GroupSelected(-1), Cells).Add("sheet.detail.show", () => v.FoldGroup(false),
            Cells).Add("sheet.detail.hide", () => v.FoldGroup(true), Cells);
        r.Add("sheet.group.auto", v.AutoOutline, Cells).Add("sheet.ungroup.all", v.ClearOutline, Cells);
        r.Toggle("sheet.comment.show", v.ToggleAllNotes, () => v.ShowsAllNotes, () => Can() && v.Sheet!.Notes.Count > 0);
        r.Add("sheet.stats", () => v.RequestDialog("statistics"), () => v.Sheet is not null && !v.IsEditing).Add("sheet.spelling", v.CheckSpelling, () => Cells() && v.CanSpell);
        r.Add("sheet.comment.delete", () => v.ClearSelected(ClearParts.Notes), () => Cells() && v.Info is { } i && i.Sheet.NoteAt(i.Active.Row, i.Active.Column) is not null);
        r.Add("sheet.comment.prev", () => v.GoToNote(-1), () => v.Sheet is { } s && s.Notes.Count + s.Comments.Count > 0).Add("sheet.comment.next", () => v.GoToNote(1), () => v.Sheet is { } s
            && s.Notes.Count + s.Comments.Count > 0);

        r.Toggle("sheet.protect", () => v.RequestDialog("protect"), () => v.IsProtected, Can).Toggle("sheet.protect.book", () => v.RequestDialog("protectBook"), () => v.IsWorkbookProtected, Can);

        // ── view ──
        r.Toggle("sheet.formulabar.show", () => v.ShowsFormulaBar = !v.ShowsFormulaBar, () => v.ShowsFormulaBar);
        r.Add<double>("sheet.zoom.set", z => v.Zoom = z / 100, () => new RibbonState(true, false, Math.Round(v.Zoom * 100))).Add("sheet.zoom.100", () => v.Zoom = 1).Add("sheet.zoom.selection",
            v.ZoomToSelection);
        r.Add("sheet.freeze.panes", v.FreezePanes, () => Can() && !v.IsFrozen).Add("sheet.freeze.row", () => v.FreezeFirst(row: true), Can).Add("sheet.freeze.column",
            () => v.FreezeFirst(row: false), Can).Add("sheet.unfreeze", v.Unfreeze, () => Can() && v.IsFrozen);
        r.Toggle("sheet.view.light", () => v.DarkSheet = false, () => !v.DarkSheet).Toggle("sheet.view.dark", () => v.DarkSheet = true, () => v.DarkSheet);

        // ── table ──
        SheetTable? Table() => v.Info?.Table;
        bool InTable() => Cells() && Table() is not null;
        r.Add<string>("sheet.table.name", v.RenameTable, () => new RibbonState(InTable(), false, Table()?.Name));
        r.Add("sheet.table.resize", () => v.RequestDialog("resizeTable"), InTable).Add("sheet.table.convert", v.ConvertTable, InTable);
        r.Toggle("sheet.table.header", v.ToggleHeader, () => Table()?.HasHeader, InTable)
            .Toggle("sheet.table.total", v.ToggleTotals, () => Table()?.HasTotals, InTable).Toggle("sheet.table.filter", v.ToggleFilter, () => Table()?.Filter is not null, InTable);
        r.Toggle("sheet.table.banded", () => v.ChangeTable(t => t with { RowStripes = !t.RowStripes }), () => Table()?.RowStripes, InTable).Toggle("sheet.table.bandedcols",
            () => v.ChangeTable(t => t with { ColumnStripes = !t.ColumnStripes }), () => Table()?.ColumnStripes, InTable);
        r.Toggle("sheet.table.first", () => v.ChangeTable(t => t with { FirstColumn = !t.FirstColumn }), () => Table()?.FirstColumn, InTable).Toggle("sheet.table.last",
            () => v.ChangeTable(t => t with { LastColumn = !t.LastColumn }), () => Table()?.LastColumn, InTable);
        r.Choices("sheet.table.style", () => TableStyles(v)).Add<string>("sheet.table.style", name => v.ChangeTable(t => t with { StyleName = name }),
            () => new RibbonState(InTable(), false, Table()?.StyleName));
        r.Add("sheet.table.style.clear", () => v.ChangeTable(t => t with { StyleName = null }), InTable);

        // ── drawings ──
        bool Object() => Can() && v.Info?.Drawing is not null;
        static ObjectColor Of(RibbonColor c) => new(c.Color, c.ThemeSlot, c.Tint);
        static RibbonColor? Drawn(Fill? f) => f switch { SolidFill s => new RibbonColor(s.Color), NoFill => RibbonColor.None, _ => null };
        bool Turns() => Object() && v.Info?.Drawing?.Kind is not (DrawingKind.Chart or DrawingKind.Other);
        bool Picture() => Object() && v.Info?.Drawing?.Kind == DrawingKind.Picture;
        r.Add<RibbonColor>("sheet.object.fill", c => v.SetObjectFill(Of(c)),
            () => new RibbonState(Object() && v.Info?.Drawing?.Kind != DrawingKind.Connector, false, Drawn(v.SelectedObjectLook?.Fill)));
        r.Add<RibbonColor>("sheet.object.outline", c => v.SetObjectLine(Of(c)), () => new RibbonState(Object(), false, Drawn(v.SelectedObjectLook?.Line.Fill)));
        r.Add<double>("sheet.object.outline.width", w => v.SetObjectLine(width: w), () => new RibbonState(Object(), false, v.SelectedObjectState?.LineWidth));
        r.Add<string>("sheet.object.outline.dash", k => v.SetObjectLine(dash: k), () => new RibbonState(Object(), false, v.SelectedObjectState?.Dash));
        r.Add("sheet.object.rotate.right", () => v.RotateObject(90), Turns).Add("sheet.object.rotate.left", () => v.RotateObject(-90), Turns);
        r.Add("sheet.object.flip.h", () => v.FlipObject(vertical: false), Turns).Add("sheet.object.flip.v", () => v.FlipObject(vertical: true), Turns);
        r.Toggle("sheet.object.lock", v.ToggleObjectLock, () => v.IsObjectLocked, Object);
        r.Toggle("sheet.picture.crop", v.CropObject, () => v.IsCropping, Picture).Add("sheet.picture.reset", v.ResetPicture, Picture);
        r.Add("sheet.picture.replace", () => v.RequestDialog("replacePicture"), Picture);
        r.Add("sheet.object.front", () => v.OrderObject(true, all: false), Object).Add("sheet.object.front.all", () => v.OrderObject(true), Object)
            .Add("sheet.object.back", () => v.OrderObject(false, all: false),
            Object).Add("sheet.object.back.all", () => v.OrderObject(false), Object);
        // the ribbon counts in points whatever unit its fields show
        const double points = 72 / 2.54;
        r.Add<double>("sheet.object.width", pt => v.ResizeObject(pt / points, null), () => new RibbonState(Object(), false, v.ObjectSize?.Width * points))
            .Add<double>("sheet.object.height", pt => v.ResizeObject(null, pt / points), () => new RibbonState(Object(), false, v.ObjectSize?.Height * points));
        r.Add<string>("sheet.object.align", v.AlignObject, () => new RibbonState(Object()));
        r.Add<string>("sheet.shape.insert", v.InsertShape, () => new RibbonState(Can())).Add("sheet.textbox", () => v.InsertShape("textbox"), Can);
        r.Add("sheet.picture", () => v.RequestDialog("picture"), Can).Add("sheet.picture.paste", () => v.Paste(), Can);

        // ── charts ──
        ChartModel? Chart() => Can() ? v.SelectedChart : null;
        string? Axis(bool value) => Chart()?.Axes.FirstOrDefault(a => a.Kind == ChartAxisKind.Value == value)?.Id;
        r.Add<string>("sheet.chart.insert", v.InsertChart, () => new RibbonState(Cells()));
        r.Add<string>("sheet.chart.type.set", k => v.ChangeChart(c => c.SetKind(k == "doughnut" ? ChartKind.Doughnut : Enum.Parse<ChartKind>(k, ignoreCase: true))),
            () => new RibbonState(Chart() is not null));
        r.Add<string>("sheet.chart.title.set", k => v.ChangeChart(c => c.SetTitle(k == "none" ? null : Chart()?.Title?.Plain ?? v.Labels["newChart"])),
            () => new RibbonState(Chart() is not null, false, Chart()?.Title is null ? "none" : "above"));
        r.Add<string>("sheet.chart.legend.set", k => v.ChangeChart(c => c.SetLegend(k == "none" ? null : k[..1])), () => new RibbonState(Chart() is not null));
        r.Toggle("sheet.chart.labels", () => v.ChangeChart(c => c.SetLabels(!HasLabels())), () => HasLabels(), () => Chart() is not null);
        r.Toggle("sheet.chart.grid", () => v.ChangeChart(c => Axis(true) is { } id ? c.SetGridlines(id, !HasGrid()) : c), () => HasGrid(), () => Axis(true) is not null);
        bool HasAxes() => Chart()?.Axes.Any(static a => !a.Deleted) == true;
        r.Toggle("sheet.chart.axes", () => v.ChangeChart(c => v.SelectedChart!.Axes.Aggregate(c, (e, a) => e.SetAxisShown(a.Id, !HasAxes()))), () => HasAxes(), () => Chart()?.Axes.Count > 0);
        r.Add("sheet.chart.switch", v.SwitchChartData, () => Chart() is not null);
        r.Add("sheet.chart.data", () => v.RequestDialog("chartData"), () => Chart() is not null);
        static bool Shown(ChartLabels? l) => l is { Deleted: false } && (l.Value || l.Percent || l.Category || l.Series || l.BubbleSize);
        bool HasLabels() => Chart()?.Groups.Any(g => Shown(g.Labels) || g.Series.Any(s => Shown(s.Labels))) == true;
        bool HasGrid() => Chart()?.Axes.Any(a => a.Kind == ChartAxisKind.Value && a.MajorGrid is not null) == true;
        r.Add("sheet.object.text", v.EditSelected, () => Texts() && !v.IsWriting);
        r.Add("sheet.object.alt", () => v.RequestDialog("altText"), Object);
        ConnectPivots(r, v, Can, Cells);
        return r;

        void Functions(string id, Func<IEnumerable<FunctionInfo>> list) => r
            .Choices(id, () => [.. list().Select(f => new RibbonChoice(f.Name, f.NameIn(v.Locale.Polish)) { Detail = f.DescriptionIn(v.Locale.Polish) }).OrderBy(c => c.Label,
                StringComparer.CurrentCultureIgnoreCase)])
            .Add<string>(id, v.InsertFunction, () => new RibbonState(v.Sheet is not null && !v.IsReadOnly));
    }

    /// <summary>Quick conditional formats; the ones with a value to type ask through a dialog ("cf.greater"…).</summary>
    private static void ConnectRules(RibbonCommands r, WorkbookView v, Func<bool> can)
    {
        foreach (var id in new[] { "greater", "less", "between", "equal", "text", "date", "duplicates", "top10", "top10percent", "bottom10", "bottom10percent", "above", "below", "new",
            "manage" }) r.Add("sheet.cf." + id, () => v.RequestDialog("cf." + id), can);
        r.Add<string>("sheet.cf.bars", k => v.AddRule(new ConditionalFormat(RuleKind.DataBar, default)
        {
            DataBar = new DataBarRule(new RuleThreshold(ThresholdKind.AutoMin), new RuleThreshold(ThresholdKind.AutoMax),
                SheetColor.Rgb(k switch { "green" => 0x63C384u, "red" => 0xFF555Au, "orange" => 0xFFB628u, "lightblue" => 0x008AEFu, "purple" => 0xD6007Bu, _ => 0x638EC6u }))
            {
                MinLength = 0, MaxLength = 100, NegativeColor = SheetColor.Rgb(0xFF0000), AxisColor = SheetColor.Rgb(0x000000),
            },
        }), () => new RibbonState(can()));
        r.Add<string>("sheet.cf.scales", k =>
        {
            // named from the highest value down; the file wants the lowest first
            var colors = k.Split('-').Reverse().Select(c => SheetColor.Rgb(c switch { "green" => 0x63BE7Bu, "yellow" => 0xFFEB84u, "red" => 0xF8696Bu, "blue" => 0x5A8AC6u,
                _ => 0xFCFCFFu })).ToArray();
            RuleThreshold low = new(ThresholdKind.Min), high = new(ThresholdKind.Max), middle = new(ThresholdKind.Percentile, "50");
            v.AddRule(new ConditionalFormat(RuleKind.ColorScale, default) { ColorScale = new ColorScaleRule(colors.Length == 3 ? new[] { low, middle, high } : new[] { low, high }, colors) });
        }, () => new RibbonState(can()));
        r.Add<string>("sheet.cf.icons", k =>
        {
            var n = k[0] - '0';
            v.AddRule(new ConditionalFormat(RuleKind.IconSet, default) { IconSet = new IconSetRule(k, Enumerable.Range(0,
                n).Select(i => new RuleThreshold(ThresholdKind.Percent, ((int)Math.Round(100.0 * i / n)).ToString(CultureInfo.InvariantCulture))).ToArray()) });
        }, () => new RibbonState(can()));
        r.Add("sheet.cf.clear.selection", () => v.ClearRules(onlySelection: true), can).Add("sheet.cf.clear.sheet", () => v.ClearRules(onlySelection: false), can);
    }

    private static PageSetup Fit(PageSetup p, string? width, string? height)
    {
        int N(string? k, int now) => k is null ? now : int.TryParse(k, NumberStyles.None, CultureInfo.InvariantCulture, out var n) ? n : 0;
        int w = N(width, p.FitToPage ? p.FitWidth : 0), h = N(height, p.FitToPage ? p.FitHeight : 0);
        return w == 0 && h == 0 ? p with { FitToPage = false } : p with { FitToPage = true, FitWidth = w, FitHeight = h };
    }

    private static int Turned(string k) => k switch { "up45" => 45, "down45" => -45, "stacked" => CellAlignment.Stacked, "up90" => 90, "down90" => -90, _ => 0 };

    /// <summary>The steps of the "larger / smaller font" buttons.</summary>
    internal static double NextSize(double size, int by)
    {
        double[] steps = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
        if (by > 0) return steps.FirstOrDefault(s => s > size, Math.Min(409, Math.Floor(size / 10 + 1) * 10));
        return size > 80 ? Math.Ceiling(size / 10 - 1) * 10 : steps.LastOrDefault(s => s < size, Math.Max(1, size - 1));
    }

    internal static string CodeOf(string name, SheetCulture c) => name switch
    {
        "number" => "0.00", "currency" => c.CurrencyBehind ? $"#,##0.00\\ \"{c.Currency}\"" : $"\"{c.Currency}\"#,##0.00", "accounting" => NumberFormats.BuiltIn(44, c), "date" => "m/d/yyyy",
            "longdate" => "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy",
        "time" => "[$-F400]h:mm:ss\\ AM/PM", "percent" => "0.00%", "fraction" => "# ?/?", "scientific" => "0.00E+00", "text" => "@", _ => "General",
    };

    private static string? NameOf(WorkbookView v)
    {
        if (v.Info is not { } i) return null;
        var f = i.Sheet.Workbook.Styles.FormatOf(i.Sheet.StyleId(i.Active.Row, i.Active.Column));
        return f.Category switch
        {
            FormatCategory.General => "general", FormatCategory.Number => "number", FormatCategory.Currency => "currency", FormatCategory.Accounting => "accounting",
                FormatCategory.Date => f.Code.Contains("F800", StringComparison.Ordinal) ? "longdate" : "date",
            FormatCategory.Time => "time", FormatCategory.Percent => "percent", FormatCategory.Fraction => "fraction", FormatCategory.Scientific => "scientific", _ => "text",
        };
    }

    /// <summary>All table styles drawn in the colors of the workbook's theme.</summary>
    private static IReadOnlyList<RibbonChoice> TableStyles(WorkbookView v)
    {
        if (v.Book is not { } b) return [];
        Rgba? C(SheetColor c) => b.Palette.Resolve(c);
        RibbonChoice One(TableStyle s)
        {
            DiffStyle? P(TableElement e) => s[e]?.Style;
            var whole = P(TableElement.Whole);
            var head = P(TableElement.Header);
            var line = whole?.Border is { } w ? w.Horizontal.IsSet ? w.Horizontal : w.Top.IsSet ? w.Top : w.Bottom : default;
            var look = new TableLook(head is null ? null : C(head.FillColor), P(TableElement.RowStripe1) is { } band ? C(band.FillColor) : null, whole is null ? null : C(whole.FillColor),
                line.IsSet ? C(line.Color) ?? Rgba.Black : null, (whole is null ? null : C(whole.FontColor)) ?? Rgba.Black)
            {
                HeaderInk = head is null ? null : C(head.FontColor), Grid = whole?.Border?.Vertical.IsSet == true,
            };
            return new RibbonChoice(s.Name, s.Name, look) { Heading = s.Name.StartsWith("TableStyleLight", StringComparison.Ordinal) ? v.Labels["styles.light"]
                : s.Name.StartsWith("TableStyleMedium", StringComparison.Ordinal) ? v.Labels["styles.medium"] : s.Name.StartsWith("TableStyleDark", StringComparison.Ordinal)
                ? v.Labels["styles.dark"] : v.Labels["styles.own"] };
        }
        return [.. ((IEnumerable<TableStyle>)b.Styles.TableStyles).Where(static s => s.ForTables).Select(One), .. BuiltInTableStyles.Names.Select(BuiltInTableStyles.Get).OfType<TableStyle>().Select(One)];
    }

    private static IReadOnlyList<RibbonChoice> CellStyles(WorkbookView v)
    {
        if (v.Book is not { } b) return [];
        return [.. ((IEnumerable<NamedStyle>)b.Styles.Named).Where(n => !n.Hidden).Select(n =>
        {
            var s = n.Style;
            var fill = s.Fill is { Pattern: FillPattern.Solid, Gradient: null } f ? b.Palette.Resolve(f.Foreground) : null;
            var line = s.Border.Bottom.IsSet ? b.Palette.Resolve(s.Border.Bottom.Color) ?? Rgba.Black : (Rgba?)null;
            return new RibbonChoice(n.Name, n.Name, new TextLook(s.Font.Name, Math.Min(14, s.Font.Size), s.Font.Bold, s.Font.Italic, s.Font.Underline != UnderlineKind.None,
                b.Palette.Resolve(s.Font.Color), fill, s.Border.Top.IsSet ? line : null) { Center = true });
        })];
    }
}
