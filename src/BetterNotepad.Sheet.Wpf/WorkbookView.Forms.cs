using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Office.Charts;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Wpf.Controls;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>The small forms behind "…" commands: sizes, links, notes, names, sorting, tables, sheets. Each is a few fields as data.</summary>
public sealed partial class WorkbookView
{
    private MenuHost? _forms;

    /// <summary>The form opened last (tests fill it in without a window).</summary>
    internal FormSpec? LastForm { get; set; }

    private MenuHost Forms => _forms ??= new MenuHost(_surface, new RibbonCommands(), new RibbonLabels
    {
        Text = _options.RibbonText ?? (k => RibbonTexts.All.TryGetValue(k, out var t) ? _l.Culture.TwoLetterISOLanguageName == "pl" ? t.Pl : t.En : null), Culture = _l.Culture,
    }, _options.Memory);

    /// <summary>
    /// Opens the form or dialog of a command ("formatCells", "link", "sortDialog", "cf.greater"…). What only the app can do goes out through
    /// <see cref="DialogRequested"/>: "picture", "replacePicture" and "editObject".
    /// </summary>
    public void RequestDialog(string name)
    {
        if (_book is null || _state is null) return;
        if (name == "insertFunction")
        {
            OpenFunctionForm();
            return;
        }
        FlushText();
        if (IsEditing && !CommitEdit()) return;
        if (name is "chartData" or "chartData.axes" or "chartData.colors" or "editChart" or "replacePicture" or "altText" && _surface.SelectedObject is { } d && Refuses(d) || name == "picture" && Refuses()) return;
        Action? open = name switch
        {
            "find" => () => OpenFind(replace: false), "goTo" => OpenGoTo, "statistics" => () => _ = OpenStatisticsAsync(), _ => null,
        };
        if (open is not null)
        {
            open();
            return;
        }
        open = name switch
        {
            "replace" => () => OpenFind(replace: true), "rowHeight" => OpenRowHeight, "columnWidth" => OpenColumnWidth, "comment" => () => _ = OpenNoteAsync(), "link" => OpenLinkForm,
                "names" => () => OpenNames(null), "createNames" => OpenCreateNames,
            "sortDialog" => OpenSort, "duplicates" => OpenDuplicates, "textcolumns" => OpenTextToColumns, "subtotal" => OpenSubtotal, "goalSeek" => OpenGoalSeek, "protect" => OpenProtection, "protectBook" => OpenWorkbookProtection, "makeTable" => OpenMakeTable,
                "resizeTable" => OpenResizeTable, "unhideSheet" => OpenUnhideSheet, "moveSheet" => OpenMoveSheet,
            "altText" => OpenAltText, "style.new" => OpenNewStyle, "chartData" or "editChart" => () => OpenChartData(0), "chartData.axes" => () => OpenChartData(1),
            "chartData.colors" => () => OpenChartData(2),
            "paste.dialog" => OpenPaste, "formatCells" or "format.cells" or "format.number" => () => OpenFormat(0),
                "format.align" => () => OpenFormat(1), "format.font" => () => OpenFormat(2),
            "format.border" => () => OpenFormat(3), "pageSetup" => () => OpenPage(0), "pageSetup.margins" => () => OpenPage(1), "pageSetup.header" => () => OpenPage(2),
                "pageSetup.sheet" => () => OpenPage(3), "validation" => OpenValidation,
            "cf.manage" => OpenRules, "pivot.create" => () => OpenPivotCreate(), "pivot.suggest" => OpenPivotSuggestions, "pivot.chart" => InsertPivotChart, "pivot.options" => () => OpenPivotOptions(), "pivot.source" => OpenPivotSource,
                "pivot.move" => OpenPivotMove, "pivot.pages" => OpenPivotPages, "pivot.calc.field" => () => OpenPivotCalculatedField(), "pivot.calc.item" => () => OpenPivotCalculatedItem(), "pivot.slicer" => () => OpenSlicers(timeline: false),
                "pivot.timeline" => () => OpenSlicers(timeline: true), "pivot.connections" => OpenPivotConnections, "slicer.connections" => OpenSlicerConnections, "slicer.settings" => OpenSlicerSettings,
                "pivot.field" => () =>
                {
                    if (ActivePivotValue is >= 0 and var value) OpenPivotValue(value);
                    else OpenPivotField(ActivePivotField);
                }, _ when name.StartsWith("cf.", StringComparison.Ordinal) => () => OpenRule(name[3..]), _ => null,
        };
        if (open is null) DialogRequested?.Invoke(name);
        else if (_readOnly) Say("error.readOnly");
        else if (name is "unhideSheet" or "moveSheet" && RefusesStructure()) return;
        else open();
    }

    private void OpenForm(FormSpec form)
    {
        LastForm = form;
        // without a window (tests) there is nothing to open it in
        if (PresentationSource.FromVisual(this) is null) return;
        Forms.Theme = _book!.Theme;
        var p = _surface.PixelsPerDip;
        var at = _surface.CellRect(new CellRange(Selection!.Active));
        if (Mirrored) at.X = _surface.Layout.Width - at.Right;
        at = new Rect(at.X / p, at.Y / p, at.Width / p, at.Height / p);
        // a cell out of sight cannot carry a form, and a wide one not at its far end
        if (at.Top < 0 || at.Bottom > _surface.ActualHeight || at.Left < 0 || at.Left > _surface.ActualWidth - 60) at = new Rect(Math.Max(20, _surface.ActualWidth / 2 - 200), 24, 0, 0);
        Forms.OpenForm(form, _surface, at);
    }

    /// <summary>A form whose fields are one step for undo.</summary>
    private void Form(string title, Action<IReadOnlyDictionary<string, object>> done, params FormField[] fields) =>
        OpenForm(new FormSpec(_l[title], fields, _l["ok"], v => TryAll(title, () => done(v))));

    private bool TryAll(string action, Action edits) => Try(() =>
    {
        using (Editor.Group("Edit." + action)) edits();
    }, cells: false);

    private FormCustom Pick(string key, string label, ComboBox box) => new(key, label, box, () => box.SelectedIndex);

    private FormCustom Pick(string key, string label, IEnumerable<string> texts, int selected, double width = 220) => Pick(key, _l[label], FormFields.Combo(texts, selected, width));

    private static FormCustom Note(TextBlock text)
    {
        text.SetResourceReference(TextBlock.ForegroundProperty, "Brush.PanelTextDim");
        return new FormCustom("", "", text, static () => "") { Wide = true };
    }

    /// <summary>The block commands on data are for: the selection, or the table or block around one cell.</summary>
    private CellRange DataRange()
    {
        var a = Selection!.Active;
        var r = Selection.IsSingleCell ? WorkbookEditor.CurrentRegion(Sheet!, a.Row, a.Column) : Selection.Current;
        return Sheet!.TableAt(a.Row, a.Column) is { HasTotals: true } t && t.Range == r ? r with { Bottom = r.Bottom - 1 } : UsedArea is { } u
            ? new CellRange(r.Top, r.Left, Math.Max(r.Top, Math.Min(r.Bottom, u.Bottom)), Math.Max(r.Left, Math.Min(r.Right, u.Right))) : r;
    }

    /// <summary>"B — City": a column by its letter and what stands in its first row.</summary>
    private string ColumnTitle(CellRange data, int column) => Sheet!.Text(data.Top, column).Text is { Length: > 0 } text
        ? $"{CellRef.ColumnName(column)} — {(text.Length > 40 ? text[..40] + "…" : text)}" : CellRef.ColumnName(column);

    private IEnumerable<string> ColumnTitles(CellRange data) => Enumerable.Range(data.Left, data.Columns).Select(c => ColumnTitle(data, c));

    /// <summary>A range typed into a form, on the sheet in view or another one.</summary>
    private (Worksheet Sheet, CellRange Range)? Typed(object text) => RangeOf(((string)text).Trim().TrimStart('='));

    // ───────────── sizes, going, links, notes ─────────────

    private void OpenRowHeight() => OpenForm(new FormSpec(_l["rowHeight"], [new FormNumber("size", _l["rowHeight.label"], Sheet!.RowPixels(Selection!.Active.Row) * 0.75, RibbonUnit.Points, 0,
        409)], _l["ok"], v => SetRowHeight((double)v["size"])));

    private void OpenColumnWidth() => OpenForm(new FormSpec(_l["columnWidth"], [new FormNumber("size", _l["columnWidth.label"],
        Math.Round(ColumnWidths.ToCharacters(Sheet!.ColumnPixels(Selection!.Active.Column), _book!.DigitWidth), 2), RibbonUnit.None, 0, 255)], _l["ok"], v => SetColumnWidth((double)v["size"])));

    private void OpenGoTo()
    {
        var names = ((IEnumerable<DefinedName>)_book!.Names).Where(n => !n.IsBuiltIn && !n.Hidden).Select(static n =>
            n.Name).Concat(_book.Sheets.SelectMany(static s => (IEnumerable<SheetTable>)s.Tables).Select(static t => t.Name)).Order(StringComparer.CurrentCultureIgnoreCase).ToArray();
        var box = Kit.Field();
        (box.Width, box.Height, box.FontSize) = (260, 32, 13);
        List<FormField> fields = [new FormCustom("place", _l["goto.hint"], box, () => box.Text)];
        if (names.Length > 0)
        {
            var list = FormFields.List(names, -1, 260, 150);
            list.SelectionChanged += (_, _) => box.Text = list.SelectedItem as string ?? "";
            fields.Add(new FormCustom("list", _l["goto.names"], list, () => list.SelectedIndex));
        }
        OpenForm(new FormSpec(_l["goto"], fields, _l["ok"], v => GoTo((string)v["place"])) { Check = v => Resolve(((string)v["place"]).Trim()).Sheet is null ? _l["error.name"] : null });
    }

    private void OpenLinkForm()
    {
        var sheet = Sheet!;
        var a = Selection!.Active;
        var old = sheet.HyperlinkAt(a.Row, a.Column);
        var single = Selection.IsSingleCell && !sheet.HasFormula(a.Row, a.Column);
        var shown = sheet.Text(a.Row, a.Column).Text;
        List<FormField> fields = [new FormChoice("kind", _l["link.kind"], [_l["link.web"], _l["link.place"]], old is { Target: null } ? 1 : 0),
            new FormText("target", _l["link.target"], old?.Target ?? old?.Location ?? "")];
        if (single) fields.Add(new FormText("text", _l["link.text"], shown));
        fields.Add(new FormText("tip", _l["link.tip"], old?.Tooltip ?? ""));
        OpenForm(new FormSpec(_l[old is null ? "link.new" : "link.edit"], fields, _l["ok"], v => TryAll("Hyperlink", () =>
        {
            var target = ((string)v["target"]).Trim();
            var text = single ? (string)v["text"] : shown;
            var tip = v["tip"] is string { Length: > 0 } t ? t : null;
            if (single && text != shown && text.Length > 0) Editor.SetValue(sheet, a.Row, a.Column, CellValue.Of(text));
            var link = new Hyperlink(old?.Range ?? Selection!.Current) { Tooltip = tip, Display = text.Length > 0 ? text : target };
            Editor.SetHyperlink(sheet, (int)v["kind"] == 1 ? link with { Location = target.TrimStart('#') } : link with { Target = Address(target) });
        }))
        {
            Check = v => ((string)v["target"]).Trim() is not { Length: > 0 } t ? _l["link.empty"] : (int)v["kind"] == 1 && Resolve(t.TrimStart('#')).Sheet is null ? _l["error.name"] : null,
            Other = old is null ? null : (_l["link.remove"], () => Try(() => Editor.RemoveHyperlinks(sheet, old.Range))),
        });
    }

    /// <summary>"www.example.com" → "https://www.example.com", "me@example.com" → "mailto:me@example.com".</summary>
    internal static string Address(string typed) => typed.Contains("://", StringComparison.Ordinal) || typed.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) ? typed
        : typed.StartsWith("www.", StringComparison.OrdinalIgnoreCase) ? "https://" + typed : typed.Contains('@') && !typed.Contains('\\') && !typed.Contains('/') ? "mailto:" + typed : typed;

    private bool _signing;

    private async Task OpenNoteAsync()
    {
        var sheet = Sheet!;
        var a = Selection!.Active;
        if (sheet.ThreadAt(a.Row, a.Column).Count > 0)
        {
            await OpenConversationAsync(sheet, a);
            return;
        }
        if (sheet.NoteAt(a.Row, a.Column) is null && !await SignedAsync(sheet)) return;
        var old = sheet.NoteAt(a.Row, a.Column);
        var box = FormFields.Lines(old?.Text.Text ?? "", 300, 120);
        OpenForm(new FormSpec(_l.Format(old is null ? "note.new" : "note.edit", a), [new FormCustom("text", _l["note.text"], box, () => box.Text) { Wide = true }, new FormNote(_l["note.keys"])],
            _l["ok"],
            v => Try(() => Editor.SetNote(sheet, a, ((string)v["text"]).Trim().ReplaceLineEndings("\n") is { Length: > 0 } t ? t : null, old is null ? _options.Author() : old.Author)))
        {
            Other = old is null ? null : (_l["note.delete"], () => Try(() => Editor.SetNote(sheet, a, null))),
        });
    }

    // ───────────── names ─────────────

    /// <summary>All names of the workbook: choose one to change or delete it, or fill in a new one.</summary>
    private void OpenNames(string? selected)
    {
        var book = _book!;
        var names = ((IEnumerable<DefinedName>)book.Names).Where(static n => !n.IsBuiltIn && !n.Hidden).OrderBy(static n => n.Name, StringComparer.CurrentCultureIgnoreCase).ToArray();
        var list = FormFields.List(names.Select(n => (object)(n.Sheet is { } s ? $"{n.Name}  ({s.Name})" : n.Name)).Prepend(_l["names.new"]), 0, 360, 150);
        TextBox name = Kit.Field(), refers = Kit.Field();
        foreach (var t in new[] { name, refers }) (t.Width, t.Height, t.FontSize) = (250, 32, 13);
        var scope = FormFields.Combo(book.Sheets.Select(static s => s.Name).Prepend(_l["names.workbook"]), 0, 250);
        DefinedName? Old() => list.SelectedIndex > 0 ? names[list.SelectedIndex - 1] : null;
        void Show()
        {
            var n = Old();
            name.Text = n?.Name ?? "";
            refers.Text = "=" + (n is null ? WorkbookEditor.SheetRef(Sheet!, Selection!.Current) : book.FormulaForUser(n.Formula));
            scope.SelectedIndex = n?.Sheet is { } s ? s.Index + 1 : 0;
            scope.IsEnabled = n is null; // as in Excel: the area of a name stays
        }
        list.SelectionChanged += (_, _) => Show();
        list.SelectedIndex = Math.Max(0, Array.FindIndex(names, n => n.Name == selected) + 1);
        Show();
        OpenForm(new FormSpec(_l["names"],
        [
            new FormCustom("list", "", list, () => list.SelectedIndex) { Wide = true }, new FormCustom("name", _l["names.name"], name, () => name.Text),
                new FormCustom("refers", _l["names.refers"], refers, () => refers.Text), Pick("scope", _l["names.scope"], scope),
        ], _l["ok"], v => Try(() => Editor.SetName(new DefinedName(((string)v["name"]).Trim(), FormulaText.ToFile(((string)v["refers"]).Trim().TrimStart('='), Locale, null, IsTable),
            (int)v["scope"] is > 0 and var i ? book.Sheets[i - 1] : null) { Comment = Old()?.Comment }, Old()), cells: false))
        {
            Check = v => !WorkbookEditor.IsValidName(((string)v["name"]).Trim()) ? _l["error.InvalidName"] : FormulaProblem((string)v["refers"]),
            Other = (_l["names.delete"], () =>
            {
                if (Old() is not { } gone) return;
                if (Try(() => Editor.DeleteName(gone), cells: false) && names.Length > 1) OpenNames(null);
            }),
        });
    }

    /// <summary>What is wrong with a typed formula, null = nothing.</summary>
    private string? FormulaProblem(string typed)
    {
        try
        {
            if (typed.Trim().TrimStart('=') is not { Length: > 0 } f) return _l["error.formula.Empty"];
            FormulaText.ToFile(f, Locale, null, IsTable);
            return null;
        }
        catch (FormulaException)
        {
            return _l["error.InvalidFormula"];
        }
    }

    private void OpenCreateNames()
    {
        var sheet = Sheet!;
        var r = DataRange();
        bool Texts(IEnumerable<CellRef> cells) => cells.All(c => sheet.Value(c.Row, c.Column).Kind is ValueKind.Text or ValueKind.Empty)
            && cells.Any(c => sheet.Value(c.Row, c.Column).Kind == ValueKind.Text);
        bool top = r.Rows > 1 && Texts(Enumerable.Range(r.Left, r.Columns).Select(c => new CellRef(r.Top, c))), left = r.Columns > 1
            && Texts(Enumerable.Range(r.Top, Math.Min(r.Rows, 200)).Select(x => new CellRef(x, r.Left)));
        Form("createNames", v =>
        {
            bool t = (bool)v["top"], b = (bool)v["bottom"], l = (bool)v["left"], g = (bool)v["right"];
            var body = new CellRange(r.Top + (t ? 1 : 0), r.Left + (l ? 1 : 0), r.Bottom - (b ? 1 : 0), r.Right - (g ? 1 : 0));
            if (body.Bottom < body.Top || body.Right < body.Left) return;
            for (var c = body.Left; c <= body.Right; c++)
            {
                if (t) Add(r.Top, c, body with { Left = c, Right = c });
                if (b) Add(r.Bottom, c, body with { Left = c, Right = c });
            }
            for (var row = body.Top; row <= body.Bottom; row++)
            {
                if (l) Add(row, r.Left, body with { Top = row, Bottom = row });
                if (g) Add(row, r.Right, body with { Top = row, Bottom = row });
            }
        }, new FormNote(_l.Format("createNames.note", r)), new FormCheck("top", _l["createNames.top"], top), new FormCheck("left", _l["createNames.left"], left),
            new FormCheck("bottom", _l["createNames.bottom"], false), new FormCheck("right", _l["createNames.right"], false));

        void Add(int row, int column, CellRange of)
        {
            var name = NameFrom(sheet.Text(row, column).Text);
            if (name is not null) Editor.SetName(new DefinedName(name, WorkbookEditor.SheetRef(sheet, of)));
        }
    }

    /// <summary>A heading as a name: "Net price (zł)" → "Net_price__zł".</summary>
    internal static string? NameFrom(string heading)
    {
        var name = string.Concat(heading.Trim().Select(static c => char.IsLetterOrDigit(c) || c is '_' or '.' ? c : '_')).TrimEnd('_');
        if (name.Length == 0) return null;
        if (!char.IsLetter(name[0]) && name[0] != '_' || !WorkbookEditor.IsValidName(name)) name = "_" + name;
        return WorkbookEditor.IsValidName(name) ? name : null;
    }

    // ───────────── data ─────────────

    private void OpenSort()
    {
        var data = DataRange();
        var a = Selection!.Active;
        var header = WorkbookEditor.HasHeader(Sheet!, data);
        var levels = new List<(ComboBox Column, ComboBox Order)>();
        List<FormField> fields = [];
        for (var i = 0; i < 4; i++)
        {
            var first = i == 0 ? 0 : 1;
            var columns = FormFields.Combo(i == 0 ? ColumnTitles(data) : ColumnTitles(data).Prepend(_l["sort.none"]), i == 0 ? Math.Clamp(a.Column - data.Left, 0, data.Columns - 1) : 0, 210);
            var order = FormFields.Combo([], 0, 190);
            order.Margin = new Thickness(8, 0, 0, 0);
            System.Windows.Automation.AutomationProperties.SetName(order, _l["sort.order"]);
            Offer();
            columns.SelectionChanged += (_, _) => Offer();
            levels.Add((columns, order));
            var row = new StackPanel { Orientation = Orientation.Horizontal, Children = { columns, order } };
            fields.Add(new FormCustom("level" + i, _l[i == 0 ? "sort.by" : "sort.then"], row, () => (columns.SelectedIndex, order.SelectedIndex)));

            // up and down, the orders that suit what is in the column, and its colors
            void Offer()
            {
                order.Items.Clear();
                foreach (var o in SortOrders(data, columns.SelectedIndex - first)) order.Items.Add(OrderItem(o));
                order.SelectedIndex = 0;
            }
        }
        fields.Add(new FormText("own", _l["sort.own"], ""));
        fields.Add(new FormCheck("header", _l["sort.header"], header));
        fields.Add(new FormCheck("case", _l["sort.case"], false));
        OpenForm(new FormSpec(_l["sort.title"], fields, _l["ok"], v =>
        {
            var keys = new List<SortKey>();
            string[] list = [.. ((string)v["own"]).Split([';', ','], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)];
            for (var i = 0; i < 4; i++)
            {
                var (c, o) = ((int, int))v["level" + i];
                if (i > 0) c--;
                if (c < 0) continue;
                var orders = SortOrders(data, c);
                var chosen = orders[Math.Clamp(o, 0, orders.Count - 1)];
                var key = chosen.Key with { Index = data.Left + c };
                if (chosen.Own) key = key with { Order = list };
                // one column can be there several times for its colors, but only once by its values
                if (keys.All(k => k.Index != key.Index || k.By != SortBy.Values || key.By != SortBy.Values)) keys.Add(key);
            }
            // a list that was written and not chosen anywhere is meant for the first level
            if (list.Length > 0 && keys.Count > 0 && keys[0].By == SortBy.Values && keys.All(static k => k.Order is null)) keys[0] = keys[0] with { Order = list };
            SortCells(data, keys, (bool)v["header"], (bool)v["case"]);
        }));
    }

    private sealed record SortOrder(string Text, SortKey Key, Rgba? Swatch = null, bool Own = false);

    /// <summary>Months and days of the week, those begin on Monday in Polish and on Sunday in English as in Excel.</summary>
    private static readonly string[][] KnownOrders =
    [
        .. new[] { DateNames.Polish, DateNames.English }.SelectMany(static n => new[] { n.Months, n.ShortMonths, From(n.Days, n == DateNames.Polish), From(n.ShortDays, n == DateNames.Polish) }),
    ];

    private static string[] From(string[] days, bool monday) => monday ? [.. days[1..], days[0]] : days;

    /// <summary>The ways one column can be sorted.</summary>
    private List<SortOrder> SortOrders(CellRange data, int column)
    {
        List<SortOrder> list = [new(_l["sort.up"], new SortKey(0)), new(_l["sort.down"], new SortKey(0, true))];
        if (column < 0 || column >= data.Columns) return list;
        var sheet = Sheet!;
        var at = data.Left + column;
        var texts = new HashSet<string>(StringComparer.CurrentCultureIgnoreCase);
        var colors = new List<(SortBy By, SheetColor Color, Rgba Shown)>();
        var last = -1;
        for (int row = data.Top, left = 5000; row <= data.Bottom && left > 0; row++, left--)
        {
            if (texts.Count < 200 && sheet.Value(row, at) is { Kind: ValueKind.Text } v) texts.Add(v.Text.Trim());
            if (!sheet.Store.TryGet(row, at, out var cell) || cell.Style == last) continue;
            last = cell.Style;
            var style = sheet.Style(row, at);
            if (style.Fill.Pattern == FillPattern.Solid) Color(SortBy.CellColor, style.Fill.Foreground);
            if (!style.Font.Color.Equals(CellStyle.Default.Font.Color)) Color(SortBy.FontColor, style.Font.Color);
        }
        foreach (var known in KnownOrders)
            if (known.Count(texts.Contains) is > 1 and var n && n * 2 >= texts.Count) list.Add(new($"{known[0]}, {known[1]}, {known[2]}…", new SortKey(0) { Order = known }));
        foreach (var (by, color, shown) in colors.OrderBy(static c => c.By)) list.Add(new(_l[by == SortBy.CellColor ? "sort.fill" : "sort.ink"], new SortKey(0, false, by, color), shown));
        list.Add(new(_l["sort.ownOrder"], new SortKey(0), Own: true));
        return list;

        void Color(SortBy by, SheetColor c)
        {
            if (colors.Count < 24 && _book!.Palette.Resolve(c) is { } shown && !colors.Exists(x => x.By == by && x.Shown == shown)) colors.Add((by, c, shown));
        }
    }

    private static object OrderItem(SortOrder o)
    {
        if (o.Swatch is not { } c) return o.Text;
        var swatch = new Border { Width = 14, Height = 14, CornerRadius = new CornerRadius(3), BorderThickness = new Thickness(1), Margin = new Thickness(0, 0, 8, 0), VerticalAlignment = VerticalAlignment.Center, Background = Skin.Solid(System.Windows.Media.Color.FromRgb(c.R, c.G, c.B)) };
        swatch.SetResourceReference(Border.BorderBrushProperty, "Brush.BorderStrong");
        return new StackPanel { Orientation = Orientation.Horizontal, Children = { swatch, new TextBlock { Text = o.Text, VerticalAlignment = VerticalAlignment.Center } } };
    }

    private bool IsTable(string name) => _book!.Table(name, out _) is not null;

    private void OpenDuplicates()
    {
        var sheet = Sheet!;
        var data = DataRange();
        var list = FormFields.Checks(ColumnTitles(data).Select(static t => (t, true)), 280, 170);
        OpenForm(new FormSpec(_l["duplicates"], [new FormNote(_l["duplicates.note"]), new FormCustom("columns", "", list, () => FormFields.Checked(list)) { Wide = true },
            new FormCheck("header", _l["sort.header"], WorkbookEditor.HasHeader(sheet, data))], _l["duplicates.remove"], v =>
        {
            var removed = 0;
            if (Try(() => removed = Editor.RemoveDuplicates(sheet, data, [.. ((IReadOnlyList<int>)v["columns"]).Select(c => data.Left + c)],
                (bool)v["header"]))) Message?.Invoke(_l.Count("duplicates.done", removed), false);
        })
        {
            Check = v => ((IReadOnlyList<int>)v["columns"]).Count == 0 ? _l["duplicates.none"] : null,
        });
    }

    private void OpenTextToColumns()
    {
        var sheet = Sheet!;
        var r = DataColumn();
        // what separates the texts most likely
        var first = Enumerable.Range(r.Top, Math.Min(20, r.Rows)).Select(x => sheet.Text(x, r.Left).Text).Where(static t => t.Length > 0).ToArray();
        var likely = new[] { '\t', ';', ',', ' ' }.FirstOrDefault(c => first.Length > 0 && first.All(t => t.Contains(c)));
        OpenForm(new FormSpec(_l["textcolumns"],
        [
            new FormNote(_l["textcolumns.note"]), new FormCheck("tab", _l["textcolumns.tab"], likely == '\t'), new FormCheck("semicolon", _l["textcolumns.semicolon"], likely == ';'),
                new FormCheck("comma", _l["textcolumns.comma"], likely == ','), new FormCheck("space", _l["textcolumns.space"], likely == ' '),
            new FormText("other", _l["textcolumns.other"]), new FormCheck("join", _l["textcolumns.join"], likely == ' '),
        ], _l["ok"], async v =>
        {
            var separators = Separators(v);
            // pieces go into the columns at the right: what is there would be lost
            var most = Enumerable.Range(r.Top, r.Rows).Max(row => sheet.Value(row, r.Left) is { Kind: ValueKind.Text, Text: { } t } ? t.Count(separators.Contains) : 0);
            var there = most > 0 && AnythingIn(sheet, new CellRange(r.Top, r.Left + 1, r.Bottom, Math.Min(CellRef.MaxColumns - 1, r.Left + most)));
            if (there && !await _options.Ask(_l["replaceData"], _l["replaceData.yes"])) return;
            Try(() => Editor.TextToColumns(sheet, r, separators, (bool)v["join"]));
        })
        {
            Check = v => Separators(v).Length == 0 ? _l["textcolumns.none"] : null,
        });

        static string Separators(IReadOnlyDictionary<string, object> v) => string.Concat((bool)v["tab"] ? "\t" : "", (bool)v["semicolon"] ? ";" : "", (bool)v["comma"] ? "," : "", (bool)v["space"]
            ? " " : "", (string)v["other"]);

        CellRange DataColumn()
        {
            var s = Selection!.Current;
            var bottom = UsedArea is { } u ? Math.Clamp(s.Bottom, s.Top, Math.Max(s.Top, u.Bottom)) : s.Bottom;
            return new CellRange(s.Top, s.Left, bottom, s.Left);
        }
    }

    private static bool AnythingIn(Worksheet sheet, CellRange range)
    {
        var any = false;
        sheet.ForEachCell(range, (in SheetCell c) => any |= !c.Value.IsEmpty || c.HasFormula);
        return any;
    }

    private static readonly (string Name, int Number)[] Totals = [("SUM", 9), ("COUNT", 3), ("AVERAGE", 1), ("MAX", 4), ("MIN", 5)];

    private void OpenSubtotal()
    {
        var sheet = Sheet!;
        var data = DataRange();
        if (data.Rows < 2 || sheet.TableAt(data.Top, data.Left) is not null)
        {
            Say(data.Rows < 2 ? "error.NothingToDo" : "error.Table");
            return;
        }
        var numbers = Enumerable.Range(data.Left, data.Columns).Select(c => sheet.Value(data.Bottom, c).Kind == ValueKind.Number).ToArray();
        var list = FormFields.Checks(ColumnTitles(data).Select((t, i) => (t, numbers[i] && Array.LastIndexOf(numbers, true) == i)), 280, 130);
        OpenForm(new FormSpec(_l["subtotal"],
        [
            Pick("by", "subtotal.by", ColumnTitles(data), Math.Clamp(Selection!.Active.Column - data.Left, 0, data.Columns - 1)),
                Pick("function", "subtotal.function", Totals.Select(f => FunctionCatalog.Find(f.Name)!.NameIn(Locale.Polish)), 0),
            new FormCustom("columns", _l["subtotal.columns"], list, () => FormFields.Checked(list)), new FormNote(_l["subtotal.note"]),
        ], _l["ok"], v => TryAll("Subtotal", () => AddSubtotals(sheet, data, data.Left + (int)v["by"], Totals[(int)v["function"]].Number,
            [.. ((IReadOnlyList<int>)v["columns"]).Select(c => data.Left + c)])))
        {
            Check = v => ((IReadOnlyList<int>)v["columns"]).Count == 0 ? _l["duplicates.none"] : null,
        });
    }

    /// <summary>A row with a total under every run of equal values of a column, a grand total at the end, and groups to fold them.</summary>
    internal void AddSubtotals(Worksheet sheet, CellRange data, int by, int function, int[] columns)
    {
        var top = data.Top + 1;
        var runs = new List<(int First, int Last, string Name)>();
        for (int row = top, first = top; row <= data.Bottom; row++)
        {
            var name = sheet.Text(row, by).Text;
            if (row < data.Bottom && sheet.Text(row + 1, by).Text == name) continue;
            runs.Add((first, row, name));
            first = row + 1;
        }
        // from below: rows that are still to be looked at keep their numbers
        Editor.InsertRows(sheet, data.Bottom + 1);
        for (var i = runs.Count - 1; i >= 0; i--) Editor.InsertRows(sheet, runs[i].Last + 1);
        for (var i = 0; i < runs.Count; i++) Total(runs[i].Last + 1 + i, runs[i].First + i, runs[i].Last + i, _l.Format("subtotal.name", runs[i].Name));
        var end = data.Bottom + runs.Count + 1;
        Total(end, top, end - 2, _l["subtotal.all"]);
        Editor.GroupRows(sheet, top, end - 1);
        for (var i = 0; i < runs.Count; i++) Editor.GroupRows(sheet, runs[i].First + i, runs[i].Last + i);

        void Total(int row, int from, int to, string name)
        {
            Editor.SetValue(sheet, row, by, CellValue.Of(name));
            foreach (var c in columns)
                if (c != by) Editor.SetFormula(sheet, row, c, $"SUBTOTAL({function},{new CellRange(from, c, to, c)})");
            Editor.SetFormat(sheet, new[] { new CellRange(row, data.Left, row, data.Right) }, static s => s with { Font = s.Font with { Bold = true } });
        }
    }

    // ───────────── cell styles ─────────────

    /// <summary>A named style from the look of the active cell; the selected cells get it at once.</summary>
    private void OpenNewStyle()
    {
        var a = Selection!.Active;
        var look = Sheet!.Style(a.Row, a.Column);
        var n = 1;
        while (Editor.CheckStyleName(_l.Format("style.name", n)) is not null) n++;
        (string Key, StyleParts Part)[] parts = [("number", StyleParts.Number), ("align", StyleParts.Alignment),
            ("font", StyleParts.Font), ("border", StyleParts.Border), ("fill", StyleParts.Fill), ("protection", StyleParts.Protection)];
        OpenForm(new FormSpec(_l["style.new"],
            [new FormText("name", _l["names.name"], _l.Format("style.name", n)), new FormNote(_l.Format("style.note", a)),
            .. parts.Select(p => new FormCheck(p.Key, _l["format." + p.Key], true))], _l["ok"], v => TryAll("CreateStyle", () =>
        {
            var applies = parts.Where(p => (bool)v[p.Key]).Aggregate(StyleParts.None, static (all, p) => all | p.Part);
            Editor.ApplyNamedStyle(Sheet!, Selected, Editor.CreateStyle(((string)v["name"]).Trim(), look, applies));
        }))
        {
            Check = v => Editor.CheckStyleName(((string)v["name"]).Trim()) is { } wrong ? _l["error." + wrong] : null,
        });
    }

    // ───────────── tables, charts, pasting ─────────────

    private void OpenMakeTable()
    {
        var data = DataRange();
        OpenForm(new FormSpec(_l["makeTable"], [new FormText("range", _l["makeTable.range"], data.ToString()),
            new FormCheck("header", _l["makeTable.header"], WorkbookEditor.HasHeader(Sheet!, data))], _l["ok"],
            v => Try(() => Editor.CreateTable(Sheet!, Typed(v["range"])!.Value.Range, (bool)v["header"]))) { Check = OwnRange });
    }

    private void OpenResizeTable()
    {
        if (Info?.Table is not { } t) return;
        OpenForm(new FormSpec(_l["resizeTable"], [new FormText("range", _l["makeTable.range"], (t.HasTotals ? t.Range with { Bottom = t.Range.Bottom - 1 } : t.Range).ToString()), new FormNote(_l["resizeTable.note"])], _l["ok"],
            v => Try(() => Editor.ResizeTable(Sheet!, t, Typed(v["range"])!.Value.Range)))
        {
            Check = v => OwnRange(v) ?? (Typed(v["range"])!.Value.Range is var r && (r.Top != t.Range.Top || !r.Intersects(t.Range)) ? _l["resizeTable.note"] : null),
        });
    }

    private string? OwnRange(IReadOnlyDictionary<string, object> v) => Typed(v["range"]) is { } r && ReferenceEquals(r.Sheet, Sheet) ? null : _l["error.name"];

    private void OpenAltText()
    {
        if (_surface.SelectedObject is not { } d) return;
        var box = FormFields.Lines(d.Description ?? "", 300, 90);
        OpenForm(new FormSpec(_l["altText"], [new FormNote(_l["altText.note"]), new FormCustom("text", _l["altText"], box, () => box.Text) { Wide = true }], _l["ok"],
            v => Try(() => Editor.SetDescription(Sheet!, d, ((string)v["text"]).Trim() is { Length: > 0 } t ? t : null))));
    }

    /// <summary>Series of the selected chart in rows instead of columns, or back.</summary>
    public void SwitchChartData()
    {
        if (SelectedChart is not { } chart || RangeOf(ChartSource(chart)) is not { } at || chart.AllSeries.FirstOrDefault().Series is not { } first) return;
        var down = first.Values.Formula is { } f && RangeOf(f) is { } values && values.Range.Rows > 1;
        ChangeChart(c => SeriesOf(at.Sheet, at.Range, chart.Groups[0].Kind, down) is { Count: > 0 } series ? c.SetData(series) : c);
    }

    private static IReadOnlyList<ChartSeriesData> SeriesOf(Worksheet sheet, CellRange range, ChartKind kind, bool? byRows) =>
        ChartBuilder.FromTable(sheet.Name, range.Top, range.Left, ValuesOf(sheet, range), kind, (r, c) => FormatCode(sheet, range.Top + r, range.Left + c), byRows);

    /// <summary>The smallest range that holds everything a chart shows ("Sheet1!A1:C7"); empty when it comes from several sheets.</summary>
    private string ChartSource(ChartModel chart)
    {
        (Worksheet Sheet, CellRange Range)? all = null;
        foreach (var (_, s) in chart.AllSeries)
            foreach (var f in new[] { s.NameFormula, s.Categories?.Formula, s.Values.Formula })
            {
                if (f is null) continue;
                if (RangeOf(f) is not { } r || all is { } known && !ReferenceEquals(known.Sheet, r.Sheet)) return "";
                all = (r.Sheet, all is { } a ? a.Range.Union(r.Range) : r.Range);
            }
        return all is { } x ? WorkbookEditor.SheetRef(x.Sheet, x.Range).Replace("$", "", StringComparison.Ordinal) : "";
    }

    private static readonly PasteKind[] PasteKinds =
    [
        PasteKind.All, PasteKind.Values, PasteKind.ValuesAndNumbers, PasteKind.ValuesAndFormats, PasteKind.Formulas, PasteKind.FormulasAndNumbers, PasteKind.Formats, PasteKind.NoBorders, PasteKind.Notes, PasteKind.Validation,
        PasteKind.ColumnWidths, PasteKind.Links,
    ];

    /// <summary>What another program or workbook copied knows fewer ways.</summary>
    private static readonly PasteKind[] PasteKindsOutside = [PasteKind.All, PasteKind.Values, PasteKind.Formulas, PasteKind.Formats, PasteKind.Text];

    private void OpenPaste()
    {
        var own = HoldsOwnCells;
        var kinds = own ? PasteKinds : PasteKindsOutside;
        var list = FormFields.List(kinds.Select(k => (object)_l["paste." + k]), 0, 300, own ? 316 : 140);
        List<FormField> fields = [new FormCustom("kind", _l["paste.title"], list, () => Math.Max(0, list.SelectedIndex)) { Wide = true }];
        if (own)
        {
            fields.Add(Pick("operation", "paste.operation", Enum.GetNames<PasteOperation>().Select(n => _l["paste.operation." + n]), 0, 160));
            fields.Add(new FormCheck("blanks", _l["paste.blanks"], false));
        }
        fields.Add(new FormCheck("turned", _l["paste.Transposed"], false));
        OpenForm(new FormSpec(_l["paste.title"], fields, _l["ok"], v => Paste(kinds[(int)v["kind"]], own ? (PasteOperation)(int)v["operation"] : PasteOperation.None, own && (bool)v["blanks"], (bool)v["turned"])));
    }

    // ───────────── sheets ─────────────

    private void OpenUnhideSheet()
    {
        var hidden = _book!.Sheets.Where(static s => s.Visibility == SheetVisibility.Hidden).ToArray();
        if (hidden.Length == 0) return;
        var list = FormFields.List(hidden.Select(static s => (object)s.Name), 0, 240, 150);
        OpenForm(new FormSpec(_l["unhideSheet"], [new FormCustom("sheet", _l["unhideSheet"], list, () => Math.Max(0, list.SelectedIndex)) { Wide = true }], _l["ok"], v =>
        {
            var s = hidden[(int)v["sheet"]];
            if (Try(() => Editor.SetVisibility(s, SheetVisibility.Visible), cells: false)) ShowSheet(s);
        }));
    }

    private void OpenMoveSheet()
    {
        var sheet = Sheet!;
        var all = _book!.Sheets.Where(static s => s.Visibility == SheetVisibility.Visible).ToArray();
        var list = FormFields.List(all.Select(static s => (object)s.Name).Append(_l["moveSheet.end"]), Math.Min(Array.IndexOf(all, sheet) + 1, all.Length), 260, 170);
        OpenForm(new FormSpec(_l["moveSheet"], [new FormNote(_l["moveSheet.before"]), new FormCustom("before", _l["moveSheet.before"], list, () => Math.Max(0, list.SelectedIndex)) { Wide = true },
            new FormCheck("copy", _l["moveSheet.copy"], false)], _l["ok"], v =>
        {
            var at = (int)v["before"] < all.Length ? all[(int)v["before"]].Index : _book!.Sheets.Count;
            if ((bool)v["copy"])
            {
                Worksheet? made = null;
                if (Try(() => made = Editor.CopySheet(sheet, at), cells: false) && made is not null) ShowSheet(made);
                return;
            }
            if (at > sheet.Index) at--;
            if (at != sheet.Index) Try(() => Editor.MoveSheet(sheet, at), cells: false);
        }));
    }

    // ───────────── functions ─────────────

    private void OpenFunctionForm()
    {
        if (_readOnly)
        {
            Say("error.readOnly");
            return;
        }
        var polish = Locale.Polish;
        FunctionCategory?[] kinds = [null, .. Enum.GetValues<FunctionCategory>().Where(static c => FunctionCatalog.All.Any(f => f.Category == c)).Select(static c => (FunctionCategory?)c)];
        var search = Kit.Field();
        (search.Width, search.Height, search.FontSize) = (270, 32, 13);
        var kind = FormFields.Combo(kinds.Select(k => _l[k is { } c ? "fn." + c : "fn.all"]).Prepend(_l["fn.recent"]), 1, 270);
        var list = FormFields.List([], -1, 380, 210);
        var help = FormFields.Note(width: 380);
        help.MinHeight = 52;
        FunctionInfo[] shown = [];
        void Fill()
        {
            var text = search.Text.Trim();
            IEnumerable<FunctionInfo> all = kind.SelectedIndex == 0 ? Recent.Select(FunctionCatalog.Find).OfType<FunctionInfo>()
                : FunctionCatalog.All.Where(f => kind.SelectedIndex <= 1 || f.Category == kinds[kind.SelectedIndex - 1]).OrderBy(f => f.NameIn(polish), StringComparer.CurrentCultureIgnoreCase);
            // names first, then what the descriptions say
            if (text.Length > 0) all = FunctionCatalog.All.Where(f => Has(f.NameIn(polish)) || Has(f.Name)
                || Has(f.DescriptionIn(polish))).OrderBy(f => f.NameIn(polish).StartsWith(text, StringComparison.CurrentCultureIgnoreCase) ? 0 : Has(f.NameIn(polish)) ? 1
                : 2).ThenBy(f => f.NameIn(polish), StringComparer.CurrentCultureIgnoreCase);
            shown = [.. all];
            list.Items.Clear();
            foreach (var f in shown) list.Items.Add(f.NameIn(polish));
            list.SelectedIndex = shown.Length > 0 ? 0 : -1;

            bool Has(string s) => s.Contains(text, StringComparison.CurrentCultureIgnoreCase);
        }
        list.SelectionChanged += (_, _) =>
        {
            if (list.SelectedIndex < 0 || list.SelectedIndex >= shown.Length) return;
            var f = shown[list.SelectedIndex];
            help.Text = $"{f.NameIn(polish)}({string.Join(polish ? "; " : ", ", f.ParametersIn(polish))})\n{f.DescriptionIn(polish)}";
        };
        search.TextChanged += (_, _) => Fill();
        kind.SelectionChanged += (_, _) => Fill();
        search.PreviewKeyDown += (_, e) =>
        {
            if (e.Key is not (Key.Down or Key.Up) || shown.Length == 0) return;
            list.SelectedIndex = Math.Clamp(list.SelectedIndex + (e.Key == Key.Down ? 1 : -1), 0, shown.Length - 1);
            list.ScrollIntoView(list.SelectedItem);
            e.Handled = true;
        };
        Fill();
        OpenForm(new FormSpec(_l["function"],
        [
            new FormCustom("search", _l["fn.search"], search, () => search.Text), Pick("kind", _l["fn.kind"], kind),
                new FormCustom("function", "", list, () => list.SelectedIndex >= 0 ? shown[list.SelectedIndex].Name : "") { Wide = true }, Note(help),
        ], _l["fn.insert"], v =>
        {
            if (v["function"] is string { Length: > 0 } name) InsertFunction(name);
        }));
    }
}
