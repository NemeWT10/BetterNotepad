using System.Globalization;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet.Formats;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Wpf.Controls;
using BetterNotepad.Sheet.Wpf.Pivoting;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>
/// The forms of pivot tables. What cannot be done is said inside the form, which stays open with everything that was typed: the edit
/// runs as the form's last check.
/// </summary>
public sealed partial class WorkbookView
{
    /// <summary>A form whose edit may be refused.</summary>
    private void AskPivot(string title, IReadOnlyList<FormField> fields, PivotTable? table, Action<IReadOnlyDictionary<string, object>> edit, IReadOnlyList<FormPage>? pages = null, int page = 0, string? ok = null,
        Func<IReadOnlyDictionary<string, object>, string?>? check = null, (string, Action)? other = null, Action? after = null) =>
        OpenForm(new FormSpec(title, fields, ok ?? _l["ok"], _ => after?.Invoke()) { Pages = pages ?? [], Page = page, Other = other, Check = v => check?.Invoke(v) ?? EditPivot(table, () => edit(v), silent: true) });

    /// <summary>Several edits as one step; when one of them is refused, those before it are taken back too.</summary>
    private void Together(string action, Action edits)
    {
        var before = Editor.SavePoint;
        try
        {
            using (Editor.Group(action)) edits();
        }
        catch (SheetEditException)
        {
            if (!Equals(before, Editor.SavePoint) && Editor.CanUndo) Editor.Undo();
            throw;
        }
    }

    private FormPage PivotPage(string id, params FormField[] fields) => new(_l["pivot." + id], fields);

    private FormCheck PivotCheck(string key, bool on) => new(key, _l["pivot.set." + key], on);

    /// <summary>A check box and the text it switches on: the field is gray while it means nothing.</summary>
    private FormField[] PivotPair(string check, bool on, string key, string? text)
    {
        var box = Fields.Framed(220);
        (box.Text, box.IsEnabled) = (text ?? "", on);
        var state = on;
        var line = new CheckLine(_l["pivot.set." + check], on, v => box.IsEnabled = state = v) { HorizontalAlignment = HorizontalAlignment.Left };
        return [new FormCustom(check, _l["pivot.set." + check], line, () => state) { Wide = true }, new FormCustom(key, _l["pivot.set." + key], box, () => box.Text)];
    }

    private static string Own(string? text) => text ?? "";

    private static string? Given(object v) => v is string { Length: > 0 } s && s.Trim().Length > 0 ? s.Trim() : null;

    // ───────────── making one ─────────────

    /// <summary>A text field for a range, with a button that lets it be selected on the sheet.</summary>
    private FormCustom RangeField(string key, string label, TextBox box, Action<Action> again)
    {
        box.Width = 232;
        AutomationProperties.SetName(box, label);
        var pick = Kit.Flat(new IconView("select", 16), _l["pivot.pick"], () =>
        {
            Forms.Popups.CloseAll();
            PickRange(label, box.Text, chosen => again(() =>
            {
                if (chosen is not null) box.Text = chosen;
            }));
        }, 32, 32);
        (pick.Focusable, pick.FocusVisualStyle, pick.Margin) = (true, FieldPane.Ring, new Thickness(4, 0, 0, 0));
        return new FormCustom(key, label, new StackPanel { Orientation = Orientation.Horizontal, Children = { box, pick } }, () => box.Text);
    }

    /// <summary>"Create PivotTable": the data, and where the report goes.</summary>
    internal void OpenPivotCreate(bool chart = false)
    {
        if (_state is null || _state.Content.IsChart) return;
        var sheet = Sheet!;
        var source = Fields.Framed(230);
        var place = Fields.Framed(230);
        source.Text = SourceText(Editor.PivotSourceFor(sheet, Selection!.Current), sheet);
        Show(0);

        void Show(int where)
        {
            // the boxes move from one form to the next
            foreach (var b in new[] { source, place }) (b.Parent as Panel)?.Children.Remove(b);
            var choice = where;
            place.IsEnabled = where == 1;
            var which = new Segments([_l["pivot.create.new"], _l["pivot.create.here"]], where, v =>
            {
                choice = v;
                place.IsEnabled = v == 1;
            });
            AskPivot(_l[chart ? "pivot.create.chart" : "pivot.create"],
            [
                RangeField("source", _l["pivot.create.source"], source, back => Again(back, choice)), new FormCustom("where", _l["pivot.create.where"], which, () => choice),
                RangeField("place", _l["pivot.create.place"], place, back => Again(back, 1)),
            ], null, v => Make((string)v["source"], (int)v["where"] == 1 ? (string)v["place"] : null), check: v =>
            {
                if (Editor.ParsePivotSource((string)v["source"], sheet) is null) return _l["pivot.create.badSource"];
                return (int)v["where"] == 1 && Typed(v["place"]) is null ? _l["pivot.create.badPlace"] : null;
            });
        }

        void Again(Action back, int where)
        {
            back();
            Show(where);
        }

        void Make(string from, string? to)
        {
            var data = Editor.ParsePivotSource(from, sheet)!;
            Editor.CheckPivotSource(data);
            MakePivot(data, sheet, to is null ? null : Typed(to), null, chart);
        }
    }

    /// <summary>A new report shown with its first cell selected and the list of fields beside it.</summary>
    private void MakePivot(PivotSource data, Worksheet before, (Worksheet Sheet, CellRange Range)? at, Func<PivotTable, PivotTable>? arrange, bool chart)
    {
        PivotTable made = null!;
        Together(chart ? "Edit.PivotChart" : "Edit.PivotNew", () =>
        {
            made = at is { } place ? Editor.CreatePivot(data, place.Sheet, place.Range.TopLeft, arrange) : Editor.CreatePivotOnNewSheet(data, before, arrange);
            if (chart && _book!.Pivot(made.Key) is { } on) Editor.AddPivotChart(made, on.Sheet, ChartPlace(on));
        });
        PivotMemory.ShowsPane = true;
        if (_book!.Pivot(made.Key) is not { } now) return;
        ShowSheet(now.Sheet);
        Selection!.Select(now.Range.TopLeft);
        Reveal(now.Range.TopLeft);
    }

    /// <summary>A source as the user writes it: the name of a table, or sheet and range.</summary>
    internal string SourceText(PivotSource s, Worksheet from) => s switch
    {
        PivotNamedSource n => n.Name, PivotRangeSource r => _book!.Sheet(r.Sheet) is { } sheet ? WorkbookEditor.SheetRef(sheet, r.Range) : r.Sheet + "!" + r.Range, PivotOutsideSource o => o.Text, _ => "",
    };

    /// <summary>"Recommended PivotTables": first layouts for the data around the active cell.</summary>
    internal void OpenPivotSuggestions()
    {
        if (_state is null || _state.Content.IsChart) return;
        var sheet = Sheet!;
        IReadOnlyList<PivotSuggestion> ideas = [];
        PivotSource? source = null;
        if (EditPivot(null, () =>
        {
            source = Editor.PivotSourceFor(sheet, Selection!.Current);
            Editor.CheckPivotSource(source);
            ideas = Editor.SuggestPivots(source);
        }) is not null || source is null) return;
        if (ideas.Count == 0)
        {
            Say("pivot.suggest.none");
            return;
        }
        var list = FormFields.List(ideas.Select(static i => (object)i.Title), 0, 250, 300);
        list.Width = 250;
        var both = new StackPanel { Orientation = Orientation.Horizontal, Children = { list } };
        PivotPreview? preview = null;
        if (SourceOf(source) is { } data)
        {
            // the picture is made when the form is there, and the workbook behind it goes with the form
            var frame = new Border { Width = 330, Height = 300, Margin = new Thickness(10, 0, 0, 0), CornerRadius = new CornerRadius(8), BorderThickness = new Thickness(1) };
            frame.SetResourceReference(Border.BorderBrushProperty, "Brush.BorderStrong");
            both.Children.Add(frame);
            void Draw()
            {
                if (preview is null) frame.Child = preview = new PivotPreview(data.Sheet, data.Range) { Margin = new Thickness(1) };
                if (list.SelectedIndex >= 0) preview.Show(ideas[list.SelectedIndex]);
            }
            frame.Loaded += (_, _) => Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, Draw);
            list.SelectionChanged += (_, _) =>
            {
                if (preview is not null) Draw();
            };
            frame.Unloaded += (_, _) =>
            {
                preview?.Dispose();
                frame.Child = preview = null;
            };
        }
        AskPivot(_l["pivot.suggest"], [new FormNote(_l.Format("pivot.suggest.note", SourceText(source, sheet))), new FormCustom("idea", _l["pivot.suggest"], both, () => list.SelectedIndex) { Wide = true }], null,
            v => MakePivot(source, sheet, null, ideas[Math.Max(0, (int)v["idea"])].Arrange, chart: false), other: (_l["pivot.suggest.blank"], () => OpenPivotCreate()));
    }

    // ───────────── fields ─────────────

    private static readonly (PivotSubtotals Flag, PivotFunction Function)[] SubtotalKinds = [.. Enum.GetValues<PivotFunction>().Select(static f => ((PivotSubtotals)(2 << (int)f), f))];

    /// <summary>"Field settings": name, subtotals, layout.</summary>
    internal void OpenPivotField(int field)
    {
        if (PanePivot is not { } t || field < 0 || field >= t.Fields.Count) return;
        var f = t.Fields[field];
        var kind = f.Subtotals switch { PivotSubtotals.None => 1, PivotSubtotals.Automatic => 0, _ => 2 };
        var functions = FormFields.Checks(SubtotalKinds.Select(k => (_l["pivot.fn." + k.Function], (f.Subtotals & k.Flag) != 0)), 230, 150);
        var which = FormFields.Combo([_l["pivot.field.automatic"], _l["pivot.field.none"], _l["pivot.field.custom"]], kind, 230);
        functions.IsEnabled = kind == 2;
        which.SelectionChanged += (_, _) => functions.IsEnabled = which.SelectedIndex == 2;
        var axis = t.AxisOf(field) != PivotAxis.Page;
        AskPivot(_l["pivot.fieldSettings"].TrimEnd('…'), [new FormNote(_l.Format("pivot.field.source", t.Cache.Fields[field].Name)), new FormText("name", _l["pivot.field.name"], t.NameOf(field))], t, v =>
        {
            var name = Given(v["name"]) ?? t.Cache.Fields[field].Name;
            var sum = (int)v["subtotals"] switch { 0 => PivotSubtotals.Automatic, 1 => PivotSubtotals.None, _ => ((IReadOnlyList<int>)v["functions"]).Aggregate(PivotSubtotals.None, (a, i) => a | SubtotalKinds[i].Flag) };
            var form = (PivotForm)(int)v["form"];
            Editor.SetPivot(t.With(field, x => x with
            {
                Caption = name == t.Cache.Fields[field].Name ? null : name, Subtotals = sum, ShowNewItems = (bool)v["newItems"], Compact = form == PivotForm.Compact, Outline = form != PivotForm.Tabular,
                SubtotalOnTop = (bool)v["onTop"], RepeatLabels = (bool)v["repeat"], BlankLine = (bool)v["blank"], ShowEmptyItems = (bool)v["empty"], PageBreak = (bool)v["pageBreak"],
            }), "Edit.PivotField");
        },
        [
            PivotPage("field.page1", Pick("subtotals", _l["pivot.subtotals"], which), new FormCustom("functions", _l["pivot.field.functions"], functions, () => FormFields.Checked(functions)), PivotCheck("newItems", f.ShowNewItems)),
            PivotPage("field.page2", Pick("form", _l["pivot.field.form"], FormFields.Combo([_l["pivot.form.Compact"], _l["pivot.form.Outline"], _l["pivot.form.Tabular"]], (int)f.Form, 230)), PivotCheck("onTop", f.SubtotalOnTop),
                PivotCheck("repeat", f.RepeatLabels), PivotCheck("blank", f.BlankLine), PivotCheck("empty", f.ShowEmptyItems), PivotCheck("pageBreak", f.PageBreak)),
        ], axis ? 0 : 1);
    }

    /// <summary>"Value field settings": what is computed, what is shown of it, and how the number is written.</summary>
    /// <param name="page">0 = function, 1 = show as, 2 = number format.</param>
    internal void OpenPivotValue(int index, int page = 0, PivotShowAs? showAs = null)
    {
        if (PanePivot is not { } t || index < 0 || index >= t.ValueFields.Count) return;
        var value = t.ValueFields[index];
        var kinds = Enum.GetValues<PivotFunction>();
        var functions = FormFields.List(kinds.Select(f => (object)_l["pivot.fn." + f]), (int)value.Function, 260, 214);
        var name = Fields.Framed(230);
        (name.Width, name.Text) = (260, value.Name);
        // a name nobody typed follows the function while it is chosen
        var follows = t.Summarize(index, value.Function == PivotFunction.Sum ? PivotFunction.Count : PivotFunction.Sum).ValueFields[index].Name != value.Name;
        functions.SelectionChanged += (_, _) =>
        {
            if (follows && functions.SelectedIndex >= 0) name.Text = t.Summarize(index, kinds[functions.SelectedIndex]).ValueFields[index].Name;
        };
        name.PreviewTextInput += (_, _) => follows = false;

        var ways = Enum.GetValues<PivotShowAs>();
        var show = FormFields.Combo(ways.Select(w => _l["pivot.as." + w].TrimEnd('…')), (int)(showAs ?? value.ShowAs), 260);
        // the fields of the axes come first: only with them the comparisons say something
        int[] fields = [.. Enumerable.Range(0, t.Fields.Count).Where(f => t.Fields[f].Axis is PivotAxis.Row or PivotAxis.Column), .. Enumerable.Range(0, t.Fields.Count).Where(f => t.Fields[f].Axis is not (PivotAxis.Row or PivotAxis.Column) && !t.Cache.Fields[f].IsCalculated)];
        var field = FormFields.Combo(fields.Select(f => t.NameOf(f)), Math.Max(0, Array.IndexOf(fields, value.BaseField >= 0 ? value.BaseField : ActivePivotField)), 260);
        var item = FormFields.Combo([], -1, 260);
        List<int> items = [];
        void Items()
        {
            item.Items.Clear();
            items = [PivotValueField.Previous, PivotValueField.Next];
            item.Items.Add(_l["pivot.base.previous"]);
            item.Items.Add(_l["pivot.base.next"]);
            if (field.SelectedIndex >= 0)
                foreach (var i in t.ItemsOf(fields[field.SelectedIndex]).Take(5000))
                {
                    items.Add(i.Item);
                    item.Items.Add(i.Text);
                }
            item.SelectedIndex = Math.Max(0, items.IndexOf(value.BaseItem));
        }
        void Needs()
        {
            var w = ways[Math.Max(0, show.SelectedIndex)];
            field.IsEnabled = NeedsField(w);
            item.IsEnabled = NeedsItem(w);
        }
        field.SelectionChanged += (_, _) => Items();
        show.SelectionChanged += (_, _) => Needs();
        Items();
        Needs();
        var number = new NumberPicker(_l, _book!.Culture, value.NumberFormat ?? "General", SampleOf(t, index), _book.Date1904);

        AskPivot(_l["pivot.valueSettings"].TrimEnd('…'), [new FormNote(_l.Format("pivot.field.source", t.Cache.Fields[value.Field].Name)), new FormCustom("name", _l["pivot.field.name"], name, () => name.Text)], t, v =>
        {
            var function = kinds[Math.Max(0, (int)v["function"])];
            var way = ways[Math.Max(0, (int)v["showAs"])];
            var next = t.SummarizeWithFormat(index, function);
            var (on, of) = (NeedsField(way) && fields.Length > 0 ? fields[Math.Max(0, (int)v["baseField"])] : -1, NeedsItem(way) ? items[Math.Max(0, (int)v["baseItem"])] : -1);
            if (way != value.ShowAs || way != PivotShowAs.Normal && (on, of) != (value.BaseField, value.BaseItem)) next = next.ShowWithFormat(index, way, on, of);
            Editor.SetPivot(next.WithValue(index, x => x with { Name = Given(v["name"]) ?? x.Name, NumberFormat = v["format"] is string { Length: > 0 } code ? code == "General" ? null : code : x.NumberFormat }), "Edit.PivotValue");
        },
        [
            PivotPage("value.page1", new FormCustom("function", _l["pivot.value.by"], functions, () => functions.SelectedIndex)),
            PivotPage("value.page2", Pick("showAs", _l["pivot.value.as"], show), Pick("baseField", _l["pivot.value.field"], field), Pick("baseItem", _l["pivot.value.item"], item)),
            PivotPage("value.page3", new FormCustom("format", "", number, () => number.Code ?? "") { Wide = true }),
        ], page);
    }

    internal static bool NeedsField(PivotShowAs w) => w is PivotShowAs.PercentOf or PivotShowAs.PercentOfParent or PivotShowAs.Difference or PivotShowAs.PercentDifference or PivotShowAs.RunningTotal or PivotShowAs.PercentRunningTotal or PivotShowAs.RankAscending or PivotShowAs.RankDescending;

    internal static bool NeedsItem(PivotShowAs w) => w is PivotShowAs.PercentOf or PivotShowAs.Difference or PivotShowAs.PercentDifference;

    /// <summary>A value of the report to show a number format with.</summary>
    private CellValue SampleOf(PivotTable t, int index)
    {
        if (ActivePivotCell is { Kind: PivotCellKind.Value } c && c.Value == index && Sheet!.Value(Selection!.Active.Row, Selection.Active.Column) is { Kind: ValueKind.Number } here) return here;
        if (_book!.Pivot(t.Key) is { } place && _book.PivotReport(t.Key) is { } r)
            for (var row = r.Body.Top; row <= Math.Min(r.Body.Bottom, r.Body.Top + 20); row++)
                for (var column = r.Body.Left; column <= Math.Min(r.Body.Right, r.Body.Left + 20); column++)
                    if (place.Sheet.PivotCellAt(row, column) is { Kind: PivotCellKind.Value } at && at.Value == index && place.Sheet.Value(row, column) is { Kind: ValueKind.Number } v) return v;
        return CellValue.Of(1234.5);
    }

    /// <summary>"Sort": by hand, by the names, by a value field.</summary>
    internal void OpenPivotSort(int field)
    {
        if (PanePivot is not { } t || field < 0) return;
        var f = t.Fields[field];
        var by = new[] { t.NameOf(field) }.Concat(((IEnumerable<PivotValueField>)t.ValueFields).Select(static v => v.Name));
        AskPivot(_l.Format("pivot.sort.title", t.NameOf(field)),
        [
            Pick("order", _l["sort.order"], FormFields.Combo([_l["pivot.sort.manual"], _l["pivot.sort.up"], _l["pivot.sort.down"]], (int)f.Sort, 250)), Pick("by", _l["pivot.sort.by"], FormFields.Combo(by, f.SortValue + 1, 250)),
            new FormNote(_l["pivot.sort.note"]),
        ], t, v => Editor.SetPivot(t.Sort(field, (PivotSortOrder)(int)v["order"], (int)v["by"] - 1), "Edit.PivotSort"));
    }

    // ───────────── filters ─────────────

    /// <summary>The numbers or texts of a filter by labels, values or dates.</summary>
    internal void OpenPivotCondition(int field, PivotFilterKind kind)
    {
        if (PanePivot is not { } t) return;
        if (kind is PivotFilterKind.Count or PivotFilterKind.Percent or PivotFilterKind.Sum)
        {
            OpenPivotTop(t, field);
            return;
        }
        var first = kind switch { <= PivotFilterKind.CaptionNotBetween => PivotFilterKind.CaptionEqual, <= PivotFilterKind.ValueNotBetween => PivotFilterKind.ValueEqual, _ => PivotFilterKind.DateEqual };
        var last = first switch { PivotFilterKind.CaptionEqual => PivotFilterKind.CaptionNotBetween, PivotFilterKind.ValueEqual => PivotFilterKind.ValueNotBetween, _ => PivotFilterKind.DateNotBetween };
        var kinds = Enumerable.Range((int)first, last - first + 1).Select(static k => (PivotFilterKind)k).ToArray();
        var group = first switch { PivotFilterKind.CaptionEqual => "label", PivotFilterKind.ValueEqual => "value", _ => "date" };
        var now = t.Filters.IndexOf(f => f.Field == field && f.Kind == kind) is >= 0 and var at ? t.Filters[at] : null;
        TextBox one = Fields.Framed(230), two = Fields.Framed(230);
        foreach (var b in new[] { one, two }) b.Width = 230;
        one.Text = FromFile(now?.Value1, group == "date");
        two.Text = FromFile(now?.Value2, group == "date");
        var how = FormFields.Combo(kinds.Select(k => _l["pivot.op." + k].TrimEnd('…')), Array.IndexOf(kinds, kind), 230);
        bool Two() => kinds[Math.Max(0, how.SelectedIndex)] is PivotFilterKind.CaptionBetween or PivotFilterKind.CaptionNotBetween or PivotFilterKind.ValueBetween or PivotFilterKind.ValueNotBetween or PivotFilterKind.DateBetween or PivotFilterKind.DateNotBetween;
        two.IsEnabled = Two();
        how.SelectionChanged += (_, _) => two.IsEnabled = Two();
        List<FormField> fields = [];
        if (group == "value") fields.Add(Pick("value", _l["pivot.cond.show"], FormFields.Combo(((IEnumerable<PivotValueField>)t.ValueFields).Select(static v => v.Name), Math.Max(0, now?.ValueField ?? ActivePivotValue), 230)));
        fields.AddRange([Pick("how", _l["pivot.cond." + group], how), new FormCustom("one", _l["pivot.cond.with"], one, () => one.Text), new FormCustom("two", _l["pivot.cond.and"], two, () => two.Text)]);
        if (group == "label") fields.Add(new FormNote(_l["pivot.cond.stars"]));
        AskPivot(_l.Format("pivot.cond.title." + group, t.NameOf(field)), fields, t, v =>
        {
            var filter = new PivotFilter(field, kinds[(int)v["how"]]) { Value1 = ToFile((string)v["one"], group), Value2 = Two() ? ToFile((string)v["two"], group) : null, ValueField = group == "value" ? (int)v["value"] : -1 };
            Editor.SetPivot(t.AddFilter(filter), "Edit.PivotFilter");
        }, check: v => Bad((string)v["one"]) || Two() && Bad((string)v["two"]) ? _l["pivot.cond.bad." + group] : null);

        bool Bad(string s) => group switch { "label" => false, "date" => ParseTyped(s) is not { IsDate: true }, _ => ParseTyped(s) is null };
        string ToFile(string s, string g) => ParseTyped(s) is { } n && (g != "label" || t.Cache.HasOnlyNumbers(field)) ? n.Number.ToString("R", CultureInfo.InvariantCulture) : s.Trim();
        string FromFile(string? s, bool date) => s is null ? "" : double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var n) && (group != "label" || t.Cache.HasOnlyNumbers(field))
            ? NumberFormats.Get(date ? _book!.Culture.ShortDate : "General").Format(n, _book!.Culture, _book.Date1904).Text : s;
    }

    /// <summary>A number or date as typed into a cell; null = it is neither.</summary>
    private (double Number, bool IsDate)? ParseTyped(string text)
    {
        var r = InputParser.Parse(text.Trim(), NumberFormats.Get("General"), _book!.Culture, _book.Date1904);
        return r.Value.Kind != ValueKind.Number ? null : (r.Value.Number, (r.Format ?? (r.BuiltInFormat is { } id ? NumberFormats.BuiltIn(id, _book.Culture) : null)) is { } f && NumberFormats.Get(f).IsDate);
    }

    private void OpenPivotTop(PivotTable t, int field)
    {
        var now = t.Filters.IndexOf(f => f.Field == field && f.IsTop) is >= 0 and var at ? t.Filters[at] : null;
        PivotFilterKind[] units = [PivotFilterKind.Count, PivotFilterKind.Percent, PivotFilterKind.Sum];
        var n = double.TryParse(now?.Value1, NumberStyles.Float, CultureInfo.InvariantCulture, out var known) ? known : 10;
        AskPivot(_l.Format("pivot.top.title", t.NameOf(field)),
        [
            new FormChoice("side", _l["pivot.top.show"], [_l["pivot.top.top"], _l["pivot.top.bottom"]], now?.Bottom == true ? 1 : 0), new FormNumber("count", _l["pivot.top.count"], n, RibbonUnit.None, 0, 1e12),
            Pick("unit", _l["pivot.top.unit"], FormFields.Combo([_l["pivot.top.items"], _l["pivot.top.percent"], _l["pivot.top.sum"]], now is null ? 0 : Array.IndexOf(units, now.Kind))),
            Pick("value", _l["pivot.top.by"], FormFields.Combo(((IEnumerable<PivotValueField>)t.ValueFields).Select(static v => v.Name), Math.Max(0, now?.ValueField ?? ActivePivotValue))),
        ], t, v => Editor.SetPivot(t.AddFilter(new PivotFilter(field, units[(int)v["unit"]]) { Value1 = ((double)v["count"]).ToString("R", CultureInfo.InvariantCulture), ValueField = (int)v["value"], Bottom = (int)v["side"] == 1 }), "Edit.PivotFilter"),
            check: v => (int)v["unit"] == 1 && (double)v["count"] > 100 ? _l["pivot.top.bad"] : null);
    }

    // ───────────── groups ─────────────

    /// <summary>"Group": selected items become a group, numbers and dates ask for limits and steps.</summary>
    public void GroupPivot()
    {
        if (ActivePivot is not { } t || ActivePivotField is not (>= 0 and var field)) return;
        var items = SelectedPivotItems(field);
        PivotGrouping? how = null;
        if (EditPivot(t, () => how = items.Count > 1 && !t.Cache.HasOnlyDates(field) && !t.Cache.HasOnlyNumbers(field) ? null : Editor.PivotGroupingFor(t, field)) is not null) return;
        switch (how)
        {
            case PivotNumberGrouping n: OpenPivotNumbers(t, field, n); break;
            case PivotDateGrouping d: OpenPivotDates(t, field, d); break;
            default: EditPivot(t, () => Editor.GroupPivotItems(t, field, items)); break;
        }
    }

    public void UngroupPivot()
    {
        if (ActivePivot is not { } t || ActivePivotField is not (>= 0 and var field)) return;
        var made = t.Cache.Fields[field].Group is PivotItemGrouping;
        EditPivot(t, () => Editor.UngroupPivot(t, field, made ? SelectedPivotItems(field) : null));
    }

    /// <summary>The items of a field whose labels are selected; the one of the active cell when no label is.</summary>
    internal IReadOnlyCollection<int> SelectedPivotItems(int field)
    {
        var sheet = Sheet!;
        HashSet<int> found = [];
        if (ActivePivot is { } t && _book!.Pivot(t.Key) is { } place)
            foreach (var r in Selection!.Ranges)
                for (var row = Math.Max(r.Top, place.Range.Top); row <= Math.Min(r.Bottom, place.Range.Bottom); row++)
                    for (var column = Math.Max(r.Left, place.Range.Left); column <= Math.Min(r.Right, place.Range.Right); column++)
                        if (sheet.PivotCellAt(row, column) is { Kind: PivotCellKind.RowItem or PivotCellKind.ColumnItem, Item: >= 0 } c && c.Field == field) found.Add(c.Item);
        if (found.Count == 0 && ActivePivotCell is { } a)
            foreach (var line in new[] { a.Row, a.Column })
                if (line is not null)
                    foreach (var i in line.Items)
                        if (i.Field == field) found.Add(i.Item);
        return found;
    }

    private void OpenPivotNumbers(PivotTable t, int field, PivotNumberGrouping g)
    {
        // the limits move with the data until somebody types others
        var (from, to) = (g.Start, g.End);
        AskPivot(_l["pivot.group"],
        [
            new FormNumber("start", _l["pivot.group.start"], from, RibbonUnit.None, -1e15, 1e15), new FormNumber("end", _l["pivot.group.end"], to, RibbonUnit.None, -1e15, 1e15),
            new FormNumber("step", _l["pivot.group.step"], g.Step, RibbonUnit.None, 1e-9, 1e15), new FormNote(_l["pivot.group.auto"]),
        ], t, v => Editor.GroupPivotNumbers(t, field, g with { Start = (double)v["start"], End = (double)v["end"], Step = (double)v["step"], AutoStart = g.AutoStart && (double)v["start"] == from, AutoEnd = g.AutoEnd && (double)v["end"] == to }));
    }

    private static readonly PivotDateUnits[] DateUnits = [PivotDateUnits.Seconds, PivotDateUnits.Minutes, PivotDateUnits.Hours, PivotDateUnits.Days, PivotDateUnits.Months, PivotDateUnits.Quarters, PivotDateUnits.Years];

    private void OpenPivotDates(PivotTable t, int field, PivotDateGrouping g)
    {
        string Shown(double n) => NumberFormats.Get(_book!.Culture.ShortDate).Format(n, _book.Culture, _book.Date1904).Text;
        TextBox start = Fields.Framed(230), end = Fields.Framed(230);
        foreach (var b in new[] { start, end }) b.Width = 150;
        (start.Text, end.Text) = (Shown(g.Start), Shown(g.End));
        var (from, to) = (start.Text, end.Text);
        var days = Fields.Framed(150);
        days.Text = g.Days.ToString(_l.Culture);
        var units = FormFields.Checks(DateUnits.Select(u => (_l["pivot.unit." + u], (g.Unit & u) != 0)), 220, 212);
        // only days alone can be put together by the week
        void Count() => days.IsEnabled = FormFields.Checked(units).Aggregate(PivotDateUnits.None, static (a, i) => a | DateUnits[i]) == PivotDateUnits.Days;
        foreach (CheckBox c in units.Items)
        {
            c.Checked += (_, _) => Count();
            c.Unchecked += (_, _) => Count();
        }
        Count();
        AskPivot(_l["pivot.group"],
        [
            new FormCustom("start", _l["pivot.group.start"], start, () => start.Text), new FormCustom("end", _l["pivot.group.end"], end, () => end.Text),
            new FormCustom("units", _l["pivot.group.by"], units, () => FormFields.Checked(units).Aggregate(PivotDateUnits.None, static (a, i) => a | DateUnits[i])),
            new FormCustom("days", _l["pivot.group.days"], days, () => int.TryParse(days.Text.Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out var n) && n is >= 1 and <= 32767 ? n : 0), new FormNote(_l["pivot.group.daysNote"]),
        ], t, v =>
        {
            var chosen = (PivotDateUnits)v["units"];
            Editor.GroupPivotDates(t, field, new PivotDateGrouping(g.Base, chosen, (string)v["start"] == from ? g.Start : ParseTyped((string)v["start"])!.Value.Number, (string)v["end"] == to ? g.End : ParseTyped((string)v["end"])!.Value.Number)
            {
                AutoStart = g.AutoStart && (string)v["start"] == from, AutoEnd = g.AutoEnd && (string)v["end"] == to, Days = chosen == PivotDateUnits.Days ? (int)v["days"] : 1,
            });
        }, check: v => (PivotDateUnits)v["units"] == PivotDateUnits.None ? _l["pivot.group.none"] : (PivotDateUnits)v["units"] == PivotDateUnits.Days && (int)v["days"] == 0 ? _l["pivot.group.badDays"] : (string)v["start"] != from && ParseTyped((string)v["start"]) is null || (string)v["end"] != to && ParseTyped((string)v["end"]) is null ? _l["pivot.cond.bad.date"] : null);
    }

    // ───────────── calculated fields and items ─────────────

    internal void OpenPivotCalculatedField(string? selected = null)
    {
        if (ActivePivot is not { } t) return;
        var own = Enumerable.Range(0, t.Cache.Fields.Count).Where(f => t.Cache.Fields[f].IsCalculated).ToArray();
        OpenPivotCalculation(t, _l["pivot.calc.field"], own.Select(f => t.Cache.Fields[f].Name).ToArray(), selected, i => AsTyped(t.Cache.Fields[own[i]].Formula!), Enumerable.Range(0, t.Cache.Fields.Count).Where(f => !t.Cache.Fields[f].IsCalculated).Select(f => t.Cache.Fields[f].Name),
            (name, formula) => Editor.SetPivotCalculatedField(t, name, formula), i => Editor.DeletePivotCalculatedField(t, own[i]), () => OpenPivotCalculatedField());
    }

    internal void OpenPivotCalculatedItem(string? selected = null)
    {
        if (ActivePivot is not { } t || ActivePivotField is not (>= 0 and var field)) return;
        var own = ((IEnumerable<PivotCalculatedItem>)t.Cache.CalculatedItems).Where(i => i.Field == field).ToArray();
        var names = own.Select(i => t.ItemText(field, i.Item)).ToArray();
        OpenPivotCalculation(t, _l.Format("pivot.calc.item", t.NameOf(field)), names, selected, i => AsTyped(own[i].Formula), t.ItemsOf(field).Select(static i => i.Text).Except(names),
            (name, formula) => Editor.SetPivotCalculatedItem(t, field, name, formula), i => Editor.DeletePivotCalculatedItem(t, field, own[i].Item), () => OpenPivotCalculatedItem());
    }

    /// <summary>A formula of the file with the separators and function names of the user.</summary>
    private string AsTyped(string formula)
    {
        try
        {
            return _book!.FormulaForUser(formula.Replace(" *", "*", StringComparison.Ordinal));
        }
        catch (Formulas.FormulaException)
        {
            return formula; // names with spaces and without quotes: shown as the file has them
        }
    }

    /// <summary>Names at the left to put into the formula with a double click or Enter; what is there already can be changed and deleted.</summary>
    private void OpenPivotCalculation(PivotTable t, string title, string[] own, string? selected, Func<int, string> formulaOf, IEnumerable<string> names, Action<string, string> set, Action<int> delete, Action again)
    {
        var which = FormFields.Combo(own.Prepend(_l["pivot.calc.new"]), Math.Max(0, Array.IndexOf(own, selected) + 1), 300);
        TextBox name = Fields.Framed(230), formula = Fields.Framed(230);
        foreach (var b in new[] { name, formula }) b.Width = 300;
        var list = FormFields.List(names.Take(2000).Cast<object>(), -1, 300, 132);
        void Put()
        {
            if (list.SelectedItem is not string s) return;
            var quoted = s.All(static c => char.IsLetterOrDigit(c) || c == '_') && !char.IsDigit(s[0]) ? s : "'" + s.Replace("'", "''") + "'";
            var at = formula.SelectionStart;
            formula.Text = formula.Text.Remove(at, formula.SelectionLength).Insert(at, quoted);
            formula.CaretIndex = at + quoted.Length;
            formula.Focus();
        }
        list.MouseDoubleClick += (_, _) => Put();
        list.PreviewKeyDown += (_, e) =>
        {
            if (e.Key != Key.Space) return;
            e.Handled = true;
            Put();
        };
        void Show()
        {
            var i = which.SelectedIndex - 1;
            name.Text = i < 0 ? FreeName() : own[i];
            name.IsEnabled = i < 0; // the name is what the formula belongs to
            formula.Text = "=" + (i < 0 ? "" : formulaOf(i));
            formula.CaretIndex = formula.Text.Length;
        }
        string FreeName()
        {
            for (var n = 1;; n++)
                if (!own.Contains(_l.Format("pivot.calc.name", n), StringComparer.CurrentCultureIgnoreCase)) return _l.Format("pivot.calc.name", n);
        }
        which.SelectionChanged += (_, _) => Show();
        Show();
        AskPivot(title,
        [
            Pick("which", _l["pivot.calc.which"], which), new FormCustom("name", _l["pivot.calc.nameLabel"], name, () => name.Text), new FormCustom("formula", _l["pivot.calc.formula"], formula, () => formula.Text),
            new FormCustom("names", _l["pivot.calc.names"], list, () => list.SelectedIndex), new FormNote(_l["pivot.calc.note"]),
        ], t, v => set(((string)v["name"]).Trim(), ((string)v["formula"]).Trim()), check: v => ((string)v["formula"]).Trim().TrimStart('=').Length == 0 ? _l["error.formula.Empty"] : null,
            other: own.Length == 0 ? null : (_l["pivot.calc.delete"], () =>
            {
                if (which.SelectedIndex > 0 && EditPivot(t, () => delete(which.SelectedIndex - 1)) is null && own.Length > 1) again();
            }));
    }

    // ───────────── the whole table ─────────────

    /// <summary>"PivotTable options".</summary>
    internal void OpenPivotOptions(int page = 0)
    {
        if (ActivePivot is not { } t) return;
        var o = t.Options;
        var keep = t.Cache.KeepMissingItems switch { null => 0, 0 => 1, _ => 2 };
        FormCheck C(string key, bool on) => PivotCheck(key, on);
        AskPivot(_l["pivot.options"], [new FormText("name", _l["pivot.name"], t.Name)], t, v => Together("Edit.PivotOptions", () =>
        {
            bool B(string key) => (bool)v[key];
            var name = Given(v["name"]) ?? t.Name;
            if (name != t.Name) Editor.RenamePivot(t, name);
            int? missing = (int)v["missing"] switch { 0 => null, 1 => 0, _ => 1048576 };
            if (B("refreshOnOpen") != t.Cache.RefreshOnOpen || B("saveData") != t.Cache.SaveRecords || missing != t.Cache.KeepMissingItems) Editor.SetPivotData(t, B("refreshOnOpen"), B("saveData"), missing);
            var now = _book!.Pivot(t.Key)!.Table;
            var next = now.Options with
            {
                MergeLabels = B("merge"), Indent = (int)(double)v["indent"], PageOverThenDown = (int)v["pageOrder"] == 1, PageWrap = (int)(double)v["pageWrap"], ShowErrorText = B("showErrors"), ErrorText = Given(v["errorText"]),
                ShowEmptyText = B("showEmpty"), EmptyText = Given(v["emptyText"]), FitColumns = B("fit"), KeepFormats = B("keepFormats"), RowGrandTotals = B("rowTotals"), ColumnGrandTotals = B("columnTotals"), SeveralFilters = B("severalFilters"),
                SortByCustomLists = B("customLists"), ShowButtons = B("buttons"), ShowHeaders = B("headers"), ClassicForm = B("classic"), ShowValuesRow = B("valuesRow"), ShowEmptyRows = B("emptyRows"), ShowEmptyColumns = B("emptyColumns"),
                SortFieldList = B("sortFields"), PrintButtons = B("printButtons"), RepeatLabelsOnPages = B("repeatOnPages"), PrintTitles = B("printTitles"), AllowDetails = B("details"), AltTitle = Given(v["altTitle"]), AltText = Given(v["altText"]),
            };
            if (next != now.Options) Editor.SetPivot(now with { Options = next }, "Edit.PivotOptions");
        }),
        [
            new FormPage(_l["pivot.options.layout"], [C("merge", o.MergeLabels), new FormNumber("indent", _l["pivot.set.indent"], o.Indent, RibbonUnit.None, 0, 127), Pick("pageOrder", _l["pivot.set.pageOrder"], FormFields.Combo([_l["pivot.set.down"], _l["pivot.set.over"]], o.PageOverThenDown ? 1 : 0)),
                new FormNumber("pageWrap", _l["pivot.set.pageWrap"], o.PageWrap, RibbonUnit.None, 0, 255), ..PivotPair("showErrors", o.ShowErrorText, "errorText", o.ErrorText), ..PivotPair("showEmpty", o.ShowEmptyText, "emptyText", o.EmptyText),
                C("fit", o.FitColumns), C("keepFormats", o.KeepFormats)]),
            PivotPage("options.totals", C("rowTotals", o.RowGrandTotals), C("columnTotals", o.ColumnGrandTotals), C("severalFilters", o.SeveralFilters), C("customLists", o.SortByCustomLists)),
            PivotPage("options.show", C("buttons", o.ShowButtons), C("headers", o.ShowHeaders), C("classic", o.ClassicForm), C("valuesRow", o.ShowValuesRow), C("emptyRows", o.ShowEmptyRows), C("emptyColumns", o.ShowEmptyColumns), C("sortFields", o.SortFieldList)),
            PivotPage("options.print", C("printButtons", o.PrintButtons), C("repeatOnPages", o.RepeatLabelsOnPages), C("printTitles", o.PrintTitles)),
            PivotPage("options.data", C("saveData", t.Cache.SaveRecords), C("details", o.AllowDetails), C("refreshOnOpen", t.Cache.RefreshOnOpen), Pick("missing", _l["pivot.set.missing"], FormFields.Combo([_l["pivot.set.missing.auto"], _l["pivot.set.missing.none"], _l["pivot.set.missing.all"]], keep))),
            PivotPage("options.alt", new FormText("altTitle", _l["pivot.set.altTitle"], Own(o.AltTitle)), new FormText("altText", _l["pivot.set.altText"], Own(o.AltText))),
        ], page);
    }

    internal void OpenPivotSource()
    {
        if (ActivePivot is not { } t) return;
        var sheet = Sheet!;
        var box = Fields.Framed(230);
        box.Text = SourceText(t.Cache.Source, sheet);
        Show();

        void Show()
        {
            (box.Parent as Panel)?.Children.Remove(box);
            AskPivot(_l["pivot.source"], [new FormNote(_l["pivot.source.note"]), RangeField("source", _l["pivot.create.source"], box, back =>
            {
                back();
                Show();
            })], t, v =>
            {
                var source = Editor.ParsePivotSource((string)v["source"], sheet)!;
                Editor.CheckPivotSource(source);
                Editor.ChangePivotSource(t, source);
            }, check: v => Editor.ParsePivotSource((string)v["source"], sheet) is null ? _l["pivot.create.badSource"] : null);
        }
    }

    internal void OpenPivotMove()
    {
        if (ActivePivot is not { } t) return;
        var sheet = Sheet!;
        var box = Fields.Framed(230);
        if (_book!.Pivot(t.Key) is { } now) box.Text = WorkbookEditor.SheetRef(now.Sheet, new CellRange(_book.PivotReport(t.Key)?.Table.TopLeft ?? now.Range.TopLeft));
        Show(1);

        void Show(int where)
        {
            (box.Parent as Panel)?.Children.Remove(box);
            AskPivot(_l["pivot.move"], [new FormChoice("where", _l["pivot.create.where"], [_l["pivot.create.new"], _l["pivot.create.here"]], where), RangeField("place", _l["pivot.create.place"], box, back =>
            {
                back();
                Show(1);
            })], t, v =>
            {
                if ((int)v["where"] == 0) Together("Edit.PivotPlace", () => Editor.MovePivot(t, Editor.AddSheet(sheet.Index), new CellRef(2, 0)));
                else if (Typed(v["place"]) is { } to) Editor.MovePivot(t, to.Sheet, to.Range.TopLeft);
            }, check: v => (int)v["where"] == 1 && Typed(v["place"]) is null ? _l["pivot.create.badPlace"] : null, after: () =>
            {
                if (_book!.Pivot(t.Key) is not { } place) return;
                ShowSheet(place.Sheet);
                Selection!.Select(place.Range.TopLeft);
                Reveal(place.Range.TopLeft);
            });
        }
    }

    /// <summary>"Show report filter pages".</summary>
    internal void OpenPivotPages()
    {
        if (ActivePivot is not { PageFields.Count: > 0 } t) return;
        var list = FormFields.List(((IEnumerable<PivotPageField>)t.PageFields).Select(p => (object)t.NameOf(p.Field)), 0, 280, 120);
        AskPivot(_l["pivot.pages"], [new FormNote(_l["pivot.pages.note"]), new FormCustom("field", _l["pivot.pages"], list, () => list.SelectedIndex) { Wide = true }], t, v => Editor.ShowPivotPages(t, t.PageFields[Math.Max(0, (int)v["field"])].Field));
    }

    /// <summary>A double click on an item without details: which field should show them.</summary>
    internal void OpenPivotDetail(PivotTable t, PivotAxis axis)
    {
        var free = Enumerable.Range(0, t.Fields.Count).Where(f => t.Fields[f].Axis == PivotAxis.None && !t.Cache.Fields[f].IsCalculated).ToArray();
        if (free.Length == 0) return;
        var list = FormFields.List(free.Select(f => (object)t.NameOf(f)), 0, 280, Math.Min(240, 14 + free.Length * 28));
        AskPivot(_l["pivot.detail"], [new FormNote(_l["pivot.detail.note"]), new FormCustom("field", _l["pivot.detail"], list, () => list.SelectedIndex) { Wide = true }], t,
            v => Editor.SetPivot(t.Place(free[Math.Max(0, (int)v["field"])], axis), "Edit.PivotFields"));
    }
}
