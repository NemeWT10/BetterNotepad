using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formats;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Pivots;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>
/// DataPilot tables ↔ pivot tables. An OpenDocument file holds only what the user chose and the cells that came of it, not the data: reading makes
/// the table anew from its source, in the way the program does it for the user.
/// </summary>
internal static class OdsPivots
{
    private static readonly (string Word, PivotFunction Function, PivotSubtotals Subtotal)[] Functions =
    [
        ("sum", PivotFunction.Sum, PivotSubtotals.Sum), ("count", PivotFunction.Count, PivotSubtotals.Count), ("average", PivotFunction.Average, PivotSubtotals.Average), ("max", PivotFunction.Max, PivotSubtotals.Max), ("min", PivotFunction.Min, PivotSubtotals.Min),
        ("product", PivotFunction.Product, PivotSubtotals.Product), ("countnums", PivotFunction.CountNumbers, PivotSubtotals.CountNumbers), ("stdev", PivotFunction.StdDev, PivotSubtotals.StdDev), ("stdevp", PivotFunction.StdDevP, PivotSubtotals.StdDevP),
        ("var", PivotFunction.Var, PivotSubtotals.Var), ("varp", PivotFunction.VarP, PivotSubtotals.VarP),
    ];

    private static readonly (string Word, PivotDateUnits Unit)[] Units =
        [("seconds", PivotDateUnits.Seconds), ("minutes", PivotDateUnits.Minutes), ("hours", PivotDateUnits.Hours), ("days", PivotDateUnits.Days), ("months", PivotDateUnits.Months), ("quarters", PivotDateUnits.Quarters), ("years", PivotDateUnits.Years)];

    private static readonly (string Word, PivotShowAs Kind)[] Kinds =
    [
        ("member-difference", PivotShowAs.Difference), ("member-percentage", PivotShowAs.PercentOf), ("member-percentage-difference", PivotShowAs.PercentDifference), ("running-total", PivotShowAs.RunningTotal), ("row-percentage", PivotShowAs.PercentOfRow),
        ("column-percentage", PivotShowAs.PercentOfColumn), ("total-percentage", PivotShowAs.PercentOfGrandTotal), ("index", PivotShowAs.Index),
    ];

    // ───────────── reading ─────────────

    /// <summary>Makes the pivot tables in a workbook that has everything else already.</summary>
    /// <param name="sheet">The sheet a name in the file means now; null when there is none.</param>
    public static byte[] Add(byte[] package, IReadOnlyList<XElem> tables, Func<string?, string?> sheet, bool polish, OdfLosses losses)
    {
        using var from = OfficePackage.Open(package);
        using var book = Workbook.Open(from, SheetCulture.From(CultureInfo.GetCultureInfo(polish ? "pl-PL" : "en-US"), polish));
        book.Editor.PivotsMayCover = true;
        var made = 0;
        foreach (var t in tables)
        {
            try
            {
                if (Make(book, t, sheet)) made++;
                else losses.Add(LossKind.PivotTables);
            }
            catch (SheetEditException)
            {
                // its cells are still there
                losses.Add(LossKind.PivotTables);
            }
        }
        if (made == 0) return package;
        using var to = new MemoryStream();
        book.SaveTo(to);
        return to.ToArray();
    }

    private static string? Mode(XElem field) => field.Path("table:data-pilot-level", "table:data-pilot-layout-info")?["table:layout-mode"];

    private static bool Make(Workbook book, XElem table, Func<string?, string?> sheet)
    {
        if (OdsReference.Parse(table.Child("table:source-cell-range")?["table:cell-range-address"]) is not { } from || sheet(from.Sheet) is not { } source) return false;
        if (OdsReference.Parse(table["table:target-range-address"]) is not { } to || sheet(to.Sheet) is not { } target || book.Sheet(target) is not { } on || table.Child("table:source-cell-range")!.Child("table:filter") is not null) return false;
        var fields = table.ChildrenNamed("table:data-pilot-field").ToList();
        // groups the user made of names, one by one
        if (fields.Exists(static f => f.Child("table:data-pilot-groups") is { } g && g["table:grouped-by"] is null && g["table:step"] is null)) return false;
        List<XElem> On(string where) => [.. fields.Where(f => f["table:orientation"] == where && f["table:is-data-layout-field"] != "true")];
        List<XElem> data = On("data"), pages = On("page"), rows = On("row");
        on.EnsureLoaded();

        var area = to.Bounds;
        var button = table["table:show-filter-button"] != "false";
        var above = pages.Count > 0 || button ? pages.Count + 1 + (button ? 1 : 0) : 0;
        var top = Math.Min(area.Row1 + above, area.Row2);
        // with nothing but the first column in use for several fields the table is a compact one
        var buttons = OdsReference.List(table["table:buttons"]).Select(static b => b.A).ToList();
        var isCompact = rows.Count > 0 && buttons.Count > 0 && !buttons.Exists(b => b.Row > top && b.Column == area.Column1 + 1) && rows.TrueForAll(static r => Mode(r)?.StartsWith("outline", StringComparison.Ordinal) == true);

        var edit = book.Editor;
        var range = from.Bounds;
        var cells = new CellRange(range.Row1, range.Column1, range.Row2, range.Column2);
        edit.CheckPivotSource(new PivotRangeSource(source, cells));
        // the old report goes first, what is left of it would stand beside the new one
        edit.Clear(on, new[] { new CellRange(area.Row1, area.Column1, area.Row2, area.Column2) });
        var name = table["table:name"];
        if (string.IsNullOrEmpty(name) || book.PivotTables.Any(p => p.Table.Name.Equals(name, StringComparison.OrdinalIgnoreCase))) name = null;
        var t = edit.CreatePivot(new PivotRangeSource(source, cells), on, new CellRef(top, area.Column1), null, name);
        PivotTable Now() => book.Pivot(t.Key)!.Table;
        int Of(XElem f) => t.Cache.FieldIndex(f["table:source-field-name"] ?? "");

        // dates and numbers put together: the fields that come of it are named by their unit
        var groupOf = new Dictionary<XElem, (int Base, PivotDateUnits Unit)>();
        foreach (var byBase in fields.Where(static f => f.Child("table:data-pilot-groups") is not null).GroupBy(static f => f.Child("table:data-pilot-groups")!["table:source-field-name"] is { Length: > 0 } b ? b : f["table:source-field-name"] ?? "").ToList())
        {
            var number = Now().Cache.FieldIndex(byBase.Key);
            if (number < 0) return Undo();
            var units = PivotDateUnits.None;
            foreach (var f in byBase)
            {
                var g = f.Child("table:data-pilot-groups")!;
                var unit = Array.Find(Units, u => u.Word == g["table:grouped-by"]).Unit;
                units |= unit;
                groupOf[f] = (number, unit);
                if (unit != PivotDateUnits.None) continue;
                double? start = OdfUnits.Number(g["table:start"]), end = OdfUnits.Number(g["table:end"]);
                edit.GroupPivotNumbers(Now(), number, new PivotNumberGrouping(number, start ?? 0, end ?? 0, OdfUnits.Number(g["table:step"]) is > 0 and var step ? step : 1) { AutoStart = start is null, AutoEnd = end is null });
            }
            if (units == PivotDateUnits.None) continue;
            var limits = byBase.First().Child("table:data-pilot-groups")!;
            double? Limit(string? s) => OdfUnits.Date(s) is { } d ? d.ToOADate() - (book.Date1904 ? 1462 : 0) : null;
            double? first = Limit(limits["table:date-start"]), last = Limit(limits["table:date-end"]);
            var days = units == PivotDateUnits.Days && OdfUnits.Number(limits["table:step"]) is >= 1 and var width ? (int)Math.Min(width, 32767) : 1;
            edit.GroupPivotDates(Now(), number, new PivotDateGrouping(number, units, first ?? 0, last ?? 0) { AutoStart = first is null, AutoEnd = last is null, Days = days });
        }

        int Place(XElem f)
        {
            var c = Now().Cache;
            if (!groupOf.TryGetValue(f, out var g) || g.Unit == PivotDateUnits.None) return c.FieldIndex(g is { Unit: PivotDateUnits.None } && groupOf.ContainsKey(f) ? c.Fields[g.Base].Name : f["table:source-field-name"] ?? "");
            return Enumerable.Range(0, c.Fields.Count).FirstOrDefault(i => c.Fields[i].Group is PivotDateGrouping d && d.Unit == g.Unit && d.Base == c.FieldIndex(t.Cache.Fields[g.Base].Name), -1);
        }

        t = Now();
        var changed = t.SetForm(isCompact ? PivotForm.Compact : PivotForm.Tabular);
        // the values first: only several of them are a field that can be placed
        foreach (var d in data)
        {
            var field = Place(d);
            if (field < 0) return Undo();
            var function = Array.Find(Functions, x => x.Word == d["table:function"]).Function;
            changed = changed.AddValue(field, -1, function, Shown(d));
        }
        foreach (var f in fields)
        {
            var axis = f["table:orientation"] switch { "row" => PivotAxis.Row, "column" => PivotAxis.Column, "page" => PivotAxis.Page, _ => PivotAxis.None };
            if (axis == PivotAxis.None) continue;
            if (f["table:is-data-layout-field"] == "true")
            {
                if (data.Count > 1) changed = changed.Place(PivotTable.Values, axis);
                continue;
            }
            var field = Place(f);
            // the same field may not stand on two axes
            if (field < 0 || changed.AxisOf(field) != PivotAxis.None) return Undo();
            changed = Arrange(changed.Place(field, axis), field, f, data, isCompact);
            if (axis == PivotAxis.Page && f["table:selected-page"] is { } page && Item(changed, field, page) is >= 0 and var chosen) changed = changed.SelectPage(field, chosen);
        }
        for (var i = 0; i < data.Count; i++)
        {
            if (data[i].Child("table:data-pilot-field-reference") is not { } reference) continue;
            var kind = Array.Find(Kinds, k => k.Word == reference["table:type"]).Kind;
            if (kind == PivotShowAs.Normal) continue;
            var on2 = changed.Cache.FieldIndex(reference["table:field-name"] ?? "");
            var item = reference["table:member-type"] switch { "previous" => PivotValueField.Previous, "next" => PivotValueField.Next, _ => on2 >= 0 && reference["table:member-name"] is { } member ? Item(changed, on2, member) : -1 };
            changed = changed.ShowAs(i, kind, on2, item);
        }
        var totals = table["table:grand-total"] ?? "both";
        changed = changed with { Options = changed.Options with { RowGrandTotals = totals is "both" or "row", ColumnGrandTotals = totals is "both" or "column", GrandTotalCaption = table["tableooo:grand-total-name"] ?? table.Child("table:data-pilot-grand-total")?["table:display-name"] } };
        edit.SetPivot(changed);
        return true;

        bool Undo()
        {
            edit.DeletePivot(Now());
            return false;
        }
    }

    private static string? Shown(XElem data) => (data["loext:display-name"] ?? data["tableooo:display-name"] ?? data["table:display-name"]) is { Length: > 0 } name ? name : null;

    private static PivotTable Arrange(PivotTable t, int field, XElem f, List<XElem> data, bool isCompact)
    {
        var level = f.Child("table:data-pilot-level");
        var members = (level?.Child("table:data-pilot-members")?.ChildrenNamed("table:data-pilot-member") ?? []).Where(static m => m["table:name"] is not null).ToList();
        var words = (level?.Child("table:data-pilot-subtotals")?.ChildrenNamed("table:data-pilot-subtotal") ?? []).Select(static s => s["table:function"]).ToList();
        var subtotals = words.Contains("auto") ? PivotSubtotals.Automatic : PivotSubtotals.None;
        foreach (var (word, _, subtotal) in Functions)
            if (words.Contains(word)) subtotals |= subtotal;
        var layout = level?.Child("table:data-pilot-layout-info");
        var mode = layout?["table:layout-mode"] ?? "tabular-layout";
        var known = members.Select(m => (Item: Item(t, field, m["table:name"]!), Member: m)).Where(static m => m.Item >= 0).DistinctBy(static m => m.Item).ToDictionary(static m => m.Item, static m => m.Member);
        t = t.With(field, x => x with
        {
            Subtotals = subtotals, Outline = isCompact || mode != "tabular-layout", Compact = isCompact, SubtotalOnTop = !mode.EndsWith("bottom", StringComparison.Ordinal), BlankLine = layout?["table:add-empty-lines"] == "true", ShowEmptyItems = level?["table:show-empty"] == "true",
            RepeatLabels = level?["calcext:repeat-item-labels"] == "true",
            Items = x.Items.Map(i => known.TryGetValue(i.Item, out var m) ? i with { Hidden = m["table:display"] == "false", Collapsed = m["table:show-details"] == "false", Caption = m["loext:display-name"] ?? m["tableooo:display-name"] } : i),
        });
        var sort = level?.Child("table:data-pilot-sort-info");
        var order = sort?["table:order"] == "descending" ? PivotSortOrder.Descending : PivotSortOrder.Ascending;
        int Value(string? name) => data.FindIndex(d => Shown(d) == name || d["table:source-field-name"] == name);
        switch (sort?["table:sort-mode"])
        {
            case "manual" or "none":
                // the order of the members in the file; those it does not know follow
                var wanted = known.Keys.ToList();
                t = t.With(field, x => x with { Sort = PivotSortOrder.Manual, Items = Seq<PivotItem>.Of(((IEnumerable<PivotItem>)x.Items).OrderBy(i => wanted.IndexOf(i.Item) is >= 0 and var at ? at : int.MaxValue)) });
                break;
            case "data" when Value(sort["table:data-field"]) is >= 0 and var by: t = t.Sort(field, order, by); break;
            default: t = t.Sort(field, order); break;
        }
        if (level?.Child("table:data-pilot-display-info") is { } show && show["table:enabled"] == "true" && show.Int("table:member-count") is > 0 and var count && Value(show["table:data-field"]) is >= 0 and var rank)
            t = t.AddFilter(new PivotFilter(field, PivotFilterKind.Count) { Value1 = count.ToString(CultureInfo.InvariantCulture), ValueField = rank, Bottom = show["table:display-member-mode"] == "from-bottom" });
        return t;
    }

    /// <summary>The item with this name: as it shows, or as the file writes numbers and dates.</summary>
    private static int Item(PivotTable t, int field, string name)
    {
        var all = t.Cache.Items(field);
        for (var i = 0; i < all.Count; i++)
            if (string.Equals(Word(t, field, i), name, StringComparison.OrdinalIgnoreCase) || string.Equals(t.ItemText(field, i), name, StringComparison.OrdinalIgnoreCase)) return i;
        return -1;
    }

    private static string Word(PivotTable t, int field, int item)
    {
        var v = t.Cache.Items(field)[item];
        return v.Kind switch
        {
            PivotValueKind.Text => v.Text, PivotValueKind.Number => v.Number.ToString("R", CultureInfo.InvariantCulture), PivotValueKind.Blank => "", _ => t.ItemText(field, item),
        };
    }

    // ───────────── writing ─────────────

    public static string Write(Workbook book, OdfLosses losses)
    {
        var sb = new StringBuilder();
        foreach (var place in book.PivotTables)
        {
            if (One(place) is { } xml) sb.Append(xml);
            else losses.Add(LossKind.PivotTables);
        }
        return sb.Length == 0 ? "" : $"<table:data-pilot-tables>{sb}</table:data-pilot-tables>";

        // its cells are written in any case
        string? One(PivotPlace place)
        {
            var t = place.Table;
            if (Range(book, book.SourceNow(t.Cache)) is not { } source) return null;
            // what OpenDocument has no words for would come back as another table
            if (t.Cache.CalculatedItems.Count > 0 || t.Cache.Fields.IndexOf(static f => f.IsCalculated || f.Group is PivotItemGrouping) >= 0) return null;
            foreach (var f in t.Filters)
                if (f.Kind != PivotFilterKind.Count) losses.Add(LossKind.PivotTables);
            foreach (var v in t.ValueFields)
                if (v.ShowAs != PivotShowAs.Normal && !Array.Exists(Kinds, k => k.Kind == v.ShowAs)) losses.Add(LossKind.PivotTables);
            var area = place.Range;
            var pageRows = t.PageFields.Count > 0 ? t.PageFields.Count + 1 : 0;
            var top = Math.Min(area.Top + pageRows, area.Bottom);
            var sheet = OdsFormulaWriter.Quoted(place.Sheet.Name);
            string At(int row, int column) => $"{sheet}.{OdsFormulaWriter.Cell(row, column)}";
            var buttons = new List<string>();
            for (var i = 0; i < t.PageFields.Count; i++) buttons.Add(At(area.Top + i, area.Left));
            var isCompact = t.RowFields.Count > 0 && t.RowFields.IndexOf(f => f >= 0 && t.Fields[f].Form != PivotForm.Compact) < 0;
            for (var i = 0; i < (isCompact ? Math.Min(1, t.RowFields.Count) : t.RowFields.Count); i++) buttons.Add(At(Math.Min(top + 1, area.Bottom), area.Left + i));

            var fields = new StringBuilder();
            foreach (var p in t.PageFields) fields.Append(Field(t, p.Field, "page", p.Item));
            var several = t.ValueFields.Count > 1;
            foreach (var f in t.ColumnFields) fields.Append(f == PivotTable.Values ? DataLayout("column") : Field(t, f, "column"));
            foreach (var f in t.RowFields) fields.Append(f == PivotTable.Values ? DataLayout("row") : Field(t, f, "row"));
            foreach (var v in t.ValueFields) fields.Append(Value(t, v));
            for (var i = 0; i < t.Cache.Fields.Count; i++)
                if (t.Cache.Fields[i].Column >= 0 && t.AxisOf(i) == PivotAxis.None && !t.IsValue(i)) fields.Append($"<table:data-pilot-field table:source-field-name=\"{XmlText.Attr(t.Cache.Fields[i].Name)}\" table:orientation=\"hidden\" table:used-hierarchy=\"0\" table:function=\"auto\"/>");
            if (!several) fields.Append(DataLayout("hidden"));
            var totals = (t.Options.RowGrandTotals, t.Options.ColumnGrandTotals) switch { (true, true) => "both", (true, false) => "row", (false, true) => "column", _ => "none" };
            return $"<table:data-pilot-table table:name=\"{XmlText.Attr(t.Name)}\" table:application-data=\"\"{(totals == "both" ? "" : $" table:grand-total=\"{totals}\"")} table:target-range-address=\"{XmlText.Attr(OdsFormulaWriter.Address(place.Sheet.Name, area))}\" table:buttons=\"{XmlText.Attr(string.Join(' ', buttons))}\" table:show-filter-button=\"false\"{(t.Options.AllowDetails ? "" : " table:drill-down-on-double-click=\"false\"")}>"
                + (t.Options.GrandTotalCaption is { Length: > 0 } own ? $"<table:data-pilot-grand-total table:display=\"true\" table:orientation=\"both\" table:display-name=\"{XmlText.Attr(own)}\"/>" : "")
                + $"<table:source-cell-range table:cell-range-address=\"{XmlText.Attr(OdsFormulaWriter.Address(source.Sheet, source.Range))}\"/>{fields}</table:data-pilot-table>";
        }
    }

    /// <summary>The cells of a source: OpenDocument names them, not the table they belong to.</summary>
    private static PivotRangeSource? Range(Workbook book, PivotSource source)
    {
        if (source is PivotRangeSource own) return own;
        if (source is not PivotNamedSource named) return null;
        if (book.Table(named.Name, out var sheet) is { } table && sheet is not null) return new PivotRangeSource(sheet.Name, table.Range with { Bottom = table.Range.Bottom - (table.HasTotals ? 1 : 0) });
        var name = book.Name(named.Name, named.Sheet is { } on ? book.Sheet(on) : null);
        return name is not null && Tokenizer.Tokenize(name.Formula) is [{ Kind: TokenKind.Reference, Ref: { Kind: RefKind.Range, Book: null, Sheet: { } place, LastSheet: null } r }]
            ? new PivotRangeSource(place, CellRange.Between(new CellRef(r.A.Row, r.A.Column), new CellRef(r.B.Row, r.B.Column))) : null;
    }

    private static string DataLayout(string orientation) => $"<table:data-pilot-field table:source-field-name=\"\" table:is-data-layout-field=\"true\" table:orientation=\"{orientation}\" table:used-hierarchy=\"0\" table:function=\"auto\"/>";

    private static string Field(PivotTable t, int field, string orientation, int page = -1)
    {
        var f = t.Fields[field];
        var c = t.Cache.Fields[field];
        var items = new StringBuilder();
        foreach (var i in f.Items)
            if (!i.Missing) items.Append($"<table:data-pilot-member table:name=\"{XmlText.Attr(Word(t, field, i.Item))}\"{(i.Caption is { } own ? $" loext:display-name=\"{XmlText.Attr(own)}\"" : "")} table:display=\"{(i.Hidden ? "false" : "true")}\" table:show-details=\"{(i.Collapsed ? "false" : "true")}\"/>");
        var subtotals = new StringBuilder(f.Subtotals.HasFlag(PivotSubtotals.Automatic) ? "<table:data-pilot-subtotal table:function=\"auto\"/>" : "");
        foreach (var (word, _, subtotal) in Functions)
            if (f.Subtotals.HasFlag(subtotal)) subtotals.Append($"<table:data-pilot-subtotal table:function=\"{word}\"/>");
        var order = f.Sort == PivotSortOrder.Descending ? "descending" : "ascending";
        var sort = f.Sort == PivotSortOrder.Manual ? "<table:data-pilot-sort-info table:sort-mode=\"manual\" table:order=\"ascending\"/>"
            : f.SortValue >= 0 && f.SortValue < t.ValueFields.Count ? $"<table:data-pilot-sort-info table:sort-mode=\"data\" table:data-field=\"{XmlText.Attr(t.ValueFields[f.SortValue].Name)}\" table:order=\"{order}\"/>" : $"<table:data-pilot-sort-info table:sort-mode=\"name\" table:order=\"{order}\"/>";
        var mode = !f.Outline ? "tabular-layout" : f.SubtotalOnTop ? "outline-subtotals-top" : "outline-subtotals-bottom";
        var most = t.Filters.IndexOf(x => x.Field == field && x.Kind == PivotFilterKind.Count) is >= 0 and var at && t.Filters[at] is var filter && filter.ValueField >= 0 && filter.ValueField < t.ValueFields.Count
            ? $"<table:data-pilot-display-info table:enabled=\"true\" table:display-member-mode=\"{(filter.Bottom ? "from-bottom" : "from-top")}\" table:member-count=\"{XmlText.Attr(filter.Value1)}\" table:data-field=\"{XmlText.Attr(t.ValueFields[filter.ValueField].Name)}\"/>" : "";
        return $"<table:data-pilot-field table:source-field-name=\"{XmlText.Attr(c.Name)}\" table:orientation=\"{orientation}\" table:used-hierarchy=\"0\" table:function=\"auto\"{(page >= 0 ? $" table:selected-page=\"{XmlText.Attr(Word(t, field, page))}\"" : "")}>"
            + $"<table:data-pilot-level table:show-empty=\"{(f.ShowEmptyItems ? "true" : "false")}\" calcext:repeat-item-labels=\"{(f.RepeatLabels ? "true" : "false")}\">{(subtotals.Length == 0 ? "" : $"<table:data-pilot-subtotals>{subtotals}</table:data-pilot-subtotals>")}{(items.Length == 0 ? "" : $"<table:data-pilot-members>{items}</table:data-pilot-members>")}{most}{sort}"
            + $"<table:data-pilot-layout-info table:add-empty-lines=\"{(f.BlankLine ? "true" : "false")}\" table:layout-mode=\"{mode}\"/></table:data-pilot-level>{Groups(t, field)}</table:data-pilot-field>";
    }

    /// <summary>What a field of grouped dates or numbers is made of.</summary>
    private static string Groups(PivotTable t, int field)
    {
        static string N(double v) => v.ToString("R", CultureInfo.InvariantCulture);
        switch (t.Cache.Fields[field].Group)
        {
            case PivotNumberGrouping g:
                return $"<table:data-pilot-groups table:source-field-name=\"{XmlText.Attr(t.Cache.Fields[g.Base].Name)}\" table:start=\"{(g.AutoStart ? "auto" : N(g.Start))}\" table:end=\"{(g.AutoEnd ? "auto" : N(g.End))}\" table:step=\"{N(g.Step)}\"/>";
            case PivotDateGrouping g:
            {
                string Day(double v) => DateTime.FromOADate(Math.Clamp(v + (t.Cache.Region.Date1904 ? 1462 : 0), 0, 2958465)).ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture);
                return $"<table:data-pilot-groups table:source-field-name=\"{XmlText.Attr(t.Cache.Fields[g.Base].Name)}\" table:date-start=\"{(g.AutoStart ? "auto" : Day(g.Start))}\" table:date-end=\"{(g.AutoEnd ? "auto" : Day(g.End))}\" table:step=\"{(g.Unit == PivotDateUnits.Days ? g.Days : 0)}\" table:grouped-by=\"{Array.Find(Units, u => u.Unit == g.Unit).Word}\"/>";
            }
            default: return "";
        }
    }

    private static string Value(PivotTable t, PivotValueField v)
    {
        var kind = Array.Find(Kinds, k => k.Kind == v.ShowAs).Word;
        var reference = "";
        if (v.ShowAs != PivotShowAs.Normal && kind is not null)
        {
            var on = v.BaseField >= 0 ? $" table:field-name=\"{XmlText.Attr(t.Cache.Fields[v.BaseField].Name)}\"" : " table:field-name=\"\"";
            var item = v.BaseItem switch { PivotValueField.Previous => " table:member-type=\"previous\"", PivotValueField.Next => " table:member-type=\"next\"", >= 0 when v.BaseField >= 0 && v.BaseItem < t.Cache.Items(v.BaseField).Count => $" table:member-type=\"named\" table:member-name=\"{XmlText.Attr(Word(t, v.BaseField, v.BaseItem))}\"", _ => "" };
            reference = $"<table:data-pilot-field-reference{on}{item} table:type=\"{kind}\"/>";
        }
        return $"<table:data-pilot-field table:source-field-name=\"{XmlText.Attr(t.Cache.Fields[v.Field].Name)}\" loext:display-name=\"{XmlText.Attr(v.Name)}\" table:orientation=\"data\" table:used-hierarchy=\"0\" table:function=\"{Array.Find(Functions, f => f.Function == v.Function).Word}\"><table:data-pilot-level table:show-empty=\"false\"/>{reference}</table:data-pilot-field>";
    }
}
