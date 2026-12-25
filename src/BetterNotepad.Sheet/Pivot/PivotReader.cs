using System.Globalization;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Reading;

namespace BetterNotepad.Sheet.Pivots;

/// <summary>
/// Reads the parts of a pivot table: its definition, the cache behind it and the rows of the cache. Everything is read when somebody asks
/// for it: showing a workbook needs none of this. Damaged parts throw <see cref="InvalidDataException"/>.
/// </summary>
internal static class PivotReader
{
    // ───────────── the cache ─────────────

    public static PivotCache Cache(Workbook w, string part, int id)
    {
        var region = new PivotCulture(w.Culture, w.Date1904);
        var xml = w.PartText(part);
        var e = XmlParser.Parse(xml);
        if (e.Name != "x:pivotCacheDefinition") throw new InvalidDataException("This is no pivot cache.");
        var fields = new List<PivotCacheField>();
        var calculated = new List<PivotCalculatedItem>();
        var column = 0;
        foreach (var f in e.Child("x:cacheFields")?.ChildrenNamed("x:cacheField") ?? [])
        {
            var own = f.Bool("databaseField") != false;
            var shared = f.Child("x:sharedItems");
            var listed = Values(shared, region.Date1904, out var unused);
            var group = Group(f.Child("x:fieldGroup"), fields.Count, region.Date1904, out var groups, out var parent);
            var format = f.Int("numFmtId") ?? 0;
            var item = new PivotCacheField(Utf8Numbers.Unescape(f["name"] ?? ""))
            {
                Formula = f["formula"], NumberFormat = w.FormatCode(format), FormatId = format, Column = own ? column++ : -1, Listed = listed, Unused = group is null ? unused : null, Group = group, Groups = groups, Parent = parent, Content = Content(shared),
            };
            item.SetSource(xml[f.Start..f.End]);
            fields.Add(item);
        }
        for (var i = 0; i < fields.Count; i++)
        {
            if (fields[i].Parent >= fields.Count || fields[i].Parent == i) fields[i] = fields[i] with { Parent = -1 };
            // groups may be made of groups, but in the end a column has to stand behind them
            var at = i;
            for (var steps = 0; fields[at].Group is { } g && (g.Base != at || fields[at].Column < 0); steps++)
            {
                if ((uint)g.Base >= (uint)fields.Count || g.Base == at || fields[at].Groups.Count == 0 || steps > fields.Count) throw new InvalidDataException("A group of a pivot table has no field.");
                at = g.Base;
            }
            if (at != i && fields[at].Column < 0) throw new InvalidDataException("A group of a pivot table has no field.");
        }
        foreach (var c in e.Child("x:calculatedItems")?.ChildrenNamed("x:calculatedItem") ?? [])
        {
            // the item is named by a reference: its field and its place in the list
            if (c.Child("x:pivotArea")?.Child("x:references")?.ChildrenNamed("x:reference").FirstOrDefault(r => r["field"] is not null) is not { } r || r.Child("x:x")?.Int("v") is not { } at || c["formula"] is not { } text) continue;
            var field = c.Int("field") ?? r.Int("field") ?? -1;
            if ((uint)field >= (uint)fields.Count || (uint)at >= (uint)fields[field].Listed.Count) continue;
            var ci = new PivotCalculatedItem(field, at, text);
            ci.SetSource(xml[c.Start..c.End]);
            calculated.Add(ci);
        }
        var records = e["r:id"] is { } rid && w.PartRels(part).FirstOrDefault(r => r.Id == rid) is { External: false } link && w.HasPart(link.Target) ? link.Target : null;
        var cache = new PivotCache
        {
            Id = id, Region = region, Source = Source(e.Child("x:cacheSource"), w, part), Fields = Seq<PivotCacheField>.Of(fields), CalculatedItems = Seq<PivotCalculatedItem>.Of(calculated),
            RecordCount = e.Int("recordCount") ?? 0, RefreshOnOpen = e.Bool("refreshOnLoad") ?? false, SaveRecords = e.Bool("saveData") ?? true, KeepMissingItems = e.Int("missingItemsLimit"),
            SlicerId = uint.TryParse(e.Child("x:extLst")?.Descendant("x14:pivotCacheDefinition")?["pivotCacheId"], out var slicers) ? slicers : 0, Refreshed = e.Double("refreshedDate") is { } day ? SheetDates.FromSerial(day) : Time(e["refreshedDateIso"]),
        };
        if (records is not null) cache = cache with { Rows = new Lazy<PivotRecords?>(() => PivotRecordsReader.Read(w.PartBytes(records), cache.Fields, region.Date1904)) };
        cache.SetSource(xml);
        cache.Written = new PivotCache.WrittenPart(part, cache.ListedFields());
        return cache;
    }

    private static DateTime? Time(string? iso) => DateTime.TryParse(iso, CultureInfo.InvariantCulture, DateTimeStyles.None, out var t) ? t : null;

    private static PivotSource Source(XElem? e, Workbook w, string part)
    {
        switch (e?["type"])
        {
            case "worksheet" when e.Child("x:worksheetSource") is { } s:
                if (s["r:id"] is { } id) return new PivotOutsideSource(PivotRefusal.SourceOutside, w.PartRels(part).FirstOrDefault(r => r.Id == id)?.Target ?? "");
                if (s["name"] is { } name) return new PivotNamedSource(Utf8Numbers.Unescape(name)) { Sheet = s["sheet"] };
                if (s["ref"] is { } at && CellRange.Parse(at) is { } range) return new PivotRangeSource(s["sheet"] ?? "", range);
                return new PivotOutsideSource(PivotRefusal.SourceGone, "");
            case "consolidation": return new PivotOutsideSource(PivotRefusal.SourceConsolidated, "");
            case "external":
                // the data model of the workbook is a connection as well
                var model = w.PartRels(w.MainPart).Any(r => r.Kind == "powerPivotData") || e.Descendants().Any(d => d.Local == "sourceConnection" && d["name"] == "ThisWorkbookDataModel");
                return new PivotOutsideSource(model ? PivotRefusal.DataModel : PivotRefusal.SourceOutside, "");
            default: return new PivotOutsideSource(PivotRefusal.SourceOutside, "");
        }
    }

    /// <summary>The marks of the format; one that is not there has its usual value.</summary>
    private static PivotContent? Content(XElem? s)
    {
        if (s is null) return null;
        var c = PivotContent.None;
        if (s.Bool("containsNumber") == true) c |= PivotContent.Numbers;
        if (s.Bool("containsNumber") == true && s.Bool("containsInteger") != true) c |= PivotContent.Fractions;
        if (s.Bool("containsDate") == true) c |= PivotContent.Dates;
        if (s.Bool("containsBlank") == true) c |= PivotContent.Blanks;
        if (s.Bool("containsString") != false) c |= PivotContent.Texts;
        if (s.Bool("longText") == true) c |= PivotContent.LongTexts;
        return c;
    }

    /// <summary>The listed values of a field or the names of its groups.</summary>
    private static Seq<PivotValue> Values(XElem? e, bool date1904, out bool[]? unused)
    {
        unused = null;
        if (e is null || e.Children.Count == 0) return default;
        var list = new PivotValue[e.Children.Count];
        for (var i = 0; i < list.Length; i++)
        {
            var c = e.Children[i];
            list[i] = Value(c.Name, c["v"], date1904);
            if (c.Bool("u") == true) (unused ??= new bool[list.Length])[i] = true;
        }
        return Seq<PivotValue>.Wrap(list);
    }

    internal static PivotValue Value(string name, string? v, bool date1904) => name switch
    {
        "x:n" => double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out var n) && double.IsFinite(n) ? PivotValue.Of(n) : default,
        "x:s" => PivotValue.Of(Utf8Numbers.Unescape(v ?? "")),
        "x:d" => Time(v) is { } t ? PivotValue.Date(SheetDates.ToSerial(t, date1904)) : default,
        "x:b" => PivotValue.Of(XElem.ParseBool(v) ?? false),
        "x:e" => PivotValue.Of(CellValue.ParseError(v ?? "") ?? CellError.NA),
        _ => default,
    };

    private static PivotGrouping? Group(XElem? e, int field, bool date1904, out Seq<PivotValue> items, out int parent)
    {
        items = default;
        parent = e?.Int("par") ?? -1;
        if (e is null) return null;
        var of = e.Int("base") ?? field;
        items = Values(e.Child("x:groupItems"), date1904, out _);
        if (e.Child("x:rangePr") is { } r)
        {
            bool start = r.Bool("autoStart") ?? true, end = r.Bool("autoEnd") ?? true;
            var step = r.Double("groupInterval") ?? 1;
            var unit = r["groupBy"] switch
            {
                "seconds" => PivotDateUnits.Seconds, "minutes" => PivotDateUnits.Minutes, "hours" => PivotDateUnits.Hours, "days" => PivotDateUnits.Days, "months" => PivotDateUnits.Months, "quarters" => PivotDateUnits.Quarters,
                "years" => PivotDateUnits.Years, _ => PivotDateUnits.None,
            };
            return unit == PivotDateUnits.None ? new PivotNumberGrouping(of, r.Double("startNum") ?? 0, r.Double("endNum") ?? 0, step) { AutoStart = start, AutoEnd = end }
                : new PivotDateGrouping(of, unit, Day("startDate"), Day("endDate")) { AutoStart = start, AutoEnd = end, Days = unit == PivotDateUnits.Days ? Math.Max(1, (int)Math.Min(step, 32767)) : 1 };

            double Day(string name) => Time(r[name]) is { } t ? SheetDates.ToSerial(t, date1904) : 0;
        }
        return e.Child("x:discretePr") is { } d ? new PivotItemGrouping(of, Seq<int>.Wrap([.. d.ChildrenNamed("x:x").Select(x => x.Int("v") ?? 0)])) : null;
    }

    // ───────────── the definition ─────────────

    public static PivotTable Table(Workbook w, string xml, PivotCache cache, int key)
    {
        var e = XmlParser.Parse(xml);
        if (e.Name != "x:pivotTableDefinition") throw new InvalidDataException("This is no pivot table.");
        var elements = (e.Child("x:pivotFields")?.ChildrenNamed("x:pivotField") ?? []).ToArray();
        if (elements.Length != cache.Fields.Count) throw new InvalidDataException("The fields of the pivot table are not those of its data.");
        var fields = Array.ConvertAll(elements, f => Field(w, f));
        for (var i = 0; i < fields.Length; i++)
        {
            if (elements[i].Child("x:autoSortScope")?.Child("x:pivotArea")?.Child("x:references") is { } sort)
            {
                var at = new List<PivotCoordinate>();
                foreach (var r in sort.ChildrenNamed("x:reference"))
                {
                    if (r.Child("x:x")?.Int("v") is not { } v) continue;
                    if (r["field"] is "4294967294" or "-2") fields[i] = fields[i] with { SortValue = v };
                    else if (r.Int("field") is { } of && Item(of, v) is >= 0 and var item) at.Add(new PivotCoordinate(of, item));
                }
                fields[i] = fields[i] with { SortAt = Seq<PivotCoordinate>.Of(at) };
            }
            fields[i].SetSource(xml[elements[i].Start..elements[i].End]);
        }
        var values = new List<PivotValueField>();
        foreach (var d in e.Child("x:dataFields")?.ChildrenNamed("x:dataField") ?? [])
        {
            var of = Known(d.Int("fld"));
            int baseField = d.Int("baseField") ?? -1, baseItem = d.Int("baseItem") ?? PivotValueField.Previous;
            var format = d.Int("numFmtId");
            var v = new PivotValueField(of, Utf8Numbers.Unescape(d["name"] ?? cache.Fields[of].Name))
            {
                Function = Function(d["subtotal"]), ShowAs = ShowAs(d["showDataAs"], d.Child("x:extLst")?.Descendant("x14:dataField")?["pivotShowAs"]), BaseField = baseField,
                BaseItem = baseItem is PivotValueField.Previous or PivotValueField.Next ? baseItem : Item(baseField, baseItem), NumberFormat = format is null ? null : w.FormatCode(format.Value), FormatId = format,
            };
            v.SetSource(xml[d.Start..d.End]);
            values.Add(v);
        }
        var filters = new List<PivotFilter>();
        foreach (var f in e.Child("x:filters")?.ChildrenNamed("x:filter") ?? [])
            if (Filter(f) is { } filter && (uint)filter.Field < (uint)fields.Length)
            {
                filter.SetSource(xml[f.Start..f.End]);
                filters.Add(filter);
            }
        var pages = new List<PivotPageField>();
        foreach (var p in e.Child("x:pageFields")?.ChildrenNamed("x:pageField") ?? [])
            if (Known(p.Int("fld")) is var of) pages.Add(new PivotPageField(of, p.Int("item") is { } at ? Item(of, at) : -1));
        var style = e.Child("x:pivotTableStyleInfo");
        var t = new PivotTable(Utf8Numbers.Unescape(e["name"] ?? ""))
        {
            Key = key, Cache = cache, Fields = Seq<PivotField>.Wrap(fields), RowFields = Axis("x:rowFields"), ColumnFields = Axis("x:colFields"), PageFields = Seq<PivotPageField>.Of(pages), ValueFields = Seq<PivotValueField>.Of(values),
            Marks = PivotMark.Read(e, xml, values, Item, fields.Length),
            Filters = Seq<PivotFilter>.Of(filters), Options = Options(e, cache.Words), Form = e.Bool("compact") == false ? e.Bool("outline") == true ? PivotForm.Outline : PivotForm.Tabular : PivotForm.Compact, OutlineNew = e.Bool("outline") ?? false, OutlineValues = e.Bool("outlineData") ?? false, CompactValues = e.Bool("compactData") ?? true,
            Style = new PivotStyle(style?["name"]) { RowHeaders = style?.Bool("showRowHeaders") ?? false, ColumnHeaders = style?.Bool("showColHeaders") ?? false, RowStripes = style?.Bool("showRowStripes") ?? false, ColumnStripes = style?.Bool("showColStripes") ?? false },
        };
        t.SetSource(xml);
        return t;

        // places in the lists of items → numbers of the cache
        int Item(int field, int at) => (uint)field < (uint)fields.Length && (uint)at < (uint)fields[field].Items.Count ? fields[field].Items[at].Item : -1;

        int Known(int? field) => field is { } f && (uint)f < (uint)fields.Length ? f : throw new InvalidDataException("A field of the pivot table does not exist.");

        Seq<int> Axis(string list) => Seq<int>.Of((e.Child(list)?.ChildrenNamed("x:field") ?? []).Select(x => x.Int("x") is PivotTable.Values ? PivotTable.Values : Known(x.Int("x"))));
    }

    /// <summary>Subtotals with a function of their own: the mark at the field, the type of the item, the function.</summary>
    internal static readonly (string Mark, string Item, PivotSubtotals Subtotal, PivotFunction Function)[] Subtotals =
    [
        ("sumSubtotal", "sum", PivotSubtotals.Sum, PivotFunction.Sum), ("countASubtotal", "countA", PivotSubtotals.Count, PivotFunction.Count), ("avgSubtotal", "avg", PivotSubtotals.Average, PivotFunction.Average),
        ("maxSubtotal", "max", PivotSubtotals.Max, PivotFunction.Max), ("minSubtotal", "min", PivotSubtotals.Min, PivotFunction.Min), ("productSubtotal", "product", PivotSubtotals.Product, PivotFunction.Product),
        ("countSubtotal", "count", PivotSubtotals.CountNumbers, PivotFunction.CountNumbers), ("stdDevSubtotal", "stdDev", PivotSubtotals.StdDev, PivotFunction.StdDev), ("stdDevPSubtotal", "stdDevP", PivotSubtotals.StdDevP, PivotFunction.StdDevP),
        ("varSubtotal", "var", PivotSubtotals.Var, PivotFunction.Var), ("varPSubtotal", "varP", PivotSubtotals.VarP, PivotFunction.VarP),
    ];

    private static PivotField Field(Workbook w, XElem f)
    {
        var subtotals = PivotSubtotals.None;
        foreach (var s in Subtotals)
            if (f.Bool(s.Mark) == true) subtotals |= s.Subtotal;
        if (subtotals == PivotSubtotals.None && f.Bool("defaultSubtotal") != false) subtotals = PivotSubtotals.Automatic;
        var format = f.Int("numFmtId");
        return new PivotField
        {
            Caption = f["name"] is { } n ? Utf8Numbers.Unescape(n) : null, Axis = f["axis"] switch { "axisRow" => PivotAxis.Row, "axisCol" => PivotAxis.Column, "axisPage" => PivotAxis.Page, _ => PivotAxis.None },
            Items = Seq<PivotItem>.Of((f.Child("x:items")?.ChildrenNamed("x:item") ?? []).Where(i => i["t"] is null or "data" && i.Int("x") is not null)
                .Select(i => new PivotItem(i.Int("x") ?? 0) { Hidden = i.Bool("h") ?? false, Collapsed = i.Bool("sd") == false, Missing = i.Bool("m") ?? false, Caption = i["n"] is { } c ? Utf8Numbers.Unescape(c) : null })),
            Sort = f["sortType"] switch { "ascending" => PivotSortOrder.Ascending, "descending" => PivotSortOrder.Descending, _ => PivotSortOrder.Manual },
            Subtotals = subtotals, SubtotalCaption = f["subtotalCaption"] is { } sc ? Utf8Numbers.Unescape(sc) : null, Compact = f.Bool("compact") ?? true, Outline = f.Bool("outline") ?? true, SubtotalOnTop = f.Bool("subtotalTop") ?? true,
            BlankLine = f.Bool("insertBlankRow") ?? false, PageBreak = f.Bool("insertPageBreak") ?? false, RepeatLabels = f.Child("x:extLst")?.Descendant("x14:pivotField")?.Bool("fillDownLabels") ?? false, ShowEmptyItems = f.Bool("showAll") ?? true,
            ShowNewItems = f.Bool("includeNewItemsInFilter") ?? false, SeveralPageItems = f.Bool("multipleItemSelectionAllowed") ?? false, ShowButton = f.Bool("showDropDowns") ?? true, NumberFormat = format is null ? null : w.FormatCode(format.Value), FormatId = format,
        };
    }

    private static PivotOptions Options(XElem e, PivotWords words)
    {
        var more = e.Child("x:extLst")?.Descendant("x14:pivotTableDefinition");
        return new PivotOptions
        {
            RowGrandTotals = e.Bool("colGrandTotals") ?? true, ColumnGrandTotals = e.Bool("rowGrandTotals") ?? true, GrandTotalCaption = T("grandTotalCaption"), RowCaption = T("rowHeaderCaption"), ColumnCaption = T("colHeaderCaption"), ValuesCaption = T("dataCaption") is { } data && data != words.Values ? data : null,
            EmptyText = T("missingCaption"), ShowEmptyText = e.Bool("showMissing") ?? true, ErrorText = T("errorCaption"), ShowErrorText = e.Bool("showError") ?? false,
            // the file counts from the usual indent: 0 = one step, 127 = none
            Indent = e.Int("indent") switch { null => 1, 127 => 0, var i => Math.Clamp(i.Value + 1, 0, 127) },
            MergeLabels = e.Bool("mergeItem") ?? false, PageOverThenDown = e.Bool("pageOverThenDown") ?? false, PageWrap = Math.Max(0, e.Int("pageWrap") ?? 0), FitColumns = e.Bool("useAutoFormatting") ?? false, KeepFormats = e.Bool("preserveFormatting") ?? true,
            SeveralFilters = e.Bool("multipleFieldFilters") ?? true, ShowButtons = e.Bool("showDrill") ?? true, ShowHeaders = e.Bool("showHeaders") ?? true, ClassicForm = e.Bool("gridDropZones") ?? false, ShowValuesRow = more?.Bool("hideValuesRow") != true,
            ShowEmptyRows = e.Bool("showEmptyRow") ?? false, ShowEmptyColumns = e.Bool("showEmptyCol") ?? false, SortByCustomLists = e.Bool("customListSort") ?? true, SortFieldList = e.Bool("fieldListSortAscending") ?? false,
            AllowDetails = e.Bool("enableDrill") ?? true, PrintButtons = e.Bool("printDrill") ?? false, RepeatLabelsOnPages = e.Bool("itemPrintTitles") ?? false, PrintTitles = e.Bool("fieldPrintTitles") ?? false, AltTitle = more?["altText"], AltText = more?["altTextSummary"],
        };

        string? T(string name) => e[name] is { } s ? Utf8Numbers.Unescape(s) : null;
    }

    private static PivotFunction Function(string? s) => s switch
    {
        "count" => PivotFunction.Count, "average" => PivotFunction.Average, "max" => PivotFunction.Max, "min" => PivotFunction.Min, "product" => PivotFunction.Product, "countNums" => PivotFunction.CountNumbers,
        "stdDev" => PivotFunction.StdDev, "stdDevp" => PivotFunction.StdDevP, "var" => PivotFunction.Var, "varp" => PivotFunction.VarP, _ => PivotFunction.Sum,
    };

    private static PivotShowAs ShowAs(string? old, string? more) => more switch
    {
        "percentOfParent" => PivotShowAs.PercentOfParent, "percentOfParentRow" => PivotShowAs.PercentOfParentRow, "percentOfParentCol" => PivotShowAs.PercentOfParentColumn, "percentOfRunningTotal" => PivotShowAs.PercentRunningTotal,
        "rankAscending" => PivotShowAs.RankAscending, "rankDescending" => PivotShowAs.RankDescending,
        _ => old switch
        {
            "difference" => PivotShowAs.Difference, "percent" => PivotShowAs.PercentOf, "percentDiff" => PivotShowAs.PercentDifference, "runTotal" => PivotShowAs.RunningTotal, "percentOfRow" => PivotShowAs.PercentOfRow,
            "percentOfCol" => PivotShowAs.PercentOfColumn, "percentOfTotal" => PivotShowAs.PercentOfGrandTotal, "index" => PivotShowAs.Index, _ => PivotShowAs.Normal,
        },
    };

    private static PivotFilter? Filter(XElem f)
    {
        if (f.Int("fld") is not { } field || f["type"] is not { } type || !Enum.TryParse<PivotFilterKind>(type, true, out var kind)) return null;
        var top = f.Descendant("x:top10");
        var custom = f.Descendants().Where(d => d.Name == "x:customFilter").ToArray();
        string? first = f["stringValue1"], second = f["stringValue2"];
        var filter = new PivotFilter(field, kind) { ValueField = f.Int("iMeasureFld") ?? -1, Bottom = top?.Bool("top") == false, Timeline = f["name"] };
        if (top is not null) return filter with { Value1 = top["val"] ?? "" };
        if (filter.IsLabel) return filter with { Value1 = Utf8Numbers.Unescape(first ?? ""), Value2 = second is null ? null : Utf8Numbers.Unescape(second) };
        return filter with { Value1 = custom.Length > 0 ? custom[0]["val"] ?? "" : first ?? "", Value2 = custom.Length > 1 ? custom[1]["val"] : second };
    }

    // ───────────── rows and columns as they stand in the file ─────────────

    /// <summary>What each row (or column) of the saved report is, from its rowItems (colItems).</summary>
    public static List<PivotLine> Lines(XElem? items, Seq<int> axis, PivotTable t)
    {
        var list = new List<PivotLine>();
        var path = new int[Math.Max(1, axis.Count)];
        var before = 0;
        foreach (var i in items?.ChildrenNamed("x:i") ?? [])
        {
            var repeats = Math.Clamp(i.Int("r") ?? 0, 0, axis.Count);
            var depth = repeats;
            // under a folded item the fields between it and the values are left out
            for (var k = before; k < repeats; k++) path[k] = -1;
            foreach (var x in i.ChildrenNamed("x:x"))
                if (depth < axis.Count) path[depth++] = x.Int("v") ?? 0;
            before = depth;
            var value = i.Int("i") ?? 0;
            var kind = i["t"] switch { null or "data" => PivotLineKind.Item, "grand" => PivotLineKind.GrandTotal, "blank" => PivotLineKind.Blank, _ => PivotLineKind.Subtotal };
            var coordinates = new List<PivotCoordinate>();
            if (kind != PivotLineKind.GrandTotal)
                for (var k = 0; k < depth; k++)
                    if (axis[k] == PivotTable.Values) value = path[k];
                    else coordinates.Add(new PivotCoordinate(axis[k], (uint)path[k] < (uint)t.Fields[axis[k]].Items.Count ? t.Fields[axis[k]].Items[path[k]].Item : -1));
            if (kind == PivotLineKind.Item && depth < axis.Count && !(depth > 0 && axis[depth - 1] != PivotTable.Values && t.Fields[axis[depth - 1]].Items is var all && all.IndexOf(p => p.Item == coordinates[^1].Item && p.Collapsed) >= 0)) kind = PivotLineKind.Heading;
            var type = i["t"];
            list.Add(new PivotLine(kind)
            {
                Items = Seq<PivotCoordinate>.Of(coordinates), Level = kind == PivotLineKind.GrandTotal ? 0 : Math.Max(0, depth - 1), Repeats = repeats, Value = t.ValueFields.Count == 0 ? -1 : Math.Clamp(value, 0, t.ValueFields.Count - 1),
                Function = kind == PivotLineKind.Heading && coordinates.Count > 0 && axis[Math.Max(0, depth - 1)] is >= 0 and var of && t.Fields[of].SubtotalOnTop && !((IEnumerable<int>)axis).Skip(depth).Contains(PivotTable.Values) ? PivotSubtotalsOf.Single(t.Fields[of].Subtotals)?.Function
                    : kind == PivotLineKind.Subtotal && Array.FindIndex(Subtotals, s => s.Item == type) is >= 0 and var at ? Subtotals[at].Function : null,
            });
        }
        return list;
    }
}
