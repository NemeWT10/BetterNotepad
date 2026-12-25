using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Reading;
using BetterNotepad.Sheet.Writing;

namespace BetterNotepad.Sheet.Pivots;

/// <summary>Writes a pivotTableDefinition. Attributes and elements of the file this program does not know stay.</summary>
internal static class PivotTableWriter
{
    private const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n", X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

    private static readonly string[] Written =
        ["x:location", "x:pivotFields", "x:rowFields", "x:rowItems", "x:colFields", "x:colItems", "x:pageFields", "x:dataFields", "x:formats", "x:conditionalFormats", "x:chartFormats", "x:pivotHierarchies", "x:pivotTableStyleInfo", "x:filters", "x:rowHierarchiesUsage", "x:colHierarchiesUsage", "x:extLst"];

    public static string Definition(PivotTable t, PivotLines lines, CellRange place, Func<string, int, int> formatId)
    {
        var origin = t.OriginXml;
        var root = origin is null ? null : XmlParser.Parse(origin);
        var p = root is null ? "" : StylesWriter.Prefix(origin!, root);
        var o = t.Options;
        var tag = root is null ? new StartTag("pivotTableDefinition").Set("xmlns", Namespaces.X) : StartTag.Parse(origin![root.Start..root.ContentStart]);
        var valuesInRows = t.RowFields.IndexOf(f => f == PivotTable.Values);
        var valuesInColumns = t.ColumnFields.IndexOf(f => f == PivotTable.Values);
        int? position = valuesInRows >= 0 ? valuesInRows == t.RowFields.Count - 1 ? null : valuesInRows : valuesInColumns < 0 || valuesInColumns == t.ColumnFields.Count - 1 ? null : valuesInColumns;
        tag.Set("name", Utf8Numbers.Escape(t.Name)).Set("cacheId", t.Cache.Id).Flag("dataOnRows", valuesInRows >= 0).Set("dataPosition", position);
        if (root is null) tag.Set("applyNumberFormats", "0").Set("applyBorderFormats", "0").Set("applyFontFormats", "0").Set("applyPatternFormats", "0").Set("applyAlignmentFormats", "0").Set("applyWidthHeightFormats", "1");
        tag.Set("dataCaption", T(o.ValuesCaption ?? t.Cache.Words.Values)).Set("grandTotalCaption", T(o.GrandTotalCaption)).Set("errorCaption", T(o.ErrorText)).Flag("showError", o.ShowErrorText).Set("missingCaption", T(o.EmptyText)).Flag("showMissing", o.ShowEmptyText, true);
        if (root is null || t.Cache.WasRefreshed) tag.Set("updatedVersion", 8);
        if (root is null) tag.Set("minRefreshableVersion", 3);
        tag.Flag("showDrill", o.ShowButtons, true).Flag("printDrill", o.PrintButtons).Flag("enableDrill", o.AllowDetails, true).Flag("preserveFormatting", o.KeepFormats, true).Flag("useAutoFormatting", o.FitColumns).Set("pageWrap", o.PageWrap == 0 ? null : o.PageWrap)
            .Flag("pageOverThenDown", o.PageOverThenDown).Flag("rowGrandTotals", o.ColumnGrandTotals, true).Flag("colGrandTotals", o.RowGrandTotals, true).Flag("fieldPrintTitles", o.PrintTitles).Flag("itemPrintTitles", o.RepeatLabelsOnPages).Flag("mergeItem", o.MergeLabels);
        if (root is null) tag.Set("createdVersion", 8);
        tag.Set("indent", o.Indent == 0 ? 127 : o.Indent - 1).Flag("showEmptyRow", o.ShowEmptyRows).Flag("showEmptyCol", o.ShowEmptyColumns).Flag("showHeaders", o.ShowHeaders, true)
            .Flag("compact", t.Form == PivotForm.Compact, true).Flag("outline", t.OutlineNew).Flag("outlineData", t.OutlineValues).Flag("compactData", t.CompactValues, true)
            .Flag("gridDropZones", o.ClassicForm).Flag("multipleFieldFilters", o.SeveralFilters, true).Set("rowHeaderCaption", T(o.RowCaption)).Set("colHeaderCaption", T(o.ColumnCaption)).Flag("fieldListSortAscending", o.SortFieldList).Flag("customListSort", o.SortByCustomLists, true);

        var parts = new Dictionary<string, string>
        {
            ["x:location"] = new StartTag(p + "location").Set("ref", place.ToString()).Set("firstHeaderRow", lines.FirstHeaderRow).Set("firstDataRow", lines.HeaderRows).Set("firstDataCol", lines.LabelColumns)
                .Set("rowPageCount", lines.PageRows == 0 ? null : lines.PageRows).Set("colPageCount", lines.PageRows == 0 ? null : lines.PageColumns).Write(true),
            ["x:pivotFields"] = $"<{p}pivotFields count=\"{t.Fields.Count}\">{string.Concat(Enumerable.Range(0, t.Fields.Count).Select(i => Field(t, i, p, formatId)))}</{p}pivotFields>",
            ["x:rowFields"] = Axis(t.RowFields, p + "rowFields", p), ["x:colFields"] = Axis(t.ColumnFields, p + "colFields", p),
            ["x:rowItems"] = Lines(t, t.RowFields, lines.Rows, p + "rowItems", p), ["x:colItems"] = Lines(t, t.ColumnFields, lines.Columns, p + "colItems", p),
            ["x:pageFields"] = t.PageFields.Count == 0 ? "" : $"<{p}pageFields count=\"{t.PageFields.Count}\">{string.Concat(((IEnumerable<PivotPageField>)t.PageFields).Select(f => new StartTag(p + "pageField").Set("fld", f.Field).Set("item", f.Item < 0 ? null : Place(t, f.Field, f.Item)).Set("hier", "-1").Write(true)))}</{p}pageFields>",
            ["x:dataFields"] = t.ValueFields.Count == 0 ? "" : $"<{p}dataFields count=\"{t.ValueFields.Count}\">{string.Concat(((IEnumerable<PivotValueField>)t.ValueFields).Select(v => Value(t, v, p, formatId)))}</{p}dataFields>",
            ["x:pivotTableStyleInfo"] = new StartTag(p + "pivotTableStyleInfo").Set("name", t.Style.Name).Set("showRowHeaders", t.Style.RowHeaders ? 1 : 0).Set("showColHeaders", t.Style.ColumnHeaders ? 1 : 0).Set("showRowStripes", t.Style.RowStripes ? 1 : 0)
                .Set("showColStripes", t.Style.ColumnStripes ? 1 : 0).Set("showLastColumn", root?.Child("x:pivotTableStyleInfo")?["showLastColumn"] ?? "1").Write(true),
            ["x:filters"] = Filters(t, p),
            ["x:extLst"] = Extensions(t, root, origin, p),
        };
        foreach (var list in PivotMark.Lists)
        {
            var marks = ((IEnumerable<PivotMark>)t.Marks).Where(m => m.List == list).Select(m => m.Write(t)).OfType<string>().ToArray();
            parts[list] = marks.Length == 0 ? "" : $"<{p}{list[2..]} count=\"{marks.Length}\">{string.Concat(marks)}</{p}{list[2..]}>";
        }
        var sb = new StringBuilder(Head).Append(tag.Write(false));
        foreach (var name in Written)
            if (parts.TryGetValue(name, out var xml)) sb.Append(xml);
            else if (root?.Child(name) is { } e) sb.Append(origin, e.Start, e.End - e.Start);
        return sb.Append(tag.End).ToString();
    }

    /// <summary>Stands in lines that sum up an item of an inner field over all outer ones.</summary>
    private const int AnyItem = 1048832;

    private static string? T(string? s) => s is null ? null : Utf8Numbers.Escape(s);

    private static string Axis(Seq<int> fields, string list, string p) => fields.Count == 0 ? "" : $"<{list} count=\"{fields.Count}\">{string.Concat(((IEnumerable<int>)fields).Select(f => $"<{p}field x=\"{f}\"/>"))}</{list}>";

    /// <summary>The place of an item in the list of its field.</summary>
    private static int Place(PivotTable t, int field, int item) => Math.Max(0, t.Fields[field].IndexOf(item));

    // ───────────── fields ─────────────

    private static string Field(PivotTable t, int i, string p, Func<string, int, int> formatId)
    {
        var f = t.Fields[i];
        var slice = f.OriginXml is { } xml ? new PivotSlice(xml) : default;
        var (origin, old) = (slice.Text, slice.Element);
        var tag = old is null ? new StartTag(p + "pivotField") : slice.Tag;
        var value = t.IsValue(i);
        tag.Set("name", T(f.Caption)).Set("axis", f.Axis switch { PivotAxis.Row => "axisRow", PivotAxis.Column => "axisCol", PivotAxis.Page => "axisPage", _ => null }).Flag("dataField", value).Set("subtotalCaption", T(f.SubtotalCaption))
            .Flag("showDropDowns", f.ShowButton, true).Flag("compact", f.Compact, true).Set("numFmtId", f.NumberFormat is null || (f.NumberFormat == "General" && f.FormatId is null) ? null : formatId(f.NumberFormat, f.FormatId ?? 0)).Flag("outline", f.Outline, true)
            .Flag("subtotalTop", f.SubtotalOnTop, true).Flag("multipleItemSelectionAllowed", f.SeveralPageItems).Flag("showAll", f.ShowEmptyItems, true).Flag("insertBlankRow", f.BlankLine).Flag("insertPageBreak", f.PageBreak).Flag("includeNewItemsInFilter", f.ShowNewItems)
            .Set("sortType", f.Sort switch { PivotSortOrder.Ascending => "ascending", PivotSortOrder.Descending => "descending", _ => null }).Flag("defaultSubtotal", f.Subtotals != PivotSubtotals.None, true);
        if (t.Cache.Fields[i].IsCalculated) tag.Set("dragToRow", "0").Set("dragToCol", "0").Set("dragToPage", "0");
        foreach (var (mark, _, subtotal, _) in PivotReader.Subtotals) tag.Flag(mark, f.Subtotals.HasFlag(subtotal));
        var sb = new StringBuilder();
        if (f.Items.Count > 0)
        {
            var totals = f.Subtotals == PivotSubtotals.Automatic ? ["default"] : PivotReader.Subtotals.Where(s => f.Subtotals.HasFlag(s.Subtotal)).Select(s => s.Item).ToArray();
            sb.Append($"<{p}items count=\"{f.Items.Count + totals.Length}\">");
            foreach (var item in f.Items)
                sb.Append(new StartTag(p + "item").Set("n", T(item.Caption)).Flag("h", item.Hidden).Flag("sd", !item.Collapsed, true).Flag("f", t.Cache.CalculatedItems.IndexOf(c => c.Field == i && c.Item == item.Item) >= 0).Flag("m", item.Missing).Set("x", item.Item).Write(true));
            foreach (var kind in totals) sb.Append($"<{p}item t=\"{kind}\"/>");
            sb.Append($"</{p}items>");
        }
        if (f.SortValue >= 0 && f.Sort != PivotSortOrder.Manual)
        {
            sb.Append($"<{p}autoSortScope><{p}pivotArea dataOnly=\"0\" outline=\"0\" fieldPosition=\"0\"><{p}references count=\"{f.SortAt.Count + 1}\"><{p}reference field=\"4294967294\" count=\"1\" selected=\"0\"><{p}x v=\"{f.SortValue}\"/></{p}reference>");
            foreach (var at in f.SortAt) sb.Append($"<{p}reference field=\"{at.Field}\" count=\"1\" selected=\"0\"><{p}x v=\"{Place(t, at.Field, at.Item)}\"/></{p}reference>");
            sb.Append($"</{p}references></{p}pivotArea></{p}autoSortScope>");
        }
        var more = "";
        if (old is not null)
            foreach (var e in old.Children)
                if (e.Name == "x:extLst") more = Without(origin!, e, "x14:pivotField");
                else if (e.Name is not ("x:items" or "x:autoSortScope")) sb.Append(origin, e.Start, e.End - e.Start);
        if (f.RepeatLabels) more += $"<{p}ext uri=\"{{2946ED86-A175-432a-8AC1-64E0C546D7DE}}\" xmlns:x14=\"{X14}\"><x14:pivotField fillDownLabels=\"1\"/></{p}ext>";
        if (more.Length > 0) sb.Append($"<{p}extLst>{more}</{p}extLst>");
        return sb.Length == 0 ? tag.Write(true) : tag.Write(false) + sb + tag.End;
    }

    /// <summary>The extensions of a list but the one that holds an element.</summary>
    private static string Without(string xml, XElem list, string element) => string.Concat(list.Children.Where(x => x.Children.All(c => c.Name != element)).Select(x => xml[x.Start..x.End]));

    // ───────────── lines ─────────────

    private static string Lines(PivotTable t, Seq<int> axis, IReadOnlyList<PivotLine> lines, string list, string p)
    {
        if (lines.Count == 0) return "";
        var sb = new StringBuilder($"<{list} count=\"{lines.Count}\">");
        foreach (var l in lines)
        {
            var type = l.Kind switch
            {
                PivotLineKind.GrandTotal => "grand", PivotLineKind.Blank => "blank", PivotLineKind.Subtotal => l.Function is { } f ? Array.Find(PivotReader.Subtotals, s => s.Function == f).Item : "default", _ => null,
            };
            sb.Append($"<{p}i");
            if (type is not null) sb.Append($" t=\"{type}\"");
            if (l.Repeats > 0) sb.Append($" r=\"{l.Repeats}\"");
            if (l.Value > 0) sb.Append($" i=\"{l.Value}\"");
            var path = l.Path(axis);
            if (l.Kind == PivotLineKind.GrandTotal) sb.Append($"><{p}x/></{p}i>");
            else if (path.Count <= l.Repeats) sb.Append("/>");
            else
            {
                sb.Append('>');
                for (var k = l.Repeats; k < path.Count; k++)
                {
                    var v = path[k].Field == PivotTable.Values ? path[k].Item : path[k].Item < 0 ? AnyItem : Place(t, path[k].Field, path[k].Item);
                    sb.Append(v == 0 ? $"<{p}x/>" : $"<{p}x v=\"{v}\"/>");
                }
                sb.Append($"</{p}i>");
            }
        }
        return sb.Append($"</{list}>").ToString();
    }

    // ───────────── values and filters ─────────────

    private static string Value(PivotTable t, PivotValueField v, string p, Func<string, int, int> formatId)
    {
        if (v.SourceXml is { } same && v.BaseItem < 0) return same;
        var slice = v.OriginXml is { } xml ? new PivotSlice(xml) : default;
        var (origin, old) = (slice.Text, slice.Element);
        var tag = old is null ? new StartTag(p + "dataField") : slice.Tag;
        var (show, later) = v.ShowAs switch
        {
            PivotShowAs.Difference => ("difference", null), PivotShowAs.PercentOf => ("percent", null), PivotShowAs.PercentDifference => ("percentDiff", null), PivotShowAs.RunningTotal => ("runTotal", null), PivotShowAs.PercentOfRow => ("percentOfRow", null),
            PivotShowAs.PercentOfColumn => ("percentOfCol", null), PivotShowAs.PercentOfGrandTotal => ("percentOfTotal", null), PivotShowAs.Index => ("index", null), PivotShowAs.PercentOfParent => (null, "percentOfParent"),
            PivotShowAs.PercentOfParentRow => (null, "percentOfParentRow"), PivotShowAs.PercentOfParentColumn => (null, "percentOfParentCol"), PivotShowAs.PercentRunningTotal => (null, "percentOfRunningTotal"),
            PivotShowAs.RankAscending => (null, "rankAscending"), PivotShowAs.RankDescending => (null, "rankDescending"), _ => ((string?)null, (string?)null),
        };
        var item = v.BaseItem is PivotValueField.Previous or PivotValueField.Next ? v.BaseItem : v.BaseItem < 0 || (uint)v.BaseField >= (uint)t.Fields.Count ? 0 : Place(t, v.BaseField, v.BaseItem);
        tag.Set("name", Utf8Numbers.Escape(v.Name)).Set("fld", v.Field).Set("subtotal", v.Function switch
        {
            PivotFunction.Sum => null, PivotFunction.CountNumbers => "countNums", PivotFunction.StdDev => "stdDev", PivotFunction.StdDevP => "stdDevp", PivotFunction.Var => "var", PivotFunction.VarP => "varp", _ => v.Function.ToString().ToLowerInvariant(),
        }).Set("showDataAs", show).Set("baseField", Math.Max(0, v.BaseField)).Set("baseItem", item).Set("numFmtId", v.NumberFormat is null ? null : formatId(v.NumberFormat, v.FormatId ?? 0));
        var more = old?.Child("x:extLst") is { } e ? Without(origin!, e, "x14:dataField") : "";
        if (later is not null) more = $"<{p}ext uri=\"{{E15A36E0-9728-4e99-A89B-3F7291B0FE68}}\" xmlns:x14=\"{X14}\"><x14:dataField pivotShowAs=\"{later}\"/></{p}ext>" + more;
        return more.Length == 0 ? tag.Write(true) : tag.Write(false) + $"<{p}extLst>{more}</{p}extLst>" + tag.End;
    }

    private static string Filters(PivotTable t, string p)
    {
        if (t.Filters.Count == 0) return "";
        var sb = new StringBuilder($"<{p}filters count=\"{t.Filters.Count}\">");
        var id = ((IEnumerable<PivotFilter>)t.Filters).Select(f => f.OriginXml is { } o && f.SourceXml is not null ? new PivotSlice(o).Element.Int("id") ?? 0 : 0).DefaultIfEmpty(0).Max();
        foreach (var f in t.Filters) sb.Append(f.SourceXml ?? Filter(f, ++id, p));
        return sb.Append($"</{p}filters>").ToString();
    }

    private static string Filter(PivotFilter f, int id, string p)
    {
        var name = f.Kind.ToString();
        if (name[0] is not ('Q' or 'M') || name.Length > 3) name = char.ToLowerInvariant(name[0]) + name[1..];
        var tag = new StartTag(p + "filter").Set("fld", f.Field).Set("type", name).Set("evalOrder", "-1").Set("id", id).Set("name", f.Timeline);
        if (f.IsValue) tag.Set("iMeasureFld", f.ValueField);
        if (f.IsLabel) tag.Set("stringValue1", Utf8Numbers.Escape(f.Value1)).Set("stringValue2", f.Value2 is null ? null : Utf8Numbers.Escape(f.Value2));
        return tag.Write(false) + $"<{p}autoFilter ref=\"A1\"><{p}filterColumn colId=\"0\">{Criteria(f, p)}</{p}filterColumn></{p}autoFilter>"
            + (f.Timeline is null ? "" : $"<{p}extLst><{p}ext uri=\"{{0605FD5F-26C8-4aeb-8148-2DB25E43C511}}\" xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\"><x15:pivotFilter useWholeDay=\"1\"/></{p}ext></{p}extLst>") + tag.End;
    }

    private static string Criteria(PivotFilter f, string p)
    {
        if (f.IsTop) return new StartTag(p + "top10").Flag("top", !f.Bottom, true).Flag("percent", f.Kind == PivotFilterKind.Percent).Set("val", f.Value1).Set("filterVal", f.Value1).Write(true);
        string One(string? op, string? v) => new StartTag(p + "customFilter").Set("operator", op).Set("val", v).Write(true);
        string Custom(bool and, params string[] filters) => $"<{p}customFilters{(and ? " and=\"1\"" : "")}>{string.Concat(filters)}</{p}customFilters>";
        var v = f.IsLabel ? Utf8Numbers.Escape(f.Value1) : f.Value1;
        switch (f.Kind)
        {
            case PivotFilterKind.CaptionEqual: return $"<{p}filters><{p}filter val=\"{XmlText.Attr(v)}\"/></{p}filters>";
            case PivotFilterKind.ValueEqual or PivotFilterKind.DateEqual: return Custom(false, One(null, v));
            case PivotFilterKind.CaptionNotEqual or PivotFilterKind.ValueNotEqual or PivotFilterKind.DateNotEqual: return Custom(false, One("notEqual", v));
            case PivotFilterKind.CaptionBeginsWith: return Custom(false, One(null, v + "*"));
            case PivotFilterKind.CaptionNotBeginsWith: return Custom(false, One("notEqual", v + "*"));
            case PivotFilterKind.CaptionEndsWith: return Custom(false, One(null, "*" + v));
            case PivotFilterKind.CaptionNotEndsWith: return Custom(false, One("notEqual", "*" + v));
            case PivotFilterKind.CaptionContains: return Custom(false, One(null, "*" + v + "*"));
            case PivotFilterKind.CaptionNotContains: return Custom(false, One("notEqual", "*" + v + "*"));
            case PivotFilterKind.CaptionGreaterThan or PivotFilterKind.ValueGreaterThan or PivotFilterKind.DateNewerThan: return Custom(false, One("greaterThan", v));
            case PivotFilterKind.CaptionGreaterThanOrEqual or PivotFilterKind.ValueGreaterThanOrEqual or PivotFilterKind.DateNewerThanOrEqual: return Custom(false, One("greaterThanOrEqual", v));
            case PivotFilterKind.CaptionLessThan or PivotFilterKind.ValueLessThan or PivotFilterKind.DateOlderThan: return Custom(false, One("lessThan", v));
            case PivotFilterKind.CaptionLessThanOrEqual or PivotFilterKind.ValueLessThanOrEqual or PivotFilterKind.DateOlderThanOrEqual: return Custom(false, One("lessThanOrEqual", v));
            case PivotFilterKind.CaptionBetween or PivotFilterKind.ValueBetween or PivotFilterKind.DateBetween: return Custom(true, One("greaterThanOrEqual", v), One("lessThanOrEqual", f.Value2));
            case PivotFilterKind.CaptionNotBetween or PivotFilterKind.ValueNotBetween or PivotFilterKind.DateNotBetween: return Custom(false, One("lessThan", v), One("greaterThan", f.Value2));
            default:
                var name = f.Kind.ToString();
                return new StartTag(p + "dynamicFilter").Set("type", name[0] is 'Q' or 'M' && name.Length <= 3 ? name : char.ToLowerInvariant(name[0]) + name[1..]).Write(true);
        }
    }

    private static string Extensions(PivotTable t, XElem? root, string? origin, string p)
    {
        var o = t.Options;
        var old = root?.Child("x:extLst");
        var mine = old?.Descendant("x14:pivotTableDefinition");
        var tag = (mine is null ? new StartTag("x14:pivotTableDefinition").Set("xmlns:xm", "http://schemas.microsoft.com/office/excel/2006/main") : StartTag.Parse(origin![mine.Start..mine.ContentStart])).Flag("hideValuesRow", !o.ShowValuesRow).Set("altText", T(o.AltTitle)).Set("altTextSummary", T(o.AltText));
        var inside = mine is null || mine.ContentStart == mine.End ? "" : origin![mine.ContentStart..mine.ContentEnd];
        return $"<{p}extLst><{p}ext uri=\"{{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}}\" xmlns:x14=\"{X14}\">{(inside.Length == 0 ? tag.Write(true) : tag.Write(false) + inside + "</x14:pivotTableDefinition>")}</{p}ext>{(old is null ? "" : Without(origin!, old, "x14:pivotTableDefinition"))}</{p}extLst>";
    }
}
