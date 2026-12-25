using System.Globalization;
using System.Text;
using BetterNotepad.Office.Legacy.Excel;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>A pivot table: its layout, fields, values and filters.</summary>
internal static class XlsbPivotTable
{
    private static readonly string[] ItemTypes = ["data", "default", "sum", "countA", "avg", "max", "min", "product", "count", "stdDev", "stdDevP", "var", "varP", "grand", "blank"];
    private static readonly string[] Subtotals =
        ["defaultSubtotal", "sumSubtotal", "countASubtotal", "avgSubtotal", "maxSubtotal", "minSubtotal", "productSubtotal", "countSubtotal", "stdDevSubtotal", "stdDevPSubtotal", "varSubtotal", "varPSubtotal"];
    private static readonly string[] Functions = ["", "count", "average", "max", "min", "product", "countNums", "stdDev", "stdDevp", "var", "varp"];
    private static readonly string[] ShownAs = ["", "difference", "percent", "percentDiff", "runTotal", "percentOfRow", "percentOfCol", "percentOfTotal", "index"];
    private static readonly string[] NewShownAs = ["percentOfParentRow", "percentOfParentCol", "percentOfParent", "percentOfRunningTotal", "rankAscending", "rankDescending"];
    private static readonly string[] AreaTypes = ["none", "", "data", "all", "origin", "button", "topEnd"];
    private static readonly string[] FilterTypes =
    [
        "unknown", "count", "percent", "sum", "captionEqual", "captionNotEqual", "captionBeginsWith", "captionNotBeginsWith", "captionEndsWith", "captionNotEndsWith", "captionContains", "captionNotContains",
        "captionGreaterThan", "captionGreaterThanOrEqual", "captionLessThan", "captionLessThanOrEqual", "captionBetween", "captionNotBetween", "valueEqual", "valueNotEqual", "valueGreaterThan", "valueGreaterThanOrEqual",
        "valueLessThan", "valueLessThanOrEqual", "valueBetween", "valueNotBetween", "dateEqual", "dateOlderThan", "dateNewerThan", "dateBetween", "tomorrow", "today", "yesterday", "nextWeek", "thisWeek", "lastWeek",
        "nextMonth", "thisMonth", "lastMonth", "nextQuarter", "thisQuarter", "lastQuarter", "nextYear", "thisYear", "lastYear", "yearToDate", "Q1", "Q2", "Q3", "Q4", "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8",
        "M9", "M10", "M11", "M12", "dateNotEqual", "dateOlderThanOrEqual", "dateNewerThanOrEqual", "dateNotBetween",
    ];

    private static string Axis(int axis) => axis switch { 1 => "axisRow", 2 => "axisCol", 4 => "axisPage", 8 => "axisValues", _ => "" };

    private static string Text(string name, string? value) => value is { Length: > 0 } ? $" {name}=\"{XlsXml.Attr(value)}\"" : "";

    /// <summary>An attribute for a bit that differs from what goes without saying.</summary>
    private static string Flag(uint flags, int bit, string name, bool usual = false) => (flags >> bit & 1) != 0 == usual ? "" : $" {name}=\"{(usual ? 0 : 1)}\"";

    public static string ToXml(byte[] data)
    {
        var r = new BrtReader(data);
        string head = "", location = "", style = "", rows = "", columns = "", rowItems = "", columnItems = "", more = "";
        List<string> fields = [], pages = [], values = [], formats = [], conditions = [], charts = [], filters = [];
        while (r.Next())
        {
            switch (r.Type)
            {
                case Brt.BeginSxView: head = Head(r); break;
                case Brt.BeginSxLocation:
                    var area = BrtArea.Read(r);
                    int firstHead = r.I32(), firstRow = r.I32(), firstColumn = r.I32(), pageRows = r.I32(), pageColumns = r.I32();
                    location = $"<location ref=\"{area}\" firstHeaderRow=\"{Math.Max(0, firstHead - area.Row1)}\" firstDataRow=\"{Math.Max(0, firstRow - area.Row1)}\" firstDataCol=\"{Math.Max(0, firstColumn - area.Column1)}\""
                        + (pageRows > 0 ? $" rowPageCount=\"{pageRows}\"" : "") + (pageColumns > 0 ? $" colPageCount=\"{pageColumns}\"" : "") + "/>";
                    break;
                case Brt.BeginSxvd: fields.Add(Field(r)); break;
                case Brt.BeginIsxvdRws: rows = FieldList(r, "rowFields"); break;
                case Brt.BeginIsxvdCols: columns = FieldList(r, "colFields"); break;
                case Brt.BeginSxliRws: rowItems = Lines(r, "rowItems", Brt.EndSxliRws); break;
                case Brt.BeginSxliCols: columnItems = Lines(r, "colItems", Brt.EndSxliCols); break;
                case Brt.BeginSxpi: pages.Add(Page(r)); break;
                case Brt.BeginSxdi: values.Add(Value(r)); break;
                case Brt.BeginSxFormat:
                    var applied = r.U16() != 0;
                    var look = r.I32();
                    formats.Add($"<format{(applied ? "" : " action=\"blank\"")}{(look >= 0 ? $" dxfId=\"{look}\"" : "")}>{Areas(r, Brt.EndSxFormat)}</format>");
                    break;
                case Brt.BeginSxCondFmt:
                    int scope = r.I32(), kind = r.I32(), priority = r.I32();
                    conditions.Add($"<conditionalFormat{(scope is 1 or 2 ? scope == 1 ? " scope=\"data\"" : " scope=\"field\"" : "")}{(kind switch { 1 => " type=\"all\"", 2 => " type=\"row\"", 3 => " type=\"column\"", _ => "" })} priority=\"{priority}\">"
                        + $"<pivotAreas>{Areas(r, Brt.EndSxCondFmt)}</pivotAreas></conditionalFormat>");
                    break;
                case Brt.BeginSxCrtFormat:
                    int chart = r.I32(), format = r.I32(), series = r.I32();
                    charts.Add($"<chartFormat chart=\"{chart}\" format=\"{format}\"{(series != 0 ? " series=\"1\"" : "")}>{Areas(r, Brt.EndSxCrtFormat)}</chartFormat>");
                    break;
                case Brt.TableStyleClient:
                    var flags = r.U16();
                    style = $"<pivotTableStyleInfo{Text("name", r.TextOrNull())} showRowHeaders=\"{flags >> 4 & 1}\" showColHeaders=\"{flags >> 5 & 1}\" showRowStripes=\"{flags >> 2 & 1}\" showColStripes=\"{flags >> 3 & 1}\" showLastColumn=\"{flags >> 1 & 1}\"/>";
                    break;
                case Brt.BeginSxFilter: filters.Add(Filter(r)); break;
                case Brt.BeginSxView14:
                    r.Skip(4);
                    var view = (uint)r.U8();
                    r.Skip(4);
                    string? alternate = r.TextOrNull(), summary = r.TextOrNull();
                    var attributes = Flag(view, 0, "fillDownLabelsDefault") + Flag(view, 1, "visualTotalsForSets") + ((view & 16) == 0 ? " hideValuesRow=\"1\"" : "") + Text("altText", alternate) + Text("altTextSummary", summary);
                    if (attributes.Length > 0) more = $"<ext uri=\"{{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}}\" xmlns:x14=\"{XlsbSheet.Ns14}\"><x14:pivotTableDefinition{attributes}/></ext>";
                    break;
            }
        }
        if (head.Length == 0 || location.Length == 0) throw new InvalidDataException("A pivot table has no place.");
        var sb = new StringBuilder($"{Utf8Xml.Head}<pivotTableDefinition xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"{head}>").Append(location);
        void List(string name, List<string> items)
        {
            if (items.Count > 0) sb.Append($"<{name} count=\"{items.Count}\">").AppendJoin("", items).Append($"</{name}>");
        }
        List("pivotFields", fields);
        sb.Append(rows).Append(rowItems).Append(columns).Append(columnItems);
        List("pageFields", pages);
        List("dataFields", values);
        List("formats", formats);
        List("conditionalFormats", conditions);
        List("chartFormats", charts);
        sb.Append(style);
        List("filters", filters);
        if (more.Length > 0) sb.Append("<extLst>").Append(more).Append("</extLst>");
        return sb.Append("</pivotTableDefinition>").ToString();
    }

    private static string Head(BrtReader r)
    {
        var made = r.U8();
        // three groups of flags: one of three bytes, two of four
        var a = (uint)(r.U8() | r.U8() << 8 | r.U8() << 16);
        uint b = r.U32(), c = r.U32();
        int axis = r.U8(), wrap = r.U8(), updated = r.U8(), least = r.U8(), position = r.I32(), autoFormat = r.U16();
        r.Skip(2);
        int chartFormat = r.I32(), cache = r.I32();
        var name = r.Text();
        string? Optional(uint flags, int bit) => (flags >> bit & 1) != 0 ? r.TextOrNull() : null;
        var data = Optional(b, 19);
        var grand = Optional(b, 20);
        var error = (c >> 6 & 1) == 0 ? r.TextOrNull() : null;
        var missing = (c >> 7 & 1) == 0 ? r.TextOrNull() : null;
        var pageStyle = Optional(b, 21);
        var tableStyle = Optional(b, 22);
        var vacated = Optional(b, 23);
        var tag = Optional(b, 30);
        var columnHead = Optional(c, 11);
        var rowHead = Optional(c, 10);
        var sb = new StringBuilder(Text("name", name)).Append($" cacheId=\"{cache}\"");
        if (axis == 1) sb.Append(" dataOnRows=\"1\"");
        if (position >= 0) sb.Append($" dataPosition=\"{position}\"");
        if ((b & 0x100) != 0 && autoFormat > 1) sb.Append($" autoFormatId=\"{autoFormat}\"");
        string[] applied = ["applyNumberFormats", "applyFontFormats", "applyAlignmentFormats", "applyBorderFormats", "applyPatternFormats", "applyWidthHeightFormats"];
        for (var i = 0; i < applied.Length; i++) sb.Append($" {applied[i]}=\"{b >> (24 + i) & 1}\"");
        sb.Append($" dataCaption=\"{XlsXml.Attr(data ?? "")}\"").Append(Text("grandTotalCaption", grand)).Append(Text("errorCaption", error)).Append(Flag(b, 9, "showError")).Append(Text("missingCaption", missing)).Append(Flag(b, 10, "showMissing", true))
            .Append(Text("pageStyle", pageStyle)).Append(Text("pivotTableStyle", tableStyle)).Append(Text("vacatedStyle", vacated)).Append(Text("tag", tag)).Append($" updatedVersion=\"{updated}\" minRefreshableVersion=\"{least}\"")
            .Append(Flag(b, 1, "asteriskTotals")).Append(Flag(a, 0, "showItems", true)).Append(Flag(a, 1, "editData")).Append(Flag(a, 2, "disableFieldList")).Append(Flag(a, 4, "showCalcMbrs") is { Length: > 0 } ? " showCalcMbrs=\"0\"" : "")
            .Append(Flag(a, 5, "visualTotals") is { Length: > 0 } ? " visualTotals=\"0\"" : "").Append(Flag(a, 6, "showMultipleLabel", true)).Append((a >> 8 & 1) != 0 ? " showDataDropDown=\"0\"" : "").Append((a >> 12 & 1) != 0 ? " showDrill=\"0\"" : "")
            .Append(Flag(a, 13, "printDrill")).Append(Flag(a, 14, "showMemberPropertyTips", true)).Append((a >> 15 & 1) != 0 ? " showDataTips=\"0\"" : "")
            .Append(Flag(b, 4, "enableWizard", true)).Append(Flag(b, 5, "enableDrill", true)).Append(Flag(b, 6, "enableFieldProperties", true)).Append(Flag(b, 7, "preserveFormatting", true)).Append(Flag(b, 8, "useAutoFormatting"));
        if (wrap > 0) sb.Append($" pageWrap=\"{wrap}\"");
        sb.Append(Flag(b, 11, "pageOverThenDown")).Append(Flag(b, 12, "subtotalHiddenItems")).Append(Flag(b, 13, "rowGrandTotals", true)).Append(Flag(b, 14, "colGrandTotals", true)).Append(Flag(b, 15, "fieldPrintTitles"))
            .Append(Flag(b, 17, "itemPrintTitles")).Append(Flag(b, 18, "mergeItem")).Append((b & 1) != 0 ? " showDropZones=\"0\"" : "").Append($" createdVersion=\"{made}\" indent=\"{a >> 16 & 0x7F}\"").Append(Flag(b, 2, "showEmptyRow")).Append(Flag(b, 3, "showEmptyCol"))
            .Append((a >> 23 & 1) != 0 ? " showHeaders=\"0\"" : "").Append(Flag(c, 0, "compact", true)).Append(Flag(c, 1, "outline")).Append(Flag(c, 2, "outlineData")).Append(Flag(c, 3, "compactData", true)).Append(Flag(c, 5, "published"))
            .Append((c >> 4 & 1) == 0 ? " gridDropZones=\"1\"" : "").Append((c >> 8 & 1) != 0 ? " immersive=\"0\"" : "").Append((c >> 9 & 1) != 0 ? " multipleFieldFilters=\"0\"" : "");
        if (chartFormat > 0) sb.Append($" chartFormat=\"{chartFormat}\"");
        return sb.Append(Text("rowHeaderCaption", rowHead)).Append(Text("colHeaderCaption", columnHead)).Append(Flag(c, 12, "fieldListSortAscending")).Append((c >> 14 & 1) != 0 ? " customListSort=\"0\"" : "").ToString();
    }

    // ───────────── fields ─────────────

    private static string Field(BrtReader r)
    {
        var axis = r.U8();
        var a = (uint)(r.U8() | r.U8() << 8 | r.U8() << 16);
        var format = r.I32();
        var b = r.U32();
        int shown = r.I32(), rankedBy = r.I32();
        var name = (a >> 21 & 1) != 0 ? r.TextOrNull() : null;
        var caption = (a >> 22 & 1) != 0 ? r.TextOrNull() : null;
        var sb = new StringBuilder("<pivotField").Append(Text("name", name));
        if (Axis(axis & 7) is { Length: > 0 } where) sb.Append($" axis=\"{where}\"");
        if ((axis & 8) != 0) sb.Append(" dataField=\"1\"");
        sb.Append(Text("subtotalCaption", caption)).Append((a >> 17 & 1) != 0 ? " showDropDowns=\"0\"" : "").Append(Flag(a, 20, "compact", true)).Append(Flag(a, 16, "allDrilled"));
        if (format > 0) sb.Append($" numFmtId=\"{format & 0xFFFF}\"");
        sb.Append(Flag(b, 6, "outline", true)).Append(Flag(b, 8, "subtotalTop", true)).Append(Flag(b, 0, "dragToRow", true)).Append(Flag(b, 1, "dragToCol", true)).Append(Flag(b, 19, "multipleItemSelectionAllowed")).Append(Flag(b, 2, "dragToPage", true))
            .Append(Flag(b, 4, "dragToData", true)).Append(Flag(b, 3, "dragOff", true)).Append(Flag(b, 5, "showAll", true)).Append(Flag(b, 7, "insertBlankRow")).Append(Flag(b, 9, "serverField")).Append(Flag(b, 11, "insertPageBreak"))
            .Append(Flag(b, 14, "autoShow")).Append(Flag(b, 15, "topAutoShow", true)).Append(Flag(b, 16, "hideNewItems")).Append(Flag(b, 17, "measureFilter")).Append((b >> 18 & 1) == 0 ? " includeNewItemsInFilter=\"1\"" : "");
        if (shown is > 0 and not 10) sb.Append($" itemPageCount=\"{shown}\"");
        if ((b >> 12 & 1) != 0) sb.Append((b >> 13 & 1) != 0 ? " sortType=\"ascending\"" : " sortType=\"descending\"");
        sb.Append(Flag(b, 20, "nonAutoSortDefault"));
        if (rankedBy >= 0) sb.Append($" rankBy=\"{rankedBy}\"");
        if ((a & 0xFFF) == 0) sb.Append(" defaultSubtotal=\"0\"");
        for (var i = 1; i < Subtotals.Length; i++) sb.Append(Flag(a, i, Subtotals[i]));
        var items = new List<string>();
        string sort = "", more = "";
        while (r.Next() && r.Type != Brt.EndSxvd)
        {
            switch (r.Type)
            {
                case Brt.BeginSxvi: items.Add(Item(r)); break;
                case Brt.BeginPRule: sort = $"<autoSortScope>{Area(r)}</autoSortScope>"; break;
                case Brt.Sxvd14:
                    r.Skip(4);
                    if ((r.U8() & 1) != 0) more = $"<extLst><ext uri=\"{{2946ED86-A175-432a-8AC1-64E0C546D7DE}}\" xmlns:x14=\"{XlsbSheet.Ns14}\"><x14:pivotField fillDownLabels=\"1\"/></ext></extLst>";
                    break;
            }
        }
        if (items.Count == 0 && sort.Length + more.Length == 0) return sb.Append("/>").ToString();
        sb.Append('>');
        if (items.Count > 0) sb.Append($"<items count=\"{items.Count}\">").AppendJoin("", items).Append("</items>");
        return sb.Append(sort).Append(more).Append("</pivotField>").ToString();
    }

    private static string Item(BrtReader r)
    {
        var kind = r.U8();
        var flags = (uint)r.U16();
        var at = r.I32();
        var name = (flags & 16) != 0 ? r.TextOrNull() : null;
        return $"<item{Text("n", name)}{(kind > 0 && kind < ItemTypes.Length ? $" t=\"{ItemTypes[kind]}\"" : "")}{Flag(flags, 0, "h")}{((flags & 2) != 0 ? " sd=\"0\"" : "")}{Flag(flags, 2, "f")}{Flag(flags, 3, "m")}{Flag(flags, 6, "c")}{(at >= 0 ? $" x=\"{at}\"" : "")}{Flag(flags, 5, "d")}{Flag(flags, 8, "s")}/>";
    }

    private static string FieldList(BrtReader r, string name)
    {
        var count = r.I32();
        var sb = new StringBuilder($"<{name} count=\"{count}\">");
        for (var i = 0; i < count; i++) sb.Append(CultureInfo.InvariantCulture, $"<field x=\"{r.I32()}\"/>");
        return count == 0 ? "" : sb.Append($"</{name}>").ToString();
    }

    private static string Lines(BrtReader r, string name, int end)
    {
        var sb = new StringBuilder();
        var count = 0;
        while (r.Next() && r.Type != end)
        {
            if (r.Type != Brt.BeginSxli) continue;
            int repeated = r.U16(), kind = r.U16();
            r.Skip(4);
            var value = r.I32();
            sb.Append($"<i{(kind > 0 && kind < ItemTypes.Length ? $" t=\"{ItemTypes[kind]}\"" : "")}{(repeated > 0 ? $" r=\"{repeated}\"" : "")}{(value > 0 ? $" i=\"{value}\"" : "")}");
            var items = new StringBuilder();
            // the items follow in one record, where there are any
            while (r.Peek() is Brt.BeginIsxvis or Brt.EndIsxvis or Brt.EndSxli)
            {
                r.Next();
                if (r.Type == Brt.EndSxli) break;
                if (r.Type != Brt.BeginIsxvis) continue;
                while (r.Left >= 4)
                {
                    var at = r.I32();
                    items.Append(at == 0 ? "<x/>" : $"<x v=\"{at}\"/>");
                }
            }
            sb.Append(items.Length == 0 ? "/>" : $">{items}</i>");
            count++;
        }
        return count == 0 ? "" : $"<{name} count=\"{count}\">{sb}</{name}>";
    }

    private static string Page(BrtReader r)
    {
        int field = r.I32(), item = r.I32(), hierarchy = r.I32(), flags = r.U8();
        var name = (flags & 1) != 0 ? r.TextOrNull() : null;
        var caption = (flags & 2) != 0 ? r.TextOrNull() : null;
        return $"<pageField fld=\"{field}\"{(item is >= 0 and < 0x100000 ? $" item=\"{item}\"" : "")} hier=\"{hierarchy}\"{Text("name", name)}{Text("cap", caption)}/>";
    }

    private static string Value(BrtReader r)
    {
        int field = r.I32(), function = r.I32(), shown = r.I32(), of = r.I32(), item = r.I32(), format = r.I32();
        var name = r.U8() != 0 ? r.TextOrNull() : null;
        var more = "";
        while (r.Next() && r.Type != Brt.EndSxdi)
        {
            if (r.Type != Brt.Sxdi14) continue;
            r.Skip(4);
            if (r.I32() is >= 9 and < 15 and var kind) more = $"<extLst><ext uri=\"{{E15A36E0-9728-4e99-A89B-3F7291B0FE68}}\" xmlns:x14=\"{XlsbSheet.Ns14}\"><x14:dataField pivotShowAs=\"{NewShownAs[kind - 9]}\"/></ext></extLst>";
        }
        return $"<dataField{Text("name", name)} fld=\"{field}\"{(Functions.ElementAtOrDefault(function) is { Length: > 0 } f ? $" subtotal=\"{f}\"" : "")}{(ShownAs.ElementAtOrDefault(shown) is { Length: > 0 } s ? $" showDataAs=\"{s}\"" : "")} baseField=\"{of}\" baseItem=\"{(uint)item}\"{(format > 0 ? $" numFmtId=\"{format & 0xFFFF}\"" : "")}"
            + (more.Length == 0 ? "/>" : $">{more}</dataField>");
    }

    private static string Filter(BrtReader r)
    {
        int field = r.I32(), property = r.I32(), kind = r.I32(), order = r.I32(), id = r.I32(), measure = r.I32(), hierarchy = r.I32(), flags = r.U16();
        string? Next(int bit) => (flags >> bit & 1) != 0 ? r.TextOrNull() : null;
        string? name = Next(0), description = Next(1), first = Next(2), second = Next(3);
        var body = "";
        while (r.Next() && r.Type != Brt.EndSxFilter)
            if (r.Type == Brt.BeginAFilter) body = XlsbFilter.Read(r);
        return $"<filter fld=\"{field}\"{(property >= 0 ? $" mpFld=\"{property}\"" : "")} type=\"{FilterTypes.ElementAtOrDefault(kind) ?? "unknown"}\" evalOrder=\"{order}\" id=\"{id}\"{(hierarchy >= 0 ? $" iMeasureHier=\"{hierarchy}\"" : "")}{(measure >= 0 ? $" iMeasureFld=\"{measure}\"" : "")}"
            + $"{Text("name", name)}{Text("description", description)}{Text("stringValue1", first)}{Text("stringValue2", second)}>{body}</filter>";
    }

    // ───────────── areas ─────────────

    private static string Areas(BrtReader r, int end)
    {
        var sb = new StringBuilder();
        while (r.Next() && r.Type != end)
            if (r.Type == Brt.BeginPRule) sb.Append(Area(r));
        return sb.ToString();
    }

    /// <summary>A part of a pivot table a format or a sorting is for; the reader ends on the closing record.</summary>
    public static string Area(BrtReader r)
    {
        int field = r.I32(), kind = r.U8(), flags = r.U8(), axis = r.U8(), position = r.U8();
        // the axis takes half a byte, the position a whole one behind it
        (axis, position) = (axis & 15, (axis >> 4 | position << 4) & 0xFF);
        var part = (flags & 64) != 0 && r.Left >= 16 ? BrtArea.Read(r).ToString() : null;
        var sb = new StringBuilder("<pivotArea");
        if (field != -1) sb.Append($" field=\"{field}\"");
        if (AreaTypes.ElementAtOrDefault(kind) is { Length: > 0 } type) sb.Append($" type=\"{type}\"");
        if ((flags & 1) == 0) sb.Append(" dataOnly=\"0\"");
        if ((flags & 2) != 0) sb.Append(" labelOnly=\"1\"");
        if ((flags & 4) != 0) sb.Append(" grandRow=\"1\"");
        if ((flags & 8) != 0) sb.Append(" grandCol=\"1\"");
        if ((flags & 16) != 0) sb.Append(" cacheIndex=\"1\"");
        if ((flags & 32) == 0) sb.Append(" outline=\"0\"");
        if (part is not null) sb.Append($" offset=\"{part}\"");
        if ((flags & 128) != 0) sb.Append(" collapsedLevelsAreSubtotals=\"1\"");
        if (Axis(axis) is { Length: > 0 } where) sb.Append($" axis=\"{where}\"");
        sb.Append($" fieldPosition=\"{position}\"");
        var references = new List<string>();
        while (r.Next() && r.Type != Brt.EndPRule)
        {
            if (r.Type != Brt.BeginPrFilter) continue;
            var of = r.U32();
            var count = r.I32();
            var subtotals = (uint)r.U16() >> 1;
            var how = r.U8();
            var one = new StringBuilder($"<reference field=\"{of}\" count=\"{count}\"{((how & 1) == 0 ? " selected=\"0\"" : "")}{((how & 2) != 0 ? " byPosition=\"1\"" : "")}{((how & 4) != 0 ? " relative=\"1\"" : "")}");
            for (var i = 0; i < Subtotals.Length; i++) one.Append(Flag(subtotals, i, Subtotals[i]));
            one.Append('>');
            while (r.Next() && r.Type != Brt.EndPrFilter)
                if (r.Type == Brt.BeginPrfItem) one.Append($"<x v=\"{r.U32()}\"/>");
            references.Add(one.Append("</reference>").ToString());
        }
        return references.Count == 0 ? sb.Append("/>").ToString() : sb.Append($"><references count=\"{references.Count}\">").AppendJoin("", references).Append("</references></pivotArea>").ToString();
    }
}
