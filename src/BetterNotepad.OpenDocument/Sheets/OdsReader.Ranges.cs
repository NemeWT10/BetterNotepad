using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Sheets;

/// <content>Database ranges → tables and filters; the cells charts and tables need to know.</content>
internal sealed partial class OdsReader
{
    /// <summary>Notes which cells are asked for later: charts want the values of their ranges, tables the names of their columns.</summary>
    private void Watch(List<OdsSheetReader> readers)
    {
        void Add(string? sheet, int row1, int column1, int row2, int column2)
        {
            if (SheetIndex(sheet) is >= 0 and var i) readers[i].Watched.Add(new OdsWatched(row1, column1, row2, column2));
        }
        _readers = readers;
        foreach (var (table, _, _) in _sheets)
            foreach (var e in table.Descendants().Where(static e => e.Name == "draw:object"))
                if (_document.OpenObject(e) is { Body: { Name: "office:chart" } chart })
                    foreach (var d in chart.Descendants())
                        foreach (var a in d.Attrs)
                            if (a.Name is "chart:values-cell-range-address" or "table:cell-range-address" or "chart:label-cell-address" or "chart:label-cell-range-address" or "chart:data-source-has-labels")
                                foreach (var r in OdfRange.Parse(a.Value))
                                    if (!r.IsLocal && !readers.Exists(x => x.Name == Renamed(r.Sheet) && x.Watched.Exists(w => w.Row1 <= r.Row1 && w.Row2 >= r.Row2 && w.Column1 <= r.Column1 && w.Column2 >= r.Column2))) Add(r.Sheet, r.Row1, r.Column1, r.Row2, r.Column2);
        foreach (var e in Body.Child("table:database-ranges")?.ChildrenNamed("table:database-range") ?? [])
            if (OdsReference.Parse(e["table:target-range-address"]) is { } r) Add(r.Sheet, r.Bounds.Row1, r.Bounds.Column1, r.Bounds.Row1, r.Bounds.Column2);
    }

    private List<OdsSheetReader> _readers = [];

    /// <summary>The cells of a range as a chart asks for them; null when nobody kept them.</summary>
    public IReadOnlyList<object?>? ValuesOf(OdfRange r)
    {
        if (SheetIndex(r.Sheet) is not (>= 0 and var i)) return null;
        if (_readers[i].Watched.Find(w => w.IsDone && w.Row1 <= r.Row1 && w.Row2 >= r.Row2 && w.Column1 <= r.Column1 && w.Column2 >= r.Column2) is not { } watched) return null;
        var list = new List<object?>(r.Count);
        for (var row = r.Row1; row <= r.Row2; row++)
            for (var column = r.Column1; column <= r.Column2 && list.Count < r.Count; column++) list.Add(watched[row, column]);
        return list;
    }

    private void DatabaseRanges(List<OdsSheetReader> readers)
    {
        var used = new List<(int Sheet, (int Row1, int Column1, int Row2, int Column2) Area)>();
        var names = new HashSet<string>(_names.Select(static n => n.Name), StringComparer.OrdinalIgnoreCase);
        var number = 0;
        foreach (var e in Body.Child("table:database-ranges")?.ChildrenNamed("table:database-range") ?? [])
        {
            if (OdsReference.Parse(e["table:target-range-address"]) is not { } r || SheetIndex(r.Sheet) is not (>= 0 and var sheet)) continue;
            var area = r.Bounds;
            var name = e["table:name"] ?? "";
            var hasName = name.Length > 0 && !name.StartsWith("__Anonymous", StringComparison.Ordinal) && IsName(name) && !names.Contains(name);
            var hasHeader = e["table:contains-header"] != "false";
            var buttons = e["table:display-filter-buttons"] == "true";
            if (e.Children.Any(static c => c.Name.StartsWith("table:database-source-", StringComparison.Ordinal))) Losses.Add(LossKind.Connections);
            var filter = Filter(e.Child("table:filter"), area, buttons);
            var free = !used.Exists(u => u.Sheet == sheet && u.Area.Row1 <= area.Row2 && u.Area.Row2 >= area.Row1 && u.Area.Column1 <= area.Column2 && u.Area.Column2 >= area.Column1);
            if (hasName && buttons && hasHeader && free && area.Row2 > area.Row1 && Heads(readers[sheet], area) is { } heads && !readers[sheet].Merges.Any(m => m.Row1 <= area.Row2 && m.Row2 >= area.Row1 && m.Column1 <= area.Column2 && m.Column2 >= area.Column1))
            {
                var part = $"xl/tables/table{++number}.xml";
                var place = OdsReference.Area(area.Row1, area.Column1, area.Row2, area.Column2);
                Package.SetText(part, $"{Utf8Xml.Head}<table xmlns=\"{Namespaces.X}\" id=\"{number}\" name=\"{XmlText.Attr(name)}\" displayName=\"{XmlText.Attr(name)}\" ref=\"{place}\" totalsRowShown=\"0\">{filter}{Sort(e.Child("table:sort"), area)}"
                    + $"<tableColumns count=\"{heads.Count}\">{string.Concat(heads.Select(static (h, i) => $"<tableColumn id=\"{i + 1}\" name=\"{XmlText.Attr(h).Replace("\n", "_x000a_")}\"/>"))}</tableColumns><tableStyleInfo showFirstColumn=\"0\" showLastColumn=\"0\" showRowStripes=\"0\" showColumnStripes=\"0\"/></table>", Main + "table+xml");
                readers[sheet].TableParts.Add(part);
                names.Add(name);
                used.Add((sheet, area));
                continue;
            }
            // a sheet has one filter of its own
            if ((buttons || filter.Contains("<filterColumn")) && readers[sheet].Filter.Length == 0 && free)
            {
                readers[sheet].Filter = filter;
                AddName("_xlnm._FilterDatabase", sheet, Prefix(sheet) + Fixed(area), hidden: true);
                used.Add((sheet, area));
            }
            else if (buttons || filter.Contains("<filterColumn")) Losses.Add(LossKind.Filters);
            if (hasName)
            {
                AddName(name, -1, Prefix(sheet) + Fixed(area));
                names.Add(name);
            }
        }
    }

    /// <summary>The names of the columns of a table; null when Excel would not take them: one is missing, not a text, or there twice.</summary>
    private static List<string>? Heads(OdsSheetReader sheet, (int Row1, int Column1, int Row2, int Column2) area)
    {
        var watched = sheet.Watched.Find(w => w.Row1 == area.Row1 && w.Row2 == area.Row1 && w.Column1 == area.Column1 && w.Column2 == area.Column2);
        if (watched is null) return null;
        var list = new List<string>();
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var c = area.Column1; c <= area.Column2; c++)
        {
            if (watched[area.Row1, c] is not string { Length: > 0 and <= 255 } head || !taken.Add(head)) return null;
            list.Add(head);
        }
        return list;
    }

    private static string Sort(XElem? sort, (int Row1, int Column1, int Row2, int Column2) area)
    {
        var by = sort?.ChildrenNamed("table:sort-by").Where(s => s.Int("table:field-number") is >= 0 and var n && n <= area.Column2 - area.Column1).ToList();
        if (by is not { Count: > 0 } || area.Row2 <= area.Row1) return "";
        string Column(XElem s) => OdsReference.Area(area.Row1 + 1, area.Column1 + s.Int("table:field-number")!.Value, area.Row2, area.Column1 + s.Int("table:field-number")!.Value);
        return $"<sortState ref=\"{OdsReference.Area(area.Row1 + 1, area.Column1, area.Row2, area.Column2)}\">{string.Concat(by.Select(s => $"<sortCondition{(s["table:order"] == "descending" ? " descending=\"1\"" : "")} ref=\"{Column(s)}\"/>"))}</sortState>";
    }

    // ───────────── filters ─────────────

    private string Filter(XElem? filter, (int Row1, int Column1, int Row2, int Column2) area, bool buttons)
    {
        var place = OdsReference.Area(area.Row1, area.Column1, area.Row2, area.Column2);
        var columns = new SortedDictionary<int, (bool And, List<XElem> Conditions)>();
        var lost = false;
        void Collect(XElem holder, bool and)
        {
            foreach (var c in holder.Children)
                if (c.Name == "table:filter-condition")
                {
                    if (c.Int("table:field-number") is not (>= 0 and var field) || field > area.Column2 - area.Column1) continue;
                    if (!columns.TryGetValue(field, out var known)) columns[field] = known = (and, []);
                    known.Conditions.Add(c);
                    if (known.Conditions.Count > 1 && known.And != and) lost = true;
                }
                else if (c.Name is "table:filter-and" or "table:filter-or") Collect(c, c.Name == "table:filter-and");
        }
        if (filter is not null) Collect(filter, false);
        // "or" between columns: Excel's filters know only "and"
        if (filter?.Child("table:filter-or") is { } or && or.ChildrenNamed("table:filter-condition").Select(static c => c["table:field-number"]).Distinct().Count() > 1) lost = true;
        if (lost)
        {
            Losses.Add(LossKind.Filters);
            columns.Clear();
        }
        if (columns.Count == 0) return $"<autoFilter ref=\"{place}\"/>";
        var sb = new StringBuilder($"<autoFilter ref=\"{place}\">");
        foreach (var (field, (and, conditions)) in columns)
        {
            if (Inside(and, conditions) is { } inside) sb.Append($"<filterColumn colId=\"{field}\"{(buttons ? "" : " hiddenButton=\"1\"")}>{inside}</filterColumn>");
            else Losses.Add(LossKind.Filters);
        }
        return sb.Append("</autoFilter>").ToString();
    }

    private static string? Inside(bool and, List<XElem> conditions)
    {
        static string Escape(string s) => s.Replace("~", "~~").Replace("*", "~*").Replace("?", "~?");
        var values = new List<string>();
        var blanks = false;
        var all = true;
        foreach (var c in conditions)
        {
            var value = c["table:value"] ?? "";
            var set = c.ChildrenNamed("table:filter-set-item").Select(static i => i["table:value"] ?? "").ToList();
            switch (c["table:operator"])
            {
                case "=" when set.Count > 0:
                    values.AddRange(set.Where(static s => s.Length > 0));
                    blanks |= set.Contains("");
                    break;
                case "=" when value.Length > 0 && !and || conditions.Count == 1 && c["table:operator"] == "=" && value.Length > 0: values.Add(value); break;
                case "=" when value.Length == 0:
                case "empty": blanks = true; break;
                default: all = false; break;
            }
        }
        if (all) return values.Count == 0 && !blanks ? null : $"<filters{(blanks ? " blank=\"1\"" : "")}>{string.Concat(values.Distinct(StringComparer.Ordinal).Select(static v => $"<filter val=\"{XmlText.Attr(v)}\"/>"))}</filters>";
        if (conditions.Count == 1 && conditions[0]["table:operator"] is "top values" or "top percent" or "bottom values" or "bottom percent")
        {
            var how = conditions[0]["table:operator"]!;
            return $"<top10{(how[0] == 'b' ? " top=\"0\"" : "")}{(how.EndsWith("percent", StringComparison.Ordinal) ? " percent=\"1\"" : "")} val=\"{(OdfUnits.Number(conditions[0]["table:value"]) ?? 10).ToString("R", CultureInfo.InvariantCulture)}\"/>";
        }
        if (conditions.Count > 2) return null;
        var sb = new StringBuilder($"<customFilters{(and && conditions.Count == 2 ? " and=\"1\"" : "")}>");
        foreach (var c in conditions)
        {
            var value = c["table:value"] ?? "";
            var number = c["table:data-type"] == "number";
            (string? Operator, string Value) one = c["table:operator"] switch
            {
                "=" => ("equal", number ? value : Escape(value)), "!=" => ("notEqual", number ? value : Escape(value)), ">" => ("greaterThan", value), "<" => ("lessThan", value), ">=" => ("greaterThanOrEqual", value), "<=" => ("lessThanOrEqual", value),
                "empty" => ("equal", ""), "!empty" => ("notEqual", " "), "begins" or "begins-with" => ("equal", Escape(value) + "*"), "!begins" or "does-not-begin-with" => ("notEqual", Escape(value) + "*"),
                "ends" or "ends-with" => ("equal", "*" + Escape(value)), "!ends" or "does-not-end-with" => ("notEqual", "*" + Escape(value)), "contains" => ("equal", "*" + Escape(value) + "*"), "!contains" or "does-not-contain" => ("notEqual", "*" + Escape(value) + "*"),
                "match" when Wildcard(value) is { } w => ("equal", w), "!match" when Wildcard(value) is { } w => ("notEqual", w), _ => (null, ""),
            };
            if (one.Operator is null) return null;
            sb.Append($"<customFilter{(one.Operator == "equal" ? "" : $" operator=\"{one.Operator}\"")} val=\"{XmlText.Attr(one.Value)}\"/>");
        }
        return sb.Append("</customFilters>").ToString();

        // the few regular expressions that are only wildcards: ".*abc.*"
        static string? Wildcard(string regex)
        {
            var s = regex.TrimStart('^').TrimEnd('$').Replace(".*", "\u0001").Replace("\\.", "\u0002");
            return s.IndexOfAny(['.', '[', ']', '(', ')', '|', '+', '?', '*', '\\', '{']) >= 0 ? null : Escape(s).Replace('\u0001', '*').Replace('\u0002', '.');
        }
    }

    // ───────────── pivot tables ─────────────

    /// <summary>The pivot tables are made in the finished workbook.</summary>
    private byte[] WithPivots(byte[] package)
    {
        var tables = Body.Child("table:data-pilot-tables")?.ChildrenNamed("table:data-pilot-table").ToList();
        return tables is not { Count: > 0 } ? package : OdsPivots.Add(package, tables, n => SheetIndex(n) is >= 0 and var i ? _sheets[i].Name : null, _options.Polish, Losses);
    }
}
