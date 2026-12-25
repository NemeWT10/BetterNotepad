using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Reading;
using BetterNotepad.Sheet.Writing;

namespace BetterNotepad.Sheet;

/// <summary>Slicers and timelines in the file: what they filter belongs to the workbook, how they look to a sheet.</summary>
public sealed partial class Workbook
{
    private const string X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
    private const string SlicerRel = "http://schemas.microsoft.com/office/2007/relationships/", TimelineRel = "http://schemas.microsoft.com/office/2011/relationships/";

    private Seq<SlicerFilter>? _slicerFilters;
    private Seq<TimelineFilter>? _timelineFilters;

    /// <summary>What slicers filter; how they look stands in <see cref="Worksheet.Slicers"/>. Those of tables are not in it.</summary>
    public Seq<SlicerFilter> SlicerFilters
    {
        get => _slicerFilters ??= ReadFilters("slicerCache", SlicerFilterOf);
        internal set => _slicerFilters = value;
    }

    public Seq<TimelineFilter> TimelineFilters
    {
        get => _timelineFilters ??= ReadFilters("timelineCache", TimelineFilterOf);
        internal set => _timelineFilters = value;
    }

    private Seq<T> ReadFilters<T>(string kind, Func<string, string, T?> read) where T : class
    {
        var parts = PartRels(MainPart).Where(r => r.Kind == kind && !r.External && HasPart(r.Target)).ToArray();
        if (parts.Length == 0) return default;
        Editor.LoadPivotSheets();
        var list = new List<T>();
        foreach (var r in parts)
            try
            {
                if (read(r.Target, PartText(r.Target)) is { } f) list.Add(f);
            }
            catch (InvalidDataException) { } // it stays in the file as it is
        return Seq<T>.Of(list);
    }

    private static IEnumerable<(int Tab, string Name)> Connected(XElem e) => (e.Children.FirstOrDefault(c => c.Local == "pivotTables")?.Children ?? []).Select(p => (p.Int("tabId") ?? 0, Utf8Numbers.Unescape(p["name"] ?? "")));

    private int[] Keys(XElem e) => [.. Connected(e).Select(c => PivotTables.FirstOrDefault(p => p.Sheet.FileId == c.Tab && string.Equals(p.Table.Name, c.Name, StringComparison.OrdinalIgnoreCase))?.Table.Key ?? 0).Where(k => k > 0)];

    private SlicerFilter? SlicerFilterOf(string part, string xml)
    {
        var e = XmlParser.Parse(xml);
        if (e.Children.FirstOrDefault(c => c.Local == "data")?.Children.FirstOrDefault(c => c.Local == "tabular") is not { } t) return null;
        var keys = Keys(e);
        var f = new SlicerFilter(Utf8Numbers.Unescape(e["name"] ?? ""), Utf8Numbers.Unescape(e["sourceName"] ?? ""))
        {
            Cache = keys.Length > 0 ? Pivot(keys[0])!.Table.Cache.Id : 0, Tables = keys, Descending = t["sortOrder"] == "descending", SortByCustomLists = t.Bool("customListSort") ?? true, ShowMissing = t.Bool("showMissing") ?? true,
            CrossFilter = t["crossFilter"] switch { "none" => SlicerCrossFilter.None, "showItemsWithNoData" => SlicerCrossFilter.ShowItemsWithNoData, _ => SlicerCrossFilter.ShowItemsWithDataAtTop }, Part = part,
        };
        f.SetSource(xml);
        return f;
    }

    private static DateTime? Day(string? s) => DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out var d) ? d : null;

    private TimelineFilter? TimelineFilterOf(string part, string xml)
    {
        var e = XmlParser.Parse(xml);
        if (e.Children.FirstOrDefault(c => c.Local == "state") is not { } s) return null;
        var keys = Keys(e);
        XElem? chosen = s.Children.FirstOrDefault(c => c.Local == "selection"), bounds = s.Children.FirstOrDefault(c => c.Local == "bounds");
        var f = new TimelineFilter(Utf8Numbers.Unescape(e["name"] ?? ""), Utf8Numbers.Unescape(e["sourceName"] ?? ""))
        {
            Cache = keys.Length > 0 ? Pivot(keys[0])!.Table.Cache.Id : 0, Tables = keys, From = Day(chosen?["startDate"]), To = Day(chosen?["endDate"]), First = Day(bounds?["startDate"]) ?? default, Last = Day(bounds?["endDate"]) ?? default, Part = part,
        };
        f.SetSource(xml);
        return f;
    }

    private List<(int Tab, string Table, string Field)>? _sliced;

    /// <summary>The fields of a pivot table of the file that slicers filter. Asked while a table is read, so it looks at the parts only.</summary>
    internal Seq<int> SlicedFields(int tab, string table, PivotCache cache)
    {
        if (_sliced is null)
        {
            _sliced = [];
            foreach (var r in Package.RelsOf(MainPart))
                if (r is { Kind: "slicerCache", External: false } && Package.Exists(r.Target))
                    try
                    {
                        var e = Package.ReadXml(r.Target)!;
                        foreach (var c in Connected(e)) _sliced.Add((c.Tab, c.Name, Utf8Numbers.Unescape(e["sourceName"] ?? "")));
                    }
                    catch (InvalidDataException) { }
        }
        return Seq<int>.Of(_sliced.Where(s => s.Tab == tab && string.Equals(s.Table, table, StringComparison.OrdinalIgnoreCase)).Select(s => cache.FieldIndex(s.Field)).Where(f => f >= 0).Distinct());
    }

    /// <summary>The slicers and timelines lying on a sheet.</summary>
    internal void ReadSlicers(Worksheet s)
    {
        var slicers = new List<SheetSlicer>();
        var timelines = new List<SheetTimeline>();
        foreach (var r in Package.RelsOf(s.Part!))
        {
            if (r.External || r.Kind is not ("slicer" or "timeline") || !Package.Exists(r.Target)) continue;
            try
            {
                var xml = Package.ReadText(r.Target);
                foreach (var e in XmlParser.Parse(xml).Children)
                {
                    string name = Utf8Numbers.Unescape(e["name"] ?? ""), cache = Utf8Numbers.Unescape(e["cache"] ?? "");
                    var caption = e["caption"] is { } c ? Utf8Numbers.Unescape(c) : null;
                    if (e.Local == "slicer")
                    {
                        var x = new SheetSlicer(name, cache)
                        {
                            Caption = caption, ShowCaption = e.Bool("showCaption") ?? true, Columns = Math.Clamp(e.Int("columnCount") ?? 1, 1, 20000), RowHeight = e.Long("rowHeight") ?? 241300, StyleName = e["style"], FirstItem = e.Int("startItem") ?? 0, Locked = e.Bool("lockedPosition") ?? false,
                        };
                        x.SetSource(xml[e.Start..e.End]);
                        slicers.Add(x);
                    }
                    else if (e.Local == "timeline")
                    {
                        var x = new SheetTimeline(name, cache)
                        {
                            Caption = caption, Level = (TimelineLevel)Math.Clamp(e.Int("level") ?? 2, 0, 3), ShowCaption = e.Bool("showHeader") ?? true, ShowSelection = e.Bool("showSelectionLabel") ?? true, ShowLevel = e.Bool("showTimeLevel") ?? true,
                            ShowScrollBar = e.Bool("showHorizontalScrollbar") ?? true, StyleName = e["style"], ScrolledTo = Day(e["scrollPosition"]),
                        };
                        x.SetSource(xml[e.Start..e.End]);
                        timelines.Add(x);
                    }
                }
            }
            catch (InvalidDataException) { }
        }
        (s.Slicers, s.Timelines) = (Seq<SheetSlicer>.Of(slicers), Seq<SheetTimeline>.Of(timelines));
    }

    // ───────────── asking ─────────────

    /// <summary>The buttons of a slicer in the order shown; empty when it filters no pivot table of this workbook.</summary>
    public IReadOnlyList<SlicerButton> SlicerButtons(SheetSlicer slicer)
    {
        if (SlicerFilters.IndexOf(f => string.Equals(f.Name, slicer.Filter, StringComparison.OrdinalIgnoreCase)) is not (>= 0 and var i)) return [];
        var filter = SlicerFilters[i];
        var buttons = Buttons(filter);
        return filter.CrossFilter == SlicerCrossFilter.ShowItemsWithDataAtTop ? [.. buttons.Where(b => b.HasData), .. buttons.Where(b => !b.HasData)] : buttons;
    }

    /// <summary>All items of the field of a slicer by name, each with what the connected tables show.</summary>
    internal List<SlicerButton> Buttons(SlicerFilter filter)
    {
        var tables = ((IEnumerable<int>)filter.Tables).Select(k => Pivot(k)?.Table).OfType<PivotTable>().ToArray();
        if (tables.Length == 0 || tables[0].Cache.FieldIndex(filter.FieldName) is not (>= 0 and var field)) return [];
        var t = tables[0];
        var data = t.Cache.HasRecords ? PivotFilters.WithData(tables, field) : null;
        var values = t.Cache.Items(field);
        var order = Enumerable.Range(0, values.Count).Where(i => filter.ShowMissing || !t.Cache.IsUnused(field, i)).ToList();
        if (!t.Cache.IsOrdered(field)) order.Sort((a, b) => PivotOrder.Compare(values[a], values[b], Culture, filter.SortByCustomLists) is not 0 and var c ? c : a.CompareTo(b));
        if (filter.Descending) order.Reverse();
        var shown = WorkbookEditor.Chosen(t, field);
        return [.. order.Select(i => new SlicerButton(i, t.ItemText(field, i), shown.Contains(i), data is null || (i < data.Length && data[i])))];
    }

    // ───────────── writing ─────────────

    /// <summary>The choice made in slicers follows the pivot tables: it is written again once any of them was.</summary>
    internal bool SlicersTouched { get; set; }

    private static string Date(DateTime d) => d.ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture);

    /// <summary>The list of slicers (or timelines) of a sheet; gives the extension that links it, null when there is none.</summary>
    internal string? SlicerPart(Worksheet s, bool timelines)
    {
        var kind = timelines ? "timeline" : "slicer";
        var part = s.Part!;
        var old = Package.RelsOf(part).Where(r => r.Kind == kind && !r.External).ToArray();
        var count = timelines ? s.Timelines.Count : s.Slicers.Count;
        if (count == 0)
        {
            foreach (var r in old) Unlink(part, r);
            return null;
        }
        var target = old.FirstOrDefault(r => Package.Exists(r.Target))?.Target ?? FreshPart(timelines ? "xl/timelines/timeline" : "xl/slicers/slicer", ".xml");
        var ns = timelines ? X15 : X14;
        var body = timelines ? string.Concat(((IEnumerable<SheetTimeline>)s.Timelines).Select(t => t.SourceXml ?? Tag(t, "timeline").Set("name", Utf8Numbers.Escape(t.Name)).Set("cache", Utf8Numbers.Escape(t.Filter)).Set("caption", t.Caption is null ? null : Utf8Numbers.Escape(t.Caption))
                .Flag("showHeader", t.ShowCaption, true).Flag("showSelectionLabel", t.ShowSelection, true).Flag("showTimeLevel", t.ShowLevel, true).Flag("showHorizontalScrollbar", t.ShowScrollBar, true).Set("level", (int)t.Level).Set("selectionLevel", (int)t.Level)
                .Set("scrollPosition", t.ScrolledTo is { } at ? Date(at) : null).Set("style", t.StyleName).Write(true)))
            : string.Concat(((IEnumerable<SheetSlicer>)s.Slicers).Select(x => x.SourceXml ?? Tag(x, "slicer").Set("name", Utf8Numbers.Escape(x.Name)).Set("cache", Utf8Numbers.Escape(x.Filter)).Set("caption", x.Caption is null ? null : Utf8Numbers.Escape(x.Caption)).Set("startItem", x.FirstItem == 0 ? null : x.FirstItem)
                .Set("columnCount", x.Columns == 1 ? null : x.Columns).Flag("showCaption", x.ShowCaption, true).Set("style", x.StyleName).Flag("lockedPosition", x.Locked).Set("rowHeight", x.RowHeight.ToString(CultureInfo.InvariantCulture)).Write(true)));
        var (head, tail) = ($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<{kind}s xmlns=\"{ns}\">", $"</{kind}s>");
        if (Package.Exists(target))
        {
            var xml = Package.ReadText(target);
            var root = XmlParser.Parse(xml);
            if (StylesWriter.Prefix(xml, root).Length == 0 && root.ContentEnd > root.ContentStart) (head, tail) = (xml[..root.ContentStart], xml[root.ContentEnd..]);
        }
        Package.SetText(target, head + body + tail, $"application/vnd.ms-excel.{kind}+xml");
        var id = Package.AddRel(part, (timelines ? TimelineRel : SlicerRel) + kind, target);
        return timelines ? $"<ext uri=\"{{7E03D99C-DC04-49d9-9315-930204A7B6E9}}\" xmlns:x15=\"{X15}\" xmlns:r=\"{Namespaces.R}\"><x15:timelineRefs><x15:timelineRef r:id=\"{id}\"/></x15:timelineRefs></ext>"
            : $"<ext uri=\"{{A8765BA9-456A-4dab-B4F3-ACF838C121DE}}\" xmlns:x14=\"{X14}\" xmlns:r=\"{Namespaces.R}\"><x14:slicerList><x14:slicer r:id=\"{id}\"/></x14:slicerList></ext>";

        // attributes of another namespace (their own marks of versions) only mean something in the part they come from
        static StartTag Tag(SheetItem item, string name) => item.OriginXml is { } o ? StartTag.Parse(o[..(o.IndexOf('>') + 1)]) : new StartTag(name);
    }

    /// <summary>What slicers and timelines filter, and the links to it in workbook.xml.</summary>
    private void WriteSlicerFilters()
    {
        if (!SlicersTouched || (_slicerFilters is null && _timelineFilters is null && !Package.RelsOf(MainPart).Any(r => r.Kind is "slicerCache" or "timelineCache"))) return;
        SlicersTouched = false;
        for (var i = 0; i < SlicerFilters.Count; i++)
        {
            var f = SlicerFilters[i];
            var part = f.Part is { } known && HasPart(known) ? known : FreshPart("xl/slicerCaches/slicerCache", ".xml");
            Revive(part);
            var xml = SlicerXml(f);
            if (!Package.Exists(part) || Package.ReadText(part) != xml) Package.SetText(part, xml, "application/vnd.ms-excel.slicerCache+xml");
            Package.AddRel(MainPart, SlicerRel + "slicerCache", part);
            if (f.Part != part) SlicerFilters = SlicerFilters.SetAt(i, f with { Part = part });
        }
        for (var i = 0; i < TimelineFilters.Count; i++)
        {
            var f = TimelineFilters[i];
            var part = f.Part is { } known && HasPart(known) ? known : FreshPart("xl/timelineCaches/timelineCache", ".xml");
            Revive(part);
            var xml = TimelineXml(f);
            if (!Package.Exists(part) || Package.ReadText(part) != xml) Package.SetText(part, xml, "application/vnd.ms-excel.timelineCache+xml");
            Package.AddRel(MainPart, TimelineRel + "timelineCache", part);
            if (f.Part != part) TimelineFilters = TimelineFilters.SetAt(i, f with { Part = part });
        }
        // slicers of tables have parts of the same kind: only what was a filter here goes
        foreach (var r in Package.RelsOf(MainPart).Where(r => r is { Kind: "slicerCache" or "timelineCache", External: false }).ToArray())
            if (SlicerFilters.IndexOf(f => string.Equals(f.Part, r.Target, StringComparison.OrdinalIgnoreCase)) < 0 && TimelineFilters.IndexOf(f => string.Equals(f.Part, r.Target, StringComparison.OrdinalIgnoreCase)) < 0
                && (r.Kind == "timelineCache" || HasButtons(r.Target))) Unlink(MainPart, r);
        LinkFilters();

        bool HasButtons(string part)
        {
            try
            {
                return Package.ReadXml(part)?.Descendants().Any(d => d.Local == "tabular") == true;
            }
            catch (InvalidDataException)
            {
                return false; // nobody knows whose it is: it stays
            }
        }
    }

    /// <summary>The extensions of workbook.xml that name the parts.</summary>
    private void LinkFilters()
    {
        var xml = Package.ReadText(MainPart);
        var root = XmlParser.Parse(xml);
        var p = StylesWriter.Prefix(xml, root);
        var rel = FrameWriter.PrefixOf(xml, root, Namespaces.R) ?? "r";
        var rels = Package.RelsOf(MainPart);
        var slicers = string.Concat(rels.Where(r => r.Kind == "slicerCache").Select(r => $"<x14:slicerCache {rel}:id=\"{r.Id}\"/>"));
        var timelines = string.Concat(rels.Where(r => r.Kind == "timelineCache").Select(r => $"<x15:timelineCacheRef {rel}:id=\"{r.Id}\"/>"));
        var old = root.Child("x:extLst");
        var sb = new StringBuilder();
        if (slicers.Length > 0) sb.Append($"<{p}ext uri=\"{{BBE1A952-AA13-448e-AADC-164F8A28A991}}\" xmlns:x14=\"{X14}\"><x14:slicerCaches>{slicers}</x14:slicerCaches></{p}ext>");
        if (timelines.Length > 0) sb.Append($"<{p}ext uri=\"{{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}}\" xmlns:x15=\"{X15}\"><x15:timelineCacheRefs>{timelines}</x15:timelineCacheRefs></{p}ext>");
        // the slicers of tables may be listed in the newer extension: that one stays
        foreach (var e in old?.Children ?? [])
            if (e["uri"] is not ("{BBE1A952-AA13-448e-AADC-164F8A28A991}" or "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}")) sb.Append(xml, e.Start, e.End - e.Start);
        var text = sb.Length == 0 ? "" : $"<{p}extLst>{sb}</{p}extLst>";
        var next = old is null ? xml.Insert(root.ContentEnd, text) : string.Concat(xml.AsSpan(0, old.Start), text, xml.AsSpan(old.End));
        if (next != xml) Package.SetText(MainPart, next);
    }

    private string TablesXml(Seq<int> keys, string p) =>
        ((IEnumerable<int>)keys).Select(k => Pivot(k)).OfType<PivotPlace>().ToArray() is { Length: > 0 } list ? $"<{p}pivotTables>{string.Concat(list.Select(x => new StartTag(p + "pivotTable").Set("tabId", x.Sheet.FileId).Set("name", Utf8Numbers.Escape(x.Table.Name)).Write(true)))}</{p}pivotTables>" : "";

    /// <summary>The number slicers know the data by; it stands in the extension of the cache.</summary>
    private uint SlicerId(Seq<int> tables, uint known) => tables.Count > 0 && Pivot(tables[0]) is { } p ? p.Table.Cache.SlicerId : known;

    private string SlicerXml(SlicerFilter f)
    {
        var origin = f.OriginXml;
        var root = origin is null ? null : XmlParser.Parse(origin);
        var p = root is null ? "" : StylesWriter.Prefix(origin!, root);
        var tag = (root is null ? new StartTag("slicerCacheDefinition").Set("xmlns", X14) : StartTag.Parse(origin![root.Start..root.ContentStart])).Set("name", Utf8Numbers.Escape(f.Name)).Set("sourceName", Utf8Numbers.Escape(f.FieldName));
        var was = root?.Children.FirstOrDefault(c => c.Local == "data")?.Children.FirstOrDefault(c => c.Local == "tabular");
        var data = (was is null ? new StartTag(p + "tabular") : StartTag.Parse(origin![was.Start..was.ContentStart])).Set("pivotCacheId", SlicerId(f.Tables, uint.TryParse(was?["pivotCacheId"], out var known) ? known : 0).ToString(CultureInfo.InvariantCulture))
            .Set("sortOrder", f.Descending ? "descending" : null).Flag("customListSort", f.SortByCustomLists, true).Flag("showMissing", f.ShowMissing, true)
            .Set("crossFilter", f.CrossFilter switch { SlicerCrossFilter.None => "none", SlicerCrossFilter.ShowItemsWithNoData => "showItemsWithNoData", _ => null });
        var buttons = f.Tables.Count == 0 ? [] : Buttons(f with { ShowMissing = true });
        var items = buttons.Count == 0 && was is not null ? origin![was.ContentStart..was.ContentEnd]
            : $"<{p}items count=\"{buttons.Count}\">{string.Concat(buttons.Select(b => new StartTag(p + "i").Set("x", b.Item).Flag("s", b.Selected).Flag("nd", !b.HasData).Write(true)))}</{p}items>";
        var rest = root is null ? "" : string.Concat(root.Children.Where(c => c.Local is not ("pivotTables" or "data")).Select(c => origin![c.Start..c.End]));
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n{tag.Write(false)}{TablesXml(f.Tables, p)}<{p}data>{data.Write(false)}{items}{data.End}</{p}data>{rest}{tag.End}";
    }

    private string TimelineXml(TimelineFilter f)
    {
        var origin = f.OriginXml;
        var root = origin is null ? null : XmlParser.Parse(origin);
        var p = root is null ? "" : StylesWriter.Prefix(origin!, root);
        var tag = (root is null ? new StartTag("timelineCacheDefinition").Set("xmlns", X15) : StartTag.Parse(origin![root.Start..root.ContentStart])).Set("name", Utf8Numbers.Escape(f.Name)).Set("sourceName", Utf8Numbers.Escape(f.FieldName));
        var was = root?.Children.FirstOrDefault(c => c.Local == "state");
        var state = (was is null ? new StartTag(p + "state").Set("minimalRefreshVersion", 6).Set("lastRefreshVersion", 6) : StartTag.Parse(origin![was.Start..was.ContentStart]))
            .Set("pivotCacheId", SlicerId(f.Tables, uint.TryParse(was?["pivotCacheId"], out var known) ? known : 0).ToString(CultureInfo.InvariantCulture)).Set("filterType", f.From is null ? "unknown" : "dateBetween");
        var rest = root is null ? "" : string.Concat(root.Children.Where(c => c.Local is not ("pivotTables" or "state")).Select(c => origin![c.Start..c.End]));
        var selection = f is { From: { } a, To: { } b } ? $"<{p}selection startDate=\"{Date(a)}\" endDate=\"{Date(b)}\"/>" : "";
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n{tag.Write(false)}{TablesXml(f.Tables, p)}{state.Write(false)}{selection}<{p}bounds startDate=\"{Date(f.First)}\" endDate=\"{Date(f.Last)}\"/>{state.End}{rest}{tag.End}";
    }
}
