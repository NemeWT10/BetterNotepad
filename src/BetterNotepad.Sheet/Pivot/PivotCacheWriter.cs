using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Reading;
using BetterNotepad.Sheet.Writing;

namespace BetterNotepad.Sheet.Pivots;

/// <summary>Writes pivotCacheDefinition and pivotCacheRecords. What the file had and this program does not know is taken over.</summary>
internal static class PivotCacheWriter
{
    private const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";

    /// <summary>The definition. <paramref name="listed"/> says which columns list their values; <paramref name="records"/> is the id of the link to the records, null = without them.</summary>
    public static string Definition(PivotCache c, bool[] listed, string? records, Func<string, int, int> formatId)
    {
        var origin = c.OriginXml;
        var root = origin is null ? null : XmlParser.Parse(origin);
        var p = root is null ? "" : StylesWriter.Prefix(origin!, root);
        var tag = root is null ? new StartTag("pivotCacheDefinition").Set("xmlns", Namespaces.X).Set("xmlns:r", Namespaces.R) : StartTag.Parse(origin![root.Start..root.ContentStart]);
        var rel = root is null ? "r" : FrameWriter.PrefixOf(origin!, root, Namespaces.R) ?? "r";
        if (root is not null && rel == "r" && FrameWriter.PrefixOf(origin!, root, Namespaces.R) is null) tag.Set("xmlns:r", Namespaces.R);
        tag.Set(rel + ":id", records).Flag("saveData", c.SaveRecords, true).Flag("refreshOnLoad", c.RefreshOnOpen);
        if (c.Refreshed is { } at) tag.Set("refreshedDate", SheetDates.ToSerial(at)).Set("refreshedDateIso", (string?)null);
        if (root is null) tag.Set("createdVersion", 8);
        if (root is null || c.WasRefreshed) tag.Set("refreshedVersion", 8);
        if (root is null) tag.Set("minRefreshableVersion", 3);
        tag.Set("recordCount", records is null && c.Rows is null ? null : c.RecordCount).Set("missingItemsLimit", c.KeepMissingItems);
        var sb = new StringBuilder(Head).Append(tag.Write(false));
        sb.Append(Source(c.Source, root?.Child("x:cacheSource"), origin, p));
        sb.Append($"<{p}cacheFields count=\"{c.Fields.Count}\">");
        for (var i = 0; i < c.Fields.Count; i++) Field(sb, c, i, listed[i], p, formatId);
        sb.Append($"</{p}cacheFields>");
        if (c.CalculatedItems.Count > 0)
        {
            sb.Append($"<{p}calculatedItems count=\"{c.CalculatedItems.Count}\">");
            foreach (var item in c.CalculatedItems)
                sb.Append(item.SourceXml ?? new StartTag(p + "calculatedItem").Set("formula", Utf8Numbers.Escape(item.Formula)).Write(false)
                    + $"<{p}pivotArea cacheIndex=\"1\" outline=\"0\" fieldPosition=\"0\"><{p}references count=\"1\"><{p}reference field=\"{item.Field}\" count=\"1\"><{p}x v=\"{item.Item}\"/></{p}reference></{p}references></{p}pivotArea></{p}calculatedItem>");
            sb.Append($"</{p}calculatedItems>");
        }
        if (root is not null)
            foreach (var e in root.Children)
                if (e.Name is not ("x:cacheSource" or "x:cacheFields" or "x:calculatedItems" or "x:extLst")) sb.Append(origin, e.Start, e.End - e.Start);
        // slicers find the data by a number of its own
        var id = c.SlicerId == 0 ? null : c.SlicerId.ToString(CultureInfo.InvariantCulture);
        var old = root?.Child("x:extLst");
        var others = string.Concat((old?.Children ?? []).Where(x => x.Child("x14:pivotCacheDefinition") is null).Select(x => origin![x.Start..x.End]));
        var mine = (old?.Children ?? []).FirstOrDefault(x => x.Child("x14:pivotCacheDefinition") is not null)?.Child("x14:pivotCacheDefinition");
        if (mine is not null || id is not null)
        {
            var own = (mine is null ? new StartTag("x14:pivotCacheDefinition") : StartTag.Parse(origin![mine.Start..mine.ContentStart])).Set("pivotCacheId", id);
            others = $"<{p}ext uri=\"{{725AE2AE-9491-48be-B2B4-4EB974FC3084}}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">{(mine is null || mine.ContentStart == mine.End ? own.Write(true) : own.Write(false) + origin![mine.ContentStart..mine.End])}</{p}ext>" + others;
        }
        if (others.Length > 0) sb.Append($"<{p}extLst>{others}</{p}extLst>");
        return sb.Append(tag.End).ToString();
    }

    private static string Source(PivotSource s, XElem? old, string? origin, string p)
    {
        if (s is PivotOutsideSource) return old is null ? $"<{p}cacheSource type=\"worksheet\"/>" : origin![old.Start..old.End];
        var tag = new StartTag(p + "worksheetSource");
        if (s is PivotRangeSource r) tag.Set("ref", r.Range.ToString()).Set("sheet", r.Sheet);
        else if (s is PivotNamedSource n) tag.Set("name", Utf8Numbers.Escape(n.Name)).Set("sheet", n.Sheet);
        return $"<{p}cacheSource type=\"worksheet\">{tag.Write(true)}</{p}cacheSource>";
    }

    private static void Field(StringBuilder sb, PivotCache c, int i, bool listed, string p, Func<string, int, int> formatId)
    {
        var f = c.Fields[i];
        if (f.SourceXml is { } same && (listed == f.Listed.Count > 0 || f.Column < 0))
        {
            sb.Append(same);
            return;
        }
        var slice = f.OriginXml is { } xml ? new PivotSlice(xml) : default;
        var (origin, old) = (slice.Text, slice.Element);
        var tag = old is null ? new StartTag(p + "cacheField") : slice.Tag;
        tag.Set("name", Utf8Numbers.Escape(f.Name)).Set("numFmtId", formatId(f.NumberFormat, f.FormatId)).Set("formula", f.Formula is null ? null : Utf8Numbers.Escape(f.Formula)).Flag("databaseField", f.Column >= 0, true);
        var inside = new StringBuilder();
        if (f.Column >= 0) Shared(inside, c, i, listed, p);
        if (f.Group is not null || f.Parent >= 0) Group(inside, c, i, p);
        if (old is not null)
            foreach (var e in old.Children)
                if (e.Name is not ("x:sharedItems" or "x:fieldGroup")) inside.Append(origin, e.Start, e.End - e.Start);
        sb.Append(tag.Write(inside.Length == 0));
        if (inside.Length > 0) sb.Append(inside).Append(tag.End);
    }

    // ───────────── listed values ─────────────

    private static void Shared(StringBuilder sb, PivotCache c, int i, bool listed, string p)
    {
        var f = c.Fields[i];
        var column = c.Records is { } r && f.Column < r.Columns.Length ? r.Columns[f.Column] : null;
        IReadOnlyList<PivotValue> items = listed ? column?.Index is not null ? column.Items : f.Listed : [];
        var t = new StartTag(p + "sharedItems");
        var content = PivotContent.None;
        double min = double.MaxValue, max = double.MinValue, first = double.MaxValue, last = double.MinValue;
        // values nobody has any more do not count
        if (listed || column?.Numbers is null)
            for (var k = 0; k < items.Count; k++) See(items[k]);
        else if (column.Dates)
            foreach (var n in column.Numbers) See(double.IsNaN(n) ? default : PivotValue.Date(n));
        else
            foreach (var n in column.Numbers) See(double.IsNaN(n) ? default : PivotValue.Of(n));
        bool texts = (content & (PivotContent.Texts | PivotContent.Bools | PivotContent.Errors)) != 0, blanks = (content & PivotContent.Blanks) != 0, numbers = (content & PivotContent.Numbers) != 0, dates = (content & PivotContent.Dates) != 0;
        var kinds = (texts ? 1 : 0) + (numbers ? 1 : 0) + (dates ? 1 : 0);
        t.Flag("containsSemiMixedTypes", texts || blanks || content == PivotContent.None, true);
        if (!numbers && !texts && (dates || blanks)) t.Set("containsNonDate", "0");
        if (dates) t.Set("containsDate", "1");
        if (!texts && content != PivotContent.None) t.Set("containsString", "0");
        if (blanks) t.Set("containsBlank", "1");
        if (kinds > 1) t.Set("containsMixedTypes", "1");
        if (numbers) t.Set("containsNumber", "1");
        if (numbers && (content & PivotContent.Fractions) == 0) t.Set("containsInteger", "1");
        if (numbers && !dates) t.Set("minValue", min).Set("maxValue", max);
        if (dates) t.Set("minDate", Iso(first, c.Region.Date1904)).Set("maxDate", Iso(last == Math.Floor(last) ? last + 1 : last, c.Region.Date1904)); // the end of the last day
        if (listed) t.Set("count", items.Count);
        if ((content & PivotContent.LongTexts) != 0) t.Set("longText", "1");
        if (items.Count == 0)
        {
            sb.Append(t.Write(true));
            return;
        }
        sb.Append(t.Write(false));
        for (var k = 0; k < items.Count; k++) sb.Append(Item(items[k], p, c.Region.Date1904, f.Unused is { } u && k < u.Length && u[k], c.CalculatedItems.IndexOf(x => x.Field == i && x.Item == k) >= 0));
        sb.Append(t.End);

        void See(in PivotValue v)
        {
            switch (v.Kind)
            {
                case PivotValueKind.Number:
                    content |= PivotContent.Numbers;
                    if (v.Number != Math.Floor(v.Number)) content |= PivotContent.Fractions;
                    (min, max) = (Math.Min(min, v.Number), Math.Max(max, v.Number));
                    break;
                case PivotValueKind.Date:
                    content |= PivotContent.Dates;
                    (first, last) = (Math.Min(first, v.Number), Math.Max(last, v.Number));
                    break;
                case PivotValueKind.Text: content |= v.Text.Length > 255 ? PivotContent.Texts | PivotContent.LongTexts : PivotContent.Texts; break;
                case PivotValueKind.Bool: content |= PivotContent.Bools; break;
                case PivotValueKind.Error: content |= PivotContent.Errors; break;
                default: content |= PivotContent.Blanks; break;
            }
        }
    }

    public static string Item(in PivotValue v, string p, bool date1904, bool unused = false, bool calculated = false)
    {
        var t = v.Kind switch
        {
            PivotValueKind.Number => new StartTag(p + "n").Set("v", v.Number), PivotValueKind.Date => new StartTag(p + "d").Set("v", Iso(v.Number, date1904)), PivotValueKind.Text => new StartTag(p + "s").Set("v", Utf8Numbers.Escape(v.Text)),
            PivotValueKind.Bool => new StartTag(p + "b").Set("v", v.Number != 0 ? "1" : "0"), PivotValueKind.Error => new StartTag(p + "e").Set("v", CellValue.ErrorText(v.Error)), _ => new StartTag(p + "m"),
        };
        if (unused) t.Set("u", "1");
        if (calculated) t.Set("f", "1");
        return t.Write(true);
    }

    public static string Iso(double serial, bool date1904) => (SheetDates.FromSerial(serial, date1904) ?? new DateTime(1900, 1, 1)).AddMilliseconds(500).ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture);

    // ───────────── groups ─────────────

    private static void Group(StringBuilder sb, PivotCache c, int i, string p)
    {
        var f = c.Fields[i];
        var tag = new StartTag(p + "fieldGroup").Set("par", f.Parent >= 0 ? f.Parent : null).Set("base", f.Group?.Base);
        if (f.Group is null)
        {
            sb.Append(tag.Write(true));
            return;
        }
        sb.Append(tag.Write(false));
        switch (f.Group)
        {
            case PivotNumberGrouping n:
                sb.Append(new StartTag(p + "rangePr").Flag("autoStart", n.AutoStart, true).Flag("autoEnd", n.AutoEnd, true).Set("startNum", n.Start).Set("endNum", n.End).Set("groupInterval", n.Step == 1 ? null : n.Step).Write(true));
                break;
            case PivotDateGrouping d:
                sb.Append(new StartTag(p + "rangePr").Flag("autoStart", d.AutoStart, true).Flag("autoEnd", d.AutoEnd, true).Set("groupBy", d.Unit.ToString().ToLowerInvariant()).Set("startDate", Iso(d.Start, c.Region.Date1904)).Set("endDate", Iso(d.End, c.Region.Date1904))
                    .Set("groupInterval", d.Days == 1 ? null : d.Days).Write(true));
                break;
            case PivotItemGrouping g:
                sb.Append($"<{p}discretePr count=\"{g.GroupOf.Count}\">");
                foreach (var x in g.GroupOf) sb.Append($"<{p}x v=\"{x}\"/>");
                sb.Append($"</{p}discretePr>");
                break;
        }
        sb.Append($"<{p}groupItems count=\"{f.Groups.Count}\">");
        foreach (var g in f.Groups) sb.Append(Item(g, p, c.Region.Date1904));
        sb.Append($"</{p}groupItems></{p}fieldGroup>");
    }

    // ───────────── records ─────────────

    public static ReadOnlyMemory<byte> Records(PivotCache c, bool[] listed)
    {
        var r = c.Records!;
        var o = new Utf8Buffer(1024 + r.Count * r.Columns.Length * 14);
        o.Raw(Head + $"<pivotCacheRecords xmlns=\"{Namespaces.X}\" xmlns:r=\"{Namespaces.R}\" count=\"{r.Count}\">");
        var byColumn = new bool[r.Columns.Length];
        for (var i = 0; i < c.Fields.Count; i++)
            if (c.Fields[i].Column is >= 0 and var at && at < byColumn.Length) byColumn[at] = listed[i];
        for (var i = 0; i < r.Count; i++)
        {
            o.Raw("<r>"u8);
            for (var k = 0; k < r.Columns.Length; k++)
            {
                var column = r.Columns[k];
                if (byColumn[k] && column.Index is { } index)
                {
                    o.Raw("<x v=\""u8);
                    o.Number(index[i]);
                    o.Raw("\"/>"u8);
                }
                else if (column.Numbers is { } n && !column.Dates)
                    if (double.IsNaN(n[i])) o.Raw("<m/>"u8);
                    else
                    {
                        o.Raw("<n v=\""u8);
                        o.Number(n[i]);
                        o.Raw("\"/>"u8);
                    }
                else o.Raw(Item(column[i], "", c.Region.Date1904));
            }
            o.Raw("</r>"u8);
        }
        o.Raw("</pivotCacheRecords>"u8);
        return o.Written;
    }
}
