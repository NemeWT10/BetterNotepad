using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Pivots;
using BetterNotepad.Sheet.Writing;

namespace BetterNotepad.Sheet;

/// <summary>Pivot tables and their data in the file. What nobody changed keeps its parts byte for byte.</summary>
public sealed partial class Workbook
{
    /// <summary>Caches this workbook has shown or written: one that no pivot table uses any more leaves the file.</summary>
    private readonly HashSet<string> _cacheParts = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Where a pivot table reads from by now: rows may have been inserted, sheets and tables renamed since.</summary>
    internal PivotSource SourceNow(PivotCache c)
    {
        var source = c.Source;
        if (c.SourceAt >= ChartChanges.Count) return source;
        var changes = ((IEnumerable<Formulas.StructureChange>)ChartChanges).Skip(c.SourceAt).ToArray();
        switch (source)
        {
            case PivotNamedSource n:
                foreach (var x in changes)
                {
                    n = n with { Name = Formulas.References.Adjust(n.Name, "", x) };
                    if (x is Formulas.RenameSheet r && string.Equals(n.Sheet, r.Sheet, StringComparison.OrdinalIgnoreCase)) n = n with { Sheet = r.NewName };
                }
                return n;
            case PivotRangeSource { Range: var range } s: return SourceRange(s.Sheet, range, changes) is { } now ? new PivotRangeSource(now.Sheet, now.Range) : source;
            default: return source;
        }
    }

    /// <summary>The part with the data of a cache, written when it is not there yet.</summary>
    internal string PivotCachePart(PivotCache c)
    {
        var listed = c.ListedFields();
        if (c.Written is { } w && HasPart(w.Part) && !listed.Where((l, i) => l && !(i < w.Listed.Length && w.Listed[i])).Any())
        {
            Revive(w.Part);
            _cacheParts.Add(w.Part);
            return w.Part;
        }
        var part = FreshPart("xl/pivotCache/pivotCacheDefinition", ".xml");
        string? records = null;
        // the part has to be there before it can have links
        Package.SetText(part, "", Main + "pivotCacheDefinition+xml");
        if (c is { SaveRecords: true, Records: not null })
        {
            var data = FreshPart("xl/pivotCache/pivotCacheRecords", ".xml");
            Package.SetPart(data, PivotCacheWriter.Records(c, listed), Main + "pivotCacheRecords+xml");
            records = Package.AddRel(part, "pivotCacheRecords", data);
        }
        var xml = PivotCacheWriter.Definition(c with { Source = SourceNow(c) }, listed, records, FormatId);
        Package.SetText(part, xml);
        ChartOrigins[part] = (xml, ChartChanges.Count);
        c.Written = new PivotCache.WrittenPart(part, listed);
        _cacheParts.Add(part);
        return part;
    }

    /// <summary>The number of a format for a part that names it by number; a new one is added to the styles.</summary>
    internal int FormatId(string code, int known)
    {
        if (code == "General") return 0;
        if (known > 0 && FormatCode(known) == code) return known;
        var part = Package.PartByKind(MainPart, "styles");
        var w = new StylesWriter(part is null ? NewWorkbook.Styles : Package.ReadText(part));
        var id = w.NumberFormat(code, null);
        if (!w.HasChanges) return id;
        part ??= "xl/styles.xml";
        Package.SetText(part, w.Write(), Main + "styles+xml");
        Package.AddRel(MainPart, "styles", part);
        return id;
    }

    /// <summary>
    /// Before the first table is written: which columns of the data list their values has to be settled, as all tables over them share the part.
    /// </summary>
    private void SettlePivotCaches()
    {
        foreach (var s in _sheets)
            foreach (var p in s.Pivots)
                if (p.State is { IsValueCreated: true, Value.Table: { Cache: { Rows: { IsValueCreated: true, Value: { } records } } c } t })
                    for (var i = 0; i < t.Fields.Count; i++)
                        if (c.Fields[i] is { Column: >= 0 } f && f.Column < records.Columns.Length && (t.Fields[i].Items.Count > 0 || f.Group is not null || f.Parent >= 0)) records.Columns[f.Column].Share();
    }

    /// <summary>Tables nobody changed follow their data to the part it is in now: slicers and refreshing need them together.</summary>
    private void FollowPivotCaches()
    {
        foreach (var (was, cache) in _pivotCaches ?? [])
        {
            if (cache.Written?.Part is not { } now || string.Equals(now, was, StringComparison.OrdinalIgnoreCase) || !Package.Exists(now)) continue;
            foreach (var s in _sheets)
                foreach (var p in s.Pivots)
                {
                    if (p.Part.Length == 0 || !Package.Exists(p.Part) || (p.State is { IsValueCreated: true, Value.Table.Cache: { } own } && !ReferenceEquals(own, cache))) continue;
                    foreach (var r in Package.RelsOf(p.Part).Where(r => r is { Kind: "pivotCacheDefinition", External: false } && string.Equals(r.Target, was, StringComparison.OrdinalIgnoreCase)).ToArray())
                    {
                        Package.RemoveRel(p.Part, r.Id);
                        Package.AddRel(p.Part, "pivotCacheDefinition", now);
                    }
                }
        }
    }

    /// <summary>The list of caches in workbook.xml: those the pivot tables use now.</summary>
    private void WritePivotCaches()
    {
        if (Package.PartByKind(MainPart, "pivotCacheDefinition") is null && _sheets.TrueForAll(s => s.Pivots.Count == 0)) return;
        FollowPivotCaches();
        var used = Package.PartNames.Where(p => p.StartsWith("xl/pivotTables/", StringComparison.OrdinalIgnoreCase) && p.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)).ToArray()
            .Select(p => (Cache: Package.RelsOf(p).FirstOrDefault(r => r is { Kind: "pivotCacheDefinition", External: false })?.Target, Pivot: p)).Where(x => x.Cache is not null).ToArray();
        var xml = Package.ReadText(MainPart);
        var root = XmlParser.Parse(xml);
        var p = StylesWriter.Prefix(xml, root);
        var rel = FrameWriter.PrefixOf(xml, root, Namespaces.R) ?? "r";
        var old = root.Child("x:pivotCaches");
        var list = new List<string>();
        var known = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var gone = new List<Office.Package.Relationship>();
        foreach (var e in old?.Children ?? [])
        {
            if (Package.RelById(MainPart, e["r:id"]) is not { } link) continue;
            if (_cacheParts.Contains(link.Target) && !Array.Exists(used, u => string.Equals(u.Cache, link.Target, StringComparison.OrdinalIgnoreCase))) gone.Add(link);
            else if (known.Add(link.Target)) list.Add(xml[e.Start..e.End]);
        }
        foreach (var (cache, pivot) in used)
            if (known.Add(cache!)) list.Add(new StartTag(p + "pivotCache").Set("cacheId", Package.ReadXml(pivot)?.Int("cacheId") ?? 0).Set(rel + ":id", Package.AddRel(MainPart, "pivotCacheDefinition", cache!)).Write(true));
        var text = list.Count == 0 ? "" : $"<{p}pivotCaches>{string.Concat(list)}</{p}pivotCaches>";
        if (text != (old is null ? "" : xml[old.Start..old.End]))
        {
            if (old is not null) xml = string.Concat(xml.AsSpan(0, old.Start), text, xml.AsSpan(old.End));
            else
            {
                var at = root.Children.FirstOrDefault(e => e.Name is "x:smartTagPr" or "x:smartTagTypes" or "x:webPublishing" or "x:fileRecoveryPr" or "x:webPublishObjects" or "x:extLst")?.Start ?? root.ContentEnd;
                xml = xml.Insert(at, text);
            }
            Package.SetText(MainPart, xml);
        }
        foreach (var link in gone) Unlink(MainPart, link);
    }
}

