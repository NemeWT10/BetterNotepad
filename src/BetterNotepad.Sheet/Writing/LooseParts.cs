using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Writing;

namespace BetterNotepad.Sheet;

/// <summary>
/// Parts of drawings between two savings. A new chart or picture gets its parts at once, so a view can read them like those of the
/// file; undo brings parts back that a saving took out. Nothing links such loose parts to a sheet: the next saving either takes them
/// into the sheet's drawing or puts them aside again.
/// </summary>
public sealed partial class Workbook
{
    private readonly HashSet<string> _loose = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, List<Relationship>> _unlinked = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>A drawing part of its own for one new object; <paramref name="content"/> makes the object's XML and may link parts from the given owner.</summary>
    internal SheetDrawing LooseDrawing(DrawingAnchor anchor, Func<string, string> content)
    {
        var owner = FreshPart("xl/drawings/drawing", ".xml");
        Package.SetText(owner, "", "application/vnd.openxmlformats-officedocument.drawing+xml");
        _loose.Add(owner);
        var inside = content(owner);
        if (!inside.Contains("clientData", StringComparison.Ordinal)) inside += "<xdr:clientData/>";
        var text = $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<xdr:wsDr xmlns:xdr=\"{Namespaces.Xdr}\" xmlns:a=\"{Namespaces.A}\" xmlns:r=\"{Namespaces.R}\">{PartsWriter.AnchorXml(anchor, inside)}</xdr:wsDr>";
        Package.SetText(owner, text);
        return Reading.PartsReader.DrawingsOf(Package, owner, text) is { Count: 1 } d ? d[0] : throw new ArgumentException("The XML is no drawing object.");
    }

    /// <summary>Stores a part a loose drawing links; gives the link's id.</summary>
    internal string LoosePart(string owner, string kind, string prefix, string extension, byte[] data, string contentType)
    {
        var part = FreshPart(prefix, extension);
        Package.SetPart(part, data, contentType);
        _loose.Add(part);
        if (IsChart(part)) ChartOrigins[part] = (System.Text.Encoding.UTF8.GetString(data), ChartChanges.Count);
        return Package.AddRel(owner, kind, part);
    }

    // ───────────── formulas in charts ─────────────

    /// <summary>
    /// The XML charts were read or made with, and how many of <see cref="ChartChanges"/> had happened before. The present text is always
    /// computed from here, so undo needs nothing of its own.
    /// </summary>
    internal Dictionary<string, (string Xml, int From)> ChartOrigins { get; } = new(StringComparer.OrdinalIgnoreCase);

    internal static bool IsChart(string part) => part.StartsWith("xl/charts/chart", StringComparison.OrdinalIgnoreCase) && part.EndsWith(".xml", StringComparison.OrdinalIgnoreCase);

    internal static bool IsPivotSource(string part) => part.StartsWith("xl/pivotCache/pivotCacheDefinition", StringComparison.OrdinalIgnoreCase) && part.EndsWith(".xml", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// The XML of a chart (<see cref="SheetDrawing.Target"/>) with its formulas as they read now: rows may have been inserted or sheets
    /// renamed since it was saved.
    /// </summary>
    public string ChartXml(string part)
    {
        if (!ChartOrigins.TryGetValue(part, out var origin))
        {
            if (ChartChanges.Count == 0) return Package.ReadText(part);
            ChartOrigins[part] = origin = (Package.ReadText(part), 0);
        }
        if (origin.From >= ChartChanges.Count) return origin.Xml;
        var changes = ((IEnumerable<Formulas.StructureChange>)ChartChanges).Skip(origin.From).ToArray();
        return IsChart(part) ? ChartFormulas(origin.Xml, changes) : PivotSource(origin.Xml, changes);
    }

    /// <summary>Where a pivot table reads from: a range of a sheet, or a table by its name.</summary>
    private static string PivotSource(string xml, Formulas.StructureChange[] changes)
    {
        if (XmlParser.Parse(xml).Descendant("x:worksheetSource") is not { } e || e["r:id"] is not null) return xml;
        var tag = StartTag.Parse(xml[e.Start..e.ContentStart]);
        if (e["name"] is { } table)
        {
            foreach (var c in changes) table = Formulas.References.Adjust(table, "", c);
            tag.Set("name", table);
        }
        else if (e["sheet"] is { } sheet && CellRange.Parse(e["ref"]) is { } range)
        {
            // a source that is gone keeps its old name: the pivot table still shows its cells
            if (SourceRange(sheet, range, changes) is not { } now) return xml;
            tag.Set("sheet", now.Sheet).Set("ref", now.Range.ToString());
        }
        else return xml;
        return string.Concat(xml.AsSpan(0, e.Start), tag.Write(e.ContentStart == e.End), xml.AsSpan(e.ContentStart));
    }

    /// <summary>Where a range of a sheet is after some changes; null when it is gone.</summary>
    private static (string Sheet, CellRange Range)? SourceRange(string sheet, CellRange range, Formulas.StructureChange[] changes)
    {
        var f = Formulas.ReferenceText.Write(new Formulas.RefInfo(null, sheet, null, Formulas.RefKind.Range, new Formulas.RefPart(range.Top, range.Left, true, true), new Formulas.RefPart(range.Bottom, range.Right, true, true)));
        foreach (var c in changes) f = Formulas.References.Adjust(f, "", c);
        return Formulas.Tokenizer.Tokenize(f) is [{ Kind: Formulas.TokenKind.Reference, Ref: { Sheet: { } now, Kind: Formulas.RefKind.Range or Formulas.RefKind.Cell } r }] ? (now, new CellRange(r.A.Row, r.A.Column, r.B.Row, r.B.Column)) : null;
    }

    private static string ChartFormulas(string xml, Formulas.StructureChange[] changes) => ChartFormula().Replace(PivotChartSource(xml, changes), m =>
    {
        var f = XmlText.Decode(m.Groups[2].Value);
        foreach (var c in changes) f = Formulas.References.Adjust(f, "", c);
        return m.Groups[1].Value + XmlText.Content(f) + m.Groups[3].Value;
    });

    /// <summary>The name of the pivot table a chart shows has the name of its sheet in it.</summary>
    private static string PivotChartSource(string xml, Formulas.StructureChange[] changes)
    {
        if (!xml.Contains("pivotSource>", StringComparison.Ordinal) || Pivots.PivotCharts.SourceOf(xml) is not { } source) return xml;
        var sheet = source.Sheet;
        foreach (var c in changes)
            if (c is Formulas.RenameSheet r && string.Equals(r.Sheet, sheet, StringComparison.OrdinalIgnoreCase)) sheet = r.NewName;
        return sheet == source.Sheet ? xml : Pivots.PivotCharts.WithSource(xml, sheet, source.Table);
    }

    [System.Text.RegularExpressions.GeneratedRegex("(<(?:\\w+:)?f(?: [^>]*)?>)([^<]*)(</(?:\\w+:)?f>)")]
    private static partial System.Text.RegularExpressions.Regex ChartFormula();

    /// <summary>A chart for a copy of its sheet: the same look, its formulas mean the copy.</summary>
    internal SheetDrawing CopyChart(SheetDrawing d, string from, string to) => CopyChart(d, xml => ChartFormulas(xml, [new Formulas.RenameSheet(from, to)]));

    /// <summary>The same chart with another definition; what belongs to it (colors, styles) comes along.</summary>
    internal SheetDrawing CopyChart(SheetDrawing d, Func<string, string> change)
    {
        if (d.Target is not { } chart || !Package.Exists(chart) || !IsChart(chart)) return d with { };
        return LooseDrawing(d.Anchor, owner =>
        {
            var id = LoosePart(owner, "chart", "xl/charts/chart", ".xml", System.Text.Encoding.UTF8.GetBytes(change(ChartXml(chart))), Package.ContentTypeOf(chart));
            var copy = Package.RelById(owner, id)!.Target;
            foreach (var r in Package.RelsOf(chart).ToArray())
            {
                var target = r.Target;
                if (r is { External: false, Kind: not "image" } && Package.Exists(target))
                {
                    var dot = target.LastIndexOf('.');
                    target = FreshPart(target[..dot].TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9'), target[dot..]);
                    Package.SetPart(target, Package.ReadBytes(r.Target), Package.ContentTypeOf(r.Target));
                    _loose.Add(target);
                }
                Package.RestoreRel(copy, r with { Target = target });
            }
            return Office.Charts.ChartBuilder.SheetFrame(id, d.Id, d.Name);
        });
    }

    /// <summary>After undo or redo: what the drawings of a sheet show has to be readable again (null = of all sheets).</summary>
    internal void ReviveParts(Worksheet? sheet)
    {
        foreach (var s in sheet is null ? _sheets : [sheet])
            foreach (var d in s.Drawings)
            {
                if (d.Part is null) continue;
                Revive(d.Part);
                if (d.OriginXml is { } xml && _unlinked.TryGetValue(d.Part, out var links))
                    foreach (var r in links)
                        if (xml.Contains('"' + r.Id + '"') && Package.RestoreRel(d.Part, r)) Revive(r.Target);
                if (d.Target is not null) Revive(d.Target);
            }
    }

    internal void Revive(string part)
    {
        if (Package.Exists(part) || !Attic.TryGetValue(part, out var s)) return;
        Package.SetPart(part, s.Data, s.ContentType);
        _loose.Add(part);
        foreach (var r in s.Rels)
        {
            Package.RestoreRel(part, r);
            if (!r.External) Revive(r.Target);
        }
    }

    /// <summary>Takes a link out of a part, and what it linked when nobody else needs that.</summary>
    internal void Unlink(string part, Relationship link)
    {
        if (!_unlinked.TryGetValue(part, out var links)) _unlinked[part] = links = [];
        if (!links.Contains(link)) links.Add(link);
        Package.RemoveRel(part, link.Id);
        if (!IsLinked(link.Target)) Stash(link.Target);
    }

    /// <summary>Takes a part (and what only it links) out of the package and keeps it for undo.</summary>
    internal void Stash(string part)
    {
        if (!Package.Exists(part)) return;
        var rels = Package.RelsOf(part).ToArray();
        Attic[part] = new StashedPart(Package.ReadBytes(part), Package.ContentTypeOf(part), rels);
        Package.RemovePart(part);
        foreach (var r in rels)
            if (!r.External && !IsLinked(r.Target)) Stash(r.Target);
    }

    private bool IsLinked(string target) => Package.PartNames.Any(p => !p.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) && Package.RelsOf(p).Any(r => !r.External && string.Equals(r.Target, target, StringComparison.OrdinalIgnoreCase)));

    private void StashLooseParts()
    {
        foreach (var p in _loose.ToArray())
            if (!IsLinked(p)) Stash(p);
        _loose.Clear();
    }
}
