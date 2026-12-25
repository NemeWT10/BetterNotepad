using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Package;

namespace SlidesCorpus.Check;

/// <summary>
/// Looks for what would make PowerPoint repair a file: parts without a type or a link, links to nothing, ids used twice, elements out of order,
/// placeholders the layout does not have, tables whose rows do not fit their grid, animations of shapes that are not there, charts that
/// disagree with their workbook.
/// </summary>
public static class Checker
{
    private const string Pml = "application/vnd.openxmlformats-officedocument.presentationml.", Dml = "application/vnd.openxmlformats-officedocument.drawingml.", Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private static readonly Schema Table = new();
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main", A = "http://schemas.openxmlformats.org/drawingml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", C = "http://schemas.openxmlformats.org/drawingml/2006/chart", P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main", D = "http://schemas.openxmlformats.org/drawingml/2006/diagram", Rel = "http://schemas.openxmlformats.org/package/2006/relationships";

    // What a link of a kind has to lead to.
    private static readonly Dictionary<string, string> Wanted = new()
    {
        ["slideMaster"] = Pml + "slideMaster+xml", ["slideLayout"] = Pml + "slideLayout+xml", ["slide"] = Pml + "slide+xml", ["notesMaster"] = Pml + "notesMaster+xml", ["notesSlide"] = Pml + "notesSlide+xml", ["handoutMaster"] = Pml + "handoutMaster+xml",
        ["presProps"] = Pml + "presProps+xml", ["viewProps"] = Pml + "viewProps+xml", ["tableStyles"] = Pml + "tableStyles+xml", ["commentAuthors"] = Pml + "commentAuthors+xml",
        ["theme"] = "application/vnd.openxmlformats-officedocument.theme+xml", ["chart"] = Dml + "chart+xml", ["diagramData"] = Dml + "diagramData+xml", ["diagramLayout"] = Dml + "diagramLayout+xml", ["diagramQuickStyle"] = Dml + "diagramStyle+xml", ["diagramColors"] = Dml + "diagramColors+xml",
        ["diagramDrawing"] = "application/vnd.ms-office.drawingml.diagramDrawing+xml", ["package"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ["image"] = "image/", ["audio"] = "audio/", ["video"] = "video/", ["vbaProject"] = "application/vnd.ms-office.vbaProject",
        ["core-properties"] = "application/vnd.openxmlformats-package.core-properties+xml", ["extended-properties"] = "application/vnd.openxmlformats-officedocument.extended-properties+xml",
    };

    /// <summary>Connection sites of the shapes our connectors are glued to.</summary>
    private static int Sites(string preset) => preset switch { "ellipse" or "flowChartConnector" => 8, "triangle" => 6, "can" or "flowChartMagneticDisk" => 5, "hexagon" => 6, _ => 4 };

    private sealed record File(string Name, byte[] Data, string Type, XElement? Xml, Dictionary<string, (string Kind, string Target, bool External)> Links);

    public static List<string> Check(string path)
    {
        var problems = new List<string>();
        void Say(string part, string what) => problems.Add($"{part}: {what}");
        try { CheckPackage(path, Say); }
        catch (Exception e) when (e is not OutOfMemoryException) { problems.Add($"the check broke off: {e.GetType().Name}: {(e.InnerException ?? e).Message} {(e.InnerException ?? e).StackTrace?.Split('\n').FirstOrDefault()}"); }
        // The reader of the program has to agree.
        try
        {
            using var package = OfficePackage.Open(path);
            foreach (var part in package.PartNames.Where(n => n.EndsWith(".xml", StringComparison.Ordinal))) _ = package.ReadXml(part);
        }
        catch (Exception e) when (e is not OutOfMemoryException) { problems.Add($"OfficePackage: {e.Message}"); }
        return problems;
    }

    private static void CheckPackage(string path, Action<string, string> say)
    {
        var files = new Dictionary<string, File>(StringComparer.OrdinalIgnoreCase);
        using (var zip = ZipFile.OpenRead(path))
        {
            var entries = zip.Entries.ToDictionary(e => e.FullName, e => e, StringComparer.OrdinalIgnoreCase);
            byte[] Read(string name) { using var s = entries[name].Open(); using var m = new MemoryStream(); s.CopyTo(m); return m.ToArray(); }
            var types = XElement.Load(new MemoryStream(Read("[Content_Types].xml")));
            var defaults = types.Elements().Where(t => t.Name.LocalName == "Default").ToDictionary(t => (string)t.Attribute("Extension")!, t => (string)t.Attribute("ContentType")!, StringComparer.OrdinalIgnoreCase);
            var overrides = types.Elements().Where(t => t.Name.LocalName == "Override").ToDictionary(t => ((string)t.Attribute("PartName")!)[1..], t => (string)t.Attribute("ContentType")!, StringComparer.OrdinalIgnoreCase);
            foreach (var o in overrides.Keys) if (!entries.ContainsKey(o)) say("[Content_Types].xml", $"names the missing part {o}");
            foreach (var name in entries.Keys)
            {
                if (name == "[Content_Types].xml" || name.EndsWith(".rels", StringComparison.Ordinal)) continue;
                if (name.Contains('\\') || name.StartsWith('/')) say(name, "bad part name");
                var ext = name[(name.LastIndexOf('.') + 1)..];
                var type = overrides.GetValueOrDefault(name) ?? defaults.GetValueOrDefault(ext);
                if (type is null or "application/xml") say(name, "has no content type");
                var data = Read(name);
                XElement? xml = null;
                if (ext == "xml") xml = XDocument.Load(new MemoryStream(data), LoadOptions.PreserveWhitespace).Root;
                var links = new Dictionary<string, (string, string, bool)>();
                var cut = name.LastIndexOf('/') + 1;
                if (entries.ContainsKey($"{name[..cut]}_rels/{name[cut..]}.rels")) links = LinksOf(Read($"{name[..cut]}_rels/{name[cut..]}.rels"), name, say);
                files[name] = new File(name, data, type ?? "", xml, links);
            }
            foreach (var rels in entries.Keys.Where(k => k.EndsWith(".rels", StringComparison.Ordinal) && k != "_rels/.rels"))
                if (!files.ContainsKey(rels.Replace("_rels/", "")[..^5])) say(rels, "belongs to no part");
            files[""] = new File("", [], "", null, LinksOf(Read("_rels/.rels"), "", say));
        }

        foreach (var f in files.Values) CheckLinks(f, files, say);
        var reached = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        void Reach(string name) { if (reached.Add(name) && files.TryGetValue(name, out var f)) foreach (var l in f.Links.Values) if (!l.External) Reach(l.Target); }
        Reach("");
        foreach (var name in files.Keys) if (!reached.Contains(name)) say(name, "nothing links to it");

        foreach (var f in files.Values)
        {
            CheckMagic(f, say);
            if (f.Xml is null || f.Name.StartsWith("docProps/", StringComparison.Ordinal)) continue;
            Table.Check(f.Xml, what => say(f.Name, what));
            CheckShapes(f, say);
            if (f.Type == Dml + "chart+xml") CheckChart(f, files, say);
            if (f.Type == Dml + "diagramData+xml") CheckDiagram(f, files, say);
            if (f.Type.EndsWith("theme+xml", StringComparison.Ordinal)) CheckTheme(f, say);
        }
        CheckPresentation(files, say);
        var user = Environment.UserName;
        if (user.Length > 3)
            foreach (var f in files.Values)
                if (f.Xml?.ToString().Contains(user, StringComparison.OrdinalIgnoreCase) == true || f.Xml?.ToString().Contains(Environment.MachineName, StringComparison.OrdinalIgnoreCase) == true) say(f.Name, "holds the name of the user or computer");
    }

    private static Dictionary<string, (string, string, bool)> LinksOf(byte[] data, string part, Action<string, string> say)
    {
        var all = new Dictionary<string, (string, string, bool)>();
        foreach (var r in XElement.Load(new MemoryStream(data)).Elements(Rel + "Relationship"))
        {
            var target = (string)r.Attribute("Target")!;
            var external = (string?)r.Attribute("TargetMode") == "External";
            if (!external)
            {
                // Resolve "../media/x.png" against the folder of the part.
                var folder = part.Contains('/') ? part[..part.LastIndexOf('/')].Split('/').ToList() : [];
                if (target.StartsWith('/')) { folder.Clear(); target = target[1..]; }
                foreach (var step in target.Split('/')) { if (step == "..") folder.RemoveAt(folder.Count - 1); else folder.Add(step); }
                target = string.Join('/', folder);
            }
            if (!all.TryAdd((string)r.Attribute("Id")!, ((string)r.Attribute("Type")!, target, external))) say(part, $"link id {(string)r.Attribute("Id")!} twice");
        }
        return all;
    }

    private static void CheckLinks(File f, Dictionary<string, File> files, Action<string, string> say)
    {
        foreach (var (id, (kind, target, external)) in f.Links)
        {
            if (external) { if (!Uri.TryCreate(target, UriKind.RelativeOrAbsolute, out _)) say(f.Name, $"{id}: bad address {target}"); continue; }
            if (!files.TryGetValue(target, out var to)) { say(f.Name, $"{id} leads to the missing {target}"); continue; }
            var name = kind[(kind.LastIndexOf('/') + 1)..];
            if (Wanted.TryGetValue(name, out var want) && !to.Type.StartsWith(want, StringComparison.Ordinal)) say(f.Name, $"{id} ({name}) leads to {to.Type}");
        }
        if (f.Xml is null) return;
        var used = new HashSet<string>();
        foreach (var a in f.Xml.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == R))
        {
            if (a.Value.Length == 0) continue;
            used.Add(a.Value);
            if (!f.Links.TryGetValue(a.Value, out var link)) { say(f.Name, $"{Schema.NameOf(a.Parent!.Name)} uses the unknown link {a.Value}"); continue; }
            var kind = link.Kind[(link.Kind.LastIndexOf('/') + 1)..];
            var expected = Schema.NameOf(a.Parent!.Name) switch
            {
                "a:blip" or "asvg:svgBlip" => "image", "c:chart" => "chart", "c:externalData" => "package", "p:sldId" => "slide", "p:sldMasterId" => "slideMaster", "p:sldLayoutId" => "slideLayout", "p:notesMasterId" => "notesMaster", "p:handoutMasterId" => "handoutMaster",
                "a:audioFile" => "audio", "a:videoFile" => "video", "p14:media" => "media", "p:snd" => "audio", "dgm:relIds" => a.Name.LocalName switch { "dm" => "diagramData", "lo" => "diagramLayout", "qs" => "diagramQuickStyle", _ => "diagramColors" }, _ => null,
            };
            if (expected is not null && kind != expected) say(f.Name, $"{Schema.NameOf(a.Parent!.Name)} uses {a.Value}, a link of kind {kind}");
        }
        // These kinds are only useful when something names them.
        foreach (var (id, (kind, target, _)) in f.Links)
            if (kind[(kind.LastIndexOf('/') + 1)..] is "image" or "chart" or "hyperlink" or "media" or "audio" or "video" or "diagramData" && !used.Contains(id)) say(f.Name, $"{id} ({target}) is never used");
    }

    private static void CheckMagic(File f, Action<string, string> say)
    {
        var d = f.Data;
        var ok = f.Name[(f.Name.LastIndexOf('.') + 1)..] switch
        {
            "png" => d.AsSpan().StartsWith((ReadOnlySpan<byte>)[0x89, 0x50, 0x4E, 0x47]), "jpg" or "jpeg" => d is [0xFF, 0xD8, ..], "wav" => d.AsSpan().StartsWith("RIFF"u8), "xlsx" => d.AsSpan().StartsWith("PK"u8),
            "mp4" => d.AsSpan(4).StartsWith("ftyp"u8), "bin" => d is [0xD0, 0xCF, ..], "svg" => d.AsSpan().StartsWith("<svg"u8), _ => true,
        };
        if (!ok) say(f.Name, "the content is not what the extension says");
    }

    private static int? Int(XElement? e, string name) => (int?)e?.Attribute(name);

    private static void CheckShapes(File f, Action<string, string> say)
    {
        var tree = f.Xml!.Element(P + "cSld")?.Element(P + "spTree");
        foreach (var g in f.Xml.Descendants(A + "prstGeom"))
        {
            var name = (string)g.Attribute("prst")!;
            var known = PresetShapes.Get(name);
            if (known is null) { say(f.Name, $"unknown preset {name}"); continue; }
            var given = g.Element(A + "avLst")?.Elements().Select(x => (string)x.Attribute("name")!).ToArray() ?? [];
            foreach (var a in given) if (!known.AdjustNames.Contains(a)) say(f.Name, $"preset {name} has no adjust value {a} (only {string.Join(", ", known.AdjustNames)})");
        }
        foreach (var t in f.Xml.Descendants(A + "tbl")) CheckTable(f, t, say);
        foreach (var gs in f.Xml.Descendants(A + "gsLst"))
        {
            var stops = gs.Elements().Select(s => Int(s, "pos") ?? -1).ToArray();
            if (stops.Any(s => s is < 0 or > 100000)) say(f.Name, "gradient stop outside 0–100000");
        }
        foreach (var s in f.Xml.Descendants().Attributes("sz").Where(a => a.Parent!.Name.LocalName is "rPr" or "defRPr" or "endParaRPr"))
            if (int.Parse(s.Value, CultureInfo.InvariantCulture) is < 100 or > 400000) say(f.Name, $"font size {s.Value}");
        if (tree is null) return;

        // Ids are counted as one program sees them: both branches of a choice may share an id.
        foreach (var fallback in new[] { false, true })
        {
            var ids = new Dictionary<int, XElement>();
            void Walk(XElement group)
            {
                foreach (var shape in Schema.See(group, fallback))
                {
                    if (shape.Name.Namespace != P || shape.Elements().FirstOrDefault()?.Element(P + "cNvPr") is not { } nv) continue;
                    var id = Int(nv, "id")!.Value;
                    if (!ids.TryAdd(id, shape)) say(f.Name, $"shape id {id} twice");
                    if (id < 2) say(f.Name, $"shape id {id}");
                    if (shape.Name.LocalName == "grpSp") Walk(shape);
                }
            }
            Walk(tree);
            foreach (var end in tree.Descendants().Where(e => e.Name.LocalName is "stCxn" or "endCxn"))
            {
                if (!ids.TryGetValue(Int(end, "id")!.Value, out var to)) { say(f.Name, $"a connector is glued to the missing shape {Int(end, "id")}"); continue; }
                var preset = (string?)to.Element(P + "spPr")?.Element(A + "prstGeom")?.Attribute("prst") ?? "rect";
                if (Int(end, "idx") >= Sites(preset)) say(f.Name, $"{preset} has no connection site {Int(end, "idx")}");
            }
            if (f.Xml.Element(P + "timing") is not { } timing) continue;
            foreach (var t in timing.Descendants().Where(e => e.Name.LocalName is "spTgt" or "bldP" or "bldGraphic"))
            {
                if (!ids.TryGetValue(Int(t, "spid")!.Value, out var to)) { say(f.Name, $"an animation of the missing shape {Int(t, "spid")}"); continue; }
                var range = t.Element(P + "txEl")?.Element(P + "pRg");
                var paragraphs = to.Element(P + "txBody")?.Elements(A + "p").Count() ?? 0;
                if (range is not null && Int(range, "end") >= paragraphs) say(f.Name, $"an animation of paragraph {Int(range, "end")}, the shape has {paragraphs}");
            }
            var nodes = timing.Descendants(P + "cTn").Select(n => Int(n, "id")).ToArray();
            if (nodes.Distinct().Count() != nodes.Length || nodes.Contains(null)) say(f.Name, "time node ids missing or used twice");
            foreach (var tn in timing.Descendants(P + "tn")) if (!nodes.Contains(Int(tn, "val"))) say(f.Name, "a condition names a missing time node");
            // An effect with a group id needs its build entry and the other way round.
            var builds = timing.Element(P + "bldLst")?.Elements().Select(b => (Int(b, "spid"), Int(b, "grpId"))).ToHashSet() ?? [];
            if (timing.Element(P + "bldLst") is { } list && list.Elements().Count() != builds.Count) say(f.Name, "a build entry twice");
            foreach (var n in timing.Descendants(P + "cTn").Where(n => n.Attribute("grpId") is not null))
                foreach (var spid in n.Descendants(P + "spTgt").Select(t => Int(t, "spid")).Distinct()) if (!builds.Contains((spid, Int(n, "grpId")))) say(f.Name, $"effect group {Int(n, "grpId")} of shape {spid} has no build entry");
        }
    }

    private static void CheckTable(File f, XElement t, Action<string, string> say)
    {
        var columns = t.Element(A + "tblGrid")!.Elements().Count();
        var rows = t.Elements(A + "tr").Select(r => r.Elements(A + "tc").ToArray()).ToArray();
        for (var r = 0; r < rows.Length; r++)
        {
            if (rows[r].Length != columns) { say(f.Name, $"table row {r} has {rows[r].Length} cells for {columns} columns"); return; }
            for (var c = 0; c < columns; c++)
            {
                int wide = Int(rows[r][c], "gridSpan") ?? 1, high = Int(rows[r][c], "rowSpan") ?? 1;
                if (rows[r][c].Attribute("hMerge") is not null || rows[r][c].Attribute("vMerge") is not null) continue;
                if (c + wide > columns || r + high > rows.Length) { say(f.Name, $"table cell {r},{c} reaches outside"); continue; }
                for (var y = 0; y < high; y++)
                    for (var x = 0; x < wide; x++)
                        if ((x > 0) != ((string?)rows[r + y][c + x].Attribute("hMerge") == "1") || (y > 0) != ((string?)rows[r + y][c + x].Attribute("vMerge") == "1")) say(f.Name, $"table cell {r + y},{c + x} is not marked as joined");
            }
        }
        var frame = t.Ancestors(P + "graphicFrame").First().Element(P + "xfrm")!.Element(A + "ext")!;
        if (t.Element(A + "tblGrid")!.Elements().Sum(g => (long)g.Attribute("w")!) != (long)frame.Attribute("cx")!) say(f.Name, "table and frame differ in width");
        if (t.Elements(A + "tr").Sum(g => (long)g.Attribute("h")!) != (long)frame.Attribute("cy")!) say(f.Name, "table and frame differ in height");
    }

    private static void CheckTheme(File f, Action<string, string> say)
    {
        foreach (var list in f.Xml!.Descendants().Where(e => e.Name.LocalName is "fillStyleLst" or "lnStyleLst" or "effectStyleLst" or "bgFillStyleLst")) if (list.Elements().Count() != 3) say(f.Name, $"{list.Name.LocalName} has {list.Elements().Count()} entries");
    }

    private static void CheckChart(File f, Dictionary<string, File> files, Action<string, string> say)
    {
        var axes = f.Xml!.Descendants().Where(e => e.Name.LocalName is "catAx" or "valAx").ToDictionary(a => Int(a.Element(C + "axId"), "val")!.Value, a => Int(a.Element(C + "crossAx"), "val")!.Value);
        foreach (var (id, cross) in axes) if (!axes.TryGetValue(cross, out var back) || back != id) say(f.Name, $"axis {id} and its partner do not agree");
        var used = f.Xml.Descendants(C + "axId").Where(a => a.Parent!.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal)).Select(a => Int(a, "val")!.Value).ToHashSet();
        if (!used.SetEquals(axes.Keys)) say(f.Name, "the axes used and those defined differ");
        foreach (var group in f.Xml.Descendants(C + "ser").Select(s => (Int(s.Element(C + "idx"), "val"), Int(s.Element(C + "order"), "val"))).GroupBy(x => x.Item1)) if (group.Count() > 1) say(f.Name, $"series index {group.Key} twice");

        var book = files[f.Links.Values.First(l => l.Kind == Office + "package").Target];
        using var zip = new ZipArchive(new MemoryStream(book.Data));
        XElement Load(string name) { using var s = zip.GetEntry(name)!.Open(); return XElement.Load(s); }
        var strings = Load("xl/sharedStrings.xml").Elements().Select(s => s.Value).ToArray();
        var cells = Load("xl/worksheets/sheet1.xml").Descendants().Where(e => e.Name.LocalName == "c").ToDictionary(c => (string)c.Attribute("r")!, c => (string?)c.Attribute("t") == "s" ? strings[int.Parse(c.Value)] : c.Value);
        foreach (var cache in f.Xml.Descendants().Where(e => e.Name.LocalName is "strCache" or "numCache"))
        {
            var formula = cache.Parent!.Element(C + "f")!.Value.Replace("Sheet1!", "").Replace("$", "").Split(':');
            var column = formula[0][..1];
            var first = int.Parse(formula[0][1..]);
            var last = formula.Length > 1 ? int.Parse(formula[1][1..]) : first;
            if (Int(cache.Element(C + "ptCount"), "val") != last - first + 1) say(f.Name, $"{string.Join(':', formula)} has another number of points");
            foreach (var pt in cache.Elements(C + "pt"))
                if (cells.GetValueOrDefault(column + (first + Int(pt, "idx"))) != pt.Element(C + "v")!.Value) say(f.Name, $"{column}{first + Int(pt, "idx")} differs from the workbook");
        }
    }

    private static void CheckDiagram(File f, Dictionary<string, File> files, Action<string, string> say)
    {
        var points = f.Xml!.Element(D + "ptLst")!.Elements().ToArray();
        var ids = points.Select(p => (string)p.Attribute("modelId")!).ToHashSet();
        if (ids.Count != points.Length) say(f.Name, "point id twice");
        var links = f.Xml.Element(D + "cxnLst")!.Elements().ToArray();
        foreach (var c in links)
            foreach (var end in new[] { "srcId", "destId", "parTransId", "sibTransId" }) if ((string?)c.Attribute(end) is { } id && !ids.Contains(id)) say(f.Name, $"{end} names a missing point");
        var linkIds = links.Select(c => (string)c.Attribute("modelId")!).ToHashSet();
        foreach (var p in points) if ((string?)p.Attribute("cxnId") is { } id && !linkIds.Contains(id)) say(f.Name, "cxnId names a missing link");
        // The drawing sits beside the data, linked from the slide.
        var name = (string?)f.Xml.Descendants().FirstOrDefault(e => e.Name.LocalName == "dataModelExt")?.Attribute("relId");
        var slide = files.Values.First(s => s.Links.Values.Any(l => l.Target == f.Name));
        if (name is null || !slide.Links.TryGetValue(name, out var link) || !files.TryGetValue(link.Target, out var drawing)) { say(f.Name, "names no drawing"); return; }
        foreach (var s in drawing.Xml!.Descendants().Where(e => e.Name.LocalName == "sp")) if (!ids.Contains((string)s.Attribute("modelId")!)) say(drawing.Name, "a shape names a missing point");
    }

    private static void CheckPresentation(Dictionary<string, File> files, Action<string, string> say)
    {
        var main = files[files[""].Links.Values.Single(l => l.Kind == Office + "officeDocument").Target];
        var masters = main.Xml!.Element(P + "sldMasterIdLst")!.Elements().Select(m => ((uint)m.Attribute("id")!, files[main.Links[(string)m.Attribute(R + "id")!].Target])).ToArray();
        var ids = masters.Select(m => m.Item1).ToList();
        var themes = new HashSet<string>();
        void Theme(File f)
        {
            var links = f.Links.Values.Where(l => l.Kind == Office + "theme").ToArray();
            if (links.Length != 1) say(f.Name, $"{links.Length} themes");
            else if (!themes.Add(links[0].Target)) say(f.Name, "shares its theme with another master");
        }
        foreach (var (_, m) in masters)
        {
            Theme(m);
            var listed = m.Xml!.Element(P + "sldLayoutIdLst")!.Elements().ToArray();
            ids.AddRange(listed.Select(l => (uint)l.Attribute("id")!));
            foreach (var l in listed)
                if (files[m.Links[(string)l.Attribute(R + "id")!].Target].Links.Values.Count(b => b.Kind == Office + "slideMaster" && b.Target == m.Name) != 1) say(m.Name, "a layout does not link back");
            if (listed.Length != m.Links.Values.Count(l => l.Kind == Office + "slideLayout")) say(m.Name, "layouts listed and linked differ");
        }
        if (ids.Any(i => i < 2147483648) || ids.Distinct().Count() != ids.Count) say(main.Name, "ids of masters and layouts are too small or used twice");
        if (main.Links.Values.Count(l => l.Kind == Office + "slideMaster") != masters.Length) say(main.Name, "masters listed and linked differ");
        foreach (var kind in new[] { "notesMaster", "handoutMaster" })
        {
            var linked = main.Links.Values.Where(l => l.Kind == Office + kind).ToArray();
            if (linked.Length != (main.Xml.Element(P + (kind + "IdLst"))?.Elements().Count() ?? 0)) say(main.Name, $"{kind} listed and linked differ");
            foreach (var l in linked) Theme(files[l.Target]);
        }

        var slides = main.Xml.Element(P + "sldIdLst")?.Elements().Select(s => ((uint)s.Attribute("id")!, files[main.Links[(string)s.Attribute(R + "id")!].Target])).ToArray() ?? [];
        if (slides.Any(s => s.Item1 is < 256 or >= 2147483648) || slides.Select(s => s.Item1).Distinct().Count() != slides.Length) say(main.Name, "slide ids out of range or used twice");
        if (slides.Length != files.Values.Count(f => f.Type == Pml + "slide+xml")) say(main.Name, "slides listed and present differ");
        var inSections = main.Xml.Descendants(P14 + "sldId").Select(s => (uint)s.Attribute("id")!).ToArray();
        if (inSections.Length > 0 && !inSections.SequenceEqual(slides.Select(s => s.Item1))) say(main.Name, "the sections do not hold every slide once and in order");

        foreach (var (_, s) in slides)
        {
            var layouts = s.Links.Values.Where(l => l.Kind == Office + "slideLayout").ToArray();
            if (layouts.Length != 1) { say(s.Name, $"{layouts.Length} layouts"); continue; }
            Holders(s, files[layouts[0].Target], say);
            if (s.Links.Values.FirstOrDefault(l => l.Kind == Office + "notesSlide") is { Target: { } notes } && !files[notes].Links.Values.Any(l => l.Kind == Office + "slide" && l.Target == s.Name)) say(notes, "does not link back to its slide");
        }
        foreach (var l in files.Values.Where(f => f.Type == Pml + "slideLayout+xml")) Holders(l, files[l.Links.Values.First(x => x.Kind == Office + "slideMaster").Target], say, true);

        // Comments name authors that exist.
        var authors = files.Values.Where(f => f.Name is "ppt/authors.xml" or "ppt/commentAuthors.xml").SelectMany(f => f.Xml!.Elements()).Select(a => (string)a.Attribute("id")!).ToHashSet();
        foreach (var f in files.Values.Where(f => f.Name.StartsWith("ppt/comments/", StringComparison.Ordinal)))
        {
            foreach (var a in f.Xml!.Descendants().Attributes("authorId")) if (!authors.Contains(a.Value)) say(f.Name, $"unknown author {a.Value}");
            var keys = f.Xml.Elements(P + "cm").Select(c => ((string)c.Attribute("authorId")!, (string)c.Attribute("idx")!)).ToArray();
            if (keys.Distinct().Count() != keys.Length) say(f.Name, "comment index twice");
        }
    }

    /// <summary>Every placeholder needs its counterpart: a slide by index in the layout, a layout by type in the master.</summary>
    private static void Holders(File f, File above, Action<string, string> say, bool byType = false)
    {
        static XElement[] Of(File x) => x.Xml!.Element(P + "cSld")!.Element(P + "spTree")!.Descendants(P + "ph").ToArray();
        static string Kind(XElement ph) => (string?)ph.Attribute("type") ?? "obj";
        var theirs = Of(above);
        var seen = new HashSet<string>();
        foreach (var ph in Of(f))
        {
            string kind = Kind(ph), idx = (string?)ph.Attribute("idx") ?? "0";
            if (!seen.Add(kind is "title" or "ctrTitle" ? "title" : idx)) say(f.Name, $"placeholder {kind} {idx} twice");
            if (byType)
            {
                var wanted = kind switch { "ctrTitle" => "title", "title" or "dt" or "ftr" or "sldNum" => kind, _ => "body" };
                if (!theirs.Any(t => Kind(t) == wanted)) say(f.Name, $"the master has no {wanted}");
            }
            else if (!theirs.Any(t => ((string?)t.Attribute("idx") ?? "0") == idx && Kind(t) == kind)) say(f.Name, $"the layout has no placeholder {kind} {idx}");
        }
    }
}
