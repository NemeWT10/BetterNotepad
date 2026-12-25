using System.Xml.Linq;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;
using BetterNotepad.Slides.Reading;

namespace BetterNotepad.Office.Tests.Slides;

/// <summary>
/// Looks at a saved presentation the way PowerPoint does before it says "repair": links lead somewhere, ids are there once, children stand in
/// the order of the schema, every prefix is declared, no part is lost.
/// </summary>
internal static class PptxCheck
{
    private static readonly Dictionary<string, string[]> Order = new()
    {
        ["p:presentation"] = Orders.Presentation, ["p:sld"] = Orders.Page, ["p:sldLayout"] = Orders.Page, ["p:sldMaster"] = Orders.Page, ["p:notes"] = Orders.Page, ["p:notesMaster"] = Orders.Page, ["p:cSld"] = Orders.Common,
        ["p:spPr"] = Orders.ShapeProperties, ["a:ln"] = Orders.Line, ["a:lnL"] = Orders.Line, ["a:lnR"] = Orders.Line, ["a:lnT"] = Orders.Line, ["a:lnB"] = Orders.Line, ["a:pPr"] = Orders.Paragraph, ["a:lvl1pPr"] = Orders.Paragraph,
        ["a:rPr"] = Orders.Run, ["a:defRPr"] = Orders.Run, ["a:endParaRPr"] = Orders.Run, ["a:bodyPr"] = Orders.Body, ["p:txBody"] = Orders.TextBody, ["a:txBody"] = Orders.TextBody, ["a:lstStyle"] = Orders.ListStyle, ["a:tcPr"] = Orders.Cell,
        ["a:tblPr"] = Orders.Table, ["p:blipFill"] = Orders.BlipFill, ["p:cNvPr"] = Orders.Drawn, ["p:nvPr"] = Orders.NonVisual, ["p:presentationPr"] = Orders.PresentationProperties, ["p:sp"] = Orders.ShapeParts, ["p:pic"] = Orders.ShapeParts,
        ["p:cxnSp"] = Orders.ShapeParts, ["a:p"] = ["a:pPr", "a:r", "a:endParaRPr"], ["a:tc"] = ["a:txBody", "a:tcPr", "a:extLst"], ["a:tbl"] = ["a:tblPr", "a:tblGrid", "a:tr"], ["a:fld"] = ["a:rPr", "a:pPr", "a:t"],
        ["p:grpSp"] = ["p:nvGrpSpPr", "p:grpSpPr", "", "p:extLst"], ["p:spTree"] = ["p:nvGrpSpPr", "p:grpSpPr", "", "p:extLst"], ["p:graphicFrame"] = ["p:nvGraphicFramePr", "p:xfrm", "a:graphic", "p:extLst"],
        ["a:xfrm"] = ["a:off", "a:ext", "a:chOff", "a:chExt"], ["a:effectLst"] = ["a:blur", "a:fillOverlay", "a:glow", "a:innerShdw", "a:outerShdw", "a:prstShdw", "a:reflection", "a:softEdge"],
        ["p:timing"] = ["p:tnLst", "p:bldLst", "p:extLst"], ["p:cTn"] = ["p:stCondLst", "p:endCondLst", "p:endSync", "p:iterate", "p:childTnLst", "p:subTnLst"], ["p:cBhvr"] = ["p:cTn", "p:tgtEl", "p:attrNameLst"],
        ["p:transition"] = ["", "p:sndAc", "p:extLst"],
    };

    public static List<string> Problems(byte[] file)
    {
        var bad = new List<string>();
        using var package = OfficePackage.Open(file);
        var reachable = package.Reachable();
        foreach (var part in package.PartNames)
        {
            if (part.EndsWith('/') || part == "[Content_Types].xml") continue;
            var isRels = part.EndsWith(".rels", StringComparison.Ordinal);
            if (!isRels && !reachable.Contains(part)) bad.Add($"{part}: nothing leads to it");
            if (package.ContentTypeOf(part) is "application/octet-stream" or "application/xml" && !part.StartsWith("customXml/", StringComparison.Ordinal)) bad.Add($"{part}: no content type");
            if (!part.EndsWith(".xml", StringComparison.Ordinal) && !isRels) continue;
            try
            {
                using var s = package.OpenRead(part);
                XDocument.Load(s);
            }
            catch (System.Xml.XmlException e)
            {
                bad.Add($"{part}: {e.Message}");
                continue;
            }
            if (isRels) continue;
            foreach (var r in package.RelsOf(part))
                if (!r.External && !package.Exists(r.Target)) bad.Add($"{part}: {r.Id} leads to {r.Target}, which is not there");
            var root = package.ReadXml(part)!;
            if (root.Name == "a:theme") Theme(part, root);
            Walk(part, root);
        }
        foreach (var (from, kind) in new[] { ("ppt/slides/slide", "slideLayout"), ("ppt/slideLayouts/slideLayout", "slideMaster"), ("ppt/slideMasters/slideMaster", "theme"), ("ppt/notesSlides/notesSlide", "slide"), ("ppt/notesSlides/notesSlide", "notesMaster") })
            foreach (var part in package.PartNames.Where(n => n.StartsWith(from, StringComparison.Ordinal) && n.EndsWith(".xml", StringComparison.Ordinal)))
                if (package.RelsOf(part).Count(r => r.Kind == kind && !r.External) != 1 && kind != "slide") bad.Add($"{part}: not exactly one link to its {kind}");

        var p = PresentationReader.Read(package);
        if (p.Slides.Select(static s => s.Id).Distinct().Count() != p.Slides.Length) bad.Add("two slides have one id");
        var ids = p.Masters.Select(static m => m.Id).Concat(p.Masters.SelectMany(static m => m.Layouts).Select(static l => l.Id)).ToList();
        if (ids.Distinct().Count() != ids.Count) bad.Add("a master or layout id is there twice");
        if (ids.Any(static i => i < 2147483648)) bad.Add("a master or layout id is too small");
        foreach (var s in p.Sections.SelectMany(static s => s.Slides))
            if (p.SlideById(s) is null) bad.Add($"a section names slide {s}, which is not there");
        if (!p.Sections.IsEmpty && p.Sections.Sum(static s => s.Slides.Length) != p.Slides.Length) bad.Add("sections do not hold every slide once");
        foreach (var page in p.Slides.Cast<SlidePage>().Concat(p.Masters).Concat(p.Masters.SelectMany(static m => m.Layouts)).Concat(p.Slides.Select(static s => s.Notes).OfType<NotesPage>()))
        {
            if (page.Problem is { } problem) bad.Add($"{page.Part}: {problem}");
            foreach (var t in page.Element.Child("p:timing")?.Descendants() ?? [])
                if (t.Name is "p:spTgt" or "p:bldP" or "p:bldGraphic" && t.Int("spid") is { } id && page.Find(id) is null) bad.Add($"{page.Part}: an animation moves shape {id}, which is not there");
            var tn = page.Element.Child("p:timing")?.Descendants().Where(static d => d.Name == "p:cTn").Select(static d => d["id"]).ToList() ?? [];
            if (tn.Distinct().Count() != tn.Count) bad.Add($"{page.Part}: a time node id is there twice");
            foreach (var c in page.AllShapes().OfType<ConnectorShape>())
                if (c.Properties?.Child("a:prstGeom")?["prst"] is { } form && form != "line" && !form.Contains("Connector", StringComparison.Ordinal)) bad.Add($"{page.Part}: connector {c.Id} has the form {form}");
            foreach (var c in page.AllShapes().OfType<ConnectorShape>())
                foreach (var g in new[] { c.Start, c.End })
                    if (g is { } glue && page.Find(glue.Shape) is null) bad.Add($"{page.Part}: connector {c.Id} sticks to shape {glue.Shape}, which is not there");
            foreach (var t in page.AllShapes().OfType<TableShape>())
                foreach (var r in t.Element.Path("a:graphic", "a:graphicData", "a:tbl")!.ChildrenNamed("a:tr"))
                    if (r.ChildrenNamed("a:tc").Count() != t.Table.Columns.Length) bad.Add($"{page.Part}: table {t.Id} has a row with a wrong number of cells");
        }
        return bad;

        // PowerPoint calls a file damaged whose theme lacks one of its lists; each has three entries at least
        void Theme(string part, XElem root)
        {
            var colors = root.Path("a:themeElements", "a:clrScheme")?.Children.Select(static c => c.Local) ?? [];
            if (!colors.SequenceEqual(BetterNotepad.Office.Drawing.ThemeXml.Slots)) bad.Add($"{part}: the colors are not the twelve of a theme");
            foreach (var font in new[] { "a:majorFont", "a:minorFont" })
                if (root.Path("a:themeElements", "a:fontScheme", font)?.Children.Take(3).Select(static c => c.Name).SequenceEqual(["a:latin", "a:ea", "a:cs"]) != true) bad.Add($"{part}: {font} is not complete");
            foreach (var list in new[] { "a:fillStyleLst", "a:lnStyleLst", "a:effectStyleLst", "a:bgFillStyleLst" })
                if (root.Path("a:themeElements", "a:fmtScheme", list)?.Children.Count is not >= 3) bad.Add($"{part}: {list} is not complete");
        }

        void Walk(string part, XElem root)
        {
            var shapes = new HashSet<string>();
            foreach (var e in root.Descendants().Prepend(root))
            {
                foreach (var a in e.Attrs)
                    if (a.Name.StartsWith("r:", StringComparison.Ordinal) && a.Value.Length > 0 && package.RelById(part, a.Value) is null) bad.Add($"{part}: {e.Name} {a.Name}=\"{a.Value}\" has no link");
                if (e.Name == "p:txBody" && e.Child("a:p") is null) bad.Add($"{part}: text without a paragraph");
                if (e.Name == "a:tc" && e.Child("a:txBody") is null) bad.Add($"{part}: a cell without text body");
                if (!Order.TryGetValue(e.Name, out var order)) continue;
                var last = 0;
                foreach (var c in e.Children)
                {
                    var rank = Array.IndexOf(order, c.Name is "a:br" or "a:fld" or "a14:m" ? "a:r" : c.Name);
                    if (rank < 0) rank = Array.IndexOf(order, "");
                    if (rank < 0) { if (c.Name != "mc:AlternateContent") bad.Add($"{part}: {c.Name} does not belong into {e.Name}"); }
                    else if (rank < last) bad.Add($"{part}: {c.Name} comes too late in {e.Name}");
                    else last = rank;
                }
            }
            Ids(root);

            // both branches of an alternative carry the same id
            void Ids(XElem e)
            {
                foreach (var c in e.Children)
                    if (c.Name == "mc:AlternateContent")
                    {
                        if (c.Children.Count > 0) Ids(c.Children[0]);
                    }
                    else
                    {
                        if (c.Name == "p:cNvPr" && !shapes.Add(c["id"] ?? "")) bad.Add($"{part}: shape id {c["id"]} is there twice");
                        Ids(c);
                    }
            }
        }
    }

    public static void Valid(byte[] file)
    {
        var bad = Problems(file);
        Assert.True(bad.Count == 0, string.Join('\n', bad.Take(20)));
    }
}
