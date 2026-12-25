using System.IO;
using BetterNotepad.Modules.Office;

namespace BetterNotepad.Modules.Slides;

/// <summary>Presentations made in code for the self test and the snapshots, written as plain zips without the Office assemblies.</summary>
internal static class SlidesFixtures
{
    private const string Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string Type = "application/vnd.openxmlformats-officedocument.presentationml.";
    private const string Ns = "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"";

    /// <summary>Slides as title and text; lines of the text are paragraphs.</summary>
    public static readonly (string Title, string Text)[] Deck =
    [
        ("Quarterly review", "Three releases, all of them on time"),
        ("What we shipped", "Tables that keep every column\nLighter tray\nZażółć gęślą jaźń — “quotes” and a dash"),
        ("Next steps", "Slides\nA show on two screens"),
    ];

    /// <summary>The paragraphs as <see cref="SlidesProbe.Lines"/> gives them.</summary>
    public static IReadOnlyList<string> Lines => [.. Deck.SelectMany(static s => s.Text.Split('\n').Prepend(s.Title))];

    /// <param name="main">Content type of the main part: "presentation", "template", "slideshow".</param>
    /// <param name="hidden">Zero-based slide that is left out of the show.</param>
    public static void Write(string path, IReadOnlyList<(string Title, string Text)>? slides = null, string main = "presentation", int hidden = -1, bool macros = false)
    {
        slides ??= Deck;
        var parts = new List<(string Name, string Content)>
        {
            ("_rels/.rels", OfficeFixtures.Rels(("rId1", Rel + "officeDocument", "ppt/presentation.xml"), ("rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"))),
            ("docProps/core.xml", "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:title>Quarterly review</dc:title><dc:creator>Jan Kowalski</dc:creator></cp:coreProperties>"),
            ("ppt/presentation.xml", $"<p:presentation {Ns}><p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" r:id=\"rId1\"/></p:sldMasterIdLst><p:sldIdLst>{string.Concat(slides.Select((_, i) => $"<p:sldId id=\"{256 + i}\" r:id=\"rId{i + 2}\"/>"))}</p:sldIdLst><p:sldSz cx=\"12192000\" cy=\"6858000\"/><p:notesSz cx=\"6858000\" cy=\"9144000\"/></p:presentation>"),
            ("ppt/_rels/presentation.xml.rels", OfficeFixtures.Rels([("rId1", Rel + "slideMaster", "slideMasters/slideMaster1.xml"), .. slides.Select((_, i) => ($"rId{i + 2}", Rel + "slide", $"slides/slide{i + 1}.xml")),
                ("rId900", Rel + "theme", "theme/theme1.xml"), ("rId901", Rel + "customXml", "../customXml/item1.xml"), .. macros ? new[] { ("rId902", "http://schemas.microsoft.com/office/2006/relationships/vbaProject", "vbaProject.bin") } : []])),
            ("ppt/slideMasters/slideMaster1.xml", $"<p:sldMaster {Ns}><p:cSld><p:bg><p:bgRef idx=\"1001\"><a:schemeClr val=\"bg1\"/></p:bgRef></p:bg><p:spTree>{Root}{Holder(2, "title", null, 600000, 400000, 10992000, 1200000, "")}{Holder(3, "body", 1, 600000, 1800000, 10992000, 4400000, "")}</p:spTree></p:cSld>"
                + "<p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/><p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst>"
                + "<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz=\"4400\"><a:solidFill><a:schemeClr val=\"tx1\"/></a:solidFill><a:latin typeface=\"+mj-lt\"/></a:defRPr></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr marL=\"228600\" indent=\"-228600\"><a:buChar char=\"•\"/><a:defRPr sz=\"2800\"><a:solidFill><a:schemeClr val=\"tx1\"/></a:solidFill><a:latin typeface=\"+mn-lt\"/></a:defRPr></a:lvl1pPr></p:bodyStyle><p:otherStyle/></p:txStyles></p:sldMaster>"),
            ("ppt/slideMasters/_rels/slideMaster1.xml.rels", OfficeFixtures.Rels(("rId1", Rel + "slideLayout", "../slideLayouts/slideLayout1.xml"), ("rId2", Rel + "theme", "../theme/theme1.xml"))),
            ("ppt/slideLayouts/slideLayout1.xml", $"<p:sldLayout {Ns} type=\"obj\"><p:cSld name=\"Title and Content\"><p:spTree>{Root}{Holder(2, "title", null, 0, 0, 0, 0, "")}{Holder(3, null, 1, 0, 0, 0, 0, "")}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"),
            ("ppt/slideLayouts/_rels/slideLayout1.xml.rels", OfficeFixtures.Rels(("rId1", Rel + "slideMaster", "../slideMasters/slideMaster1.xml"))),
            ("ppt/theme/theme1.xml", Theme),
            ("customXml/item1.xml", "<keep xmlns=\"urn:test\">this part means nothing to the app</keep>"),
        };
        for (var i = 0; i < slides.Count; i++)
        {
            parts.Add(($"ppt/slides/slide{i + 1}.xml", $"<p:sld {Ns}{(i == hidden ? " show=\"0\"" : "")}><p:cSld><p:spTree>{Root}{Holder(2, "title", null, 0, 0, 0, 0, slides[i].Title)}{Holder(3, null, 1, 0, 0, 0, 0, slides[i].Text)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>"));
            parts.Add(($"ppt/slides/_rels/slide{i + 1}.xml.rels", OfficeFixtures.Rels(("rId1", Rel + "slideLayout", "../slideLayouts/slideLayout1.xml"))));
        }
        if (macros) parts.Add(("ppt/vbaProject.bin", "not a real project"));
        (string, string)[] types =
        [
            ("/ppt/presentation.xml", macros ? $"application/vnd.ms-powerpoint.{main}.macroEnabled.main+xml" : $"{Type}{main}.main+xml"), ("/ppt/slideMasters/slideMaster1.xml", Type + "slideMaster+xml"), ("/ppt/slideLayouts/slideLayout1.xml", Type + "slideLayout+xml"),
            ("/ppt/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml"), ("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"),
            .. slides.Select((_, i) => ($"/ppt/slides/slide{i + 1}.xml", Type + "slide+xml")), .. macros ? new[] { (".bin", "application/vnd.ms-office.vbaProject") } : [],
        ];
        OfficeFixtures.Zip(path, [OfficeFixtures.Types(types), .. parts]);
    }

    /// <summary>Starts like a pptx and ends in the middle.</summary>
    public static void WriteDamaged(string path)
    {
        Write(path);
        var b = File.ReadAllBytes(path);
        File.WriteAllBytes(path, b[..(b.Length / 2)]);
    }

    private const string Root = "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>";

    private static string Holder(int id, string? type, int? index, int x, int y, int width, int height, string text) =>
        $"<p:sp><p:nvSpPr><p:cNvPr id=\"{id}\" name=\"{(type == "title" ? "Title" : "Content")} {id - 1}\"/><p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr><p:nvPr><p:ph{(type is null ? "" : $" type=\"{type}\"")}{(index is null ? "" : $" idx=\"{index}\"")}/></p:nvPr></p:nvSpPr>"
        + (width == 0 ? "<p:spPr/>" : $"<p:spPr><a:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{width}\" cy=\"{height}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>")
        + $"<p:txBody><a:bodyPr/><a:lstStyle/>{(text.Length == 0 ? "<a:p><a:endParaRPr lang=\"en-US\"/></a:p>" : string.Concat(text.Split('\n').Select(static l => $"<a:p><a:r><a:rPr lang=\"en-US\"/><a:t>{OfficeFixtures.Escape(l)}</a:t></a:r></a:p>")))}</p:txBody></p:sp>";

    private static string Theme
    {
        get
        {
            static string Color(string name, string hex) => $"<a:{name}><a:srgbClr val=\"{hex}\"/></a:{name}>";
            const string fill = "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>";
            const string font = "<a:ea typeface=\"\"/><a:cs typeface=\"\"/>";
            return "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Test\"><a:themeElements><a:clrScheme name=\"Test\">" + Color("dk1", "1F2430") + Color("lt1", "FFFFFF") + Color("dk2", "2E3A59") + Color("lt2", "EEF1F7") + Color("accent1", "4F6BED")
                + Color("accent2", "E97132") + Color("accent3", "2E9E6B") + Color("accent4", "0F9ED5") + Color("accent5", "A02B93") + Color("accent6", "B8860B") + Color("hlink", "3B5BDB") + Color("folHlink", "7048A8")
                + $"</a:clrScheme><a:fontScheme name=\"Test\"><a:majorFont><a:latin typeface=\"Calibri Light\"/>{font}</a:majorFont><a:minorFont><a:latin typeface=\"Calibri\"/>{font}</a:minorFont></a:fontScheme><a:fmtScheme name=\"Test\"><a:fillStyleLst>{fill}{fill}{fill}</a:fillStyleLst>"
                + $"<a:lnStyleLst><a:ln w=\"6350\">{fill}</a:ln><a:ln w=\"12700\">{fill}</a:ln><a:ln w=\"19050\">{fill}</a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>"
                + $"<a:bgFillStyleLst>{fill}{fill}{fill}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>";
        }
    }
}
