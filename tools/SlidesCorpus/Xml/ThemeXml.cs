using System.Text;

namespace SlidesCorpus.Xml;

/// <summary>What makes one theme differ from another; everything else of a theme part is the same in all of them.</summary>
public sealed record ThemeSpec(string Name, string[] Colors, string Major, string Minor)
{
    /// <summary>Fills, lines and effects: "2013" (flat), "2007" (glossy, with 3-D) or "2023" (flat, thicker lines).</summary>
    public string Look { get; init; } = "2013";

    public string ColorName { get; init; } = Name;

    public string FontName { get; init; } = Name;

    /// <summary>The second and third background fill (bgRef 1002 and 1003); null = gradients of the look.</summary>
    public string[]? Backgrounds { get; init; }

    /// <summary>Ready a:objectDefaults, a:extraClrSchemeLst and what follows.</summary>
    public string? Tail { get; init; }

    // dk1 lt1 dk2 lt2 accent1–6 hlink folHlink; dk1 and lt1 may be empty = the system colors.
    public static readonly ThemeSpec Office2013 = new("Office Theme", ["", "", "44546A", "E7E6E6", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"], "Calibri Light", "Calibri") { ColorName = "Office", FontName = "Office" };
    public static readonly ThemeSpec Office2023 = new("Office Theme", ["", "", "0E2841", "E8E8E8", "156082", "E97132", "196B24", "0F9ED5", "A02B93", "4EA72E", "467886", "96607D"], "Aptos Display", "Aptos")
    {
        ColorName = "Office", FontName = "Office", Look = "2023",
        Tail = $"<a:objectDefaults><a:lnDef><a:spPr/><a:bodyPr/><a:lstStyle/><a:style><a:lnRef idx=\"2\">{Dml.Clr("accent1")}</a:lnRef><a:fillRef idx=\"0\">{Dml.Clr("accent1")}</a:fillRef><a:effectRef idx=\"1\">{Dml.Clr("accent1")}</a:effectRef><a:fontRef idx=\"minor\">{Dml.Clr("tx1")}</a:fontRef></a:style></a:lnDef></a:objectDefaults><a:extraClrSchemeLst/><a:extLst><a:ext uri=\"{{05A4C25C-085E-4340-85A3-A5531E510DB2}}\"><thm15:themeFamily xmlns:thm15=\"http://schemas.microsoft.com/office/thememl/2012/main\" name=\"Office Theme\" id=\"{{2E142A2C-CD16-42D6-873A-C26D2A0506FA}}\" vid=\"{{1BDDFF52-6CD6-40A5-AB3C-68EB2F1E4D0A}}\"/></a:ext></a:extLst>",
    };
    public static readonly ThemeSpec Office2007 = new("Office Theme", ["", "", "1F497D", "EEECE1", "4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646", "0000FF", "800080"], "Calibri", "Calibri") { ColorName = "Office", FontName = "Office", Look = "2007" };
}

/// <summary>Writes a theme part the way PowerPoint does.</summary>
public static class ThemeXml
{
    private static readonly string[] Slots = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];

    private static readonly string[] Scripts =
    [
        "Jpan=游ゴシック", "Hang=맑은 고딕", "Hans=等线", "Hant=新細明體", "Arab=Arial", "Hebr=Arial", "Thai=Cordia New", "Ethi=Nyala", "Beng=Vrinda", "Gujr=Shruti", "Khmr=DaunPenh", "Knda=Tunga",
        "Guru=Raavi", "Cans=Euphemia", "Cher=Plantagenet Cherokee", "Yiii=Microsoft Yi Baiti", "Tibt=Microsoft Himalaya", "Thaa=MV Boli", "Deva=Mangal", "Telu=Gautami", "Taml=Latha", "Syrc=Estrangelo Edessa",
        "Orya=Kalinga", "Mlym=Kartika", "Laoo=DokChampa", "Sinh=Iskoola Pota", "Mong=Mongolian Baiti", "Viet=Arial", "Uigh=Microsoft Uighur", "Geor=Sylfaen",
    ];

    public static string ColorScheme(string name, string[] colors)
    {
        var sb = new StringBuilder($"<a:clrScheme name=\"{name}\">");
        for (var i = 0; i < 12; i++)
            sb.Append($"<a:{Slots[i]}>{(colors[i].Length > 0 ? $"<a:srgbClr val=\"{colors[i]}\"/>" : i == 0 ? "<a:sysClr val=\"windowText\" lastClr=\"000000\"/>" : "<a:sysClr val=\"window\" lastClr=\"FFFFFF\"/>")}</a:{Slots[i]}>");
        return sb.Append("</a:clrScheme>").ToString();
    }

    public static string FontScheme(string name, string major, string minor)
    {
        var scripts = string.Concat(Scripts.Select(s => s.Split('=') is [var k, var v] ? $"<a:font script=\"{k}\" typeface=\"{v}\"/>" : ""));
        return $"<a:fontScheme name=\"{name}\"><a:majorFont><a:latin typeface=\"{major}\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/>{scripts}</a:majorFont><a:minorFont><a:latin typeface=\"{minor}\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/>{scripts}</a:minorFont></a:fontScheme>";
    }

    private static string Gs(int pos, string mods) => $"<a:gs pos=\"{pos}\">{Dml.Clr("phClr " + mods)}</a:gs>";

    private static string Grad(string end, params string[] stops) => "<a:gradFill rotWithShape=\"1\"><a:gsLst>" + string.Concat(stops) + "</a:gsLst>" + end + "</a:gradFill>";

    private const string Down = "<a:lin ang=\"5400000\" scaled=\"0\"/>";

    private static string FormatScheme(ThemeSpec t)
    {
        var ph = "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>";
        string fills, lines, effects, back;
        if (t.Look == "2007")
        {
            fills = ph + Grad("<a:lin ang=\"16200000\" scaled=\"1\"/>", Gs(0, "tint=50000 satMod=300000"), Gs(35000, "tint=37000 satMod=300000"), Gs(100000, "tint=15000 satMod=350000"))
                + Grad("<a:lin ang=\"16200000\" scaled=\"0\"/>", Gs(0, "shade=51000 satMod=130000"), Gs(80000, "shade=93000 satMod=130000"), Gs(100000, "shade=94000 satMod=135000"));
            lines = "<a:ln w=\"9525\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"><a:shade val=\"95000\"/><a:satMod val=\"105000\"/></a:schemeClr></a:solidFill><a:prstDash val=\"solid\"/></a:ln>"
                + $"<a:ln w=\"25400\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">{ph}<a:prstDash val=\"solid\"/></a:ln><a:ln w=\"38100\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">{ph}<a:prstDash val=\"solid\"/></a:ln>";
            const string scene = "<a:scene3d><a:camera prst=\"orthographicFront\"><a:rot lat=\"0\" lon=\"0\" rev=\"0\"/></a:camera><a:lightRig rig=\"threePt\" dir=\"t\"><a:rot lat=\"0\" lon=\"0\" rev=\"1200000\"/></a:lightRig></a:scene3d><a:sp3d><a:bevelT w=\"63500\" h=\"25400\"/></a:sp3d>";
            effects = "<a:effectStyle><a:effectLst><a:outerShdw blurRad=\"40000\" dist=\"20000\" dir=\"5400000\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"38000\"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle>"
                + "<a:effectStyle><a:effectLst><a:outerShdw blurRad=\"40000\" dist=\"23000\" dir=\"5400000\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"35000\"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle>"
                + $"<a:effectStyle><a:effectLst><a:outerShdw blurRad=\"40000\" dist=\"23000\" dir=\"5400000\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"35000\"/></a:srgbClr></a:outerShdw></a:effectLst>{scene}</a:effectStyle>";
            back = ph + Grad("<a:path path=\"circle\"><a:fillToRect l=\"50000\" t=\"-80000\" r=\"50000\" b=\"180000\"/></a:path>", Gs(0, "tint=40000 satMod=350000"), Gs(40000, "tint=45000 shade=99000 satMod=350000"), Gs(100000, "shade=20000 satMod=255000"))
                + Grad("<a:path path=\"circle\"><a:fillToRect l=\"50000\" t=\"50000\" r=\"50000\" b=\"50000\"/></a:path>", Gs(0, "tint=80000 satMod=300000"), Gs(100000, "shade=30000 satMod=200000"));
        }
        else
        {
            fills = ph + Grad(Down, Gs(0, "lumMod=110000 satMod=105000 tint=67000"), Gs(50000, "lumMod=105000 satMod=103000 tint=73000"), Gs(100000, "lumMod=105000 satMod=109000 tint=81000"))
                + Grad(Down, Gs(0, "satMod=103000 lumMod=102000 tint=94000"), Gs(50000, "satMod=110000 lumMod=100000 shade=100000"), Gs(100000, "lumMod=99000 satMod=120000 shade=78000"));
            int[] widths = t.Look == "2023" ? [12700, 19050, 25400] : [6350, 12700, 19050];
            lines = string.Concat(widths.Select(w => $"<a:ln w=\"{w}\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">{ph}<a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/></a:ln>"));
            effects = "<a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad=\"57150\" dist=\"19050\" dir=\"5400000\" algn=\"ctr\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"63000\"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle>";
            back = ph + (t.Backgrounds is { } own ? string.Concat(own) : "<a:solidFill><a:schemeClr val=\"phClr\"><a:tint val=\"95000\"/><a:satMod val=\"170000\"/></a:schemeClr></a:solidFill>"
                + Grad(Down, Gs(0, "tint=93000 satMod=150000 shade=98000 lumMod=102000"), Gs(50000, "tint=98000 satMod=130000 shade=90000 lumMod=103000"), Gs(100000, "shade=63000 satMod=120000")));
        }
        return $"<a:fmtScheme name=\"Office\"><a:fillStyleLst>{fills}</a:fillStyleLst><a:lnStyleLst>{lines}</a:lnStyleLst><a:effectStyleLst>{effects}</a:effectStyleLst><a:bgFillStyleLst>{back}</a:bgFillStyleLst></a:fmtScheme>";
    }

    public static string Write(ThemeSpec t) =>
        $"{Ns.Head}<a:theme xmlns:a=\"{Ns.A}\" name=\"{t.Name}\"><a:themeElements>{ColorScheme(t.ColorName, t.Colors)}{FontScheme(t.FontName, t.Major, t.Minor)}{FormatScheme(t)}</a:themeElements>{t.Tail ?? "<a:objectDefaults/><a:extraClrSchemeLst/>"}</a:theme>";
}
