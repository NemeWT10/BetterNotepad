using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Drawing;

/// <summary>Writes theme parts: colors and fonts of one's own over the fills, lines and effects of the Office themes.</summary>
public static class ThemeXml
{
    /// <summary>The slots of a color scheme in the order of the file.</summary>
    public static readonly string[] Slots = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];

    /// <summary>The colors of the Office theme of 2013–2022.</summary>
    public static readonly string[] OfficeColors = ["000000", "FFFFFF", "44546A", "E7E6E6", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"];

    /// <summary>The Office theme of 2013–2022.</summary>
    public static string Office => Build("Office Theme", "Office", OfficeColors, "Office", "Calibri Light", "Calibri");

    /// <summary>The colors of the Office theme since 2023.</summary>
    public static readonly string[] CurrentColors = ["000000", "FFFFFF", "0E2841", "E8E8E8", "156082", "E97132", "196B24", "0F9ED5", "A02B93", "4EA72E", "467886", "96607D"];

    /// <summary>The Office theme since 2023: what a new presentation has.</summary>
    /// <param name="name">Shown in the design tab.</param>
    public static string Current(string name = "Office Theme") => Build(name, "Office", CurrentColors, "Office", "Aptos Display", "Aptos", true);

    /// <param name="current">Lines and defaults of the theme since 2023 (thicker lines) instead of those of 2013–2022, and fonts for all scripts.</param>
    public static string Build(string name, string colorsName, IReadOnlyList<string> colors, string fontsName, string major, string minor, bool current = false) =>
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<a:theme xmlns:a=\"" + Namespaces.A + "\" name=\"" + XmlText.Attr(name) + "\"><a:themeElements>" + Colors(colorsName, colors) + Fonts(fontsName, major, minor, current)
        + Format(current) + "</a:themeElements>" + (current ? LineDefault : "<a:objectDefaults/>") + "<a:extraClrSchemeLst/></a:theme>";

    private const string LineDefault = "<a:objectDefaults><a:lnDef><a:spPr/><a:bodyPr/><a:lstStyle/><a:style><a:lnRef idx=\"2\"><a:schemeClr val=\"accent1\"/></a:lnRef><a:fillRef idx=\"0\"><a:schemeClr val=\"accent1\"/></a:fillRef><a:effectRef idx=\"1\"><a:schemeClr val=\"accent1\"/></a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"tx1\"/></a:fontRef></a:style></a:lnDef></a:objectDefaults>";

    /// <summary>a:clrScheme; black and white as first pair are the window's colors.</summary>
    public static string Colors(string name, IReadOnlyList<string> colors) => $"<a:clrScheme name=\"{XmlText.Attr(name)}\">" + string.Concat(Slots.Select((s, i) => $"<a:{s}>" + (i switch
    {
        0 when colors[i] == "000000" => "<a:sysClr val=\"windowText\" lastClr=\"000000\"/>",
        1 when colors[i] == "FFFFFF" => "<a:sysClr val=\"window\" lastClr=\"FFFFFF\"/>",
        _ => $"<a:srgbClr val=\"{colors[i]}\"/>",
    }) + $"</a:{s}>")) + "</a:clrScheme>";

    /// <summary>a:fontScheme.</summary>
    /// <param name="scripts">With the usual fonts of other scripts.</param>
    public static string Fonts(string name, string major, string minor, bool scripts = false) =>
        $"<a:fontScheme name=\"{XmlText.Attr(name)}\"><a:majorFont>{Latin(major)}<a:ea typeface=\"\"/><a:cs typeface=\"\"/>{(scripts ? Others(true) : "")}</a:majorFont><a:minorFont>{Latin(minor)}<a:ea typeface=\"\"/><a:cs typeface=\"\"/>{(scripts ? Others(false) : "")}</a:minorFont></a:fontScheme>";

    /// <summary>Script = font, or heading font | text font.</summary>
    private const string ScriptFonts = "Jpan=游ゴシック Light|游ゴシック;Hang=맑은 고딕;Hans=等线 Light|等线;Hant=新細明體;Arab=Times New Roman|Arial;Hebr=Times New Roman|Arial;Thai=Angsana New|Cordia New;Ethi=Nyala;Beng=Vrinda;Gujr=Shruti;Khmr=MoolBoran|DaunPenh;Knda=Tunga;Guru=Raavi;Cans=Euphemia;Cher=Plantagenet Cherokee;Yiii=Microsoft Yi Baiti;Tibt=Microsoft Himalaya;Thaa=MV Boli;Deva=Mangal;Telu=Gautami;Taml=Latha;Syrc=Estrangelo Edessa;Orya=Kalinga;Mlym=Kartika;Laoo=DokChampa;Sinh=Iskoola Pota;Mong=Mongolian Baiti;Viet=Times New Roman|Arial;Uigh=Microsoft Uighur;Geor=Sylfaen;Armn=Arial;Bugi=Leelawadee UI;Bopo=Microsoft JhengHei;Java=Javanese Text;Lisu=Segoe UI;Mymr=Myanmar Text;Nkoo=Ebrima;Olck=Nirmala UI;Osma=Ebrima;Phag=Phagspa;Syrn=Estrangelo Edessa;Syrj=Estrangelo Edessa;Syre=Estrangelo Edessa;Sora=Nirmala UI;Tale=Microsoft Tai Le;Talu=Microsoft New Tai Lue;Tfng=Ebrima";

    private static string Others(bool major) => string.Concat(ScriptFonts.Split(';').Select(e => e.Split('=')).Select(e => e[1].Split('|') is var f ? $"<a:font script=\"{e[0]}\" typeface=\"{(major ? f[0] : f[^1])}\"/>" : ""));

    private static string Latin(string face) => $"<a:latin typeface=\"{XmlText.Attr(face)}\"" + (face switch { "Calibri" => " panose=\"020F0502020204030204\"", "Calibri Light" => " panose=\"020F0302020204030204\"", "Aptos" or "Aptos Display" => " panose=\"02110004020202020204\"", _ => "" }) + "/>";

    private const string Ph = "<a:schemeClr val=\"phClr\">", End = "</a:schemeClr>";

    private static string Format(bool current) => "<a:fmtScheme name=\"Office\"><a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>"
        + Gradient(("0", "<a:lumMod val=\"110000\"/><a:satMod val=\"105000\"/><a:tint val=\"67000\"/>"), ("50000", "<a:lumMod val=\"105000\"/><a:satMod val=\"103000\"/><a:tint val=\"73000\"/>"),
            ("100000", "<a:lumMod val=\"105000\"/><a:satMod val=\"109000\"/><a:tint val=\"81000\"/>"))
        + Gradient(("0", "<a:satMod val=\"103000\"/><a:lumMod val=\"102000\"/><a:tint val=\"94000\"/>"), ("50000", "<a:satMod val=\"110000\"/><a:lumMod val=\"100000\"/><a:shade val=\"100000\"/>"),
            ("100000", "<a:lumMod val=\"99000\"/><a:satMod val=\"120000\"/><a:shade val=\"78000\"/>"))
        + "</a:fillStyleLst><a:lnStyleLst>"
        + string.Concat((current ? new[] { "12700", "19050", "25400" } : ["6350", "12700", "19050"]).Select(static w =>
            $"<a:ln w=\"{w}\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/></a:ln>"))
        + "</a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad=\"57150\" dist=\"19050\" dir=\"5400000\" algn=\"ctr\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"63000\"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst>"
        + "<a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill>" + Ph + "<a:tint val=\"95000\"/><a:satMod val=\"170000\"/>" + End + "</a:solidFill>"
        + Gradient(("0", "<a:tint val=\"93000\"/><a:satMod val=\"150000\"/><a:shade val=\"98000\"/><a:lumMod val=\"102000\"/>"), ("50000",
            "<a:tint val=\"98000\"/><a:satMod val=\"130000\"/><a:shade val=\"90000\"/><a:lumMod val=\"103000\"/>"), ("100000", "<a:shade val=\"63000\"/><a:satMod val=\"120000\"/>"))
        + "</a:bgFillStyleLst></a:fmtScheme>";

    private static string Gradient(params (string At, string Change)[] stops) => "<a:gradFill rotWithShape=\"1\"><a:gsLst>"
        + string.Concat(stops.Select(static s => $"<a:gs pos=\"{s.At}\">{Ph}{s.Change}{End}</a:gs>")) + "</a:gsLst><a:lin ang=\"5400000\" scaled=\"0\"/></a:gradFill>";
}
