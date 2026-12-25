using System.Collections.Concurrent;
using BetterNotepad.Office.Xml;
using BetterNotepad.Slides.Model;

namespace BetterNotepad.Slides.Resolve;

/// <summary>A table style of the program: files name them only by their id, unless PowerPoint wrote the definition along.</summary>
/// <param name="Group">"best" (themed), "light", "medium", "dark", "none".</param>
/// <param name="Accent">1 … 6; 0 = black and white.</param>
public sealed record TableStyleInfo(string Id, string Name, string Group, int Accent);

/// <summary>PowerPoint's own table styles.</summary>
public static class TableStyles
{
    public const string MediumStyle2Accent1 = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";
    public const string NoStyleNoGrid = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}";
    public const string NoStyleGrid = "{5940675A-B579-460E-94D1-54222C63F5DA}";

    private static readonly string[][] Ids =
    [
        ["Themed Style 1", "", "3C2FFA5D-87B4-456A-9821-1D502468CF0F", "284E427A-3D55-4303-BF80-6455036E1DE7", "69C7853C-536D-4A76-A0AE-DD22124D55A5", "775DCB02-9BB8-47FD-8907-85C794F793BA",
            "35758FB7-9AC5-4552-8A53-C91805E547FA", "08FB837D-C827-4EFA-A057-4D05807E0F7C"],
        ["Themed Style 2", "", "D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7", "18603FDC-E32A-4AB5-989C-0864C3EAD2B8", "306799F8-075E-4A3A-A7F6-7FBC6576F1A4", "E269D01E-BC32-4049-B463-5C60D7B0CCD2",
            "327F97BB-C833-4FB7-BDE5-3F7075034690", "638B1855-1B75-4FBE-930C-398BA8C253C6"],
        ["Light Style 1", "9D7B030F-B1BA-407E-814F-0B05F660EEB4", "3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5", "0E3FDE45-AF77-4B5C-9715-49D594BDF05E", "C083E6E3-FA7D-4D7B-A595-EF9225AFEA82", "D27102A9-8310-4765-A935-A1911B00CA55",
            "5FD0F851-EC5A-4D38-B0AD-8093EC10F338", "68D230F3-CF80-4859-8CE7-A43EE81993B5"],
        ["Light Style 2", "7E9639D4-E3E2-4D34-9284-5A2195B3D0D7", "69012ECD-51FC-41F1-AA8D-1B2483CD663E", "72833802-FEF1-4C79-8D5D-14CF1EAF98D9", "F2DE63D5-997A-4646-A377-4702673A728D", "17292A2E-F333-43FB-9621-5CBBE7FDCDCB",
            "5A111915-BE36-4E01-A7E5-04B1672EAD32", "912C8C85-51F0-491E-9774-3900AFEF0FD7"],
        ["Light Style 3", "616DA210-FB5B-4158-B5E0-FEB733F419BA", "BC89EF96-8CEA-46FF-86C4-4CE0E7609802", "5DA37D80-6434-44D0-A028-1B22A696006F", "8799B23B-EC83-4686-B30A-512413B5E67A", "ED083AE6-46FA-4A59-8FB0-9F97EB10719F",
            "BDBED569-4797-4DF1-A0F4-6AAB3CD982D8", "E8B1032C-EA38-4F05-BA0D-38AFFFC7BED3"],
        ["Medium Style 1", "793D81CF-94F2-401A-BA57-92F5A7B2D0C5", "B301B821-A1FF-4177-AEE7-76D212191A09", "9DCAF9ED-07DC-4A11-8D7F-57B35C25682E", "1FECB4D8-DB02-4DC6-A0A2-4F2EBAE1DC90", "1E171933-4619-4E11-9A3F-F7608DF75F80",
            "FABFCF23-3B69-468F-B69F-88F6DE6A72F2", "10A1B5D5-9B99-4C35-A422-299274C87663"],
        ["Medium Style 2", "073A0DAA-6AF3-43AB-8588-CEC1D06C72B9", "5C22544A-7EE6-4342-B048-85BDC9FD1C3A", "21E4AEA4-8DFA-4A89-87EB-49C32662AFE0", "F5AB1C69-6EDB-4FF4-983F-18BD219EF322", "00A15C55-8517-42AA-B614-E9B94910E393",
            "7DF18680-E054-41AD-8BC1-D1AEF772440D", "93296810-A885-4BE3-A3E7-6D5BEEA58F35"],
        ["Medium Style 3", "8EC20E35-A176-4012-BC5E-935CFFF8708E", "6E25E649-3F16-4E02-A733-19D2CDBF48F0", "85BE263C-DBD7-4A20-BB59-AAB30ACAA65A", "EB344D84-9AFB-497E-A393-DC336BA19D2E", "EB9631B5-78F2-41C9-869B-9F39066F8104",
            "74C1A8A3-306A-4EB7-A6B1-4F7E0EB9C5D6", "2A488322-F2BA-4B5B-9748-0D474271808F"],
        ["Medium Style 4", "D7AC3CCA-C797-4891-BE02-D94E43425B78", "69CF1AB2-1976-4502-BF36-3FF5EA218861", "8A107856-5554-42FB-B03E-39F5DBC370BA", "0505E3EF-67EA-436B-97B2-0124C06EBD24", "C4B1156A-380E-4F78-BDF5-A606A8083BF9",
            "22838BEF-8BB2-4498-84A7-C5851F593DF1", "16D9F66E-5EB9-4882-86FB-DCBF35E3C3E4"],
        ["Dark Style 1", "E8034E78-7F5D-4C2E-B375-FC64B27BC917", "125E5076-3810-47DD-B79F-674D7AD40C01", "37CE84F3-28C3-443E-9E96-99CF82512B78", "D03447BB-5D67-496B-8E87-E561075AD55C", "E929F9F4-4A8F-4326-A1B4-22849713DDAB",
            "8FD4443E-F989-4FC4-A0C8-D5A2AF1F390B", "AF606853-7671-496A-8E4F-DF71F8EC918B"],
        ["Dark Style 2", "5202B0CA-FC54-4496-8BCA-5EF66A818D29", "0660B408-B3CF-4A94-85FC-2B1E0A45F4A2", "", "91EBBBCC-DAD2-459C-BE2E-F6DE35CF9A28", "", "46F890A9-2807-4EBB-B81D-B2AA78EC7F39", ""],
    ];

    /// <summary>All of them in the order of PowerPoint's gallery groups.</summary>
    public static IReadOnlyList<TableStyleInfo> All { get; } = List();

    private static readonly ConcurrentDictionary<string, Fragment?> Made = new(StringComparer.OrdinalIgnoreCase);

    private static List<TableStyleInfo> List()
    {
        var list = new List<TableStyleInfo> { new(NoStyleNoGrid, "No Style, No Grid", "none", 0), new(NoStyleGrid, "No Style, Table Grid", "none", 0) };
        foreach (var row in Ids)
            for (var a = 0; a < 7; a++)
            {
                if (row[a + 1].Length == 0) continue;
                var name = row[0] == "Dark Style 2" && a > 0 ? $"Dark Style 2 - Accent {a}/Accent {a + 1}" : a == 0 ? row[0] : $"{row[0]} - Accent {a}";
                list.Add(new TableStyleInfo("{" + row[a + 1] + "}", name, row[0].Split(' ')[0] switch { "Themed" => "best", "Light" => "light", "Medium" => "medium", _ => "dark" }, a));
            }
        return list;
    }

    /// <summary>A style by its id: the definition in the file, else the program's own; null when neither knows it.</summary>
    internal static XElem? Find(TextPart part, string? id)
    {
        if (id is null) return null;
        foreach (var s in part.Element.ChildrenNamed("a:tblStyle"))
            if (string.Equals(s["styleId"], id, StringComparison.OrdinalIgnoreCase)) return s;
        return BuiltIn(id)?.Element;
    }

    /// <summary>The definition of one of the program's styles, to be put into tableStyles.xml when a table starts using it.</summary>
    internal static Fragment? BuiltIn(string id) => Made.GetOrAdd(id, static key => All.FirstOrDefault(s => string.Equals(s.Id, key, StringComparison.OrdinalIgnoreCase)) is { } info ? Fragment.Parse(Define(info)) : null);

    private static string Define(TableStyleInfo s)
    {
        var main = s.Accent == 0 ? "dk1" : "accent" + s.Accent;
        string Color(string name, string change = "") => change.Length == 0 ? $"<a:schemeClr val=\"{name}\"/>" : $"<a:schemeClr val=\"{name}\">{change}</a:schemeClr>";
        string Fill(string color) => $"<a:fill><a:solidFill>{color}</a:solidFill></a:fill>";
        string Tint(int percent) => $"<a:tint val=\"{percent * 1000}\"/>";
        string Shade(int percent) => $"<a:shade val=\"{percent * 1000}\"/>";
        string Alpha(int percent) => $"<a:alpha val=\"{percent * 1000}\"/>";
        string Line(string side, int width, string color, string kind = "sng") => $"<a:{side}><a:ln w=\"{width}\" cmpd=\"{kind}\"><a:solidFill>{color}</a:solidFill></a:ln></a:{side}>";
        string No(string side) => $"<a:{side}><a:ln><a:noFill/></a:ln></a:{side}>";
        string Sides(string names, Func<string, string> one) => string.Concat(names.Split(' ').Select(one));
        string Text(string color, bool bold = false) => $"<a:tcTxStyle{(bold ? " b=\"on\"" : "")}><a:fontRef idx=\"minor\"><a:scrgbClr r=\"0\" g=\"0\" b=\"0\"/></a:fontRef>{Color(color)}</a:tcTxStyle>";
        string Part(string name, string text, string borders, string fill) => $"<a:{name}>{text}<a:tcStyle>{(borders.Length == 0 ? "<a:tcBdr/>" : $"<a:tcBdr>{borders}</a:tcBdr>")}{fill}</a:tcStyle></a:{name}>";
        const string bold = "<a:tcTxStyle b=\"on\"/>", none = "<a:fill><a:noFill/></a:fill>", outer = "left right top bottom", all = "left right top bottom insideH insideV";
        var body = s.Name switch
        {
            "No Style, No Grid" => Part("wholeTbl", Text("tx1"), Sides(all, No), none),
            "No Style, Table Grid" => Part("wholeTbl", Text("tx1"), Sides(all, n => Line(n, 12700, Color("tx1"))), none),
            _ => s.Name.Split(" - ")[0] switch
            {
                "Themed Style 1" => $"<a:tblBg><a:fillRef idx=\"2\">{Color(main)}</a:fillRef><a:effectRef idx=\"1\">{Color(main)}</a:effectRef></a:tblBg>"
                    + Part("wholeTbl", Text("dk1"), Sides(all, n => Line(n, 6350, Color(main))), none) + Bands(Fill(Color(main, Alpha(40)))) + Part("lastCol", bold, Sides(outer + " insideH", n => Line(n, 12700, Color(main))) + No("insideV"), "")
                    + Part("firstCol", bold, Sides(outer + " insideH", n => Line(n, 12700, Color(main))) + No("insideV"), "")
                    + Part("lastRow", bold, Sides("left right top bottom", n => Line(n, 12700, Color(main))) + No("insideH") + No("insideV"), none)
                    + Part("firstRow", Text("lt1", true), Sides("left right top", n => Line(n, 6350, Color(main))) + Line("bottom", 12700, Color("lt1")) + No("insideH") + No("insideV"), Fill(Color(main))),
                "Themed Style 2" => $"<a:tblBg><a:fillRef idx=\"3\">{Color(main)}</a:fillRef><a:effectRef idx=\"3\">{Color(main)}</a:effectRef></a:tblBg>"
                    + Part("wholeTbl", Text("lt1"), Sides(outer, n => Line(n, 6350, Color(main, Tint(50)))) + No("insideH") + No("insideV"), none) + Bands(Fill(Color("lt1", Alpha(20))))
                    + Part("lastCol", bold, Line("left", 12700, Color("lt1")), "") + Part("firstCol", bold, Line("right", 12700, Color("lt1")), "") + Part("lastRow", bold, Line("top", 12700, Color("lt1")), "")
                    + Part("firstRow", bold, Line("bottom", 19050, Color("lt1")), ""),
                "Light Style 1" => Part("wholeTbl", Text("tx1"), No("left") + No("right") + Sides("top bottom", n => Line(n, 12700, Color(main))) + No("insideH") + No("insideV"), none) + Bands(Fill(Color(main, Alpha(20))))
                    + Part("lastCol", bold, "", "") + Part("firstCol", bold, "", "") + Part("lastRow", bold, Line("top", 12700, Color(main)), none) + Part("firstRow", bold, Line("bottom", 12700, Color(main)), none),
                "Light Style 2" => Part("wholeTbl", Text("tx1"), Sides(outer, n => Line(n, 9525, Color(main))) + No("insideH") + No("insideV"), none)
                    + Part("band1H", "", Sides("top bottom", n => Line(n, 9525, Color(main))), "") + Part("band1V", "", Sides("left right", n => Line(n, 9525, Color(main))), "") + Part("lastCol", bold, "", "") + Part("firstCol", bold, "", "")
                    + Part("lastRow", bold, Line("top", 50800, Color(main), "dbl"), "") + Part("firstRow", Text("bg1", true), "", Fill(Color(main))),
                "Light Style 3" => Part("wholeTbl", Text("tx1"), Sides(all, n => Line(n, 12700, Color(main))), none) + Bands(Fill(Color(main, Alpha(20)))) + Part("lastCol", bold, "", "") + Part("firstCol", bold, "", "")
                    + Part("lastRow", bold, Line("top", 50800, Color(main), "dbl"), none) + Part("firstRow", Text(main == "dk1" ? "tx1" : main, true), Line("bottom", 25400, Color(main)), none),
                "Medium Style 1" => Part("wholeTbl", Text("dk1"), Sides(outer + " insideH", n => Line(n, 12700, Color(main))) + No("insideV"), Fill(Color("lt1"))) + Bands(Fill(Color(main, Tint(20))))
                    + Part("lastCol", bold, "", "") + Part("firstCol", bold, "", "") + Part("lastRow", bold, Line("top", 50800, Color(main), "dbl"), Fill(Color("lt1"))) + Part("firstRow", Text("lt1", true), "", Fill(Color(main))),
                "Medium Style 2" => Part("wholeTbl", Text("dk1"), Sides(all, n => Line(n, 12700, Color("lt1"))), Fill(Color(main, Tint(20)))) + Bands(Fill(Color(main, Tint(40)))) + Part("lastCol", Text("lt1", true), "", Fill(Color(main)))
                    + Part("firstCol", Text("lt1", true), "", Fill(Color(main))) + Part("lastRow", Text("lt1", true), Line("top", 38100, Color("lt1")), Fill(Color(main)))
                    + Part("firstRow", Text("lt1", true), Line("bottom", 38100, Color("lt1")), Fill(Color(main))),
                "Medium Style 3" => Part("wholeTbl", Text("dk1"), No("left") + No("right") + Sides("top bottom", n => Line(n, 25400, Color("dk1"))) + No("insideH") + No("insideV"), Fill(Color("lt1"))) + Bands(Fill(Color("dk1", Tint(20))))
                    + Part("lastCol", Text("lt1", true), "", Fill(Color(main))) + Part("firstCol", Text("lt1", true), "", Fill(Color(main))) + Part("lastRow", bold, Line("top", 50800, Color("dk1"), "dbl"), Fill(Color("lt1")))
                    + Part("seCell", Text("dk1", true), "", "") + Part("swCell", Text("dk1", true), "", "") + Part("firstRow", Text("lt1", true), Line("bottom", 25400, Color("dk1")), Fill(Color(main))),
                "Medium Style 4" => Part("wholeTbl", Text("dk1"), Sides(all, n => Line(n, 12700, Color(main))), Fill(Color(main, Tint(20)))) + Bands(Fill(Color(main, Tint(40)))) + Part("lastCol", bold, "", "") + Part("firstCol", bold, "", "")
                    + Part("lastRow", bold, Line("top", 25400, Color(main)), Fill(Color(main, Tint(20)))) + Part("firstRow", bold, "", Fill(Color(main, Tint(20)))),
                "Dark Style 1" when s.Accent == 0 => Part("wholeTbl", Text("lt1"), Sides(all, No), Fill(Color("dk1", Tint(20)))) + Bands(Fill(Color("dk1", Tint(40)))) + Part("lastCol", bold, Line("left", 25400, Color("lt1")), Fill(Color("dk1", Tint(60))))
                    + Part("firstCol", bold, Line("right", 25400, Color("lt1")), Fill(Color("dk1", Tint(60)))) + Part("lastRow", bold, Line("top", 25400, Color("lt1")), Fill(Color("dk1", Tint(60))))
                    + Part("firstRow", bold, Line("bottom", 25400, Color("lt1")), Fill(Color("dk1"))),
                "Dark Style 1" => Part("wholeTbl", Text("lt1"), Sides(all, No), Fill(Color(main))) + Bands(Fill(Color(main, Shade(60)))) + Part("lastCol", bold, Line("left", 25400, Color("lt1")), Fill(Color(main, Shade(60))))
                    + Part("firstCol", bold, Line("right", 25400, Color("lt1")), Fill(Color(main, Shade(60)))) + Part("lastRow", bold, Line("top", 25400, Color("lt1")), Fill(Color(main, Shade(40))))
                    + Part("firstRow", bold, Line("bottom", 25400, Color("lt1")), Fill(Color("dk1"))),
                _ => Part("wholeTbl", Text("dk1"), Sides(all, No), Fill(Color(main, Tint(20)))) + Bands(Fill(Color(main, Tint(40)))) + Part("lastCol", bold, "", "") + Part("firstCol", bold, "", "")
                    + Part("lastRow", bold, Line("top", 50800, Color("dk1"), "dbl"), Fill(Color(main, Tint(20)))) + Part("firstRow", Text("lt1"), "", Fill(Color(s.Accent == 0 ? "dk1" : "accent" + (s.Accent + 1)))),
            },
        };
        return $"<a:tblStyle styleId=\"{s.Id}\" styleName=\"{s.Name}\">{body}</a:tblStyle>";

        string Bands(string fill) => Part("band1H", "", "", fill) + "<a:band2H><a:tcStyle><a:tcBdr/></a:tcStyle></a:band2H>" + Part("band1V", "", "", fill) + "<a:band2V><a:tcStyle><a:tcBdr/></a:tcStyle></a:band2V>";
    }
}
