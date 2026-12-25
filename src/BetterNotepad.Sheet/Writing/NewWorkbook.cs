using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Sheet.Writing;

/// <summary>The parts of an empty workbook.</summary>
internal static class NewWorkbook
{
    private const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n", Main = "application/vnd.openxmlformats-officedocument.spreadsheetml.";

    /// <summary>The prefixes Excel's own sheets declare: pieces of other sheets may use them.</summary>
    public const string SheetPrefixes = " xmlns:mc=\"" + Namespaces.Mc + "\" mc:Ignorable=\"x14ac xr xr2 xr3\" xmlns:x14ac=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\" xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\""
        + " xmlns:xr2=\"http://schemas.microsoft.com/office/spreadsheetml/2015/revision2\" xmlns:xr3=\"http://schemas.microsoft.com/office/spreadsheetml/2016/revision3\"";

    public const string Styles = Head + "<styleSheet xmlns=\"" + Namespaces.X + "\"><fonts count=\"1\"><font><sz val=\"11\"/><color theme=\"1\"/><name val=\"Calibri\"/><family val=\"2\"/><scheme val=\"minor\"/></font></fonts>"
        + "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
        + "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs>"
        + "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles><dxfs count=\"0\"/><tableStyles count=\"0\" defaultTableStyle=\"TableStyleMedium2\" defaultPivotStyle=\"PivotStyleLight16\"/></styleSheet>";

    /// <summary>Marks formulas as dynamic arrays (cm="1").</summary>
    public const string Metadata = Head + "<metadata xmlns=\"" + Namespaces.X + "\" xmlns:xda=\"http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray\"><metadataTypes count=\"1\"><metadataType name=\"XLDAPR\" minSupportedVersion=\"120000\" copy=\"1\" pasteAll=\"1\""
        + " pasteValues=\"1\" merge=\"1\" splitFirst=\"1\" rowColShift=\"1\" clearFormats=\"1\" clearComments=\"1\" assign=\"1\" coerce=\"1\" cellMeta=\"1\"/></metadataTypes><futureMetadata name=\"XLDAPR\" count=\"1\"><bk><extLst><ext uri=\"{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}\">"
        + "<xda:dynamicArrayProperties fDynamic=\"1\" fCollapsed=\"0\"/></ext></extLst></bk></futureMetadata><cellMetadata count=\"1\"><bk><rc t=\"1\" v=\"0\"/></bk></cellMetadata></metadata>";

    private static string Theme()
    {
        string Color(string name, string rgb) => $"<a:{name}><a:srgbClr val=\"{rgb}\"/></a:{name}>";
        const string solid = "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>";
        string Line(int width) => $"<a:ln w=\"{width}\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">{solid}<a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/></a:ln>";
        const string effect = "<a:effectStyle><a:effectLst/></a:effectStyle>";
        string Font(string name, string face) => $"<a:{name}><a:latin typeface=\"{face}\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:{name}>";
        return $"{Head}<a:theme xmlns:a=\"{Namespaces.A}\" name=\"Office\"><a:themeElements><a:clrScheme name=\"Office\"><a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1><a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1>"
            + Color("dk2", "44546A") + Color("lt2", "E7E6E6") + Color("accent1", "4472C4") + Color("accent2", "ED7D31") + Color("accent3", "A5A5A5") + Color("accent4", "FFC000") + Color("accent5", "5B9BD5") + Color("accent6", "70AD47") + Color("hlink", "0563C1")
            + Color("folHlink", "954F72") + $"</a:clrScheme><a:fontScheme name=\"Office\">{Font("majorFont", "Calibri Light")}{Font("minorFont", "Calibri")}</a:fontScheme><a:fmtScheme name=\"Office\"><a:fillStyleLst>{solid}{solid}{solid}</a:fillStyleLst>"
            + $"<a:lnStyleLst>{Line(6350)}{Line(12700)}{Line(19050)}</a:lnStyleLst><a:effectStyleLst>{effect}{effect}{effect}</a:effectStyleLst><a:bgFillStyleLst>{solid}{solid}{solid}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>";
    }

    public static OfficePackage Package(string sheet, bool a4)
    {
        var p = OfficePackage.CreateEmpty();
        p.SetText("xl/workbook.xml", $"{Head}<workbook xmlns=\"{Namespaces.X}\" xmlns:r=\"{Namespaces.R}\"><workbookPr/><bookViews><workbookView xWindow=\"0\" yWindow=\"0\" windowWidth=\"28800\" windowHeight=\"15000\"/></bookViews><sheets><sheet name=\"{sheet}\" sheetId=\"1\" r:id=\"rId1\"/></sheets><calcPr calcId=\"191029\"/></workbook>", Main + "sheet.main+xml");
        p.SetText("xl/worksheets/sheet1.xml", $"{Head}<worksheet xmlns=\"{Namespaces.X}\" xmlns:r=\"{Namespaces.R}\"><dimension ref=\"A1\"/><sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\"/></sheetViews><sheetFormatPr defaultRowHeight=\"15\"/><sheetData/>"
            + $"<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>{(a4 ? "<pageSetup paperSize=\"9\" orientation=\"portrait\"/>" : "")}</worksheet>", Main + "worksheet+xml");
        p.SetText("xl/styles.xml", Styles, Main + "styles+xml");
        p.SetText("xl/theme/theme1.xml", Theme(), "application/vnd.openxmlformats-officedocument.theme+xml");
        p.AddRel("", "officeDocument", "xl/workbook.xml");
        p.AddRel("xl/workbook.xml", "worksheet", "xl/worksheets/sheet1.xml");
        p.AddRel("xl/workbook.xml", "styles", "xl/styles.xml");
        p.AddRel("xl/workbook.xml", "theme", "xl/theme/theme1.xml");
        return p;
    }
}
