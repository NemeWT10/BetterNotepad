using System.Text;
using BetterNotepad.OpenDocument;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.Office.Tests.OpenDocument;

/// <summary>Spreadsheets written by hand in the form LibreOffice Calc gives them: its attributes in two namespaces, its repeated rows to the end of the sheet, its settings.</summary>
internal static class LibreSheets
{
    /// <summary>What follows the last used row: the rest of the million, as LibreOffice writes it.</summary>
    public static string Rest(int used, string cell = "<table:table-cell table:number-columns-repeated=\"16384\"/>") =>
        $"<table:table-row table:style-name=\"ro1\" table:number-rows-repeated=\"{1048576 - used - 1}\">{cell}</table:table-row><table:table-row table:style-name=\"ro1\">{cell}</table:table-row>";

    public static string Table(string name, string rows, int used, string columns = "<table:table-column table:style-name=\"co1\" table:number-columns-repeated=\"16384\" table:default-cell-style-name=\"Default\"/>", string before = "", string after = "", string attributes = "") =>
        $"<table:table table:name=\"{name}\" table:style-name=\"ta1\"{attributes}>{before}{columns}{rows}{Rest(used)}{after}</table:table>";

    public static string Row(params string[] cells) => $"<table:table-row table:style-name=\"ro1\">{string.Concat(cells)}</table:table-row>";

    public static string N(string value, string style = "", string formula = "") =>
        $"<table:table-cell{(style.Length > 0 ? $" table:style-name=\"{style}\"" : "")}{(formula.Length > 0 ? $" table:formula=\"{formula}\"" : "")} office:value-type=\"float\" office:value=\"{value}\" calcext:value-type=\"float\"><text:p>{value.Replace('.', ',')}</text:p></table:table-cell>";

    public static string S(string text, string style = "", string formula = "") =>
        $"<table:table-cell{(style.Length > 0 ? $" table:style-name=\"{style}\"" : "")}{(formula.Length > 0 ? $" table:formula=\"{formula}\"" : "")} office:value-type=\"string\"{(formula.Length > 0 ? $" office:string-value=\"{text}\"" : "")} calcext:value-type=\"string\"><text:p>{text}</text:p></table:table-cell>";

    public const string Empty = "<table:table-cell/>";

    private const string Automatic =
        "<style:style style:name=\"co1\" style:family=\"table-column\"><style:table-column-properties fo:break-before=\"auto\" style:column-width=\"2.258cm\"/></style:style>"
        + "<style:style style:name=\"co2\" style:family=\"table-column\"><style:table-column-properties fo:break-before=\"auto\" style:column-width=\"5cm\"/></style:style>"
        + "<style:style style:name=\"ro1\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"0.452cm\" fo:break-before=\"auto\" style:use-optimal-row-height=\"true\"/></style:style>"
        + "<style:style style:name=\"ro2\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"1cm\" fo:break-before=\"auto\" style:use-optimal-row-height=\"false\"/></style:style>"
        + "<style:style style:name=\"ta1\" style:family=\"table\" style:master-page-name=\"Default\"><style:table-properties table:display=\"true\" style:writing-mode=\"lr-tb\"/></style:style>";

    private const string Styles =
        "<office:font-face-decls><style:font-face style:name=\"Liberation Sans\" svg:font-family=\"&apos;Liberation Sans&apos;\" style:font-family-generic=\"swiss\" style:font-pitch=\"variable\"/></office:font-face-decls><office:styles>"
        + "<style:default-style style:family=\"table-cell\"><style:paragraph-properties style:tab-stop-distance=\"1.25cm\"/><style:text-properties style:font-name=\"Liberation Sans\" fo:language=\"pl\" fo:country=\"PL\"/></style:default-style>"
        + "<number:number-style style:name=\"N0\"><number:number number:min-integer-digits=\"1\"/></number:number-style><style:style style:name=\"Default\" style:family=\"table-cell\"/>"
        + "<style:style style:name=\"Good\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:table-cell-properties fo:background-color=\"#ccffcc\"/><style:text-properties fo:color=\"#006600\"/></style:style>"
        + "<style:style style:name=\"Bad\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:table-cell-properties fo:background-color=\"#ffcccc\"/><style:text-properties fo:color=\"#cc0000\" fo:font-weight=\"bold\"/></style:style>"
        + "<style:style style:name=\"Mój_20_styl\" style:display-name=\"Mój styl\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:table-cell-properties fo:border=\"0.74pt solid #000000\"/></style:style></office:styles>";

    private const string Layout =
        "<office:automatic-styles><style:page-layout style:name=\"Mpm1\"><style:page-layout-properties style:writing-mode=\"lr-tb\"/><style:header-style><style:header-footer-properties fo:min-height=\"0.75cm\" fo:margin-left=\"0cm\" fo:margin-right=\"0cm\" fo:margin-bottom=\"0.25cm\"/></style:header-style>"
        + "<style:footer-style><style:header-footer-properties fo:min-height=\"0.75cm\" fo:margin-left=\"0cm\" fo:margin-right=\"0cm\" fo:margin-top=\"0.25cm\"/></style:footer-style></style:page-layout></office:automatic-styles>"
        + "<office:master-styles><style:master-page style:name=\"Default\" style:page-layout-name=\"Mpm1\"><style:header><text:p><text:sheet-name>???</text:sheet-name></text:p></style:header><style:header-left style:display=\"false\"/>"
        + "<style:footer><text:p>Strona <text:page-number>1</text:page-number></text:p></style:footer><style:footer-left style:display=\"false\"/></style:master-page></office:master-styles>";

    /// <summary>The file of LibreOffice around tables.</summary>
    /// <param name="after">Behind the tables: names, database ranges, pivot tables.</param>
    public static OdfPackageWriter Build(string tables, string automatic = "", string after = "", string before = "<table:calculation-settings table:automatic-find-labels=\"false\" table:use-regular-expressions=\"false\" table:use-wildcards=\"true\"/>",
        string settings = "", string? layout = null, string styles = "", Action<OdfPackageWriter>? parts = null)
    {
        var w = new OdfPackageWriter(OdfKind.Spreadsheet, template: false);
        w.AddXml("content", $"<office:scripts/><office:font-face-decls/><office:automatic-styles>{Automatic}{automatic}</office:automatic-styles><office:body><office:spreadsheet>{before}{tables}{after}</office:spreadsheet></office:body>");
        w.AddXml("styles", Styles.Replace("</office:styles>", styles + "</office:styles>") + (layout ?? Layout));
        if (settings.Length > 0) w.AddXml("settings", $"<office:settings><config:config-item-set config:name=\"ooo:view-settings\"><config:config-item-map-indexed config:name=\"Views\"><config:config-item-map-entry>{settings}</config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings>");
        parts?.Invoke(w);
        return w;
    }

    public static string Item(string name, string type, string value) => $"<config:config-item config:name=\"{name}\" config:type=\"{type}\">{value}</config:config-item>";

    // ───────────── the files ─────────────

    /// <summary>All files by name.</summary>
    public static IReadOnlyDictionary<string, Func<OdfPackageWriter>> All { get; } = new Dictionary<string, Func<OdfPackageWriter>>(StringComparer.Ordinal)
    {
        ["lo-01-values"] = Values, ["lo-02-rows"] = Rows, ["lo-03-formulas"] = Formulas, ["lo-04-looks"] = Looks, ["lo-05-conditions"] = Conditions, ["lo-06-old-conditions"] = OldConditions, ["lo-07-checks"] = Checks, ["lo-08-notes"] = Notes,
        ["lo-09-ranges"] = Ranges, ["lo-10-chart"] = Chart, ["lo-11-shapes"] = Shapes, ["lo-12-views"] = Views, ["lo-13-print"] = Print, ["lo-14-pivot"] = Pivot, ["lo-15-sparklines"] = Sparklines, ["lo-16-protected"] = Protected,
    };

    private static string Cell(string type, string value, string text, string style = "", string own = "") => $"<table:table-cell{(style.Length > 0 ? $" table:style-name=\"{style}\"" : "")} office:value-type=\"{type}\" {value} calcext:value-type=\"{(own.Length > 0 ? own : type)}\"><text:p>{text}</text:p></table:table-cell>";

    public static OdfPackageWriter Values() => Build(Table("Wartości",
        Row(S("Zażółć gęślą jaźń"), N("1234.5"), Cell("currency", "office:currency=\"PLN\" office:value=\"99.9\"", "99,90 zł", "ce1"), Cell("percentage", "office:value=\"0.256\"", "25,60%", "ce2"), Cell("date", "office:date-value=\"2026-03-14\"", "14.03.2026", "ce3"))
        + Row(Cell("time", "office:time-value=\"PT13H45M30S\"", "13:45:30", "ce4"), Cell("boolean", "office:boolean-value=\"true\"", "PRAWDA", "ce5"), Cell("date", "office:date-value=\"2026-03-14T18:30:00\"", "14.03.26 18:30", "ce6"), Cell("time", "office:time-value=\"PT49H30M00S\"", "49:30", "ce7"), N("-0.000125"))
        // LibreOffice calls an error a string and tells the truth beside it
        + Row(Cell("string", "table:formula=\"of:=1/0\" office:string-value=\"\"", "#DIV/0!", own: "error"), Cell("string", "table:formula=\"of:=NA()\" office:string-value=\"\"", "#N/D!", own: "error"), Cell("string", "table:formula=\"of:=SQRT(-1)\" office:string-value=\"\"", "Err:502", own: "error"),
            S("<text:s text:c=\"2\"/>dwie spacje<text:s/> i tab<text:tab/>x"), "<table:table-cell office:value-type=\"string\" calcext:value-type=\"string\"><text:p>pierwszy</text:p><text:p>drugi &amp; &lt;trzeci&gt;</text:p></table:table-cell>")
        // no style, still a date
        + Row(Cell("date", "office:date-value=\"1999-12-31\"", "1999-12-31"), Cell("percentage", "office:value=\"0.5\"", "50%"), Cell("date", "office:date-value=\"1899-12-30\"", "1899-12-30"), Cell("date", "office:date-value=\"1850-05-01\"", "1850-05-01"), Cell("date", "office:date-value=\"1900-01-05\"", "05.01.1900", "ce3")), 4),
        "<number:currency-style style:name=\"N10\"><number:number number:decimal-places=\"2\" number:min-decimal-places=\"2\" number:min-integer-digits=\"1\" number:grouping=\"true\"/><number:text> </number:text><number:currency-symbol number:language=\"pl\" number:country=\"PL\">zł</number:currency-symbol></number:currency-style>"
        + "<number:percentage-style style:name=\"N11\"><number:number number:decimal-places=\"2\" number:min-decimal-places=\"2\" number:min-integer-digits=\"1\"/><number:text>%</number:text></number:percentage-style>"
        + "<number:date-style style:name=\"N36\" number:automatic-order=\"true\"><number:day number:style=\"long\"/><number:text>.</number:text><number:month number:style=\"long\"/><number:text>.</number:text><number:year number:style=\"long\"/></number:date-style>"
        + "<number:time-style style:name=\"N41\"><number:hours number:style=\"long\"/><number:text>:</number:text><number:minutes number:style=\"long\"/><number:text>:</number:text><number:seconds number:style=\"long\"/></number:time-style>"
        + "<number:boolean-style style:name=\"N99\"><number:boolean/></number:boolean-style>"
        + "<number:date-style style:name=\"N50\"><number:day number:style=\"long\"/><number:text>.</number:text><number:month number:style=\"long\"/><number:text>.</number:text><number:year/><number:text> </number:text><number:hours number:style=\"long\"/><number:text>:</number:text><number:minutes number:style=\"long\"/></number:date-style>"
        + "<number:time-style style:name=\"N43\" number:truncate-on-overflow=\"false\"><number:hours/><number:text>:</number:text><number:minutes number:style=\"long\"/></number:time-style>"
        + string.Concat(new[] { "N10", "N11", "N36", "N41", "N99", "N50", "N43" }.Select((n, i) => $"<style:style style:name=\"ce{i + 1}\" style:family=\"table-cell\" style:parent-style-name=\"Default\" style:data-style-name=\"{n}\"/>")));

    public static OdfPackageWriter Rows() => Build(
        $"<table:table table:name=\"Wiersze\" table:style-name=\"ta1\"><table:table-column table:style-name=\"co2\" table:default-cell-style-name=\"Default\"/><table:table-column-group table:display=\"false\"><table:table-column table:style-name=\"co1\" table:visibility=\"collapse\" table:number-columns-repeated=\"2\" table:default-cell-style-name=\"Good\"/></table:table-column-group>"
        + "<table:table-column table:style-name=\"co1\" table:number-columns-repeated=\"16381\" table:default-cell-style-name=\"Default\"/>"
        + Row(S("a"), N("1"), N("2"), Empty, S("e"))
        + $"<table:table-row table:style-name=\"ro2\" table:number-rows-repeated=\"3\">{N("7")}<table:table-cell table:number-columns-repeated=\"16383\"/></table:table-row>"
        + $"<table:table-row-group><table:table-row-group table:display=\"false\"><table:table-row table:style-name=\"ro1\" table:visibility=\"collapse\">{S("ukryty")}</table:table-row></table:table-row-group>{Row(S("w grupie"))}</table:table-row-group>"
        + $"<table:table-row table:style-name=\"ro1\" table:visibility=\"filter\">{S("odfiltrowany")}</table:table-row>"
        + "<table:table-row table:style-name=\"ro1\"><table:table-cell table:style-name=\"Bad\" office:value-type=\"string\" calcext:value-type=\"string\" table:number-columns-spanned=\"2\" table:number-rows-spanned=\"2\"><text:p>scalone</text:p></table:table-cell><table:covered-table-cell table:number-columns-repeated=\"1\"/><table:table-cell table:style-name=\"Good\" table:number-columns-repeated=\"3\"/></table:table-row>"
        + "<table:table-row table:style-name=\"ro1\"><table:covered-table-cell table:number-columns-repeated=\"2\"/></table:table-row>"
        // a whole row in one color
        + "<table:table-row table:style-name=\"ro1\"><table:table-cell/><table:table-cell table:style-name=\"Bad\" table:number-columns-repeated=\"16383\"/></table:table-row>"
        + $"<table:table-row table:style-name=\"ro1\" table:number-rows-repeated=\"100000\"><table:table-cell table:number-columns-repeated=\"16384\"/></table:table-row>{Row(S("daleko"))}{Rest(100011)}</table:table>");

    public static OdfPackageWriter Formulas() => Build(Table("Dane",
        Row(N("1"), N("2"), N("3"), N("6", formula: "of:=SUM([.A1:.C1])"), N("6", formula: "of:=SUM([$'Drugi arkusz'.A1:.C1])"))
        + Row(N("4"), N("5"), N("6"), S("1;2", formula: "of:=[.A2]&amp;&quot;;&quot;&amp;[.$B$1]"), N("3", formula: "of:=SUM([.A1:.A2]~[.C1])"))
        + Row(N("5", formula: "of:=SUM([.A1:.B2]![.B1:.C2])"), N("2026", formula: "of:=YEAR(TODAY())"), N("10", formula: "of:=CEILING(7;5)"), N("0.5", formula: "of:=LEGACY.NORMSDIST(0)"), N("28", formula: "of:=ORG.OPENOFFICE.DAYSINMONTH(DATE(2026;2;1))"))
        + Row($"<table:table-cell table:formula=\"of:={{1;2|3;4}}*2\" table:number-matrix-columns-spanned=\"2\" table:number-matrix-rows-spanned=\"2\" office:value-type=\"float\" office:value=\"2\" calcext:value-type=\"float\"><text:p>2</text:p></table:table-cell>", N("4"), N("11", formula: "of:=SUM([Dane.A1:$'Drugi arkusz'.A1])"), N("45396", formula: "of:=ORG.OPENOFFICE.EASTERSUNDAY(2024)"), N("21", formula: "of:=SUM([.A1:.XFD2])"))
        + Row(N("6"), N("8"), N("7", formula: "of:=SUM([&apos;file:///C:/dane/inny.ods&apos;#$Arkusz1.A1:.B2])"), N("12", formula: "of:=Stawka*2"), N("0.95", formula: "of:=BETADIST(0.8;2;3;0;1;TRUE())"))
        + Row(N("3", formula: "of:=IF([.A1]&lt;&gt;1;&quot;a&quot;&quot;b&quot;;3)"), N("2", formula: "of:=COM.MICROSOFT.XLOOKUP(5;[.A2:.C2];[.A1:.C1])"), N("1", formula: "of:=SUM([.#REF!];1)"), N("22", formula: "of:=ORG.LIBREOFFICE.REGEX(&quot;a&quot;;&quot;b&quot;)"), N("5", formula: "of:=ROUND(5.2)")), 6)
        + Table("Drugi arkusz", Row(N("1"), N("2"), N("3")), 1) + "<table:table table:name=\"&apos;file:///C:/dane/inny.ods&apos;#$Arkusz1\" table:print=\"false\" table:style-name=\"ta1\"><table:table-source xlink:type=\"simple\" xlink:href=\"../dane/inny.ods\" table:table-name=\"Arkusz1\" table:mode=\"copy-results-only\"/>"
        + $"<table:table-column table:number-columns-repeated=\"2\"/><table:table-row>{N("1")}{N("2")}</table:table-row><table:table-row>{N("3")}{S("a")}</table:table-row></table:table>",
        after: "<table:named-expressions><table:named-expression table:name=\"Stawka\" table:base-cell-address=\"$Dane.$A$1\" table:expression=\"6\"/><table:named-range table:name=\"Obok\" table:base-cell-address=\"$Dane.$C$3\" table:cell-range-address=\"$Dane.B3\"/><table:named-range table:name=\"Blok\" table:base-cell-address=\"$Dane.$A$1\" table:cell-range-address=\"$'Drugi arkusz'.$A$1:.$C$1\"/></table:named-expressions>");

    public static OdfPackageWriter Looks() => Build(Table("Wygląd",
        Row(S("pogrubione", "ce1"), S("ramka", "ce2"), S("obrót", "ce3"), S("wcięcie", "ce4"), S("z nazwą", "Mój_20_styl"))
        + "<table:table-row table:style-name=\"ro2\"><table:table-cell table:style-name=\"ce5\" office:value-type=\"string\" calcext:value-type=\"string\"><text:p>zwykły <text:span text:style-name=\"T1\">czerwony</text:span> i <text:span text:style-name=\"T2\">m<text:span text:style-name=\"T1\">ał</text:span>y</text:span></text:p></table:table-cell>"
        + "<table:table-cell office:value-type=\"string\" calcext:value-type=\"string\"><text:p><text:a xlink:href=\"https://www.example.com/a?b=1&amp;c=2\" xlink:type=\"simple\">strona</text:a></text:p></table:table-cell><table:table-cell office:value-type=\"string\" calcext:value-type=\"string\"><text:p><text:a xlink:href=\"#Inny arkusz.B3\" xlink:type=\"simple\">miejsce</text:a></text:p></table:table-cell>"
        + "<table:table-cell table:style-name=\"ce6\" office:value-type=\"string\" calcext:value-type=\"string\"><text:p>po skosie</text:p></table:table-cell></table:table-row>", 2) + Table("Inny arkusz", Row(S("x")), 1),
        "<style:style style:name=\"ce1\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:table-cell-properties fo:background-color=\"#ffff00\"/><style:text-properties fo:color=\"#0000ff\" fo:font-size=\"14pt\" fo:font-weight=\"bold\" fo:font-style=\"italic\" style:text-underline-style=\"solid\" style:text-underline-width=\"auto\" style:text-underline-color=\"font-color\" style:font-name=\"Liberation Serif\"/></style:style>"
        + "<style:style style:name=\"ce2\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:table-cell-properties fo:border-bottom=\"2.49pt solid #ff0000\" fo:border-left=\"0.06pt solid #000000\" fo:border-right=\"none\" fo:border-top=\"2.49pt double-thin #000000\" style:border-line-width-top=\"0.018cm 0.035cm 0.035cm\"/></style:style>"
        + "<style:style style:name=\"ce3\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:table-cell-properties style:rotation-angle=\"315\" style:vertical-align=\"middle\" fo:wrap-option=\"wrap\"/></style:style>"
        + "<style:style style:name=\"ce4\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:table-cell-properties style:text-align-source=\"fix\" style:repeat-content=\"false\"/><style:paragraph-properties fo:text-align=\"start\" fo:margin-left=\"0.706cm\"/></style:style>"
        + "<style:style style:name=\"ce5\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:table-cell-properties style:shrink-to-fit=\"true\"/><style:text-properties fo:font-size=\"12pt\"/></style:style>"
        + "<style:style style:name=\"ce6\" style:family=\"table-cell\" style:parent-style-name=\"Good\"><style:table-cell-properties style:diagonal-bl-tr=\"0.74pt solid #000000\"/></style:style>"
        + "<style:style style:name=\"T1\" style:family=\"text\"><style:text-properties fo:color=\"#ff0000\" fo:font-weight=\"bold\"/></style:style><style:style style:name=\"T2\" style:family=\"text\"><style:text-properties fo:font-size=\"8pt\" style:text-position=\"super 58%\"/></style:style>");

    public static OdfPackageWriter Conditions()
    {
        static string C(string value, string style = "Good", string at = "Warunki.A1") => $"<calcext:condition calcext:apply-style-name=\"{style}\" calcext:value=\"{value}\" calcext:base-cell-address=\"{at}\"/>";
        static string F(string range, string inside) => $"<calcext:conditional-format calcext:target-range-address=\"{range}\">{inside}</calcext:conditional-format>";
        static string E(string type, string value, string color = "") => color.Length > 0 ? $"<calcext:color-scale-entry calcext:value=\"{value}\" calcext:type=\"{type}\" calcext:color=\"{color}\"/>" : $"<calcext:formatting-entry calcext:value=\"{value}\" calcext:type=\"{type}\"/>";
        return Build(Table("Warunki", string.Concat(Enumerable.Range(1, 10).Select(i => Row([.. Enumerable.Range(0, 8).Select(c => N((i * 3 + c).ToString()))]))), 10, after: "<calcext:conditional-formats>"
            + F("Warunki.A1:Warunki.A10", C("&gt;5") + C("between(1;3)", "Bad"))
            + F("Warunki.B1:Warunki.B10", C("formula-is([.$A1]&gt;MAX([.B$1:.B$3];2))", "Mój_20_styl") + C("duplicate", "Bad", "Warunki.B1"))
            + F("Warunki.C1:Warunki.C10", C("top-elements(3)") + C("bottom-percent(20)", "Bad") + C("above-average"))
            + F("Warunki.D1:Warunki.D10", C("contains-text(&quot;1&quot;)", at: "Warunki.D1") + C("begins-with(&quot;2&quot;)", "Bad", "Warunki.D1") + C("is-error", at: "Warunki.D1"))
            + F("Warunki.E1:Warunki.E10", $"<calcext:color-scale>{E("minimum", "0", "#ff0000")}{E("percentile", "50", "#ffff00")}{E("maximum", "0", "#00a933")}</calcext:color-scale>")
            + F("Warunki.F1:Warunki.F10", $"<calcext:data-bar calcext:max-length=\"90\" calcext:positive-color=\"#2a6099\" calcext:negative-color=\"#ff0000\" calcext:axis-color=\"#000000\">{E("auto-minimum", "0")}{E("number", "40")}</calcext:data-bar>")
            + F("Warunki.G1:Warunki.G10", $"<calcext:icon-set calcext:icon-set-type=\"3Arrows\">{E("percent", "0")}{E("percent", "33")}{E("number", "20")}</calcext:icon-set>")
            + F("Warunki.H1:Warunki.H5 Warunki.H7:Warunki.H10", "<calcext:date-is calcext:style=\"Good\" calcext:date=\"last-month\"/><calcext:date-is calcext:style=\"Bad\" calcext:date=\"next-year\"/>")
            + F("Warunki.A12:Warunki.A20", $"<calcext:icon-set calcext:icon-set-type=\"3Stars\" calcext:show-value=\"false\">{E("percent", "0")}{E("percent", "33")}{E("percent", "67")}</calcext:icon-set>") + "</calcext:conditional-formats>"));
    }

    public static OdfPackageWriter OldConditions() => Build(Table("Stare", Row(N("1", "ce1"), N("20", "ce1"), N("3", "ce2")) + Row(N("50", "ce1"), Empty, N("4", "ce2")) + Row(N("7", "ce1"), Empty, N("8", "ce2")), 3),
        "<style:style style:name=\"ce1\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:map style:condition=\"cell-content()&gt;10\" style:apply-style-name=\"Good\" style:base-cell-address=\"Stare.A1\"/><style:map style:condition=\"cell-content-is-between(5,9)\" style:apply-style-name=\"Bad\" style:base-cell-address=\"Stare.A1\"/></style:style>"
        + "<style:style style:name=\"ce2\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:map style:condition=\"oooc:is-true-formula([.C1]=MAX([.$C$1:.$C$3]))\" style:apply-style-name=\"Good\" style:base-cell-address=\"Stare.C1\"/></style:style>");

    public static OdfPackageWriter Checks()
    {
        static string V(int n, string condition, string more = "", string inside = "") => $"<table:content-validation table:name=\"val{n}\" table:condition=\"{condition}\" table:allow-empty-cell=\"true\" table:base-cell-address=\"Kontrola.B{n}\"{more}>{inside}</table:content-validation>";
        return Build(Table("Kontrola", string.Concat(Enumerable.Range(1, 7).Select(i => Row(S("pole " + i), $"<table:table-cell table:content-validation-name=\"val{i}\"/>", S("d" + i)))), 7),
            before: "<table:content-validations>" + V(1, "of:cell-content-is-in-list(&quot;tak&quot;;&quot;nie&quot;;&quot;może&quot;)", " table:display-list=\"unsorted\"", "<table:help-message table:title=\"Podpowiedź\" table:display=\"true\"><text:p>Wybierz z listy</text:p></table:help-message><table:error-message table:message-type=\"stop\" table:title=\"Błąd\" table:display=\"true\"><text:p>Nie ma takiej</text:p><text:p>odpowiedzi</text:p></table:error-message>")
                + V(2, "of:cell-content-is-in-list([$Kontrola.$C$1:.$C$7])") + V(3, "of:cell-content-is-whole-number() and cell-content-is-between(1;[.C3]*2)", " table:display-list=\"none\"", "<table:error-message table:message-type=\"warning\" table:display=\"true\"/>")
                + V(4, "of:cell-content-is-decimal-number() and cell-content()&gt;=0.5") + V(5, "of:cell-content-text-length-is-not-between(2;4)") + V(6, "of:cell-content-is-date() and cell-content()&lt;DATE(2030;1;1)") + V(7, "of:is-true-formula(ISNUMBER([.B7]))") + "</table:content-validations>");
    }

    public static OdfPackageWriter Notes() => Build(Table("Notatki",
        Row("<table:table-cell office:value-type=\"float\" office:value=\"5\" calcext:value-type=\"float\"><office:annotation draw:style-name=\"gr1\" draw:text-style-name=\"P1\" svg:width=\"2.899cm\" svg:height=\"1.799cm\" svg:x=\"2.857cm\" svg:y=\"0cm\" draw:caption-point-x=\"-0.61cm\" draw:caption-point-y=\"0.452cm\"><dc:creator>Jan Przykład</dc:creator><dc:date>2026-01-02T00:00:00</dc:date><text:p text:style-name=\"P1\"><text:span text:style-name=\"T1\">Pierwsza</text:span> linia</text:p><text:p text:style-name=\"P1\">druga</text:p></office:annotation><text:p>5</text:p></table:table-cell>")
        + Row(Empty, "<table:table-cell><office:annotation office:display=\"true\" svg:width=\"4cm\" svg:height=\"2cm\" svg:x=\"5cm\" svg:y=\"1cm\"><dc:date>2026-01-02T00:00:00</dc:date><text:p>zawsze widać</text:p></office:annotation></table:table-cell>"), 2),
        "<style:style style:name=\"T1\" style:family=\"text\"><style:text-properties fo:font-weight=\"bold\"/></style:style>");

    public static OdfPackageWriter Ranges() => Build(
        Table("Lista", Row(S("Miasto"), S("Sztuk"), S("Cena")) + string.Concat(new[] { ("Gdańsk", 5, false), ("Kraków", 12, false), ("Łódź", 3, true), ("Gdańsk", 20, false) }.Select(r => $"<table:table-row table:style-name=\"ro1\"{(r.Item3 ? " table:visibility=\"filter\"" : "")}>{S(r.Item1)}{N(r.Item2.ToString())}{N("2.5")}</table:table-row>")), 5)
        + Table("Inna", Row(S("A"), S("B")) + Row(N("1"), N("2")) + Row(N("3"), N("4")), 3),
        after: "<table:database-ranges><table:database-range table:name=\"__Anonymous_Sheet_DB__0\" table:target-range-address=\"Lista.A1:Lista.C5\" table:display-filter-buttons=\"true\"><table:filter><table:filter-and><table:filter-or><table:filter-condition table:field-number=\"0\" table:value=\"Gdańsk\" table:operator=\"=\"/><table:filter-condition table:field-number=\"0\" table:value=\"Kraków\" table:operator=\"=\"/></table:filter-or>"
            + "<table:filter-condition table:field-number=\"1\" table:data-type=\"number\" table:value=\"4\" table:operator=\"&gt;=\"/></table:filter-and></table:filter></table:database-range>"
            + "<table:database-range table:name=\"Tabelka\" table:target-range-address=\"Inna.A1:Inna.B3\" table:display-filter-buttons=\"true\"><table:sort><table:sort-by table:field-number=\"1\" table:data-type=\"automatic\" table:order=\"descending\"/></table:sort></table:database-range><table:database-range table:name=\"BezPrzyciskow\" table:target-range-address=\"Inna.A1:Inna.A3\"/></table:database-ranges>");

    public static OdfPackageWriter Chart()
    {
        string folder = "";
        return Build(Table("Wykres", Row(S("Kwartał"), S("Sprzedaż")) + string.Concat(new[] { ("I", 10), ("II", 25), ("III", 15) }.Select((r, i) => Row(i > 0 ? S(r.Item1) : S(r.Item1), N(r.Item2.ToString())))), 4,
            before: "<table:shapes><draw:frame draw:z-index=\"0\" draw:name=\"Wykres 1\" draw:style-name=\"gr1\" svg:width=\"8cm\" svg:height=\"6cm\" svg:x=\"6cm\" svg:y=\"1cm\"><draw:object draw:notify-on-update-of-ranges=\"Wykres.A1:Wykres.B4\" xlink:href=\"./Object 1\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"/></draw:frame></table:shapes>"),
            parts: w =>
            {
                folder = w.NewObject(OdfPackageWriter.ChartType);
                w.AddXml("content", "<office:automatic-styles><style:style style:name=\"ch1\" style:family=\"chart\"><style:chart-properties chart:include-hidden-cells=\"false\" chart:auto-position=\"true\"/></style:style><style:style style:name=\"ch2\" style:family=\"chart\"><style:graphic-properties draw:fill-color=\"#004586\"/></style:style></office:automatic-styles>"
                    + "<office:body><office:chart><chart:chart svg:width=\"8cm\" svg:height=\"6cm\" xlink:href=\"..\" xlink:type=\"simple\" chart:class=\"chart:bar\" chart:style-name=\"ch1\"><chart:title svg:x=\"3cm\" svg:y=\"0.2cm\"><text:p>Sprzedaż</text:p></chart:title><chart:legend chart:legend-position=\"end\"/>"
                    + "<chart:plot-area table:cell-range-address=\"Wykres.A1:Wykres.B4\" chart:data-source-has-labels=\"both\"><chart:axis chart:dimension=\"x\" chart:name=\"primary-x\"><chart:categories table:cell-range-address=\"Wykres.A2:Wykres.A4\"/></chart:axis><chart:axis chart:dimension=\"y\" chart:name=\"primary-y\"><chart:grid chart:class=\"major\"/></chart:axis>"
                    + "<chart:series chart:style-name=\"ch2\" chart:values-cell-range-address=\"Wykres.B2:Wykres.B4\" chart:label-cell-address=\"Wykres.B1:Wykres.B1\" chart:class=\"chart:bar\"><chart:data-point chart:repeated=\"3\"/></chart:series></chart:plot-area></chart:chart></office:chart></office:body>", folder);
            });
    }

    /// <summary>A dot, 2 × 2.</summary>
    private static readonly byte[] Png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg==");

    public static OdfPackageWriter Shapes() => Build(Table("Kształty",
        Row(S("x"), "<table:table-cell><draw:custom-shape table:end-cell-address=\"Kształty.D8\" table:end-x=\"0.5cm\" table:end-y=\"0.1cm\" draw:z-index=\"1\" draw:name=\"Prostokąt\" draw:style-name=\"gr1\" draw:text-style-name=\"P1\" svg:width=\"4cm\" svg:height=\"3cm\" svg:x=\"0.5cm\" svg:y=\"0.2cm\"><text:p text:style-name=\"P1\">Tekst w środku</text:p><draw:enhanced-geometry svg:viewBox=\"0 0 21600 21600\" draw:type=\"rectangle\" draw:enhanced-path=\"M 0 0 L 21600 0 21600 21600 0 21600 0 0 Z N\"/></draw:custom-shape></table:table-cell>"), 1,
        before: "<table:shapes><draw:frame draw:z-index=\"0\" draw:name=\"Obraz 1\" draw:style-name=\"gr2\" svg:width=\"3cm\" svg:height=\"2cm\" svg:x=\"1cm\" svg:y=\"5cm\"><draw:image xlink:href=\"Pictures/kropka.png\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\" draw:mime-type=\"image/png\"/></draw:frame></table:shapes>"),
        "<style:style style:name=\"gr1\" style:family=\"graphic\"><style:graphic-properties draw:stroke=\"solid\" svg:stroke-color=\"#3465a4\" draw:fill=\"solid\" draw:fill-color=\"#729fcf\" draw:textarea-horizontal-align=\"justify\" draw:textarea-vertical-align=\"middle\" fo:min-height=\"0cm\" fo:min-width=\"0cm\"/></style:style>"
        + "<style:style style:name=\"gr2\" style:family=\"graphic\"><style:graphic-properties draw:stroke=\"none\" draw:fill=\"none\"/></style:style><style:style style:name=\"P1\" style:family=\"paragraph\"><style:paragraph-properties fo:text-align=\"center\"/></style:style>",
        parts: static w => w.Add("Pictures/kropka.png", Png, "image/png"));

    public static OdfPackageWriter Views()
    {
        static string T(string name, params (string Name, string Type, string Value)[] items) => $"<config:config-item-map-entry config:name=\"{name}\">{string.Concat(items.Select(static i => Item(i.Name, i.Type, i.Value)))}</config:config-item-map-entry>";
        return Build(Table("Zamrożony", Row(S("a"), S("b")), 1) + Table("Dzielony", Row(S("a")), 1) + Table("Zwykły", Row(S("a")), 1) + Table("Ukryty", Row(S("a")), 1).Replace("table:style-name=\"ta1\"", "table:style-name=\"ta2\""),
            "<style:style style:name=\"ta2\" style:family=\"table\" style:master-page-name=\"Default\"><style:table-properties table:display=\"false\" style:writing-mode=\"rl-tb\" tableooo:tab-color=\"#ff8000\"/></style:style>",
            settings: Item("ViewId", "string", "view1") + "<config:config-item-map-named config:name=\"Tables\">"
                + T("Zamrożony", ("CursorPositionX", "int", "3"), ("CursorPositionY", "int", "7"), ("HorizontalSplitMode", "short", "2"), ("VerticalSplitMode", "short", "2"), ("HorizontalSplitPosition", "int", "1"), ("VerticalSplitPosition", "int", "2"), ("ActiveSplitRange", "short", "3"), ("PositionLeft", "int", "0"),
                    ("PositionRight", "int", "1"), ("PositionTop", "int", "0"), ("PositionBottom", "int", "5"), ("ZoomType", "short", "0"), ("ZoomValue", "int", "120"), ("ShowGrid", "boolean", "true"))
                + T("Dzielony", ("HorizontalSplitMode", "short", "0"), ("VerticalSplitMode", "short", "1"), ("VerticalSplitPosition", "int", "200"), ("PositionBottom", "int", "9"), ("ZoomType", "short", "0"), ("ZoomValue", "int", "100"), ("ShowGrid", "boolean", "false"))
                + T("Zwykły", ("PositionBottom", "int", "20"), ("PositionLeft", "int", "2"), ("ZoomValue", "int", "100")) + "</config:config-item-map-named>" + Item("ActiveTable", "string", "Dzielony") + Item("ShowZeroValues", "boolean", "false") + Item("HasColumnRowHeaders", "boolean", "true"));
    }

    public static OdfPackageWriter Print() => Build(Table("Druk", $"<table:table-header-rows>{Row(S("Nagłówek"))}</table:table-header-rows>" + Row(S("a")) + "<table:table-row table:style-name=\"ro3\"><table:table-cell/></table:table-row>" + Row(S("koniec")), 4,
        columns: "<table:table-header-columns><table:table-column table:style-name=\"co1\" table:default-cell-style-name=\"Default\"/></table:table-header-columns><table:table-column table:style-name=\"co1\" table:number-columns-repeated=\"2\" table:default-cell-style-name=\"Default\"/><table:table-column table:style-name=\"co3\" table:default-cell-style-name=\"Default\"/><table:table-column table:style-name=\"co1\" table:number-columns-repeated=\"16380\" table:default-cell-style-name=\"Default\"/>",
        attributes: " table:print-ranges=\"Druk.A1:Druk.D4 Druk.F1:Druk.G2\""),
        "<style:style style:name=\"co3\" style:family=\"table-column\"><style:table-column-properties fo:break-before=\"page\" style:column-width=\"3cm\"/></style:style><style:style style:name=\"ro3\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"0.452cm\" fo:break-before=\"page\" style:use-optimal-row-height=\"true\"/></style:style>",
        layout: "<office:automatic-styles><style:page-layout style:name=\"Mpm1\"><style:page-layout-properties fo:page-width=\"29.7cm\" fo:page-height=\"21.001cm\" style:num-format=\"1\" style:print-orientation=\"landscape\" fo:margin-top=\"1cm\" fo:margin-bottom=\"1cm\" fo:margin-left=\"2cm\" fo:margin-right=\"1.5cm\" style:first-page-number=\"3\" style:scale-to-X=\"1\" style:scale-to-Y=\"0\" style:table-centering=\"both\" style:print=\"headers grid objects charts drawings zero-values\"/>"
            + "<style:header-style><style:header-footer-properties fo:min-height=\"0.75cm\" fo:margin-left=\"0cm\" fo:margin-right=\"0cm\" fo:margin-bottom=\"0.25cm\"/></style:header-style><style:footer-style/></style:page-layout><style:style style:name=\"MT1\" style:family=\"text\"><style:text-properties fo:font-weight=\"bold\" fo:font-size=\"12pt\"/></style:style></office:automatic-styles>"
            + "<office:master-styles><style:master-page style:name=\"Default\" style:page-layout-name=\"Mpm1\"><style:header><style:region-left><text:p>A &amp; B</text:p></style:region-left><style:region-center><text:p><text:span text:style-name=\"MT1\">Raport</text:span></text:p><text:p>wiersz 2</text:p></style:region-center><style:region-right><text:p><text:date style:data-style-name=\"N2\" text:date-value=\"2026-01-01\">00.00.0000</text:date>, <text:time>00:00:00</text:time></text:p></style:region-right></style:header>"
            + "<style:footer style:display=\"false\"><text:p>nic</text:p></style:footer></style:master-page></office:master-styles>");

    public static OdfPackageWriter Pivot()
    {
        static string Level(string sort = "<table:data-pilot-sort-info table:sort-mode=\"name\" table:order=\"ascending\"/>", string members = "", string subtotal = "") =>
            $"<table:data-pilot-level table:show-empty=\"false\" calcext:repeat-item-labels=\"false\">{(subtotal.Length > 0 ? $"<table:data-pilot-subtotals><table:data-pilot-subtotal table:function=\"{subtotal}\"/></table:data-pilot-subtotals>" : "")}{(members.Length > 0 ? $"<table:data-pilot-members>{members}</table:data-pilot-members>" : "")}{sort}<table:data-pilot-layout-info table:add-empty-lines=\"false\" table:layout-mode=\"tabular-layout\"/></table:data-pilot-level>";
        return Build(Table("Dane", Row(S("Region"), S("Towar"), S("Kwota")) + string.Concat(new[] { ("Północ", "Śruba", 10), ("Południe", "Kołek", 20), ("Północ", "Kołek", 30), ("Wschód", "Śruba", 5) }.Select(static r => Row(S(r.Item1), S(r.Item2), N(r.Item3.ToString())))), 5)
            + Table("Raport", Row(S("Filtr")) + Row(Empty) + Row(S("Suma - Kwota"), S("Towar")) + Row(S("Region"), S("Kołek"), S("Śruba"), S("Suma Wynik")) + Row(S("Południe"), N("20"), Empty, N("20")) + Row(S("Północ"), N("30"), N("10"), N("40")) + Row(S("Suma Wynik"), N("50"), N("10"), N("60")), 7),
            after: "<table:data-pilot-tables><table:data-pilot-table table:name=\"DataPilot1\" table:application-data=\"\" table:target-range-address=\"Raport.A1:Raport.D7\" table:buttons=\"Raport.B3 Raport.A4 Raport.A1\" table:show-filter-button=\"true\" table:drill-down-on-double-click=\"false\"><table:source-cell-range table:cell-range-address=\"Dane.A1:Dane.C5\"/>"
                + $"<table:data-pilot-field table:source-field-name=\"Towar\" table:orientation=\"column\" table:used-hierarchy=\"0\" table:function=\"auto\">{Level()}</table:data-pilot-field>"
                + $"<table:data-pilot-field table:source-field-name=\"Region\" table:orientation=\"row\" table:used-hierarchy=\"0\" table:function=\"auto\">{Level(members: "<table:data-pilot-member table:name=\"Południe\" table:display=\"true\" table:show-details=\"true\"/><table:data-pilot-member table:name=\"Wschód\" table:display=\"false\" table:show-details=\"true\"/>", subtotal: "auto")}</table:data-pilot-field>"
                + "<table:data-pilot-field table:source-field-name=\"Kwota\" table:orientation=\"data\" table:used-hierarchy=\"0\" table:function=\"sum\"><table:data-pilot-level table:show-empty=\"false\"/></table:data-pilot-field><table:data-pilot-field table:source-field-name=\"\" table:is-data-layout-field=\"true\" table:orientation=\"hidden\" table:used-hierarchy=\"0\" table:function=\"auto\"/></table:data-pilot-table></table:data-pilot-tables>");
    }

    public static OdfPackageWriter Sparklines() => Build(Table("Iskry", Row(N("1"), N("5"), N("3")) + Row(N("4"), N("-2"), N("6")), 2, after: "<calcext:sparkline-groups><calcext:sparkline-group calcext:id=\"{11111111-2222-3333-4444-555555555555}\" calcext:type=\"line\" calcext:line-width=\"1pt\" calcext:display-empty-cells-as=\"gap\" calcext:markers=\"true\" calcext:high=\"true\" "
        + "calcext:min-axis-type=\"individual\" calcext:max-axis-type=\"group\" calcext:color-series=\"#376092\" calcext:color-negative=\"#00b050\" calcext:color-axis=\"#000000\" calcext:color-markers=\"#000000\" calcext:color-first=\"#7030a0\" calcext:color-last=\"#ff0000\" calcext:color-high=\"#92d050\" calcext:color-low=\"#00b0f0\"><calcext:sparklines>"
        + "<calcext:sparkline calcext:cell-address=\"Iskry.E1\" calcext:data-range=\"Iskry.A1:Iskry.C1\"/><calcext:sparkline calcext:cell-address=\"Iskry.E2\" calcext:data-range=\"Iskry.A2:Iskry.C2\"/></calcext:sparklines></calcext:sparkline-group></calcext:sparkline-groups>"));

    public static OdfPackageWriter Protected() => Build(Table("Chroniony", Row(S("stałe"), S("do zmiany", "ce1")), 1, before: "<loext:table-protection loext:select-protected-cells=\"true\" loext:select-unprotected-cells=\"true\" loext:insert-rows=\"true\"/>",
        attributes: " table:protected=\"true\" table:protection-key=\"W6ph5Mm5Pz8GgiULbPgzG37mj9g=\" table:protection-key-digest-algorithm=\"http://www.w3.org/2000/09/xmldsig#sha1\""),
        "<style:style style:name=\"ce1\" style:family=\"table-cell\" style:parent-style-name=\"Default\"><style:table-cell-properties style:cell-protect=\"none\"/></style:style>",
        before: "<table:calculation-settings><table:null-date table:date-value=\"1904-01-01\"/><table:iteration table:status=\"enable\" table:steps=\"50\" table:maximum-difference=\"0.01\"/></table:calculation-settings>");
}
