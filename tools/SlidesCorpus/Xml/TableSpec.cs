using System.Text;

namespace SlidesCorpus.Xml;

/// <summary>How one cell differs from the table style.</summary>
public sealed record CellLook
{
    public string Fill { get; init; } = "";

    /// <summary>Ready lines by side, "L", "R", "T", "B", "TlToBr", "BlToTr", as made by <see cref="Dml.Ln"/>.</summary>
    public Dictionary<string, string> Lines { get; init; } = [];

    /// <summary>Attributes of a:tcPr: anchor, margins, vert.</summary>
    public string Attrs { get; init; } = "";

    public double Size { get; init; }

    public string? Color { get; init; }

    public bool Bold { get; init; }
}

/// <summary>
/// A table written as lines of text: cells are divided by "|", a leading "&gt;" aligns right, "^" centers, "&lt;&lt;" joins a cell with the
/// one on its left, "^^" with the one above, "\n" starts another paragraph.
/// </summary>
public sealed record TableSpec(double[] Columns, double RowHeight, string Text)
{
    public const string Medium2 = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";
    public const string Medium2Accent2 = "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}";
    public const string Medium2Accent3 = "{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}";
    public const string Medium2Accent6 = "{93296810-A885-4BE3-A3E7-6D5BEEA58F35}";
    public const string Medium2Dark = "{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}";
    public const string PlainGrid = "{5940675A-B579-460E-94D1-54222C63F5DA}";
    public const string None = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}";
    public const string Light1Accent1 = "{3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5}";
    public const string Light2Accent1 = "{69012ECD-51FC-41F1-AA8D-1B2483CD663E}";
    public const string Light3Accent1 = "{BC89EF96-8CEA-46FF-86C4-4CE0E7609802}";
    public const string Medium1Accent1 = "{B301B821-A1FF-4177-AEE7-76D212191A09}";
    public const string Medium3Accent1 = "{6E25E649-3F16-4E02-A733-19D2CDBF48F0}";
    public const string Medium4Accent1 = "{69CF1AB2-1976-4502-BF36-3FF5EA218861}";
    public const string Dark1 = "{E8034E78-7F5D-4C2E-B375-FC64B27BC917}";
    public const string Dark2 = "{5202B0CA-FC54-4496-8BCA-5EF66A818D29}";
    public const string Themed1Accent1 = "{3C2FFA5D-87B4-456A-9821-1D502468CF0F}";

    public string? Style { get; init; } = Medium2;

    /// <summary>Which parts of the style show: firstRow, bandRow, firstCol, lastCol, lastRow, bandCol.</summary>
    public string Flags { get; init; } = "firstRow bandRow";

    public double Size { get; init; }

    /// <summary>Row heights that differ from <see cref="RowHeight"/>.</summary>
    public Dictionary<int, double> Heights { get; init; } = [];

    /// <summary>Looks by row and column.</summary>
    public Func<int, int, CellLook?>? Cell { get; init; }

    /// <summary>Ready children of a:tblPr before the style id (a fill, effects).</summary>
    public string Props { get; init; } = "";

    private string[][] Rows => Text.ReplaceLineEndings("\n").Trim('\n').Split('\n').Select(r => System.Text.RegularExpressions.Regex.Split(r, @"\|(?![^{}]*\})").Select(c => c.Trim()).ToArray()).ToArray();

    public double Width => Columns.Sum();

    public double Height => Enumerable.Range(0, Rows.Length).Sum(r => Heights.GetValueOrDefault(r, RowHeight));

    public string ToXml(Deck deck)
    {
        var rows = Rows;
        if (Style is not null) deck.TableStyles.Add(Style);
        string Ext(string tag) => deck.Legacy ? "" : $"<a:extLst><a:ext uri=\"{(tag == "rowId" ? "{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}" : "{9D8B030D-6E8A-4147-A177-3AD203B41FA5}")}\"><a16:{tag} xmlns:a16=\"http://schemas.microsoft.com/office/drawing/2014/main\" val=\"{deck.NewNumber()}\"/></a:ext></a:extLst>";
        var sb = new StringBuilder("<a:tbl><a:tblPr").Append(string.Concat(Flags.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(f => $" {f}=\"1\"")));
        var inner = Props + (Style is null ? "" : $"<a:tableStyleId>{Style}</a:tableStyleId>");
        sb.Append(inner.Length == 0 ? "/>" : $">{inner}</a:tblPr>").Append("<a:tblGrid>").Append(string.Concat(Columns.Select(c => Ext("colId") is { Length: > 0 } e ? $"<a:gridCol w=\"{Xt.Emu(c)}\">{e}</a:gridCol>" : $"<a:gridCol w=\"{Xt.Emu(c)}\"/>"))).Append("</a:tblGrid>");
        for (var r = 0; r < rows.Length; r++)
        {
            if (rows[r].Length != Columns.Length) throw new InvalidOperationException($"Row {r} has {rows[r].Length} cells, the table {Columns.Length} columns: {string.Join('|', rows[r])}");
            sb.Append($"<a:tr h=\"{Xt.Emu(Heights.GetValueOrDefault(r, RowHeight))}\">");
            for (var c = 0; c < Columns.Length; c++) sb.Append(CellXml(rows, r, c));
            sb.Append(Ext("rowId")).Append("</a:tr>");
        }
        return sb.Append("</a:tbl>").ToString();
    }

    private string CellXml(string[][] rows, int r, int c)
    {
        var text = rows[r][c];
        // The cell whose text a joined area shows.
        int top = r, left = c;
        while (rows[top][left] == "<<") left--;
        while (rows[top][left] == "^^") top--;
        while (rows[top][left] == "<<") left--;
        var attrs = "";
        if (top == r && left == c)
        {
            int wide = 1, high = 1;
            while (c + wide < Columns.Length && rows[r][c + wide] == "<<") wide++;
            while (r + high < rows.Length && rows[r + high][c] == "^^") high++;
            if (high > 1) attrs += $" rowSpan=\"{high}\"";
            if (wide > 1) attrs += $" gridSpan=\"{wide}\"";
        }
        else
        {
            if (top == r && left < c) { var high = 1; while (r + high < rows.Length && rows[r + high][left] == "^^") high++; if (high > 1) attrs += $" rowSpan=\"{high}\""; }
            if (top < r && left == c) { var wide = 1; while (c + wide < Columns.Length && rows[top][c + wide] == "<<") wide++; if (wide > 1) attrs += $" gridSpan=\"{wide}\""; }
            if (left < c) attrs += " hMerge=\"1\"";
            if (top < r) attrs += " vMerge=\"1\"";
            text = "";
        }
        var look = Cell?.Invoke(r, c) ?? new CellLook();
        var align = text.StartsWith('>') ? "algn=\"r\"" : text.StartsWith('^') ? "algn=\"ctr\"" : "";
        if (align.Length > 0) text = text[1..];
        var size = look.Size > 0 ? look.Size : Size;
        var body = text.StartsWith("<a:p", StringComparison.Ordinal) ? text : string.Concat(text.Split("\\n").Select(t => Txt.P(t, 0, align, "", size, look.Color, look.Bold)));
        var lines = string.Concat(new[] { "L", "R", "T", "B", "TlToBr", "BlToTr" }.Select(side => look.Lines.TryGetValue(side, out var line) ? line.Replace("<a:ln ", $"<a:ln{side} ").Replace("</a:ln>", $"</a:ln{side}>") : ""));
        var props = lines + look.Fill;
        return $"<a:tc{attrs}><a:txBody><a:bodyPr/><a:lstStyle/>{body}</a:txBody><a:tcPr{(look.Attrs.Length > 0 ? " " + look.Attrs : "")}{(props.Length == 0 ? "/>" : $">{props}</a:tcPr>")}</a:tc>";
    }
}

/// <summary>Definitions of the built-in table styles, as PowerPoint copies them into a presentation that uses them.</summary>
public static class TableStyleXml
{
    public static string Definition(string id) => Known.GetValueOrDefault(id) ?? Written.Value.FirstOrDefault(l => l.Contains(id, StringComparison.Ordinal)) ?? "";

    /// <summary>The styles too long to spell out here, one per line.</summary>
    private static readonly Lazy<string[]> Written = new(() =>
    {
        using var reader = new StreamReader(typeof(TableStyleXml).Assembly.GetManifestResourceStream("TableStyles.xml")!);
        return reader.ReadToEnd().Split('\n').Where(l => l.StartsWith("<a:tblStyle ", StringComparison.Ordinal)).ToArray();
    });

    private static string Line(string side, double width, string color) => $"<a:{side}><a:ln w=\"{Xt.Emu(width)}\" cmpd=\"sng\">{Dml.Solid(color)}</a:ln></a:{side}>";

    private static string NoLine(string side) => $"<a:{side}><a:ln><a:noFill/></a:ln></a:{side}>";

    private static string Medium2(string id, string name, string accent)
    {
        string All(string c) => string.Concat(new[] { "left", "right", "top", "bottom", "insideH", "insideV" }.Select(s => Line(s, 1, c)));
        string Band(string tag) => $"<a:{tag}><a:tcStyle><a:tcBdr/><a:fill>{Dml.Solid(accent + " tint=40000")}</a:fill></a:tcStyle></a:{tag}>";
        string Strong(string tag, string border) => $"<a:{tag}><a:tcTxStyle b=\"on\"><a:fontRef idx=\"minor\"><a:prstClr val=\"black\"/></a:fontRef><a:schemeClr val=\"lt1\"/></a:tcTxStyle><a:tcStyle><a:tcBdr>{border}</a:tcBdr><a:fill>{Dml.Solid(accent)}</a:fill></a:tcStyle></a:{tag}>";
        return $"<a:tblStyle styleId=\"{id}\" styleName=\"{name}\"><a:wholeTbl><a:tcTxStyle><a:fontRef idx=\"minor\"><a:prstClr val=\"black\"/></a:fontRef><a:schemeClr val=\"dk1\"/></a:tcTxStyle><a:tcStyle><a:tcBdr>{All("lt1")}</a:tcBdr><a:fill>{Dml.Solid(accent + " tint=20000")}</a:fill></a:tcStyle></a:wholeTbl>{Band("band1H")}<a:band2H><a:tcStyle><a:tcBdr/></a:tcStyle></a:band2H>{Band("band1V")}<a:band2V><a:tcStyle><a:tcBdr/></a:tcStyle></a:band2V>"
            + Strong("lastCol", "") + Strong("firstCol", "") + Strong("lastRow", Line("top", 3, "lt1")) + Strong("firstRow", Line("bottom", 3, "lt1")) + "</a:tblStyle>";
    }

    private static string Plain(string id, string name, bool grid) => $"<a:tblStyle styleId=\"{id}\" styleName=\"{name}\"><a:wholeTbl><a:tcTxStyle><a:fontRef idx=\"minor\"><a:scrgbClr r=\"0\" g=\"0\" b=\"0\"/></a:fontRef><a:schemeClr val=\"tx1\"/></a:tcTxStyle><a:tcStyle><a:tcBdr>{string.Concat(new[] { "left", "right", "top", "bottom", "insideH", "insideV" }.Select(s => grid ? Line(s, 1, "tx1") : NoLine(s)))}</a:tcBdr><a:fill><a:noFill/></a:fill></a:tcStyle></a:wholeTbl></a:tblStyle>";

    private static readonly Dictionary<string, string> Known = new()
    {
        [TableSpec.Medium2] = Medium2(TableSpec.Medium2, "Medium Style 2 - Accent 1", "accent1"),
        [TableSpec.Medium2Accent2] = Medium2(TableSpec.Medium2Accent2, "Medium Style 2 - Accent 2", "accent2"),
        [TableSpec.Medium2Accent3] = Medium2(TableSpec.Medium2Accent3, "Medium Style 2 - Accent 3", "accent3"),
        [TableSpec.Medium2Accent6] = Medium2(TableSpec.Medium2Accent6, "Medium Style 2 - Accent 6", "accent6"),
        [TableSpec.Medium2Dark] = Medium2(TableSpec.Medium2Dark, "Medium Style 2", "dk1"),
        [TableSpec.PlainGrid] = Plain(TableSpec.PlainGrid, "No Style, Table Grid", true),
        [TableSpec.None] = Plain(TableSpec.None, "No Style, No Grid", false),
    };
}
