using System.Globalization;
using System.Text;
using BetterNotepad.Office;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Sheet;
using BetterNotepad.Sheet.Formats;

namespace BetterNotepad.OpenDocument.Sheets;

/// <summary>Writes a workbook (.xlsx package) as an OpenDocument spreadsheet.</summary>
internal sealed partial class OdsWriter
{
    private readonly OfficePackage _package;
    private readonly OdfPackageWriter _to;
    private readonly Dictionary<string, string?> _links = new(StringComparer.Ordinal);

    private OdsWriter(OfficePackage package, OdfPackageWriter to, ForeignOptions options, OdfLosses losses)
    {
        (_package, _to, Losses) = (package, to, losses);
        Book = Workbook.Open(package, SheetCulture.From(CultureInfo.GetCultureInfo(options.Polish ? "pl-PL" : "en-US"), options.Polish));
        Styles = new OdsStyleWriter(Book, losses);
        Formulas = new OdsFormulaWriter(Book, LinkOf);
        Ink = new OdfInk(to, Media);
    }

    public Workbook Book { get; }
    public OdsStyleWriter Styles { get; }
    public OdsFormulaWriter Formulas { get; }
    public OdfLosses Losses { get; }
    public OdfInk Ink { get; }
    public OdfPackageWriter To => _to;
    public OfficePackage Package => _package;

    /// <summary>Cell checks of all sheets: they stand together in front of the tables.</summary>
    public StringBuilder Validations { get; } = new();
    public int ValidationCount { get; set; }

    public static void Write(byte[] package, OdfPackageWriter to, ForeignOptions options, OdfLosses losses)
    {
        using var from = OfficePackage.Open(package);
        var w = new OdsWriter(from, to, options, losses);
        using (w.Book) w.Run();
    }

    private void Run()
    {
        foreach (var s in Book.Sheets) s.EnsureLoaded();
        var pages = new OdsPageWriter(this);
        var tables = new Utf8Xml(inPieces: true);
        foreach (var s in Book.Sheets) new OdsSheetWriter(this, s, pages).Write(tables);
        var after = Names() + DatabaseRanges() + OdsPivots.Write(Book, Losses);
        // everything has asked for its styles by now
        var content = new Utf8Xml();
        content.Raw($"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-content{OdfXml.AllNamespaces} office:version=\"{OdfPackageWriter.Version}\">").Raw(Styles.FontsXml).Raw("<office:automatic-styles>").Raw(Styles.AutomaticXml).Raw("</office:automatic-styles><office:body><office:spreadsheet");
        content.Raw(StructureKey()).Raw(">").Raw(Calculation());
        if (Validations.Length > 0) content.Raw("<table:content-validations>").Raw(Validations.ToString()).Raw("</table:content-validations>");
        var end = new Utf8Xml().Raw(after).Raw("</office:spreadsheet></office:body></office:document-content>");
        _to.Add("content.xml", [content.Written, .. tables.TakePieces(), end.Written], "text/xml");
        _to.AddXml("styles", $"{Styles.FontsXml}<office:styles><style:default-style style:family=\"table-cell\"><style:paragraph-properties style:tab-stop-distance=\"36pt\"/><style:text-properties style:font-name=\"{XmlText.Attr(Book.Styles.NormalFont.Name)}\" fo:font-size=\"{OdfUnits.Pt(Book.Styles.NormalFont.Size)}\"/></style:default-style>"
            + $"{Styles.CommonXml}{Ink.Named}</office:styles><office:automatic-styles>{pages.LayoutsXml}</office:automatic-styles><office:master-styles>{pages.MastersXml}</office:master-styles>");
        _to.AddXml("meta", OdfMeta.Write(_package));
        _to.AddXml("settings", OdsViewWriter.Write(Book, _package));
        OdfKept.Write(_package, _to);
        FindLosses();
    }

    private void FindLosses()
    {
        foreach (var name in _package.PartNames)
        {
            if (name.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase)) Losses.Add(LossKind.Macros);
            else if (name.StartsWith("xl/slicers/", StringComparison.OrdinalIgnoreCase) || name.StartsWith("xl/timelines/", StringComparison.OrdinalIgnoreCase)) Losses.Add(LossKind.Slicers);
            else if (name.StartsWith("xl/embeddings/", StringComparison.OrdinalIgnoreCase)) Losses.Add(LossKind.EmbeddedObjects);
            else if (name.StartsWith("xl/ctrlProps/", StringComparison.OrdinalIgnoreCase) || name.StartsWith("xl/activeX/", StringComparison.OrdinalIgnoreCase) && name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) Losses.Add(LossKind.FormControls);
            else if (name.Equals("xl/connections.xml", StringComparison.OrdinalIgnoreCase)) Losses.Add(LossKind.Connections);
        }
    }

    // ───────────── the workbook ─────────────

    private string StructureKey()
    {
        var protection = _package.ReadXml(_package.MainPart)?.Child("x:workbookProtection");
        if (protection is null || protection.Bool("lockStructure") != true) return "";
        return " table:structure-protected=\"true\"" + OdsPassword.Key(protection["workbookPassword"], protection["workbookAlgorithmName"], protection["workbookHashValue"], protection["workbookSaltValue"], protection["workbookSpinCount"], Losses);
    }

    private string Calculation()
    {
        var settings = _package.ReadXml(_package.MainPart)?.Child("x:calcPr");
        var sb = new StringBuilder("<table:calculation-settings table:case-sensitive=\"false\" table:automatic-find-labels=\"false\" table:use-regular-expressions=\"false\" table:use-wildcards=\"true\"").Append(settings?.Bool("fullPrecision") == false ? " table:precision-as-shown=\"true\">" : ">");
        if (Book.Date1904) sb.Append("<table:null-date table:date-value=\"1904-01-01\"/>");
        if (settings?.Bool("iterate") == true) sb.Append($"<table:iteration table:status=\"enable\" table:steps=\"{settings.Int("iterateCount") ?? 100}\" table:maximum-difference=\"{(settings.Double("iterateDelta") ?? 0.001).ToString("R", CultureInfo.InvariantCulture)}\"/>");
        return sb.Append("</table:calculation-settings>").ToString();
    }

    /// <summary>The address of another workbook formulas name by a number.</summary>
    private string? LinkOf(string number)
    {
        if (_links.TryGetValue(number, out var known)) return known;
        string? address = null;
        if (int.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out var n) && _package.ReadXml(_package.MainPart)?.Child("x:externalReferences")?.ChildrenNamed("x:externalReference").ElementAtOrDefault(n - 1)?["r:id"] is { } id
            && _package.RelById(_package.MainPart, id) is { External: false } part && _package.RelsOf(part.Target).FirstOrDefault(static r => r.External) is { } file) address = file.Target;
        return _links[number] = address;
    }

    /// <summary>The ending of a part's name, when it is one a picture can have: names in a file are up to whoever made it.</summary>
    public static string ExtensionOf(string part) => Path.GetExtension(part).ToLowerInvariant() is { Length: > 1 and < 8 } e && e.AsSpan(1).IndexOfAnyExcept("abcdefghijklmnopqrstuvwxyz0123456789") < 0 ? e : ".bin";

    private (byte[] Data, string Extension, string Type)? Media(string part, string id) => _package.RelById(part, id) is { External: false } link && _package.Exists(link.Target)
        ? (_package.ReadBytes(link.Target), ExtensionOf(link.Target), _package.ContentTypeOf(link.Target)) : null;

    // ───────────── names ─────────────

    private string Names() => NamesOf(null);

    /// <summary>The names of one sheet, or of the workbook.</summary>
    public string NamesOf(Worksheet? sheet)
    {
        var sb = new StringBuilder();
        foreach (var n in Book.Names)
        {
            if (n.Sheet != sheet || n.IsBuiltIn) continue;
            var at = sheet ?? Book.Sheets[0];
            var place = $"${OdsFormulaWriter.Quoted(at.Name)}.$A$1";
            if (Formulas.Bare(n.Formula, at, 0, 0) is not { } formula)
            {
                Losses.Add(LossKind.Formulas);
                continue;
            }
            // a plain place is a range, everything else an expression
            if (formula.StartsWith('[') && formula.IndexOf(']') == formula.Length - 1 && !formula.Contains('#')) sb.Append($"<table:named-range table:name=\"{XmlText.Attr(n.Name)}\" table:base-cell-address=\"{XmlText.Attr(place)}\" table:cell-range-address=\"{XmlText.Attr(formula[1..^1])}\"/>");
            else sb.Append($"<table:named-expression table:name=\"{XmlText.Attr(n.Name)}\" table:base-cell-address=\"{XmlText.Attr(place)}\" table:expression=\"{XmlText.Attr(formula)}\"/>");
        }
        return sb.Length == 0 ? "" : $"<table:named-expressions>{sb}</table:named-expressions>";
    }

    // ───────────── tables and filters ─────────────

    private string DatabaseRanges()
    {
        var sb = new StringBuilder();
        var number = 0;
        foreach (var s in Book.Sheets)
        {
            if (s.Filter is { } own) Add($"__Anonymous_Sheet_DB__{number++}", s, own.Range, own, true);
            foreach (var t in s.Tables)
            {
                if (t.StyleName is not null) Losses.Add(LossKind.TableStyles);
                // the totals are no data
                Add(t.Name, s, t.Range with { Bottom = t.Range.Bottom - (t.HasTotals ? 1 : 0) }, t.Filter, t.HasHeader);
            }
        }
        return sb.Length == 0 ? "" : $"<table:database-ranges>{sb}</table:database-ranges>";

        void Add(string name, Worksheet s, CellRange range, AutoFilter? filter, bool header)
        {
            sb.Append($"<table:database-range table:name=\"{XmlText.Attr(name)}\" table:target-range-address=\"{XmlText.Attr(OdsFormulaWriter.Address(s.Name, range))}\"{(header ? "" : " table:contains-header=\"false\"")}{(filter is null ? "" : " table:display-filter-buttons=\"true\"")}>");
            if (filter is not null)
            {
                sb.Append(Filter(filter, s));
                var sorted = filter.Sorted;
                if (sorted.Count > 0) sb.Append($"<table:sort>{string.Concat(((IEnumerable<SortMark>)sorted).Select(static m => $"<table:sort-by table:field-number=\"{m.Column}\" table:data-type=\"automatic\"{(m.Descending ? " table:order=\"descending\"" : "")}/>"))}</table:sort>");
            }
            sb.Append("</table:database-range>");
        }
    }

    private string Filter(AutoFilter filter, Worksheet s)
    {
        var parts = new List<string>();
        foreach (var c in filter.Columns)
        {
            if (c.Criteria is null) continue;
            if (Criteria(c) is { } xml) parts.Add(xml);
            else Losses.Add(LossKind.Filters);
        }
        if (parts.Count == 0) return "";
        var inside = string.Concat(parts);
        return parts.Count == 1 ? $"<table:filter>{inside}</table:filter>" : $"<table:filter><table:filter-and>{inside}</table:filter-and></table:filter>";
    }

    private static string? Criteria(FilterColumn c)
    {
        string One(string operation, string value, bool number = false) => $"<table:filter-condition table:field-number=\"{c.Column}\"{(number ? " table:data-type=\"number\"" : "")} table:value=\"{XmlText.Attr(value)}\" table:operator=\"{XmlText.Attr(operation)}\"/>";
        switch (c.Criteria)
        {
            case ValueFilter { Dates.Count: 0 } v:
            {
                var list = new List<string>(((IEnumerable<string>)v.Values).Select(x => One("=", x)));
                if (v.Blanks) list.Add(One("empty", ""));
                return list.Count switch { 0 => null, 1 => list[0], _ => $"<table:filter-or>{string.Concat(list)}</table:filter-or>" };
            }
            case CustomFilter f:
            {
                if (Compare(f.Op1, f.Value1) is not { } a) return null;
                if (f.Op2 is not { } op) return a;
                if (Compare(op, f.Value2 ?? "") is not { } b) return null;
                return f.And ? $"<table:filter-and>{a}{b}</table:filter-and>" : $"<table:filter-or>{a}{b}</table:filter-or>";
            }
            case Top10Filter t: return One($"{(t.Bottom ? "bottom" : "top")} {(t.Percent ? "percent" : "values")}", t.Count.ToString("R", CultureInfo.InvariantCulture), true);
            default: return null;
        }

        string? Compare(CompareOp op, string value)
        {
            var number = OdfUnits.Number(value) is not null;
            var sign = op switch { CompareOp.Equal => "=", CompareOp.NotEqual => "!=", CompareOp.Greater => ">", CompareOp.Less => "<", CompareOp.GreaterOrEqual => ">=", CompareOp.LessOrEqual => "<=", _ => null };
            if (sign is null) return null;
            if (op == CompareOp.NotEqual && value == " ") return One("!empty", "");
            if (op == CompareOp.Equal && value.Length == 0) return One("empty", "");
            if (op is CompareOp.Equal or CompareOp.NotEqual && !number)
            {
                bool front = value.StartsWith('*'), back = value.Length > 1 && value.EndsWith('*') && !value.EndsWith("~*", StringComparison.Ordinal);
                var core = value[(front ? 1 : 0)..(value.Length - (back ? 1 : 0))];
                var plain = core.Replace("~~", "\u0001").Replace("~*", "\u0002").Replace("~?", "\u0003");
                if (plain.IndexOfAny(['*', '?', '~']) >= 0) return null;
                plain = plain.Replace('\u0001', '~').Replace('\u0002', '*').Replace('\u0003', '?');
                var not = op == CompareOp.NotEqual ? "!" : "";
                if (front || back) return One(not + (front && back ? "contains" : front ? "ends" : "begins"), plain);
                value = plain;
            }
            return One(sign, value, number);
        }
    }
}
