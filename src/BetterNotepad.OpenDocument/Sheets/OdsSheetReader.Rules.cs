using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Sheets;

/// <content>Conditional formats, validations and sparklines.</content>
internal sealed partial class OdsSheetReader
{
    private readonly StringBuilder _rules = new(), _extendedRules = new();
    private int _priority;

    /// <summary>A formula or value of a condition, written for one cell and wanted for another.</summary>
    private string? Expression(string? text, string mark, OdsReference? written, int row, int column)
    {
        if (string.IsNullOrWhiteSpace(text)) return null;
        int rows = written is null ? 0 : row - Math.Max(0, written.A.Row), columns = written is null ? 0 : column - Math.Max(0, written.A.Column);
        return _book.Formulas.Read((mark.Length > 0 ? mark : "of:") + "=" + text.TrimStart('='), rows, columns);
    }

    private void Conditions()
    {
        foreach (var format in _table.Child("calcext:conditional-formats")?.ChildrenNamed("calcext:conditional-format") ?? [])
        {
            var areas = OdsReference.List(format["calcext:target-range-address"]).Select(static r => r.Bounds).ToList();
            if (areas.Count == 0) continue;
            int row = areas.Min(static a => a.Row1), column = areas.Min(static a => a.Column1);
            var sb = new StringBuilder();
            var place = OdsAreas.Text(areas);
            foreach (var e in format.Children)
            {
                var rule = e.Name switch
                {
                    "calcext:condition" => Condition(e["calcext:value"] ?? "", e["calcext:apply-style-name"], OdsReference.Parse(e["calcext:base-cell-address"]), row, column),
                    "calcext:date-is" => DateRule(e["calcext:date"] ?? "", e["calcext:style"], OdsReference.Area(row, column, row, column)),
                    "calcext:color-scale" => ColorScale(e, row, column),
                    "calcext:data-bar" => DataBar(e, place, row, column),
                    "calcext:icon-set" => IconSet(e, place, row, column),
                    _ => null,
                };
                if (rule is null) _book.Losses.Add(LossKind.ConditionalFormats);
                else sb.Append(rule);
            }
            if (sb.Length > 0) _rules.Append($"<conditionalFormatting sqref=\"{place}\">{sb}</conditionalFormatting>");
        }
        foreach (var style in _mapped.Keys)
        {
            var areas = _mapped[style];
            int row = areas.Min(static a => a.Row1), column = areas.Min(static a => a.Column1);
            var sb = new StringBuilder();
            foreach (var map in _book.MapsOf(style))
            {
                var (mark, text) = OdsConditions.Mark(map["style:condition"] ?? "");
                var written = OdsReference.Parse(map["style:base-cell-address"]);
                string? rule = null;
                if (text.StartsWith("cell-content()", StringComparison.Ordinal)) rule = Condition(text[14..], map["style:apply-style-name"], written, row, column, mark);
                else if (OdsConditions.Call(text) is var (name, arguments))
                    rule = name switch
                    {
                        "cell-content-is-between" when arguments.Count == 2 => Condition($"between({arguments[0]};{arguments[1]})", map["style:apply-style-name"], written, row, column, mark),
                        "cell-content-is-not-between" when arguments.Count == 2 => Condition($"not-between({arguments[0]};{arguments[1]})", map["style:apply-style-name"], written, row, column, mark),
                        "is-true-formula" => Condition("formula-is" + text[name.Length..], map["style:apply-style-name"], written, row, column, mark),
                        _ => null,
                    };
                if (rule is null) _book.Losses.Add(LossKind.ConditionalFormats);
                else sb.Append(rule);
            }
            if (sb.Length > 0) _rules.Append($"<conditionalFormatting sqref=\"{OdsAreas.Text(areas)}\">{sb}</conditionalFormatting>");
        }
    }

    private string Rule(string type, string attributes, string? style, string inside) =>
        $"<cfRule type=\"{type}\"{(_styles.Diff(style) is { } diff ? $" dxfId=\"{diff}\"" : "")} priority=\"{++_priority}\"{attributes}{(inside.Length > 0 ? $">{inside}</cfRule>" : "/>")}";

    private string? Condition(string text, string? style, OdsReference? written, int row, int column, string mark = "")
    {
        string? F(string? s) => Expression(s, mark, written, row, column) is { } f ? $"<formula>{XmlText.Content(f)}</formula>" : null;
        var cell = OdsReference.Area(row, column, row, column);
        text = text.Trim();
        if (OdsConditions.Compare(text) is var (sign, value)) return F(value) is { } one ? Rule("cellIs", $" operator=\"{sign}\"", style, one) : null;
        var (name, arguments) = OdsConditions.Call(text) ?? (text, []);
        // "f(a;b)" as a whole: the commas belong to the formula
        if (name == "formula-is") return F(text["formula-is(".Length..^1]) is { } whole ? Rule("expression", "", style, whole) : null;
        var rank = arguments.Count == 1 && int.TryParse(arguments[0], NumberStyles.None, CultureInfo.InvariantCulture, out var n) ? Math.Clamp(n, 1, 1000) : 10;
        var literal = arguments.Count == 1 ? OdsConditions.Literal(arguments[0]) : null;
        // a text that is no literal is compared by a formula
        string? With(string type, string operation, Func<string, string> formula) => arguments.Count != 1 || Expression(arguments[0], mark, written, row, column) is not { } f ? null
            : literal is not null ? Rule(type, $" operator=\"{operation}\" text=\"{XmlText.Attr(literal)}\"", style, $"<formula>{XmlText.Content(formula(f))}</formula>") : Rule("expression", "", style, $"<formula>{XmlText.Content(formula(f))}</formula>");
        return name switch
        {
            "between" or "not-between" when arguments.Count == 2 => F(arguments[0]) is { } a && F(arguments[1]) is { } b ? Rule("cellIs", $" operator=\"{(name[0] == 'b' ? "between" : "notBetween")}\"", style, a + b) : null,
            "duplicate" => Rule("duplicateValues", "", style, ""),
            "unique" => Rule("uniqueValues", "", style, ""),
            "top-elements" => Rule("top10", $" rank=\"{rank}\"", style, ""),
            "bottom-elements" => Rule("top10", $" bottom=\"1\" rank=\"{rank}\"", style, ""),
            "top-percent" => Rule("top10", $" percent=\"1\" rank=\"{Math.Min(rank, 100)}\"", style, ""),
            "bottom-percent" => Rule("top10", $" percent=\"1\" bottom=\"1\" rank=\"{Math.Min(rank, 100)}\"", style, ""),
            "above-average" => Rule("aboveAverage", "", style, ""),
            "below-average" => Rule("aboveAverage", " aboveAverage=\"0\"", style, ""),
            "above-equal-average" => Rule("aboveAverage", " equalAverage=\"1\"", style, ""),
            "below-equal-average" => Rule("aboveAverage", " aboveAverage=\"0\" equalAverage=\"1\"", style, ""),
            "error" or "is-error" => Rule("containsErrors", "", style, $"<formula>ISERROR({cell})</formula>"),
            "no-error" or "is-no-error" => Rule("notContainsErrors", "", style, $"<formula>NOT(ISERROR({cell}))</formula>"),
            "begins-with" => With("beginsWith", "beginsWith", f => $"LEFT({cell},LEN({f}))={f}"),
            "ends-with" => With("endsWith", "endsWith", f => $"RIGHT({cell},LEN({f}))={f}"),
            "contains-text" => With("containsText", "containsText", f => $"NOT(ISERROR(SEARCH({f},{cell})))"),
            "not-contains-text" => With("notContainsText", "notContains", f => $"ISERROR(SEARCH({f},{cell}))"),
            _ => null,
        };
    }

    private string? DateRule(string date, string? style, string cell)
    {
        (string? Period, string? Formula) = date switch
        {
            "today" => ("today", $"FLOOR({cell},1)=TODAY()"),
            "yesterday" => ("yesterday", $"FLOOR({cell},1)=TODAY()-1"),
            "tomorrow" => ("tomorrow", $"FLOOR({cell},1)=TODAY()+1"),
            "last-7-days" => ("last7Days", $"AND(TODAY()-FLOOR({cell},1)<=6,FLOOR({cell},1)<=TODAY())"),
            "last-week" => ("lastWeek", $"AND(TODAY()-ROUNDDOWN({cell},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN({cell},0)<(WEEKDAY(TODAY())+7))"),
            "this-week" => ("thisWeek", $"AND(TODAY()-ROUNDDOWN({cell},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN({cell},0)-TODAY()<=7-WEEKDAY(TODAY()))"),
            "next-week" => ("nextWeek", $"AND(ROUNDDOWN({cell},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN({cell},0)-TODAY()<=(14-WEEKDAY(TODAY())))"),
            "last-month" => ("lastMonth", $"AND(MONTH({cell})=MONTH(EDATE(TODAY(),0-1)),YEAR({cell})=YEAR(EDATE(TODAY(),0-1)))"),
            "this-month" => ("thisMonth", $"AND(MONTH({cell})=MONTH(TODAY()),YEAR({cell})=YEAR(TODAY()))"),
            "next-month" => ("nextMonth", $"AND(MONTH({cell})=MONTH(EDATE(TODAY(),0+1)),YEAR({cell})=YEAR(EDATE(TODAY(),0+1)))"),
            // Excel has no word for years
            "last-year" => (null, $"YEAR({cell})=YEAR(TODAY())-1"),
            "this-year" => (null, $"YEAR({cell})=YEAR(TODAY())"),
            "next-year" => (null, $"YEAR({cell})=YEAR(TODAY())+1"),
            _ => (null, null),
        };
        if (Formula is null) return null;
        var inside = $"<formula>{XmlText.Content(Formula)}</formula>";
        return Period is null ? Rule("expression", "", style, inside) : Rule("timePeriod", $" timePeriod=\"{Period}\"", style, inside);
    }

    private string? Point(XElem e, int row, int column, string element = "cfvo", bool extended = false)
    {
        var value = e["calcext:value"] ?? "0";
        var kind = e["calcext:type"] switch
        {
            "minimum" => "min", "maximum" => "max", "percentile" => "percentile", "percent" => "percent", "formula" => "formula", "auto-minimum" => extended ? "autoMin" : "min", "auto-maximum" => extended ? "autoMax" : "max", _ => "num",
        };
        var text = kind switch
        {
            "min" or "max" or "autoMin" or "autoMax" => "",
            "formula" => Expression(value, "", null, row, column) ?? "0",
            _ => OdfUnits.Number(value) is { } n ? n.ToString("R", CultureInfo.InvariantCulture) : "0",
        };
        if (extended) return text.Length == 0 ? $"<x14:{element} type=\"{kind}\"/>" : $"<x14:{element} type=\"{kind}\"><xm:f>{XmlText.Content(text)}</xm:f></x14:{element}>";
        return $"<{element} type=\"{kind}\"{(text.Length == 0 ? "" : $" val=\"{XmlText.Attr(text)}\"")}/>";
    }

    private string? ColorScale(XElem e, int row, int column)
    {
        var points = e.ChildrenNamed("calcext:color-scale-entry").ToList();
        if (points.Count is not (2 or 3)) return null;
        return Rule("colorScale", "", null, $"<colorScale>{string.Concat(points.Select(p => Point(p, row, column)))}{string.Concat(points.Select(static p => Color("color", p["calcext:color"]) is { Length: > 0 } c ? c : "<color rgb=\"FFFFFFFF\"/>"))}</colorScale>");
    }

    private static string Color(string element, string? color) => OdfUnits.Hex(color) is { } hex ? $"<{element} rgb=\"FF{hex}\"/>" : "";

    private void Extended(string place, string rule) =>
        _extendedRules.Append($"<x14:conditionalFormatting xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">{rule}<xm:sqref>{place}</xm:sqref></x14:conditionalFormatting>");

    private static string NewId() => Guid.NewGuid().ToString("B").ToUpperInvariant();

    private string? DataBar(XElem e, string place, int row, int column)
    {
        var points = e.Children.Where(static c => c.Name is "calcext:formatting-entry" or "calcext:data-bar-entry").ToList();
        if (points.Count != 2) return null;
        var hidden = e["calcext:show-value"] == "false" ? " showValue=\"0\"" : "";
        string positive = Color("color", e["calcext:positive-color"] ?? "#5b9bd5"), id = NewId();
        int least = Percent(e["calcext:min-length"], 0), most = Percent(e["calcext:max-length"], 100);
        var axis = e["calcext:axis-position"] switch { "none" => " axisPosition=\"none\"", "middle" => " axisPosition=\"middle\"", _ => "" };
        Extended(place, $"<x14:cfRule type=\"dataBar\" id=\"{id}\"><x14:dataBar minLength=\"{least}\" maxLength=\"{most}\"{hidden}{(e["calcext:gradient"] == "false" ? " gradient=\"0\"" : "")}{axis}>"
            + Point(points[0], row, column, extended: true) + Point(points[1], row, column, extended: true) + Color("x14:negativeFillColor", e["calcext:negative-color"] ?? "#ff0000") + (axis.Contains("none") ? "" : Color("x14:axisColor", e["calcext:axis-color"] ?? "#000000"))
            + "</x14:dataBar></x14:cfRule>");
        return Rule("dataBar", "", null, $"<dataBar{hidden}>{Point(points[0], row, column)}{Point(points[1], row, column)}{(positive.Length > 0 ? positive : "<color rgb=\"FF5B9BD5\"/>")}</dataBar><extLst><ext xmlns:x14=\"{X14}\" uri=\"{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}\"><x14:id>{id}</x14:id></ext></extLst>");

        static int Percent(string? s, int otherwise) => OdfUnits.Number(s?.TrimEnd('%')) is { } v ? (int)Math.Clamp(v, 0, 100) : otherwise;
    }

    private const string X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

    /// <summary>Icon sets of Excel 2007, and those that came later and need the newer form. LibreOffice has the smileys on top.</summary>
    private static readonly HashSet<string> Icons = ["3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters"],
        NewIcons = ["3Triangles", "3Stars", "5Boxes"];

    private string? IconSet(XElem e, string place, int row, int column)
    {
        var set = e["calcext:icon-set-type"] ?? "3TrafficLights1";
        var points = e.Children.Where(static c => c.Name is "calcext:formatting-entry" or "calcext:icon-set-entry").ToList();
        if (points.Count is < 3 or > 5) return null;
        var hidden = e["calcext:show-value"] == "false" ? " showValue=\"0\"" : "";
        if (NewIcons.Contains(set))
        {
            Extended(place, $"<x14:cfRule type=\"iconSet\" priority=\"{++_priority}\" id=\"{NewId()}\"><x14:iconSet iconSet=\"{set}\"{hidden}>{string.Concat(points.Select(p => Point(p, row, column, extended: true)))}</x14:iconSet></x14:cfRule>");
            return "";
        }
        if (!Icons.Contains(set) || points.Count != set[0] - '0') return null;
        return Rule("iconSet", "", null, $"<iconSet iconSet=\"{set}\"{hidden}>{string.Concat(points.Select(p => Point(p, row, column)))}</iconSet>");
    }

    // ───────────── validations ─────────────

    private string Validations()
    {
        var sb = new StringBuilder();
        var count = 0;
        foreach (var name in _validated.Keys)
        {
            if (_book.Body.Child("table:content-validations")?.ChildrenNamed("table:content-validation").FirstOrDefault(v => v["table:name"] == name) is not { } v) continue;
            var areas = _validated[name];
            int row = areas.Min(static a => a.Row1), column = areas.Min(static a => a.Column1);
            var (kind, inside) = Validation(v, row, column);
            if (kind is null)
            {
                _book.Losses.Add(LossKind.Validation);
                continue;
            }
            XElem? help = v.Child("table:help-message"), error = v.Child("table:error-message");
            static string Text(XElem? e, int most) => string.Join('\n', e?.ChildrenNamed("text:p").Select(static p => string.Concat(p.Children.Count == 0 ? p.Text : p.Text + string.Concat(p.Descendants().Select(static d => d.Text)))) ?? []) is var t && t.Length > most ? t[..most] : t;
            static string Attribute(string name, string? value) => string.IsNullOrEmpty(value) ? "" : $" {name}=\"{XmlText.Attr(value).Replace("\n", "&#10;")}\"";
            static string? Cut(string? s) => s is { Length: > 32 } ? s[..32] : s;
            string helpText = Text(help, 255), errorText = Text(error, 255);
            count++;
            // a list without its arrow is said the other way round in both formats
            sb.Append($"<dataValidation{kind}{(v["table:allow-empty-cell"] == "false" ? "" : " allowBlank=\"1\"")}{(v["table:display-list"] == "none" ? " showDropDown=\"1\"" : "")}")
                .Append(error?["table:message-type"] switch { "warning" => " errorStyle=\"warning\"", "information" => " errorStyle=\"information\"", _ => "" })
                .Append(help?["table:display"] != "false" && (helpText.Length > 0 || help?["table:title"] is { Length: > 0 }) ? " showInputMessage=\"1\"" : "").Append(error is not null && error["table:display"] != "false" ? " showErrorMessage=\"1\"" : "")
                .Append(Attribute("errorTitle", Cut(error?["table:title"]))).Append(Attribute("error", errorText)).Append(Attribute("promptTitle", Cut(help?["table:title"]))).Append(Attribute("prompt", helpText))
                .Append($" sqref=\"{OdsAreas.Text(areas)}\">{inside}</dataValidation>");
        }
        return count == 0 ? "" : $"<dataValidations count=\"{count}\">{sb}</dataValidations>";
    }

    /// <summary>Kind and operator as attributes, and the formulas; null for a condition Excel does not have.</summary>
    private (string? Kind, string Inside) Validation(XElem v, int row, int column)
    {
        var (mark, text) = OdsConditions.Mark(v["table:condition"] ?? "");
        if (text.Length == 0) return ("", "");
        var written = OdsReference.Parse(v["table:base-cell-address"]);
        string? F(string? s, int number) => Expression(s, mark, written, row, column) is { } f ? $"<formula{number}>{XmlText.Content(f)}</formula{number}>" : null;
        (string?, string) Two(string kind, string operation, string? first, string? second = null)
        {
            if (F(first, 1) is not { } a) return (null, "");
            if (second is null) return ($" type=\"{kind}\"{(operation == "between" ? "" : $" operator=\"{operation}\"")}", a);
            return F(second, 2) is { } b ? ($" type=\"{kind}\"{(operation == "between" ? "" : $" operator=\"{operation}\"")}", a + b) : (null, "");
        }
        if (text.StartsWith("cell-content-text-length()", StringComparison.Ordinal)) return OdsConditions.Compare(text[26..]) is var (sign, length) ? Two("textLength", sign, length) : (null, "");
        var and = text.IndexOf(") and ", StringComparison.Ordinal);
        var head = and > 0 ? text[..(and + 1)] : text;
        var tail = and > 0 ? text[(and + 6)..].Trim() : null;
        if (OdsConditions.Call(head) is not var (name, arguments)) return (null, "");
        switch (name)
        {
            case "cell-content-is-in-list" or "is-in-list":
            {
                var items = arguments.Select(OdsConditions.Literal).ToList();
                // one text with quotation marks: the words between commas are the list
                if (items.Count > 0 && items.TrueForAll(static i => i is not null) && string.Join(',', items) is { Length: <= 255 } joined) return (" type=\"list\"", $"<formula1>\"{XmlText.Content(joined.Replace("\"", "\"\""))}\"</formula1>");
                return F(arguments.Count == 1 ? arguments[0] : null, 1) is { } list ? (" type=\"list\"", list) : (null, "");
            }
            case "is-true-formula": return F(head[(name.Length + 1)..^1], 1) is { } own ? (" type=\"custom\"", own) : (null, "");
            case "cell-content-text-length-is-between" when arguments.Count == 2: return Two("textLength", "between", arguments[0], arguments[1]);
            case "cell-content-text-length-is-not-between" when arguments.Count == 2: return Two("textLength", "notBetween", arguments[0], arguments[1]);
        }
        var kind = name switch
        {
            "cell-content-is-whole-number" => "whole", "cell-content-is-decimal-number" => "decimal", "cell-content-is-date" => "date", "cell-content-is-time" => "time", _ => null,
        };
        if (name == "cell-content-is-text") return (" type=\"custom\"", $"<formula1>ISTEXT({OdsReference.Area(row, column, row, column)})</formula1>");
        if (kind is null) return (null, "");
        if (tail is null) return Two(kind, "greaterThanOrEqual", kind is "whole" or "decimal" ? "-1E+307" : "0");
        if (tail.StartsWith("cell-content()", StringComparison.Ordinal)) return OdsConditions.Compare(tail[14..]) is var (compare, value) ? Two(kind, compare, value) : (null, "");
        return OdsConditions.Call(tail) is ("cell-content-is-between" or "cell-content-is-not-between", { Count: 2 } ends) call ? Two(kind, call.Name.Contains("not") ? "notBetween" : "between", ends[0], ends[1]) : (null, "");
    }

    // ───────────── sparklines ─────────────

    private string Sparklines()
    {
        if (_table.Child("calcext:sparkline-groups") is not { } groups) return "";
        var sb = new StringBuilder();
        foreach (var g in groups.ChildrenNamed("calcext:sparkline-group"))
        {
            string A(string name) => g["calcext:" + name] ?? "";
            string Flag(string attribute, string name) => A(name) == "true" ? $" {attribute}=\"1\"" : "";
            var lines = new StringBuilder();
            foreach (var s in g.Child("calcext:sparklines")?.ChildrenNamed("calcext:sparkline") ?? [])
                if (OdsReference.Parse(s["calcext:cell-address"]) is { } cell && OdsReference.List(s["calcext:data-range"]) is [var data, ..])
                    lines.Append($"<x14:sparkline><xm:f>{XmlText.Content((data with { Sheet = data.Sheet is { } on ? _book.Renamed(on) : Name }).ToExcel())}</xm:f><xm:sqref>{(cell with { Sheet = null, A = cell.A with { RowFixed = false, ColumnFixed = false } }).ToExcel()}</xm:sqref></x14:sparkline>");
            if (lines.Length == 0) continue;
            string Axis(string side) => A(side + "-axis-type") switch { "group" => $" {side}AxisType=\"group\"", "custom" when OdfUnits.Number(A("manual-" + side)) is { } v => $" manual{char.ToUpperInvariant(side[0])}{side[1..]}=\"{v.ToString("R", CultureInfo.InvariantCulture)}\" {side}AxisType=\"custom\"", _ => "" };
            sb.Append("<x14:sparklineGroup").Append(Axis("max")).Append(Axis("min")).Append(OdfUnits.Points(A("line-width")) is { } width ? $" lineWeight=\"{width.ToString("0.##", CultureInfo.InvariantCulture)}\"" : "")
                .Append(A("type") switch { "column" => " type=\"column\"", "stacked" => " type=\"stacked\"", _ => "" }).Append(A("display-empty-cells-as") switch { "zero" => " displayEmptyCellsAs=\"zero\"", "span" => " displayEmptyCellsAs=\"span\"", _ => " displayEmptyCellsAs=\"gap\"" })
                .Append(Flag("markers", "markers")).Append(Flag("high", "high")).Append(Flag("low", "low")).Append(Flag("first", "first")).Append(Flag("last", "last")).Append(Flag("negative", "negative"))
                .Append(Flag("displayXAxis", "display-x-axis")).Append(Flag("displayHidden", "display-hidden")).Append(Flag("rightToLeft", "right-to-left")).Append('>');
            foreach (var part in new[] { "series", "negative", "axis", "markers", "first", "last", "high", "low" }) sb.Append(Color($"x14:color{char.ToUpperInvariant(part[0])}{part[1..]}", A("color-" + part)));
            sb.Append($"<x14:sparklines>{lines}</x14:sparklines></x14:sparklineGroup>");
        }
        return sb.Length == 0 ? "" : $"<x14:sparklineGroups xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">{sb}</x14:sparklineGroups>";
    }
}
