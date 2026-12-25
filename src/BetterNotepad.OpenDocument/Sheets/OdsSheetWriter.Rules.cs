using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Sheet;

namespace BetterNotepad.OpenDocument.Sheets;

/// <content>Conditional formats, cell checks and sparklines.</content>
internal sealed partial class OdsSheetWriter
{
    private string Places(IEnumerable<CellRange> ranges) => XmlText.Attr(string.Join(' ', ranges.Select(r => OdsFormulaWriter.Address(_s.Name, r))));

    private string? Bare(string? formula, int row, int column) => formula is null ? null : _book.Formulas.Bare(formula.TrimStart('='), _s, row, column);

    private static string N(double v) => v.ToString("R", CultureInfo.InvariantCulture);

    /// <summary>The conditions in LibreOffice's own words; those Excel reads are in the styles of the cells (<see cref="Maps"/>).</summary>
    private string Conditions()
    {
        var sb = new StringBuilder();
        foreach (var group in ((IEnumerable<ConditionalFormat>)_s.Rules).GroupBy(static r => string.Join(' ', (IEnumerable<CellRange>)r.Ranges)))
        {
            var rules = group.OrderBy(static r => r.Priority).ToList();
            var origin = rules[0].Origin;
            var inside = new StringBuilder();
            foreach (var r in rules)
            {
                if (r.Ranges.Count == 0) continue;
                if (Condition(r, origin) is { } xml) inside.Append(xml);
                else _book.Losses.Add(LossKind.ConditionalFormats);
            }
            if (inside.Length > 0) sb.Append($"<calcext:conditional-format calcext:target-range-address=\"{Places(rules[0].Ranges)}\">{inside}</calcext:conditional-format>");
        }
        return sb.Length == 0 ? "" : $"<calcext:conditional-formats>{sb}</calcext:conditional-formats>";
    }

    private string? Condition(ConditionalFormat r, CellRef origin)
    {
        var at = $"{_name}.{OdsFormulaWriter.Cell(origin.Row, origin.Column)}";
        string Apply(string value) => $"<calcext:condition calcext:apply-style-name=\"{_book.Styles.Of(r.Style)}\" calcext:value=\"{XmlText.Attr(value)}\" calcext:base-cell-address=\"{XmlText.Attr(at)}\"/>";
        string? F(int i) => i < r.Formulas.Count ? Bare(r.Formulas[i], origin.Row, origin.Column) : null;
        string Quote(string? s) => "\"" + (s ?? "").Replace("\"", "\"\"") + "\"";
        switch (r.Kind)
        {
            case RuleKind.CellIs:
            {
                if (F(0) is not { } a) return null;
                if (r.Operator is CompareOp.Between or CompareOp.NotBetween) return F(1) is { } b ? Apply($"{(r.Operator == CompareOp.Between ? "between" : "not-between")}({a},{b})") : null;
                return Apply(r.Operator switch { CompareOp.Equal => "=", CompareOp.NotEqual => "!=", CompareOp.Greater => ">", CompareOp.Less => "<", CompareOp.GreaterOrEqual => ">=", _ => "<=" } + a);
            }
            case RuleKind.DuplicateValues: return Apply("duplicate");
            case RuleKind.UniqueValues: return Apply("unique");
            case RuleKind.Top10: return Apply($"{(r.Bottom ? "bottom" : "top")}-{(r.Percent ? "percent" : "elements")}({r.Rank})");
            // so many standard deviations away: no word for it
            case RuleKind.AboveAverage when r.StdDev == 0: return Apply($"{(r.Below ? "below" : "above")}-{(r.EqualAverage ? "equal-" : "")}average");
            case RuleKind.ContainsErrors: return Apply("is-error");
            case RuleKind.NotContainsErrors: return Apply("is-no-error");
            case RuleKind.ContainsText when r.Text is not null: return Apply($"contains-text({Quote(r.Text)})");
            case RuleKind.NotContainsText when r.Text is not null: return Apply($"not-contains-text({Quote(r.Text)})");
            case RuleKind.BeginsWith when r.Text is not null: return Apply($"begins-with({Quote(r.Text)})");
            case RuleKind.EndsWith when r.Text is not null: return Apply($"ends-with({Quote(r.Text)})");
            case RuleKind.TimePeriod when r.TimePeriod is { } period:
            {
                var date = period switch
                {
                    "today" => "today", "yesterday" => "yesterday", "tomorrow" => "tomorrow", "last7Days" => "last-7-days", "thisWeek" => "this-week", "lastWeek" => "last-week", "nextWeek" => "next-week", "thisMonth" => "this-month", "lastMonth" => "last-month", "nextMonth" => "next-month", _ => null,
                };
                return date is null ? null : $"<calcext:date-is calcext:style=\"{_book.Styles.Of(r.Style)}\" calcext:date=\"{date}\"/>";
            }
            case RuleKind.ColorScale when r.ColorScale is { } scale:
            {
                var sb = new StringBuilder("<calcext:color-scale>");
                for (var i = 0; i < scale.Points.Count && i < scale.Colors.Count; i++) sb.Append($"<calcext:color-scale-entry {Point(scale.Points[i], origin)} calcext:color=\"{Color(scale.Colors[i], Rgba.White)}\"/>");
                return sb.Append("</calcext:color-scale>").ToString();
            }
            case RuleKind.DataBar when r.DataBar is { } bar:
                return $"<calcext:data-bar calcext:min-length=\"{bar.MinLength}\" calcext:max-length=\"{bar.MaxLength}\"{(bar.ShowValue ? "" : " calcext:show-value=\"false\"")}{(bar.Gradient ? "" : " calcext:gradient=\"false\"")}{bar.Axis switch { BarAxis.None => " calcext:axis-position=\"none\"", BarAxis.Middle => " calcext:axis-position=\"middle\"", _ => "" }}"
                    + $" calcext:positive-color=\"{Color(bar.Color, Rgba.Black)}\" calcext:negative-color=\"{Color(bar.NegativeColor.IsSet ? bar.NegativeColor : SheetColor.Rgb(0xFF0000), Rgba.Black)}\" calcext:axis-color=\"{Color(bar.AxisColor, Rgba.Black)}\">"
                    + $"<calcext:formatting-entry {Point(bar.Min, origin)}/><calcext:formatting-entry {Point(bar.Max, origin)}/></calcext:data-bar>";
            case RuleKind.IconSet when r.IconSet is { } icons:
            {
                if (icons.Reverse || icons.Custom.Count > 0) return null;
                return $"<calcext:icon-set calcext:icon-set-type=\"{icons.Set}\"{(icons.ShowValue ? "" : " calcext:show-value=\"false\"")}>{string.Concat(((IEnumerable<RuleThreshold>)icons.Points).Select(p => $"<calcext:formatting-entry {Point(p, origin)}/>"))}</calcext:icon-set>";
            }
            default: return F(0) is { } own ? Apply($"formula-is({own})") : r.Kind is RuleKind.ContainsBlanks or RuleKind.NotContainsBlanks ? Apply($"formula-is({(r.Kind == RuleKind.ContainsBlanks ? "" : "NOT")}(LEN(TRIM([.{OdsFormulaWriter.Cell(origin.Row, origin.Column)}]))=0))") : null;
        }
    }

    private List<(ConditionalFormat Rule, CellRange Range)>? _ruled;
    private readonly Dictionary<ConditionalFormat, string> _mapOf = [];

    /// <summary>
    /// style:map elements for the conditions over a cell, the form of OpenDocument itself: Excel reads only this one. It has words for comparing and
    /// for formulas; "duplicate" and the like become formulas.
    /// </summary>
    private string Maps(int row, int column)
    {
        _ruled ??= [.. ((IEnumerable<ConditionalFormat>)_s.Rules).OrderBy(static r => r.Priority).SelectMany(static r => ((IEnumerable<CellRange>)r.Ranges).Select(a => (r, a)))];
        if (_ruled.Count == 0) return "";
        string? maps = null;
        foreach (var (rule, range) in _ruled)
            if (range.Contains(row, column)) maps += Map(rule);
        return maps ?? "";
    }

    private string Map(ConditionalFormat r)
    {
        if (_mapOf.TryGetValue(r, out var known)) return known;
        var o = r.Origin;
        var cell = $"[.{OdsFormulaWriter.Cell(o.Row, o.Column)}]";
        string? F(int i) => i < r.Formulas.Count ? Bare(r.Formulas[i], o.Row, o.Column) : null;
        string? True(string? f) => f is null ? null : $"is-true-formula({f})";
        var fixedArea = string.Join('~', ((IEnumerable<CellRange>)r.Ranges).Select(static a => $"[.${OdsReference.ColumnName(a.Left)}${a.Top + 1}:.${OdsReference.ColumnName(a.Right)}${a.Bottom + 1}]"));
        var condition = r.Kind switch
        {
            RuleKind.CellIs when r.Operator is CompareOp.Between or CompareOp.NotBetween => F(0) is { } a && F(1) is { } b ? $"cell-content-is-{(r.Operator == CompareOp.Between ? "" : "not-")}between({a},{b})" : null,
            RuleKind.CellIs => F(0) is { } a ? "cell-content()" + r.Operator switch { CompareOp.Equal => "=", CompareOp.NotEqual => "!=", CompareOp.Greater => ">", CompareOp.Less => "<", CompareOp.GreaterOrEqual => ">=", _ => "<=" } + a : null,
            RuleKind.DuplicateValues or RuleKind.UniqueValues when r.Ranges.Count == 1 => True($"AND(COUNTIF({fixedArea};{cell}){(r.Kind == RuleKind.DuplicateValues ? ">" : "=")}1;NOT(ISBLANK({cell})))"),
            RuleKind.Top10 when !r.Percent && r.Ranges.Count == 1 => True($"{(r.Bottom ? "SMALL" : "LARGE")}({fixedArea};MIN({r.Rank};COUNT({fixedArea}))){(r.Bottom ? ">=" : "<=")}{cell}"),
            RuleKind.AboveAverage when r.StdDev == 0 && r.Ranges.Count == 1 => True($"{cell}{(r.Below ? "<" : ">")}{(r.EqualAverage ? "=" : "")}AVERAGE({fixedArea})"),
            RuleKind.ColorScale or RuleKind.DataBar or RuleKind.IconSet or RuleKind.Top10 or RuleKind.AboveAverage => null,
            _ => True(F(0)),
        };
        return _mapOf[r] = condition is null ? "" : $"<style:map style:condition=\"of:{XmlText.Attr(condition)}\" style:apply-style-name=\"{_book.Styles.Of(r.Style)}\" style:base-cell-address=\"{XmlText.Attr($"{_name}.{OdsFormulaWriter.Cell(o.Row, o.Column)}")}\"/>";
    }

    private string Color(SheetColor c, Rgba otherwise) => OdfUnits.Color(_book.Book.Palette.Resolve(c) ?? otherwise);

    private string Point(RuleThreshold p, CellRef origin)
    {
        var kind = p.Kind switch { ThresholdKind.Min => "minimum", ThresholdKind.Max => "maximum", ThresholdKind.Percent => "percent", ThresholdKind.Percentile => "percentile", ThresholdKind.Formula => "formula", ThresholdKind.AutoMin => "auto-minimum", ThresholdKind.AutoMax => "auto-maximum", _ => "number" };
        var value = p.Value ?? "0";
        // a formula may stand where a number is meant
        if (p.Kind == ThresholdKind.Formula || p.Kind == ThresholdKind.Number && OdfUnits.Number(value) is null) (kind, value) = ("formula", Bare(value, origin.Row, origin.Column) ?? "0");
        return $"calcext:value=\"{XmlText.Attr(value)}\" calcext:type=\"{kind}\"";
    }

    // ───────────── checks ─────────────

    /// <summary>Writes a check and gives its name; null when nothing is checked and nothing said.</summary>
    private string? Check(DataValidation v)
    {
        if (v.Ranges.Count == 0) return null;
        int row = v.Ranges[0].Top, column = v.Ranges[0].Left;
        foreach (var r in v.Ranges) (row, column) = (Math.Min(row, r.Top), Math.Min(column, r.Left));
        string? a = Bare(v.Formula1, row, column), b = Bare(v.Formula2, row, column);
        var sign = v.Operator switch { CompareOp.Equal => "=", CompareOp.NotEqual => "!=", CompareOp.Greater => ">", CompareOp.Less => "<", CompareOp.GreaterOrEqual => ">=", CompareOp.LessOrEqual => "<=", _ => null };
        string? Compared(string what) => sign is not null ? a is null ? null : $"{what}(){sign}{a}" : a is null || b is null ? null : $"{what}-is-{(v.Operator == CompareOp.NotBetween ? "not-" : "")}between({a},{b})";
        string? condition;
        switch (v.Kind)
        {
            case ValidationKind.Any: condition = ""; break;
            case ValidationKind.Custom: condition = a is null ? null : $"is-true-formula({a})"; break;
            case ValidationKind.TextLength: condition = Compared("cell-content-text-length"); break;
            case ValidationKind.List:
                condition = OdsConditions.Literal(v.Formula1 ?? "") is { } words ? $"cell-content-is-in-list({string.Join(';', words.Split(',').Select(static w => "\"" + w.Trim().Replace("\"", "\"\"") + "\""))})" : a is null ? null : $"cell-content-is-in-list({a})";
                break;
            default:
                condition = Compared("cell-content") is { } c ? $"cell-content-is-{v.Kind switch { ValidationKind.Whole => "whole-number", ValidationKind.Decimal => "decimal-number", ValidationKind.Date => "date", _ => "time" }}() and {c}" : null;
                break;
        }
        if (condition is null)
        {
            _book.Losses.Add(LossKind.Validation);
            return null;
        }
        if (condition.Length == 0 && !v.ShowPrompt) return null;
        static string Paragraphs(string? s) => string.IsNullOrEmpty(s) ? "" : string.Concat(s.Split('\n').Select(static l => $"<text:p>{XmlText.Content(l)}</text:p>"));
        static string Title(string? s) => string.IsNullOrEmpty(s) ? "" : $" table:title=\"{XmlText.Attr(s)}\"";
        var name = "val" + (++_book.ValidationCount).ToString(CultureInfo.InvariantCulture);
        _book.Validations.Append($"<table:content-validation table:name=\"{name}\"{(condition.Length == 0 ? "" : $" table:condition=\"of:{XmlText.Attr(condition)}\"")} table:allow-empty-cell=\"{(v.AllowBlank ? "true" : "false")}\"{(!v.DropDown ? " table:display-list=\"none\"" : v.Kind == ValidationKind.List ? " table:display-list=\"unsorted\"" : "")} table:base-cell-address=\"{XmlText.Attr($"{_name}.{OdsFormulaWriter.Cell(row, column)}")}\">"
            + $"<table:help-message{Title(v.PromptTitle)} table:display=\"{(v.ShowPrompt ? "true" : "false")}\">{Paragraphs(v.Prompt)}</table:help-message>"
            + $"<table:error-message table:message-type=\"{v.Alert switch { ValidationAlert.Warning => "warning", ValidationAlert.Information => "information", _ => "stop" }}\"{Title(v.ErrorTitle)} table:display=\"{(v.ShowError ? "true" : "false")}\">{Paragraphs(v.Error)}</table:error-message></table:content-validation>");
        return name;
    }

    // ───────────── sparklines ─────────────

    private string Sparklines()
    {
        var sb = new StringBuilder();
        foreach (var g in _s.Sparklines)
        {
            var lines = new StringBuilder();
            foreach (var l in g.Items)
                if (Bare(l.Source, l.Cell.Row, l.Cell.Column) is ['[', .., ']'] source && OdsReference.Parse(source.AsSpan(1, source.Length - 2)) is { } data)
                    lines.Append($"<calcext:sparkline calcext:cell-address=\"{XmlText.Attr($"{_name}.{OdsFormulaWriter.Cell(l.Cell.Row, l.Cell.Column)}")}\" calcext:data-range=\"{XmlText.Attr(OdsFormulaWriter.Address(data.Sheet ?? _s.Name, new CellRange(data.Bounds.Row1, data.Bounds.Column1, data.Bounds.Row2, data.Bounds.Column2)))}\"/>");
                else _book.Losses.Add(LossKind.Sparklines);
            if (lines.Length == 0) continue;
            string Flag(string name, bool on) => on ? $" calcext:{name}=\"true\"" : "";
            string C(string name, SheetColor c) => c.IsSet ? $" calcext:color-{name}=\"{Color(c, Rgba.Black)}\"" : "";
            sb.Append($"<calcext:sparkline-group calcext:id=\"{Guid.NewGuid().ToString("B").ToUpperInvariant()}\" calcext:type=\"{g.Kind switch { SparklineKind.Column => "column", SparklineKind.WinLoss => "stacked", _ => "line" }}\" calcext:line-width=\"{OdfUnits.Pt(g.LineWeight)}\" calcext:display-empty-cells-as=\"{g.EmptyCells}\"")
                .Append(Flag("markers", g.Markers)).Append(Flag("high", g.High)).Append(Flag("low", g.Low)).Append(Flag("first", g.First)).Append(Flag("last", g.Last)).Append(Flag("negative", g.Negative)).Append(Flag("display-x-axis", g.ShowAxis)).Append(Flag("right-to-left", g.RightToLeft))
                .Append($" calcext:min-axis-type=\"{g.MinAxis}\" calcext:max-axis-type=\"{g.MaxAxis}\"").Append(g.ManualMin is { } min ? $" calcext:manual-min=\"{N(min)}\"" : "").Append(g.ManualMax is { } max ? $" calcext:manual-max=\"{N(max)}\"" : "")
                .Append(C("series", g.Color)).Append(C("negative", g.NegativeColor)).Append(C("axis", g.AxisColor)).Append(C("markers", g.MarkerColor)).Append(C("first", g.FirstColor)).Append(C("last", g.LastColor)).Append(C("high", g.HighColor)).Append(C("low", g.LowColor))
                .Append($"><calcext:sparklines>{lines}</calcext:sparklines></calcext:sparkline-group>");
        }
        return sb.Length == 0 ? "" : $"<calcext:sparkline-groups>{sb}</calcext:sparkline-groups>";
    }
}
