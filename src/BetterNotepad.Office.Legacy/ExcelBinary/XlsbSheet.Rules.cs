using System.Text;
using BetterNotepad.Office.Legacy.Excel;

namespace BetterNotepad.Office.Legacy.ExcelBinary;

/// <summary>Conditional formats, checks of what is typed and sparklines, those of Excel 2007 and those of 2010 with their own element names.</summary>
internal sealed partial class XlsbSheet
{
    private static readonly string[] CellOperators = ["", "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];
    private static readonly string[] CheckOperators = ["", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];
    private static readonly string[] CheckTypes = ["", "whole", "decimal", "list", "date", "time", "textLength", "custom"];
    private static readonly string[] Limits = ["", "num", "min", "max", "percent", "percentile", "", "formula", "autoMin", "autoMax"];
    private static readonly string[] TextRules = ["containsText", "notContainsText", "beginsWith", "endsWith"];
    private static readonly string[] Periods = ["today", "tomorrow", "yesterday", "last7Days", "lastMonth", "nextMonth", "thisWeek", "nextWeek", "lastWeek", "thisMonth"];

    private readonly StringBuilder _newConditions = new(), _newChecks = new(), _sparklines = new();
    private readonly List<string> _checks = [];
    private int _newCheckCount;

    /// <summary>What records of Excel 2010 have in front: the cells they are for and their formulas.</summary>
    private readonly record struct NewHead(string Cells, BrtArea First, XlsbFormula.Place[] Formulas);

    private NewHead ReadNewHead()
    {
        var flags = _r.I32();
        var cells = new StringBuilder();
        BrtArea first = default;
        var formulas = new List<XlsbFormula.Place>();
        if ((flags & 1) != 0)
            for (var n = _r.I32(); n > 0; n--) _r.Skip(20); // single areas, which none of the records read here has
        if ((flags & 2) != 0)
            for (int n = _r.I32(), i = 0; i < n; i++)
            {
                _r.Skip(4);
                var list = BrtArea.List(_r, out var a);
                if (i == 0) first = a;
                cells.Append(cells.Length > 0 && list.Length > 0 ? " " : "").Append(list);
            }
        if ((flags & 4) != 0)
            for (var n = _r.I32(); n > 0; n--)
            {
                _r.Skip(4);
                formulas.Add(XlsbFormula.Place.ReadNew(_r));
            }
        if ((flags & 8) != 0) _r.Skip(_r.U16() * 2);
        return new NewHead(cells.ToString(), first, [.. formulas]);
    }

    /// <summary>The upper left corner of all areas: formulas of rules and checks are stored as distances from it.</summary>
    private static (int Row, int Column) Corner(string cells)
    {
        int row = int.MaxValue, column = int.MaxValue;
        foreach (var area in cells.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            var letters = 0;
            var i = 0;
            for (; i < area.Length && char.IsAsciiLetterUpper(area[i]); i++) letters = letters * 26 + area[i] - 'A' + 1;
            var number = 0;
            for (; i < area.Length && char.IsAsciiDigit(area[i]); i++) number = number * 10 + area[i] - '0';
            (row, column) = (Math.Min(row, number - 1), Math.Min(column, letters - 1));
        }
        return row == int.MaxValue ? (0, 0) : (row, column);
    }

    // ───────────── conditional formats ─────────────

    private void Conditions(bool isNew)
    {
        var head = isNew ? ReadNewHead() : default;
        _r.Skip(4);
        var pivot = _r.I32() != 0;
        var cells = isNew ? head.Cells : BrtArea.List(_r);
        var corner = Corner(cells);
        var rules = new StringBuilder();
        var end = isNew ? Brt.EndConditionalFormatting14 : Brt.EndConditionalFormatting;
        while (_r.Next() && _r.Type != end)
            if (_r.Type == (isNew ? Brt.BeginCfRule14 : Brt.BeginCfRule)) rules.Append(Rule(isNew, corner));
        if (cells.Length == 0 || rules.Length == 0) return;
        if (isNew) _newConditions.Append($"<x14:conditionalFormatting{(pivot ? " pivot=\"1\"" : "")}>{rules}<xm:sqref>{cells}</xm:sqref></x14:conditionalFormatting>");
        else At(Slot.Conditions).Append($"<conditionalFormatting{(pivot ? " pivot=\"1\"" : "")} sqref=\"{cells}\">{rules}</conditionalFormatting>");
    }

    private string? RuleFormula(XlsbFormula.Place place, (int Row, int Column) corner) => _formula.ToText(_r.Data, place, corner.Row, corner.Column);

    /// <summary>One rule with everything in it, up to the record that closes it.</summary>
    private string Rule(bool isNew, (int Row, int Column) corner)
    {
        var x = isNew ? "x14:" : "";
        var head = isNew ? ReadNewHead() : default;
        int kind = _r.I32(), template = _r.I32(), format = _r.I32(), priority = _r.I32(), parameter = _r.I32();
        _r.Skip(8);
        var flags = _r.U16();
        int[] lengths = [_r.I32(), _r.I32(), _r.I32()];
        var text = _r.TextOrNull();
        var formulas = new List<string?>();
        var id = "";
        if (isNew)
        {
            foreach (var place in head.Formulas) formulas.Add(RuleFormula(place, corner));
            if (_r.Left >= 16) id = $" id=\"{_r.Guid().ToString("B").ToUpperInvariant()}\"";
        }
        else
            foreach (var length in lengths)
                if (length > 0) formulas.Add(RuleFormula(XlsbFormula.Place.Read(_r), corner));

        var type = "";
        switch (kind)
        {
            case 1: type = $" type=\"cellIs\" operator=\"{(CellOperators.ElementAtOrDefault(parameter) is { Length: > 0 } sign ? sign : "equal")}\""; break;
            case 2:
                type = template switch
                {
                    7 => " type=\"uniqueValues\"",
                    8 when parameter is >= 0 and < 4 => $" type=\"{TextRules[parameter]}\" operator=\"{(parameter == 1 ? "notContains" : TextRules[parameter])}\"{(text is null ? "" : $" text=\"{XlsXml.Attr(text)}\"")}",
                    9 => " type=\"containsBlanks\"",
                    10 => " type=\"notContainsBlanks\"",
                    11 => " type=\"containsErrors\"",
                    12 => " type=\"notContainsErrors\"",
                    >= 15 and < 25 => $" type=\"timePeriod\" timePeriod=\"{Periods[template - 15]}\"",
                    25 or 26 or 29 or 30 => $" type=\"aboveAverage\"{((flags & 4) == 0 ? " aboveAverage=\"0\"" : "")}{(template >= 29 ? " equalAverage=\"1\"" : "")}{(parameter is > 0 and < 10 ? $" stdDev=\"{parameter}\"" : "")}",
                    27 => " type=\"duplicateValues\"",
                    _ => " type=\"expression\"",
                };
                break;
            case 3: type = " type=\"colorScale\""; break;
            case 4: type = " type=\"dataBar\""; break;
            case 5: type = $" type=\"top10\"{((flags & 16) != 0 ? " percent=\"1\"" : "")}{((flags & 8) != 0 ? " bottom=\"1\"" : "")} rank=\"{parameter}\""; break;
            case 6: type = " type=\"iconSet\""; break;
        }
        // a formula that cannot be written takes its rule with it
        var usable = type.Length > 0 && !formulas.Contains(null);

        var body = new StringBuilder(string.Concat(formulas.Select(f => isNew ? $"<xm:f>{XlsXml.Text(f ?? "")}</xm:f>" : $"<formula>{XlsXml.Text(f ?? "")}</formula>")));
        var (values, colors, icons, close, look, extension) = (new List<string>(), new List<string>(), new StringBuilder(), "", "", "");
        (int Flags, int Axis) bar = default;
        while (_r.Next() && _r.Type != (isNew ? Brt.EndCfRule14 : Brt.EndCfRule))
        {
            switch (_r.Type)
            {
                case Brt.BeginColorScale or Brt.BeginColorScale14: Open("colorScale", ""); break;
                case Brt.BeginDatabar:
                    int shortest = _r.U8(), longest = _r.U8(), value = _r.U8();
                    Open("dataBar", (shortest != 10 ? $" minLength=\"{shortest}\"" : "") + (longest != 90 ? $" maxLength=\"{longest}\"" : "") + (value == 0 ? " showValue=\"0\"" : ""));
                    break;
                case Brt.BeginDatabar14:
                    _r.Skip(4);
                    (shortest, longest, value) = (_r.U8(), _r.U8(), _r.U8());
                    int direction = _r.U8(), axis = _r.U8(), what = _r.U16();
                    bar = (what, axis);
                    Open("dataBar", (shortest != 10 ? $" minLength=\"{shortest}\"" : "") + (longest != 90 ? $" maxLength=\"{longest}\"" : "") + (value == 0 ? " showValue=\"0\"" : "")
                        + ((what & 1) != 0 ? " border=\"1\"" : "") + ((what & 2) == 0 ? " gradient=\"0\"" : "") + (direction is 1 or 2 ? direction == 1 ? " direction=\"leftToRight\"" : " direction=\"rightToLeft\"" : "")
                        + ((what & 4) == 0 ? " negativeBarColorSameAsPositive=\"1\"" : "") + ((what & 8) != 0 ? " negativeBarBorderColorSameAsPositive=\"0\"" : "") + (axis is 1 or 2 ? axis == 1 ? " axisPosition=\"middle\"" : " axisPosition=\"none\"" : ""));
                    break;
                case Brt.BeginIconSet or Brt.BeginIconSet14:
                    if (isNew) _r.Skip(4);
                    int set = _r.I32(), display = _r.U16();
                    if ((uint)set >= (isNew ? 20u : 17u)) usable = false;
                    else Open("iconSet", $" iconSet=\"{XlsbFilter.IconSets[set]}\"" + ((display & 2) != 0 ? " showValue=\"0\"" : "") + ((display & 4) != 0 ? " reverse=\"1\"" : "") + (isNew && (display & 1) != 0 ? " custom=\"1\"" : ""));
                    break;
                case Brt.Cfvo or Brt.Cfvo14:
                    if (Limit(isNew, corner, kind == 6) is { } limit) values.Add(limit);
                    else usable = false;
                    break;
                case Brt.Color or Brt.Color14:
                    if (isNew) _r.Skip(4);
                    colors.Add(XlsbStyles.Color(_r) ?? "auto=\"1\"");
                    break;
                case Brt.CfIcon:
                    _r.Skip(4);
                    int of = _r.I32(), number = _r.I32();
                    icons.Append($"<x14:cfIcon iconSet=\"{((uint)of < 20u ? XlsbFilter.IconSets[of] : "NoIcons")}\" iconId=\"{Math.Max(0, number)}\"/>");
                    break;
                case Brt.Dxf when isNew:
                    _r.Skip(4);
                    look = $"<x14:dxf>{XlsbStyles.Diff(_r)}</x14:dxf>";
                    break;
                case Brt.CfRuleExt when !isNew:
                    _r.Skip(4);
                    extension = $"<extLst><ext uri=\"{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}\" xmlns:x14=\"{Ns14}\"><x14:id>{_r.Guid().ToString("B").ToUpperInvariant()}</x14:id></ext></extLst>";
                    break;
            }
        }
        if (!usable || (kind is 3 or 4 or 6 && close.Length == 0)) return "";
        body.AppendJoin("", values);
        if (kind == 4 && isNew) body.Append(BarColors(colors, bar.Flags, bar.Axis));
        else body.AppendJoin("", colors.Select(c => $"<{x}color {c}/>"));
        body.Append(icons).Append(close).Append(look).Append(extension);
        return $"<{x}cfRule{type}{(format >= 0 && !isNew ? $" dxfId=\"{format}\"" : "")}{(priority > 0 || !isNew ? $" priority=\"{priority}\"" : "")}{((flags & 2) != 0 ? " stopIfTrue=\"1\"" : "")}{id}>{body}</{x}cfRule>";

        void Open(string name, string attributes)
        {
            body.Append($"<{x}{name}{attributes}>");
            close = $"</{x}{name}>";
        }
    }

    /// <summary>The colors of a newer bar stand in a fixed order, and only those its flags ask for.</summary>
    private static string BarColors(List<string> colors, int flags, int axis)
    {
        var names = new List<string>();
        if ((flags & 1) != 0) names.Add("borderColor");
        if ((flags & 4) != 0) names.Add("negativeFillColor");
        if ((flags & 1) != 0 && (flags & 8) != 0) names.Add("negativeBorderColor");
        if (axis != 2) names.Add("axisColor");
        // its own fill color is there only when no older rule has it
        if (colors.Count > names.Count) names.Insert(0, "fillColor");
        return string.Concat(names.Zip(colors, static (n, c) => $"<x14:{n} {c}/>"));
    }

    /// <summary>A limit of a scale, a bar or a set of icons; null when its formula cannot be written.</summary>
    private string? Limit(bool isNew, (int Row, int Column) corner, bool ofIcons)
    {
        var head = isNew ? ReadNewHead() : default;
        var kind = _r.I32();
        var number = _r.F64();
        _r.Skip(4);
        var orEqual = _r.I32() != 0;
        var length = _r.I32();
        string? value = null;
        if (isNew && head.Formulas.Length > 0) value = RuleFormula(head.Formulas[0], corner) ?? "";
        else if (!isNew && length > 0) value = RuleFormula(XlsbFormula.Place.Read(_r), corner) ?? "";
        if (value is { Length: 0 } || Limits.ElementAtOrDefault(kind) is not { Length: > 0 } name) return null;
        if (value is null && kind is 1 or 4 or 5) value = XlsXml.Number(number);
        var attributes = $" type=\"{name}\"{(orEqual || !ofIcons ? "" : " gte=\"0\"")}";
        return isNew ? $"<x14:cfvo{attributes}{(value is null ? "/>" : $"><xm:f>{XlsXml.Text(value)}</xm:f></x14:cfvo>")}" : $"<cfvo{attributes}{(value is null ? "" : $" val=\"{XlsXml.Attr(value)}\"")}/>";
    }

    // ───────────── checks of input ─────────────

    private void Check(bool isNew)
    {
        var x = isNew ? "x14:" : "";
        var head = isNew ? ReadNewHead() : default;
        var flags = _r.I32();
        var cells = isNew ? head.Cells : BrtArea.List(_r);
        if (cells.Length == 0) return;
        string? errorTitle = _r.TextOrNull(), error = _r.TextOrNull(), promptTitle = _r.TextOrNull(), prompt = _r.TextOrNull();
        var corner = Corner(cells);
        XlsbFormula.Place[] places = isNew ? [head.Formulas.ElementAtOrDefault(0), head.Formulas.ElementAtOrDefault(1)] : [XlsbFormula.Place.Read(_r), XlsbFormula.Place.Read(_r)];
        var formulas = places.Select(p => p.IsEmpty ? null : RuleFormula(p, corner)).ToArray();
        var type = CheckTypes.ElementAtOrDefault(flags & 15) ?? "";
        if (type.Length > 0 && formulas[0] is null) return;
        var sb = new StringBuilder($"<{x}dataValidation");
        if (type.Length > 0) sb.Append($" type=\"{type}\"");
        if ((flags >> 4 & 7) is 1 or 2) sb.Append((flags >> 4 & 7) == 1 ? " errorStyle=\"warning\"" : " errorStyle=\"information\"");
        if ((flags >> 10 & 0xFF) is > 0 and < 12 and var ime) sb.Append($" imeMode=\"{new[] { "", "on", "off", "disabled", "hiragana", "fullKatakana", "halfKatakana", "fullAlpha", "halfAlpha", "fullHangul", "halfHangul", "" }[ime]}\"".Replace(" imeMode=\"\"", ""));
        if (CheckOperators.ElementAtOrDefault(flags >> 20 & 15) is { Length: > 0 } sign && type is not ("list" or "custom" or "")) sb.Append($" operator=\"{sign}\"");
        if ((flags & 0x100) != 0) sb.Append(" allowBlank=\"1\"");
        if ((flags & 0x200) != 0) sb.Append(" showDropDown=\"1\"");
        if ((flags & 0x40000) != 0) sb.Append(" showInputMessage=\"1\"");
        if ((flags & 0x80000) != 0) sb.Append(" showErrorMessage=\"1\"");
        foreach (var (name, text) in new[] { ("errorTitle", errorTitle), ("error", error), ("promptTitle", promptTitle), ("prompt", prompt) })
            if (text is { Length: > 0 }) sb.Append($" {name}=\"{XlsXml.Attr(text)}\"");
        if (!isNew) sb.Append($" sqref=\"{cells}\"");
        sb.Append('>');
        for (var i = 0; i < 2; i++)
            if (formulas[i] is { } f && type.Length > 0) sb.Append(isNew ? $"<x14:formula{i + 1}><xm:f>{XlsXml.Text(f)}</xm:f></x14:formula{i + 1}>" : $"<formula{i + 1}>{XlsXml.Text(f)}</formula{i + 1}>");
        if (isNew) sb.Append($"<xm:sqref>{cells}</xm:sqref>");
        sb.Append($"</{x}dataValidation>");
        if (isNew)
        {
            _newChecks.Append(sb);
            _newCheckCount++;
        }
        else _checks.Add(sb.ToString());
    }

    // ───────────── charts in cells ─────────────

    private void SparklineGroup()
    {
        var dates = ReadNewHead();
        var flags = _r.U16();
        string[] names = ["colorSeries", "colorNegative", "colorAxis", "colorMarkers", "colorFirst", "colorLast", "colorHigh", "colorLow"];
        var colors = string.Concat(names.Select(n => XlsbStyles.Color(_r) is { } c ? $"<x14:{n} {c}/>" : ""));
        double max = _r.F64(), min = _r.F64(), weight = _r.F64();
        var kind = _r.I32();
        var sb = new StringBuilder("<x14:sparklineGroup");
        if ((flags & 0x1800) != 0x1800)
        {
            if ((flags & 0x2800) == 0) sb.Append($" manualMax=\"{XlsXml.Number(max)}\"");
            if ((flags & 0x5000) == 0) sb.Append($" manualMin=\"{XlsXml.Number(min)}\"");
        }
        if (weight != 0.75) sb.Append($" lineWeight=\"{XlsXml.Number(weight)}\"");
        if (kind is 1 or 2) sb.Append(kind == 1 ? " type=\"column\"" : " type=\"stacked\"");
        if ((flags & 1) != 0) sb.Append(" dateAxis=\"1\"");
        if ((flags >> 1 & 3) is 1 or 2) sb.Append((flags >> 1 & 3) == 1 ? " displayEmptyCellsAs=\"gap\"" : " displayEmptyCellsAs=\"span\"");
        (int Bit, string Name)[] parts = [(3, "markers"), (4, "high"), (5, "low"), (6, "first"), (7, "last"), (8, "negative"), (9, "displayXAxis"), (10, "displayHidden")];
        foreach (var (bit, name) in parts)
            if ((flags >> bit & 1) != 0) sb.Append($" {name}=\"1\"");
        if ((flags & 0x1000) == 0) sb.Append((flags & 0x4000) != 0 ? " minAxisType=\"group\"" : " minAxisType=\"custom\"");
        if ((flags & 0x800) == 0) sb.Append((flags & 0x2000) != 0 ? " maxAxisType=\"group\"" : " maxAxisType=\"custom\"");
        if ((flags & 0x8000) != 0) sb.Append(" rightToLeft=\"1\"");
        sb.Append('>').Append(colors);
        if (dates.Formulas.Length > 0 && _formula.ToText(_r.Data, dates.Formulas[0]) is { } axis) sb.Append($"<xm:f>{XlsXml.Text(axis)}</xm:f>");
        sb.Append("<x14:sparklines>");
        var any = false;
        while (_r.Next() && _r.Type != Brt.EndSparklineGroup)
        {
            if (_r.Type != Brt.Sparkline) continue;
            var one = ReadNewHead();
            if (one.Cells.Length == 0) continue;
            any = true;
            var source = one.Formulas.Length > 0 ? _formula.ToText(_r.Data, one.Formulas[0], one.First.Row1, one.First.Column1) : null;
            sb.Append($"<x14:sparkline>{(source is null ? "" : $"<xm:f>{XlsXml.Text(source)}</xm:f>")}<xm:sqref>{one.Cells}</xm:sqref></x14:sparkline>");
        }
        if (any) _sparklines.Append(sb).Append("</x14:sparklines></x14:sparklineGroup>");
    }

    // ───────────── the end of the part ─────────────

    private void FinishRules()
    {
        if (_checks.Count > 0) At(Slot.Validations).Append($"<dataValidations count=\"{_checks.Count}\">").AppendJoin("", _checks).Append("</dataValidations>");
        var more = new StringBuilder();
        const string names = "xmlns:x14=\"" + Ns14 + "\" xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"";
        if (_newConditions.Length > 0) more.Append($"<ext uri=\"{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}\" {names}><x14:conditionalFormattings>{_newConditions}</x14:conditionalFormattings></ext>");
        if (_newCheckCount > 0) more.Append($"<ext uri=\"{{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}}\" {names}><x14:dataValidations count=\"{_newCheckCount}\">{_newChecks}</x14:dataValidations></ext>");
        if (_sparklines.Length > 0) more.Append($"<ext uri=\"{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}\" {names}><x14:sparklineGroups>{_sparklines}</x14:sparklineGroups></ext>");
        if (_slicers.Length > 0) more.Append($"<ext uri=\"{{A8765BA9-456A-4dab-B4F3-ACF838C121DE}}\" {names}><x14:slicerList>{_slicers}</x14:slicerList></ext>");
        if (_tableSlicers.Length > 0) more.Append($"<ext uri=\"{{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}}\" {names}><x14:slicerList xmlns:x14=\"{Ns14}\">{_tableSlicers}</x14:slicerList></ext>");
        if (_timelines.Length > 0) more.Append($"<ext uri=\"{{7E03D99C-DC04-49d9-9315-930204A7B6E9}}\" xmlns:x15=\"{Ns15}\"><x15:timelineRefs>{_timelines}</x15:timelineRefs></ext>");
        if (more.Length > 0) At(Slot.Extensions).Append("<extLst>").Append(more).Append("</extLst>");
        FinishPage();
    }
}
