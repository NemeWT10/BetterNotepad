using System.Globalization;
using System.Text;

namespace BetterNotepad.Office.Legacy.Excel;

/// <summary>What a sheet carries besides its cells: page setup, protection, filter, conditional formats, checks of what is typed.</summary>
internal sealed partial class XlsSheet
{
    private static readonly string[] CellOperators = ["", "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];

    private static readonly string[] IconSets =
        ["3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters"];

    /// <summary>One rule: the attributes are finished except for what a newer record may change later.</summary>
    private sealed class Rule
    {
        public string Type = "", Body = "";
        public int? Format;
        public int Priority;
        public bool Stop = true;
    }

    private sealed class Condition
    {
        public string Cells = "";
        public int Row, Column, Id = -1;
        public readonly List<Rule> Rules = [];
    }

    private readonly double[] _margins = [0.7, 0.7, 0.75, 0.75];
    private readonly List<int> _rowBreaks = [], _columnBreaks = [];
    private readonly List<Condition> _conditions = [];
    private readonly List<string> _validations = [];
    private readonly SortedDictionary<int, string> _filters = [];
    private string _header = "", _footer = "";
    private string[]? _moreHeaders;
    private int _headerFlags = 0x0C;
    private bool _hasArrows, _printGrid, _printHeadings, _centerX, _centerY;
    private BiffRecord? _setup;
    private bool _protected, _protectObjects, _protectScenarios;
    private int _password;
    private uint? _allowed;
    private Condition? _condition;

    public List<XlsTable> Tables { get; } = [];

    private void ReadSettings(BiffRecord record, BiffReader r, int index)
    {
        switch (record.Type)
        {
            case Biff.LeftMargin or Biff.RightMargin or Biff.TopMargin or Biff.BottomMargin:
                if (r.F64() is >= 0 and < 50 and var margin) _margins[record.Type - Biff.LeftMargin] = margin;
                break;
            case Biff.Header when record.Length > 0: _header = r.LongText(); break;
            case Biff.Footer when record.Length > 0: _footer = r.LongText(); break;
            case Biff.HeaderFooter: ReadMoreHeaders(r); break;
            case Biff.HCenter: _centerX = r.U16() != 0; break;
            case Biff.VCenter: _centerY = r.U16() != 0; break;
            case Biff.PrintGrid: _printGrid = r.U16() != 0; break;
            case Biff.PrintHeadings: _printHeadings = r.U16() != 0; break;
            case Biff.Setup: _setup = record; break;
            case Biff.HorizontalBreaks or Biff.VerticalBreaks:
                for (var n = r.U16(); n > 0; n--)
                {
                    (record.Type == Biff.HorizontalBreaks ? _rowBreaks : _columnBreaks).Add(r.U16());
                    r.Skip(4);
                }
                break;
            case Biff.Protect: _protected = r.U16() != 0; break;
            case Biff.ObjProtect: _protectObjects = r.U16() != 0; break;
            case Biff.ScenProtect: _protectScenarios = r.U16() != 0; break;
            case Biff.Password: _password = r.U16(); break;
            case Biff.FeatHeader when record.Length >= 23:
                r.Skip(12);
                if (r.U16() != 2) break; // protection
                r.Skip(1 + 4);
                _allowed = r.U32();
                break;
            case Biff.AutoFilterInfo: _hasArrows = r.U16() > 0; break;
            case Biff.AutoFilter: ReadFilter(r); break;
            case Biff.AutoFilter12: ReadFilter12(r, index); break;
            case Biff.CondFmt: ReadCondition(r); break;
            case Biff.CondFmt12:
                r.Skip(12);
                ReadCondition(r);
                break;
            case Biff.Cf: ReadRule(r); break;
            case Biff.Cf12:
                if (_condition is { } c && ReadRule12(r, c) is { } rule) c.Rules.Add(rule);
                break;
            case Biff.CfEx: ReadRuleExtra(r); break;
            case Biff.Dv: ReadValidation(r); break;
            case Biff.Feature11 or Biff.Feature12:
                if (XlsTable.Read(_book, r) is { } table) Tables.Add(table);
                break;
            case Biff.List12: XlsTable.ReadMore(r, Tables); break;
        }
    }

    // ───────────── page ─────────────

    private void ReadMoreHeaders(BiffReader r)
    {
        r.Skip(12);
        // views of the sheet have headers of their own, named by an identifier
        if (r.Guid() != Guid.Empty) return;
        _headerFlags = r.U16();
        int[] lengths = [r.U16(), r.U16(), r.U16(), r.U16()];
        _moreHeaders = [.. lengths.Select(n => n > 0 ? r.LongText() : "")];
    }

    private void WritePage(StreamWriter w)
    {
        if (_printGrid || _printHeadings || _centerX || _centerY)
            w.Write($"<printOptions{(_centerX ? " horizontalCentered=\"1\"" : "")}{(_centerY ? " verticalCentered=\"1\"" : "")}{(_printHeadings ? " headings=\"1\"" : "")}{(_printGrid ? " gridLines=\"1\"" : "")}/>");
        double headerMargin = 0.3, footerMargin = 0.3;
        var setup = "";
        if (_setup is { } record)
        {
            var r = _book.Reader(record);
            int paper = r.U16(), scale = r.U16(), first = r.I16(), wide = r.U16(), tall = r.U16(), flags = r.U16(), dpi = r.U16(), dpiY = r.U16();
            (headerMargin, footerMargin) = (r.F64(), r.F64());
            int copies = r.U16();
            var sb = new StringBuilder();
            var printer = (flags & 0x04) == 0; // otherwise these fields were never set
            if (printer && paper is > 0 and < 256) sb.Append($" paperSize=\"{paper}\"");
            if (printer && scale is >= 10 and <= 400 and not 100) sb.Append($" scale=\"{scale}\"");
            if ((flags & 0x80) != 0) sb.Append($" firstPageNumber=\"{Math.Max(0, first)}\"");
            if (wide != 1) sb.Append($" fitToWidth=\"{wide}\"");
            if (tall != 1) sb.Append($" fitToHeight=\"{tall}\"");
            if ((flags & 0x01) != 0) sb.Append(" pageOrder=\"overThenDown\"");
            if (printer && (flags & 0x40) == 0) sb.Append((flags & 0x02) != 0 ? " orientation=\"portrait\"" : " orientation=\"landscape\"");
            if ((flags & 0x08) != 0) sb.Append(" blackAndWhite=\"1\"");
            if ((flags & 0x10) != 0) sb.Append(" draft=\"1\"");
            if ((flags & 0x20) != 0) sb.Append((flags & 0x200) != 0 ? " cellComments=\"atEnd\"" : " cellComments=\"asDisplayed\"");
            if ((flags & 0x80) != 0) sb.Append(" useFirstPageNumber=\"1\"");
            if ((flags >> 10 & 3) is > 0 and var errors) sb.Append($" errors=\"{(errors == 1 ? "blank" : errors == 2 ? "dash" : "NA")}\"");
            if (printer && dpi is > 0 and < 32768 and not 600) sb.Append($" horizontalDpi=\"{dpi}\"");
            if (printer && dpiY is > 0 and < 32768 and not 600) sb.Append($" verticalDpi=\"{dpiY}\"");
            if (printer && copies is > 1 and < 32768) sb.Append($" copies=\"{copies}\"");
            if (sb.Length > 0) setup = $"<pageSetup{sb}/>";
        }
        static double Fine(double d) => d is >= 0 and < 50 ? d : 0.3;
        w.Write($"<pageMargins left=\"{XlsXml.Double(_margins[0])}\" right=\"{XlsXml.Double(_margins[1])}\" top=\"{XlsXml.Double(_margins[2])}\" bottom=\"{XlsXml.Double(_margins[3])}\"");
        w.Write($" header=\"{XlsXml.Double(Fine(headerMargin))}\" footer=\"{XlsXml.Double(Fine(footerMargin))}\"/>");
        w.Write(setup);

        string[] texts = [_header, _footer, .. _moreHeaders ?? ["", "", "", ""]];
        if (texts.Any(t => t.Length > 0) || (_moreHeaders is not null && (_headerFlags & 0x0F) != 0x0C))
        {
            var attributes = ((_headerFlags & 1) != 0 ? " differentOddEven=\"1\"" : "") + ((_headerFlags & 2) != 0 ? " differentFirst=\"1\"" : "")
                + ((_headerFlags & 4) == 0 ? " scaleWithDoc=\"0\"" : "") + ((_headerFlags & 8) == 0 ? " alignWithMargins=\"0\"" : "");
            string[] names = ["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"];
            w.Write($"<headerFooter{attributes}>");
            for (var i = 0; i < names.Length; i++)
                if (texts[i].Length > 0) w.Write($"<{names[i]}{XlsXml.Space(texts[i])}>{XlsXml.Text(texts[i])}</{names[i]}>");
            w.Write("</headerFooter>");
        }
        Breaks(w, "rowBreaks", _rowBreaks, XlsXml.NewLastColumn);
        Breaks(w, "colBreaks", _columnBreaks, XlsXml.NewLastRow);
    }

    private static void Breaks(StreamWriter w, string name, List<int> breaks, int max)
    {
        if (breaks.Count == 0) return;
        w.Write($"<{name} count=\"{breaks.Count}\" manualBreakCount=\"{breaks.Count}\">");
        foreach (var b in breaks.Order()) w.Write($"<brk id=\"{b}\" max=\"{max}\" man=\"1\"/>");
        w.Write($"</{name}>");
    }

    private void WriteProtection(StreamWriter w)
    {
        if (!_protected) return;
        var sb = new StringBuilder("<sheetProtection");
        if (_password != 0) sb.Append($" password=\"{_password:X4}\"");
        sb.Append(" sheet=\"1\"");
        var allowed = _allowed ?? 0x4400; // files from before Excel XP allow selecting, nothing else
        if (_protectObjects) sb.Append(" objects=\"1\"");
        if (_protectScenarios) sb.Append(" scenarios=\"1\"");
        (int Bit, string Name, bool Normal)[] rights =
        [
            (2, "formatCells", false), (3, "formatColumns", false), (4, "formatRows", false), (5, "insertColumns", false), (6, "insertRows", false), (7, "insertHyperlinks", false),
            (8, "deleteColumns", false), (9, "deleteRows", false), (10, "selectLockedCells", true), (11, "sort", false), (12, "autoFilter", false), (13, "pivotTables", false), (14, "selectUnlockedCells", true),
        ];
        // the attribute says "locked", the bit says "allowed"
        foreach (var (bit, name, normal) in rights)
            if ((allowed >> bit & 1) != 0 != normal) sb.Append($" {name}=\"{(normal ? 1 : 0)}\"");
        w.Write(sb.Append("/>"));
    }

    // ───────────── filter ─────────────

    private bool HasFilter => _filters.Count > 0;

    private void ReadFilter(BiffReader r)
    {
        int column = r.U16(), flags = r.U16();
        if ((flags & 0x10) != 0)
        {
            _filters[column] = $"<top10{((flags & 0x20) == 0 ? " top=\"0\"" : "")}{((flags & 0x40) != 0 ? " percent=\"1\"" : "")} val=\"{flags >> 7}\"/>";
            return;
        }
        var first = Operand(r);
        var second = Operand(r);
        string Value((int Kind, int Sign, string Value, int Length) o) => o.Kind == 6 ? r.Characters(o.Length, (r.U8() & 1) != 0) : o.Value;
        var a = Value(first);
        var b = Value(second);
        if (first.Kind == 0x0C)
        {
            _filters[column] = "<filters blank=\"1\"/>";
            return;
        }
        if (first.Kind == 0x0E)
        {
            _filters[column] = "<customFilters><customFilter operator=\"notEqual\" val=\" \"/></customFilters>";
            return;
        }
        var simple = (first.Kind == 0 || (flags & 4) != 0 || (first.Sign == 2 && !a.Contains('*') && !a.Contains('?')))
            && (second.Kind == 0 || ((flags & 8) != 0 || second.Sign == 2 && !b.Contains('*') && !b.Contains('?')) && (flags & 3) == 1);
        var sb = new StringBuilder();
        if (simple)
        {
            if (first.Kind != 0) sb.Append($"<filter val=\"{XlsXml.Attr(a)}\"/>");
            if (second.Kind != 0) sb.Append($"<filter val=\"{XlsXml.Attr(b)}\"/>");
            _filters[column] = $"<filters>{sb}</filters>";
            return;
        }
        foreach (var (kind, sign, text) in new[] { (first.Kind, first.Sign, a), (second.Kind, second.Sign, b) })
        {
            if (kind == 0) continue;
            var name = sign switch { 1 => "lessThan", 3 => "lessThanOrEqual", 4 => "greaterThan", 5 => "notEqual", 6 => "greaterThanOrEqual", _ => "" };
            sb.Append($"<customFilter{(name.Length > 0 ? $" operator=\"{name}\"" : "")} val=\"{XlsXml.Attr(text)}\"/>");
        }
        _filters[column] = $"<customFilters{((flags & 3) == 0 && second.Kind != 0 ? " and=\"1\"" : "")}>{sb}</customFilters>";
    }

    /// <summary>One side of a comparison; for a text its length, the letters come later.</summary>
    private static (int Kind, int Sign, string Value, int Length) Operand(BiffReader r)
    {
        int kind = r.U8(), sign = r.U8();
        switch (kind)
        {
            case 2:
                var rk = Rk(r.U32());
                r.Skip(4);
                return (kind, sign, XlsXml.Number(rk), 0);
            case 4: return (kind, sign, XlsXml.Number(r.F64()), 0);
            case 6:
                r.Skip(4);
                var length = r.U8();
                r.Skip(3);
                return (kind, sign, "", length);
            case 8:
                int value = r.U8(), error = r.U8();
                r.Skip(6);
                return (kind, sign, error != 0 ? XlsXml.Error(value) : value != 0 ? "1" : "0", 0);
            default:
                r.Skip(8);
                return (kind is 0x0C or 0x0E ? kind : 0, sign, "", 0);
        }
    }

    /// <summary>What newer versions filter by: several values, colors, periods of time.</summary>
    private void ReadFilter12(BiffReader r, int index)
    {
        r.Skip(12);
        var column = r.U16();
        r.Skip(4);
        uint kind = r.U32(), special = r.U32(), values = r.U32(), dates = r.U32();
        // filters of the sheet and of its tables stand in the same records
        var ofSheet = (r.U16() & 8) != 0;
        r.Skip(4);
        var id = r.I32();
        var filters = ofSheet ? _filters : Tables.Find(t => t.Id == id)?.Filters;
        if (filters is null) return;
        if (kind == 0 && values + dates > 0)
        {
            var list = new StringBuilder();
            var blank = false;
            for (var i = index + 1; i < _records.Count && _records[i].Type == Biff.ContinueFrt12 && values + dates > 0; i++)
            {
                var part = _book.Reader(_records[i]);
                part.Skip(12);
                if (values > 0)
                {
                    values--;
                    var o = Operand(part);
                    if (o.Kind == 0x0C) blank = true;
                    else list.Append($"<filter val=\"{XlsXml.Attr(o.Kind == 6 ? part.Characters(o.Length, (part.U8() & 1) != 0) : o.Value)}\"/>");
                    continue;
                }
                dates--;
                int year = part.U16(), month = part.U16(), day = (int)part.U32(), hour = part.U16(), minute = part.U16(), second = part.U16();
                part.Skip(2 + 4);
                var depth = (int)part.U32();
                string[] names = ["year", "month", "day", "hour", "minute", "second"];
                if (depth is < 0 or > 5) continue;
                int[] numbers = [year, month, day, hour, minute, second];
                list.Append("<dateGroupItem");
                for (var n = 0; n <= depth; n++) list.Append($" {names[n]}=\"{numbers[n]}\"");
                list.Append($" dateTimeGrouping=\"{names[depth]}\"/>");
            }
            if (list.Length > 0 || blank) filters[column] = $"<filters{(blank ? " blank=\"1\"" : "")}>{list}</filters>";
        }
        else if (kind == 3 && special is >= 1 and <= 0x24)
        {
            string[] names =
            [
                "", "aboveAverage", "belowAverage", "", "", "", "", "", "tomorrow", "today", "yesterday", "nextWeek", "thisWeek", "lastWeek", "nextMonth", "thisMonth", "lastMonth", "nextQuarter", "thisQuarter",
                "lastQuarter", "nextYear", "thisYear", "lastYear", "yearToDate", "Q1", "Q2", "Q3", "Q4", "M1", "M2", "M3", "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12",
            ];
            if (names[special] is { Length: > 0 } name) filters[column] = $"<dynamicFilter type=\"{name}\"/>";
        }
    }

    private void WriteFilter(StreamWriter w, int index)
    {
        // the range is kept as a hidden name of the sheet
        if (_book.Names.FirstOrDefault(n => n is { BuiltIn: true, Text: "_FilterDatabase" } && n.Sheet == index + 1) is not { } name) return;
        if (!_hasArrows && !HasFilter) return;
        if (XlsFormula.ToText(_book, name.Tokens, name.TokenLength) is not { } range) return;
        range = range[(range.LastIndexOf('!') + 1)..].Replace("$", "");
        if (range.Contains('#') || range.Contains('(')) return;
        w.Write($"<autoFilter ref=\"{range}\">");
        foreach (var (column, filter) in _filters) w.Write($"<filterColumn colId=\"{column}\">{filter}</filterColumn>");
        w.Write("</autoFilter>");
    }

    // ───────────── conditional formats ─────────────

    private void ReadCondition(BiffReader r)
    {
        r.Skip(2);
        var id = r.U16() >> 1;
        r.Skip(8);
        var c = new Condition { Id = id };
        (c.Cells, c.Row, c.Column) = Cells(r);
        _condition = c;
        _conditions.Add(c);
    }

    /// <summary>A list of areas and the first cell of it, which formulas are written for.</summary>
    private static (string Cells, int Row, int Column) Cells(BiffReader r)
    {
        var areas = new List<string>();
        int row = int.MaxValue, column = int.MaxValue;
        for (var n = r.U16(); n > 0; n--)
        {
            int r1 = r.U16(), r2 = r.U16(), c1 = r.U16(), c2 = r.U16();
            areas.Add(XlsXml.Area(r1, r2, c1, c2));
            (row, column) = (Math.Min(row, r1), Math.Min(column, c1));
        }
        return areas.Count == 0 ? ("", 0, 0) : (string.Join(' ', areas), row, column);
    }

    private string? Formula(byte[] tokens, Condition c) => tokens.Length == 0 ? null : XlsFormula.ToText(_book, tokens, tokens.Length, c.Row, c.Column);

    private void ReadRule(BiffReader r)
    {
        if (_condition is not { } c) return;
        int type = r.U8(), sign = r.U8(), length1 = r.U16(), length2 = r.U16();
        var rule = new Rule { Format = _book.Styles.ReadDiff(r), Priority = 0 };
        var formulas = new[] { Formula(r.Bytes(length1), c), Formula(r.Bytes(length2), c) };
        // a rule that cannot be written keeps its place, records behind count the rules
        if (formulas[0] is not null)
        {
            rule.Type = type == 1 ? $"type=\"cellIs\" operator=\"{CellOperators.ElementAtOrDefault(sign) ?? "equal"}\"" : "type=\"expression\"";
            rule.Body = string.Concat(formulas.Where(f => f is not null).Select(f => $"<formula>{XlsXml.Text(f!)}</formula>"));
        }
        c.Rules.Add(rule);
    }

    private void ReadRuleExtra(BiffReader r)
    {
        r.Skip(12);
        var isNew = r.U32() != 0;
        var id = r.U16();
        // the rule follows in a record of its own and belongs to these cells
        var c = _conditions.FirstOrDefault(x => x.Id == id);
        _condition = c;
        if (isNew || c is null) return;
        var at = r.U16();
        r.Skip(2);
        var priority = r.U16();
        var flags = r.U8();
        var hasFormat = r.U8() != 0;
        if (at >= c.Rules.Count) return;
        var rule = c.Rules[at];
        (rule.Priority, rule.Stop) = (priority, (flags & 2) != 0);
        if (hasFormat && ReadDiff12(r) is { } format) rule.Format = format;
    }

    private int? ReadDiff12(BiffReader r)
    {
        var size = (int)r.U32();
        if (size > 0) return _book.Styles.ReadDiff(r, size);
        r.Skip(2);
        return null;
    }

    private Rule? ReadRule12(BiffReader r, Condition c)
    {
        r.Skip(12);
        int type = r.U8(), sign = r.U8(), length1 = r.U16(), length2 = r.U16();
        var rule = new Rule { Format = ReadDiff12(r) };
        var formulas = new[] { Formula(r.Bytes(length1), c), Formula(r.Bytes(length2), c) };
        r.Skip(r.U16()); // when the rule is active at all
        rule.Stop = (r.U8() & 2) != 0;
        rule.Priority = r.U16();
        var template = r.U16();
        var parameters = r.Bytes(r.U8());
        switch (type)
        {
            case 1 or 2 when formulas[0] is not null:
                rule.Type = type == 1 ? $"type=\"cellIs\" operator=\"{CellOperators.ElementAtOrDefault(sign) ?? "equal"}\"" : "type=\"expression\"";
                rule.Body = string.Concat(formulas.Where(f => f is not null).Select(f => $"<formula>{XlsXml.Text(f!)}</formula>"));
                return rule;
            case 2 when template is 7 or 0x1B:
                rule.Type = template == 7 ? "type=\"uniqueValues\"" : "type=\"duplicateValues\"";
                return rule;
            case 2 when template is 0x19 or 0x1A or 0x1D or 0x1E:
                var deviations = parameters.Length >= 2 ? parameters[0] | parameters[1] << 8 : 0;
                rule.Type = "type=\"aboveAverage\"" + (template is 0x1A or 0x1E ? " aboveAverage=\"0\"" : "") + (template is 0x1D or 0x1E ? " equalAverage=\"1\"" : "") + (deviations is > 0 and < 10 ? $" stdDev=\"{deviations}\"" : "");
                return rule;
            case 3:
                r.Skip(3);
                int stops = r.U8(), colors = r.U8();
                r.Skip(1);
                var scale = new StringBuilder("<colorScale>");
                for (var i = 0; i < stops; i++)
                {
                    scale.Append(Threshold(r, c));
                    r.Skip(8);
                }
                for (var i = 0; i < colors; i++)
                {
                    r.Skip(8);
                    scale.Append($"<color {RuleColor(r)}/>");
                }
                (rule.Type, rule.Body) = ("type=\"colorScale\"", scale.Append("</colorScale>").ToString());
                return rule;
            case 4:
                r.Skip(3);
                int look = r.U8(), shortest = r.U8(), longest = r.U8();
                var color = RuleColor(r);
                (rule.Type, rule.Body) = ("type=\"dataBar\"", $"<dataBar{(shortest != 10 ? $" minLength=\"{shortest}\"" : "")}{(longest != 90 ? $" maxLength=\"{longest}\"" : "")}{((look & 2) != 0 ? " showValue=\"0\"" : "")}>"
                    + Threshold(r, c) + Threshold(r, c) + $"<color {color}/></dataBar>");
                return rule;
            case 5:
                r.Skip(3);
                var top = r.U8();
                rule.Type = $"type=\"top10\"{((top & 2) != 0 ? " percent=\"1\"" : "")}{((top & 1) == 0 ? " bottom=\"1\"" : "")} rank=\"{r.U16()}\"";
                return rule;
            case 6:
                r.Skip(3);
                int icons = r.U8(), set = r.U8(), display = r.U8();
                var body = new StringBuilder($"<iconSet iconSet=\"{IconSets.ElementAtOrDefault(set) ?? IconSets[3]}\"{((display & 1) != 0 ? " showValue=\"0\"" : "")}{((display & 4) != 0 ? " reverse=\"1\"" : "")}>");
                for (var i = 0; i < icons; i++)
                {
                    var value = Threshold(r, c);
                    if (r.U8() == 0) value = value.Replace("/>", " gte=\"0\"/>");
                    r.Skip(4);
                    body.Append(value);
                }
                (rule.Type, rule.Body) = ("type=\"iconSet\"", body.Append("</iconSet>").ToString());
                return rule;
            default: return null;
        }
    }

    /// <summary>A limit of a scale, bar or set of icons.</summary>
    private string Threshold(BiffReader r, Condition c)
    {
        var type = r.U8();
        var length = r.U16();
        var value = length > 0 ? Formula(r.Bytes(length), c) ?? "0" : type is 2 or 3 ? null : XlsXml.Number(r.F64());
        var name = type switch { 1 => "num", 2 => "min", 3 => "max", 4 => "percent", 5 => "percentile", 7 => "formula", _ => "num" };
        return $"<cfvo type=\"{name}\"{(value is null ? "" : $" val=\"{XlsXml.Attr(value)}\"")}/>";
    }

    private string RuleColor(BiffReader r)
    {
        var kind = r.I32();
        var value = r.U32();
        return _book.Styles.Color(kind, value, r.F64()) ?? "auto=\"1\"";
    }

    private void WriteConditions(StreamWriter w)
    {
        // rules without a rank of their own come after the others, in the order of the file
        var next = _conditions.SelectMany(c => c.Rules).Select(x => x.Priority).DefaultIfEmpty(0).Max() + 1;
        foreach (var c in _conditions)
        {
            if (c.Cells.Length == 0 || c.Rules.All(x => x.Type.Length == 0)) continue;
            w.Write($"<conditionalFormatting sqref=\"{c.Cells}\">");
            foreach (var rule in c.Rules)
            {
                if (rule.Type.Length == 0) continue;
                var priority = rule.Priority > 0 ? rule.Priority : next++;
                w.Write($"<cfRule {rule.Type}{(rule.Format is { } f ? $" dxfId=\"{f}\"" : "")} priority=\"{priority.ToString(CultureInfo.InvariantCulture)}\"{(rule.Stop ? " stopIfTrue=\"1\"" : "")}");
                w.Write(rule.Body.Length > 0 ? $">{rule.Body}</cfRule>" : "/>");
            }
            w.Write("</conditionalFormatting>");
        }
    }

    // ───────────── checks of input ─────────────

    private void ReadValidation(BiffReader r)
    {
        var flags = r.U32();
        string[] texts = [Zero(r.LongText()), Zero(r.LongText()), Zero(r.LongText()), Zero(r.LongText())]; // prompt title, error title, prompt, error
        var tokens = new byte[2][];
        for (var i = 0; i < 2; i++)
        {
            var length = r.U16();
            r.Skip(2);
            tokens[i] = r.Bytes(length);
        }
        var c = new Condition();
        (c.Cells, c.Row, c.Column) = Cells(r);
        if (c.Cells.Length == 0) return;
        var type = (flags & 15) switch { 1 => "whole", 2 => "decimal", 3 => "list", 4 => "date", 5 => "time", 6 => "textLength", 7 => "custom", _ => "" };
        var formulas = tokens.Select(t => Formula(t, c)).ToArray();
        if (type.Length > 0 && formulas[0] is null) return;
        if ((flags & 0x80) != 0 && formulas[0] is { } items) formulas[0] = items.Replace('\0', ','); // the items of a list written into the check itself
        var sb = new StringBuilder("<dataValidation");
        if (type.Length > 0) sb.Append($" type=\"{type}\"");
        if ((flags >> 4 & 7) is 1 or 2) sb.Append((flags >> 4 & 7) == 1 ? " errorStyle=\"warning\"" : " errorStyle=\"information\"");
        var sign = (flags >> 20 & 15) switch { 1 => "notBetween", 2 => "equal", 3 => "notEqual", 4 => "greaterThan", 5 => "lessThan", 6 => "greaterThanOrEqual", 7 => "lessThanOrEqual", _ => "" };
        if (sign.Length > 0 && type is not ("list" or "custom" or "")) sb.Append($" operator=\"{sign}\"");
        if ((flags & 0x100) != 0) sb.Append(" allowBlank=\"1\"");
        if ((flags & 0x200) != 0) sb.Append(" showDropDown=\"1\"");
        if ((flags & 0x40000) != 0) sb.Append(" showInputMessage=\"1\"");
        if ((flags & 0x80000) != 0) sb.Append(" showErrorMessage=\"1\"");
        string[] names = ["promptTitle", "errorTitle", "prompt", "error"];
        foreach (var i in (int[])[1, 3, 0, 2])
            if (texts[i].Length > 0) sb.Append($" {names[i]}=\"{XlsXml.Attr(texts[i])}\"");
        sb.Append($" sqref=\"{c.Cells}\">");
        if (formulas[0] is { } f1 && type.Length > 0) sb.Append($"<formula1>{XlsXml.Text(f1)}</formula1>");
        if (formulas[1] is { } f2 && type.Length > 0) sb.Append($"<formula2>{XlsXml.Text(f2)}</formula2>");
        _validations.Add(sb.Append("</dataValidation>").ToString());
    }

    private void WriteValidations(StreamWriter w)
    {
        if (_validations.Count == 0) return;
        w.Write($"<dataValidations count=\"{_validations.Count}\">");
        foreach (var v in _validations) w.Write(v);
        w.Write("</dataValidations>");
    }
}
