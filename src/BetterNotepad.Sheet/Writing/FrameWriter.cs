using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Reading;

namespace BetterNotepad.Sheet.Writing;

/// <summary>
/// Writes what a sheet's XML has around the cells. Only the pieces whose model changed are written anew, in the order the format asks
/// for; all others — known or not — are the slices of the old XML.
/// </summary>
internal sealed class FrameWriter
{
    private const string RelNamespace = Namespaces.R, X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", Xm = "http://schemas.microsoft.com/office/excel/2006/main";
    private const string RulesExt = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}", ValidationsExt = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}", SparklinesExt = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";

    private static readonly string[] Order =
    [
        "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells",
        "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags",
        "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
    ];

    private readonly Worksheet _s;
    private readonly string _xml, _p;
    private readonly XElem _root;
    private readonly Func<DiffStyle, int> _diff;
    private readonly bool _fullSheet;

    /// <summary>Ids of the relationships the pieces refer to; null = the part has none.</summary>
    public string? Drawing { get; init; }
    public string? LegacyDrawing { get; init; }
    public IReadOnlyList<string> TableIds { get; init; } = [];
    public required Func<Hyperlink, string?> LinkId { get; init; }
    /// <summary>The extensions that link slicers and timelines, "" = none; null = as they are.</summary>
    public string? Slicers { get; init; }

    /// <param name="s">The sheet.</param>
    /// <param name="xml">Its XML with an empty sheetData.</param>
    /// <param name="diff">Number of a diff style in styles.xml.</param>
    /// <param name="fullSheet">Everything is new: the sheet was made here.</param>
    public FrameWriter(Worksheet s, string xml, Func<DiffStyle, int> diff, bool fullSheet)
    {
        (_s, _xml, _root, _diff, _fullSheet) = (s, xml, XmlParser.Parse(xml), diff, fullSheet);
        _p = StylesWriter.Prefix(xml, _root);
    }

    public string ElementPrefix => _p;

    private bool Changed(ChangeKind k) => _fullSheet || (_s.Dirty & (k | ChangeKind.Structure)) != 0;

    /// <summary>The XML before the rows (sheetData's start tag included) and after them.</summary>
    public (string Head, string Tail) Write()
    {
        var pieces = new List<string>[Order.Length];
        var last = 0;
        foreach (var e in _root.Children)
        {
            var i = e.Prefix == "x" ? Array.IndexOf(Order, e.Local) : -1;
            if (i < 0) i = last; // something unknown stays behind what it followed
            (pieces[i] ??= []).Add(_xml[e.Start..e.End]);
            last = i;
        }
        void Set(string name, string xml)
        {
            var i = Array.IndexOf(Order, name);
            var others = pieces[i]?.Where(x => !IsElement(x, name)).ToList() ?? [];
            if (xml.Length > 0) others.Insert(0, xml);
            pieces[i] = others;
        }
        if (Changed(ChangeKind.Sheets | ChangeKind.Page | ChangeKind.Filter | ChangeKind.Tables)) Set("sheetPr", Properties());
        if (Changed(ChangeKind.Values | ChangeKind.Formats) || _s.IsDirty) Set("dimension", $"<{_p}dimension ref=\"{_s.FormattedRange ?? new CellRange(0, 0, 0, 0)}\"/>");
        if (Changed(ChangeKind.View)) Set("sheetViews", Views());
        if (Changed(ChangeKind.Columns | ChangeKind.Rows)) Set("sheetFormatPr", Defaults());
        if (Changed(ChangeKind.Columns | ChangeKind.Formats)) Set("cols", Columns());
        if (Changed(ChangeKind.Protection)) Set("sheetProtection", Protection());
        if (Changed(ChangeKind.Filter)) Set("autoFilter", _s.Filter is { } f ? Filter(f, _p) : "");
        if (Changed(ChangeKind.Merges)) Set("mergeCells", _s.Merges.Count == 0 ? "" : $"<{_p}mergeCells count=\"{_s.Merges.Count}\">{string.Concat(((IEnumerable<CellRange>)_s.Merges).Select(m => $"<{_p}mergeCell ref=\"{m}\"/>"))}</{_p}mergeCells>");
        if (Changed(ChangeKind.Rules)) Set("conditionalFormatting", Rules());
        if (Changed(ChangeKind.Validations)) Set("dataValidations", Validations());
        if (Changed(ChangeKind.Hyperlinks)) Set("hyperlinks", Hyperlinks());
        if (Changed(ChangeKind.Page))
        {
            var g = _s.Page;
            Set("printOptions", Tag("printOptions").Flag("horizontalCentered", g.CenterHorizontally).Flag("verticalCentered", g.CenterVertically).Flag("headings", g.Headings).Flag("gridLines", g.GridLines) is { IsEmpty: false } t ? t.Write(true) : "");
            Set("pageMargins", new StartTag(_p + "pageMargins").Set("left", g.Left).Set("right", g.Right).Set("top", g.Top).Set("bottom", g.Bottom).Set("header", g.Header).Set("footer", g.Footer).Write(true));
            Set("pageSetup", PageSetup(g));
            Set("headerFooter", HeaderFooter(g));
            Set("rowBreaks", Breaks("rowBreaks", g.RowBreaks, CellRef.MaxColumns - 1));
            Set("colBreaks", Breaks("colBreaks", g.ColumnBreaks, CellRef.MaxRows - 1));
        }
        if (Changed(ChangeKind.Drawings)) Set("drawing", Drawing is null ? "" : Reference("drawing", Drawing));
        if (Changed(ChangeKind.Notes)) Set("legacyDrawing", LegacyDrawing is null ? "" : Reference("legacyDrawing", LegacyDrawing));
        if (Changed(ChangeKind.Tables)) Set("tableParts", TableIds.Count == 0 ? "" : $"<{_p}tableParts count=\"{TableIds.Count}\">{string.Concat(TableIds.Select(i => Reference("tablePart", i)))}</{_p}tableParts>");
        if (Changed(ChangeKind.Rules | ChangeKind.Validations | ChangeKind.Sparklines | ChangeKind.Slicers)) Set("extLst", Extensions());

        var data = Array.IndexOf(Order, "sheetData");
        StringBuilder head = new(_xml[..(_root.ContentStart > _root.Start ? _root.ContentStart : _root.End)]), tail = new();
        for (var i = 0; i < data; i++) Append(head, pieces[i]);
        head.Append($"<{_p}sheetData>");
        tail.Append($"</{_p}sheetData>");
        for (var i = data; i < Order.Length; i++) Append(tail, i == data ? pieces[i]?.Where(x => !IsElement(x, "sheetData")) : pieces[i]);
        tail.Append(_xml, _root.ContentEnd, _xml.Length - _root.ContentEnd);
        return (head.ToString(), tail.ToString());

        static void Append(StringBuilder to, IEnumerable<string>? xml)
        {
            if (xml is null) return;
            foreach (var x in xml) to.Append(x);
        }
    }

    private bool IsElement(string xml, string name) => xml.StartsWith("<" + _p + name, StringComparison.Ordinal) && xml.Length > name.Length + _p.Length + 1 && xml[name.Length + _p.Length + 1] is ' ' or '>' or '/' or '\r' or '\n' or '\t';

    /// <summary>The old start tag of an element of the sheet, or a new one.</summary>
    private StartTag Tag(string name) => _root.Child("x:" + name) is { } e ? StartTag.Parse(_xml[e.Start..e.ContentStart]) : new StartTag(_p + name);

    private string Reference(string name, string id) => $"<{_p}{name} {RelAttribute}=\"{id}\"/>";

    /// <summary>"r:id", declaring r on the spot when the root does not.</summary>
    private string RelAttribute => RelPrefix is { } r ? r + ":id" : $"xmlns:r=\"{RelNamespace}\" r:id";

    private string? RelPrefix => PrefixOf(_xml, _root, RelNamespace);

    internal static string? PrefixOf(string xml, XElem root, string ns)
    {
        var tag = xml.AsSpan(root.Start, root.ContentStart - root.Start);
        var at = tag.IndexOf("=\"" + ns + "\"");
        if (at < 0) return null;
        var from = tag[..at].LastIndexOf("xmlns:");
        return from < 0 || tag[from..at].Contains(' ') ? null : tag[(from + 6)..at].ToString();
    }

    // ───────────── pieces ─────────────

    private string Properties()
    {
        var old = _root.Child("x:sheetPr");
        var tag = Tag("sheetPr").Flag("filterMode", _s.Filter is { IsActive: true });
        var sb = new StringBuilder(StyleXml.Color(_p + "tabColor", _s.TabColor));
        if (old?.Child("x:outlinePr") is { } outline) sb.Append(_xml, outline.Start, outline.End - outline.Start);
        else if (!_s.SummaryBelow || !_s.SummaryRight) sb.Append(new StartTag(_p + "outlinePr").Flag("summaryBelow", _s.SummaryBelow, true).Flag("summaryRight", _s.SummaryRight, true).Write(true));
        var page = old?.Child("x:pageSetUpPr") is { } g ? StartTag.Parse(_xml[g.Start..g.ContentStart]) : new StartTag(_p + "pageSetUpPr");
        if (!page.Flag("fitToPage", _s.Page.FitToPage).IsEmpty) sb.Append(page.Write(true));
        return sb.Length > 0 ? tag.Write(false) + sb + tag.End : tag.IsEmpty ? "" : tag.Write(true);
    }

    private string Views()
    {
        var old = _root.Child("x:sheetViews");
        var first = old?.Child("x:sheetView");
        var v = _s.View;
        var tag = (first is null ? new StartTag(_p + "sheetView") : StartTag.Parse(_xml[first.Start..first.ContentStart]))
            .Flag("showFormulas", v.Formulas).Flag("showGridLines", v.GridLines, true).Flag("showRowColHeaders", v.Headings, true).Flag("showZeros", v.Zeros, true).Flag("rightToLeft", v.RightToLeft)
            .Flag("showRuler", v.Ruler, true).Flag("showOutlineSymbols", v.OutlineSymbols, true).Flag("tabSelected", _s.Workbook.Active == _s)
            .Set("view", v.Kind switch { SheetViewKind.PageBreaks => "pageBreakPreview", SheetViewKind.PageLayout => "pageLayout", _ => null }).Set("topLeftCell", v.TopLeft == default ? null : v.TopLeft.ToString())
            .Set("zoomScale", v.Zoom == 100 ? (int?)null : v.Zoom);
        if (v.Kind == SheetViewKind.Normal) tag.Set("zoomScaleNormal", v.Zoom == 100 ? (int?)null : v.Zoom);
        tag.Set("workbookViewId", first?.Int("workbookViewId") ?? 0);
        var sb = new StringBuilder();
        if (v.Pane is { State: not PaneState.None } p)
            sb.Append(new StartTag(_p + "pane").Set("xSplit", p.SplitX == 0 ? (double?)null : p.SplitX).Set("ySplit", p.SplitY == 0 ? (double?)null : p.SplitY).Set("topLeftCell", p.TopLeft.ToString())
                .Set("activePane", p.Active == "topLeft" ? null : p.Active).Set("state", p.State == PaneState.Frozen ? "frozen" : null).Write(true));
        foreach (var x in v.Selections)
            sb.Append(new StartTag(_p + "selection").Set("pane", x.Pane == "topLeft" ? null : x.Pane).Set("activeCell", x.Active.ToString()).Set("sqref", Refs(x.Ranges)).Write(true));
        if (first is not null)
            foreach (var c in first.Children)
                if (c.Name is not ("x:pane" or "x:selection")) sb.Append(_xml, c.Start, c.End - c.Start);
        var view = sb.Length == 0 ? tag.Write(true) : tag.Write(false) + sb + tag.End;
        var others = string.Concat((old?.Children ?? []).Skip(1).Select(c => _xml[c.Start..c.End]));
        return $"<{_p}sheetViews>{view}{others}</{_p}sheetViews>";
    }

    private string Defaults()
    {
        var d = _s.Defaults;
        return Tag("sheetFormatPr").Set("baseColWidth", d.BaseColumnWidth == 8 ? (int?)null : d.BaseColumnWidth).Set("defaultColWidth", d.ColumnWidth).Set("defaultRowHeight", d.RowHeight).Flag("customHeight", d.CustomHeight)
            .Flag("zeroHeight", d.RowsHidden).Set("outlineLevelRow", d.OutlineRows == 0 ? (int?)null : d.OutlineRows).Set("outlineLevelCol", d.OutlineColumns == 0 ? (int?)null : d.OutlineColumns).Write(true);
    }

    private string Columns()
    {
        if (_s.Columns.Count == 0) return "";
        var sb = new StringBuilder($"<{_p}cols>");
        var normal = ColumnWidths.ToWidth(_s.DefaultColumnPixels, _s.Workbook.DigitWidth);
        foreach (var c in _s.Columns)
            sb.Append(new StartTag(_p + "col").Set("min", c.First + 1).Set("max", c.Last + 1).Set("width", c.Width ?? normal).Set("style", c.Style).Flag("hidden", c.Hidden).Flag("bestFit", c.BestFit).Flag("customWidth", c.CustomWidth)
                .Set("outlineLevel", c.Outline == 0 ? (int?)null : c.Outline).Flag("collapsed", c.Collapsed).Write(true));
        return sb.Append($"</{_p}cols>").ToString();
    }

    private string Protection()
    {
        if (_s.Protection is not { } p) return "";
        if (p.SourceXml is { } same) return same;
        var t = p.OriginXml is { } old ? StartTag.Parse(old).For(_xml) : new StartTag(_p + "sheetProtection");
        t.Set("algorithmName", p.Key?.Algorithm).Set("hashValue", p.Key is { Algorithm: not null } key ? key.Hash : null).Set("saltValue", p.Key?.Salt).Set("spinCount", p.Key is { Algorithm: not null } spun ? spun.Spins : (int?)null).Set("password", p.Key is { Algorithm: null } plain ? plain.Hash : null);
        return t.Flag("sheet", p.Enabled).Flag("objects", !p.Objects).Flag("scenarios", !p.Scenarios).Flag("formatCells", !p.FormatCells, true).Flag("formatColumns", !p.FormatColumns, true).Flag("formatRows", !p.FormatRows, true)
            .Flag("insertColumns", !p.InsertColumns, true).Flag("insertRows", !p.InsertRows, true).Flag("insertHyperlinks", !p.InsertHyperlinks, true).Flag("deleteColumns", !p.DeleteColumns, true).Flag("deleteRows", !p.DeleteRows, true)
            .Flag("selectLockedCells", !p.SelectLocked).Flag("sort", !p.Sort, true).Flag("autoFilter", !p.AutoFilter, true).Flag("pivotTables", !p.PivotTables, true).Flag("selectUnlockedCells", !p.SelectUnlocked).Write(true);
    }

    internal static string Refs(Seq<CellRange> ranges) => string.Join(' ', (IEnumerable<CellRange>)ranges);

    /// <summary>How the rows under a filter were last sorted; empty when they were not.</summary>
    internal static string SortState(AutoFilter f, string p)
    {
        if (f.Conditions.Count == 0) return "";
        var body = f.Range with { Top = f.Range.Top + 1 };
        var tag = new StartTag(p + "sortState").Flag("caseSensitive", f.SortMatchCase).Set("ref", body.ToString());
        var sb = new StringBuilder(tag.Write(false));
        foreach (var c in f.Conditions)
            sb.Append((c.Tag is { } known ? StartTag.Parse(known) : new StartTag(p + "sortCondition")).Flag("descending", c.Descending).Set("ref", (body with { Left = body.Left + c.Column, Right = body.Left + c.Column }).ToString()).Write(true));
        return sb.Append(tag.End).ToString();
    }

    /// <param name="part">For a table: its part. Its sorting is written behind the filter then (<see cref="SortState"/>), a sheet's inside.</param>
    internal string Filter(AutoFilter f, string p, string? part = null)
    {
        if (f.SourceXml is { } same) return same;
        var tag = f.OriginXml is { } old ? StartTag.Parse(old).For(part ?? _xml) : new StartTag(p + "autoFilter");
        tag.Set("ref", f.Range.ToString());
        var sb = new StringBuilder();
        foreach (var c in f.Columns)
        {
            sb.Append(new StartTag(p + "filterColumn").Set("colId", c.Column).Flag("hiddenButton", c.HideButton).Write(c.Criteria is null));
            if (c.Criteria is null) continue;
            sb.Append(Criteria(c.Criteria, p)).Append($"</{p}filterColumn>");
        }
        if (part is null) sb.Append(SortState(f, p));
        return sb.Length == 0 ? tag.Write(true) : tag.Write(false) + sb + tag.End;
    }

    private string Criteria(FilterCriteria c, string p)
    {
        switch (c)
        {
            case ValueFilter v:
                var sb = new StringBuilder(new StartTag(p + "filters").Flag("blank", v.Blanks).Write(false));
                foreach (var x in v.Values) sb.Append($"<{p}filter val=\"{XmlText.Attr(x)}\"/>");
                foreach (var d in v.Dates)
                    sb.Append(new StartTag(p + "dateGroupItem").Set("year", d.Year).Set("month", d.Month == 0 ? (int?)null : d.Month).Set("day", d.Day == 0 ? (int?)null : d.Day).Set("hour", d.Grouping is "hour" or "minute" or "second" ? d.Hour : (int?)null)
                        .Set("minute", d.Grouping is "minute" or "second" ? d.Minute : (int?)null).Set("second", d.Grouping is "second" ? d.Second : (int?)null).Set("dateTimeGrouping", d.Grouping).Write(true));
                return sb.Append($"</{p}filters>").ToString();
            case CustomFilter f:
                string One(CompareOp op, string value) => new StartTag(p + "customFilter").Set("operator", op == CompareOp.Equal ? null : Operator(op)).Set("val", value).Write(true);
                return new StartTag(p + "customFilters").Flag("and", f.And && f.Op2 is not null).Write(false) + One(f.Op1, f.Value1) + (f.Op2 is { } second ? One(second, f.Value2 ?? "") : "") + $"</{p}customFilters>";
            case Top10Filter t: return new StartTag(p + "top10").Flag("top", !t.Bottom, true).Flag("percent", t.Percent).Set("val", t.Count).Set("filterVal", t.Border).Write(true);
            case DynamicFilter d: return new StartTag(p + "dynamicFilter").Set("type", d.Type).Set("val", d.Value).Set("maxVal", d.MaxValue).Write(true);
            case ColorFilter k: return new StartTag(p + "colorFilter").Set("dxfId", k.Dxf ?? _diff(new DiffStyle { Fill = new CellFill { Pattern = FillPattern.Solid, Foreground = k.Color, Background = k.Color } })).Flag("cellColor", !k.Font, true).Write(true);
            case IconFilter i: return new StartTag(p + "iconFilter").Set("iconSet", i.Set).Set("iconId", i.Index).Write(true);
            default: return "";
        }
    }

    private static string Operator(CompareOp op) => op switch
    {
        CompareOp.Between => "between", CompareOp.NotBetween => "notBetween", CompareOp.Equal => "equal", CompareOp.NotEqual => "notEqual", CompareOp.Greater => "greaterThan", CompareOp.Less => "lessThan",
        CompareOp.GreaterOrEqual => "greaterThanOrEqual", _ => "lessThanOrEqual",
    };

    // ───────────── rules ─────────────

    private string Rules()
    {
        var sb = new StringBuilder();
        foreach (var group in ((IEnumerable<ConditionalFormat>)_s.Rules).Where(r => !r.Extended).GroupBy(r => (r.Ranges, r.Pivot)))
        {
            sb.Append(new StartTag(_p + "conditionalFormatting").Flag("pivot", group.Key.Pivot).Set("sqref", Refs(group.Key.Ranges)).Write(false));
            foreach (var r in group) sb.Append(Rule(r));
            sb.Append($"</{_p}conditionalFormatting>");
        }
        return sb.ToString();
    }

    private static string TypeOf(RuleKind k) => char.ToLowerInvariant(k.ToString()[0]) + k.ToString()[1..];

    private static StartTag RuleTag(string name, ConditionalFormat r)
    {
        var t = new StartTag(name).Set("type", TypeOf(r.Kind)).Set("priority", r.Priority).Flag("stopIfTrue", r.StopIfTrue);
        switch (r.Kind)
        {
            case RuleKind.CellIs: t.Set("operator", Operator(r.Operator)); break;
            case RuleKind.Top10: t.Flag("percent", r.Percent).Flag("bottom", r.Bottom).Set("rank", r.Rank); break;
            case RuleKind.AboveAverage: t.Flag("aboveAverage", !r.Below, true).Flag("equalAverage", r.EqualAverage).Set("stdDev", r.StdDev == 0 ? (int?)null : r.StdDev); break;
            case RuleKind.TimePeriod: t.Set("timePeriod", r.TimePeriod); break;
            case RuleKind.ContainsText: t.Set("operator", "containsText").Set("text", r.Text); break;
            case RuleKind.NotContainsText: t.Set("operator", "notContains").Set("text", r.Text); break;
            case RuleKind.BeginsWith: t.Set("operator", "beginsWith").Set("text", r.Text); break;
            case RuleKind.EndsWith: t.Set("operator", "endsWith").Set("text", r.Text); break;
        }
        return t;
    }

    /// <summary>Excel wants the matching formula with text, blank, error and date rules too.</summary>
    private static Seq<string> FormulasOf(ConditionalFormat r)
    {
        if (r.Formulas.Count > 0) return r.Formulas;
        var c = r.Origin.ToString();
        var text = "\"" + (r.Text ?? "").Replace("\"", "\"\"") + "\"";
        var length = (r.Text ?? "").Length;
        var f = r.Kind switch
        {
            RuleKind.ContainsText => $"NOT(ISERROR(SEARCH({text},{c})))", RuleKind.NotContainsText => $"ISERROR(SEARCH({text},{c}))", RuleKind.BeginsWith => $"LEFT({c},{length})={text}", RuleKind.EndsWith => $"RIGHT({c},{length})={text}",
            RuleKind.ContainsBlanks => $"LEN(TRIM({c}))=0", RuleKind.NotContainsBlanks => $"LEN(TRIM({c}))>0", RuleKind.ContainsErrors => $"ISERROR({c})", RuleKind.NotContainsErrors => $"NOT(ISERROR({c}))",
            RuleKind.TimePeriod => r.TimePeriod switch
            {
                "today" => $"FLOOR({c},1)=TODAY()", "yesterday" => $"FLOOR({c},1)=TODAY()-1", "tomorrow" => $"FLOOR({c},1)=TODAY()+1", "last7Days" => $"AND(TODAY()-FLOOR({c},1)<=6,FLOOR({c},1)<=TODAY())",
                "thisWeek" => $"AND(TODAY()-ROUNDDOWN({c},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN({c},0)-TODAY()<=7-WEEKDAY(TODAY()))",
                "lastWeek" => $"AND(TODAY()-ROUNDDOWN({c},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN({c},0)<(WEEKDAY(TODAY())+7))",
                "nextWeek" => $"AND(ROUNDDOWN({c},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN({c},0)-TODAY()<(15-WEEKDAY(TODAY())))",
                "thisMonth" => $"AND(MONTH({c})=MONTH(TODAY()),YEAR({c})=YEAR(TODAY()))", "lastMonth" => $"AND(MONTH({c})=MONTH(EDATE(TODAY(),0-1)),YEAR({c})=YEAR(EDATE(TODAY(),0-1)))",
                _ => $"AND(MONTH({c})=MONTH(EDATE(TODAY(),0+1)),YEAR({c})=YEAR(EDATE(TODAY(),0+1)))",
            },
            _ => null,
        };
        return f is null ? default : Seq<string>.Wrap([f]);
    }

    private string Rule(ConditionalFormat r)
    {
        if (r.SourceXml is { } same) return same;
        var t = RuleTag(_p + "cfRule", r);
        if (r.Style is { } d) t.Set("dxfId", _diff(d));
        var sb = new StringBuilder();
        foreach (var f in FormulasOf(r)) sb.Append($"<{_p}formula>{XmlText.Content(f)}</{_p}formula>");
        if (r.ColorScale is { } c)
            sb.Append($"<{_p}colorScale>").Append(string.Concat(((IEnumerable<RuleThreshold>)c.Points).Select(x => Threshold(x, _p, false)))).Append(string.Concat(((IEnumerable<SheetColor>)c.Colors).Select(x => StyleXml.Color(_p + "color", x)))).Append($"</{_p}colorScale>");
        if (r.DataBar is { } b)
        {
            // the old half knows no automatic ends; the settings of newer versions stand in a second half joined by the id
            RuleThreshold Old(RuleThreshold x) => x.Kind switch { ThresholdKind.AutoMin => new RuleThreshold(ThresholdKind.Min), ThresholdKind.AutoMax => new RuleThreshold(ThresholdKind.Max), _ => x };
            var bar = new StartTag(_p + "dataBar");
            if (b.ExtendedId is null) bar.Set("minLength", b.MinLength == 10 ? (int?)null : b.MinLength).Set("maxLength", b.MaxLength == 90 ? (int?)null : b.MaxLength);
            sb.Append(bar.Flag("showValue", b.ShowValue, true).Write(false)).Append(Threshold(Old(b.Min), _p, false)).Append(Threshold(Old(b.Max), _p, false)).Append(StyleXml.Color(_p + "color", b.Color)).Append($"</{_p}dataBar>");
            if (b.ExtendedId is { } id) sb.Append($"<{_p}extLst><{_p}ext xmlns:x14=\"{X14}\" uri=\"{{B025F937-C7B1-47D3-B67F-A62EFF666E3E}}\"><x14:id>{id}</x14:id></{_p}ext></{_p}extLst>");
        }
        if (r.IconSet is { } i)
            sb.Append(new StartTag(_p + "iconSet").Set("iconSet", i.Set).Flag("showValue", i.ShowValue, true).Flag("reverse", i.Reverse).Write(false)).Append(string.Concat(((IEnumerable<RuleThreshold>)i.Points).Select(x => Threshold(x, _p, false)))).Append($"</{_p}iconSet>");
        return sb.Length == 0 ? t.Write(true) : t.Write(false) + sb + t.End;
    }

    private static string Threshold(RuleThreshold t, string p, bool extended)
    {
        var type = t.Kind switch { ThresholdKind.Number => "num", _ => char.ToLowerInvariant(t.Kind.ToString()[0]) + t.Kind.ToString()[1..] };
        var tag = new StartTag(p + "cfvo").Set("type", type).Flag("gte", t.OrEqual, true);
        if (t.Value is null) return tag.Write(true);
        return extended ? tag.Write(false) + $"<xm:f>{XmlText.Content(t.Value)}</xm:f>{tag.End}" : tag.Set("val", t.Value).Write(true);
    }

    private string Extensions()
    {
        var sb = new StringBuilder();
        if (_root.Child("x:extLst") is { } old)
            foreach (var e in old.Children)
            {
                var uri = e["uri"];
                if (Slicers is not null && uri is "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}" or "{7E03D99C-DC04-49d9-9315-930204A7B6E9}") continue;
                if (uri is not null && (uri.Equals(RulesExt, StringComparison.OrdinalIgnoreCase) || uri.Equals(ValidationsExt, StringComparison.OrdinalIgnoreCase) || uri.Equals(SparklinesExt, StringComparison.OrdinalIgnoreCase))) continue;
                sb.Append(_xml, e.Start, e.End - e.Start);
            }
        var rules = new StringBuilder();
        foreach (var r in _s.Rules)
        {
            var body = r.Extended ? r.SourceXml ?? Rule14(r) : r.DataBar?.ExtendedId is { } id ? Bar14(r, id) : null;
            if (body is not null) rules.Append(new StartTag("x14:conditionalFormatting").Flag("pivot", r.Pivot).Set("xmlns:xm", Xm).Write(false)).Append(body).Append($"<xm:sqref>{Refs(r.Ranges)}</xm:sqref></x14:conditionalFormatting>");
        }
        if (rules.Length > 0) Ext(RulesExt, $"<x14:conditionalFormattings>{rules}</x14:conditionalFormattings>");
        var validations = ((IEnumerable<DataValidation>)_s.Validations).Where(IsExtended).ToArray();
        if (validations.Length > 0) Ext(ValidationsExt, $"<x14:dataValidations xmlns:xm=\"{Xm}\" count=\"{validations.Length}\">{string.Concat(validations.Select(v => v.SourceXml ?? Validation(v, "x14:", true)))}</x14:dataValidations>");
        if (_s.Sparklines.Count > 0) Ext(SparklinesExt, $"<x14:sparklineGroups xmlns:xm=\"{Xm}\">{string.Concat(((IEnumerable<SparklineGroup>)_s.Sparklines).Select(Sparklines))}</x14:sparklineGroups>");
        sb.Append(_p.Length == 0 ? Slicers : Slicers?.Replace("<ext ", $"<{_p}ext ").Replace("</ext>", $"</{_p}ext>"));
        return sb.Length == 0 ? "" : $"<{_p}extLst>{sb}</{_p}extLst>";

        void Ext(string uri, string xml) => sb.Append($"<{_p}ext xmlns:x14=\"{X14}\" uri=\"{uri}\">").Append(xml).Append($"</{_p}ext>");
    }

    private string Rule14(ConditionalFormat r)
    {
        var t = RuleTag("x14:cfRule", r).Set("id", "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}");
        var sb = new StringBuilder();
        foreach (var f in FormulasOf(r)) sb.Append($"<xm:f>{XmlText.Content(f)}</xm:f>");
        if (r.IconSet is { } i)
        {
            sb.Append(new StartTag("x14:iconSet").Set("iconSet", i.Set).Flag("showValue", i.ShowValue, true).Flag("reverse", i.Reverse).Flag("custom", i.Custom.Count > 0).Write(false)).Append(string.Concat(((IEnumerable<RuleThreshold>)i.Points).Select(x => Threshold(x, "x14:", true))));
            foreach (var c in i.Custom) sb.Append($"<x14:cfIcon iconSet=\"{c.Set}\" iconId=\"{c.Index}\"/>");
            sb.Append("</x14:iconSet>");
        }
        if (r.ColorScale is { } s) sb.Append("<x14:colorScale>").Append(string.Concat(((IEnumerable<RuleThreshold>)s.Points).Select(x => Threshold(x, "x14:", true)))).Append(string.Concat(((IEnumerable<SheetColor>)s.Colors).Select(x => StyleXml.Color("x14:color", x)))).Append("</x14:colorScale>");
        if (r.DataBar?.ExtendedId is { } bar) return Bar14(r, bar);
        if (r.Style is { } d) sb.Append(StyleXml.Diff(_p, d, "x14:dxf", c => NumberFormats.BuiltInId(c) ?? 164));
        return t.Write(false) + sb + t.End;
    }

    private static string Bar14(ConditionalFormat r, string id)
    {
        var b = r.DataBar!;
        var t = new StartTag("x14:dataBar").Set("minLength", b.MinLength).Set("maxLength", b.MaxLength).Flag("showValue", b.ShowValue, true).Flag("border", b.BorderColor.IsSet).Flag("gradient", b.Gradient, true)
            .Set("direction", b.RightToLeft switch { true => "rightToLeft", false => "leftToRight", _ => null }).Flag("negativeBarColorSameAsPositive", b.NegativeColor == b.Color)
            .Flag("negativeBarBorderColorSameAsPositive", !(b.BorderColor.IsSet && b.NegativeBorderColor.IsSet && b.NegativeBorderColor != b.BorderColor), true).Set("axisPosition", b.Axis switch { BarAxis.Middle => "middle", BarAxis.None => "none", _ => null });
        var sb = new StringBuilder(new StartTag("x14:cfRule").Set("type", "dataBar").Set("id", id).Write(false)).Append(t.Write(false)).Append(Threshold(b.Min, "x14:", true)).Append(Threshold(b.Max, "x14:", true));
        if (r.Extended) sb.Append(StyleXml.Color("x14:fillColor", b.Color));
        if (b.BorderColor.IsSet) sb.Append(StyleXml.Color("x14:borderColor", b.BorderColor));
        if (b.NegativeColor != b.Color) sb.Append(StyleXml.Color("x14:negativeFillColor", b.NegativeColor.IsSet ? b.NegativeColor : SheetColor.Rgb(0xFF0000)));
        if (b.BorderColor.IsSet && b.NegativeBorderColor.IsSet && b.NegativeBorderColor != b.BorderColor) sb.Append(StyleXml.Color("x14:negativeBorderColor", b.NegativeBorderColor));
        if (b.Axis != BarAxis.None) sb.Append(StyleXml.Color("x14:axisColor", b.AxisColor.IsSet ? b.AxisColor : SheetColor.Rgb(0x000000)));
        return sb.Append("</x14:dataBar></x14:cfRule>").ToString();
    }

    // ───────────── validations, links, sparklines ─────────────

    /// <summary>A list on another sheet once needed the extension part; it stays there when it came from it.</summary>
    private static bool IsExtended(DataValidation v) => v.Extended;

    private string Validations()
    {
        var list = ((IEnumerable<DataValidation>)_s.Validations).Where(v => !IsExtended(v)).ToArray();
        if (list.Length == 0) return "";
        return Tag("dataValidations").Set("count", list.Length).Write(false) + string.Concat(list.Select(v => v.SourceXml ?? Validation(v, _p, false))) + $"</{_p}dataValidations>";
    }

    private static string Validation(DataValidation v, string p, bool extended)
    {
        static string? E(string? s) => s is null ? null : Utf8Numbers.Escape(s);
        var between = v.Kind is ValidationKind.Any or ValidationKind.List or ValidationKind.Custom || v.Operator == CompareOp.Between;
        var t = new StartTag(p + "dataValidation").Set("type", v.Kind == ValidationKind.Any ? null : TypeName(v.Kind)).Set("errorStyle", v.Alert == ValidationAlert.Stop ? null : v.Alert.ToString().ToLowerInvariant())
            .Set("operator", between ? null : Operator(v.Operator)).Flag("allowBlank", v.AllowBlank).Flag("showDropDown", !v.DropDown).Flag("showInputMessage", v.ShowPrompt).Flag("showErrorMessage", v.ShowError)
            .Set("errorTitle", E(v.ErrorTitle)).Set("error", E(v.Error)).Set("promptTitle", E(v.PromptTitle)).Set("prompt", E(v.Prompt));
        if (!extended) t.Set("sqref", Refs(v.Ranges));
        string F(string name, string? f) => f is null ? "" : extended ? $"<{p}{name}><xm:f>{XmlText.Content(f)}</xm:f></{p}{name}>" : $"<{p}{name}>{XmlText.Content(f)}</{p}{name}>";
        var inside = F("formula1", v.Formula1) + F("formula2", v.Formula2) + (extended ? $"<xm:sqref>{Refs(v.Ranges)}</xm:sqref>" : "");
        return inside.Length == 0 ? t.Write(true) : t.Write(false) + inside + t.End;

        static string TypeName(ValidationKind k) => char.ToLowerInvariant(k.ToString()[0]) + k.ToString()[1..];
    }

    private string Hyperlinks()
    {
        if (_s.Hyperlinks.Count == 0) return "";
        var sb = new StringBuilder($"<{_p}hyperlinks>");
        foreach (var h in _s.Hyperlinks)
        {
            var t = new StartTag(_p + "hyperlink").Set("ref", h.Range.ToString());
            if (LinkId(h) is { } id)
            {
                if (RelPrefix is null) t.Set("xmlns:r", RelNamespace);
                t.Set((RelPrefix ?? "r") + ":id", id);
            }
            sb.Append(t.Set("location", h.Location).Set("tooltip", h.Tooltip).Set("display", h.Display).Write(true));
        }
        return sb.Append($"</{_p}hyperlinks>").ToString();
    }

    private string Sparklines(SparklineGroup g)
    {
        if (g.SourceXml is { } same) return same;
        var t = g.OriginXml is { } old ? StartTag.Parse(old).For(_xml) : new StartTag("x14:sparklineGroup");
        t.Set("manualMax", g.ManualMax).Set("manualMin", g.ManualMin).Set("lineWeight", g.LineWeight == 0.75 ? (double?)null : g.LineWeight).Set("type", g.Kind switch { SparklineKind.Column => "column", SparklineKind.WinLoss => "stacked", _ => null })
            .Set("displayEmptyCellsAs", g.EmptyCells == "zero" ? null : g.EmptyCells).Flag("markers", g.Markers).Flag("high", g.High).Flag("low", g.Low).Flag("first", g.First).Flag("last", g.Last).Flag("negative", g.Negative)
            .Flag("displayXAxis", g.ShowAxis).Set("minAxisType", g.MinAxis == "individual" ? null : g.MinAxis).Set("maxAxisType", g.MaxAxis == "individual" ? null : g.MaxAxis).Flag("rightToLeft", g.RightToLeft);
        var sb = new StringBuilder(t.Write(false)).Append(StyleXml.Color("x14:colorSeries", g.Color)).Append(StyleXml.Color("x14:colorNegative", g.NegativeColor)).Append(StyleXml.Color("x14:colorAxis", g.AxisColor))
            .Append(StyleXml.Color("x14:colorMarkers", g.MarkerColor)).Append(StyleXml.Color("x14:colorFirst", g.FirstColor)).Append(StyleXml.Color("x14:colorLast", g.LastColor)).Append(StyleXml.Color("x14:colorHigh", g.HighColor))
            .Append(StyleXml.Color("x14:colorLow", g.LowColor)).Append("<x14:sparklines>");
        foreach (var i in g.Items) sb.Append("<x14:sparkline>").Append(i.Source is null ? "" : $"<xm:f>{XmlText.Content(i.Source)}</xm:f>").Append($"<xm:sqref>{i.Cell}</xm:sqref></x14:sparkline>");
        return sb.Append("</x14:sparklines>").Append(t.End).ToString();
    }

    // ───────────── page ─────────────

    private string PageSetup(PageSetup g)
    {
        if (g.IsDefaultPaper) return ""; // nothing is set (see PageSetup.Settled)
        var t = Tag("pageSetup").Set("paperSize", g.Paper == 1 ? (int?)null : g.Paper).Set("scale", g.Scale == 100 ? (int?)null : g.Scale).Set("firstPageNumber", g.FirstPage).Set("fitToWidth", g.FitWidth == 1 ? (int?)null : g.FitWidth)
            .Set("fitToHeight", g.FitHeight == 1 ? (int?)null : g.FitHeight).Set("pageOrder", g.OverThenDown ? "overThenDown" : null).Set("orientation", g.Landscape ? "landscape" : "portrait").Flag("blackAndWhite", g.BlackAndWhite)
            .Flag("draft", g.Draft).Set("cellComments", g.Notes).Flag("useFirstPageNumber", g.FirstPage is not null)
            .Set("errors", g.Errors switch { PrintedErrors.Blank => "blank", PrintedErrors.Dash => "dash", PrintedErrors.NA => "NA", _ => null });
        return t.Write(true);
    }

    private string HeaderFooter(PageSetup g)
    {
        var t = Tag("headerFooter").Flag("differentOddEven", g.DifferentOddEven).Flag("differentFirst", g.DifferentFirst).Set("scaleWithDoc", g.HeaderScales ? null : "0").Set("alignWithMargins", g.HeaderAlignsWithMargins ? null : "0");
        var sb = new StringBuilder();
        foreach (var (name, text) in new[] { ("oddHeader", g.OddHeader), ("oddFooter", g.OddFooter), ("evenHeader", g.EvenHeader), ("evenFooter", g.EvenFooter), ("firstHeader", g.FirstHeader), ("firstFooter", g.FirstFooter) })
            if (text is { Length: > 0 }) sb.Append($"<{_p}{name}>{XmlText.Content(Utf8Numbers.Escape(text))}</{_p}{name}>");
        return sb.Length == 0 && t.IsEmpty ? "" : t.Write(false) + sb + t.End;
    }

    private string Breaks(string name, Seq<int> at, int max)
    {
        if (at.Count == 0) return "";
        return $"<{_p}{name} count=\"{at.Count}\" manualBreakCount=\"{at.Count}\">{string.Concat(((IEnumerable<int>)at).Select(b => $"<{_p}brk id=\"{b}\" max=\"{max}\" man=\"1\"/>"))}</{_p}{name}>";
    }
}
