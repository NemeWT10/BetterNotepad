using System.Globalization;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Sheet.Reading;

/// <summary>Reads what a sheet's XML has around the cells: views, columns, merges, rules, validations, links, page setup…</summary>
internal static class FrameReader
{
    /// <summary>What stands before the cells: enough to draw the first rows.</summary>
    public static void ReadHead(Worksheet s, XElem root)
    {
        if (root.Child("x:sheetPr") is { } pr)
        {
            s.TabColor = StylesReader.Color(pr.Child("x:tabColor"));
            s.SummaryBelow = pr.Child("x:outlinePr")?.Bool("summaryBelow") ?? true;
            s.SummaryRight = pr.Child("x:outlinePr")?.Bool("summaryRight") ?? true;
            if (pr.Child("x:pageSetUpPr")?.Bool("fitToPage") == true) s.Page = s.Page with { FitToPage = true };
        }
        if (root.Child("x:sheetViews")?.Child("x:sheetView") is { } v) s.View = View(v);
        if (root.Child("x:sheetFormatPr") is { } f)
            s.Defaults = new SheetDefaults
            {
                RowHeight = f.Double("defaultRowHeight") is > 0 and var h ? h : 15, ColumnWidth = f.Double("defaultColWidth"), BaseColumnWidth = f.Int("baseColWidth") ?? 8,
                CustomHeight = f.Bool("customHeight") ?? false, RowsHidden = f.Bool("zeroHeight") ?? false, OutlineRows = f.Int("outlineLevelRow") ?? 0, OutlineColumns = f.Int("outlineLevelCol") ?? 0,
            };
        if (root.Child("x:cols") is { } cols)
        {
            var list = new List<ColumnInfo>();
            foreach (var c in cols.ChildrenNamed("x:col"))
            {
                if (c.Int("min") is not { } min || c.Int("max") is not { } max || min < 1 || max < min) continue;
                var info = new ColumnInfo(min - 1, Math.Min(max, CellRef.MaxColumns) - 1)
                {
                    Width = c.Double("width"), Style = c.Int("style") is > 0 and var st ? st : null, Hidden = c.Bool("hidden") ?? false, CustomWidth = c.Bool("customWidth") ?? false,
                    BestFit = c.Bool("bestFit") ?? false, Outline = c.Int("outlineLevel") ?? 0, Collapsed = c.Bool("collapsed") ?? false,
                };
                if (list.Count == 0 || info.First > list[^1].Last) list.Add(info);
            }
            s.Columns = Seq<ColumnInfo>.Of(list);
        }
        s.ResetGeometry();
    }

    private static SheetView View(XElem v)
    {
        SheetPane? pane = null;
        if (v.Child("x:pane") is { } p)
            pane = new SheetPane(p["state"] switch { "frozen" or "frozenSplit" => PaneState.Frozen, _ => PaneState.Split }, p.Double("xSplit") ?? 0, p.Double("ySplit") ?? 0, CellRef.Parse(p["topLeftCell"]) ?? default) { Active = p["activePane"] ?? "topLeft" };
        var selections = v.ChildrenNamed("x:selection").Select(e =>
        {
            var active = CellRef.Parse(e["activeCell"]) ?? default;
            var ranges = Ranges(e["sqref"]);
            return new SheetSelection(active, ranges.Count > 0 ? ranges : new CellRange[] { new(active) }, e["pane"] ?? "topLeft");
        });
        return new SheetView
        {
            GridLines = v.Bool("showGridLines") ?? true, Headings = v.Bool("showRowColHeaders") ?? true, Zeros = v.Bool("showZeros") ?? true, Formulas = v.Bool("showFormulas") ?? false, OutlineSymbols = v.Bool("showOutlineSymbols") ?? true,
            RightToLeft = v.Bool("rightToLeft") ?? false, Ruler = v.Bool("showRuler") ?? true, Zoom = Math.Clamp(v.Int("zoomScale") ?? 100, 10, 400), TopLeft = CellRef.Parse(v["topLeftCell"]) ?? default,
            Kind = v["view"] switch { "pageBreakPreview" => SheetViewKind.PageBreaks, "pageLayout" => SheetViewKind.PageLayout, _ => SheetViewKind.Normal }, Pane = pane, Selections = Seq<SheetSelection>.Of(selections),
            GridColor = v.Int("colorId") is { } c && v.Bool("defaultGridColor") == false ? SheetColor.Indexed(c) : SheetColor.None,
        };
    }

    /// <summary>"A1:B2 D4 F:F".</summary>
    public static Seq<CellRange> Ranges(string? sqref)
    {
        if (string.IsNullOrWhiteSpace(sqref)) return default;
        var list = new List<CellRange>();
        foreach (var part in sqref.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))
            if (CellRange.Parse(part.AsSpan(part.LastIndexOf('!') + 1)) is { } r) list.Add(r);
        return Seq<CellRange>.Of(list);
    }

    /// <summary>What stands behind the cells. <paramref name="xml"/> is the text the root was parsed from.</summary>
    public static void ReadTail(Worksheet s, XElem root, string xml)
    {
        var diffs = s.Workbook.Styles.Diffs;
        var rules = new List<ConditionalFormat>();
        var validations = new List<DataValidation>();
        var links = new List<Hyperlink>();
        var page = s.Page;
        foreach (var e in root.Children)
            switch (e.Name)
            {
                case "x:legacyDrawing": s.NotesShapes = e["r:id"]; break;
                case "x:sheetProtection": s.Protection = Protection(e, xml); break;
                case "x:autoFilter": s.Filter = Filter(e, xml, diffs); break;
                case "x:mergeCells":
                    s.Merges = Seq<CellRange>.Of(e.ChildrenNamed("x:mergeCell").Select(m => CellRange.Parse(m["ref"])).Where(m => m is { IsSingle: false }).Select(m => m!.Value));
                    break;
                case "x:conditionalFormatting":
                    var ranges = Ranges(e["sqref"]);
                    foreach (var r in e.ChildrenNamed("x:cfRule"))
                        if (Rule(r, ranges, diffs, e.Bool("pivot") ?? false) is { } rule)
                        {
                            rule.SetSource(xml[r.Start..r.End]);
                            rules.Add(rule);
                        }
                    break;
                case "x:dataValidations":
                    foreach (var d in e.ChildrenNamed("x:dataValidation"))
                    {
                        var v = Validation(d, Ranges(d["sqref"]), d.Child("x:formula1")?.Text, d.Child("x:formula2")?.Text, false);
                        v.SetSource(xml[d.Start..d.End]);
                        validations.Add(v);
                    }
                    break;
                case "x:hyperlinks":
                    foreach (var h in e.ChildrenNamed("x:hyperlink"))
                        if (CellRange.Parse(h["ref"]) is { } at)
                        {
                            var rel = s.Part is null ? null : s.Workbook.Package.RelById(s.Part, h["r:id"]);
                            var link = new Hyperlink(at) { Target = rel?.Target, Location = h["location"], Tooltip = h["tooltip"], Display = h["display"] };
                            link.SetSource(xml[h.Start..h.End]);
                            links.Add(link);
                        }
                    break;
                case "x:printOptions":
                    page = page with
                    {
                        GridLines = e.Bool("gridLines") ?? false, Headings = e.Bool("headings") ?? false, CenterHorizontally = e.Bool("horizontalCentered") ?? false, CenterVertically = e.Bool("verticalCentered") ?? false,
                    };
                    break;
                case "x:pageMargins":
                    page = page with
                    {
                        Left = e.Double("left") ?? 0.7, Right = e.Double("right") ?? 0.7, Top = e.Double("top") ?? 0.75, Bottom = e.Double("bottom") ?? 0.75, Header = e.Double("header") ?? 0.3, Footer = e.Double("footer") ?? 0.3,
                    };
                    break;
                case "x:pageSetup":
                    page = page with
                    {
                        Paper = e.Int("paperSize") ?? 1, Scale = e.Int("scale") ?? 100, FitWidth = e.Int("fitToWidth") ?? 1, FitHeight = e.Int("fitToHeight") ?? 1, Landscape = e["orientation"] == "landscape",
                        OverThenDown = e["pageOrder"] == "overThenDown", BlackAndWhite = e.Bool("blackAndWhite") ?? false, Draft = e.Bool("draft") ?? false, FirstPage = e.Bool("useFirstPageNumber") == true ? e.Int("firstPageNumber") : null,
                        Errors = e["errors"] switch { "blank" => PrintedErrors.Blank, "dash" => PrintedErrors.Dash, "NA" => PrintedErrors.NA, _ => PrintedErrors.Displayed }, Notes = e["cellComments"] is "none" ? null : e["cellComments"],
                    };
                    break;
                case "x:headerFooter":
                    page = page with
                    {
                        DifferentOddEven = e.Bool("differentOddEven") ?? false, DifferentFirst = e.Bool("differentFirst") ?? false, HeaderScales = e.Bool("scaleWithDoc") ?? true, HeaderAlignsWithMargins = e.Bool("alignWithMargins") ?? true, OddHeader = Text(e, "x:oddHeader"), OddFooter = Text(e, "x:oddFooter"),
                        EvenHeader = Text(e, "x:evenHeader"), EvenFooter = Text(e, "x:evenFooter"), FirstHeader = Text(e, "x:firstHeader"), FirstFooter = Text(e, "x:firstFooter"),
                    };
                    break;
                case "x:rowBreaks": page = page with { RowBreaks = Breaks(e) }; break;
                case "x:colBreaks": page = page with { ColumnBreaks = Breaks(e) }; break;
                case "x:extLst":
                    foreach (var ext in e.ChildrenNamed("x:ext")) Extension(s, ext, xml, rules, validations);
                    break;
            }
        s.Page = page;
        s.Rules = Seq<ConditionalFormat>.Of(rules);
        s.Validations = Seq<DataValidation>.Of(validations);
        s.Hyperlinks = Seq<Hyperlink>.Of(links);
        MarkFiltered(s);
    }

    private static string? Text(XElem e, string name) => e.Child(name)?.Text is { Length: > 0 } t ? Utf8Numbers.Unescape(t) : null;

    private static Seq<int> Breaks(XElem e) => Seq<int>.Of(e.ChildrenNamed("x:brk").Select(b => b.Int("id") ?? 0).Where(i => i > 0));

    /// <summary>Hidden rows inside an active filter are hidden by it (the file does not say so).</summary>
    internal static void MarkFiltered(Worksheet s)
    {
        if (s.Filter is { IsActive: true } f) Mark(f.Range);
        foreach (var t in s.Tables)
            if (t.Filter is { IsActive: true }) Mark(t.Body);

        void Mark(CellRange r)
        {
            foreach (var c in s.Store.Chunks)
                for (var i = 0; i < c.RowCount; i++)
                    if (c.Start + i >= r.Top && c.Start + i <= r.Bottom && c.Rows[i].Has(Storage.RowFlags.Hidden)) c.Rows[i].Flags |= Storage.RowFlags.Filtered;
        }
    }

    private static SheetProtection Protection(XElem e, string xml)
    {
        // the flags say what is forbidden
        bool Free(string name, bool locked) => !(e.Bool(name) ?? locked);
        var p = new SheetProtection
        {
            Enabled = e.Bool("sheet") ?? false, FormatCells = Free("formatCells", true), FormatColumns = Free("formatColumns", true), FormatRows = Free("formatRows", true), InsertColumns = Free("insertColumns", true),
            InsertRows = Free("insertRows", true), InsertHyperlinks = Free("insertHyperlinks", true), DeleteColumns = Free("deleteColumns", true), DeleteRows = Free("deleteRows", true),
            SelectLocked = Free("selectLockedCells", false), SelectUnlocked = Free("selectUnlockedCells", false), Sort = Free("sort", true), AutoFilter = Free("autoFilter", true), PivotTables = Free("pivotTables", true),
            Objects = Free("objects", false), Scenarios = Free("scenarios", false), Key = e["hashValue"] is { Length: > 0 } hash ? new SheetKey(e["algorithmName"] ?? "", hash, e["saltValue"], e.Int("spinCount") ?? 0) : e["password"] is { Length: > 0 } old ? new SheetKey(null, old) : null,
        };
        p.SetSource(xml[e.Start..e.End]);
        return p;
    }

    // ───────────── filters ─────────────

    private static AutoFilter Sorting(AutoFilter f, XElem? e, string xml)
    {
        if (e is null || e.Bool("columnSort") == true) return f;
        var list = new List<SortCondition>();
        foreach (var c in e.ChildrenNamed("x:sortCondition"))
        {
            if (CellRange.Parse(c["ref"]) is not { } r || r.Left < f.Range.Left || r.Left > f.Range.Right) continue;
            var special = c["sortBy"] is not (null or "value") || c["customList"] is not null;
            list.Add(new SortCondition(r.Left - f.Range.Left, c.Bool("descending") ?? false, special ? xml[c.Start..c.ContentStart] : null));
        }
        return f with { Conditions = Seq<SortCondition>.Of(list), SortMatchCase = list.Count > 0 && (e.Bool("caseSensitive") ?? false) };
    }

    /// <param name="sorted">A table's sortState, which stands behind its filter; a sheet's stands inside.</param>
    public static AutoFilter? Filter(XElem e, string xml, Seq<DiffStyle> diffs, XElem? sorted = null)
    {
        if (CellRange.Parse(e["ref"]) is not { } range) return null;
        var columns = new List<FilterColumn>();
        foreach (var c in e.ChildrenNamed("x:filterColumn"))
        {
            FilterCriteria? criteria = null;
            foreach (var k in c.Children)
                criteria = k.Name switch
                {
                    "x:filters" => new ValueFilter(Seq<string>.Of(k.ChildrenNamed("x:filter").Select(f => f["val"] ?? "")), k.Bool("blank") ?? false,
                        Seq<DateGroup>.Of(k.ChildrenNamed("x:dateGroupItem").Select(d => new DateGroup(d["dateTimeGrouping"] ?? "day", d.Int("year") ?? 0, d.Int("month") ?? 0, d.Int("day") ?? 0, d.Int("hour") ?? 0, d.Int("minute") ?? 0, d.Int("second") ?? 0)))),
                    "x:customFilters" => Custom(k),
                    "x:top10" => new Top10Filter(k.Double("val") ?? 10, k.Bool("percent") ?? false, !(k.Bool("top") ?? true)) { Border = k.Double("filterVal") },
                    "x:dynamicFilter" => new DynamicFilter(k["type"] ?? "null") { Value = k.Double("val"), MaxValue = k.Double("maxVal") },
                    "x:colorFilter" => Color(k),
                    "x:iconFilter" => new IconFilter(k["iconSet"] ?? "3Arrows", k.Int("iconId")),
                    _ => criteria,
                };
            columns.Add(new FilterColumn(c.Int("colId") ?? 0, criteria) { HideButton = c.Bool("hiddenButton") == true || c.Bool("showButton") == false });
        }
        // in a sheet the last sorting stands inside, in a table behind
        var f = Sorting(new AutoFilter(range) { Columns = Seq<FilterColumn>.Of(columns) }, e.Child("x:sortState") ?? sorted, xml);
        f.SetSource(xml[e.Start..e.End]);
        return f;

        ColorFilter Color(XElem k)
        {
            var id = k.Int("dxfId");
            var font = k.Bool("cellColor") == false;
            var d = id is { } i && i < diffs.Count ? diffs[i] : null;
            return new ColorFilter(d is null ? SheetColor.None : font ? d.FontColor.IsSet ? d.FontColor : d.FillColor : d.FillColor, font) { Dxf = id };
        }

        static FilterCriteria? Custom(XElem k)
        {
            var list = k.ChildrenNamed("x:customFilter").ToArray();
            if (list.Length == 0) return null;
            return new CustomFilter(Op(list[0]["operator"]), list[0]["val"] ?? "", k.Bool("and") ?? false, list.Length > 1 ? Op(list[1]["operator"]) : null, list.Length > 1 ? list[1]["val"] ?? "" : null);
        }

        static CompareOp Op(string? o) => o switch
        {
            "notEqual" => CompareOp.NotEqual, "greaterThan" => CompareOp.Greater, "greaterThanOrEqual" => CompareOp.GreaterOrEqual, "lessThan" => CompareOp.Less, "lessThanOrEqual" => CompareOp.LessOrEqual, _ => CompareOp.Equal,
        };
    }

    // ───────────── validations ─────────────

    private static CompareOp Operator(string? o, CompareOp missing) => o switch
    {
        "between" => CompareOp.Between, "notBetween" => CompareOp.NotBetween, "equal" => CompareOp.Equal, "notEqual" => CompareOp.NotEqual, "greaterThan" => CompareOp.Greater, "lessThan" => CompareOp.Less,
        "greaterThanOrEqual" => CompareOp.GreaterOrEqual, "lessThanOrEqual" => CompareOp.LessOrEqual, _ => missing,
    };

    private static DataValidation Validation(XElem d, Seq<CellRange> ranges, string? f1, string? f2, bool extended) =>
        new(d["type"] switch
        {
            "whole" => ValidationKind.Whole, "decimal" => ValidationKind.Decimal, "list" => ValidationKind.List, "date" => ValidationKind.Date, "time" => ValidationKind.Time, "textLength" => ValidationKind.TextLength,
            "custom" => ValidationKind.Custom, _ => ValidationKind.Any,
        }, ranges)
        {
            Operator = Operator(d["operator"], CompareOp.Between), Formula1 = f1, Formula2 = f2, AllowBlank = d.Bool("allowBlank") ?? false, DropDown = !(d.Bool("showDropDown") ?? false),
            ShowPrompt = d.Bool("showInputMessage") ?? false, ShowError = d.Bool("showErrorMessage") ?? false,
            Alert = d["errorStyle"] switch { "warning" => ValidationAlert.Warning, "information" => ValidationAlert.Information, _ => ValidationAlert.Stop },
            PromptTitle = Un(d["promptTitle"]), Prompt = Un(d["prompt"]), ErrorTitle = Un(d["errorTitle"]), Error = Un(d["error"]), Extended = extended,
        };

    private static string? Un(string? s) => s is null ? null : Utf8Numbers.Unescape(s);

    // ───────────── conditional formats ─────────────

    private static ConditionalFormat? Rule(XElem r, Seq<CellRange> ranges, Seq<DiffStyle> diffs, bool pivot)
    {
        if (KindOf(r["type"]) is not { } kind) return null;
        var rule = Common(r, kind, ranges) with
        {
            Style = r.Int("dxfId") is { } id && id >= 0 && id < diffs.Count ? diffs[id] : null, Pivot = pivot,
            Formulas = Seq<string>.Of(r.ChildrenNamed("x:formula").Select(f => f.Text)),
        };
        if (r.Child("x:colorScale") is { } cs)
            rule = rule with { ColorScale = new ColorScaleRule(Seq<RuleThreshold>.Of(cs.ChildrenNamed("x:cfvo").Select(Threshold)), Seq<SheetColor>.Of(cs.ChildrenNamed("x:color").Select(StylesReader.Color))) };
        if (r.Child("x:dataBar") is { } db)
        {
            var points = db.ChildrenNamed("x:cfvo").Select(Threshold).ToArray();
            if (points.Length >= 2)
                rule = rule with
                {
                    DataBar = new DataBarRule(points[0], points[1], StylesReader.Color(db.Child("x:color")))
                    {
                        ShowValue = db.Bool("showValue") ?? true, MinLength = db.Int("minLength") ?? 10, MaxLength = db.Int("maxLength") ?? 90, ExtendedId = r.Child("x:extLst")?.Descendant("x14:id")?.Text.Trim(),
                    },
                };
        }
        if (r.Child("x:iconSet") is { } ic) rule = rule with { IconSet = Icons(ic, "x:cfvo") };
        return rule;
    }

    private static IconSetRule Icons(XElem e, string cfvo) => new(e["iconSet"] ?? "3TrafficLights1", Seq<RuleThreshold>.Of(e.ChildrenNamed(cfvo).Select(Threshold)))
    {
        ShowValue = e.Bool("showValue") ?? true, Reverse = e.Bool("reverse") ?? false, Custom = Seq<IconRef>.Of(e.ChildrenNamed("x14:cfIcon").Select(i => new IconRef(i["iconSet"] ?? "NoIcons", i.Int("iconId") ?? 0))),
    };

    private static ConditionalFormat Common(XElem r, RuleKind kind, Seq<CellRange> ranges) => new(kind, ranges)
    {
        Priority = r.Int("priority") ?? int.MaxValue, StopIfTrue = r.Bool("stopIfTrue") ?? false, Operator = Operator(r["operator"], CompareOp.Between), Text = Un(r["text"]), Rank = r.Int("rank") ?? 10,
        Percent = r.Bool("percent") ?? false, Bottom = r.Bool("bottom") ?? false, Below = r.Bool("aboveAverage") == false, EqualAverage = r.Bool("equalAverage") ?? false, StdDev = r.Int("stdDev") ?? 0, TimePeriod = r["timePeriod"],
    };

    private static RuleKind? KindOf(string? type) => type switch
    {
        "cellIs" => RuleKind.CellIs, "expression" => RuleKind.Expression, "colorScale" => RuleKind.ColorScale, "dataBar" => RuleKind.DataBar, "iconSet" => RuleKind.IconSet, "top10" => RuleKind.Top10,
        "aboveAverage" => RuleKind.AboveAverage, "uniqueValues" => RuleKind.UniqueValues, "duplicateValues" => RuleKind.DuplicateValues, "containsText" => RuleKind.ContainsText, "notContainsText" => RuleKind.NotContainsText,
        "beginsWith" => RuleKind.BeginsWith, "endsWith" => RuleKind.EndsWith, "containsBlanks" => RuleKind.ContainsBlanks, "notContainsBlanks" => RuleKind.NotContainsBlanks, "containsErrors" => RuleKind.ContainsErrors,
        "notContainsErrors" => RuleKind.NotContainsErrors, "timePeriod" => RuleKind.TimePeriod, _ => null,
    };

    private static RuleThreshold Threshold(XElem e) => new(e["type"] switch
    {
        "percent" => ThresholdKind.Percent, "max" => ThresholdKind.Max, "min" => ThresholdKind.Min, "formula" => ThresholdKind.Formula, "percentile" => ThresholdKind.Percentile, "autoMin" => ThresholdKind.AutoMin,
        "autoMax" => ThresholdKind.AutoMax, _ => ThresholdKind.Number,
    }, e["val"] ?? e.Child("xm:f")?.Text, e.Bool("gte") ?? true);

    // ───────────── newer features in the extension list ─────────────

    private static void Extension(Worksheet s, XElem ext, string xml, List<ConditionalFormat> rules, List<DataValidation> validations)
    {
        foreach (var e in ext.Children)
            switch (e.Name)
            {
                case "x14:conditionalFormattings":
                    foreach (var cf in e.ChildrenNamed("x14:conditionalFormatting"))
                    {
                        var ranges = Ranges(cf.Child("xm:sqref")?.Text);
                        foreach (var r in cf.ChildrenNamed("x14:cfRule")) Rule14(r, ranges, xml, rules, cf.Bool("pivot") ?? false);
                    }
                    break;
                case "x14:dataValidations":
                    foreach (var d in e.ChildrenNamed("x14:dataValidation"))
                    {
                        var v = Validation(d, Ranges(d.Child("xm:sqref")?.Text), d.Child("x14:formula1")?.Child("xm:f")?.Text, d.Child("x14:formula2")?.Child("xm:f")?.Text, true);
                        v.SetSource(xml[d.Start..d.End]);
                        validations.Add(v);
                    }
                    break;
                case "x14:sparklineGroups":
                    s.Sparklines = Seq<SparklineGroup>.Of(e.ChildrenNamed("x14:sparklineGroup").Select(g => Sparkline(g, xml)));
                    break;
            }
    }

    private static void Rule14(XElem r, Seq<CellRange> ranges, string xml, List<ConditionalFormat> rules, bool pivot)
    {
        if (r["type"] == "dataBar" && r.Child("x14:dataBar") is { } b)
        {
            // the second half of a rule read before
            var at = rules.FindIndex(x => x.DataBar?.ExtendedId is { } id && string.Equals(id, r["id"], StringComparison.OrdinalIgnoreCase));
            var points = b.ChildrenNamed("x14:cfvo").Select(Threshold).ToArray();
            var old = at >= 0 ? rules[at].DataBar! : new DataBarRule(new RuleThreshold(ThresholdKind.AutoMin), new RuleThreshold(ThresholdKind.AutoMax), StylesReader.Color(b.Child("x14:fillColor"))) { ExtendedId = r["id"] };
            var bar = old with
            {
                Min = points.Length > 0 ? points[0] : old.Min, Max = points.Length > 1 ? points[1] : old.Max, MinLength = b.Int("minLength") ?? 10, MaxLength = b.Int("maxLength") ?? 90, Gradient = b.Bool("gradient") ?? true,
                BorderColor = b.Bool("border") == true ? StylesReader.Color(b.Child("x14:borderColor")) : SheetColor.None,
                NegativeColor = b.Bool("negativeBarColorSameAsPositive") == true ? old.Color : StylesReader.Color(b.Child("x14:negativeFillColor")),
                NegativeBorderColor = b.Bool("border") != true ? SheetColor.None : b.Bool("negativeBarBorderColorSameAsPositive") == false ? StylesReader.Color(b.Child("x14:negativeBorderColor")) : StylesReader.Color(b.Child("x14:borderColor")),
                Axis = b["axisPosition"] switch { "middle" => BarAxis.Middle, "none" => BarAxis.None, _ => BarAxis.Automatic }, AxisColor = StylesReader.Color(b.Child("x14:axisColor")),
                RightToLeft = b["direction"] switch { "leftToRight" => false, "rightToLeft" => true, _ => null },
            };
            if (at >= 0)
            {
                var source = rules[at].SourceXml;
                rules[at] = rules[at] with { DataBar = bar };
                if (source is not null) rules[at].SetSource(source);
                return;
            }
            var alone = Common(r, RuleKind.DataBar, ranges) with { DataBar = bar, Extended = true, Pivot = pivot };
            alone.SetSource(xml[r.Start..r.End]);
            rules.Add(alone);
            return;
        }
        if (KindOf(r["type"]) is not { } kind) return;
        var rule = Common(r, kind, ranges) with
        {
            Extended = true, Pivot = pivot, Formulas = Seq<string>.Of(r.ChildrenNamed("xm:f").Select(f => f.Text)), Style = r.Child("x14:dxf") is { } d ? StylesReader.Diff(d) : null,
            IconSet = r.Child("x14:iconSet") is { } i ? Icons(i, "x14:cfvo") : null,
            ColorScale = r.Child("x14:colorScale") is { } c ? new ColorScaleRule(Seq<RuleThreshold>.Of(c.ChildrenNamed("x14:cfvo").Select(Threshold)), Seq<SheetColor>.Of(c.ChildrenNamed("x14:color").Select(StylesReader.Color))) : null,
        };
        rule.SetSource(xml[r.Start..r.End]);
        rules.Add(rule);
    }

    private static SparklineGroup Sparkline(XElem g, string xml)
    {
        SheetColor C(string name) => StylesReader.Color(g.Child(name));
        var r = new SparklineGroup(g["type"] switch { "column" => SparklineKind.Column, "stacked" => SparklineKind.WinLoss, _ => SparklineKind.Line },
            Seq<Sparkline>.Of((g.Child("x14:sparklines")?.ChildrenNamed("x14:sparkline") ?? []).Select(x => (At: Ranges(x.Child("xm:sqref")?.Text), Source: x.Child("xm:f")?.Text)).Where(x => x.At.Count > 0).Select(x => new Sparkline(x.At[0].TopLeft, x.Source))))
        {
            LineWeight = g.Double("lineWeight") ?? 0.75, Color = C("x14:colorSeries"), NegativeColor = C("x14:colorNegative"), AxisColor = C("x14:colorAxis"), MarkerColor = C("x14:colorMarkers"), FirstColor = C("x14:colorFirst"),
            LastColor = C("x14:colorLast"), HighColor = C("x14:colorHigh"), LowColor = C("x14:colorLow"), Markers = g.Bool("markers") ?? false, High = g.Bool("high") ?? false, Low = g.Bool("low") ?? false,
            First = g.Bool("first") ?? false, Last = g.Bool("last") ?? false, Negative = g.Bool("negative") ?? false, ShowAxis = g.Bool("displayXAxis") ?? false, RightToLeft = g.Bool("rightToLeft") ?? false,
            EmptyCells = g["displayEmptyCellsAs"] ?? "zero", MinAxis = g["minAxisType"] ?? "individual", MaxAxis = g["maxAxisType"] ?? "individual", ManualMin = g.Double("manualMin"), ManualMax = g.Double("manualMax"),
        };
        r.SetSource(xml[g.Start..g.End]);
        return r;
    }

    internal static string Invariant(double v) => v.ToString("R", CultureInfo.InvariantCulture);
}
