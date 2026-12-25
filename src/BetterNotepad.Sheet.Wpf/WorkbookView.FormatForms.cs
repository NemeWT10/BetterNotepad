using System.Windows;
using System.Windows.Controls;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Wpf.Controls;
using BetterNotepad.Office.Wpf.Ribbon;
using BetterNotepad.Sheet.Formulas;
using BetterNotepad.Sheet.Wpf.Controls;

namespace BetterNotepad.Sheet.Wpf;

/// <summary>The larger forms with pages: format of cells and page setup.</summary>
public sealed partial class WorkbookView
{
    private static readonly HorizontalAlign[] Across = Enum.GetValues<HorizontalAlign>();
    private static readonly VerticalAlign[] Upright = [VerticalAlign.Top, VerticalAlign.Center, VerticalAlign.Bottom, VerticalAlign.Justify, VerticalAlign.Distributed];
    private static readonly UnderlineKind[] Underlines = Enum.GetValues<UnderlineKind>();
    private static readonly FillPattern[] Patterns = Enum.GetValues<FillPattern>();

    private ColorField ColorOf(SheetColor color, string empty) => new(SheetCommands.ToRibbon(color, _book!.Palette), empty, Forms.Labels, Forms.Memory, _book.Theme);

    private FormCustom Color(string key, string label, ColorField field) => new(key, _l[label], field, () => SheetCommands.ToSheet(field.Value));

    // ───────────── format of cells ─────────────

    private void OpenFormat(int page)
    {
        var book = _book!;
        var sheet = Sheet!;
        var a = Selection!.Active;
        var ranges = SelectedShown;
        var s = sheet.Style(a.Row, a.Column);
        FormPage Page(string id, params FormField[] fields) => new(_l["format." + id], fields);
        FormNumber Number(string key, string label, double value, double min, double max, RibbonUnit unit = RibbonUnit.None) => new(key, _l[label], value, unit, min, max);

        var number = new NumberPicker(_l, book.Culture, s.NumberFormat, sheet.Value(a.Row, a.Column), book.Date1904);

        var fonts = FormFields.Combo([s.Font.Name], 0);
        FontCatalog.All().ContinueWith(t =>
        {
            // the names come from the disk: the list fills a moment later
            foreach (var n in t.Result)
                if (n != s.Font.Name) fonts.Items.Add(n);
            fonts.Items.SortDescriptions.Add(new System.ComponentModel.SortDescription("", System.ComponentModel.ListSortDirection.Ascending));
        }, CancellationToken.None, TaskContinuationOptions.OnlyOnRanToCompletion, TaskScheduler.FromCurrentSynchronizationContext());

        // a solid fill keeps its color in front; a pattern has its lines there and the ground behind
        var patterned = s.Fill.Pattern is not (FillPattern.None or FillPattern.Solid);
        ColorField ink = ColorOf(s.Font.Color, "color.auto"), fill = ColorOf(patterned ? s.Fill.Background : s.Fill.IsNone ? SheetColor.None : s.Fill.Foreground, "color.none"),
            over = ColorOf(patterned ? s.Fill.Foreground : SheetColor.None, "color.auto");
        var line = ColorOf(SheetColor.Auto, "color.auto");
        var borders = new BorderPicker(_l, EdgesOf(sheet, Selection.Current), line, () => SheetCommands.ToSheet(line.Value) is { IsSet: true } c ? c : SheetColor.Auto,
            c => book.Palette.Resolve(c) ?? Rgba.Black);
        var merged = sheet.MergeAt(a.Row, a.Column) is not null;

        OpenForm(new FormSpec(_l["format.title"], [], _l["ok"], v => TryAll("Format", () =>
        {
            if (v["number"] is string { Length: > 0 } code) Editor.SetNumberFormat(sheet, ranges, code);
            var changes = new List<Func<CellStyle, CellStyle>>();
            // what was not touched stays as it is in every cell of the selection
            void Set<T>(string key, T before, Func<T, Func<CellStyle, CellStyle>> change)
            {
                if (v[key] is T now && !EqualityComparer<T>.Default.Equals(now, before)) changes.Add(change(now));
            }
            static Func<CellStyle, CellStyle> Al(Func<CellAlignment, CellAlignment> f) => x => x with { Alignment = f(x.Alignment) };
            static Func<CellStyle, CellStyle> Fo(Func<CellFont, CellFont> f) => x => x with { Font = f(x.Font) };
            var al = s.Alignment;
            Set("horizontal", Array.IndexOf(Across, al.Horizontal), n => Al(x => x with { Horizontal = Across[n] }));
            Set("vertical", Array.IndexOf(Upright, al.Vertical), n => Al(x => x with { Vertical = Upright[n] }));
            Set("indent", (double)al.Indent, n => Al(x => x with { Indent = (int)n, Horizontal = n > 0 && x.Horizontal is HorizontalAlign.General or HorizontalAlign.Center ? HorizontalAlign.Left
                : x.Horizontal }));
            if ((bool)v["stacked"] != (al.Rotation == CellAlignment.Stacked) || (double)v["rotation"] != RotationOf(al)) changes.Add(Al(x =>
                x with { Rotation = (bool)v["stacked"] ? CellAlignment.Stacked : (int)Math.Round((double)v["rotation"]) }));
            Set("wrap", al.Wrap, n => Al(x => x with { Wrap = n }));
            Set("shrink", al.ShrinkToFit, n => Al(x => x with { ShrinkToFit = n }));
            var f = s.Font;
            Set("font", f.Name, n => Fo(x => x with { Name = n, Scheme = FontScheme.None }));
            Set("size", f.Size, n => Fo(x => x with { Size = n }));
            Set("bold", f.Bold, n => Fo(x => x with { Bold = n }));
            Set("italic", f.Italic, n => Fo(x => x with { Italic = n }));
            Set("strike", f.Strike, n => Fo(x => x with { Strike = n }));
            Set("underline", (int)f.Underline, n => Fo(x => x with { Underline = Underlines[n] }));
            Set("script", (int)f.Script, n => Fo(x => x with { Script = (ScriptPosition)n }));
            if (ink.Touched) changes.Add(Fo(x => x with { Color = v["ink"] is SheetColor { IsSet: true } c ? c : SheetColor.Theme(1) }));
            var pattern = Patterns[(int)v["pattern"]];
            if (fill.Touched || over.Touched || pattern != s.Fill.Pattern)
            {
                SheetColor ground = (SheetColor)v["fill"], lines = (SheetColor)v["over"];
                var n = pattern is not (FillPattern.None or FillPattern.Solid) ? new CellFill { Pattern = pattern, Foreground = lines.IsSet ? lines : SheetColor.Auto, Background = ground.IsSet
                    ? ground : SheetColor.Indexed(65) }
                    : ground.IsSet && (pattern == FillPattern.Solid || fill.Touched) ? CellFill.Solid(ground) : CellFill.None;
                changes.Add(x => x with { Fill = n });
            }
            Set("locked", s.Locked, n => x => x with { Locked = n });
            Set("hidden", s.FormulaHidden, n => x => x with { FormulaHidden = n });
            if (changes.Count > 0) Editor.SetFormat(sheet, ranges, x => changes.Aggregate(x, static (y, change) => change(y)));
            foreach (var (edge, to) in borders.Changes) Editor.SetBorders(sheet, ranges, edge, to);
            if ((bool)v["merge"] == merged) return;
            if (merged) Editor.Unmerge(sheet, Selection!.Current);
            else if (!Selection!.IsSingleCell) Editor.Merge(sheet, Selection.Current);
        }))
        {
            Page = page,
            Pages =
            [
                Page("number", new FormCustom("number", _l["format.number"], number, () => number.Code ?? "") { Wide = true }),
                Page("align", Pick("horizontal", "format.horizontal", Across.Select(x => _l["align." + x]), Array.IndexOf(Across, s.Alignment.Horizontal)),
                    Pick("vertical", "format.vertical", Upright.Select(x => _l["valign." + x]), Array.IndexOf(Upright, s.Alignment.Vertical)),
                    Number("indent", "format.indent", s.Alignment.Indent, 0, 250), Number("rotation", "format.rotation", RotationOf(s.Alignment), -90, 90),
                        new FormCheck("stacked", _l["format.stacked"], s.Alignment.Rotation == CellAlignment.Stacked), new FormCheck("wrap", _l["format.wrap"], s.Alignment.Wrap),
                    new FormCheck("shrink", _l["format.shrink"], s.Alignment.ShrinkToFit), new FormCheck("merge", _l["format.merge"], merged)),
                Page("font", new FormCustom("font", _l["format.font"], fonts, () => fonts.SelectedItem as string ?? s.Font.Name),
                    Number("size", "format.size", s.Font.Size, 1, 409, RibbonUnit.Points), Color("ink", "format.color", ink),
                    Pick("underline", "format.underline", Underlines.Select(x => _l["underline." + x]), (int)s.Font.Underline),
                    new FormChoice("script", _l["format.script"], [_l["script.none"], _l["script.super"], _l["script.sub"]], (int)s.Font.Script),
                        new FormCheck("bold", _l["format.bold"], s.Font.Bold), new FormCheck("italic", _l["format.italic"], s.Font.Italic),
                        new FormCheck("strike", _l["format.strike"], s.Font.Strike)),
                Page("border", new FormCustom("border", _l["format.border"], borders, static () => "") { Wide = true }),
                Page("fill", Color("fill", "format.fill.color", fill), Pick("pattern", "format.fill.pattern", Patterns.Select(x => _l["pattern." + x]), (int)s.Fill.Pattern),
                    Color("over", "format.fill.lines", over)),
                Page("protection", new FormCheck("locked", _l["format.locked"], s.Locked), new FormCheck("hidden", _l["format.hidden"], s.FormulaHidden), new FormNote(_l["format.protection.note"])),
            ],
        });

        static double RotationOf(CellAlignment x) => x.Rotation == CellAlignment.Stacked ? 0 : x.Rotation;
    }

    /// <summary>The lines around and inside a range, read from its corners.</summary>
    private static Dictionary<BorderEdges, BorderLine> EdgesOf(Worksheet sheet, CellRange r)
    {
        CellBorder first = sheet.Style(r.Top, r.Left).Border, last = sheet.Style(r.Bottom, r.Right).Border;
        BorderLine Of(BorderLine own, int row, int column, Func<CellBorder, BorderLine> neighbour) => own.IsSet || row is < 0 or >= CellRef.MaxRows || column is < 0 or >= CellRef.MaxColumns ? own
            : neighbour(sheet.Style(row, column).Border);
        var edges = new Dictionary<BorderEdges, BorderLine>
        {
            [BorderEdges.Top] = Of(first.Top, r.Top - 1, r.Left, static b => b.Bottom), [BorderEdges.Bottom] = Of(last.Bottom, r.Bottom + 1, r.Right, static b => b.Top),
            [BorderEdges.Left] = Of(first.Left, r.Top, r.Left - 1, static b => b.Right), [BorderEdges.Right] = Of(last.Right, r.Bottom, r.Right + 1, static b => b.Left),
        };
        if (r.Rows > 1) edges[BorderEdges.InsideHorizontal] = Of(first.Bottom, r.Top + 1, r.Left, static b => b.Top);
        if (r.Columns > 1) edges[BorderEdges.InsideVertical] = Of(first.Right, r.Top, r.Left + 1, static b => b.Left);
        edges[BorderEdges.DiagonalUp] = first.DiagonalUp ? first.Diagonal : default;
        edges[BorderEdges.DiagonalDown] = first.DiagonalDown ? first.Diagonal : default;
        return edges;
    }

    // ───────────── page setup ─────────────

    private static readonly (string Name, int Number)[] Papers = [("A4", 9), ("A3", 8), ("A5", 11), ("B5", 13), ("Letter", 1), ("Legal", 5), ("Executive", 7), ("Tabloid", 3)];

    private void OpenPage(int page)
    {
        var sheet = Sheet!;
        var p = sheet.Page;
        // a paper the list does not know stays in it under its number
        (string Name, int Number)[] papers = Papers.Any(x => x.Number == p.Paper) ? Papers : [.. Papers, ("#" + p.Paper, p.Paper)];
        FormNumber Cm(string key, double inches) => new(key, _l["page." + key], inches * 72, RibbonUnit.Centimeters, 0, 50);
        FormNumber Count(string key, double n, double min, double max, RibbonUnit unit = RibbonUnit.None) => new(key, _l["page." + key], n, unit, min, max);
        FormCheck Check(string key, bool on) => new(key, _l["page." + key], on);
        string[] head = HeaderParts(p.OddHeader), foot = HeaderParts(p.OddFooter);
        var (area, rows, columns) = PrintNames(sheet);
        List<FormField> texts = [];
        for (var i = 0; i < 3; i++) texts.Add(new FormText("head" + i, _l["page.head." + i], ShownCodes(head[i])));
        for (var i = 0; i < 3; i++) texts.Add(new FormText("foot" + i, _l["page.foot." + i], ShownCodes(foot[i])));
        texts.Add(new FormNote(_l.Format("page.codes", string.Join("  ", Codes.Select(c => $"[{_l["code." + c.Key]}]")))));

        OpenForm(new FormSpec(_l["pageSetup"], [], _l["ok"], v => TryAll("PageSetup", () =>
        {
            double In(string key) => Math.Round((double)v[key] / 72, 4);
            // three texts in one; what was not touched keeps its codes and fonts to the letter
            string? Joined(string key, string[] was, string? before) => Enumerable.Range(0, 3).All(i => (string)v[key + i] == ShownCodes(was[i])) ? before
                : string.Concat(Enumerable.Range(0, 3).Select(i => StoredCodes((string)v[key + i]) is { Length: > 0 } t ? "&" + "LCR"[i] + t : "")) is { Length: > 0 } all ? all : null;
            var fit = (int)v["scaling"] == 1;
            Editor.SetPageSetup(sheet, sheet.Page with
            {
                Landscape = (int)v["orientation"] == 1, Paper = papers[(int)v["paper"]].Number, FitToPage = fit, Scale = (int)Math.Round((double)v["scale"]), FitWidth = fit
                    ? (int)(double)v["wide"] : p.FitWidth, FitHeight = fit ? (int)(double)v["tall"] : p.FitHeight,
                Left = In("left"), Right = In("right"), Top = In("top"), Bottom = In("bottom"), Header = In("header"), Footer = In("footer"), CenterHorizontally = (bool)v["centerH"],
                    CenterVertically = (bool)v["centerV"],
                OddHeader = Joined("head", head, p.OddHeader), OddFooter = Joined("foot", foot, p.OddFooter), GridLines = (bool)v["grid"], Headings = (bool)v["headings"],
                    BlackAndWhite = (bool)v["gray"], OverThenDown = (int)v["order"] == 1,
            });
            if ((string)v["area"] != area) Editor.SetPrintArea(sheet, AreaOf((string)v["area"]) ?? default);
            if ((string)v["rows"] != rows || (string)v["columns"] != columns)
                Editor.SetPrintTitles(sheet, LinesOf((string)v["rows"], true) is { } r ? (r.Top, r.Bottom) : null, LinesOf((string)v["columns"], false) is { } c ? (c.Left, c.Right) : null);
            ShowPrintArea();
        }))
        {
            Page = page,
            Pages =
            [
                new(_l["page.page"], [new FormChoice("orientation", _l["page.orientation"], [_l["page.portrait"], _l["page.landscape"]], p.Landscape ? 1 : 0),
                    Pick("paper", "page.paper", papers.Select(static x => x.Name), Array.FindIndex(papers, x => x.Number == p.Paper)),
                    new FormChoice("scaling", _l["page.scaling"], [_l["page.percent"], _l["page.fit"]], p.FitToPage ? 1 : 0), Count("scale", p.Scale, 10, 400, RibbonUnit.Percent),
                        Count("wide", p.FitWidth, 0, 999), Count("tall", p.FitHeight, 0, 999), new FormNote(_l["page.fit.note"])]),
                new(_l["page.margins"], [Cm("top", p.Top), Cm("bottom", p.Bottom), Cm("left", p.Left), Cm("right", p.Right), Cm("header", p.Header), Cm("footer", p.Footer),
                    Check("centerH", p.CenterHorizontally), Check("centerV", p.CenterVertically)]),
                new(_l["page.headerFooter"], texts),
                new(_l["page.sheet"], [new FormText("area", _l["page.area"], area), new FormText("rows", _l["page.rows"], rows), new FormText("columns", _l["page.columns"], columns),
                    Check("grid", p.GridLines), Check("headings", p.Headings), Check("gray", p.BlackAndWhite),
                    new FormChoice("order", _l["page.order"], [_l["page.down"], _l["page.over"]], p.OverThenDown ? 1 : 0)]),
            ],
            Check = v => ((string)v["area"]).Trim().Length > 0 && AreaOf((string)v["area"]) is null || ((string)v["rows"]).Trim().Length > 0 && LinesOf((string)v["rows"], true) is null
                || ((string)v["columns"]).Trim().Length > 0 && LinesOf((string)v["columns"], false) is null ? _l["error.name"] : null,
        });
    }

    /// <summary>Print area and repeated rows / columns as the form shows them: "A1:F40", "1:2", "A:A".</summary>
    private (string Area, string Rows, string Columns) PrintNames(Worksheet sheet)
    {
        string area = "", rows = "", columns = "";
        foreach (var n in _book!.Names)
        {
            if (!ReferenceEquals(n.Sheet, sheet) || !n.IsBuiltIn) continue;
            var ranges = Tokenizer.Tokenize(n.Formula).Select(static t => t.Ref is { } r ? new Editing.TypedReference(0, 0, r, 0).Range : null).OfType<CellRange>().ToArray();
            if (string.Equals(n.Name, DefinedName.PrintArea, StringComparison.OrdinalIgnoreCase)) area = string.Join(ListSeparator + " ", ranges.Select(Short));
            else if (string.Equals(n.Name, DefinedName.PrintTitles, StringComparison.OrdinalIgnoreCase))
                foreach (var r in ranges)
                    if (r.Columns == CellRef.MaxColumns) rows = Short(r);
                    else columns = Short(r);
        }
        return (area, rows, columns);
    }

    /// <summary>"1:2" for whole rows, "A:B" for whole columns, else "A1:F40".</summary>
    internal static string Short(CellRange r) => r.Columns == CellRef.MaxColumns && r.Rows < CellRef.MaxRows ? $"{r.Top + 1}:{r.Bottom + 1}" : r.Rows == CellRef.MaxRows
        && r.Columns < CellRef.MaxColumns ? $"{CellRef.ColumnName(r.Left)}:{CellRef.ColumnName(r.Right)}" : r.ToString();

    /// <summary>What stands between the entries of typed lists.</summary>
    private char ListSeparator => Locale.Polish || _book!.Culture.DecimalSeparator == "," ? ';' : ',';

    private Seq<CellRange>? AreaOf(string text)
    {
        var parts = text.Split([';', ','], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        var ranges = parts.Select(x => Typed(x)).ToArray();
        if (ranges.Length == 0 || ranges.Any(r => r is null || !ReferenceEquals(r.Value.Sheet, Sheet))) return null;
        return ranges.Select(static r => r!.Value.Range).ToArray();
    }

    /// <summary>"1:2" or only "1" (rows), "A:B" or "A" (columns).</summary>
    private static CellRange? LinesOf(string text, bool rows)
    {
        text = text.Replace("$", "", StringComparison.Ordinal).Trim();
        if (text.Length == 0) return null;
        var r = CellRange.Parse(text.Contains(':') ? text : text + ":" + text);
        return r is { } x && (rows ? x.Columns == CellRef.MaxColumns : x.Rows == CellRef.MaxRows) ? r : null;
    }

    private static readonly (string Key, string Code)[] Codes = [("page", "&P"), ("pages", "&N"), ("date", "&D"), ("time", "&T"), ("file", "&F"), ("path", "&Z"), ("tab", "&A")];

    /// <summary>The left, middle and right text of a header ("&amp;L…&amp;C…&amp;R…").</summary>
    internal static string[] HeaderParts(string? header)
    {
        string[] parts = ["", "", ""];
        var to = 1; // without a mark a text stands in the middle
        for (var i = 0; i < (header?.Length ?? 0); i++)
        {
            if (header![i] != '&' || i + 1 >= header.Length)
            {
                parts[to] += header[i];
                continue;
            }
            var c = header[++i];
            if (c is 'L' or 'C' or 'R') to = c == 'L' ? 0 : c == 'C' ? 1 : 2;
            else if (c == '"')
            {
                // a font name may hold any letters
                var end = header.IndexOf('"', i + 1);
                if (end < 0) end = header.Length - 1;
                parts[to] += header[(i - 1)..(end + 1)];
                i = end;
            }
            else parts[to] += "&" + c;
        }
        return parts;
    }

    private string ShownCodes(string text) => Codes.Aggregate(text.Replace("&&", "\0", StringComparison.Ordinal),
        (t, c) => t.Replace(c.Code, $"[{_l["code." + c.Key]}]", StringComparison.Ordinal)).Replace("\0", "&&", StringComparison.Ordinal);

    private string StoredCodes(string text) => Codes.Aggregate(text, (t, c) => t.Replace($"[{_l["code." + c.Key]}]", c.Code, StringComparison.OrdinalIgnoreCase));
}
