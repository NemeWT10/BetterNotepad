using System.Collections.Concurrent;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Word.Model;

public enum StyleKind { Paragraph, Character, Table, Numbering }

/// <summary>Parts of a table a table style formats separately.</summary>
public enum TablePart
{
    WholeTable, Band1Columns, Band2Columns, Band1Rows, Band2Rows, FirstColumn, LastColumn, FirstRow, LastRow,
    TopLeft, TopRight, BottomLeft, BottomRight,
}

/// <summary>What a table style says about one part of the table.</summary>
public sealed record TablePartFormat(ParaProps Para, RunProps Run, TableProps Table, RowProps Row, CellProps Cell);

public sealed record Style
{
    public required string Id { get; init; }
    public required StyleKind Kind { get; init; }
    public string Name { get; init; } = "";
    public string? BasedOn { get; init; }
    public string? Next { get; init; }
    public string? Link { get; init; }
    public bool IsDefault { get; init; }
    public ParaProps Para { get; init; } = ParaProps.Empty;
    public RunProps Run { get; init; } = RunProps.Empty;
    /// <summary>Table styles only.</summary>
    public IReadOnlyDictionary<TablePart, TablePartFormat>? TableParts { get; init; }
    public int Priority { get; init; } = 99;
    public bool Hidden { get; init; }
    public bool SemiHidden { get; init; }
    public bool Quick { get; init; }
    /// <summary>Made by a user rather than built in.</summary>
    public bool Custom { get; init; }
    /// <summary>The element as in styles.xml; null once it was changed or made here.</summary>
    public string? Raw { get; init; }
}

/// <summary>The formatting a table style gives the content of one cell. Shared: cells with the same conditions have the same instance.</summary>
public sealed class TableContext
{
    public required ParaProps Para { get; init; }
    public required RunProps Run { get; init; }
    public required CellProps Cell { get; init; }
}

/// <summary>Styles and document defaults of a document, and the resolver from "as written" to "as drawn". Immutable; safe from any thread.</summary>
public sealed class StyleSheet
{
    private readonly Dictionary<string, Style> _byId = new(StringComparer.Ordinal);
    private readonly ConcurrentDictionary<(ParaProps, TableContext?), ParaFormat> _paraCache = new();
    private readonly ConcurrentDictionary<(RunProps, string?, TableContext?), RunFormat> _runCache = new();
    private readonly ConcurrentDictionary<string, Style[]> _chains = new(StringComparer.Ordinal);
    private readonly ConcurrentDictionary<(string, int), TableContext> _tableContexts = new();
    private readonly Numbering _numbering;
    private readonly Theme _theme;

    public StyleSheet(IEnumerable<Style> styles, ParaProps defaultPara, RunProps defaultRun, Numbering numbering, Theme theme)
    {
        foreach (var s in styles) _byId.TryAdd(s.Id, s);
        DefaultPara = defaultPara;
        DefaultRun = defaultRun;
        _numbering = numbering;
        _theme = theme;
        DefaultParagraphStyle = _byId.Values.FirstOrDefault(s => s is { Kind: StyleKind.Paragraph, IsDefault: true })?.Id;
        DefaultTableStyle = _byId.Values.FirstOrDefault(s => s is { Kind: StyleKind.Table, IsDefault: true })?.Id;
    }

    public ParaProps DefaultPara { get; }
    public RunProps DefaultRun { get; }
    public string? DefaultParagraphStyle { get; }
    public string? DefaultTableStyle { get; }
    public IReadOnlyCollection<Style> All => _byId.Values;

    public Style? Get(string? id) => id is not null && _byId.TryGetValue(id, out var s) ? s : null;

    /// <summary>A style by its (English, built-in) name such as "heading 1", whatever its id is in this language.</summary>
    public Style? ByName(string name, StyleKind kind = StyleKind.Paragraph) =>
        _byId.Values.FirstOrDefault(s => s.Kind == kind && string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));

    public StyleSheet With(IEnumerable<Style> changedOrNew, ParaProps? defaultPara = null, RunProps? defaultRun = null, Numbering? numbering = null, Theme? theme = null)
    {
        var all = new Dictionary<string, Style>(_byId, StringComparer.Ordinal);
        foreach (var s in changedOrNew) all[s.Id] = s;
        return new StyleSheet(all.Values, defaultPara ?? DefaultPara, defaultRun ?? DefaultRun, numbering ?? _numbering, theme ?? _theme);
    }

    /// <summary>The sheet without some styles; what was based on them is then based on nothing.</summary>
    public StyleSheet Without(IReadOnlyCollection<string> ids) =>
        new(_byId.Values.Where(s => !ids.Contains(s.Id)), DefaultPara, DefaultRun, _numbering, _theme);

    /// <summary>The style and what it is based on, the base first.</summary>
    public Style[] Chain(string? id)
    {
        if (id is null) return [];
        return _chains.GetOrAdd(id, static (key, self) =>
        {
            var list = new List<Style>();
            for (var s = self.Get(key); s is not null && list.Count < 32 && !list.Contains(s); s = self.Get(s.BasedOn)) list.Add(s);
            list.Reverse();
            return [.. list];
        }, this);
    }

    // ───────────── paragraphs ─────────────

    public ParaFormat Resolve(ParaProps direct, TableContext? table = null) => _paraCache.GetOrAdd((direct, table), static (k, self) => self.ResolveNew(k.Item1, k.Item2), this);

    private ParaFormat ResolveNew(ParaProps direct, TableContext? table)
    {
        var styleId = Get(direct.Style) is { Kind: StyleKind.Paragraph } ? direct.Style : DefaultParagraphStyle;
        var p = DefaultPara;
        if (table is not null) p = p.With(table.Para);
        int? num = null, level = null;
        foreach (var s in Chain(styleId)) p = Layer(p, s.Para, s.Id, ref num, ref level);
        p = Layer(p, direct, null, ref num, ref level);
        return new ParaFormat(p, styleId, num is > 0 ? num.Value : 0, level ?? 0, num is > 0 ? _numbering.Level(num.Value, level ?? 0) : null);
    }

    /// <summary>
    /// One step up: where a list is attached, the indents of its level come first and the layer's own ones win over them.
    /// </summary>
    private ParaProps Layer(ParaProps under, ParaProps layer, string? styleId, ref int? num, ref int? level)
    {
        if (layer.NumId is not null || layer.NumLevel is not null)
        {
            num = layer.NumId ?? num;
            level = layer.NumLevel ?? (styleId is not null && num is > 0 ? _numbering.LevelOfStyle(num.Value, styleId) : null) ?? level ?? 0;
            if (num is > 0 && _numbering.Level(num.Value, level.Value) is { } l) under = under.With(l.Para with { NumId = null, NumLevel = null, Style = null });
            else if (layer.NumId == 0) under = under with { IndentStart = null, IndentFirst = null };
        }
        return under.With(layer);
    }

    // ───────────── text ─────────────

    /// <summary>The formatting of text as drawn. <paramref name="paragraphStyle"/> = <see cref="ParaFormat.StyleId"/> of its paragraph.</summary>
    public RunFormat Resolve(RunProps direct, string? paragraphStyle, TableContext? table = null) =>
        _runCache.GetOrAdd((direct, paragraphStyle, table), static (k, self) => self.ResolveNew(k.Item1, k.Item2, k.Item3), this);

    private RunFormat ResolveNew(RunProps direct, string? paragraphStyle, TableContext? table)
    {
        var tableRun = table?.Run ?? RunProps.Empty;
        var para = Flatten(Chain(paragraphStyle));
        var character = Get(direct.Style) is { Kind: StyleKind.Character } ? Flatten(Chain(direct.Style)) : RunProps.Empty;
        var p = DefaultRun.With(tableRun).With(para).With(character).With(direct);
        return new RunFormat(p, _theme)
        {
            Bold = Toggle(x => x.Bold), Italic = Toggle(x => x.Italic), BoldComplex = Toggle(x => x.BoldComplex), ItalicComplex = Toggle(x => x.ItalicComplex),
            Caps = Toggle(x => x.Caps), SmallCaps = Toggle(x => x.SmallCaps), Strike = Toggle(x => x.Strike), DoubleStrike = Toggle(x => x.DoubleStrike),
            Hidden = Toggle(x => x.Hidden), Outline = Toggle(x => x.Outline), Shadow = Toggle(x => x.Shadow), Emboss = Toggle(x => x.Emboss), Imprint = Toggle(x => x.Imprint),
        };

        // toggle properties: set directly = that; between styles they cancel each other out (bold in a bold heading = not bold)
        bool Toggle(Func<RunProps, bool?> get)
        {
            if (get(direct) is { } d) return d;
            bool? t = get(tableRun), a = get(para), c = get(character);
            if (t is null && a is null && c is null) return get(DefaultRun) ?? false;
            return (t ?? false) ^ (a ?? false) ^ (c ?? false);
        }

        static RunProps Flatten(Style[] chain)
        {
            var r = RunProps.Empty;
            foreach (var s in chain) r = r.With(s.Run);
            return r;
        }
    }

    // ───────────── tables ─────────────

    /// <summary>Table properties of a style with its bases (whole table part).</summary>
    public TableProps ResolveTable(TableProps direct)
    {
        var p = TableProps.Empty;
        foreach (var s in Chain(direct.Style ?? DefaultTableStyle))
            if (s.TableParts?.GetValueOrDefault(TablePart.WholeTable) is { } w) p = p.With(w.Table);
        return p.With(direct);
    }

    /// <summary>What the table's style gives a cell in the given parts of the table (weakest first, as <see cref="PartsOf"/> returns them).</summary>
    public TableContext CellContext(string? tableStyle, IReadOnlyList<TablePart> parts)
    {
        tableStyle ??= DefaultTableStyle;
        var key = 0;
        foreach (var part in parts) key |= 1 << (int)part;
        return _tableContexts.GetOrAdd((tableStyle ?? "", key), _ =>
        {
            var para = ParaProps.Empty;
            var run = RunProps.Empty;
            var cell = CellProps.Empty;
            var chain = Chain(tableStyle);
            foreach (var s in chain)
            {
                para = para.With(s.Para);
                run = run.With(s.Run);
            }
            foreach (var part in parts)
                foreach (var s in chain)
                {
                    if (s.TableParts?.GetValueOrDefault(part) is not { } f) continue;
                    para = para.With(f.Para);
                    run = run.With(f.Run);
                    cell = cell.With(f.Cell);
                }
            return new TableContext { Para = para, Run = run, Cell = cell };
        });
    }

    /// <summary>
    /// How many rows count as first rows for a table style: those repeated on every page (w:tblHeader), as long as they follow the
    /// first one directly. Bands begin below them.
    /// </summary>
    public static int HeadRows(Table table, TableLook look)
    {
        var n = look.HasFlag(TableLook.FirstRow) ? 1 : 0;
        while (n < table.Rows.Length && table.Rows[n].Props.Header == true) n++;
        return n;
    }

    /// <summary>Which parts of the table a cell belongs to, weakest first. For <paramref name="heads"/> see <see cref="HeadRows"/>.</summary>
    public static List<TablePart> PartsOf(TableLook look, int heads, int row, int rows, int column, int columns, int rowBand = 1, int columnBand = 1)
    {
        var p = new List<TablePart>(6) { TablePart.WholeTable };
        bool firstRow = look.HasFlag(TableLook.FirstRow) && row < heads, lastRow = look.HasFlag(TableLook.LastRow) && row == rows - 1 && rows > 1,
            firstCol = look.HasFlag(TableLook.FirstColumn) && column == 0, lastCol = look.HasFlag(TableLook.LastColumn) && column == columns - 1 && columns > 1;
        if (!look.HasFlag(TableLook.NoColumnBands) && !firstCol && !lastCol)
            p.Add((column - (look.HasFlag(TableLook.FirstColumn) ? 1 : 0)) / Math.Max(1, columnBand) % 2 == 0 ? TablePart.Band1Columns : TablePart.Band2Columns);
        if (!look.HasFlag(TableLook.NoRowBands) && row >= heads && !lastRow)
            p.Add((row - heads) / Math.Max(1, rowBand) % 2 == 0 ? TablePart.Band1Rows : TablePart.Band2Rows);
        if (firstCol) p.Add(TablePart.FirstColumn);
        if (lastCol) p.Add(TablePart.LastColumn);
        if (firstRow) p.Add(TablePart.FirstRow);
        if (lastRow) p.Add(TablePart.LastRow);
        if (firstRow && firstCol) p.Add(TablePart.TopLeft);
        if (firstRow && lastCol) p.Add(TablePart.TopRight);
        if (lastRow && firstCol) p.Add(TablePart.BottomLeft);
        if (lastRow && lastCol) p.Add(TablePart.BottomRight);
        return p;
    }
}

/// <summary>Paragraph formatting with every style applied. Measures in points.</summary>
public sealed class ParaFormat
{
    internal ParaFormat(ParaProps p, string? styleId, int numId, int numLevel, NumberLevel? level)
    {
        Props = p;
        StyleId = styleId;
        NumId = level is null ? 0 : numId;
        NumLevel = numLevel;
        List = level;
        Align = p.Align ?? ParaAlign.Left;
        IndentStart = (p.IndentStart ?? 0) / 20.0;
        IndentEnd = (p.IndentEnd ?? 0) / 20.0;
        IndentFirst = (p.IndentFirst ?? 0) / 20.0;
        SpaceBefore = (p.SpaceBefore ?? 0) / 20.0;
        SpaceAfter = (p.SpaceAfter ?? 0) / 20.0;
        LineRule = p.LineRule ?? LineRule.Auto;
        Line = p.Line is { } l ? LineRule == LineRule.Auto ? l / 240.0 : l / 20.0 : LineRule == LineRule.Auto ? 1 : 0;
        Tabs = p.Tabs is { } t ? [.. t.Items.Where(x => x.Kind != "clear")] : [];
    }

    /// <summary>Everything as merged, for what has no property of its own here.</summary>
    public ParaProps Props { get; }
    public string? StyleId { get; }
    /// <summary>0 = not in a list.</summary>
    public int NumId { get; }
    public int NumLevel { get; }
    public NumberLevel? List { get; }
    public ParaAlign Align { get; }
    public double IndentStart { get; }
    public double IndentEnd { get; }
    public double IndentFirst { get; }
    public double SpaceBefore { get; }
    public double SpaceAfter { get; }
    public LineRule LineRule { get; }
    /// <summary>Auto: a multiple of the line height; AtLeast / Exact: points.</summary>
    public double Line { get; }
    public TabStop[] Tabs { get; }
    public bool KeepNext => Props.KeepNext ?? false;
    public bool KeepLines => Props.KeepLines ?? false;
    public bool PageBreakBefore => Props.PageBreakBefore ?? false;
    public bool WidowControl => Props.WidowControl ?? true;
    public bool ContextualSpacing => Props.ContextualSpacing ?? false;
    public bool RightToLeft => Props.RightToLeft ?? false;
    public int OutlineLevel => Props.OutlineLevel ?? 9;
}

/// <summary>Text formatting with every style applied.</summary>
public sealed class RunFormat
{
    internal RunFormat(RunProps p, Theme theme)
    {
        Props = p;
        var f = p.Fonts;
        Ascii = ThemeFont(theme, f?.AsciiTheme) ?? f?.Ascii ?? "Times New Roman";
        HAnsi = ThemeFont(theme, f?.HAnsiTheme) ?? f?.HAnsi ?? Ascii;
        EastAsia = ThemeFont(theme, f?.EastAsiaTheme) ?? f?.EastAsia ?? Ascii;
        Complex = ThemeFont(theme, f?.ComplexTheme) ?? f?.Complex ?? Ascii;
        Size = (p.Size ?? 20) / 2.0;
        SizeComplex = (p.SizeComplex ?? p.Size ?? 20) / 2.0;
        Color = p.Color?.Resolve(theme);
        UnderlineColor = p.UnderlineColor?.Resolve(theme);
        Underline = p.Underline is null or "none" ? null : p.Underline;
        Highlight = p.Highlight is null or "none" ? null : p.Highlight;
        Superscript = p.VertAlign == "superscript";
        Subscript = p.VertAlign == "subscript";
        Raise = (p.Position ?? 0) / 2.0;
        Spacing = (p.Spacing ?? 0) / 20.0;
        Scale = Math.Clamp(p.Scale ?? 100, 1, 600) / 100.0;
        Kerning = p.Kern is > 0 && Size >= p.Kern / 2.0;
    }

    public RunProps Props { get; }
    /// <summary>Font names per script, themes resolved. Which one a character uses depends on the character.</summary>
    public string Ascii { get; }
    public string HAnsi { get; }
    public string EastAsia { get; }
    public string Complex { get; }
    /// <summary>Points.</summary>
    public double Size { get; }
    public double SizeComplex { get; }
    /// <summary>Null = automatic.</summary>
    public Rgba? Color { get; }
    public string? Underline { get; }
    public Rgba? UnderlineColor { get; }
    public string? Highlight { get; }
    public bool Superscript { get; }
    public bool Subscript { get; }
    public double Raise { get; }
    public double Spacing { get; }
    public double Scale { get; }
    public bool Kerning { get; }
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool BoldComplex { get; init; }
    public bool ItalicComplex { get; init; }
    public bool Caps { get; init; }
    public bool SmallCaps { get; init; }
    public bool Strike { get; init; }
    public bool DoubleStrike { get; init; }
    public bool Hidden { get; init; }
    public bool Outline { get; init; }
    public bool Shadow { get; init; }
    public bool Emboss { get; init; }
    public bool Imprint { get; init; }

    private static string? ThemeFont(Theme t, string? name) => (name switch
    {
        "majorAscii" or "majorHAnsi" => t.MajorLatin,
        "minorAscii" or "minorHAnsi" => t.MinorLatin,
        "majorEastAsia" => t.MajorEastAsia,
        "minorEastAsia" => t.MinorEastAsia,
        "majorBidi" => t.MajorComplex,
        "minorBidi" => t.MinorComplex,
        _ => null,
    }) is { Length: > 0 } f ? f : null;
}
