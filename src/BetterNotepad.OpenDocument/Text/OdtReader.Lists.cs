using System.Globalization;
using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtReader
{
    /// <summary>A definition of Word: the levels of one list style. Lists that count on past one another need one each.</summary>
    private sealed class Definition(OdfListStyle style, int id)
    {
        public OdfListStyle Style { get; } = style;
        public int Id { get; } = id;
        public bool IsOutline { get; init; }
    }

    /// <summary>A w:num: counts through a definition, from given numbers where it starts anew.</summary>
    private sealed record Num(int Id, Definition Definition, Dictionary<int, int> Starts);

    /// <summary>A list of the text: the paragraphs that count on. It takes a new w:num when its count is set in the middle.</summary>
    private sealed class ListRun
    {
        public required OdfListStyle Style { get; init; }
        public required Num Num { get; set; }
    }

    private readonly List<Definition> _definitions = [];
    private readonly List<Num> _nums = [];
    private readonly Dictionary<OdfListStyle, ListRun> _lastRun = [];
    private readonly Dictionary<string, ListRun> _runById = new(StringComparer.Ordinal);
    private readonly Dictionary<string, int> _bullets = new(StringComparer.Ordinal);
    private readonly StringBuilder _bulletXml = new();
    private Num? _outline;

    private Definition Define(OdfListStyle style, bool outline = false)
    {
        var d = new Definition(style, _definitions.Count) { IsOutline = outline };
        _definitions.Add(d);
        return d;
    }

    private Num NewNum(Definition definition, Dictionary<int, int>? starts = null)
    {
        var n = new Num(_nums.Count + 1, definition, starts ?? []);
        _nums.Add(n);
        return n;
    }

    /// <summary>
    /// The list an outermost text:list stands for: one that goes on, or a new one, which counts from its first number. A list that is taken up again
    /// after another of the same style has begun would go on with that one's numbers: it gets a definition of its own from the start.
    /// </summary>
    private ListRun StartList(XElem list, OdfListStyle style)
    {
        ListRun? run = null;
        if (list["text:continue-list"] is { } id)
        {
            if (_continued.TryGetValue(id, out var left)) _continued[id] = left - 1;
            if (_runById.TryGetValue(id, out var named) && named.Style == style) run = named;
        }
        else if (list.Bool("text:continue-numbering") == true) _lastRun.TryGetValue(style, out run);
        if (run is null)
        {
            var again = _lastRun.TryGetValue(style, out var before);
            // one that still goes on further down must not be counted on by this one
            var alone = !again || _runById.Any(r => r.Value.Num.Definition == before!.Num.Definition && _continued.GetValueOrDefault(r.Key) > 0);
            var definition = alone ? Define(style) : before!.Num.Definition;
            run = new ListRun
            {
                Style = style,
                Num = NewNum(definition, alone ? null : style.Levels.Where(l => l is not null).Take(9).ToDictionary(l => l!.Level - 1, l => l!.Start)),
            };
        }
        _lastRun[style] = run;
        if (list["xml:id"] is { } name) _runById[name] = run;
        return run;
    }

    /// <summary>Ids of the lists others say they continue, and how many of those are still to come.</summary>
    private readonly Dictionary<string, int> _continued = new(StringComparer.Ordinal);

    /// <summary>The numbering of the headings, null when they have none.</summary>
    private Num? Outline()
    {
        if (_outline is not null) return _outline;
        if (_styles.Outline is not { } o || !o.Levels.Any(l => l is not null && (l.NumFormat.Length > 0 || l.IsBullet))) return null;
        return _outline = NewNum(Define(o, outline: true));
    }

    /// <summary>w:numPr of a named style: headings by their level, others by the list style they name.</summary>
    private string? StyleNumbering(OdfStyle s)
    {
        if (s.ListStyle is { } list)
        {
            if (list.Length == 0) return "<w:numPr><w:numId w:val=\"0\"/></w:numPr>";
            if (_styles.FindList(list, OdfScope.Styles) is not { } style) return null;
            if (!_lastRun.TryGetValue(style, out var run)) _lastRun[style] = run = new ListRun { Style = style, Num = NewNum(Define(style)) };
            var level = Math.Clamp((s.Element.Int("style:list-level") ?? 1) - 1, 0, 8);
            return NumPr(run.Num, level);
        }
        if (s.Element.Int("style:default-outline-level") is >= 1 and <= 9 and var heading && Outline() is { } outline && outline.Definition.Style.Levels[heading] is { } l && (l.NumFormat.Length > 0 || l.IsBullet))
            return NumPr(outline, heading - 1);
        return null;
    }

    /// <summary>Does the named style of a paragraph number it (so that one that is not in a list has to say so)?</summary>
    private bool IsNumberedByStyle(OdfStyle? s)
    {
        foreach (var x in _styles.Chain(_styles.NamedOf(s), withDefault: false))
        {
            if (x.ListStyle is { } l) return l.Length > 0;
            if (x.Element.Int("style:default-outline-level") is >= 1 and <= 9 and var level) return Outline()?.Definition.Style.Levels[level] is { } o && (o.NumFormat.Length > 0 || o.IsBullet);
        }
        return false;
    }

    private static string NumPr(Num num, int level) => $"<w:numPr><w:ilvl w:val=\"{level}\"/><w:numId w:val=\"{num.Id}\"/></w:numPr>";

    // ───────────── writing ─────────────

    private string? NumberingXml()
    {
        if (_nums.Count == 0) return null;
        var sb = new StringBuilder();
        var linked = new HashSet<OdfListStyle>();
        foreach (var d in _definitions)
        {
            sb.Append($"<w:abstractNum w:abstractNumId=\"{d.Id}\"><w:multiLevelType w:val=\"multilevel\"/>");
            if (!d.Style.Automatic && !d.IsOutline && linked.Add(d.Style)) sb.Append($"<w:styleLink w:val=\"{A(ListStyleId(d.Style))}\"/>");
            for (var i = 1; i <= 9; i++) sb.Append(Level(d, i));
            sb.Append("</w:abstractNum>");
        }
        foreach (var n in _nums)
        {
            sb.Append($"<w:num w:numId=\"{n.Id}\"><w:abstractNumId w:val=\"{n.Definition.Id}\"/>");
            foreach (var (level, start) in n.Starts.OrderBy(s => s.Key)) sb.Append($"<w:lvlOverride w:ilvl=\"{level}\"><w:startOverride w:val=\"{start}\"/></w:lvlOverride>");
            sb.Append("</w:num>");
        }
        return $"<w:numbering {Names}>{_bulletXml}{sb}</w:numbering>";
    }

    private readonly Dictionary<OdfListStyle, string> _listStyleIds = [];

    private string ListStyleId(OdfListStyle s) => _listStyleIds.TryGetValue(s, out var id) ? id : _listStyleIds[s] = Unique(OdtNames.MakeId(s.DisplayName), _takenIds);

    /// <summary>Named list styles that are used, as numbering styles of Word.</summary>
    private string ListStylesXml()
    {
        var sb = new StringBuilder();
        foreach (var d in _definitions.Where(d => !d.Style.Automatic && !d.IsOutline).DistinctBy(d => d.Style))
            sb.Append($"<w:style w:type=\"numbering\" w:customStyle=\"1\" w:styleId=\"{A(ListStyleId(d.Style))}\"><w:name w:val=\"{A(Unique(d.Style.DisplayName, _takenNames))}\"/><w:pPr><w:numPr><w:numId w:val=\"{_nums.First(n => n.Definition == d).Id}\"/></w:numPr></w:pPr></w:style>");
        return sb.ToString();
    }

    private string Level(Definition d, int number)
    {
        var sb = new StringBuilder($"<w:lvl w:ilvl=\"{number - 1}\">");
        if (d.Style.Levels[number] is not { } l)
            return sb.Append("<w:start w:val=\"1\"/><w:numFmt w:val=\"none\"/><w:suff w:val=\"nothing\"/><w:lvlText w:val=\"\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"0\" w:firstLine=\"0\"/></w:pPr></w:lvl>").ToString();
        var run = l.TextStyle is { } styleName && _styles.Find("text", styleName, d.Style.Scope) is { } text ? Flatten(text) : WordProps.Run();
        run.Merge(_props.Text(l.Element.Child(TextGroup), _styles.FontSize(_styles.Default("paragraph")) ?? 12));
        var picture = l.IsPicture ? PictureBullet(l) : null;
        sb.Append($"<w:start w:val=\"{l.Start}\"/><w:numFmt w:val=\"{(l.IsBullet || l.IsPicture ? "bullet" : Format(l))}\"/>");
        if (d.IsOutline && HeadingStyle(number) is { } heading) sb.Append($"<w:pStyle w:val=\"{A(heading)}\"/>");
        sb.Append(l.FollowedBy switch { "space" => "<w:suff w:val=\"space\"/>", "nothing" or "newline" => "<w:suff w:val=\"nothing\"/>", _ => "" });
        string shown;
        if (l.IsBullet) shown = l.Prefix + Bullet(l.BulletChar, run) + l.Suffix;
        else if (l.IsPicture) shown = "\uF0B7";
        else shown = NumberText(l, d);
        sb.Append($"<w:lvlText w:val=\"{A(shown)}\"/>");
        if (picture is not null)
        {
            sb.Append($"<w:lvlPicBulletId w:val=\"{picture}\"/>");
            foreach (var a in new[] { "ascii", "hAnsi" }) run.Set("rFonts", a, "Symbol");
        }
        sb.Append($"<w:lvlJc w:val=\"{l.Align switch { "center" => "center", "end" or "right" => "right", _ => "left" }}\"/><w:pPr>");
        if (l.FollowedBy == "listtab" && l.TabStop is { } tab) sb.Append(CultureInfo.InvariantCulture, $"<w:tabs><w:tab w:val=\"num\" w:pos=\"{Math.Round(tab * 20)}\"/></w:tabs>");
        int left = (int)Math.Round(l.IndentLeft * 20), first = (int)Math.Round(l.IndentFirst * 20);
        sb.Append($"<w:ind w:left=\"{left}\" {(first < 0 ? "w:hanging" : "w:firstLine")}=\"{Math.Abs(first)}\"/></w:pPr>").Append(run.Element("rPr"));
        return sb.Append("</w:lvl>").ToString();
    }

    private string? HeadingStyle(int level) =>
        _styles.Named("paragraph").FirstOrDefault(s => s.Element.Int("style:default-outline-level") == level && s.ListStyle is null) is { } s ? _styleIds[("paragraph", s.Name)].Id : null;

    private static string Format(OdfListLevel l)
    {
        // the first of several places a program writes the same thing in may be a sample of a sequence
        return l.NumFormat switch
        {
            "1" => "decimal", "a" => "lowerLetter", "A" => "upperLetter", "i" => "lowerRoman", "I" => "upperRoman", "" => "none", "1st" => "ordinal", "One" => "cardinalText", "First" => "ordinalText",
            "01, 02, 03, ..." or "01" => "decimalZero", "①, ②, ③, ..." => "decimalEnclosedCircle", _ => "decimal",
        };
    }

    private string NumberText(OdfListLevel l, Definition d)
    {
        // the form of ODF 1.4, then that of LibreOffice: "%1%.%2%)"
        var format = l.Element["style:num-list-format-name"] is { } name && _styles.FindData(name, d.Style.Scope) is { } list ? After(list, l.Level) : null;
        format ??= l.ListFormat;
        if (format is not null)
        {
            var sb = new StringBuilder();
            for (var i = 0; i < format.Length; i++)
            {
                if (format[i] == '%' && format.IndexOf('%', i + 1) is > 0 and var end && int.TryParse(format.AsSpan(i + 1, end - i - 1), out var n) && n is >= 1 and <= 9)
                {
                    sb.Append('%').Append(n);
                    i = end;
                }
                else sb.Append(format[i]);
            }
            return sb.ToString();
        }
        if (l.NumFormat.Length == 0) return l.Prefix + l.Suffix;
        var numbers = Enumerable.Range(l.Level - l.DisplayLevels + 1, l.DisplayLevels).Where(i => i == l.Level || d.Style.Levels[i] is { IsBullet: false, NumFormat.Length: > 0 }).Select(i => $"%{i}");
        return l.Prefix + string.Join('.', numbers) + l.Suffix;

        static string? After(XElem list, int level)
        {
            for (var i = 0; i + 1 < list.Children.Count; i++)
                if (list.Children[i] is { Name: "number:num-list-label" } label && label.Int("text:level") == level && list.Children[i + 1].Name == "number:text") return list.Children[i + 1].Text;
            return null;
        }
    }

    /// <summary>The symbols of OpenSymbol, a font only LibreOffice has, by letters every computer can show.</summary>
    private static string Bullet(string c, WordProps run)
    {
        if (run.Get("rFonts", "ascii") is not { } font || !font.Equals("OpenSymbol", StringComparison.OrdinalIgnoreCase) && !font.Equals("StarSymbol", StringComparison.OrdinalIgnoreCase)) return c;
        var shown = c[0] switch
        {
            '\uE00A' => "■", '\uE00C' => "◆", '\uE00D' => "❖", '\uE00E' => "✔", '\uE00F' => "✗", '\uE469' => "▪", '\uF0B7' => "•", '\uE46D' or '\uE46C' => "➢", '\uE4C4' => "●", '\uE4C5' => "❑", '\uE4C6' => "☑", '\uE4C7' => "☒",
            '\uE28A' or '\uE4B4' => "–", >= '\uE000' and <= '\uF8FF' => "•", _ => c,
        };
        var usual = shown is "•" or "–" or "■" or "▪" or "●" or "◦" or "○" or "-";
        foreach (var a in new[] { "ascii", "hAnsi", "cs" }) run.Set("rFonts", a, usual ? "Arial" : "Segoe UI Symbol");
        return shown;
    }

    private int? PictureBullet(OdfListLevel l)
    {
        if (OdfPicture.From(_document.DataOf(l.Element)) is not { Extension: not ".svg" } picture) return null;
        var props = l.Element.Child("style:list-level-properties");
        double width = OdfUnits.Points(props?["fo:width"]) ?? 10, height = OdfUnits.Points(props?["fo:height"]) ?? 10;
        var id = _pictures.Link("word/numbering.xml", picture);
        var key = $"{id} {width} {height}";
        if (_bullets.TryGetValue(key, out var n)) return n;
        n = _bullets.Count;
        _bulletXml.Append(CultureInfo.InvariantCulture, $"<w:numPicBullet w:numPicBulletId=\"{n}\"><w:pict><v:shape id=\"bullet{n}\" style=\"width:{Math.Round(width, 2)}pt;height:{Math.Round(height, 2)}pt\" o:bullet=\"t\"><v:imagedata r:id=\"{id}\" o:title=\"\"/></v:shape></w:pict></w:numPicBullet>");
        return _bullets[key] = n;
    }

    /// <summary>A text style with everything it inherits, as direct formatting.</summary>
    private WordProps Flatten(OdfStyle style)
    {
        var p = WordProps.Run();
        foreach (var s in _styles.Chain(style, withDefault: false).Reverse()) p.Merge(RunOf(s));
        return p;
    }
}
