using System.Text;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Reading;

namespace BetterNotepad.Sheet.Writing;

/// <summary>Adds formats made here to styles.xml: new fonts, fills, borders, number formats and cell formats go behind the ones of the file, everything else stays.</summary>
internal sealed class StylesWriter
{
    private readonly string _xml, _p;
    private readonly XElem _root;
    private readonly StylesPart _part;
    private readonly Dictionary<string, StringBuilder> _added = [];
    private readonly Dictionary<string, int> _counts = [];

    /// <summary>The collections in the order the format asks for.</summary>
    private static readonly string[] Order = ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"];

    public StylesWriter(string xml)
    {
        _xml = xml;
        _root = XmlParser.Parse(xml);
        _part = StylesReader.Read(_root);
        _p = Prefix(xml, _root);
    }

    /// <summary>"x:" when the file's elements have a prefix.</summary>
    public static string Prefix(string xml, XElem root)
    {
        var end = root.Start + 1;
        while (xml[end] is not (' ' or '>' or '/' or '\r' or '\n' or '\t')) end++;
        var name = xml.AsSpan(root.Start + 1, end - root.Start - 1);
        var colon = name.IndexOf(':');
        return colon < 0 ? "" : name[..(colon + 1)].ToString();
    }

    private int Add(string list, string xml)
    {
        if (!_counts.TryGetValue(list, out var n)) n = _root.Child("x:" + list)?.Children.Count ?? 0;
        if (!_added.TryGetValue(list, out var sb)) _added[list] = sb = new StringBuilder();
        sb.Append(xml);
        _counts[list] = n + 1;
        return n;
    }

    public int NumberFormat(string code, int? builtIn)
    {
        if (builtIn is { } known) return known;
        foreach (var (id, c) in _part.NumberFormats)
            if (c == code) return id;
        if (NumberFormats.BuiltInId(code) is { } b) return b;
        var next = NumberFormats.MoneyId(code) is { } money && !_part.NumberFormats.ContainsKey(money) ? money : Math.Max(163, _part.NumberFormats.Keys.DefaultIfEmpty(0).Max()) + 1;
        _part.NumberFormats[next] = code;
        Add("numFmts", $"<{_p}numFmt numFmtId=\"{StyleXml.I(next)}\" formatCode=\"{XmlText.Attr(code)}\"/>");
        return next;
    }

    private static int Find<T>(List<T> list, T item, Func<int> add) where T : class
    {
        var i = list.IndexOf(item);
        if (i >= 0) return i;
        list.Add(item);
        return add();
    }

    public void Cell(CellStyle s) => Add("cellXfs", Format("xf", s, XfOf(s.Named), Based(s.Named), null));

    private int XfOf(int named) => _names is not null ? (uint)named < (uint)_xfs.Length ? _xfs[named] : 0 : (uint)named < (uint)_part.NamedBase.Count ? _part.NamedBase[named] : 0;

    private CellStyle? Based(int named) => named == 0 ? null : _names is { } n ? (uint)named < (uint)n.Count ? n[named].Style : null : (uint)named < (uint)_part.Named.Count ? _part.Named[named].Style : null;

    /// <summary>
    /// A format of cells (with <paramref name="xf"/>, its named style) or of a named style (then <paramref name="applies"/> says what it
    /// sets). The apply marks tell Excel what a cell has of its own: only that stays when somebody changes the style there.
    /// </summary>
    private string Format(string element, CellStyle s, int? xf, CellStyle? based, StyleParts? applies)
    {
        var font = Find(_part.Fonts, s.Font, () => Add("fonts", StyleXml.Font(_p, s.Font, "font", "name")));
        var fill = Find(_part.Fills, s.Fill, () => Add("fills", StyleXml.Fill(_p, s.Fill)));
        var border = Find(_part.Borders, s.Border, () => Add("borders", StyleXml.Border(_p, s.Border)));
        var format = NumberFormat(s.NumberFormat, s.BuiltInFormat);
        bool aligned = s.Alignment != CellAlignment.Default, guarded = !s.Locked || s.FormulaHidden;
        var t = new StartTag(_p + element).Set("numFmtId", format).Set("fontId", font).Set("fillId", fill).Set("borderId", border);
        if (applies is { } parts)
        {
            // here a missing mark means yes
            foreach (var (name, part) in Marks)
                if (!parts.HasFlag(part)) t.Set(name, "0");
        }
        else
        {
            t.Set("xfId", xf).Flag("quotePrefix", s.QuotePrefix).Flag("pivotButton", s.PivotButton);
            if (based is null) t.Flag("applyNumberFormat", format != 0).Flag("applyFont", font != 0).Flag("applyFill", fill != 0).Flag("applyBorder", border != 0).Flag("applyAlignment", aligned).Flag("applyProtection", guarded);
            else
                t.Flag("applyNumberFormat", s.NumberFormat != based.NumberFormat || s.BuiltInFormat != based.BuiltInFormat).Flag("applyFont", s.Font != based.Font).Flag("applyFill", s.Fill != based.Fill).Flag("applyBorder", s.Border != based.Border)
                    .Flag("applyAlignment", s.Alignment != based.Alignment).Flag("applyProtection", s.Locked != based.Locked || s.FormulaHidden != based.FormulaHidden);
        }
        var inside = (aligned ? StyleXml.Alignment(_p, s.Alignment) : "") + (guarded ? new StartTag(_p + "protection").Flag("locked", s.Locked, true).Flag("hidden", s.FormulaHidden).Write(true) : "");
        return inside.Length == 0 ? t.Write(true) : t.Write(false) + inside + t.End;
    }

    private static readonly (string Name, StyleParts Part)[] Marks =
        [("applyNumberFormat", StyleParts.Number), ("applyFont", StyleParts.Font), ("applyFill", StyleParts.Fill), ("applyBorder", StyleParts.Border), ("applyAlignment", StyleParts.Alignment), ("applyProtection", StyleParts.Protection)];

    private Seq<NamedStyle>? _names;
    private int[] _xfs = [];
    /// <summary>Items of a list that are written differently now; null = left out.</summary>
    private readonly Dictionary<string, Dictionary<int, string?>> _replaced = [];

    private void Replace(string list, int i, string? xml)
    {
        if (!_replaced.TryGetValue(list, out var items)) _replaced[list] = items = [];
        items[i] = xml;
    }

    /// <summary>
    /// Brings the named styles, and the formats of the file that depend on them, to the present state. Everything that is still the
    /// same keeps its XML. Formats of deleted styles stay unused in the file: taking them out would renumber all others.
    /// </summary>
    public void Names(StyleTable styles)
    {
        var names = styles.Named;
        var elements = _root.Child("x:cellStyles")?.Children ?? [];
        var bases = _root.Child("x:cellStyleXfs")?.Children ?? [];
        var shared = elements.GroupBy(e => e.Int("xfId") ?? 0).Where(g => g.Count() > 1).Select(g => g.Key).ToHashSet();
        var used = new HashSet<int>();
        _xfs = new int[names.Count];
        var list = new StringBuilder();
        for (var i = 0; i < names.Count; i++)
        {
            var n = names[i];
            var at = Element(n.FileName ?? n.Name);
            if (at < 0 && n.FileName is not null) at = Element(n.Name);
            var xf = at >= 0 ? elements[at].Int("xfId") ?? 0 : i == 0 && bases.Count > 0 ? 0 : -1;
            if (at >= 0) used.Add(at);
            var same = (uint)xf < (uint)_part.Bases.Count && _part.Bases[xf] == (n.Style with { Named = 0 }) && _part.BaseParts[xf] == n.Applies;
            if (!same)
            {
                var xml = Format("xf", n.Style, null, null, n.Applies);
                if ((uint)xf < (uint)bases.Count && !shared.Contains(xf)) Replace("cellStyleXfs", xf, xml);
                else xf = Add("cellStyleXfs", xml);
            }
            _xfs[i] = xf;
            if (at < 0)
            {
                list.Append(new StartTag(_p + "cellStyle").Set("name", n.Name).Set("xfId", xf).Set("builtinId", n.BuiltIn).Flag("hidden", n.Hidden).Flag("customBuiltin", n.Custom).Write(true));
                continue;
            }
            var e = elements[at];
            if (e["name"] == n.Name && (e.Int("xfId") ?? 0) == xf && (e.Bool("customBuiltin") ?? false) == n.Custom) list.Append(_xml, e.Start, e.End - e.Start);
            else list.Append(StartTag.Parse(_xml[e.Start..e.ContentStart]).Set("name", n.Name).Set("xfId", xf).Flag("customBuiltin", n.Custom).Write(e.ContentStart == e.End)).Append(_xml, e.ContentStart, e.End - e.ContentStart);
        }
        // the list is written in the order it has here
        for (var i = 0; i < elements.Count; i++) Replace("cellStyles", i, null);
        _added["cellStyles"] = list;
        _counts["cellStyles"] = names.Count;
        _names = names;

        var cells = _root.Child("x:cellXfs")?.Children ?? [];
        for (var i = 0; i < cells.Count && i < styles.FileCount; i++)
        {
            var (now, e) = (styles[i], cells[i]);
            var xf = XfOf(now.Named);
            var same = (now with { Named = 0 }) == (_part.Cells[i] with { Named = 0 });
            if (same && (e.Int("xfId") ?? 0) == xf) continue;
            Replace("cellXfs", i, same ? StartTag.Parse(_xml[e.Start..e.ContentStart]).Set("xfId", xf).Write(e.ContentStart == e.End) + _xml[e.ContentStart..e.End] : Format("xf", now, xf, Based(now.Named), null));
        }

        int Element(string name)
        {
            for (var i = 0; i < elements.Count; i++)
                if (!used.Contains(i) && string.Equals(elements[i]["name"], name, StringComparison.OrdinalIgnoreCase)) return i;
            return -1;
        }
    }

    public void Diff(DiffStyle d) => Add("dxfs", StyleXml.Diff(_p, d, _p + "dxf", c => NumberFormat(c, NumberFormats.BuiltInId(c))));

    public string Write()
    {
        var sb = new StringBuilder(_xml.Length + 1024);
        var copied = 0;
        foreach (var list in Order)
        {
            var replaced = _replaced.GetValueOrDefault(list);
            if (!_added.TryGetValue(list, out var items))
            {
                if (replaced is null) continue;
                items = new StringBuilder();
            }
            if (_root.Child("x:" + list) is { } e)
            {
                sb.Append(_xml, copied, e.Start - copied);
                var tag = StartTag.Parse(_xml[e.Start..e.ContentStart]);
                if (tag.Has("count") && _counts.TryGetValue(list, out var count)) tag.Set("count", count);
                sb.Append(tag.Write(false));
                var from = e.ContentStart;
                if (replaced is not null)
                    for (var i = 0; i < e.Children.Count; i++)
                    {
                        if (!replaced.TryGetValue(i, out var other)) continue;
                        sb.Append(_xml, from, e.Children[i].Start - from).Append(other);
                        from = e.Children[i].End;
                    }
                sb.Append(_xml, from, e.ContentEnd - from).Append(items).Append(tag.End);
                copied = e.End;
            }
            else
            {
                // before the first collection that comes later
                var at = Order[(Array.IndexOf(Order, list) + 1)..].Select(n => _root.Child("x:" + n)).FirstOrDefault(x => x is not null)?.Start ?? _root.ContentEnd;
                sb.Append(_xml, copied, at - copied).Append($"<{_p}{list} count=\"{StyleXml.I(_counts[list])}\">").Append(items).Append($"</{_p}{list}>");
                copied = at;
            }
        }
        return sb.Append(_xml, copied, _xml.Length - copied).ToString();
    }

    public bool HasChanges => _added.Count > 0 || _replaced.Count > 0;
}
