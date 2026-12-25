using System.Buffers.Text;
using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Xml;
using BetterNotepad.Sheet.Reading;

namespace BetterNotepad.Sheet.Writing;

/// <summary>Growing UTF-8 bytes for the big part of a sheet, the rows.</summary>
internal sealed class Utf8Buffer(int capacity)
{
    private byte[] _data = new byte[Math.Max(256, capacity)];
    private int _count;

    public int Count => _count;

    public byte[] ToArray() => _data.AsSpan(0, _count).ToArray();

    /// <summary>What was written, without copying it: nothing may be added any more.</summary>
    public ReadOnlyMemory<byte> Written => _data.AsMemory(0, _count);

    private Span<byte> Room(int n)
    {
        if (_count + n > _data.Length) Array.Resize(ref _data, Math.Max(_count + n, (int)Math.Min(Array.MaxLength, _data.Length * 2L)));
        return _data.AsSpan(_count);
    }

    public void Raw(ReadOnlySpan<byte> b)
    {
        b.CopyTo(Room(b.Length));
        _count += b.Length;
    }

    public void Raw(string s) => _count += Encoding.UTF8.GetBytes(s, Room(s.Length * 3));

    /// <summary>Content of an element: escaped.</summary>
    public void Text(string s) => Raw(XmlText.Content(Utf8Numbers.Escape(s)));

    public void Number(int v)
    {
        Utf8Formatter.TryFormat(v, Room(11), out var n);
        _count += n;
    }

    public void Number(double v)
    {
        v.TryFormat(Room(32), out var n, "R", CultureInfo.InvariantCulture);
        _count += n;
    }

    public void Cell(int row, int column)
    {
        var b = Room(12);
        var n = 0;
        if (column >= 702) b[n++] = (byte)('A' + (column - 702) / 676);
        if (column >= 26) b[n++] = (byte)('A' + (column >= 702 ? (column - 702) / 26 % 26 : column / 26 - 1));
        b[n++] = (byte)('A' + column % 26);
        _count += n;
        Number(row + 1);
    }
}

/// <summary>A start tag taken apart, to change some attributes and keep all others as they are.</summary>
internal sealed class StartTag
{
    private readonly string _name;
    private readonly List<(string Name, string Value)> _attributes = []; // values as in the XML, escaped

    public StartTag(string name) => _name = name;

    private StartTag(string name, List<(string, string)> attributes) => (_name, _attributes) = (name, attributes);

    /// <summary>From "&lt;row r="1" …&gt;" (or "/&gt;").</summary>
    public static StartTag Parse(string xml)
    {
        var i = 1;
        while (i < xml.Length && !char.IsWhiteSpace(xml[i]) && xml[i] is not ('>' or '/')) i++;
        var name = xml[1..i];
        var list = new List<(string, string)>();
        while (true)
        {
            while (i < xml.Length && char.IsWhiteSpace(xml[i])) i++;
            if (i >= xml.Length || xml[i] is '>' or '/') break;
            var eq = xml.IndexOf('=', i);
            if (eq < 0) break;
            var q = eq + 1;
            while (xml[q] is not ('"' or '\'')) q++;
            var end = xml.IndexOf(xml[q], q + 1);
            list.Add((xml[i..eq].Trim(), xml[(q + 1)..end]));
            i = end + 1;
        }
        return new StartTag(name, list);
    }

    /// <summary>
    /// For an element that came from another part (a copied sheet): attributes with a prefix the new part does not declare would make it
    /// unreadable, they are only marks of versions (xr:uid) and go.
    /// </summary>
    public StartTag For(string part)
    {
        var root = 0;
        while (root < part.Length && (part[root] != '<' || part[root + 1] is '?' or '!')) root++;
        var declared = part.AsSpan(root, part.IndexOf('>', root) - root).ToString();
        _attributes.RemoveAll(a => a.Name.IndexOf(':') is > 0 and var i && a.Name[..i] is not ("xml" or "xmlns") && !declared.Contains("xmlns:" + a.Name[..i] + "=", StringComparison.Ordinal));
        return this;
    }

    /// <summary>Sets an attribute (its name as in the file); null takes it away.</summary>
    public StartTag Set(string name, string? value)
    {
        var i = _attributes.FindIndex(a => a.Name == name);
        if (value is null)
        {
            if (i >= 0) _attributes.RemoveAt(i);
        }
        else if (i >= 0) _attributes[i] = (name, XmlText.Attr(value));
        else _attributes.Add((name, XmlText.Attr(value)));
        return this;
    }

    public StartTag Set(string name, int? value) => Set(name, value?.ToString(CultureInfo.InvariantCulture));

    public StartTag Set(string name, double? value) => Set(name, value?.ToString("R", CultureInfo.InvariantCulture));

    /// <summary>A flag that is left out while it has its usual value.</summary>
    public StartTag Flag(string name, bool value, bool usual = false) => Set(name, value == usual ? null : value ? "1" : "0");

    public bool Has(string name) => _attributes.Exists(a => a.Name == name);

    public bool IsEmpty => _attributes.Count == 0;

    public string Write(bool empty)
    {
        var sb = new StringBuilder("<").Append(_name);
        foreach (var (n, v) in _attributes) sb.Append(' ').Append(n).Append("=\"").Append(v.Replace("\"", "&quot;")).Append('"');
        return sb.Append(empty ? "/>" : ">").ToString();
    }

    public string End => $"</{_name}>";
}

/// <summary>Colors, fonts, fills, borders and the like as XML; <c>p</c> = prefix of the part's elements ("" or "x:").</summary>
internal static class StyleXml
{
    public static string I(int v) => v.ToString(CultureInfo.InvariantCulture);
    public static string D(double v) => v.ToString("R", CultureInfo.InvariantCulture);

    public static string Color(string element, SheetColor c)
    {
        var a = c.Kind switch
        {
            ColorKind.Rgb => $" rgb=\"{c.Value | 0xFF000000:X8}\"", ColorKind.Theme => $" theme=\"{I((int)c.Value)}\"", ColorKind.Indexed => $" indexed=\"{I((int)c.Value)}\"", ColorKind.Auto => " auto=\"1\"", _ => null,
        };
        return a is null ? "" : $"<{element}{a}{(c.Tint != 0 ? $" tint=\"{D(c.Tint)}\"" : "")}/>";
    }

    public static string Font(string p, CellFont f, string element, string nameElement)
    {
        var sb = new StringBuilder($"<{p}{element}>");
        Flag("b", f.Bold);
        Flag("i", f.Italic);
        Flag("strike", f.Strike);
        Flag("condense", f.Condense);
        Flag("extend", f.Extend);
        Flag("outline", f.Outline);
        Flag("shadow", f.Shadow);
        if (f.Underline != UnderlineKind.None) sb.Append(Underline(p, f.Underline));
        if (f.Script != ScriptPosition.Baseline) sb.Append($"<{p}vertAlign val=\"{(f.Script == ScriptPosition.Superscript ? "superscript" : "subscript")}\"/>");
        sb.Append($"<{p}sz val=\"{D(f.Size)}\"/>").Append(Color(p + "color", f.Color)).Append($"<{p}{nameElement} val=\"{XmlText.Attr(f.Name)}\"/>");
        if (f.Family is { } family) sb.Append($"<{p}family val=\"{I(family)}\"/>");
        if (f.Charset is { } charset) sb.Append($"<{p}charset val=\"{I(charset)}\"/>");
        if (f.Scheme != FontScheme.None) sb.Append($"<{p}scheme val=\"{(f.Scheme == FontScheme.Minor ? "minor" : "major")}\"/>");
        return sb.Append($"</{p}{element}>").ToString();

        void Flag(string name, bool on)
        {
            if (on) sb.Append('<').Append(p).Append(name).Append("/>");
        }
    }

    private static string Underline(string p, UnderlineKind u) => u switch
    {
        UnderlineKind.Single => $"<{p}u/>", UnderlineKind.Double => $"<{p}u val=\"double\"/>", UnderlineKind.SingleAccounting => $"<{p}u val=\"singleAccounting\"/>", UnderlineKind.DoubleAccounting => $"<{p}u val=\"doubleAccounting\"/>",
        _ => $"<{p}u val=\"none\"/>",
    };

    public static string Fill(string p, CellFill f)
    {
        if (f.Gradient is { } g)
        {
            var sb = new StringBuilder($"<{p}fill><{p}gradientFill");
            if (g.Path) sb.Append($" type=\"path\" left=\"{D(g.Left)}\" right=\"{D(g.Right)}\" top=\"{D(g.Top)}\" bottom=\"{D(g.Bottom)}\"");
            else if (g.Degree != 0) sb.Append($" degree=\"{D(g.Degree)}\"");
            sb.Append('>');
            foreach (var s in g.Stops) sb.Append($"<{p}stop position=\"{D(s.Position)}\">{Color(p + "color", s.Color)}</{p}stop>");
            return sb.Append($"</{p}gradientFill></{p}fill>").ToString();
        }
        var name = f.Pattern.ToString();
        name = char.ToLowerInvariant(name[0]) + name[1..];
        var colors = Color(p + "fgColor", f.Foreground) + Color(p + "bgColor", f.Background);
        return colors.Length == 0 ? $"<{p}fill><{p}patternFill patternType=\"{name}\"/></{p}fill>" : $"<{p}fill><{p}patternFill patternType=\"{name}\">{colors}</{p}patternFill></{p}fill>";
    }

    public static string Border(string p, CellBorder b, bool diff = false)
    {
        var sb = new StringBuilder($"<{p}border");
        if (b.DiagonalUp) sb.Append(" diagonalUp=\"1\"");
        if (b.DiagonalDown) sb.Append(" diagonalDown=\"1\"");
        sb.Append('>');
        Line("left", b.Left);
        Line("right", b.Right);
        Line("top", b.Top);
        Line("bottom", b.Bottom);
        if (!diff) Line("diagonal", b.Diagonal);
        if (b.Vertical.IsSet) Line("vertical", b.Vertical);
        if (b.Horizontal.IsSet) Line("horizontal", b.Horizontal);
        return sb.Append($"</{p}border>").ToString();

        void Line(string name, BorderLine l)
        {
            if (!l.IsSet)
            {
                if (!diff) sb.Append($"<{p}{name}/>");
                return;
            }
            var kind = l.Kind.ToString();
            sb.Append($"<{p}{name} style=\"{char.ToLowerInvariant(kind[0])}{kind[1..]}\">{Color(p + "color", l.Color.IsSet ? l.Color : SheetColor.Auto)}</{p}{name}>");
        }
    }

    public static string Alignment(string p, CellAlignment a)
    {
        var t = new StartTag(p + "alignment");
        if (a.Horizontal != HorizontalAlign.General) t.Set("horizontal", char.ToLowerInvariant(a.Horizontal.ToString()[0]) + a.Horizontal.ToString()[1..]);
        if (a.Vertical != VerticalAlign.Bottom) t.Set("vertical", a.Vertical.ToString().ToLowerInvariant());
        if (a.Rotation != 0) t.Set("textRotation", a.Rotation < 0 ? 90 - a.Rotation : a.Rotation);
        t.Flag("wrapText", a.Wrap);
        if (a.Indent != 0) t.Set("indent", a.Indent);
        t.Flag("justifyLastLine", a.JustifyLastLine).Flag("shrinkToFit", a.ShrinkToFit);
        if (a.ReadingOrder != 0) t.Set("readingOrder", a.ReadingOrder);
        return t.Write(true);
    }

    /// <summary>A diff style; <paramref name="element"/> "dxf", or "x14:dxf" with plain children.</summary>
    public static string Diff(string p, DiffStyle d, string element, Func<string, int> formatId)
    {
        var sb = new StringBuilder($"<{element}>");
        if (d.Bold is not null || d.Italic is not null || d.Strike is not null || d.Underline is not null || d.FontColor.IsSet || d.FontName is not null || d.FontSize is not null)
        {
            sb.Append($"<{p}font>");
            Flag("b", d.Bold);
            Flag("i", d.Italic);
            Flag("strike", d.Strike);
            if (d.Underline is { } u) sb.Append(Underline(p, u));
            if (d.FontSize is { } size) sb.Append($"<{p}sz val=\"{D(size)}\"/>");
            sb.Append(Color(p + "color", d.FontColor));
            if (d.FontName is { } name) sb.Append($"<{p}name val=\"{XmlText.Attr(name)}\"/>");
            sb.Append($"</{p}font>");
        }
        if (d.NumberFormat is { } code) sb.Append($"<{p}numFmt numFmtId=\"{I(formatId(code))}\" formatCode=\"{XmlText.Attr(code)}\"/>");
        if (d.Fill is { } f)
            sb.Append(f is { Gradient: null, Pattern: FillPattern.Solid } ? $"<{p}fill><{p}patternFill>{Color(p + "fgColor", f.Foreground)}{Color(p + "bgColor", f.Background.IsSet ? f.Background : f.Foreground)}</{p}patternFill></{p}fill>" : Fill(p, f));
        if (d.Alignment is { } a) sb.Append(Alignment(p, a));
        if (d.Border is { } b) sb.Append(Border(p, b, true));
        return sb.Append($"</{element}>").ToString();

        void Flag(string name, bool? on)
        {
            if (on is { } v) sb.Append('<').Append(p).Append(name).Append(v ? "/>" : " val=\"0\"/>");
        }
    }

    public static string Rich(string p, RichText t)
    {
        var sb = new StringBuilder();
        foreach (var r in t.Runs)
            sb.Append($"<{p}r>").Append(r.Font is null ? "" : Font(p, r.Font, "rPr", "rFont")).Append(T(p, r.Text)).Append($"</{p}r>");
        return sb.ToString();
    }

    public static string T(string p, string text)
    {
        var space = text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]) || text.Contains('\n'));
        return $"<{p}t{(space ? " xml:space=\"preserve\"" : "")}>{XmlText.Content(Utf8Numbers.Escape(text))}</{p}t>";
    }

    public static string Rgb(Rgba c) => "FF" + c.Hex;
}
