using System.Text;

namespace BetterNotepad.Office.Legacy.Word;

/// <summary>The fonts and styles of a .doc.</summary>
internal sealed class DocStyles
{
    private const int None = 0xFFF, MaxDepth = 32;

    /// <summary>Names of the styles every version knows by number, the way files of the new format spell them.</summary>
    private static readonly string[] BuiltIn =
    [
        "Normal", "heading 1", "heading 2", "heading 3", "heading 4", "heading 5", "heading 6", "heading 7", "heading 8", "heading 9", "index 1", "index 2", "index 3", "index 4", "index 5", "index 6",
        "index 7", "index 8", "index 9", "toc 1", "toc 2", "toc 3", "toc 4", "toc 5", "toc 6", "toc 7", "toc 8", "toc 9", "Normal Indent", "footnote text", "annotation text", "header", "footer",
        "index heading", "caption", "table of figures", "envelope address", "envelope return", "footnote reference", "annotation reference", "line number", "page number", "endnote reference",
        "endnote text", "table of authorities", "macro", "toa heading", "List", "List Bullet", "List Number", "List 2", "List 3", "List 4", "List 5", "List Bullet 2", "List Bullet 3", "List Bullet 4",
        "List Bullet 5", "List Number 2", "List Number 3", "List Number 4", "List Number 5", "Title", "Closing", "Signature", "Default Paragraph Font", "Body Text", "Body Text Indent", "List Continue",
        "List Continue 2", "List Continue 3", "List Continue 4", "List Continue 5", "Message Header", "Subtitle", "Salutation", "Date", "Body Text First Indent", "Body Text First Indent 2",
        "Note Heading", "Body Text 2", "Body Text 3", "Body Text Indent 2", "Body Text Indent 3", "Block Text", "Hyperlink", "FollowedHyperlink", "Strong", "Emphasis", "Document Map", "Plain Text",
        "E-mail Signature", "HTML Top of Form", "HTML Bottom of Form", "Normal (Web)", "HTML Acronym", "HTML Address", "HTML Cite", "HTML Code", "HTML Definition", "HTML Keyboard", "HTML Preformatted",
        "HTML Sample", "HTML Typewriter", "HTML Variable", "Normal Table", "annotation subject", "No List",
    ];

    /// <summary>Later additions to the list above, which stops there.</summary>
    private static readonly Dictionary<int, string> MoreBuiltIn = new()
    {
        [153] = "Balloon Text", [154] = "Table Grid", [156] = "Placeholder Text", [157] = "No Spacing", [178] = "Revision", [179] = "List Paragraph", [180] = "Quote", [181] = "Intense Quote",
        [260] = "Subtle Emphasis", [261] = "Intense Emphasis", [262] = "Subtle Reference", [263] = "Intense Reference", [264] = "Book Title", [265] = "Bibliography", [266] = "TOC Heading",
    };

    public sealed class Style
    {
        public string Id = "", Name = "";
        public int Kind, Base = None, Next = None, Link = None, Flags;
        public bool Known;
        public List<Sprm> Paragraph = [], Character = [], Table = [];

        public bool IsParagraph => Kind == 1;
    }

    private readonly List<string> _fonts = [];
    private readonly StringBuilder _fontsXml = new();
    private readonly List<Style?> _styles = [];
    private readonly int[] _standardFonts = new int[4];

    public DocStyles(DocFile file)
    {
        ReadFonts(file.Entry(DocFile.Fonts).Span);
        ReadStyles(file.Entry(DocFile.Styles));
    }

    public string? Font(int number) => number < _fonts.Count && _fonts[number].Length > 0 ? _fonts[number] : null;

    public Style? At(int number) => number < _styles.Count ? _styles[number] : null;

    /// <summary>The identifier of a style, when it is of the wanted kind (1 paragraph, 2 character, 3 table).</summary>
    public string? IdOf(int number, int kind) => At(number) is { } s && s.Kind == kind ? s.Id : null;

    /// <summary>Styles from the first ancestor down to this one.</summary>
    public List<Style> Chain(int number)
    {
        var chain = new List<Style>();
        for (var s = At(number); s is not null && chain.Count < MaxDepth && !chain.Contains(s); s = At(s.Base)) chain.Add(s);
        chain.Reverse();
        return chain;
    }

    private readonly Dictionary<(int, string), bool> _has = [];

    /// <summary>Whether a style switches a look such as "b" on.</summary>
    public bool Has(int number, string toggle)
    {
        if (_has.TryGetValue((number, toggle), out var known)) return known;
        var on = false;
        foreach (var s in Chain(number))
        {
            var p = new PropSet(PropSet.RunOrder);
            DocProps.Characters(p, s.Character, this, _ => on);
            if (p.Has(toggle)) on = p.Value(toggle) != "0";
        }
        return _has[(number, toggle)] = on;
    }

    // ───────────── reading ─────────────

    private void ReadFonts(ReadOnlySpan<byte> d)
    {
        if (d.Length < 4) return;
        var count = DocFile.U16(d, 0);
        for (int i = 0, at = 4; i < count && at < d.Length; i++)
        {
            var f = d.Slice(at + 1, Math.Min(d[at], d.Length - at - 1));
            at += 1 + d[at];
            if (f.Length < 41)
            {
                _fonts.Add("");
                continue;
            }
            var names = Encoding.Unicode.GetString(f[39..((f.Length - 39) / 2 * 2 + 39)]);
            var name = names.Split('\0')[0];
            var other = f[4] > 0 && f[4] < names.Length ? names[f[4]..].Split('\0')[0] : "";
            _fonts.Add(name);
            if (name.Length == 0) continue;
            var family = (f[0] >> 4 & 7) switch { 1 => "roman", 2 => "swiss", 3 => "modern", 4 => "script", 5 => "decorative", _ => "auto" };
            var pitch = (f[0] & 3) switch { 1 => "fixed", 2 => "variable", _ => "default" };
            _fontsXml.Append($"<w:font w:name=\"{DocLook.Attr(name)}\">{(other.Length > 0 ? $"<w:altName w:val=\"{DocLook.Attr(other)}\"/>" : "")}<w:panose1 w:val=\"{Convert.ToHexString(f.Slice(5, 10))}\"/>"
                + $"<w:charset w:val=\"{f[3]:X2}\"/><w:family w:val=\"{family}\"/><w:pitch w:val=\"{pitch}\"/><w:sig");
            string[] parts = ["usb0", "usb1", "usb2", "usb3", "csb0", "csb1"];
            for (var n = 0; n < parts.Length; n++) _fontsXml.Append($" w:{parts[n]}=\"{DocFile.I32(f, 15 + n * 4):X8}\"");
            _fontsXml.Append("/></w:font>");
        }
    }

    private void ReadStyles(ReadOnlyMemory<byte> table)
    {
        var d = table.Span;
        if (d.Length < 14) return;
        var head = DocFile.U16(d, 0);
        int count = DocFile.U16(d, 2), baseSize = DocFile.U16(d, 4);
        for (var i = 0; i < 4; i++) _standardFonts[i] = 2 + 14 + i * 2 <= 2 + head ? DocFile.U16(d, 2 + 12 + i * 2) : _standardFonts[0];
        var ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0, at = 2 + head; i < count && at + 2 <= d.Length; i++)
        {
            var size = DocFile.U16(d, at);
            at += 2;
            if (size == 0 || at + size > d.Length)
            {
                _styles.Add(null);
                if (size != 0) break;
                continue;
            }
            _styles.Add(ReadStyle(table.Slice(at, size), baseSize, ids));
            at += size;
        }
        if (_styles.Count == 0) _styles.Add(new Style { Id = "Normal", Name = "Normal", Kind = 1, Known = true });
    }

    private static Style ReadStyle(ReadOnlyMemory<byte> data, int baseSize, HashSet<string> ids)
    {
        var d = data.Span;
        int number = DocFile.U16(d, 0) & 0xFFF, kind = DocFile.U16(d, 2), next = DocFile.U16(d, 4);
        var s = new Style { Kind = kind & 15, Base = kind >> 4, Next = next >> 4, Flags = DocFile.U16(d, 8) };
        if (baseSize >= 12) s.Link = DocFile.U16(d, 10) & 0xFFF;
        if (s.Link == 0) s.Link = None;
        var at = baseSize;
        var length = Math.Min(DocFile.U16(d, at), Math.Max(0, (d.Length - at - 2) / 2));
        var stored = Encoding.Unicode.GetString(d.Slice(Math.Min(at + 2, d.Length), length * 2));
        var known = number < BuiltIn.Length ? BuiltIn[number] : MoreBuiltIn.GetValueOrDefault(number);
        s.Known = known is not null;
        // a name may be followed by others for the same style
        s.Name = known ?? stored.Split(',')[0].Trim();
        if (s.Name.Length == 0) s.Name = "Style";
        var id = string.Concat(s.Name.Where(char.IsLetterOrDigit));
        if (s.Known && id.Length > 0) id = char.ToUpperInvariant(id[0]) + id[1..];
        if (id.Length == 0) id = "Style";
        var unique = id;
        for (var n = 1; !ids.Add(unique); n++) unique = id + n;
        s.Id = unique;

        at += 2 + length * 2 + 2;
        var parts = new List<ReadOnlyMemory<byte>>();
        for (var i = 0; i < (next & 15) && at + 2 <= d.Length; i++)
        {
            at += at & 1;
            var size = DocFile.U16(d, at);
            at += 2;
            if (at + size > d.Length) break;
            parts.Add(data.Slice(at, size));
            at += size;
        }
        List<Sprm> Part(int index, int skip) => index < parts.Count && parts[index].Length > skip ? Sprm.Read(parts[index][skip..]) : [];
        switch (s.Kind)
        {
            case 1: (s.Paragraph, s.Character) = (Part(0, 2), Part(1, 0)); break;
            case 2: s.Character = Part(0, 0); break;
            case 3: (s.Table, s.Paragraph, s.Character) = (Part(0, 0), Part(1, 2), Part(2, 0)); break;
            case 4: s.Paragraph = Part(0, 2); break;
        }
        return s;
    }

    // ───────────── writing ─────────────

    public string FontsXml() => "<w:fonts " + DocConverter.Names + ">" + _fontsXml + "</w:fonts>";

    public string ToXml()
    {
        var sb = new StringBuilder("<w:styles " + DocConverter.Names + "><w:docDefaults><w:rPrDefault><w:rPr>");
        var fonts = new PropSet(PropSet.RunOrder);
        foreach (var (script, number) in new[] { ("ascii", 0), ("eastAsia", 1), ("hAnsi", 2), ("cs", 3) })
            if (Font(_standardFonts[number]) is { } name) fonts.Attr("rFonts", script, name);
        sb.Append(fonts.ToXml()).Append("</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>");
        var defaults = new HashSet<int>();
        foreach (var s in _styles)
        {
            if (s is null || s.Kind is < 1 or > 4) continue;
            var type = s.Kind switch { 1 => "paragraph", 2 => "character", 3 => "table", _ => "numbering" };
            var isDefault = s.Known && s.Name is "Normal" or "Default Paragraph Font" or "Normal Table" or "No List" && defaults.Add(s.Kind);
            sb.Append($"<w:style w:type=\"{type}\"{(isDefault ? " w:default=\"1\"" : "")}{(s.Known ? "" : " w:customStyle=\"1\"")} w:styleId=\"{s.Id}\"><w:name w:val=\"{DocLook.Attr(s.Name)}\"/>");
            if (At(s.Base) is { } basedOn && basedOn != s && basedOn.Kind == s.Kind) sb.Append($"<w:basedOn w:val=\"{basedOn.Id}\"/>");
            if (s.IsParagraph && At(s.Next) is { IsParagraph: true } nextStyle && nextStyle != s) sb.Append($"<w:next w:val=\"{nextStyle.Id}\"/>");
            if (At(s.Link) is { } link && link != s && link.Kind + s.Kind == 3) sb.Append($"<w:link w:val=\"{link.Id}\"/>");
            if ((s.Flags & 0x01) != 0) sb.Append("<w:autoRedefine/>");
            if ((s.Flags & 0x02) != 0) sb.Append("<w:hidden/>");
            if ((s.Flags & 0x100) != 0) sb.Append("<w:semiHidden/>");
            if ((s.Flags & 0x800) != 0) sb.Append("<w:unhideWhenUsed/>");
            if ((s.Flags & 0x1000) != 0) sb.Append("<w:qFormat/>");
            var paragraph = new PropSet(PropSet.ParagraphOrder);
            DocProps.Paragraph(paragraph, s.Paragraph);
            if (s.Kind is 1 or 3 or 4 && paragraph.ToXml() is { Length: > 0 } p) sb.Append($"<w:pPr>{p}</w:pPr>");
            var character = new PropSet(PropSet.RunOrder);
            DocProps.Characters(character, s.Character, this, toggle => At(s.Base) is not null && Has(s.Base, toggle));
            if (s.Kind != 4 && character.ToXml() is { Length: > 0 } r) sb.Append($"<w:rPr>{r}</w:rPr>");
            if (s.Name == "Normal Table") sb.Append("<w:tblPr><w:tblInd w:w=\"0\" w:type=\"dxa\"/><w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/><w:left w:w=\"108\" w:type=\"dxa\"/><w:bottom w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr>");
            sb.Append("</w:style>");
        }
        return sb.Append("</w:styles>").ToString();
    }
}
