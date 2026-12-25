using System.Text;
using BetterNotepad.Office.Legacy.Word;
using BetterNotepad.Office.Rtf;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>
/// The style sheet. A style of RTF says everything about its look, not only what differs from the one it is based on, and so does the
/// text: here both become differences again.
/// </summary>
internal sealed class RtfStyles(RtfTables tables)
{
    public enum Kind { Paragraph, Character, Table, Section }

    public sealed class Style
    {
        public Kind Kind;
        public int Number, Base = -1, Next = -1, Link = -1, Priority = -1;
        public string Name = "", Id = "", Aliases = "";
        public bool Hidden, UnhideWhenUsed, Quick;
        public int[] C = RtfState.NoChars, P = RtfState.NoPara;
    }

    private readonly Dictionary<int, Style> _styles = [];
    private readonly HashSet<string> _ids = new(StringComparer.OrdinalIgnoreCase);

    public void Add(Style s)
    {
        if (s.Kind == Kind.Section || _styles.ContainsKey(s.Number)) return;
        var names = s.Name.Split(',', 2);
        (s.Name, s.Aliases) = (names[0].Trim(), names.Length > 1 ? names[1].Trim() : "");
        if (s.Number == 0 && s.Kind == Kind.Paragraph) s.Name = "Normal"; // named in the language of the program that wrote it
        if (s.Name.Length == 0) s.Name = "Style" + s.Number;
        var id = string.Concat(s.Name.Where(char.IsLetterOrDigit));
        if (id.Length == 0) id = "Style" + s.Number;
        id = char.ToUpperInvariant(id[0]) + id[1..];
        s.Id = id;
        for (var n = 1; !_ids.Add(s.Id); n++) s.Id = id + n;
        _styles[s.Number] = s;
    }

    /// <summary>By the number as properties hold it (+ 1); null = none, or the standard one.</summary>
    public string? IdOf(int number) => number > 1 && _styles.TryGetValue(number - 1, out var s) ? s.Id : null;

    public string? TableId(int number) => _styles.TryGetValue(number, out var s) && s.Kind == Kind.Table ? s.Id : null;

    /// <summary>The look of a paragraph style; of the standard one for a number nobody knows.</summary>
    public Style Paragraph(int number) => _styles.TryGetValue(Math.Max(0, number - 1), out var s) && s.Kind == Kind.Paragraph ? s : Standard;

    public Style? Character(int number) => _styles.TryGetValue(number - 1, out var s) && s.Kind == Kind.Character ? s : null;

    private Style? _standard;

    private Style Standard => _styles.TryGetValue(0, out var s) && s.Kind == Kind.Paragraph ? s : _standard ??= new Style { Name = "Normal", Id = "Normal" };

    private readonly Dictionary<(int, int), int[]> _both = [];

    /// <summary>Characters in a paragraph with one style, themselves with another: what the second says counts over the first.</summary>
    public int[] Under(int paragraph, int character)
    {
        var p = Paragraph(paragraph).C;
        if (Character(character) is not { } c) return p;
        if (_both.TryGetValue((paragraph, character), out var known)) return known;
        var both = (int[])p.Clone();
        for (var i = 0; i < both.Length; i++)
            if (c.C[i] != RtfState.NoChars[i]) both[i] = c.C[i];
        return _both[(paragraph, character)] = both;
    }

    // ───────────── writing ─────────────

    public string ToXml(RtfChars chars, RtfParas paras, bool widows, int language, int languageAsia)
    {
        var sb = new StringBuilder("<w:styles " + DocConverter.Names + "><w:docDefaults><w:rPrDefault><w:rPr>");
        // what \plain and \pard give
        var name = DocLook.Attr(tables.FontName(0) ?? "Times New Roman");
        sb.Append($"<w:rFonts w:ascii=\"{name}\" w:eastAsia=\"{name}\" w:hAnsi=\"{name}\" w:cs=\"{name}\"/><w:sz w:val=\"24\"/><w:szCs w:val=\"24\"/>");
        if (DocLook.Language(language) is { } l) sb.Append($"<w:lang w:val=\"{l}\"{(DocLook.Language(languageAsia) is { } asia ? $" w:eastAsia=\"{asia}\"" : "")}/>");
        sb.Append("</w:rPr></w:rPrDefault><w:pPrDefault>").Append(widows ? "" : "<w:pPr><w:widowControl w:val=\"0\"/></w:pPr>").Append("</w:pPrDefault></w:docDefaults>");
        var all = _styles.Values.ToList();
        if (!_styles.ContainsKey(0)) all.Insert(0, Standard);
        foreach (var s in all) Write(sb, s, chars, paras);
        return sb.Append("</w:styles>").ToString();
    }

    private void Write(StringBuilder sb, Style s, RtfChars chars, RtfParas paras)
    {
        var kind = s.Kind switch { Kind.Character => "character", Kind.Table => "table", _ => "paragraph" };
        var under = s.Base >= 0 && s.Base != s.Number && _styles.TryGetValue(s.Base, out var b) && b.Kind == s.Kind && !Circular(s) ? b : null;
        sb.Append($"<w:style w:type=\"{kind}\"{(s.Number == 0 || s.Name is "Default Paragraph Font" or "Normal Table" ? " w:default=\"1\"" : "")} w:styleId=\"{s.Id}\"><w:name w:val=\"{DocLook.Attr(s.Name)}\"/>");
        if (s.Aliases.Length > 0) sb.Append($"<w:aliases w:val=\"{DocLook.Attr(s.Aliases)}\"/>");
        if (under is not null) sb.Append($"<w:basedOn w:val=\"{under.Id}\"/>");
        if (s.Kind == Kind.Paragraph && s.Next >= 0 && s.Next != s.Number && _styles.TryGetValue(s.Next, out var next) && next.Kind == Kind.Paragraph) sb.Append($"<w:next w:val=\"{next.Id}\"/>");
        if (s.Link >= 0 && _styles.TryGetValue(s.Link, out var link) && link.Kind != s.Kind) sb.Append($"<w:link w:val=\"{link.Id}\"/>");
        if (s.Priority >= 0) sb.Append($"<w:uiPriority w:val=\"{s.Priority}\"/>");
        if (s.Hidden) sb.Append("<w:semiHidden/>");
        if (s.UnhideWhenUsed) sb.Append("<w:unhideWhenUsed/>");
        if (s.Quick) sb.Append("<w:qFormat/>");
        if (s.Kind == Kind.Table)
        {
            // the look of its cells is written with every cell
            sb.Append("<w:tblPr><w:tblInd w:w=\"0\" w:type=\"dxa\"/><w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/><w:left w:w=\"108\" w:type=\"dxa\"/><w:bottom w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style>");
            return;
        }
        if (s.Kind == Kind.Paragraph && paras.Xml(s.P, under?.P ?? RtfState.NoPara, null, NumberOf(s)) is { Length: > 0 } p) sb.Append($"<w:pPr>{p}</w:pPr>");
        if (chars.Xml(s.C, under?.C ?? RtfState.NoChars) is { Length: > 0 } r) sb.Append($"<w:rPr>{r}</w:rPr>");
        sb.Append("</w:style>");
    }

    private static string NumberOf(Style s) => s.P[(int)Pa.List] > 0 ? $"<w:numPr>{(s.P[(int)Pa.Level] > 0 ? $"<w:ilvl w:val=\"{s.P[(int)Pa.Level]}\"/>" : "")}<w:numId w:val=\"{s.P[(int)Pa.List]}\"/></w:numPr>" : "";

    private bool Circular(Style s)
    {
        var at = s;
        for (var i = 0; i < 64; i++)
        {
            if (at.Base < 0 || !_styles.TryGetValue(at.Base, out var b)) return false;
            if (b == s) return true;
            at = b;
        }
        return true;
    }

    // ───────────── reading ─────────────

    /// <summary>{\stylesheet …}: every group in it is a style.</summary>
    public sealed class Sheet(RtfStyles styles, RtfChars chars, RtfParas paras) : RtfDest
    {
        public RtfDest Open(RtfState s)
        {
            s.Plain();
            s.Pard();
            return new Entry(styles, chars, paras);
        }
    }

    /// <summary>One style.</summary>
    public sealed class Entry(RtfStyles styles, RtfChars chars, RtfParas paras) : RtfDest
    {
        private readonly Style _style = new();
        private readonly StringBuilder _name = new();
        private bool _named;

        public override void Word(RtfState s, RtfScanner t)
        {
            switch (t.Word)
            {
                case "s": (_style.Kind, _style.Number) = (Kind.Paragraph, t.Number); break;
                case "cs": (_style.Kind, _style.Number) = (Kind.Character, t.Number); break;
                case "ts": (_style.Kind, _style.Number) = (Kind.Table, t.Number); break;
                case "ds": (_style.Kind, _style.Number) = (Kind.Section, t.Number); break;
                case "sbasedon": _style.Base = t.Number == 222 ? -1 : t.Number; break;
                case "snext": _style.Next = t.Number; break;
                case "slink": _style.Link = t.Number; break;
                case "spriority": _style.Priority = t.Number; break;
                case "ssemihidden": _style.Hidden = t.On; break;
                case "sunhideused": _style.UnhideWhenUsed = t.On; break;
                case "sqformat": _style.Quick = true; break;
                case "additive" or "sautoupd" or "slocked" or "spersonal" or "scompose" or "sreply": break;
                default:
                    if (!paras.Word(s, t)) chars.Word(s, t);
                    break;
            }
        }

        public override void Text(RtfState s, string text)
        {
            if (_named) return;
            var end = text.IndexOf(';');
            _name.Append(end < 0 ? text : text[..end]);
            _named = end >= 0;
        }

        public override void Close(RtfState s)
        {
            _style.Name = _name.ToString();
            (_style.C, _style.P) = (s.C, s.P);
            // (Word repeats a table style for each of its parts: the first counts)
            styles.Add(_style);
        }
    }
}
