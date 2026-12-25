using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Rtf;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>
/// Writes a docx as RTF 1.9. RTF says with every paragraph and every stretch of text all of its formatting, whatever the style says: it is
/// worked out by the same style sheet the layout uses. This part has the text; the others the front matter, tables and drawings.
/// </summary>
internal sealed partial class RtfWriter
{
    private readonly OfficePackage _package;
    private readonly WordDocument _doc;
    private readonly RtfText _text;
    private readonly SortedDictionary<LossKind, int> _losses = [];
    private readonly Dictionary<string, int> _styleNumbers = new(StringComparer.Ordinal), _authors = new(StringComparer.Ordinal);
    private readonly Dictionary<int, int> _listNumbers = [];
    private readonly ListCounter _counter;
    private StringBuilder _sb = new();
    private readonly PropPool _pool = new();
    private int _shapes = 1025;

    private RtfWriter(OfficePackage package)
    {
        _package = package;
        _doc = WordReader.Read(package);
        _text = new RtfText(_doc.Styles.Resolve(RunProps.Empty, _doc.Styles.DefaultParagraphStyle).Ascii);
        _counter = new ListCounter(_doc.Numbering);
        CountStyles();
        foreach (var l in _doc.Numbering.Lists.Keys.Where(id => id > 0 && _doc.Numbering.DefinitionOf(id) is not null).Order()) _listNumbers[l] = _listNumbers.Count + 1;
    }

    public static ForeignResult Write(byte[] docx)
    {
        using var package = OfficePackage.Open(docx);
        var w = new RtfWriter(package);
        var bytes = Encoding.ASCII.GetBytes(w.Run());
        return new ForeignResult(bytes, [.. w._losses.Select(static l => new ForeignLoss(l.Key, l.Value))]);
    }

    private void Lose(LossKind kind) => _losses[kind] = _losses.GetValueOrDefault(kind) + 1;

    /// <summary>One flow of text while it is written.</summary>
    /// <param name="Part">The part it comes from: links and pictures are looked up there.</param>
    /// <param name="Kind">Body, head, note…: a note has its number inside.</param>
    private sealed class Flow(string part, PartText source, PropsReader props, RtfStoryKind kind)
    {
        public string Part => part;
        public PartText Source => source;
        public PropsReader Props => props;
        public RtfStoryKind Kind => kind;
        /// <summary>Fields begun and not ended.</summary>
        public readonly Stack<Field> Fields = new();

        /// <summary>How many of them began outside of the table cell being written: those do not end in it.</summary>
        public int OuterFields;

        public int Paragraph;

        /// <summary>Tables around the text.</summary>
        public int Depth;

        public TableContext? Table;
    }

    /// <summary>A field that is open, and the paragraph it began in.</summary>
    private sealed class Field
    {
        public int Paragraph;
        public bool InCode = true;
    }

    private Flow Open(string part, RtfStoryKind kind)
    {
        var source = new PartText(_package.ReadText(part));
        return new Flow(part, source, new PropsReader(source, _pool), kind);
    }

    private StringBuilder W(string word) => _sb.Append('\\').Append(word);

    private StringBuilder W(string word, int n) => _sb.Append('\\').Append(word).Append(n.ToString(CultureInfo.InvariantCulture));

    // ───────────── blocks ─────────────

    /// <summary>Paragraphs and tables, also inside content controls and the like.</summary>
    private static IEnumerable<XElem> Blocks(XElem container)
    {
        foreach (var c in container.Children)
        {
            if (c.Name is "w:p" or "w:tbl" or "w:bookmarkStart" or "w:bookmarkEnd" or "w:commentRangeStart" or "w:commentRangeEnd" or "w:sectPr") yield return c;
            else if (c.Name is "w:sdt")
            {
                if (c.Child("w:sdtContent") is { } inside)
                    foreach (var x in Blocks(inside)) yield return x;
            }
            else if (c.Name is "w:customXml" or "w:ins" or "w:moveTo" or "w:del" or "w:moveFrom" or "w:smartTag")
                foreach (var x in Blocks(c)) yield return x;
            else if (c.Name is "mc:AlternateContent" && (c.Child("mc:Fallback") ?? c.Child("mc:Choice")) is { } either)
                foreach (var x in Blocks(either)) yield return x;
        }
    }

    /// <param name="end">What ends the last paragraph: "\par", "\cell", nothing in a note.</param>
    private void Text(Flow f, IReadOnlyList<XElem> blocks, string end)
    {
        for (var i = 0; i < blocks.Count; i++)
        {
            var b = blocks[i];
            var last = !blocks.Skip(i + 1).Any(static x => x.Name is "w:p" or "w:tbl");
            switch (b.Name)
            {
                case "w:p": Paragraph(f, b, last ? end : "\\par"); break;
                case "w:tbl":
                    WriteTable(f, b);
                    // a text ends with a paragraph
                    if (last)
                    {
                        W("pard").Append("\\plain");
                        if (f.Depth > 0) W("intbl").Append("\\itap").Append(f.Depth);
                        _sb.Append(end).Append("\r\n");
                    }
                    break;
                default: Mark(f, b); break;
            }
        }
        if (blocks.Count == 0 || !blocks.Any(static x => x.Name is "w:p" or "w:tbl"))
        {
            W("pard").Append("\\plain");
            if (f.Depth > 0) W("intbl").Append("\\itap").Append(f.Depth);
            _sb.Append(end).Append("\r\n");
        }
    }

    // ───────────── paragraphs ─────────────

    private void Paragraph(Flow f, XElem e, string end)
    {
        f.Paragraph++;
        var ppr = e.Child("w:pPr");
        var direct = f.Props.Para(ppr);
        var format = _doc.Styles.Resolve(direct, f.Table);
        var mark = _doc.Styles.Resolve(f.Props.Run(ppr?.Child("w:rPr")), format.StyleId, f.Table);
        // the number as text for programs that know no lists; the others leave it out
        var number = "";
        if (format.NumId > 0 && _listNumbers.ContainsKey(format.NumId) && _counter.Next(format.NumId, format.NumLevel) is { } label && format.List is { } level)
        {
            var run = _doc.Styles.Resolve(f.Props.Run(ppr?.Child("w:rPr")).With(level.Run), format.StyleId, f.Table);
            var sb = _sb;
            _sb = new StringBuilder("{\\listtext\\pard\\plain");
            Look(run);
            _sb.Append(' ');
            RtfText.Append(_sb, label);
            _sb.Append(level.Suffix switch { "space" => " ", "nothing" => "", _ => "\\tab" }).Append('}');
            number = _sb.ToString();
            _sb = sb;
        }
        Begin(f, format, mark);
        _sb.Append(number);
        Inline(f, e, format, mark);
        // what is left open does not reach beyond a cell or the whole text
        if (end != "\\par")
            while (f.Fields.Count > f.OuterFields) EndField(f, format, mark);
        _sb.Append('{');
        Look(mark);
        Change(ppr?.Child("w:rPr"));
        _sb.Append(end).Append("}\r\n");
    }

    /// <summary>\pard\plain and everything about the paragraph: at its start, and again where a group around several paragraphs has ended.</summary>
    private void Begin(Flow f, ParaFormat format, RunFormat mark)
    {
        W("pard").Append("\\plain");
        if (f.Depth > 0) W("intbl");
        if (format.StyleId is { } id && _styleNumbers.TryGetValue(id, out var n)) W("s", n);
        Look(format, f.Depth);
        Look(mark);
        _sb.Append(' ');
    }

    /// <summary>Formatting of a paragraph, compared with \pard.</summary>
    private void Look(ParaFormat f, int depth)
    {
        var p = f.Props;
        W(f.Align switch { ParaAlign.Center => "qc", ParaAlign.Right => f.RightToLeft ? "ql" : "qr", ParaAlign.Justify => "qj", ParaAlign.Distribute => "qd", _ => f.RightToLeft ? "qr" : "ql" });
        W(f.RightToLeft ? "rtlpar" : "ltrpar");
        int start = p.IndentStart ?? 0, end = p.IndentEnd ?? 0, first = p.IndentFirst ?? 0;
        if (first != 0) W("fi", first);
        if (f.RightToLeft) (start, end) = (end, start);
        W("li", start);
        W("ri", end);
        if (f.RightToLeft) (start, end) = (end, start);
        W("lin", start);
        W("rin", end);
        if (p.IndentStartChars is not null and not 0) W("culi", p.IndentStartChars.Value);
        if (p.IndentEndChars is not null and not 0) W("curi", p.IndentEndChars.Value);
        if (p.IndentFirstChars is not null and not 0) W("cufi", p.IndentFirstChars.Value);
        if (p.SpaceBefore is > 0) W("sb", p.SpaceBefore.Value);
        if (p.SpaceAfter is > 0) W("sa", p.SpaceAfter.Value);
        if (p.SpaceBeforeLines is > 0) W("lisb", p.SpaceBeforeLines.Value);
        if (p.SpaceAfterLines is > 0) W("lisa", p.SpaceAfterLines.Value);
        if (p.SpaceBeforeAuto == true) W("sbauto1");
        if (p.SpaceAfterAuto == true) W("saauto1");
        if (p.Line is { } line && (f.LineRule != LineRule.Auto || line != 240)) W("sl", f.LineRule == LineRule.Exact ? -line : line).Append(f.LineRule == LineRule.Auto ? "\\slmult1" : "\\slmult0");
        if (f.KeepNext) W("keepn");
        if (f.KeepLines) W("keep");
        if (f.PageBreakBefore) W("pagebb");
        W(f.WidowControl ? "widctlpar" : "nowidctlpar");
        if (f.ContextualSpacing) W("contextualspace");
        if (p.SuppressLineNumbers == true) W("noline");
        if (p.SuppressHyphens == true) W("hyphpar0");
        if (p.MirrorIndents == true) W("indmirror");
        if (p.SnapToGrid == false) W("nosnaplinegrid");
        if (f.OutlineLevel < 9) W("outlinelevel", f.OutlineLevel);
        if (p.TextAlignment is { } align && align != "auto") W(align switch { "top" => "fahang", "center" => "facenter", "bottom" => "favar", _ => "faroman" });
        foreach (var t in f.Tabs)
        {
            if (t.Kind == "bar")
            {
                W("tb", t.Position);
                continue;
            }
            if (t.Kind is "center" or "right" or "end" or "decimal") W(t.Kind switch { "center" => "tqc", "decimal" => "tqdec", _ => "tqr" });
            if (t.Leader is { } leader) W(leader switch { "hyphen" => "tlhyph", "underscore" => "tlul", "middleDot" => "tlmdot", "heavy" => "tlth", _ => "tldot" });
            W("tx", t.Position);
        }
        if (p.Borders is { } b)
        {
            Border("brdrt", b.Top);
            Border("brdrl", b.Left);
            Border("brdrb", b.Bottom);
            Border("brdrr", b.Right);
            Border("brdrbtw", b.Between);
            Border("brdrbar", b.Bar);
        }
        if (p.Shading is { } s) Shading(s, "cbpat", "cfpat", "shading", "bg");
        if (p.Frame is { } frame) Frame(frame);
        if (f.NumId > 0 && _listNumbers.TryGetValue(f.NumId, out var list)) W("ls", list).Append("\\ilvl").Append(f.NumLevel);
        W("itap", depth);
    }

    private void Frame(FrameProps f)
    {
        if (f.DropCap is { } drop && drop != "none") W("dropcapli", f.Lines ?? 3).Append(drop == "margin" ? "\\dropcapt2" : "\\dropcapt1");
        if (f.Width is > 0) W("absw", f.Width.Value);
        if (f.Height is > 0) W("absh", f.HeightRule == "exact" ? -f.Height.Value : f.Height.Value);
        W(f.HAnchor switch { "page" => "phpg", "margin" => "phmrg", _ => "phcol" });
        W(f.VAnchor switch { "page" => "pvpg", "text" => "pvpara", _ => "pvmrg" });
        if (f.XAlign is { } x) W(x switch { "center" => "posxc", "right" => "posxr", "inside" => "posxi", "outside" => "posxo", _ => "posxl" });
        else if (f.X is { } left) W(left < 0 ? "posnegx" : "posx", left);
        if (f.YAlign is { } y) W(y switch { "center" => "posyc", "bottom" => "posyb", "inside" => "posyin", "outside" => "posyout", "inline" => "posyil", _ => "posyt" });
        else if (f.Y is { } top) W(top < 0 ? "posnegy" : "posy", top);
        if (f.HSpace > 0) W("dfrmtxtx", f.HSpace);
        if (f.VSpace > 0) W("dfrmtxty", f.VSpace);
        W(f.Wrap switch { "none" => "overlay", "notBeside" or "auto" => "nowrap", "tight" => "wraptight", "through" => "wrapthrough", _ => "wraparound" });
        if (f.AnchorLock) W("abslock1");
    }

    private int Color(WColor? color) => color is not { } c || c.Resolve(_doc.Theme) is not { } rgb ? 0 : _text.Color(rgb, ThemeWords(c));

    /// <summary>The name of a theme color in words, with how much lighter or darker it is.</summary>
    private static string ThemeWords(WColor c)
    {
        var name = c.Theme switch
        {
            "dark1" => "cmaindarkone", "light1" => "cmainlightone", "dark2" => "cmaindarktwo", "light2" => "cmainlighttwo", "accent1" => "caccentone", "accent2" => "caccenttwo", "accent3" => "caccentthree",
            "accent4" => "caccentfour", "accent5" => "caccentfive", "accent6" => "caccentsix", "hyperlink" => "chyperlink", "followedHyperlink" => "cfollowedhyperlink", "background1" => "cbackgroundone",
            "text1" => "ctextone", "background2" => "cbackgroundtwo", "text2" => "ctexttwo", _ => null,
        };
        if (name is null) return "";
        static int Part(string? hex) => int.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var v) ? v : 255;
        return $"\\{name}\\ctint{Part(c.Tint)}\\cshade{Part(c.Shade)}";
    }

    private void Border(string side, WBorder? b, bool none = false)
    {
        if (b is null) return;
        if (!b.Visible)
        {
            if (none) W(side).Append("\\brdrnone");
            return;
        }
        W(side);
        W(b.Style switch
        {
            "thick" => "brdrth", "double" => "brdrdb", "dotted" => "brdrdot", "dashed" => "brdrdash", "dashSmallGap" => "brdrdashsm", "dotDash" => "brdrdashd", "dotDotDash" => "brdrdashdd", "triple" => "brdrtriple",
            "thinThickSmallGap" => "brdrtnthsg", "thickThinSmallGap" => "brdrthtnsg", "thinThickThinSmallGap" => "brdrtnthtnsg", "thinThickMediumGap" => "brdrtnthmg", "thickThinMediumGap" => "brdrthtnmg",
            "thinThickThinMediumGap" => "brdrtnthtnmg", "thinThickLargeGap" => "brdrtnthlg", "thickThinLargeGap" => "brdrthtnlg", "thinThickThinLargeGap" => "brdrtnthtnlg", "wave" => "brdrwavy", "doubleWave" => "brdrwavydb",
            "dashDotStroked" => "brdrdashdotstr", "threeDEmboss" => "brdremboss", "threeDEngrave" => "brdrengrave", "outset" => "brdroutset", "inset" => "brdrinset", _ => "brdrs",
        });
        if (b.Shadow) W("brdrsh");
        W("brdrw", Math.Max(1, (int)Math.Round(b.Size * 20 / 8.0)));
        if (b.Space > 0) W("brsp", b.Space * 20);
        if (Color(b.Color) is > 0 and var c) W("brdrcf", c);
        _sb.Append(' ');
    }

    /// <summary>Background and pattern, with the words of characters, paragraphs or cells.</summary>
    private void Shading(WShading s, string back, string front, string percent, string pattern)
    {
        if (s.Pattern is "nil") return;
        if (Color(s.Fill) is > 0 and var fill) W(back, fill);
        if (Color(s.Color) is > 0 and var color) W(front, color);
        if (s.Pattern == "solid") W(percent, 10000);
        else if (s.Pattern.StartsWith("pct", StringComparison.Ordinal) && int.TryParse(s.Pattern.AsSpan(3), NumberStyles.None, CultureInfo.InvariantCulture, out var n)) W(percent, n switch { 12 => 1250, 37 => 3750, 62 => 6250, 87 => 8750, _ => n * 100 });
        else if (s.Pattern switch
                 {
                     "thinHorzStripe" => "horiz", "thinVertStripe" => "vert", "thinReverseDiagStripe" => "fdiag", "thinDiagStripe" => "bdiag", "thinHorzCross" => "cross", "thinDiagCross" => "dcross", "horzStripe" => "dkhoriz",
                     "vertStripe" => "dkvert", "reverseDiagStripe" => "dkfdiag", "diagStripe" => "dkbdiag", "horzCross" => "dkcross", "diagCross" => "dkdcross", _ => null,
                 } is { } name) W(pattern + (pattern == "clbg" && name == "dkhoriz" ? "dkhor" : name));
    }

    // ───────────── characters ─────────────

    private static readonly string[] UnderlineWords =
        ["ulnone", "ul", "ulw", "uldb", "uld", "uldash", "uldashd", "uldashdd", "ulth", "ulwave", "ulthd", "ulthdash", "ulthdashd", "ulthdashdd", "ulhwave", "ulldash", "ululdbwave", "ulthldash"];

    private static readonly Dictionary<string, uint> Pens = new(StringComparer.Ordinal)
    {
        ["black"] = 0x000000, ["blue"] = 0x0000FF, ["cyan"] = 0x00FFFF, ["green"] = 0x00FF00, ["magenta"] = 0xFF00FF, ["red"] = 0xFF0000, ["yellow"] = 0xFFFF00, ["white"] = 0xFFFFFF, ["darkBlue"] = 0x000080,
        ["darkCyan"] = 0x008080, ["darkGreen"] = 0x008000, ["darkMagenta"] = 0x800080, ["darkRed"] = 0x800000, ["darkYellow"] = 0x808000, ["darkGray"] = 0x808080, ["lightGray"] = 0xC0C0C0,
    };

    /// <summary>Formatting of text, compared with \plain.</summary>
    private void Look(RunFormat r)
    {
        var p = r.Props;
        // right-to-left and complex scripts have a look of their own; without one they follow the rest
        if (r.Complex != r.Ascii || r.SizeComplex != r.Size || r.BoldComplex != r.Bold || r.ItalicComplex != r.Italic || p.RightToLeft == true)
        {
            W("rtlch\\fcs1 ");
            W("af", _text.Font(r.Complex));
            W("afs", (int)Math.Round(r.SizeComplex * 2));
            if (r.BoldComplex) W("ab");
            if (r.ItalicComplex) W("ai");
            _sb.Append(p.RightToLeft == true ? " " : " \\ltrch\\fcs0 ");
        }
        if (p.Style is { } style && _doc.Styles.Get(style) is { Kind: StyleKind.Character } && _styleNumbers.TryGetValue(style, out var n)) W("cs", n);
        if (r.EastAsia != r.Ascii && p.Fonts?.EastAsia is not null) W("dbch\\af", _text.Font(r.EastAsia)).Append("\\loch");
        if (r.HAnsi != r.Ascii) W("hich\\af", _text.Font(r.HAnsi)).Append("\\loch\\f").Append(_text.Font(r.Ascii));
        else W("f", _text.Font(r.Ascii));
        W("fs", (int)Math.Round(r.Size * 2));
        if (r.Bold) W("b");
        if (r.Italic) W("i");
        if (r.Caps) W("caps");
        if (r.SmallCaps) W("scaps");
        if (r.Strike) W("strike");
        if (r.DoubleStrike) W("striked1");
        if (r.Outline) W("outl");
        if (r.Shadow) W("shad");
        if (r.Emboss) W("embo");
        if (r.Imprint) W("impr");
        if (r.Hidden) W("v");
        if (p.NoProof == true) W("noproof");
        if (Color(p.Color) is > 0 and var color) W("cf", color);
        if (p.Spacing is not null and not 0) W("expnd", (int)Math.Round(p.Spacing.Value / 5.0)).Append("\\expndtw").Append(p.Spacing.Value.ToString(CultureInfo.InvariantCulture));
        if (p.Scale is not null and not 100) W("charscalex", p.Scale.Value);
        if (p.Kern is > 0) W("kerning", p.Kern.Value);
        if (p.Position is not null and not 0) W(p.Position > 0 ? "up" : "dn", Math.Abs(p.Position.Value));
        if (r.Superscript) W("super");
        if (r.Subscript) W("sub");
        if (r.Highlight is { } pen && Pens.TryGetValue(pen, out var rgb)) W("highlight", _text.Color(new Rgba(0xFF000000 | rgb)));
        if (r.Underline is { } line) W(UnderlineWords[Math.Max(1, Array.IndexOf(RtfChars.Underlines, line))]);
        if (Color(p.UnderlineColor) is > 0 and var under) W("ulc", under);
        if (p.Border is { Visible: true } border) Border("chbrdr", border);
        if (p.Shading is { } s) Shading(s, "chcbpat", "chcfpat", "chshdng", "chbg");
        if (Language(p.Lang) is > 0 and var lang) W("lang", lang).Append("\\langnp").Append(lang.ToString(CultureInfo.InvariantCulture));
        if (Language(p.LangEastAsia) is > 0 and var asia) W("langfe", asia).Append("\\langfenp").Append(asia.ToString(CultureInfo.InvariantCulture));
    }

    private static int Language(string? name)
    {
        if (string.IsNullOrEmpty(name)) return 0;
        try
        {
            return CultureInfo.GetCultureInfo(name).LCID is var id and not 0x1000 and not 0x7F ? id : 0;
        }
        catch (CultureNotFoundException)
        {
            return 0;
        }
    }

    /// <summary>Inserted or deleted, by whom and when.</summary>
    private void Change(XElem? around)
    {
        if (around is null) return;
        foreach (var c in around.Name is "w:ins" or "w:del" or "w:moveTo" or "w:moveFrom" ? [around] : around.Children)
        {
            if (c.Name is "w:ins" or "w:moveTo") W("revised\\revauth", Author(c)).Append("\\revdttm").Append(Date(c["w:date"]).ToString(CultureInfo.InvariantCulture)).Append(' ');
            else if (c.Name is "w:del" or "w:moveFrom") W("deleted\\revauthdel", Author(c)).Append("\\revdttmdel").Append(Date(c["w:date"]).ToString(CultureInfo.InvariantCulture)).Append(' ');
        }
    }

    private int Author(XElem change)
    {
        var name = change["w:author"] ?? "";
        if (!_authors.TryGetValue(name, out var n)) _authors[name] = n = _authors.Count + 1; // 0 = unknown
        return n;
    }

    /// <summary>Minutes, hours, day, month and year packed into one number.</summary>
    private static int Date(string? date) =>
        !DateTime.TryParse(date, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var d) || d.Year is < 1900 or > 2411 ? 0
            : unchecked((int)((uint)d.Minute | (uint)d.Hour << 6 | (uint)d.Day << 11 | (uint)d.Month << 16 | (uint)(d.Year - 1900) << 20 | (uint)d.DayOfWeek << 29));
}
