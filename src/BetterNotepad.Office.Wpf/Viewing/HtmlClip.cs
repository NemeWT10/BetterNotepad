using System.Globalization;
using System.IO;
using System.Net;
using System.Text;
using BetterNotepad.Office.Drawing;

namespace BetterNotepad.Office.Wpf.Viewing;

/// <summary>
/// Reads the HTML browsers, Word, Excel and Google Docs put on the clipboard: headings, lists, tables, links and character formatting.
/// Tolerates missing end tags. Pictures only come from the clipboard itself (data URIs, Word's own temporary files) — nothing is
/// ever fetched from an address.
/// </summary>
internal sealed class HtmlClip
{
    /// <summary>An open element with what it hands down.</summary>
    private sealed record Frame(string Tag, ClipLook Look)
    {
        public bool Skip { get; init; }
        public bool Pre { get; init; }
        public ClipAlign? Align { get; init; }
        public int Heading { get; init; }
        /// <summary>A heading that is not bold.</summary>
        public bool IsLight { get; init; }
        public bool Quote { get; init; }
        /// <summary>Shown in capitals.</summary>
        public bool Upper { get; init; }
        public bool Block { get; init; }
        /// <summary>Word's list marker inside the text (mso-list:Ignore): tells bullet from number and is not text.</summary>
        public bool Marker { get; init; }
        // set for ul / ol
        public ClipList List { get; init; }
        public int Level { get; init; } = -1;
        public int ListId { get; init; }
        public string? NumberFormat { get; init; }
        public int Start { get; init; } = 1;
        /// <summary>Paragraph measures said by the element itself.</summary>
        public Dictionary<string, string>? Css { get; init; }
    }

    /// <summary>Where blocks go: the text itself or a table cell.</summary>
    private sealed class Place(List<ClipBlock> blocks)
    {
        public List<ClipBlock> Blocks { get; } = blocks;
        public ClipParagraph? Open;
        public ClipTable? Table;
        public ClipRow? Row;
        /// <summary>Index of the element the place belongs to: end tags inside do not reach further.</summary>
        public int Depth;
    }

    private static readonly HashSet<string> Blocks = new(StringComparer.Ordinal)
    {
        "p", "div", "h1", "h2", "h3", "h4", "h5", "h6", "ul", "ol", "li", "blockquote", "pre", "section", "article", "header", "footer", "main", "nav", "aside", "address", "figure", "figcaption", "dl", "dt", "dd",
        "form", "fieldset", "table", "tr", "td", "th", "thead", "tbody", "tfoot", "caption", "center", "hr", "body", "html", "details", "summary",
    };

    private static readonly HashSet<string> Void = new(StringComparer.Ordinal) { "br", "img", "hr", "meta", "link", "input", "col", "base", "area", "wbr", "source", "param", "embed" };

    private static readonly HashSet<string> Ignored = new(StringComparer.Ordinal) { "head", "title", "xml", "noscript", "template", "svg", "object", "iframe", "button", "select", "textarea", "audio", "video", "canvas" };

    private readonly string _html;
    private readonly Dictionary<string, string> _rules = new(StringComparer.Ordinal);
    private readonly List<Frame> _open = [new Frame("", ClipLook.Plain)];
    private readonly List<Place> _places = [];
    private readonly ClipContent _result = new();
    private readonly StringBuilder _marker = new();
    private bool _active, _blocks;
    private int _lists, _item, _missing;
    /// <summary>The list item whose first paragraph (the one with the bullet) was made already.</summary>
    private int _itemStarted;

    private HtmlClip(string html)
    {
        _html = html;
        _places.Add(new Place(_result.Blocks));
    }

    private Frame Top => _open[^1];
    private Place Here => _places[^1];

    public static ClipContent Read(string html) => Read(html, out _);

    /// <param name="html">With or without the header of the clipboard format.</param>
    /// <param name="missing">How many pictures were left out because only their address is there.</param>
    public static ClipContent Read(string html, out int missing)
    {
        var r = new HtmlClip(html);
        r.Run();
        missing = r._missing;
        return r._result;
    }

    private void Run()
    {
        // the header of the clipboard format is not text
        var at = _html.StartsWith("Version:", StringComparison.Ordinal) ? Math.Max(0, _html.IndexOf('<')) : 0;
        _active = !_html.Contains("<!--StartFragment", StringComparison.Ordinal);
        while (at < _html.Length)
        {
            var lt = _html.IndexOf('<', at);
            if (lt < 0) lt = _html.Length;
            if (lt > at) Text(_html.AsSpan(at, lt - at));
            if (lt == _html.Length) break;
            at = Tag(lt);
        }
        while (_places.Count > 1) LeavePlace();
        CloseParagraph();
        _result.Inline = !_blocks && _result.Blocks.Count <= 1;
    }

    // ───────────── tags ─────────────

    private int Tag(int lt)
    {
        var s = _html;
        if (string.CompareOrdinal(s, lt, "<!--", 0, 4) == 0)
        {
            var end = s.IndexOf("-->", lt + 4, StringComparison.Ordinal);
            if (end < 0) return s.Length;
            var body = s.AsSpan(lt + 4, end - lt - 4).Trim();
            if (body.StartsWith("StartFragment", StringComparison.Ordinal)) _active = true;
            else if (body.StartsWith("EndFragment", StringComparison.Ordinal)) _active = false;
            return end + 3;
        }
        if (lt + 1 < s.Length && s[lt + 1] is '!' or '?')
        {
            var end = s.IndexOf('>', lt);
            return end < 0 ? s.Length : end + 1;
        }
        var closing = lt + 1 < s.Length && s[lt + 1] == '/';
        var i = lt + (closing ? 2 : 1);
        var n = i;
        while (n < s.Length && (char.IsAsciiLetterOrDigit(s[n]) || s[n] is ':' or '-' or '_')) n++;
        if (n == i)
        {
            Text("<");
            return lt + 1;
        }
        var name = s[i..n].ToLowerInvariant();
        if (closing)
        {
            Close(name);
            return Behind(s.IndexOf('>', n));
        }
        var attributes = Attributes(ref n, out var empty);
        if (name is "style" or "script")
        {
            var end = s.IndexOf("</" + name, n, StringComparison.OrdinalIgnoreCase);
            if (end < 0) return s.Length;
            if (name == "style") CssText.ReadRules(s[n..end], _rules);
            return Behind(s.IndexOf('>', end));
        }
        Open(name, attributes, empty);
        return n;

        int Behind(int gt) => gt < 0 ? s.Length : gt + 1;
    }

    private Dictionary<string, string> Attributes(ref int i, out bool empty)
    {
        var s = _html;
        var list = new Dictionary<string, string>(StringComparer.Ordinal);
        empty = false;
        while (i < s.Length)
        {
            while (i < s.Length && char.IsWhiteSpace(s[i])) i++;
            if (i >= s.Length) break;
            if (s[i] == '>')
            {
                i++;
                break;
            }
            if (s[i] == '/')
            {
                empty = i + 1 < s.Length && s[i + 1] == '>';
                i++;
                continue;
            }
            var n = i;
            while (n < s.Length && !char.IsWhiteSpace(s[n]) && s[n] is not ('=' or '>' or '/')) n++;
            if (n == i)
            {
                i++;
                continue;
            }
            var name = s[i..n].ToLowerInvariant();
            i = n;
            while (i < s.Length && char.IsWhiteSpace(s[i])) i++;
            if (i >= s.Length || s[i] != '=')
            {
                list.TryAdd(name, "");
                continue;
            }
            i++;
            while (i < s.Length && char.IsWhiteSpace(s[i])) i++;
            if (i >= s.Length) break;
            string value;
            if (s[i] is '"' or '\'')
            {
                var end = s.IndexOf(s[i], i + 1);
                if (end < 0) end = s.Length;
                value = s[(i + 1)..end];
                i = Math.Min(s.Length, end + 1);
            }
            else
            {
                n = i;
                while (n < s.Length && !char.IsWhiteSpace(s[n]) && s[n] != '>') n++;
                value = s[i..n];
                i = n;
            }
            list.TryAdd(name, value.Contains('&') ? WebUtility.HtmlDecode(value) : value);
        }
        return list;
    }

    private void Open(string tag, Dictionary<string, string> a, bool empty)
    {
        switch (tag)
        {
            case "br":
                if (_active && !Top.Skip) Append("\n", Top.Look);
                return;
            case "img":
                if (_active && !Top.Skip) Picture(a);
                return;
            case "hr":
                CloseParagraph();
                return;
            case "col":
                Column(a);
                return;
        }
        if (Void.Contains(tag)) return;

        // end tags that may be left out
        var block = Blocks.Contains(tag);
        if (tag is "td" or "th") CloseCell();
        else if (tag is "tr" or "tbody" or "thead" or "tfoot")
        {
            CloseCell();
            CloseTo("tr", "table");
        }
        else if (block) CloseTo("p", "");
        if (tag == "li") CloseTo("li", "ul", "ol");
        else if (tag is "dt" or "dd")
        {
            CloseTo("dt", "dl");
            CloseTo("dd", "dl");
        }

        var css = Css(tag, a);
        var parent = Top;
        var skip = parent.Skip || Ignored.Contains(tag) || css.GetValueOrDefault("display") == "none" || css.GetValueOrDefault("mso-hide") == "all" || tag.StartsWith("w:", StringComparison.Ordinal) && tag != "w:sdt"; // (the field of a form: what is in it is text)
        var frame = parent with
        {
            Tag = tag, Skip = skip, Block = block, Look = Look(tag, a, css, parent.Look), Pre = parent.Pre || tag == "pre" || css.GetValueOrDefault("white-space") is "pre" or "pre-wrap" or "break-spaces", Css = block ? css : null,
            Align = Align(css.GetValueOrDefault("text-align") is { } said && said != "general" ? said : a.GetValueOrDefault("align"), tag is "center" or "th" ? ClipAlign.Center : tag is "table" ? null : parent.Align),
            Upper = css.GetValueOrDefault("text-transform") is { } shown ? shown == "uppercase" : parent.Upper,
            Marker = parent.Marker || css.GetValueOrDefault("mso-list")?.Trim().Equals("ignore", StringComparison.OrdinalIgnoreCase) == true,
        };
        if (tag.Length == 2 && tag[0] == 'h' && tag[1] is >= '1' and <= '6') frame = frame with { Heading = tag[1] - '0', IsLight = css.GetValueOrDefault("font-weight") is "normal" or "400" or "300", Look = frame.Look with { Bold = false } };
        if (tag == "blockquote") frame = frame with { Quote = true };
        if (tag is "ul" or "ol")
        {
            var level = parent.Level + 1;
            frame = frame with
            {
                List = tag == "ul" ? ClipList.Bullet : ClipList.Number, Level = level, ListId = level == 0 ? ++_lists : parent.ListId,
                NumberFormat = Format(css.GetValueOrDefault("list-style-type") ?? a.GetValueOrDefault("type")), Start = int.TryParse(a.GetValueOrDefault("start"), out var st) ? st : 1,
            };
        }
        if (tag == "li")
        {
            _item++;
            if (frame.Level < 0) frame = frame with { List = ClipList.Bullet, Level = 0, ListId = ++_lists };
            if (int.TryParse(a.GetValueOrDefault("aria-level"), out var al) && al is >= 1 and <= 9) frame = frame with { Level = al - 1 };
            if (Format(css.GetValueOrDefault("list-style-type")) is { } f) frame = frame with { NumberFormat = f };
        }
        if (block && !skip)
        {
            CloseParagraph();
            if (_active && tag is not ("html" or "body" or "div")) _blocks = true;
            switch (tag)
            {
                case "table": StartTable(a, css); break;
                case "tr" when Here.Table is not null:
                    Here.Row = new ClipRow { Header = _open.Any(static o => o.Tag == "thead") };
                    break;
                case "td" or "th": StartCell(tag, a, css); break;
            }
        }
        if (empty && !block) return;
        _open.Add(frame);
        if (Here.Depth < 0) Here.Depth = _open.Count - 1;
    }

    private void Close(string tag)
    {
        var i = _open.Count - 1;
        while (i > 0 && _open[i].Tag != tag)
        {
            // a stray end tag inside a cell must not end the cell
            if (i <= Here.Depth && tag is not ("td" or "th" or "tr" or "table" or "tbody" or "thead" or "tfoot")) return;
            i--;
        }
        if (i > 0) PopTo(i);
    }

    private void PopTo(int count)
    {
        while (_open.Count > count) Pop();
    }

    private void Pop()
    {
        var f = _open[^1];
        if (f.Marker && !_open[^2].Marker) EndMarker();
        if (f.Block && !f.Skip) CloseParagraph();
        _open.RemoveAt(_open.Count - 1);
        if (!f.Skip && f.Tag is "td" or "th" or "table" && _places.Count > 1 && _open.Count <= Here.Depth) LeavePlace();
    }

    /// <summary>Ends an open element of this kind unless one of the outer kinds comes first.</summary>
    private void CloseTo(string tag, string outer1, string outer2 = "")
    {
        for (var i = _open.Count - 1; i > Math.Max(0, Here.Depth); i--)
        {
            var t = _open[i].Tag;
            if (t == tag)
            {
                PopTo(i);
                return;
            }
            // a paragraph is only ended by a block directly inside of it
            if (t == outer1 || t == outer2 || tag == "p" && _open[i].Block) return;
        }
    }

    private void CloseCell()
    {
        for (var i = _open.Count - 1; i > 0; i--)
        {
            if (_open[i].Tag == "table") return;
            if (_open[i].Tag is not ("td" or "th")) continue;
            PopTo(i);
            return;
        }
    }

    // ───────────── looks ─────────────

    private Dictionary<string, string> Css(string tag, Dictionary<string, string> a)
    {
        var css = new Dictionary<string, string>(StringComparer.Ordinal);
        if (_rules.Count > 0)
        {
            Add(_rules.GetValueOrDefault(tag));
            if (a.TryGetValue("class", out var classes))
                foreach (var c in classes.ToLowerInvariant().Split(' ', StringSplitOptions.RemoveEmptyEntries))
                {
                    Add(_rules.GetValueOrDefault("." + c));
                    Add(_rules.GetValueOrDefault(tag + "." + c));
                }
        }
        Add(a.GetValueOrDefault("style"));
        return css;

        void Add(string? s)
        {
            if (s is null) return;
            foreach (var (n, v) in CssText.Declarations(s))
                switch (n)
                {
                    case "font": Font(v); break;
                    case "margin":
                        var p = v.Split(' ', StringSplitOptions.RemoveEmptyEntries);
                        if (p.Length == 0) break;
                        (css["margin-top"], css["margin-right"], css["margin-bottom"], css["margin-left"]) = (p[0], p[p.Length > 1 ? 1 : 0], p[p.Length > 2 ? 2 : 0], p[p.Length > 3 ? 3 : p.Length > 1 ? 1 : 0]);
                        break;
                    case "background":
                        if (CssText.Color(v) is not null) css["background-color"] = v;
                        break;
                    case "text-decoration-line": css["text-decoration"] = v.ToLowerInvariant(); break;
                    case "font-family": css[n] = v; break;
                    default: css[n] = v.ToLowerInvariant(); break;
                }
        }

        // font: italic bold 12pt/1.5 Arial, sans-serif
        void Font(string v)
        {
            var words = v.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            for (var i = 0; i < words.Length; i++)
            {
                var w = words[i].ToLowerInvariant();
                if (w is "italic" or "oblique") css["font-style"] = "italic";
                else if (w == "bold" || w.Length == 3 && w.EndsWith("00", StringComparison.Ordinal)) css["font-weight"] = w;
                else if (char.IsAsciiDigit(w[0]) || w[0] == '.')
                {
                    css["font-size"] = w.Split('/')[0];
                    if (i + 1 < words.Length) css["font-family"] = string.Join(' ', words[(i + 1)..]);
                    return;
                }
            }
        }
    }

    private static ClipLook Look(string tag, Dictionary<string, string> a, Dictionary<string, string> css, ClipLook look)
    {
        switch (tag)
        {
            case "b" or "strong" or "th": look = look with { Bold = true }; break;
            case "i" or "em" or "cite" or "dfn" or "var": look = look with { Italic = true }; break;
            case "u" or "ins": look = look with { Underline = true }; break;
            case "s" or "strike" or "del": look = look with { Strike = true }; break;
            case "sup": look = look with { Superscript = true, Subscript = false }; break;
            case "sub": look = look with { Subscript = true, Superscript = false }; break;
            case "code" or "kbd" or "samp" or "tt" or "pre": look = look with { Code = true }; break;
            case "mark": look = look with { Background = new Rgba(0xFFFFFF00) }; break;
            case "a" when a.TryGetValue("href", out var href) && Address(href) is { } link: look = look with { Link = link }; break;
            case "font":
                if (CssText.Color(a.GetValueOrDefault("color")) is { } fc) look = look with { Color = fc };
                if (a.TryGetValue("face", out var face)) look = look with { Font = CssText.Families(face).FirstOrDefault() ?? look.Font };
                break;
        }
        if (css.Count == 0) return look;
        if (css.TryGetValue("font-weight", out var w)) look = look with { Bold = w is "bold" or "bolder" || int.TryParse(w, out var n) && n >= 600 };
        if (css.TryGetValue("font-style", out var st)) look = look with { Italic = st is "italic" or "oblique" };
        if (css.TryGetValue("text-decoration", out var d))
        {
            if (d.Contains("underline", StringComparison.Ordinal)) look = look with { Underline = true };
            if (d.Contains("line-through", StringComparison.Ordinal)) look = look with { Strike = true };
            if (d.StartsWith("none", StringComparison.Ordinal)) look = look with { Underline = false, Strike = false };
        }
        if (css.TryGetValue("vertical-align", out var va) && tag is not ("td" or "th" or "tr" or "table"))
            look = va switch { "super" => look with { Superscript = true, Subscript = false }, "sub" => look with { Subscript = true, Superscript = false }, "baseline" => look with { Superscript = false, Subscript = false }, _ => look };
        if (css.TryGetValue("font-family", out var ff) && Family(ff) is { } font) look = look with { Font = font };
        // the smaller text of an index comes from being one
        if (css.TryGetValue("font-size", out var fs) && Size(fs, look.Size ?? 12) is { } size && !(look.Superscript || look.Subscript)) look = look with { Size = size };
        if (css.TryGetValue("color", out var c)) look = look with { Color = CssText.Color(c) };
        // the ground of a block or cell is not a text background
        if (css.TryGetValue("background-color", out var bg) && !Blocks.Contains(tag)) look = look with { Background = CssText.Color(bg) };
        return look;
    }

    private static string? Family(string list)
    {
        string? first = null;
        foreach (var f in CssText.Families(list))
        {
            var name = f.ToLowerInvariant() switch
            {
                "serif" or "ui-serif" => "Times New Roman", "sans-serif" or "ui-sans-serif" or "arimo" or "helvetica" or "helvetica neue" => "Arial", "monospace" or "ui-monospace" => "Consolas",
                "system-ui" or "-apple-system" or "blinkmacsystemfont" => "Segoe UI", "inherit" or "initial" => null, _ => f,
            };
            if (name is null) continue;
            if (Office.Wpf.Fonts.FontLibrary.Has(name)) return name;
            first ??= name;
        }
        return first;
    }

    private static double? Size(string v, double around)
    {
        double? pt = v switch
        {
            "xx-small" => 7, "x-small" => 7.5, "small" => 10, "medium" => 12, "large" => 13.5, "x-large" => 18, "xx-large" => 24, "smaller" => around / 1.2, "larger" => around * 1.2, _ => CssText.Length(v, around),
        };
        return pt is >= 1 and <= 1600 ? Math.Round(pt.Value * 2) / 2 : null;
    }

    private static string? Address(string href)
    {
        href = href.Trim();
        return href.Length is > 0 and <= 2000 && Uri.TryCreate(href, UriKind.Absolute, out var u) && u.Scheme is "http" or "https" or "mailto" or "ftp" or "tel" ? href : null;
    }

    private static ClipAlign? Align(string? v, ClipAlign? inherited) => v?.ToLowerInvariant() switch
    {
        "left" or "start" => ClipAlign.Left, "center" or "-webkit-center" => ClipAlign.Center, "right" or "end" => ClipAlign.Right, "justify" => ClipAlign.Justify, _ => inherited,
    };

    private static string? Format(string? css) => css?.Trim() switch
    {
        "decimal" or "1" => "decimal", "lower-alpha" or "lower-latin" or "a" => "lowerLetter", "upper-alpha" or "upper-latin" or "A" => "upperLetter", "lower-roman" or "i" => "lowerRoman", "upper-roman" or "I" => "upperRoman",
        "circle" => "circle", "square" => "square", "disc" => "disc", _ => null,
    };

    // ───────────── text ─────────────

    private void Text(ReadOnlySpan<char> raw)
    {
        if (!_active || Top.Skip) return;
        // between rows and cells there are only line ends of the source
        if (Here.Table is not null) return;
        var text = raw.Contains('&') ? WebUtility.HtmlDecode(raw.ToString()) : raw.ToString();
        if (Top.Upper) text = text.ToUpper(System.Globalization.CultureInfo.CurrentCulture);
        if (Top.Marker)
        {
            _marker.Append(text);
            return;
        }
        if (Top.Pre)
        {
            var lines = text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
            if (Here.Open is null && lines.StartsWith('\n') && Top.Tag == "pre") lines = lines[1..];
            if (lines.Length > 0) Append(lines, Top.Look);
            return;
        }
        // spaces collapse, also over the borders of elements: one belongs to the text it was first seen in
        var sb = new StringBuilder(text.Length);
        var last = Here.Open is { Runs: [.., var run] } ? run.Picture is not null ? 'x' : run.Text[^1] : ' ';
        foreach (var c in text)
        {
            var ch = c is '\t' or '\r' or '\n' or '\f' ? ' ' : c;
            if (ch == ' ' && last is (' ' or '\n')) continue;
            sb.Append(ch);
            last = ch;
        }
        if (sb.Length > 0) Append(sb.ToString(), Top.Look);
    }

    private void Append(string text, ClipLook look)
    {
        if (Here.Table is not null) return;
        var p = Here.Open ??= NewParagraph();
        if (p.Runs is [.., { Picture: null } last] && last.Look == look) p.Runs[^1] = last with { Text = last.Text + text };
        else p.Runs.Add(new ClipRun(text, look));
    }

    private void Picture(Dictionary<string, string> a)
    {
        if (Here.Table is not null) return;
        var css = Css("img", a);
        string? width = css.GetValueOrDefault("width") ?? a.GetValueOrDefault("width"), height = css.GetValueOrDefault("height") ?? a.GetValueOrDefault("height");
        if (Load(a.GetValueOrDefault("src", "")) is not { } bytes)
        {
            // one pixel pictures count visitors, they are not content
            if (width is not ("0" or "1")) _missing++;
            return;
        }
        var p = Here.Open ??= NewParagraph();
        p.Runs.Add(new ClipRun("", Top.Look) { Picture = new ClipPicture(bytes, Side(width), Side(height), a.GetValueOrDefault("alt", "").Trim()) });

        static double? Side(string? v) => v is null || v.Contains('%') ? null : CssText.Length(v) is > 0 and var l ? l : null;
    }

    /// <summary>The picture behind an address, only when it is part of the clipboard.</summary>
    private static byte[]? Load(string src)
    {
        try
        {
            if (src.StartsWith("data:image/", StringComparison.OrdinalIgnoreCase) && src.IndexOf(',') is > 0 and var comma && src.AsSpan(0, comma).Contains("base64", StringComparison.OrdinalIgnoreCase))
                return Convert.FromBase64String(src.Contains('%') ? Uri.UnescapeDataString(src[(comma + 1)..]) : src[(comma + 1)..]);
            // Word writes the pictures it copies into a folder of its own under the user's temporary files
            if (!src.StartsWith("file:///", StringComparison.OrdinalIgnoreCase) || !Uri.TryCreate(src, UriKind.Absolute, out var u) || u.IsUnc) return null;
            string path = Path.GetFullPath(u.LocalPath), temp = Path.GetFullPath(Path.GetTempPath());
            return path.StartsWith(temp, StringComparison.OrdinalIgnoreCase) && path.Contains("msohtmlclip", StringComparison.OrdinalIgnoreCase) && File.Exists(path) ? File.ReadAllBytes(path) : null;
        }
        catch (Exception ex) when (ex is FormatException or IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException)
        {
            return null;
        }
    }

    // ───────────── paragraphs ─────────────

    private ClipParagraph NewParagraph()
    {
        var f = Top;
        var p = new ClipParagraph { Heading = f.Heading, IsLight = f.IsLight, Quote = f.Quote, Align = f.Align };
        Frame? own = null, item = null, list = null;
        for (var i = _open.Count - 1; i > Math.Max(0, Here.Depth); i--)
        {
            if (_open[i].Block) own ??= _open[i];
            if (_open[i].Tag == "li") item ??= _open[i];
            if (_open[i].Tag is not ("ul" or "ol")) continue;
            list = _open[i];
            break;
        }
        if (item is not null)
        {
            p.Level = Math.Min(8, item.Level);
            p.ListId = item.ListId;
            if (_itemStarted != _item)
            {
                _itemStarted = _item;
                p.List = item.List;
                p.NumberFormat = item.NumberFormat;
                p.Start = list?.Start ?? 1;
            }
            else p.Left = 36 * (p.Level + 1); // a further paragraph of the item stands under its text
        }
        var size = f.Look.Size ?? 12;
        if (own?.Css is not { Count: > 0 } css) return p;
        if (item is null)
        {
            p.Left = Indent("margin-left");
            p.Right = Indent("margin-right");
            p.First = Indent("text-indent");
        }
        if (own.Tag is not ("div" or "body"))
        {
            p.Before = Space("margin-top");
            p.After = Space("margin-bottom");
            if (css.GetValueOrDefault("line-height") is { } lh)
                p.Line = double.TryParse(lh, NumberStyles.Float, CultureInfo.InvariantCulture, out var times) && times is >= 0.5 and <= 5 ? times : lh.EndsWith('%') && CssText.Length(lh, 1) is >= 0.5 and <= 5 and var part ? part : null;
        }
        if (own.Tag != "body") p.Shading = CssText.Color(css.GetValueOrDefault("background-color"));
        if (css.GetValueOrDefault("page-break-before") == "always" || css.GetValueOrDefault("break-before") == "page") p.PageBreakBefore = true;
        if (css.TryGetValue("mso-list", out var ml)) WordList(p, ml);
        return p;

        double? Indent(string name) => CssText.Length(css.GetValueOrDefault(name), size) is { } x && Math.Abs(x) is > 0.1 and < 600 ? x : null;

        double? Space(string name) => CssText.Length(css.GetValueOrDefault(name), size) is >= 0 and < 400 and var x ? x : null;
    }

    /// <summary>"l0 level2 lfo1": the list, its level, and which use of the list it is.</summary>
    private void WordList(ClipParagraph p, string value)
    {
        int level = 1, use = 0;
        foreach (var w in value.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (w.StartsWith("level", StringComparison.Ordinal)) _ = int.TryParse(w.AsSpan(5), out level);
            else if (w.StartsWith("lfo", StringComparison.Ordinal)) _ = int.TryParse(w.AsSpan(3), out use);
        }
        if (use == 0) return;
        p.ListId = WordLists + use;
        p.Level = Math.Clamp(level - 1, 0, 8);
        p.List = ClipList.Bullet;
        p.Left = p.First = null;
        ApplyMarker(p);
    }

    private const int WordLists = 100000;

    private void EndMarker()
    {
        // the marker comes before the text, so the paragraph may not exist yet
        if (!_active) _marker.Clear();
        else if (Here.Open is { ListId: > WordLists } p) ApplyMarker(p);
        else Here.Open ??= NewParagraph();
    }

    private void ApplyMarker(ClipParagraph p)
    {
        var m = _marker.ToString().Trim(' ', '\u00A0', '\t', '\r', '\n');
        _marker.Clear();
        if (m.Length == 0) return;
        var core = m.TrimEnd('.', ')', ' ').TrimStart('(');
        if (core.Contains('.')) core = core[(core.LastIndexOf('.') + 1)..];
        if (core.Length == 0 || !char.IsAsciiLetterOrDigit(core[0]) || m == "o")
        {
            p.List = ClipList.Bullet;
            p.NumberFormat = m[0] switch { 'o' => "circle", '§' => "square", _ => "disc" };
            return;
        }
        p.List = ClipList.Number;
        var upper = char.IsAsciiLetterUpper(core[0]);
        p.NumberFormat = char.IsAsciiDigit(core[0]) ? "decimal"
            : core.ToLowerInvariant() is "i" or "ii" or "iii" or "iv" or "v" or "vi" or "vii" or "viii" or "ix" or "x" ? upper ? "upperRoman" : "lowerRoman" : upper ? "upperLetter" : "lowerLetter";
        if (int.TryParse(core, out var n)) p.Start = n;
    }

    /// <summary>A block begins or ends: what follows is a new paragraph.</summary>
    private void CloseParagraph()
    {
        if (Here.Open is not { } p) return;
        Here.Open = null;
        // spaces at the end, and the break some sources put behind the last word
        while (p.Runs is [.., { Picture: null } last])
        {
            var t = last.Text.TrimEnd(' ');
            if (t.EndsWith('\n')) t = t[..^1];
            if (t.Length == last.Text.Length) break;
            p.Runs.RemoveAt(p.Runs.Count - 1);
            if (t.Length == 0) continue;
            p.Runs.Add(last with { Text = t });
            break;
        }
        // "&nbsp;" alone stands for an empty line
        if (p.Runs is [{ Picture: null, Text: "\u00A0" }]) p.Runs.Clear();
        Here.Blocks.Add(p);
    }

    // ───────────── tables ─────────────

    private void StartTable(Dictionary<string, string> a, Dictionary<string, string> css)
    {
        // a table directly inside a table belongs to no cell: it goes where the outer one goes
        _places.Add(new Place(Here.Blocks) { Table = new ClipTable { Borders = a.TryGetValue("border", out var b) && b != "0" || HasLine(css) }, Depth = _open.Count });
    }

    private static bool HasLine(Dictionary<string, string> css) => css.Any(static c => c.Key.StartsWith("border", StringComparison.Ordinal)
        && (c.Value.Contains("solid", StringComparison.Ordinal) || c.Value.Contains("double", StringComparison.Ordinal) || c.Value.Contains("dotted", StringComparison.Ordinal) || c.Value.Contains("dashed", StringComparison.Ordinal)));

    private void Column(Dictionary<string, string> a)
    {
        if (Here.Table is not { } t || !_active) return;
        var w = CssText.Length(Css("col", a).GetValueOrDefault("width") ?? a.GetValueOrDefault("width")) ?? 0;
        var n = int.TryParse(a.GetValueOrDefault("span"), out var s) ? Math.Clamp(s, 1, 200) : 1;
        for (var i = 0; i < n && t.Widths.Count < 200; i++) t.Widths.Add(w);
    }

    private void StartCell(string tag, Dictionary<string, string> a, Dictionary<string, string> css)
    {
        if (Here.Table is not { } t)
        {
            // a cell without its table (a fragment cut out of one): plain blocks
            _places.Add(new Place(Here.Blocks) { Depth = -1 });
            return;
        }
        var row = Here.Row ??= new ClipRow();
        var width = css.GetValueOrDefault("width") ?? a.GetValueOrDefault("width");
        var cell = new ClipCell
        {
            Span = int.TryParse(a.GetValueOrDefault("colspan"), out var cs) ? Math.Clamp(cs, 1, 200) : 1, Rows = int.TryParse(a.GetValueOrDefault("rowspan"), out var rs) ? Math.Clamp(rs, 1, 5000) : 1,
            Width = width?.Contains('%') == true ? 0 : CssText.Length(width) ?? 0, Fill = CssText.Color(css.GetValueOrDefault("background-color") ?? a.GetValueOrDefault("bgcolor")),
            VAlign = (css.GetValueOrDefault("vertical-align") ?? a.GetValueOrDefault("valign")) switch { "middle" => ClipVAlign.Center, "bottom" => ClipVAlign.Bottom, _ => null },
        };
        if (HasLine(css)) t.Borders = true;
        if (_active)
        {
            if (row.Cells.Count == 0)
            {
                t.Rows.Add(row);
                if (tag == "th" && t.Rows.Count == 1) row.Header = true;
            }
            row.Cells.Add(cell);
        }
        _places.Add(new Place(cell.Blocks) { Depth = -1 });
    }

    private void LeavePlace()
    {
        CloseParagraph();
        var t = Here.Table;
        _places.RemoveAt(_places.Count - 1);
        if (t is null || t.Rows.Count == 0) return;
        Merge(t);
        Here.Blocks.Add(t);
    }

    /// <summary>Puts a continuing cell under every cell that spans rows, as Word wants it.</summary>
    internal static void Merge(ClipTable t)
    {
        // column → how many further rows the cell above it covers
        var down = new Dictionary<int, (int Left, ClipCell Cell)>();
        foreach (var row in t.Rows)
        {
            var cells = new List<ClipCell>();
            var next = new Dictionary<int, (int, ClipCell)>();
            var column = 0;
            foreach (var c in row.Cells)
            {
                Continue();
                cells.Add(c);
                if (c.Rows > 1) next[column] = (c.Rows - 1, c);
                column += c.Span;
            }
            Continue();
            // a merged cell further right, behind cells the row does not have
            while (down.Count > 0 && down.Keys.Max() >= column)
            {
                var at = down.Keys.Where(k => k >= column).Min();
                if (at > column) cells.Add(new ClipCell { Span = at - column });
                column = at;
                Continue();
            }
            row.Cells.Clear();
            row.Cells.AddRange(cells);
            down = next;

            void Continue()
            {
                while (down.Remove(column, out var d))
                {
                    cells.Add(new ClipCell { Span = d.Cell.Span, Merged = true, Fill = d.Cell.Fill, Width = d.Cell.Width });
                    if (d.Left > 1) next[column] = (d.Left - 1, d.Cell);
                    column += d.Cell.Span;
                }
            }
        }
    }
}
