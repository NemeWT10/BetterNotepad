using System.Globalization;
using System.IO.Compression;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Legacy.Word;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Rtf;
using BetterNotepad.Office.Xml;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>What stands in front of the text — styles, lists, authors, settings — and the sections it is divided into.</summary>
internal sealed partial class RtfWriter
{
    private string Run()
    {
        // the text comes first: it says which fonts, colors and authors there are
        WriteBody();
        var body = _sb;
        _sb = new StringBuilder();
        Styles();
        Lists();
        var front = _sb;
        _sb = new StringBuilder("{\\rtf1\\ansi\\ansicpg1252\\uc1\\deff0");
        if (Language(_doc.Styles.DefaultRun.Lang) is > 0 and var language) W("deflang", language);
        _sb.Append(_text.Tables()).Append(front);
        if (_authors.Count > 0)
        {
            _sb.Append("{\\*\\revtbl{Unknown;}");
            foreach (var name in _authors.OrderBy(static a => a.Value).Select(static a => a.Key))
            {
                _sb.Append('{');
                RtfText.Append(_sb, name.Replace(";", ",", StringComparison.Ordinal));
                _sb.Append(";}");
            }
            _sb.Append("}\r\n");
        }
        _sb.Append("{\\*\\generator BetterNotepad;}");
        Info();
        Settings();
        Theme();
        _sb.Append("\r\n").Append(body);
        Left();
        return _sb.Append('}').ToString();
    }

    /// <summary>What the document has and RTF, or this writer, has no place for.</summary>
    private void Left()
    {
        var parts = _package.PartNames.ToList();
        bool Any(string text) => parts.Exists(p => p.Contains(text, StringComparison.OrdinalIgnoreCase));
        if (Any("vbaProject")) Lose(LossKind.Macros);
        if (Any("word/activeX/")) Lose(LossKind.FormControls);
        if (Any("_xmlsignatures/")) Lose(LossKind.Signatures);
        if (parts.Exists(static p => p.EndsWith(".odttf", StringComparison.OrdinalIgnoreCase))) Lose(LossKind.Fonts);
        if (_doc.Settings.Protection is not null) Lose(LossKind.Protection);
        if (_package.PartByKind(_doc.Part, "settings") is { } settings && _package.ReadXml(settings)?.Child("w:mailMerge") is not null) Lose(LossKind.MailMerge);
        if (parts.Exists(p => p.StartsWith("customXml/item", StringComparison.OrdinalIgnoreCase) && !p.Contains("Props", StringComparison.OrdinalIgnoreCase) && _package.SizeOf(p) < 1 << 20 && _package.ReadText(p).Contains("officeDocument/2006/bibliography", StringComparison.Ordinal)
                               && _package.ReadText(p).Contains(":Source>", StringComparison.Ordinal))) Lose(LossKind.Bibliography);
        if (_package.PartByKind("", "custom-properties") is { } custom && _package.ReadXml(custom) is { Children.Count: > 0 }) Lose(LossKind.CustomProperties);
    }

    // ───────────── sections ─────────────

    private void WriteBody()
    {
        var flow = Open(_doc.Part, RtfStoryKind.Body);
        var body = XmlParser.Parse(flow.Source.Text).Child("w:body");
        var section = new List<XElem>();
        XElem? last = null;
        foreach (var b in body is null ? [] : Blocks(body))
        {
            if (b.Name == "w:sectPr")
            {
                last = b;
                continue;
            }
            section.Add(b);
            if (b.Name != "w:p" || b.Child("w:pPr")?.Child("w:sectPr") is not { } own) continue;
            Section(flow, own);
            Text(flow, section, "\\sect");
            section.Clear();
        }
        if (last is not null) Section(flow, last);
        else W("sectd ");
        Text(flow, section, "\\par");
        while (flow.Fields.Count > 0) EndField(flow, _doc.Styles.Resolve(ParaProps.Empty), _doc.Styles.Resolve(RunProps.Empty, null));
    }

    private void Section(Flow f, XElem e)
    {
        var s = f.Props.Section(e);
        W("sectd");
        W(s.Start switch { SectionStart.Continuous => "sbknone", SectionStart.NextColumn => "sbkcol", SectionStart.EvenPage => "sbkeven", SectionStart.OddPage => "sbkodd", _ => "sbkpage" });
        W("pgwsxn", s.PageWidth).Append("\\pghsxn").Append(s.PageHeight);
        if (s.Landscape) W("lndscpsxn");
        W("marglsxn", s.MarginLeft);
        W("margrsxn", s.MarginRight);
        W("margtsxn", s.MarginTop);
        W("margbsxn", s.MarginBottom);
        W("guttersxn", s.Gutter);
        W("headery", s.HeaderDistance);
        W("footery", s.FooterDistance);
        if (s.TitlePage) W("titlepg");
        W("cols", s.Columns).Append("\\colsx").Append(s.ColumnSpace);
        if (s.ColumnLine) W("linebetcol");
        if (s.ColumnSizes is { } sizes)
            for (var i = 0; i < sizes.Count; i++)
            {
                W("colno", i + 1).Append("\\colw").Append(sizes[i].Width);
                if (i < sizes.Count - 1) W("colsr", sizes[i].SpaceAfter);
            }
        if (s.PageNumberStart is { } start) W("pgnstarts", start).Append("\\pgnrestart");
        W(s.PageNumberFormat switch { "upperRoman" => "pgnucrm", "lowerRoman" => "pgnlcrm", "upperLetter" => "pgnucltr", "lowerLetter" => "pgnlcltr", "numberInDash" => "pgnid", _ => "pgndec" });
        if (s.LineNumberEvery is > 0)
        {
            W("linemod", s.LineNumberEvery.Value).Append("\\linex").Append(s.LineNumberDistance);
            W("linestarts", s.LineNumberStart);
            W(s.LineNumberRestart switch { "continuous" => "linecont", "newSection" => "linerestart", _ => "lineppage" });
        }
        if (s.VJustify) W("vertalj");
        else if (s.VAlign is CellAlign.Center or CellAlign.Bottom) W(s.VAlign == CellAlign.Center ? "vertalc" : "vertalb");
        if (s.RightToLeft) W("rtlsect");
        if (s.TextDirection is { } direction) W("stextflow", direction switch { "tbRl" => 1, "btLr" => 3, "lrTbV" => 4, "tbRlV" => 5, _ => 0 });
        if (s.GridLinePitch > 0) W("sectlinegrid", s.GridLinePitch).Append(s.GridType switch { "linesAndChars" => "\\sectspecifycl", "lines" => "\\sectspecifyl", "snapToChars" => "\\sectspecifygen", _ => "\\sectdefaultcl" });
        if (s.GridCharSpace != 0) W("sectexpand", s.GridCharSpace);
        if (s.PageBorders is { } b)
        {
            Border("pgbrdrt", b.Top);
            Border("pgbrdrl", b.Left);
            Border("pgbrdrb", b.Bottom);
            Border("pgbrdrr", b.Right);
            W("pgbrdropt", (s.PageBordersFrom == "page" ? 1 << 5 : 0) | s.PageBordersOn switch { "firstPage" => 1, "notFirstPage" => 2, _ => 0 });
        }
        Notes(e.Child("w:footnotePr"), "sftn", "sftnbj", end: false);
        Notes(e.Child("w:endnotePr"), "saftn", "", end: true);
        _sb.Append("\r\n");
        foreach (var h in s.Headers)
        {
            if (_package.RelById(f.Part, h.RelId) is not { External: false } rel || !_package.Exists(rel.Target)) continue;
            var flow = Open(rel.Target, RtfStoryKind.Head);
            // "right" pages are the odd ones, where the document tells them apart
            _sb.Append("{\\").Append(h.Footer ? "footer" : "header").Append(h.Type switch { "first" => "f", "even" => "l", _ => _doc.Settings.EvenAndOddHeaders ? "r" : "" }).Append(' ');
            Text(flow, [.. Blocks(XmlParser.Parse(flow.Source.Text))], "\\par");
            _sb.Append("}\r\n");
        }
    }

    private void Notes(XElem? pr, string prefix, string bottom, bool end)
    {
        if (!end) W(pr?.Val("w:pos") == "beneathText" ? prefix[..^3] + "ftntj" : bottom);
        if (pr is null) return;
        if (pr.IntVal("w:numStart") is > 1 and var start) W(prefix + "start", start);
        W(prefix + (pr.Val("w:numRestart") switch { "eachSect" => "restart", "eachPage" => "rstpg", _ => "rstcont" }));
        W(prefix + ((pr.Val("w:numFmt") ?? (end ? "lowerRoman" : "decimal")) switch { "lowerLetter" => "nalc", "upperLetter" => "nauc", "lowerRoman" => "nrlc", "upperRoman" => "nruc", "chicago" => "nchi", _ => "nar" }));
    }

    // ───────────── styles ─────────────

    private void CountStyles()
    {
        if (_doc.Styles.DefaultParagraphStyle is { } standard) _styleNumbers[standard] = 0;
        // 222 means "based on nothing"
        foreach (var s in _doc.Styles.All.Where(static s => s.Kind != StyleKind.Numbering))
            if (!_styleNumbers.ContainsKey(s.Id)) _styleNumbers[s.Id] = _styleNumbers.Count + 1 is var n && n >= 222 ? n + 1 : n;
    }

    private void Styles()
    {
        _sb.Append("{\\stylesheet");
        foreach (var s in _doc.Styles.All.Where(s => _styleNumbers.ContainsKey(s.Id)).OrderBy(s => _styleNumbers[s.Id]))
        {
            var number = _styleNumbers[s.Id];
            switch (s.Kind)
            {
                case StyleKind.Paragraph:
                    var format = _doc.Styles.Resolve(new ParaProps { Style = s.Id });
                    _sb.Append("{\\s").Append(number);
                    Look(format, 0);
                    Look(_doc.Styles.Resolve(RunProps.Empty, s.Id));
                    break;
                case StyleKind.Character:
                    _sb.Append("{\\*\\cs").Append(number).Append("\\additive");
                    foreach (var c in _doc.Styles.Chain(s.Id)) Own(c.Run);
                    break;
                default:
                    _sb.Append("{\\*\\ts").Append(number).Append("\\tsrowd");
                    break;
            }
            W("sbasedon", s.BasedOn is { } under && _styleNumbers.TryGetValue(under, out var b) ? b : 222);
            if (s.Kind == StyleKind.Paragraph) W("snext", s.Next is { } next && _styleNumbers.TryGetValue(next, out var x) ? x : number);
            if (s.Link is { } link && _styleNumbers.TryGetValue(link, out var l)) W("slink", l);
            if (s.SemiHidden) W("ssemihidden");
            if (s.Quick) W("sqformat");
            if (s.Priority != 99) W("spriority", s.Priority);
            _sb.Append(' ');
            RtfText.Append(_sb, s.Name.Replace(";", ",", StringComparison.Ordinal));
            _sb.Append(";}\r\n");
        }
        _sb.Append("}\r\n");
    }

    /// <summary>Only what is said here, for styles of characters and numbers of lists: the rest comes from the text around.</summary>
    private void Own(RunProps p)
    {
        if (p.Fonts is not null)
        {
            var fonts = new RunFormat(p, _doc.Theme);
            W("f", _text.Font(fonts.Ascii));
        }
        if (p.Size is { } size) W("fs", size);
        void Flag(bool? on, string word)
        {
            if (on is { } v) W(v ? word : word + "0");
        }
        Flag(p.Bold, "b");
        Flag(p.Italic, "i");
        Flag(p.Caps, "caps");
        Flag(p.SmallCaps, "scaps");
        Flag(p.Strike, "strike");
        Flag(p.Hidden, "v");
        Flag(p.NoProof, "noproof");
        if (Color(p.Color) is > 0 and var color) W("cf", color);
        if (p.Spacing is not null and not 0) W("expndtw", p.Spacing.Value);
        if (p.Position is not null and not 0) W(p.Position > 0 ? "up" : "dn", Math.Abs(p.Position.Value));
        if (p.VertAlign is "superscript" or "subscript") W(p.VertAlign == "superscript" ? "super" : "sub");
        if (p.Underline is { } line) W(UnderlineWords[Math.Max(0, Array.IndexOf(RtfChars.Underlines, line))]);
        if (p.Shading is { } s) Shading(s, "chcbpat", "chcfpat", "chshdng", "chbg");
    }

    // ───────────── lists ─────────────

    private static readonly Dictionary<string, int> NumberFormats = Enumerable.Range(0, 60).Append(255).Select(static n => (Name: DocLook.NumberFormat(n), n)).GroupBy(static x => x.Name).ToDictionary(static g => g.Key, static g => g.First().n);

    private void Lists()
    {
        if (_listNumbers.Count == 0) return;
        _sb.Append("{\\*\\listtable");
        var bullets = Bullets();
        // one for each definition that is used
        var definitions = new Dictionary<int, int>();
        foreach (var use in _listNumbers.Keys)
        {
            var d = _doc.Numbering.DefinitionOf(use)!;
            if (!definitions.TryAdd(d.Id, 1000 + d.Id)) continue;
            _sb.Append("{\\list\\listtemplateid").Append(1000 + d.Id).Append(d.MultiLevel switch { "singleLevel" => "\\listsimple", "hybridMultilevel" => "\\listhybrid", _ => "" });
            var levels = d.MultiLevel == "singleLevel" ? 1 : 9;
            for (var i = 0; i < levels; i++) Level(d.Levels.FirstOrDefault(l => l.Index == i) ?? new NumberLevel { Index = i }, bullets);
            _sb.Append("{\\listname ;}\\listid").Append(1000 + d.Id).Append("}\r\n");
        }
        _sb.Append("}\r\n{\\*\\listoverridetable");
        foreach (var (use, number) in _listNumbers)
        {
            var list = _doc.Numbering.Lists[use];
            var changed = list.StartOverrides.Keys.Concat(list.LevelOverrides.Keys).Where(static i => i is >= 0 and < 9).DefaultIfEmpty(-1).Max() + 1;
            _sb.Append("{\\listoverride\\listid").Append(definitions[_doc.Numbering.DefinitionOf(use)!.Id]).Append("\\listoverridecount").Append(changed);
            for (var i = 0; i < changed; i++)
            {
                _sb.Append("{\\lfolevel");
                if (list.LevelOverrides.TryGetValue(i, out var level))
                {
                    _sb.Append("\\listoverrideformat");
                    Level(level, bullets);
                }
                else if (list.StartOverrides.TryGetValue(i, out var start)) _sb.Append("\\listoverridestartat\\levelstartat").Append(start);
                _sb.Append('}');
            }
            _sb.Append("\\ls").Append(number).Append("}\r\n");
        }
        _sb.Append("}\r\n");
    }

    /// <summary>Pictures used as bullets, and their numbers.</summary>
    private Dictionary<int, int> Bullets()
    {
        var numbers = new Dictionary<int, int>();
        var before = _sb;
        _sb = new StringBuilder();
        foreach (var (id, picture) in _doc.Numbering.Pictures.OrderBy(static p => p.Key))
        {
            var at = _sb.Length;
            VmlPicture(_doc.Numbering.Part, picture.Xml);
            if (_sb.Length > at) numbers[id] = numbers.Count;
        }
        if (numbers.Count > 0) before.Append("{\\*\\listpicture").Append(_sb).Append('}');
        _sb = before;
        return numbers;
    }

    private void Level(NumberLevel l, Dictionary<int, int> bullets)
    {
        var format = NumberFormats.GetValueOrDefault(l.Format, 0);
        var align = l.Align switch { ParaAlign.Center => 1, ParaAlign.Right => 2, _ => 0 };
        _sb.Append("{\\listlevel\\levelnfc").Append(format).Append("\\levelnfcn").Append(format).Append("\\leveljc").Append(align).Append("\\leveljcn").Append(align).Append("\\levelfollow").Append(l.Suffix switch { "space" => 1, "nothing" => 2, _ => 0 })
            .Append("\\levelstartat").Append(l.Start).Append("\\levelspace0\\levelindent0");
        if (l.Legal) W("levellegal1");
        if (l.Restart == 0) W("levelnorestart1");
        if (l.PictureBullet is { } picture && bullets.TryGetValue(picture, out var bullet)) W("levelpicture", bullet);
        // the length, the letters, and the numbers of levels as characters from 0 to 8; then where those stand
        var text = new List<int>();
        var places = new List<int>();
        for (var i = 0; i < l.Text.Length && text.Count < 250; i++)
        {
            if (l.Text[i] == '%' && i + 1 < l.Text.Length && l.Text[i + 1] is >= '1' and <= '9')
            {
                text.Add(-1 - (l.Text[++i] - '1'));
                places.Add(text.Count);
            }
            else text.Add(l.Text[i]);
        }
        static string Byte(int b) => "\\'" + b.ToString("x2", CultureInfo.InvariantCulture);
        // (no replacements for letters here: Word would count them)
        _sb.Append("{\\leveltext\\uc0 ").Append(Byte(text.Count));
        foreach (var c in text)
        {
            if (c < 0) _sb.Append(Byte(-1 - c));
            else if (c >= 0x7F) _sb.Append("\\u").Append((short)c).Append(' ');
            else RtfText.Append(_sb, [(char)c]);
        }
        _sb.Append(";}{\\levelnumbers").Append(string.Concat(places.Select(Byte))).Append(";}");
        Own(l.Run);
        if (l.Para.IndentFirst is { } first) W("fi", first);
        if (l.Para.IndentStart is { } start) W("li", start).Append("\\lin").Append(start);
        if (l.Para.Tabs is { } tabs)
            foreach (var t in tabs.Items.Where(static t => t.Kind is "num" or "left")) W("jclisttab\\tx", t.Position);
        if (l.ParagraphStyle is { } style && _styleNumbers.TryGetValue(style, out var n)) W("s", n);
        _sb.Append(" }");
    }

    // ───────────── the document ─────────────

    private void Info()
    {
        if (_package.PartByKind("", "core-properties") is not { } part || _package.ReadXml(part) is not { } core) return;
        _sb.Append("{\\info");
        foreach (var (name, word) in new[] { ("title", "title"), ("subject", "subject"), ("creator", "author"), ("lastModifiedBy", "operator"), ("keywords", "keywords"), ("description", "doccomm"), ("category", "category") })
        {
            if (core.Children.FirstOrDefault(c => c.Local == name)?.Text is not { Length: > 0 } value) continue;
            _sb.Append("{\\").Append(word).Append(' ');
            RtfText.Append(_sb, value);
            _sb.Append('}');
        }
        foreach (var (name, word) in new[] { ("created", "creatim"), ("modified", "revtim") })
            if (DateTime.TryParse(core.Children.FirstOrDefault(c => c.Local == name)?.Text, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var d))
                _sb.Append(CultureInfo.InvariantCulture, $"{{\\{word}\\yr{d.Year}\\mo{d.Month}\\dy{d.Day}\\hr{d.Hour}\\min{d.Minute}}}");
        _sb.Append("}\r\n");
    }

    private void Settings()
    {
        var s = _doc.Settings;
        var pages = _doc.LastSection;
        W("paperw", pages.PageWidth).Append("\\paperh").Append(pages.PageHeight);
        W("margl", pages.MarginLeft).Append("\\margr").Append(pages.MarginRight).Append("\\margt").Append(pages.MarginTop).Append("\\margb").Append(pages.MarginBottom).Append("\\gutter").Append(pages.Gutter);
        if (pages.Landscape) W("landscape");
        W("deftab", s.DefaultTab);
        if (_doc.Styles.DefaultPara.WidowControl != false) W("widowctrl");
        if (s.EvenAndOddHeaders) W("facingp");
        if (s.MirrorMargins) W("margmirror");
        if (s.GutterAtTop) W("gutterprl");
        W("ftnbj\\aenddoc");
        W("hyphhotz", s.HyphenationZone);
        if (s.AutoHyphenation) W("hyphauto1");
        if (s.ConsecutiveHyphenLimit > 0) W("hyphconsec", s.ConsecutiveHyphenLimit);
        W(s.DoNotHyphenateCaps ? "hyphcaps0" : "hyphcaps1");
        // the ways of old versions, each switched off that this document does not ask for
        foreach (var (word, setting) in RtfReader.Compatibility)
            if (!s.CompatFlags.Contains(setting)) W(word);
        if (s.Compatibility >= 12) W("nouicompat");
        // without these Word turns on a layout for East Asian text, which breaks and stretches lines in another way
        W("fet0\\formshade\\horzdoc\\dgmargin\\dghspace180\\dgvspace180\\dghorigin", pages.MarginLeft).Append("\\dgvorigin").Append(pages.MarginTop).Append("\\dghshow1\\dgvshow1\\jexpand");
        W("viewkind1");
        _sb.Append("\r\n");
        if (_doc.Background?.Resolve(_doc.Theme) is { } paper)
            _sb.Append("{\\*\\background{\\shp{\\*\\shpinst\\shpleft0\\shptop0\\shpright0\\shpbottom0\\shpfhdr0\\shpbxmargin\\shpbxignore\\shpbymargin\\shpbyignore\\shpwr0\\shpwrk0\\shpfblwtxt1\\shpz0\\shplid1024")
                .Append("{\\sp{\\sn shapeType}{\\sv 1}}{\\sp{\\sn fillColor}{\\sv ").Append(Bgr(paper)).Append("}}{\\sp{\\sn fFilled}{\\sv 1}}{\\sp{\\sn fLine}{\\sv 0}}{\\sp{\\sn fBackground}{\\sv 1}}}}}\\viewbksp1\r\n");
    }

    /// <summary>The theme as the small package Word puts it in: colors of the table above refer to it.</summary>
    private void Theme()
    {
        if (_package.PartByKind(_doc.Part, "theme") is not { } part || _package.RelsOf(part).Count > 0) return;
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Add(string name, ReadOnlySpan<byte> data)
            {
                using var to = zip.CreateEntry(name, CompressionLevel.Optimal).Open();
                to.Write(data);
            }
            const string types = "http://schemas.openxmlformats.org/package/2006/content-types", rels = "http://schemas.openxmlformats.org/package/2006/relationships", office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/",
                drawing = "http://schemas.openxmlformats.org/drawingml/2006/main", head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
            Add("[Content_Types].xml", Encoding.UTF8.GetBytes(head + $"<Types xmlns=\"{types}\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + "<Override PartName=\"/theme/theme/themeManager.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.themeManager+xml\"/><Override PartName=\"/theme/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/></Types>"));
            Add("_rels/.rels", Encoding.UTF8.GetBytes(head + $"<Relationships xmlns=\"{rels}\"><Relationship Id=\"rId1\" Type=\"{office}officeDocument\" Target=\"theme/theme/themeManager.xml\"/></Relationships>"));
            Add("theme/theme/themeManager.xml", Encoding.UTF8.GetBytes(head + $"<a:themeManager xmlns:a=\"{drawing}\"/>"));
            Add("theme/theme/theme1.xml", _package.ReadBytes(part));
            Add("theme/theme/_rels/themeManager.xml.rels", Encoding.UTF8.GetBytes(head + $"<Relationships xmlns=\"{rels}\"><Relationship Id=\"rId1\" Type=\"{office}theme\" Target=\"theme1.xml\"/></Relationships>"));
        }
        _sb.Append("{\\*\\themedata ");
        RtfText.Hex(_sb, ms.GetBuffer().AsSpan(0, (int)ms.Length));
        _sb.Append('}');
    }
}
