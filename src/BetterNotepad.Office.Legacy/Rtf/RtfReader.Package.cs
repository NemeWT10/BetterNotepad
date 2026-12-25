using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Legacy.Word;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Rtf;

namespace BetterNotepad.Office.Legacy.Rtf;

/// <summary>The docx: its parts, settings, pictures and shapes; what the file says about the document as a whole.</summary>
internal sealed partial class RtfReader
{
    private const string Type = "application/vnd.openxmlformats-officedocument.wordprocessingml.", Main = "word/document.xml", Head_ = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

    private readonly OfficePackage _package = OfficePackage.CreateEmpty();
    private readonly RtfStory _body;
    private readonly RtfSection _pages = new();
    private readonly DocIds _ids = new();
    private readonly Dictionary<string, string> _media = new(StringComparer.Ordinal);
    private readonly List<(string Name, string Value)> _properties = [];
    private RtfSection _section;
    private RtfShape? _background;
    private bool _started, _firstSection = true, _facing, _mirror, _gutterTop, _hyphenate, _noCaps, _widows, _modern;
    private int _tab = 720, _zone, _limit, _language, _languageAsia;

    // ───────────── the document ─────────────

    private void DocumentWord(RtfScanner t)
    {
        if (_pages.DocumentWord(t))
        {
            // words about all pages come before the first section, whose own words count more
            if (!_started && _firstSection) _section = _pages.New();
            return;
        }
        var n = t.Number;
        switch (t.Word)
        {
            case "ansi": Tables.DefaultPage = 1252; break;
            case "mac": Tables.DefaultPage = 10000; break;
            case "pc": Tables.DefaultPage = 437; break;
            case "pca": Tables.DefaultPage = 850; break;
            case "ansicpg":
                if (n > 0) Tables.DefaultPage = n;
                break;
            case "deff": Tables.DefaultFont = n; break;
            case "deflang":
                _language = n;
                foreach (var (state, _) in _stack) state.PlainLanguage = n;
                _s.PlainLanguage = n;
                break;
            case "deflangfe":
                _languageAsia = n;
                foreach (var (state, _) in _stack) state.PlainLanguageAsia = n;
                _s.PlainLanguageAsia = n;
                break;
            case "deftab": _tab = n is > 0 and < 31680 ? n : 720; break;
            case "facingp": _facing = t.On; break;
            case "margmirror": _mirror = t.On; break;
            case "gutterprl": _gutterTop = true; break;
            case "hyphauto": _hyphenate = t.On; break;
            case "hyphcaps": _noCaps = !t.On; break;
            case "hyphhotz": _zone = n; break;
            case "hyphconsec": _limit = n; break;
            case "widowctrl": _widows = t.On; break;
            case "nouicompat": _modern = true; break;
            default: _seen.Add(t.Word); break;
        }
    }

    private readonly HashSet<string> _seen = new(StringComparer.Ordinal);

    /// <summary>Ways of older versions that Word goes back to for a file that does not switch them off, with the words that do.</summary>
    public static readonly (string Word, string Setting)[] Compatibility =
    [
        ("nospaceforul", "spaceForUL"), ("dntblnsbdb", "balanceSingleByteDoubleByteWidth"), ("noxlattoyen", "doNotLeaveBackslashAlone"), ("noultrlspc", "ulTrailSpace"), ("expshrtn", "doNotExpandShiftReturn"),
        ("nolnhtadjtbl", "adjustLineHeightInTable"), ("ftnlytwnine", "footnoteLayoutLikeWW8"), ("splytwnine", "shapeLayoutLikeWW8"), ("alntblind", "alignTablesRowByRow"), ("useltbaln", "forgetLastTabAlignment"),
        ("htmautsp", "doNotUseHTMLParagraphAutoSpacing"), ("lytcalctblwd", "layoutRawTableWidth"), ("lyttblrtgr", "layoutTableRowsApart"), ("lnbrkrule", "useWord97LineBreakRules"), ("nobrkwrptbl", "doNotBreakWrappedTables"),
        ("snaptogridincell", "doNotSnapToGridInCell"), ("allowfieldendsel", "selectFldWithFirstOrLastChar"), ("wrppunct", "doNotWrapTextWithPunct"), ("asianbrkrule", "doNotUseEastAsianBreakRules"),
        ("newtblstyruls", "useWord2002TableStyleRules"), ("nogrowautofit", "growAutofit"), ("usenormstyforlist", "useNormalStyleForList"), ("noindnmbrts", "doNotUseIndentAsNumberingTabStop"),
        ("felnbrelev", "useAltKinsokuLineBreakRules"), ("nocxsptable", "allowSpaceOfSameStyleInTable"), ("indrlsweleven", "doNotSuppressIndentation"), ("noafcnsttbl", "doNotAutofitConstrainedTables"),
        ("afelev", "autofitToFirstFixedWidthCell"), ("utinl", "underlineTabInNumList"), ("hwelev", "displayHangulFixedWidth"), ("spltpgpar", "splitPgBreakAndParaMark"), ("notcvasp", "doNotVertAlignCellWithSp"),
        ("notbrkcnstfrctbl", "doNotBreakConstrainedForcedTable"), ("notvatxbx", "doNotVertAlignInTxbx"), ("krnprsnet", "useAnsiKerningPairs"), ("cachedcolbal", "cachedColBalance"),
    ];

    private string SettingsXml()
    {
        var sb = new StringBuilder($"<w:settings {DocConverter.Names}>");
        if (_mirror) sb.Append("<w:mirrorMargins/>");
        if (_gutterTop) sb.Append("<w:gutterAtTop/>");
        sb.Append($"<w:defaultTabStop w:val=\"{_tab}\"/>");
        if (_hyphenate) sb.Append("<w:autoHyphenation/>");
        if (_limit is > 0 and < 100) sb.Append($"<w:consecutiveHyphenLimit w:val=\"{_limit}\"/>");
        if (_zone is > 0 and < 31680) sb.Append($"<w:hyphenationZone w:val=\"{_zone}\"/>");
        if (_hyphenate && _noCaps) sb.Append("<w:doNotHyphenateCaps/>");
        if (_facing) sb.Append("<w:evenAndOddHeaders/>");
        if (_footnotes.Length > 0) sb.Append("<w:footnotePr><w:footnote w:id=\"-1\"/><w:footnote w:id=\"0\"/></w:footnotePr>");
        if (_endnotes.Length > 0) sb.Append("<w:endnotePr><w:endnote w:id=\"-1\"/><w:endnote w:id=\"0\"/></w:endnotePr>");
        sb.Append("<w:compat>");
        foreach (var (word, setting) in Compatibility)
            if (!_seen.Contains(word)) sb.Append($"<w:{setting}/>");
        return sb.Append($"<w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"{(_modern ? 12 : 11)}\"/></w:compat></w:settings>").ToString();
    }

    // ───────────── sections ─────────────

    /// <summary>\sectd: page setup of this section starts over.</summary>
    public void NewSection()
    {
        _started = true;
        var heads = _section.Heads;
        _section = _pages.New();
        foreach (var (k, v) in heads) _section.Heads[k] = v;
    }

    /// <summary>The page setup of the section that ends here.</summary>
    public string EndSection()
    {
        var xml = _section.Xml(Tables, _firstSection);
        _firstSection = false;
        _section = _section.Next();
        return xml;
    }

    // ───────────── putting it together ─────────────

    private void Part(string name, string kind, string xml)
    {
        _package.SetText(name, Head_ + xml, Type + kind + "+xml");
        _package.AddRel(Main, kind, name);
    }

    private byte[] Finish()
    {
        _package.AddRel("", "officeDocument", Main);
        var body = _body.Finish(_s, out var section);
        var sb = new StringBuilder(body);
        // what was begun and never ended, and marks of comments that are not there
        foreach (var id in _bookmarks.Values.Where(static id => id > 0)) sb.Append($"<w:bookmarkEnd w:id=\"{id}\"/>");
        foreach (var id in Enumerable.Range(0, _commentIds).Where(id => !_commented.Contains(id))) sb.Replace($"<w:commentRangeStart w:id=\"{id}\"/>", "").Replace($"<w:commentRangeEnd w:id=\"{id}\"/>", "");
        var paper = _background?.Children.FirstOrDefault() is { } b && b.Number("fillType") == 0 && b.Props.ContainsKey("fillColor") && b.Number("fFilled", 1) != 0 ? $"<w:background w:color=\"{Rgb(b.Number("fillColor")):X6}\"/>" : "";
        _package.SetText(Main, Head_ + $"<w:document {DocConverter.Names}>{paper}<w:body>{sb}{section ?? _section.Xml(Tables, _firstSection)}</w:body></w:document>", Type + "document.main+xml");
        Part("word/styles.xml", "styles", Styles.ToXml(Chars, Paras, _widows, _language, _languageAsia));
        Part("word/fontTable.xml", "fontTable", Tables.FontsXml());
        if (Lists.Any) Part("word/numbering.xml", "numbering", Lists.ToXml(BulletsXml(), n => n < _bullets.Count && _bullets[n].ToPicture() is not null));
        Notes("footnote", _footnotes);
        Notes("endnote", _endnotes);
        if (_comments.Length > 0) Part("word/comments.xml", "comments", $"<w:comments {DocConverter.Names}>{_comments}</w:comments>");
        var settings = SettingsXml();
        if (paper.Length > 0) settings = settings.Replace($"<w:settings {DocConverter.Names}>", $"<w:settings {DocConverter.Names}><w:displayBackgroundShape/>", StringComparison.Ordinal);
        Part("word/settings.xml", "settings", settings);
        if (_properties.Count > 0) OldProperties.Write(_package, _properties);
        return _package.ToBytes();
    }

    private static uint Rgb(int v) => (uint)((v & 0xFF) << 16 | (v & 0xFF00) | (v >> 16 & 0xFF));

    private void Notes(string kind, StringBuilder notes)
    {
        if (notes.Length == 0) return;
        const string line = "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:r>";
        Part($"word/{kind}s.xml", kind + "s", $"<w:{kind}s {DocConverter.Names}><w:{kind} w:type=\"separator\" w:id=\"-1\">{line}<w:separator/></w:r></w:p></w:{kind}>"
            + $"<w:{kind} w:type=\"continuationSeparator\" w:id=\"0\">{line}<w:continuationSeparator/></w:r></w:p></w:{kind}>{notes}</w:{kind}s>");
    }

    // ───────────── pictures and shapes ─────────────

    private readonly List<RtfPicture> _bullets = [];

    /// <summary>Pictures used as bullets have to be written in the older drawing language.</summary>
    private string BulletsXml()
    {
        var sb = new StringBuilder();
        for (var i = 0; i < _bullets.Count; i++)
        {
            if (_bullets[i].ToPicture() is not { } picture) continue;
            var (width, height) = _bullets[i].Shown();
            sb.Append($"<w:numPicBullet w:numPicBulletId=\"{i}\">{DocDrawing.Bullet(i, width, height, Media("word/numbering.xml", picture))}</w:numPicBullet>");
        }
        return sb.ToString();
    }

    private string Media(string part, EscherPicture picture)
    {
        // the same picture is often there for every place it is used
        var key = System.Convert.ToHexString(SHA256.HashData(picture.Data));
        if (!_media.TryGetValue(key, out var name))
        {
            _media[key] = name = $"word/media/image{_media.Count + 1}{picture.Extension}";
            _package.SetPart(name, picture.Data, picture.ContentType);
        }
        return _package.AddRel(part, "image", name);
    }

    private void ShowPicture(RtfStory story, RtfState around, RtfPicture picture)
    {
        if (picture.ToPicture() is not { } file) return;
        var (width, height) = picture.Shown();
        var boxes = new List<string>();
        var drawing = new DocDrawing(p => Media(story.Part, p), _ => null, _ids);
        story.Element(around, drawing.Inline(file, width, height, new EscherOptions(picture.Shape.Record(drawing, boxes)), ""));
    }

    private void ShowShape(RtfStory story, RtfState around, RtfShape shape)
    {
        if (shape.Props.Count == 0) return;
        // what stands in a header lies under the text of the page
        if (story.Kind == RtfStoryKind.Head && shape.Wrap == 3) shape.Behind = true;
        shape.Outline();
        var boxes = new List<string>();
        var drawing = new DocDrawing(p => Media(story.Part, p), n => n >= 1 && n <= boxes.Count ? boxes[n - 1] : null, _ids);
        var record = shape.Record(drawing, boxes);
        var xml = shape.Number("fPseudoInline") != 0 ? drawing.Inline(record, Math.Max(1, (shape.Right - (long)shape.Left) * 635), Math.Max(1, (shape.Bottom - (long)shape.Top) * 635)) : drawing.Floating(shape.Anchor(), record, shape.Order);
        if (xml is not null) story.Element(around, xml);
    }

    private void ShowOldDrawing(RtfStory story, RtfState around, RtfOldDrawing drawing)
    {
        if (!drawing.Any) return;
        drawing.Finish();
        ShowShape(story, around, drawing.Shape);
    }

    /// <summary>Groups inside \shp, \shpgrp and \picprop.</summary>
    private bool InShape(string word, RtfShape shape)
    {
        var dest = (RtfShapeDest)_s.Dest;
        switch (word)
        {
            case "shpinst": return true;
            case "sp":
                dest.Name = "";
                return true;
            case "sn": Go(new RtfCollect((t, _) => dest.Name = t.Trim())); return true;
            case "sv":
                Go(new Value(shape, dest.Name));
                return true;
            case "svb" or "hl" or "hlloc" or "hlsrc" or "hlfr": Go(RtfNothing.I); return true;
            case "shp" or "shpgrp":
                var child = new RtfShape { IsGroup = word == "shpgrp" };
                shape.Children.Add(child);
                Go(new RtfShapeDest(child), static _ => { });
                return true;
            case "shptxt":
                var box = new RtfStory(this, PartAround(), RtfStoryKind.Box);
                _s.Pard();
                Go(box, s => shape.Text = box.Finish(s, out string? _));
                return true;
            default: return false;
        }
    }

    /// <summary>{\sv …}: a number or text, or a picture.</summary>
    private sealed class Value(RtfShape shape, string name) : RtfDest
    {
        private readonly StringBuilder _text = new();

        public RtfShape Shape => shape;

        public string Name => name;

        public override void Text(RtfState s, string text) => _text.Append(text);

        public override void Close(RtfState s)
        {
            if (name.Length > 0 && _text.Length > 0) shape.Props[name] = _text.ToString().Trim();
        }
    }

    /// <summary>The part of the text around the group.</summary>
    private string PartAround()
    {
        foreach (var (state, _) in _stack)
            if (state.Dest is RtfStory story) return story.Part;
        return Main;
    }

    // ───────────── about the document ─────────────

    /// <summary>{\info{\title …}{\creatim\yr2026…}}</summary>
    private sealed class Info(RtfReader reader) : RtfDest
    {
        public override void Word(RtfState s, RtfScanner t)
        {
            var name = t.Word switch
            {
                "title" => "dc:title", "subject" => "dc:subject", "author" => "dc:creator", "keywords" => "cp:keywords", "doccomm" => "dc:description", "operator" => "cp:lastModifiedBy", "category" => "cp:category", _ => null,
            };
            if (name is not null) reader.Go(new RtfCollect((x, _) => Add(name, x.Trim())));
            else if (t.Word is "creatim" or "revtim") reader.Go(new Time(t.Word == "creatim" ? "dcterms:created" : "dcterms:modified", Add));
            else if (t.Word is "printim" or "buptim" or "manager" or "company" or "hlinkbase") reader.Go(RtfNothing.I);
        }

        private void Add(string name, string value)
        {
            if (value.Length > 0 && !reader._properties.Exists(p => p.Name == name)) reader._properties.Add((name, value));
        }
    }

    private sealed class Time(string name, Action<string, string> done) : RtfDest
    {
        private int _year, _month = 1, _day = 1, _hour, _minute;

        public override void Word(RtfState s, RtfScanner t)
        {
            switch (t.Word)
            {
                case "yr": _year = t.Number; break;
                case "mo": _month = t.Number; break;
                case "dy": _day = t.Number; break;
                case "hr": _hour = t.Number; break;
                case "min": _minute = t.Number; break;
            }
        }

        public override void Close(RtfState s)
        {
            if (_year is < 1980 or > 9999 || _month is < 1 or > 12 || _day < 1 || _day > DateTime.DaysInMonth(_year, _month) || _hour is < 0 or > 23 || _minute is < 0 or > 59) return;
            done(name, new DateTime(_year, _month, _day, _hour, _minute, 0).ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture));
        }
    }

    /// <summary>{\*\themedata …}: a small package with the theme, for programs that know themes.</summary>
    private sealed class ThemeData(RtfReader reader) : RtfDest
    {
        private readonly RtfPicture _bytes = new();

        public override bool Raw => true;

        public override void Bytes(ReadOnlySpan<byte> bytes) => _bytes.Bytes(bytes);

        public override void Binary(ReadOnlyMemory<byte> bytes) => _bytes.Binary(bytes);

        public override void Close(RtfState s)
        {
            if (EmbeddedPackage.Theme(_bytes.Data) is not { } theme || reader._package.Exists("word/theme/theme1.xml")) return;
            reader._package.SetText("word/theme/theme1.xml", theme, "application/vnd.openxmlformats-officedocument.theme+xml");
            reader._package.AddRel(Main, "theme", "word/theme/theme1.xml");
        }
    }
}
