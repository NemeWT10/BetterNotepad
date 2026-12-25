using System.Text;
using BetterNotepad.Office.Legacy.Drawing;
using BetterNotepad.Office.Package;
using BetterNotepad.Office.Xml;

namespace BetterNotepad.Office.Legacy.Word;

/// <summary>Writes a .doc (Word 97 to 2003) as a .docx: text, styles, lists, tables, pictures, shapes, headers, notes, comments, page setup.</summary>
internal sealed class DocConverter
{
    public const string Names = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";

    private const string Type = "application/vnd.openxmlformats-officedocument.wordprocessingml.", Main = "word/document.xml";

    private sealed record Section(int From, int To, List<Sprm> Changes, int Number);

    /// <summary>A comment: where it stands, the marked text, who wrote it, its own text.</summary>
    private sealed record Comment(int Id, int At, string Initials, int Author, int Tag, int From, int To);

    public DocFile File { get; }
    public DocStyles Styles { get; }

    private readonly DocLists _lists;
    private readonly OfficePackage _package = OfficePackage.CreateEmpty();
    private readonly Dictionary<EscherPicture, string> _pictures = new(ReferenceEqualityComparer.Instance);
    private readonly List<Section> _sections = [];
    private readonly Dictionary<int, string> _noteMarks = [], _commentMarks = [];
    private readonly Dictionary<int, DocAnchor> _anchors = [];
    private readonly List<Comment> _comments = [];
    private readonly List<(int At, string Xml)> _events = [];
    private readonly List<(int From, int To)>[] _boxes = [[], []];
    private readonly int _pictureBullets = -1;
    private readonly List<string> _revisers;
    private int _event, _changes, _headers;

    private DocConverter(IReadOnlyDictionary<string, byte[]> streams)
    {
        File = new DocFile(streams);
        Styles = new DocStyles(File);
        _lists = new DocLists(File, Styles);
        _revisers = File.Texts(DocFile.RevisionAuthors);
        ReadSections();
        ReadNotes(DocFile.FootnoteRefs, "footnote");
        ReadNotes(DocFile.EndnoteRefs, "endnote");
        ReadComments();
        ReadAnchors(DocFile.ShapesMain, 0);
        ReadAnchors(DocFile.ShapesHeader, File.StartOf(2));
        ReadBoxes(DocFile.BoxTexts, 6, 0);
        ReadBoxes(DocFile.HeaderBoxTexts, 7, 1);
        // bookmarks: their ends are listed separately
        var names = File.Texts(DocFile.BookmarkNames);
        var starts = File.Plc(DocFile.BookmarkStarts, 4);
        var ends = Positions(DocFile.BookmarkEnds);
        for (var i = 0; i < starts.Count && i < names.Count; i++)
        {
            int from = starts[i].From, end = DocFile.U16(starts[i].Item.Span, 0);
            if (names[i] == "_PictureBullets") _pictureBullets = from;
            else if (end < ends.Count && ends[end] >= from && names[i].Length > 0)
            {
                _events.Add((from, $"<w:bookmarkStart w:id=\"{i}\" w:name=\"{DocLook.Attr(names[i])}\"/>"));
                _events.Add((ends[end], $"<w:bookmarkEnd w:id=\"{i}\"/>"));
            }
        }
        // at one place, what ends comes after what starts there: a bookmark may be empty
        var ordered = _events.Select((e, i) => (e, i)).OrderBy(x => x.e.At).ThenBy(x => x.i).Select(x => x.e).ToList();
        _events.Clear();
        _events.AddRange(ordered);
    }

    public static byte[] Convert(IReadOnlyDictionary<string, byte[]> streams, Action<OfficePackage> finish) => new DocConverter(streams).Run(finish);

    // ───────────── reading ─────────────

    /// <summary>Only the positions of a list whose items have no content.</summary>
    private List<int> Positions(int entry)
    {
        var d = File.Entry(entry);
        var list = new List<int>();
        for (var i = 0; i + 4 <= d.Length; i += 4) list.Add(DocFile.I32(d.Span, i));
        return list;
    }

    private void ReadSections()
    {
        foreach (var (from, to, item) in File.Plc(DocFile.Sections, 12))
        {
            var at = DocFile.I32(item.Span, 2);
            var size = at < 0 ? 0 : DocFile.U16(File.Main, at);
            var changes = at >= 0 && at + 2 + size <= File.Main.Length ? Sprm.Read(File.Main.AsMemory(at + 2, size)) : [];
            _sections.Add(new Section(from, to, changes, _sections.Count));
        }
        if (_sections.Count == 0) _sections.Add(new Section(0, File.Lengths[0], [], 0));
    }

    private void ReadNotes(int entry, string kind)
    {
        var number = 0;
        foreach (var (at, _, item) in File.Plc(entry, 2))
            _noteMarks[at] = $"<w:{kind}Reference{(DocFile.U16(item.Span, 0) == 0 ? " w:customMarkFollows=\"1\"" : "")} w:id=\"{++number}\"/>";
    }

    private void ReadComments()
    {
        var texts = Positions(DocFile.CommentTexts);
        var start = File.StartOf(4);
        foreach (var (at, _, item) in File.Plc(DocFile.CommentRefs, 30))
        {
            var i = _comments.Count;
            if (i + 1 >= texts.Count) break;
            var length = Math.Min(DocFile.U16(item.Span, 0), 9);
            var comment = new Comment(i, at, Encoding.Unicode.GetString(item.Span.Slice(2, length * 2)), DocFile.U16(item.Span, 20), DocFile.I32(item.Span, 26), start + texts[i], start + texts[i + 1]);
            _comments.Add(comment);
            _commentMarks[at] = $"<w:commentReference w:id=\"{i}\"/>";
        }
        // the marked text is kept as hidden bookmarks, joined by a number
        var tags = CommentTags();
        var starts = File.Plc(DocFile.CommentStarts, 4);
        var ends = Positions(DocFile.CommentEnds);
        foreach (var c in _comments)
        {
            var n = c.Tag == -1 ? -1 : tags.IndexOf(c.Tag);
            if (n < 0 || n >= starts.Count || DocFile.U16(starts[n].Item.Span, 0) is var end && end >= ends.Count) continue;
            _events.Add((starts[n].From, $"<w:commentRangeStart w:id=\"{c.Id}\"/>"));
            _events.Add((Math.Min(ends[end], c.At), $"<w:commentRangeEnd w:id=\"{c.Id}\"/>"));
        }
    }

    private List<int> CommentTags()
    {
        var d = File.Entry(DocFile.CommentMarkNames).Span;
        var list = new List<int>();
        if (d.Length < 6) return list;
        // a list of empty texts; what counts is the data behind each of them
        int count = DocFile.U16(d, 2), extra = DocFile.U16(d, 4), at = 6;
        for (var i = 0; i < count && at + 2 + extra <= d.Length; i++)
        {
            at += 2 + DocFile.U16(d, at) * 2;
            list.Add(DocFile.I32(d, at + 2));
            at += extra;
        }
        return list;
    }

    private void ReadAnchors(int entry, int start)
    {
        foreach (var (at, _, item) in File.Plc(entry, 26)) _anchors[start + at] = DocAnchor.Read(item.Span);
    }

    private void ReadBoxes(int entry, int part, int which)
    {
        var start = File.StartOf(part);
        foreach (var (from, to, _) in File.Plc(entry, 22))
            // the last mark only guards the end
            _boxes[which].Add((start + from, start + (to - from > 1 ? to - 1 : to)));
    }

    // ───────────── what the text asks for ─────────────

    public bool EndsSection(int at) => at < File.Lengths[0] && _sections.Exists(s => s.To == at + 1);

    public string? NoteMark(int at) => at < File.Lengths[0] ? _noteMarks.GetValueOrDefault(at) : at >= File.StartOf(5) ? "<w:endnoteRef/>" : "<w:footnoteRef/>";

    public string? CommentMark(int at) => at < File.Lengths[0] ? _commentMarks.GetValueOrDefault(at) : "<w:annotationRef/>";

    public DocAnchor? AnchorAt(int at) => _anchors.TryGetValue(at, out var a) ? a : null;

    /// <summary>Writes the starts and ends of bookmarks and comments up to a place in the main text.</summary>
    public void Events(StringBuilder sb, int at, Action? before = null)
    {
        if (at >= File.Lengths[0] || _event >= _events.Count || _events[_event].At > at) return;
        before?.Invoke();
        for (; _event < _events.Count && _events[_event].At <= at; _event++) sb.Append(_events[_event].Xml);
    }

    public int NextEvent(int from, int until)
    {
        if (from >= File.Lengths[0]) return until;
        for (var i = _event; i < _events.Count && _events[i].At < until; i++)
            if (_events[i].At > from) return _events[i].At;
        return until;
    }

    public string RevisionAttributes(int author, int date) =>
        $"w:id=\"{100000 + ++_changes}\" w:author=\"{DocLook.Attr(_revisers.ElementAtOrDefault(author) is { Length: > 0 } a ? a : "Unknown")}\"{(DocStory.Date(date) is { Length: > 0 } d ? $" w:date=\"{d}\"" : "")}";

    /// <summary>Whether the check box of a form that starts here is ticked.</summary>
    public bool CheckBox(int at)
    {
        for (var i = at + 1; i < File.Text.Length && i < at + 64 && File.Text[i] != '\u0015'; i++)
        {
            if (File.Text[i] != '\u0001' || File.CharacterChanges(i, i + 1, out _).FindLast(s => s.Code == 0x6A03) is not { Code: > 0 } place) continue;
            var d = File.Data.AsSpan(Math.Clamp(place.I32, 0, File.Data.Length));
            var form = DocFile.U16(d, 4);
            if (form == 0 || form + 14 > d.Length || DocFile.I32(d, form) != -1) return false;
            int bits = DocFile.U16(d, form + 4), result = bits >> 2 & 31, name = DocFile.U16(d, form + 10);
            return result == 25 ? DocFile.U16(d, form + 12 + name * 2 + 2) != 0 : result != 0;
        }
        return false;
    }

    // ───────────── writing ─────────────

    /// <summary>Writes a stretch of text for a part, with the pictures linked from that part.</summary>
    private string Story(string part, int from, int to, int depth = 0)
    {
        var which = part.Contains("header", StringComparison.Ordinal) || part.Contains("footer", StringComparison.Ordinal) ? 1 : 0;
        var drawing = new DocDrawing(File, picture => PictureRel(part, picture), number => depth < 4 && number >= 1 && number <= _boxes[which].Count ? Story(part, _boxes[which][number - 1].From, _boxes[which][number - 1].To, depth + 1) : null, _ids);
        return new DocStory(this, drawing).Write(from, to);
    }

    private readonly DocIds _ids = new();

    private string PictureRel(string part, EscherPicture picture)
    {
        if (!_pictures.TryGetValue(picture, out var name))
        {
            // the same picture may be stored for every place it is used
            var same = _pictures.Keys.FirstOrDefault(p => p.Data.AsSpan().SequenceEqual(picture.Data));
            name = same is not null ? _pictures[same] : $"word/media/image{_pictures.Values.Distinct().Count() + 1}{picture.Extension}";
            if (same is null) _package.SetPart(name, picture.Data, picture.ContentType);
            _pictures[picture] = name;
        }
        return _package.AddRel(part, "image", name);
    }

    private void Part(string name, string kind, string type, string xml)
    {
        _package.SetText(name, "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n" + xml, Type + type + "+xml");
        _package.AddRel(Main, kind, name);
    }

    private byte[] Run(Action<OfficePackage> finish)
    {
        _package.AddRel("", "officeDocument", Main);
        var body = Story(Main, 0, File.Lengths[0]);
        // what was to end behind the last paragraph
        var rest = new StringBuilder();
        Events(rest, File.Lengths[0] - 1);
        for (; _event < _events.Count; _event++) rest.Append(_events[_event].Xml);
        _package.SetText(Main, $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<w:document {Names}><w:body>{body}{rest}{SectionXml(_sections[^1])}</w:body></w:document>", Type + "document.main+xml");
        Part("word/styles.xml", "styles", "styles", Styles.ToXml());
        Part("word/fontTable.xml", "fontTable", "fontTable", Styles.FontsXml());
        // where newer versions keep the theme depends on the version: it is the entry that is a package
        for (var i = 150; i < 190; i++)
        {
            if (File.Entry(i) is not { Length: > 100 } entry || entry.Span[0] != 'P' || EmbeddedPackage.Theme(entry.ToArray()) is not { } theme) continue;
            _package.SetText("word/theme/theme1.xml", theme, "application/vnd.openxmlformats-officedocument.theme+xml");
            _package.AddRel(Main, "theme", "word/theme/theme1.xml");
            break;
        }
        if (_lists.Any) Part("word/numbering.xml", "numbering", "numbering", _lists.ToXml(BulletXml));
        var footnotes = WriteNotes("footnote", DocFile.FootnoteTexts, 1);
        var endnotes = WriteNotes("endnote", DocFile.EndnoteTexts, 5);
        WriteComments();
        Part("word/settings.xml", "settings", "settings", SettingsXml(footnotes, endnotes));
        finish(_package);
        return _package.ToBytes();
    }

    private string? BulletXml(int number)
    {
        if (_pictureBullets < 0) return null;
        var at = _pictureBullets + number;
        if (at >= File.Text.Length || File.CharacterChanges(at, at + 1, out _).FindLast(s => s.Code == 0x6A03) is not { Code: > 0 } place) return null;
        return new DocDrawing(File, p => PictureRel("word/numbering.xml", p), _ => null, _ids).Bullet(place.I32);
    }

    private bool WriteNotes(string kind, int entry, int part)
    {
        var texts = Positions(entry);
        if (File.Lengths[part] == 0 || texts.Count < 3) return false;
        var start = File.StartOf(part);
        var name = $"word/{kind}s.xml";
        var sb = new StringBuilder($"<w:{kind}s {Names}><w:{kind} w:type=\"separator\" w:id=\"-1\"><w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:r><w:separator/></w:r></w:p></w:{kind}>"
            + $"<w:{kind} w:type=\"continuationSeparator\" w:id=\"0\"><w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"240\" w:lineRule=\"auto\"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:{kind}>");
        for (var i = 0; i + 2 < texts.Count; i++) sb.Append($"<w:{kind} w:id=\"{i + 1}\">").Append(Story(name, start + texts[i], start + texts[i + 1])).Append($"</w:{kind}>");
        Part(name, kind + "s", kind + "s", sb.Append($"</w:{kind}s>").ToString());
        return true;
    }

    private void WriteComments()
    {
        if (_comments.Count == 0) return;
        var authors = new List<string>();
        var d = File.Entry(DocFile.CommentAuthors).Span;
        for (var at = 0; at + 2 <= d.Length;)
        {
            var length = Math.Min(DocFile.U16(d, at), (d.Length - at - 2) / 2);
            authors.Add(Encoding.Unicode.GetString(d.Slice(at + 2, length * 2)));
            at += 2 + length * 2;
        }
        var dates = File.Entry(DocFile.CommentDates).Span;
        var sb = new StringBuilder($"<w:comments {Names}>");
        foreach (var c in _comments)
        {
            var date = DocStory.Date(DocFile.I32(dates, c.Id * 18));
            sb.Append($"<w:comment w:id=\"{c.Id}\" w:author=\"{DocLook.Attr(authors.ElementAtOrDefault(c.Author) ?? c.Initials)}\"{(date.Length > 0 ? $" w:date=\"{date}\"" : "")} w:initials=\"{DocLook.Attr(c.Initials)}\">")
                .Append(Story("word/comments.xml", c.From, c.To)).Append("</w:comment>");
        }
        Part("word/comments.xml", "comments", "comments", sb.Append("</w:comments>").ToString());
    }

    private string SettingsXml(bool footnotes, bool endnotes)
    {
        var d = File.Entry(DocFile.Settings).Span;
        int first = d.Length > 7 ? d[0] : 0, hyphens = d.Length > 7 ? d[5] : 0, layout = d.Length > 7 ? d[6] : 0;
        var sb = new StringBuilder($"<w:settings {Names}>");
        if ((layout & 0x20) != 0) sb.Append("<w:mirrorMargins/>");
        sb.Append($"<w:defaultTabStop w:val=\"{(DocFile.U16(d, 10) is > 0 and var tab ? tab : 720)}\"/>");
        if ((hyphens & 0x10) != 0) sb.Append("<w:autoHyphenation/>");
        if (DocFile.U16(d, 16) is > 0 and < 100 and var limit) sb.Append($"<w:consecutiveHyphenLimit w:val=\"{limit}\"/>");
        if (DocFile.U16(d, 14) is > 0 and < 31680 and var zone) sb.Append($"<w:hyphenationZone w:val=\"{zone}\"/>");
        if ((hyphens & 0x10) != 0 && (hyphens & 0x08) == 0) sb.Append("<w:doNotHyphenateCaps/>");
        if ((first & 1) != 0) sb.Append("<w:evenAndOddHeaders/>");
        if (footnotes) sb.Append("<w:footnotePr><w:footnote w:id=\"-1\"/><w:footnote w:id=\"0\"/></w:footnotePr>");
        if (endnotes) sb.Append("<w:endnotePr><w:endnote w:id=\"-1\"/><w:endnote w:id=\"0\"/></w:endnotePr>");
        // the ways of Word 2003 that later versions do differently: with these a page breaks where it did
        sb.Append("<w:compat><w:useNormalStyleForList/><w:doNotUseIndentAsNumberingTabStop/><w:useAltKinsokuLineBreakRules/><w:allowSpaceOfSameStyleInTable/><w:doNotSuppressIndentation/><w:doNotAutofitConstrainedTables/>"
            + "<w:autofitToFirstFixedWidthCell/><w:displayHangulFixedWidth/><w:splitPgBreakAndParaMark/><w:doNotVertAlignCellWithSp/><w:doNotBreakConstrainedForcedTable/><w:doNotVertAlignInTxbx/><w:useAnsiKerningPairs/><w:cachedColBalance/>");
        return sb.Append("<w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"11\"/></w:compat></w:settings>").ToString();
    }

    // ───────────── pages ─────────────

    public string? SectionEndingAt(int at) => _sections.Find(s => s.To == at + 1) is { } section && section != _sections[^1] ? SectionXml(section) : null;

    private string SectionXml(Section section)
    {
        int width = 12240, height = 15840, left = 1800, right = 1800, top = 1440, bottom = 1440, header = 720, footer = 720, gutter = 0, kind = 2, columns = 1, gap = 720, pitch = 0, chars = 0, grid = 0;
        int numberFormat = 0, start = -1, lines = 0, linesFrom = 0, linesGap = 0, linesKind = 0, align = 0, direction = 0, noteStart = 0, endStart = 0;
        bool landscape = false, title = false, between = false, even = true, bidi = false, rtlGutter = false, noEndnotes = false;
        int? noteFormat = null, endFormat = null, notePlace = null, noteRestart = null, endRestart = null;
        var widths = new SortedDictionary<int, int>();
        var gaps = new SortedDictionary<int, int>();
        var borders = new string?[4];
        int borderKind = 0, paperFirst = 0, paperOther = 0;
        foreach (var s in section.Changes)
        {
            switch (s.Code)
            {
                case 0x3009: kind = s.Byte; break;
                case 0x300A: title = s.Byte != 0; break;
                case 0x500B: columns = Math.Clamp(s.U16 + 1, 1, 45); break;
                case 0x900C: gap = s.U16; break;
                case 0x3005: even = s.Byte != 0; break;
                case 0xF203 when s.Value.Length >= 3: widths[s.Byte] = DocFile.U16(s.Value.Span, 1); break;
                case 0xF204 when s.Value.Length >= 3: gaps[s.Byte] = DocFile.U16(s.Value.Span, 1); break;
                case 0x3019: between = s.Byte != 0; break;
                case 0x300E: numberFormat = s.Byte; break;
                case 0x3011: start = s.Byte != 0 ? Math.Max(start, 0) : -1; break;
                case 0x501C when start >= 0: start = s.U16; break;
                case 0x7044 when start >= 0: start = s.I32; break;
                case 0x3012: noEndnotes = s.Byte == 0; break;
                case 0x3013: linesKind = s.Byte; break;
                case 0x5015: lines = s.U16; break;
                case 0x9016: linesGap = s.U16; break;
                case 0x501B: linesFrom = s.U16; break;
                case 0xB017: header = s.U16; break;
                case 0xB018: footer = s.U16; break;
                case 0x301A: align = s.Byte; break;
                case 0x301D: landscape = s.Byte == 2; break;
                case 0xB01F: width = s.U16; break;
                case 0xB020: height = s.U16; break;
                case 0xB021: left = s.U16; break;
                case 0xB022: right = s.U16; break;
                case 0x9023: top = s.I16; break;
                case 0x9024: bottom = s.I16; break;
                case 0xB025: gutter = s.U16; break;
                case 0x5007: paperFirst = s.U16; break;
                case 0x5008: paperOther = s.U16; break;
                case 0x3228: bidi = s.Byte != 0; break;
                case 0x322A: rtlGutter = s.Byte != 0; break;
                case >= 0x702B and <= 0x702E: borders[s.Code - 0x702B] = DocLook.Border(Sides[s.Code - 0x702B], s.Value.Span); break;
                case >= 0xD234 and <= 0xD237: borders[s.Code - 0xD234] = DocLook.Border(Sides[s.Code - 0xD234], s.Value.Span); break;
                case 0x522F: borderKind = s.U16; break;
                case 0x7030: chars = s.I32; break;
                case 0x9031: pitch = s.I16; break;
                case 0x5032: grid = s.U16; break;
                case 0x5033: direction = s.U16; break;
                case 0x303B: notePlace = s.Byte; break;
                case 0x303C: noteRestart = s.Byte; break;
                case 0x303E: endRestart = s.Byte; break;
                case 0x503F: noteStart = s.U16; break;
                case 0x5041: endStart = s.U16; break;
                case 0x5040: noteFormat = s.U16; break;
                case 0x5042: endFormat = s.U16; break;
            }
        }
        var sb = new StringBuilder("<w:sectPr>");
        HeaderRefs(sb, section.Number);
        static string Restart(int? value) => value switch { 1 => "<w:numRestart w:val=\"eachSect\"/>", 2 => "<w:numRestart w:val=\"eachPage\"/>", _ => "" };
        var note = (notePlace == 2 ? "<w:pos w:val=\"beneathText\"/>" : "") + (noteFormat is { } nf ? $"<w:numFmt w:val=\"{DocLook.NumberFormat(nf)}\"/>" : "") + (noteStart > 1 ? $"<w:numStart w:val=\"{noteStart}\"/>" : "") + Restart(noteRestart);
        if (note.Length > 0) sb.Append($"<w:footnotePr>{note}</w:footnotePr>");
        var end = (endFormat is { } ef ? $"<w:numFmt w:val=\"{DocLook.NumberFormat(ef)}\"/>" : "") + (endStart > 1 ? $"<w:numStart w:val=\"{endStart}\"/>" : "") + Restart(endRestart);
        if (end.Length > 0) sb.Append($"<w:endnotePr>{end}</w:endnotePr>");
        sb.Append($"<w:type w:val=\"{kind switch { 0 => "continuous", 1 => "nextColumn", 3 => "evenPage", 4 => "oddPage", _ => "nextPage" }}\"/>");
        sb.Append($"<w:pgSz w:w=\"{width}\" w:h=\"{height}\"{(landscape ? " w:orient=\"landscape\"" : "")}/>");
        sb.Append($"<w:pgMar w:top=\"{top}\" w:right=\"{right}\" w:bottom=\"{bottom}\" w:left=\"{left}\" w:header=\"{header}\" w:footer=\"{footer}\" w:gutter=\"{gutter}\"/>");
        if (paperFirst + paperOther > 0) sb.Append($"<w:paperSrc w:first=\"{paperFirst}\" w:other=\"{paperOther}\"/>");
        if (borders.Any(b => b is not null && !b.Contains("\"none\"") && !b.Contains("\"nil\"")))
        {
            sb.Append($"<w:pgBorders{((borderKind >> 3 & 3) == 1 ? " w:zOrder=\"back\"" : "")}{((borderKind & 7) switch { 1 => " w:display=\"firstPage\"", 2 => " w:display=\"notFirstPage\"", _ => "" })}{((borderKind >> 5 & 7) == 1 ? " w:offsetFrom=\"page\"" : "")}>")
                .Append(string.Concat(borders)).Append("</w:pgBorders>");
        }
        if (lines > 0) sb.Append($"<w:lnNumType w:countBy=\"{lines}\"{(linesFrom > 0 ? $" w:start=\"{linesFrom}\"" : "")}{(linesGap > 0 ? $" w:distance=\"{linesGap}\"" : "")}{linesKind switch { 1 => " w:restart=\"newSection\"", 2 => " w:restart=\"continuous\"", _ => "" }}/>");
        if (numberFormat != 0 || start >= 0) sb.Append($"<w:pgNumType{(numberFormat != 0 ? $" w:fmt=\"{DocLook.NumberFormat(numberFormat)}\"" : "")}{(start >= 0 ? $" w:start=\"{start}\"" : "")}/>");
        sb.Append($"<w:cols{(columns > 1 ? $" w:num=\"{columns}\"" : "")}{(between ? " w:sep=\"1\"" : "")} w:space=\"{gap}\"");
        if (columns > 1 && !even && widths.Count > 0)
        {
            sb.Append(" w:equalWidth=\"0\">");
            for (var i = 0; i < columns; i++) sb.Append($"<w:col w:w=\"{widths.GetValueOrDefault(i, 1440)}\"{(i + 1 < columns ? $" w:space=\"{gaps.GetValueOrDefault(i, gap)}\"" : "")}/>");
            sb.Append("</w:cols>");
        }
        else sb.Append("/>");
        if (align is > 0 and < 4) sb.Append($"<w:vAlign w:val=\"{align switch { 1 => "center", 2 => "both", _ => "bottom" }}\"/>");
        if (noEndnotes) sb.Append("<w:noEndnote/>");
        if (title) sb.Append("<w:titlePg/>");
        if (direction is 1 or 3 or 4 or 5) sb.Append($"<w:textDirection w:val=\"{direction switch { 1 => "tbRl", 3 => "btLr", 4 => "lrTbV", _ => "tbRlV" }}\"/>");
        if (bidi) sb.Append("<w:bidi/>");
        if (rtlGutter) sb.Append("<w:rtlGutter/>");
        if (pitch > 0) sb.Append($"<w:docGrid{grid switch { 1 => " w:type=\"linesAndChars\"", 2 => " w:type=\"lines\"", 3 => " w:type=\"snapToChars\"", _ => "" }} w:linePitch=\"{pitch}\"{(chars != 0 ? $" w:charSpace=\"{chars}\"" : "")}/>");
        return sb.Append("</w:sectPr>").ToString();
    }

    private static readonly string[] Sides = ["top", "left", "bottom", "right"];

    /// <summary>Six texts for each section: headers and footers of even, odd and first pages. An empty one goes on from the section before.</summary>
    private void HeaderRefs(StringBuilder sb, int section)
    {
        var texts = Positions(DocFile.HeaderTexts);
        var start = File.StartOf(2);
        (string Kind, string Pages)[] order = [("header", "even"), ("header", "default"), ("footer", "even"), ("footer", "default"), ("header", "first"), ("footer", "first")];
        for (var i = 0; i < 6; i++)
        {
            // the first six are the separators of notes
            var at = 6 + section * 6 + i;
            if (at + 1 >= texts.Count || texts[at + 1] - texts[at] < 2 || texts[at + 1] > File.Lengths[2]) continue;
            var (kind, pages) = order[i];
            var name = $"word/{kind}{++_headers}.xml";
            var root = kind == "header" ? "hdr" : "ftr";
            // the last mark only guards the end
            _package.SetText(name, $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<w:{root} {Names}>{Story(name, start + texts[at], start + texts[at + 1] - 1)}</w:{root}>", Type + kind + "+xml");
            sb.Append($"<w:{kind}Reference w:type=\"{pages}\" r:id=\"{_package.AddRel(Main, kind, name)}\"/>");
        }
    }
}

/// <summary>Numbers of drawings, unique in the whole document.</summary>
internal sealed class DocIds
{
    public int Last;
}
