using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtReader
{
    // ───────────── bookmarks and what refers to them ─────────────

    private readonly Dictionary<string, string> _bookmarks = new(StringComparer.Ordinal);
    private readonly HashSet<string> _takenBookmarks = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, int> _openBookmarks = new(StringComparer.Ordinal);

    /// <summary>Marks that have to be set because something refers to a caption or a heading: paragraph → names that start or end with it.</summary>
    private readonly Dictionary<int, List<string>> _marksAtStart = [], _marksAtEnd = [];
    private readonly HashSet<string> _wantedMarks = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _headingLinks = new(StringComparer.Ordinal);
    private readonly Dictionary<string, int> _noteIds = new(StringComparer.Ordinal);

    /// <summary>"Sequence reference" and its form → the name of the mark around that part of the caption.</summary>
    private static string CaptionMark(string reference, string format) => format switch { "category-and-value" => $"seqall:{reference}", "caption" => $"seqtext:{reference}", "text" => $"seqline:{reference}", _ => $"seq:{reference}" };

    private void CollectReferences(XElem body)
    {
        var headings = new List<(string Text, XElem Element)>();
        var links = new List<string>();
        var captions = new List<(XElem Paragraph, string Reference)>();
        void Walk(XElem e, XElem? paragraph)
        {
            foreach (var c in e.Children)
            {
                var inside = c.Name is "text:p" or "text:h" ? c : paragraph;
                switch (c.Name)
                {
                    case "text:list" when c["text:continue-list"] is { } id: _continued[id] = _continued.GetValueOrDefault(id) + 1; break;
                    case "text:h": headings.Add((_document.Content.PlainText(c).Trim(), c)); break;
                    case "text:a" when c["xlink:href"] is { } href && href.StartsWith('#') && href.EndsWith("|outline", StringComparison.Ordinal): links.Add(href[1..]); break;
                    case "text:sequence-ref" when c["text:ref-name"] is { } name: _wantedMarks.Add(CaptionMark(name, c["text:reference-format"] ?? "value")); break;
                    case "text:sequence" when c["text:ref-name"] is { } name && paragraph is not null: captions.Add((paragraph, name)); break;
                }
                Walk(c, inside);
            }
        }
        Walk(body, null);
        foreach (var (paragraph, reference) in captions)
        {
            if (_wantedMarks.Contains($"seqall:{reference}")) Add(_marksAtStart, paragraph, $"seqall:{reference}");
            if (_wantedMarks.Contains($"seqtext:{reference}")) Add(_marksAtEnd, paragraph, $"seqtext:{reference}");
            if (!_wantedMarks.Contains($"seqline:{reference}")) continue;
            Add(_marksAtStart, paragraph, $"seqline:{reference}");
            Add(_marksAtEnd, paragraph, $"seqline:{reference}");
        }
        // "#2.1.Results|outline": the heading by its text, with its number in front
        foreach (var link in links.Distinct(StringComparer.Ordinal))
        {
            var text = Uri.UnescapeDataString(link[..^8]).Trim();
            var found = headings.Where(h => h.Text.Length > 0 && text.EndsWith(h.Text, StringComparison.Ordinal)).OrderByDescending(h => h.Text.Length).FirstOrDefault();
            if (found.Element is null) continue;
            var mark = $"heading:{found.Element.Start}";
            _headingLinks[link] = mark;
            if (_marksAtStart.TryGetValue(found.Element.Start, out var there) && there.Contains(mark)) continue;
            Add(_marksAtStart, found.Element, mark);
            Add(_marksAtEnd, found.Element, mark);
        }

        static void Add(Dictionary<int, List<string>> to, XElem paragraph, string name)
        {
            if (!to.TryGetValue(paragraph.Start, out var list)) to[paragraph.Start] = list = [];
            list.Add(name);
        }
    }

    private List<string> MarksAt(XElem paragraph, bool starts) => (starts ? _marksAtStart : _marksAtEnd).GetValueOrDefault(paragraph.Start) is { } list && paragraph.End > 0 ? list : [];

    /// <summary>The bookmark of Word for a name of the file; other marks than bookmarks have their kind in front.</summary>
    private string BookmarkName(string name)
    {
        if (_bookmarks.TryGetValue(name, out var known)) return known;
        var colon = name.IndexOf(':');
        var plain = name.StartsWith("ref:", StringComparison.Ordinal) ? name[4..] : name.StartsWith("seq", StringComparison.Ordinal) && colon > 0 || name.StartsWith("heading:", StringComparison.Ordinal) ? "_Ref_" + name.Replace(':', '_') : name;
        var wished = OdtNames.Bookmark(plain);
        var made = wished;
        for (var i = 2; !_takenBookmarks.Add(made); i++) made = (wished.Length > 36 ? wished[..36] : wished) + "_" + N(i);
        return _bookmarks[name] = made;
    }

    private string BookmarkStart(string name) => $"<w:bookmarkStart w:id=\"{_openBookmarks[name] = ++_ids}\" w:name=\"{A(BookmarkName(name))}\"/>";

    private string BookmarkEnd(string name) => _openBookmarks.Remove(name, out var id) ? $"<w:bookmarkEnd w:id=\"{id}\"/>" : "";

    /// <summary>The bookmark an address inside of the document leads to; null for tables and pictures, which have none.</summary>
    private string? LinkTarget(string target)
    {
        if (_headingLinks.TryGetValue(target, out var heading)) return BookmarkName(heading);
        return target.Contains('|') ? null : BookmarkName(Uri.UnescapeDataString(target));
    }

    // ───────────── fields ─────────────

    private const string FieldEnd = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";

    private static string FieldStart(string instruction, string look) =>
        $"<w:r>{look}<w:fldChar w:fldCharType=\"begin\"/></w:r><w:r>{look}<w:instrText xml:space=\"preserve\">{XmlText.Content(instruction)}</w:instrText></w:r><w:r>{look}<w:fldChar w:fldCharType=\"separate\"/></w:r>";

    /// <summary>A date style as Word writes one: "d MMMM yyyy", "HH:mm".</summary>
    private string? DatePicture(XElem e, OdfScope scope)
    {
        if (_styles.FindData(e["style:data-style-name"], scope) is not { } style) return null;
        var half = style.Children.Any(c => c.Name == "number:am-pm");
        var sb = new StringBuilder();
        foreach (var c in style.Children)
        {
            var isLong = c["number:style"] == "long";
            sb.Append(c.Name switch
            {
                "number:day" => isLong ? "dd" : "d", "number:month" => c.Bool("number:textual") == true ? isLong ? "MMMM" : "MMM" : isLong ? "MM" : "M", "number:year" => isLong ? "yyyy" : "yy", "number:day-of-week" => isLong ? "dddd" : "ddd",
                "number:hours" => (half ? "h" : "H") + (isLong ? half ? "h" : "H" : ""), "number:minutes" => isLong ? "mm" : "m", "number:seconds" => isLong ? "ss" : "s", "number:am-pm" => "am/pm",
                "number:text" => c.Text.Any(char.IsLetter) ? $"'{c.Text}'" : c.Text, _ => "",
            });
        }
        return sb.Length == 0 ? null : sb.ToString();
    }

    private sealed partial class Story
    {
        /// <summary>A field with what it showed last.</summary>
        private void Field(string instruction, XElem e, Look look)
        {
            CloseRun();
            _text.Append(FieldStart($" {instruction} ", look.Xml));
            Content(e, look);
            CloseRun();
            _text.Append(FieldEnd);
            _afterBlank = false;
        }

        private void Field(XElem e, Look look)
        {
            string Numbers() => e["style:num-format"] switch { "a" => " \\* alphabetic", "A" => " \\* ALPHABETIC", "i" => " \\* roman", "I" => " \\* ROMAN", _ => "" };
            string Dated(string name) => reader.DatePicture(e, scope) is { } picture ? $"{name} \\@ \"{picture}\"" : name;
            var isFixed = e.Bool("text:fixed") ?? false;
            switch (e.Name)
            {
                case "text:page-number": Field("PAGE" + Numbers(), e, look); break;
                case "text:page-count": Field("NUMPAGES" + Numbers(), e, look); break;
                case "text:date" or "text:time" or "presentation:date-time" when !isFixed: Field(Dated(e.Name == "text:time" ? "TIME" : "DATE"), e, look); break;
                case "text:creation-date" or "text:creation-time" when !isFixed: Field(Dated("CREATEDATE"), e, look); break;
                case "text:modification-date" or "text:modification-time" when !isFixed: Field(Dated("SAVEDATE"), e, look); break;
                case "text:print-date" or "text:print-time" when !isFixed: Field(Dated("PRINTDATE"), e, look); break;
                case "text:initial-creator" when !isFixed: Field("AUTHOR", e, look); break;
                case "text:creator" when !isFixed: Field("LASTSAVEDBY", e, look); break;
                case "text:title" when !isFixed: Field("TITLE", e, look); break;
                case "text:subject" when !isFixed: Field("SUBJECT", e, look); break;
                case "text:keywords" when !isFixed: Field("KEYWORDS", e, look); break;
                case "text:description" when !isFixed: Field("COMMENTS", e, look); break;
                case "text:editing-cycles" when !isFixed: Field("REVNUM", e, look); break;
                case "text:editing-duration" when !isFixed: Field("EDITTIME", e, look); break;
                case "text:file-name" when !isFixed: Field(e["text:display"] == "full" ? "FILENAME \\p" : "FILENAME", e, look); break;
                case "text:template-name": Field("TEMPLATE", e, look); break;
                case "text:word-count": Field("NUMWORDS", e, look); break;
                case "text:character-count": Field("NUMCHARS", e, look); break;
                case "text:user-defined" when !isFixed && e["text:name"] is { } name: Field($"DOCPROPERTY \"{name}\"", e, look); break;
                case "text:database-display" when e["text:column-name"] is { } column: Field($"MERGEFIELD \"{column}\"", e, look); break;
                case "text:chapter": Field($"STYLEREF \"heading {Math.Clamp(e.Int("text:outline-level") ?? 1, 1, 9)}\"{(e["text:display"] is "number" or "plain-number" ? " \\n" : "")}", e, look); break;
                case "text:sequence":
                {
                    var reference = e["text:ref-name"];
                    if (reference is not null && reader._wantedMarks.Contains($"seq:{reference}")) Mark($"seq:{reference}", true);
                    Field($"SEQ {e["text:name"]?.Replace(' ', '_') ?? "Text"}" + (Numbers() is { Length: > 0 } n ? n : " \\* ARABIC"), e, look);
                    if (reference is null) break;
                    if (reader._wantedMarks.Contains($"seq:{reference}")) Mark($"seq:{reference}", false);
                    if (reader._wantedMarks.Contains($"seqall:{reference}")) Mark($"seqall:{reference}", false);
                    if (reader._wantedMarks.Contains($"seqtext:{reference}")) _captionText = $"seqtext:{reference}";
                    break;
                }
                case "text:sequence-ref" when e["text:ref-name"] is { } reference: Field(Refer(CaptionMark(reference, e["text:reference-format"] ?? "value"), e["text:reference-format"]), e, look); break;
                case "text:bookmark-ref" when e["text:ref-name"] is { } reference: Field(Refer(reference, e["text:reference-format"]), e, look); break;
                case "text:reference-ref" when e["text:ref-name"] is { } reference: Field(Refer("ref:" + reference, e["text:reference-format"]), e, look); break;
                case "text:note-ref" when e["text:ref-name"] is { } reference: Field($"{(e["text:reference-format"] == "page" ? "PAGEREF" : "NOTEREF")} {reader.BookmarkName("note:" + reference)} \\h", e, look); break;
                case "text:drop-down": DropDown(e, look); break;
                case "text:bibliography-mark":
                    reader._losses.Add(LossKind.Bibliography);
                    Content(e, look);
                    break;
                case "text:hidden-text" when e.Bool("text:is-hidden") == true: break;
                case "text:hidden-paragraph" or "text:script" or "text:variable-set" or "text:page-variable-set" when e["text:display"] == "none" || e.Name is "text:script" or "text:hidden-paragraph": break;
                case "text:variable-set" or "text:variable-get" or "text:variable-input" or "text:user-field-get" or "text:user-field-input" or "text:expression" or "text:conditional-text" or "text:hidden-text" or "text:execute-macro" or "text:dde-connection"
                    or "text:page-variable-get":
                    // calculated by the program that wrote the file: the last result stays as text
                    reader._losses.Add(LossKind.Fields);
                    Content(e, look);
                    break;
                case "field:fieldmark-start" or "field:fieldmark" or "field:fieldmark-separator" or "field:fieldmark-end": FieldMark(e, look); break;
                default: Content(e, look); break;
            }
        }

        private string Refer(string mark, string? format)
        {
            var name = reader.BookmarkName(mark);
            return format switch
            {
                "page" => $"PAGEREF {name} \\h", "direction" => $"REF {name} \\p \\h", "number" or "chapter" => $"REF {name} \\r \\h", "number-no-superior" => $"REF {name} \\n \\h", "number-all-superior" => $"REF {name} \\w \\h", _ => $"REF {name} \\h",
            };
        }

        /// <summary>Fields LibreOffice took over from Word: forms, and any others with their instruction.</summary>
        private void FieldMark(XElem e, Look look)
        {
            string? Parameter(string name) => e.ChildrenNamed("field:param").FirstOrDefault(p => p["field:name"]?.EndsWith(name, StringComparison.Ordinal) == true)?["field:value"];
            var type = e["field:type"]?.Split('.')[^1] ?? "";
            switch (e.Name)
            {
                case "field:fieldmark" when type == "FORMCHECKBOX": CheckBox(Parameter("Checkbox_Checked") == "true", look); break;
                case "field:fieldmark" when type == "FORMDROPDOWN":
                {
                    var entries = e.ChildrenNamed("field:param").Where(p => p["field:name"]?.EndsWith("ListEntry", StringComparison.Ordinal) == true).Select(p => p["field:value"] ?? "").ToList();
                    var chosen = int.TryParse(Parameter("Result"), out var r) && r >= 0 && r < entries.Count ? entries[r] : entries.FirstOrDefault() ?? "";
                    DropDown(entries.Select(x => (x, x)), chosen, look);
                    break;
                }
                case "field:fieldmark-start":
                {
                    var code = type is "UNHANDLED" or "unhandled" ? Parameter("code") ?? Parameter("vnd.oasis.opendocument.field.code") : null;
                    _marks.Push(code is not null);
                    if (code is null) break;
                    CloseRun();
                    _text.Append(FieldStart(code, look.Xml));
                    break;
                }
                case "field:fieldmark-end" when _marks.TryPop(out var isField) && isField:
                    CloseRun();
                    _text.Append(FieldEnd);
                    break;
            }
        }

        private readonly Stack<bool> _marks = new();

        // ───────────── controls ─────────────

        private void DropDown(XElem e, Look look) => DropDown(e.ChildrenNamed("text:label").Select(l => (l["text:value"] ?? "", l["text:value"] ?? "")), _source.PlainText(e), look);

        private void DropDown(IEnumerable<(string Shown, string Value)> entries, string chosen, Look look)
        {
            CloseRun();
            _text.Append("<w:sdt><w:sdtPr><w:dropDownList>");
            foreach (var (shown, value) in entries.DistinctBy(x => x.Value)) _text.Append($"<w:listItem w:displayText=\"{A(shown)}\" w:value=\"{A(value)}\"/>");
            _text.Append("</w:dropDownList></w:sdtPr><w:sdtContent>");
            Letters(chosen, look);
            CloseRun();
            _text.Append("</w:sdtContent></w:sdt>");
        }

        private void CheckBox(bool on, Look look)
        {
            CloseRun();
            _text.Append($"<w:sdt><w:sdtPr><w14:checkbox><w14:checked w14:val=\"{(on ? 1 : 0)}\"/><w14:checkedState w14:val=\"2612\" w14:font=\"MS Gothic\"/><w14:uncheckedState w14:val=\"2610\" w14:font=\"MS Gothic\"/></w14:checkbox></w:sdtPr><w:sdtContent>");
            Letters(on ? "☒" : "☐", look);
            CloseRun();
            _text.Append("</w:sdtContent></w:sdt>");
        }

        /// <summary>A content control: LibreOffice has the same as Word.</summary>
        private void Control(XElem e, Look look)
        {
            CloseRun();
            var sb = new StringBuilder();
            if (e["loext:alias"] is { Length: > 0 } alias) sb.Append($"<w:alias w:val=\"{A(alias)}\"/>");
            if (e["loext:tag"] is { Length: > 0 } tag) sb.Append($"<w:tag w:val=\"{A(tag)}\"/>");
            if (e["loext:lock"] is ("sdtLocked" or "contentLocked" or "sdtContentLocked") and var locked) sb.Append($"<w:lock w:val=\"{locked}\"/>");
            if (e.Bool("loext:showing-place-holder") == true) sb.Append("<w:showingPlcHdr/>");
            string State(string name, string usual) => e[name] is { Length: > 0 } s ? char.ConvertToUtf32(s, 0).ToString("X4", CultureInfo.InvariantCulture) : usual;
            if (e.Bool("loext:checkbox") == true)
                sb.Append($"<w14:checkbox><w14:checked w14:val=\"{(e.Bool("loext:checked") == true ? 1 : 0)}\"/><w14:checkedState w14:val=\"{State("loext:checked-state", "2612")}\" w14:font=\"MS Gothic\"/><w14:uncheckedState w14:val=\"{State("loext:unchecked-state", "2610")}\" w14:font=\"MS Gothic\"/></w14:checkbox>");
            else if (e.Bool("loext:dropdown") == true || e.Bool("loext:combobox") == true || e.ChildrenNamed("loext:list-item").Any())
            {
                var kind = e.Bool("loext:combobox") == true ? "comboBox" : "dropDownList";
                sb.Append($"<w:{kind}>");
                foreach (var i in e.ChildrenNamed("loext:list-item")) sb.Append($"<w:listItem w:displayText=\"{A(i["loext:display-text"] ?? i["loext:value"] ?? "")}\" w:value=\"{A(i["loext:value"] ?? "")}\"/>");
                sb.Append($"</w:{kind}>");
            }
            else if (e.Bool("loext:date") == true) sb.Append($"<w:date{(e["loext:current-date"] is { Length: > 0 } now ? $" w:fullDate=\"{A(now)}\"" : "")}><w:dateFormat w:val=\"{A(e["loext:date-format"] ?? "yyyy-MM-dd")}\"/></w:date>");
            else if (e.Bool("loext:plain-text") == true) sb.Append("<w:text/>");
            else if (e.Bool("loext:picture") == true) sb.Append("<w:picture/>");
            _text.Append($"<w:sdt><w:sdtPr>{sb}</w:sdtPr><w:sdtContent>");
            var before = _text.Length;
            Content(e, look);
            CloseRun();
            if (_text.Length == before) _text.Append("<w:r/>");
            _text.Append("</w:sdtContent></w:sdt>");
        }

        private void IndexMark(XElem e)
        {
            // where a mark covers text, that text is the entry
            var words = e["text:string-value"] ?? Following(e);
            if (words.Length == 0) return;
            string Q(string? s) => (s ?? "").Replace("\"", "").Replace(":", "\\:");
            var entry = string.Join(':', new[] { e["text:key1"], e["text:key2"], words }.Where(k => !string.IsNullOrEmpty(k)).Select(Q));
            var instruction = e.Name.StartsWith("text:alphabetical", StringComparison.Ordinal) ? $" XE \"{entry}\"{(e.Bool("text:main-entry") == true ? " \\b" : "")} " : $" TC \"{Q(words)}\" \\l {Math.Clamp(e.Int("text:outline-level") ?? 1, 1, 9)} ";
            BesideRuns($"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\">{XmlText.Content(instruction)}</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>");
        }

        private string Following(XElem start)
        {
            // up to the end mark with the same id, or 80 letters
            var end = _source.Source.IndexOf("-mark-end", start.End, Math.Min(4000, _source.Source.Length - start.End), StringComparison.Ordinal);
            if (end < 0) return "";
            var piece = _source.Source[start.End.._source.Source.LastIndexOf('<', end)];
            var plain = System.Text.RegularExpressions.Regex.Replace(piece, "<[^>]*>", "");
            return XmlText.Decode(plain) is { Length: <= 80 } text ? text.Trim() : "";
        }
    }

    /// <summary>Fields to fill in that are not text: LibreOffice's forms have no like in Word.</summary>
    private void ReadForms(XElem forms)
    {
        foreach (var c in forms.Descendants())
            if ((c["xml:id"] ?? c["form:id"]) is { } id && c.Prefix == "form") _formControls[id] = c;
    }

    private readonly Dictionary<string, XElem> _formControls = new(StringComparer.Ordinal);
}
