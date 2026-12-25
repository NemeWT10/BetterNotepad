using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtReader
{
    /// <summary>The list a paragraph stands in.</summary>
    /// <param name="Level">From 0.</param>
    /// <param name="Numbered">The first paragraph of an item; the others only keep its indent.</param>
    private readonly record struct Item(ListRun Run, int Level, bool Numbered);

    /// <summary>
    /// The formatting of letters at one place: the character style of Word that counts, and everything set on top. Made once for each way styles
    /// are nested.
    /// </summary>
    private sealed class Look(OdfStyle? named, string? styleId, WordProps direct, double size)
    {
        private readonly Dictionary<OdfStyle, Look> _inside = [];

        public WordProps Direct { get; } = direct;

        /// <summary>w:rPr, "" for none.</summary>
        public string Xml { get; } = Make(styleId, direct);

        private static string Make(string? styleId, WordProps direct)
        {
            var inside = (styleId is null ? "" : $"<w:rStyle w:val=\"{A(styleId)}\"/>") + direct;
            return inside.Length == 0 ? "" : $"<w:rPr>{inside}</w:rPr>";
        }

        public Look With(OdtReader reader, OdfStyle? style)
        {
            if (style is null) return this;
            if (_inside.TryGetValue(style, out var look)) return look;
            var next = reader._styles.NamedOf(style);
            var id = next is null ? null : reader.StyleId("text", next.Name);
            var props = Direct;
            if (id is not null && next != named)
            {
                // one character style at a time: what the outer one says becomes direct
                props = named is null ? Direct.Copy() : reader.Flatten(named);
                if (named is not null) props.Merge(Direct);
                // direct formatting would win over the new style, so what both set is set again
                props.MergeExisting(reader.Flatten(next!));
            }
            else
            {
                next = named;
                id = styleId;
            }
            if (style.Automatic)
            {
                props = props.Copy();
                props.Merge(reader.RunOf(style, size));
            }
            return _inside[style] = new Look(next, id, props, reader._styles.FontSize(style) is { } own && reader._styles.Get(style, TextGroup, "fo:font-size", withDefault: false) is { } said ? OdfUnits.Percent(said) is { } part ? part * size : own : size);
        }
    }

    private sealed record Change(string Kind, string Attributes, XElem? Deleted);

    private readonly Dictionary<string, Change> _changes = new(StringComparer.Ordinal);
    private readonly Dictionary<(OdfScope, string), Look> _paragraphLooks = [];
    private readonly Look _plain = new(null, null, WordProps.Run(), 12);

    private void ReadTrackedChanges(XElem body)
    {
        foreach (var region in body.Child("text:tracked-changes")?.ChildrenNamed("text:changed-region") ?? [])
        {
            if ((region["xml:id"] ?? region["text:id"]) is not { } id || region.Children.FirstOrDefault(c => c.Name is "text:insertion" or "text:deletion" or "text:format-change") is not { } change) continue;
            var info = change.Child("office:change-info");
            var date = OdfUnits.Date(info?.Child("dc:date")?.Text);
            var attributes = $"w:author=\"{A(info?.Child("dc:creator")?.Text is { Length: > 0 } who ? who : "?")}\"{(date is { } d ? $" w:date=\"{d.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture)}Z\"" : "")}";
            _changes[id] = new Change(change.Local, attributes, change.Name == "text:deletion" ? change : null);
            // that something was formatted is not carried on
            if (change.Name == "text:format-change") _losses.Add(LossKind.TrackedChanges);
        }
    }

    /// <summary>One flow of text of the docx: the body, a header, a note, a comment, a text box.</summary>
    private sealed partial class Story(OdtReader reader, string part, OdfScope scope, StoryPlace place, int depth = 0)
    {
        private const int MaxDepth = 40;

        private readonly StringBuilder _xml = new();
        private readonly OdfXml _source = scope == OdfScope.Content ? reader._document.Content : reader._document.StylesPart;

        // the last paragraph: where a section can end in it and where a field can
        private int _properties = -1, _end = -1;
        private bool _lastIsTable;

        private PageState? _page;
        private bool _hasContent;
        private string? _breakBefore;

        /// <summary>What waits for the start of the next paragraph: the beginning of a field, frames that hang on the page.</summary>
        private readonly List<Action> _waiting = [];

        /// <summary>Set while paragraphs of notes, comments… want something in front of their text.</summary>
        public string? FirstRun { get; set; }

        public string Part => part;
        public OdfScope Scope => scope;
        public StoryPlace Place => place;
        public int Depth => depth;
        public string Xml => _xml.ToString();
        public bool IsEmpty => _xml.Length == 0;

        private int _nesting;

        // ───────────── blocks ─────────────

        public void Blocks(XElem container, Item? item = null)
        {
            if (++_nesting + depth > MaxDepth) throw new InvalidDataException("The document is nested too deep.");
            foreach (var e in container.Children) Block(e, ref item);
            _nesting--;
        }

        private void Block(XElem e, ref Item? item)
        {
            switch (e.Name)
            {
                case "text:p" or "text:h":
                    Paragraph(e, item);
                    if (item is { } i) item = i with { Numbered = false };
                    break;
                case "text:list": List(e, item); break;
                case "text:numbered-paragraph": NumberedParagraph(e); break;
                case "table:table": Table(e); break;
                case "text:section": Section(e); break;
                case "text:table-of-content" or "text:illustration-index" or "text:table-index" or "text:object-index" or "text:user-index" or "text:alphabetical-index" or "text:bibliography": Index(e); break;
                case "text:index-title": Blocks(e); break;
                case "text:change-start" or "text:change-end": Revision(e); break;
                case "text:change": _waiting.Add(() => Revision(e)); break;
                case "office:annotation" or "text:bookmark" or "text:bookmark-start" or "text:bookmark-end":
                    _waiting.Add(() => Inline(e, reader._plain));
                    break;
                case "office:forms" when e.Children.Count > 0: reader.ReadForms(e); break;
                // on a page, not in the text: they hang on the next paragraph
                default:
                    if (OdfShapes.IsShape(e)) _waiting.Add(() => reader.Frame(this, e, reader._plain));
                    break;
            }
        }

        // ───────────── lists ─────────────

        private void List(XElem list, Item? outer)
        {
            if (++_nesting + depth > MaxDepth) throw new InvalidDataException("The document is nested too deep.");
            var name = list["text:style-name"];
            var level = outer is { } o ? Math.Min(o.Level + 1, 8) : 0;
            ListRun run;
            if (outer is { } inside && (name is null || reader._styles.FindList(name, scope) is not { } own || own == inside.Run.Style)) run = inside.Run;
            else
            {
                var style = reader._styles.FindList(name, scope) ?? StyleOfFirst(list) ?? Unnamed;
                run = reader.StartList(list, style);
            }
            foreach (var i in list.Children)
            {
                if (i.Name is not ("text:list-item" or "text:list-header")) continue;
                if (i.Name == "text:list-item" && i.Int("text:start-value") is >= 0 and var start) run.Num = reader.NewNum(run.Num.Definition, new Dictionary<int, int> { [level] = start });
                Item? item = new Item(run, level, i.Name == "text:list-item");
                foreach (var e in i.Children)
                {
                    if (e.Name == "text:list") List(e, item);
                    else Block(e, ref item);
                }
            }
            _nesting--;
        }

        private OdfListStyle? StyleOfFirst(XElem list) =>
            list.Descendants().FirstOrDefault(e => e.Name is "text:p" or "text:h") is { } p && reader._styles.Find("paragraph", p["text:style-name"], scope) is { } s
                ? reader._styles.Chain(s, withDefault: false).Select(x => x.ListStyle).FirstOrDefault(l => l is not null) is { Length: > 0 } name ? reader._styles.FindList(name, s.Scope) : null : null;

        private static OdfListStyle Unnamed => new() { Name = "", Element = XElem.Around("text:list-style"), Automatic = true };

        private void NumberedParagraph(XElem e)
        {
            var style = reader._styles.FindList(e["text:style-name"], scope);
            foreach (var p in e.Children)
                if (p.Name is "text:p" or "text:h") Paragraph(p, style is null ? null : new Item(reader.StartList(XElem.Around("text:list"), style), Math.Clamp((e.Int("text:level") ?? 1) - 1, 0, 8), true));
        }

        // ───────────── pages and sections ─────────────

        /// <summary>Called before each block of the body with the page style it asks for.</summary>
        private bool StartPage(OdfStyle? style, string group, bool breaks)
        {
            if (place != StoryPlace.Body || _inTable > 0) return false;
            var master = reader._styles.Chain(style, withDefault: false).Select(s => s.MasterPage).FirstOrDefault(m => m is not null);
            int? number = reader._styles.Get(style, group, "style:page-number", withDefault: false) is { } n && int.TryParse(n, out var from) ? from : null;
            if (string.IsNullOrEmpty(master))
            {
                if (_page is null)
                {
                    var (first, titled) = reader.MasterFor(null);
                    _page = new PageState(first, titled, null, number, true, false);
                    return true;
                }
                // a first page of another shape ends with an explicit break
                return false;
            }
            var (m, t) = reader.MasterFor(master);
            var next = new PageState(m, t, _page?.Columns, number, true, false);
            if (_page is not null && _hasContent) EndSection();
            _page = next;
            return true;
        }

        /// <summary>
        /// A break ends a first page whose text area is another than that of the pages after it (a title page without a header): then it is a section
        /// of its own. Only when its text is short enough for one page: a longer one has the other pages' area from the second page on.
        /// </summary>
        private bool LeaveFirstPage()
        {
            if (place != StoryPlace.Body || _inTable > 0 || !_hasContent || _page is not { First: { } first, Master: { } master } page || _letters > 2200 || reader.SameArea(first, master)) return false;
            _page = page with { Master = first, First = null };
            EndSection();
            _page = new PageState(master, null, page.Columns, null, true, false);
            return true;
        }

        /// <summary>Letters since the section began.</summary>
        private int _letters;

        private void EndSection()
        {
            _letters = 0;
            var xml = reader.SectionXml(_page!);
            if (_lastIsTable || _properties < 0)
                _xml.Append("<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"20\" w:lineRule=\"exact\"/><w:rPr><w:sz w:val=\"2\"/></w:rPr>").Append(xml).Append("</w:pPr></w:p>");
            else
            {
                _xml.Insert(_properties, _bareProperties ? $"<w:pPr>{xml}</w:pPr>" : xml);
            }
            (_properties, _end, _lastIsTable, _hasContent) = (-1, -1, false, false);
        }

        private bool _bareProperties;

        private void Section(XElem e)
        {
            var style = reader._styles.Find("section", e["text:style-name"], scope);
            if (e["text:display"] == "none") return; // hidden: programs show nothing of it
            var columns = style is null ? null : reader._styles.GetChild(style, "style:section-properties", "style:columns");
            if (ColumnCount(columns) < 2) columns = null;
            if (place != StoryPlace.Body || _inTable > 0 || columns is null)
            {
                Blocks(e);
                return;
            }
            var outer = _page?.Columns;
            ChangeColumns(columns, e);
            Blocks(e);
            _after = outer;
            _columnsEnd = true;
        }

        // the columns after a section end only when something follows: at the end of the text there is nothing to go back to
        private bool _columnsEnd;
        private XElem? _after;

        private void ChangeColumns(XElem? columns, XElem? section)
        {
            _columnsEnd = false;
            if (_page is null)
            {
                // the page style is that of the first paragraph
                var first = section?.Descendants().FirstOrDefault(x => x.Name is "text:p" or "text:h" or "table:table");
                var style = reader._styles.Find(first?.Name == "table:table" ? "table" : "paragraph", first?[first.Name == "table:table" ? "table:style-name" : "text:style-name"], scope);
                StartPage(style, first?.Name == "table:table" ? "style:table-properties" : ParaGroup, false);
            }
            if (ReferenceEquals(_page!.Columns, columns)) return;
            if (_hasContent)
            {
                EndSection();
                _page = _page with { Columns = columns, NewPage = false, NumberFrom = null, First = null };
            }
            else _page = _page with { Columns = columns };
        }

        /// <summary>Ends the text and gives the last section of the body.</summary>
        public string Finish()
        {
            if (_waiting.Count > 0 || _lastIsTable || _xml.Length == 0) Paragraph(XElem.Around("text:p"), null);
            if (place != StoryPlace.Body) return "";
            _page ??= new PageState(reader.MasterFor(null).Master, reader.MasterFor(null).First, null, null, true, false);
            return reader.SectionXml(_page);
        }

        // ───────────── indexes ─────────────

        private void Index(XElem e)
        {
            var source = e.Children.FirstOrDefault(c => c.Name.EndsWith("-source", StringComparison.Ordinal));
            var body = e.Child("text:index-body");
            if (body is null) return;
            foreach (var t in body.ChildrenNamed("text:index-title")) Blocks(t);
            var levels = Math.Clamp(source?.Int("text:outline-level") ?? 3, 1, 9);
            var links = body.Descendants().Any(d => d.Name == "text:a") ? " \\h" : "";
            var instruction = e.Name switch
            {
                "text:table-of-content" => $" TOC{(source?.Bool("text:use-outline-level") == false ? "" : $" \\o \"1-{levels}\"")}{SourceStyles(source)}{links} \\z \\u ",
                "text:illustration-index" => $" TOC{links} \\z \\c \"{source?["text:caption-sequence-name"] ?? (reader._options.Polish ? "Rysunek" : "Figure")}\" ",
                "text:table-index" => $" TOC{links} \\z \\c \"{source?["text:caption-sequence-name"] ?? (reader._options.Polish ? "Tabela" : "Table")}\" ",
                "text:alphabetical-index" => $" INDEX \\e \"\t\" \\c \"{ColumnCount(reader._styles.GetChild(reader._styles.Find("section", e["text:style-name"], scope), "style:section-properties", "style:columns"))}\" ",
                _ => null,
            };
            var inside = body.Children.Where(c => c.Name != "text:index-title").ToList();
            if (inside.Count == 0) return;
            if (instruction is null)
            {
                // a list of books or one of the user's own: its text stays, nothing brings it up to date
                reader._losses.Add(e.Name == "text:bibliography" ? LossKind.Bibliography : LossKind.IndexAndContents);
                Blocks(XElem.Around("text:section", [.. inside]));
                return;
            }
            _waiting.Add(() =>
            {
                CloseRun();
                _text.Append(FieldStart(instruction, ""));
            });
            Blocks(XElem.Around("text:section", [.. inside]));
            if (_end < 0) Paragraph(XElem.Around("text:p"), null);
            _xml.Insert(_end, FieldEnd);
            _end += FieldEnd.Length;
        }

        private string SourceStyles(XElem? source)
        {
            if (source?.Bool("text:use-index-source-styles") != true) return "";
            var list = source.ChildrenNamed("text:index-source-styles").SelectMany(s => s.ChildrenNamed("text:index-source-style").Select(x => reader._styleIds.TryGetValue(("paragraph", x["text:style-name"] ?? ""), out var known) ? $"{known.Name};{s.Int("text:outline-level") ?? 1}" : null)).OfType<string>();
            return string.Join(';', list) is { Length: > 0 } all ? $" \\t \"{all}\"" : "";
        }

        // ───────────── paragraphs ─────────────

        private StringBuilder _text = new();
        private string? _open;       // the formatting of the run being written, null = none is open
        private bool _afterBlank;    // blanks after a blank do not count
        private Look _look = null!;
        private Change? _inserted;
        private bool _deleting;
        private Change? _deletion;
        private bool _markDeleted;

        private void Paragraph(XElem e, Item? item)
        {
            var style = reader._styles.Find("paragraph", e["text:style-name"], scope);
            var named = reader._styles.NamedOf(style);
            if (_columnsEnd) ChangeColumns(_after, null);
            var breaks = StartPage(style, ParaGroup, true);

            var props = style is { Automatic: true } ? reader.ParaOf(style).Copy() : WordProps.Para();
            if (reader.StyleId("paragraph", named?.Name) is { } id) props.Raw("pStyle", $"<w:pStyle w:val=\"{A(id)}\"/>");
            // a break is part of the new section, and before the first paragraph there is nothing to break from
            var asked = reader._styles.Get(style, ParaGroup, "fo:break-before", withDefault: false);
            if (!breaks && (asked == "page" || _breakBefore == "page")) breaks = LeaveFirstPage();
            if (breaks || !_hasContent && place == StoryPlace.Body && _inTable == 0) props.Remove("pageBreakBefore");
            if (breaks && asked is "page" && !props.Has("pageBreakBefore") && named is not null && reader._styles.Get(named, ParaGroup, "fo:break-before", withDefault: false) == "page") props.OnOff("pageBreakBefore", false);
            if (_breakBefore == "page" && !breaks) props.OnOff("pageBreakBefore", true);
            var column = asked == "column" || _breakBefore == "column";
            _breakBefore = null;

            Numbering(props, e, style, named, item);
            if (e.Name == "text:h" && e.Int("text:outline-level") is >= 1 and <= 9 and var level && reader._styles.Chain(named, withDefault: false).Select(s => s.Element.Int("style:default-outline-level")).FirstOrDefault(l => l is not null) != level) props.Val("outlineLvl", level - 1);

            _look = LookOf(style);
            _text.Clear();
            _textEnd = -1;
            _currentLetters = 60;
            _open = null;
            _afterBlank = true;
            if (column) _text.Append("<w:r><w:br w:type=\"column\"/></w:r>");
            if (FirstRun is { } first)
            {
                _text.Append(first);
                FirstRun = null;
            }
            var cap = reader._styles.GetChild(style, ParaGroup, "style:drop-cap");
            _dropCap = cap?.Int("style:lines") is >= 2 and <= 10 and var rows && _inTable == 0 ? new DropCap(rows, cap["style:length"] == "word" ? 0 : Math.Clamp(cap.Int("style:length") ?? 1, 1, 9), OdfUnits.Twips(cap["style:distance"]) ?? 0, reader._styles.Find("text", cap["style:style-name"], scope)) : null;
            _current = props;
            _currentStyle = style;
            _paragraph = e.End > 0 ? e : null;
            if (_waiting.Count > 0)
            {
                var all = _waiting.ToArray();
                _waiting.Clear();
                foreach (var w in all) w();
            }
            foreach (var name in reader.MarksAt(e, starts: true)) Mark(name, true);
            Content(e, _look);
            CloseRun();
            BeginCaptionText();
            foreach (var name in reader.MarksAt(e, starts: false)) Mark(name, false);
            EndParagraph();
            _breakBefore = reader._styles.Get(style, ParaGroup, "fo:break-after", withDefault: false) is { } after and ("page" or "column") ? after : null;
        }

        /// <summary>"left", "center", "right", "both" as the paragraph being read ends up with.</summary>
        public string Alignment => reader._styles.Get(_currentStyle, ParaGroup, "fo:text-align") switch { "center" => "center", "end" or "right" => "right", _ => "left" };

        /// <summary>Is there nothing in the paragraph but this frame?</summary>
        public bool IsAlone(XElem frame) => _paragraph is { } p && p.Children.All(c => c == frame || c.Name is "text:soft-page-break" or "text:bookmark" or "text:bookmark-start" or "text:bookmark-end" || c.Name == "text:span" && c.Children.All(x => x == frame) && c.Children.Count == 1)
            && _source.Nodes(p).Concat(p.Children.Where(c => c != frame).SelectMany(_source.Nodes)).All(n => string.IsNullOrWhiteSpace(n.Text));

        private XElem? _paragraph;
        private WordProps _current = null!;
        private OdfStyle? _currentStyle;

        /// <summary>Writes what has been collected as a paragraph. Deleted paragraph marks make several of one paragraph of the file.</summary>
        private void EndParagraph()
        {
            var props = _current;
            var mark = _look.Xml.Length > 0 ? _look.Xml[7..^8] : "";
            if (_markDeleted) mark = $"<w:del w:id=\"{++reader._ids}\" {_deletion!.Attributes}/>" + mark;
            else if (_inserted is not null) mark = $"<w:ins w:id=\"{++reader._ids}\" {_inserted.Attributes}/>" + mark;
            if (mark.Length > 0) props.Raw("rPr", $"<w:rPr>{mark}</w:rPr>");
            var inside = props.ToString();
            _xml.Append("<w:p>");
            if (inside.Length > 0) _xml.Append("<w:pPr>").Append(inside);
            _properties = _xml.Length;
            _bareProperties = inside.Length == 0;
            if (inside.Length > 0) _xml.Append("</w:pPr>");
            _xml.Append(_text);
            _end = _xml.Length;
            _xml.Append("</w:p>");
            _lastIsTable = false;
            _hasContent = true;
            _letters += _currentLetters;
        }

        private int _currentLetters;

        /// <summary>What all letters of this text have, below their styles.</summary>
        public WordProps? Letter { get; set; }

        private Look LookOf(OdfStyle? style)
        {
            if (Letter is not null)
            {
                var props = Letter.Copy();
                if (style is { Automatic: true }) props.Merge(reader.RunOf(style));
                props.Merge(Letter);
                return new Look(null, null, props, 12);
            }
            if (style is null) return reader._plain;
            var key = (style.Scope, style.Automatic ? style.Name : "!" + style.Name);
            if (reader._paragraphLooks.TryGetValue(key, out var look)) return look;
            return reader._paragraphLooks[key] = new Look(null, null, style.Automatic ? reader.RunOf(style) : WordProps.Run(), reader._styles.FontSize(style) ?? 12);
        }

        private void Numbering(WordProps props, XElem e, OdfStyle? style, OdfStyle? named, Item? item)
        {
            if (item is not { } i)
            {
                if (e.Bool("text:is-list-header") == true || e.Name == "text:p" && reader.IsNumberedByStyle(style)) props.Raw("numPr", "<w:numPr><w:numId w:val=\"0\"/></w:numPr>");
                return;
            }
            var level = i.Run.Style.Levels[i.Level + 1];
            if (i.Numbered && e.Bool("text:is-list-header") != true) props.Raw("numPr", NumPr(i.Run.Num, i.Level));
            else
            {
                if (reader.IsNumberedByStyle(style)) props.Raw("numPr", "<w:numPr><w:numId w:val=\"0\"/></w:numPr>");
                if (level is { IsLabelAlignment: true })
                {
                    if (props.Get("ind", "left") is null) props.Set("ind", "left", (long)Math.Round(level.IndentLeft * 20));
                    if (props.Get("ind", "firstLine") is null && props.Get("ind", "hanging") is null) props.Set("ind", "firstLine", 0);
                }
            }
            if (level is not { IsLabelAlignment: false }) return;
            // the older way of counting: the indents of the paragraph and of its list add up
            var own = OdfUnits.Points(reader._styles.GetSide(style, ParaGroup, "fo:margin", "left")) ?? 0;
            var first = OdfUnits.Points(reader._styles.Get(style, ParaGroup, "fo:text-indent")) ?? 0;
            if (own == 0 && first == 0 && i.Numbered && props.Get("ind", "left") is null) return;
            props.Remove("ind");
            if (OdfUnits.Twips(reader._styles.GetSide(style, ParaGroup, "fo:margin", "right")) is { } right) props.Set("ind", "right", right);
            props.Set("ind", "left", (long)Math.Round((own + level.IndentLeft) * 20));
            OdtProps.First(props, (int)Math.Round((i.Numbered ? first + level.IndentFirst : 0) * 20));
        }

        // ───────────── runs ─────────────

        private void OpenRun(Look look)
        {
            if (_open == look.Xml) return;
            CloseRun();
            if (_deleting) _text.Append($"<w:del w:id=\"{++reader._ids}\" {_deletion!.Attributes}>");
            else if (_inserted is not null) _text.Append($"<w:ins w:id=\"{++reader._ids}\" {_inserted.Attributes}>");
            _text.Append("<w:r>").Append(look.Xml);
            _open = look.Xml;
        }

        public void CloseRun()
        {
            if (_open is null) return;
            _text.Append("</w:r>");
            if (_deleting) _text.Append("</w:del>");
            else if (_inserted is not null) _text.Append("</w:ins>");
            _open = null;
        }

        /// <summary>Something that stands in a run like a letter.</summary>
        public void InRun(string xml, Look look)
        {
            OpenRun(look);
            _text.Append(xml);
            _afterBlank = false;
        }

        /// <summary>Something that stands beside runs.</summary>
        public void BesideRuns(string xml)
        {
            CloseRun();
            _text.Append(xml);
        }

        /// <summary>A blank behind a frame counts, whatever stood before it.</summary>
        public void AfterFrame() => _afterBlank = false;

        /// <summary>Where the text last written ends.</summary>
        private int _textEnd = -1;

        private void Letters(ReadOnlySpan<char> text, Look look)
        {
            if (text.Length == 0) return;
            OpenRun(look);
            var tag = _deleting ? "delText" : "t";
            var from = 0;
            for (var i = 0; i <= text.Length; i++)
            {
                if (i < text.Length && text[i] is not ('\u00AD' or '\u2011')) continue;
                if (i > from)
                {
                    // text follows text: one element
                    if (_textEnd == _text.Length) _text.Length -= tag.Length + 5;
                    else _text.Append($"<w:{tag} xml:space=\"preserve\">");
                    _text.Append(XmlText.Content(text[from..i].ToString())).Append($"</w:{tag}>");
                    _textEnd = _text.Length;
                }
                if (i < text.Length) _text.Append(text[i] == '\u00AD' ? "<w:softHyphen/>" : "<w:noBreakHyphen/>");
                from = i + 1;
            }
        }

        private void Content(XElem e, Look look)
        {
            if (++_nesting + depth > MaxDepth * 4) throw new InvalidDataException("The document is nested too deep.");
            // an element made here has no place in the source
            if (e.End > 0)
                foreach (var n in _source.Nodes(e))
                {
                    if (n.Text is null)
                    {
                        Inline(n.Element!, look);
                        continue;
                    }
                    var text = OdfXml.Collapse(n.Text, _afterBlank);
                    if (text.Length == 0) continue;
                    _afterBlank = text[^1] == ' ';
                    _currentLetters += text.Length;
                    if (_dropCap is not null && !_deleting) text = TakeCapital(text, look);
                    if (_captionText is not null)
                    {
                        // "Table 2: Second": what separates the number from the text belongs to neither
                        var words = text.AsSpan().TrimStart(" .:");
                        Letters(text.AsSpan(0, text.Length - words.Length), look);
                        if (words.Length == 0) continue;
                        BeginCaptionText();
                        Letters(words, look);
                        continue;
                    }
                    Letters(text, look);
                }
            _nesting--;
        }

        /// <summary>The mark over the text of a caption that begins with the next word; null = none is waiting.</summary>
        private string? _captionText;

        private void BeginCaptionText()
        {
            if (_captionText is not { } mark) return;
            _captionText = null;
            Mark(mark, true);
        }

        private void Inline(XElem e, Look look)
        {
            if (e.Name is not ("text:span" or "text:s" or "text:tab")) BeginCaptionText();
            switch (e.Name)
            {
                case "text:span": Content(e, look.With(reader, reader._styles.Find("text", e["text:style-name"], scope))); break;
                case "text:s": Letters(new string(' ', Math.Clamp(e.Int("text:c") ?? 1, 0, 1000)), look); _afterBlank = false; break;
                case "text:tab": InRun("<w:tab/>", look); break;
                case "text:line-break": InRun("<w:br/>", look); break;
                case "text:soft-page-break": break;
                case "text:a": Link(e, look); break;
                case "text:bookmark": Mark(e["text:name"], null, both: true); break;
                case "text:bookmark-start": Mark(e["text:name"], true); break;
                case "text:bookmark-end": Mark(e["text:name"], false); break;
                case "text:reference-mark": Mark("ref:" + e["text:name"], null, both: true); break;
                case "text:reference-mark-start": Mark("ref:" + e["text:name"], true); break;
                case "text:reference-mark-end": Mark("ref:" + e["text:name"], false); break;
                case "text:note": Note(e, look); break;
                case "office:annotation": Comment(e, look); break;
                case "office:annotation-end": CommentEnd(e["office:name"], look); break;
                case "text:change-start" or "text:change-end" or "text:change": Revision(e); break;
                case "text:ruby": Ruby(e, look); break;
                case "text:meta": Content(e, look); break;
                case "text:number": break; // the number of a list written out for programs that do not count
                case "text:toc-mark" or "text:toc-mark-start" or "text:alphabetical-index-mark" or "text:alphabetical-index-mark-start" or "text:user-index-mark" or "text:user-index-mark-start": IndexMark(e); break;
                case "text:toc-mark-end" or "text:alphabetical-index-mark-end" or "text:user-index-mark-end" or "office:event-listeners": break;
                case "loext:content-control": Control(e, look); break;
                default:
                    if (OdfShapes.IsShape(e))
                    {
                        reader.Frame(this, e, look);
                        AfterFrame();
                    }
                    else if (e.Prefix is "field" or "loext" || e.Name.StartsWith("text:", StringComparison.Ordinal) || e.Name == "presentation:date-time") Field(e, look);
                    break;
            }
        }

        private void Link(XElem e, Look look)
        {
            var href = e["xlink:href"] ?? "";
            var inside = look.With(reader, reader._styles.Find("text", e["text:style-name"], scope));
            string? attributes = null;
            if (href.StartsWith('#'))
            {
                if (reader.LinkTarget(href[1..]) is { } target) attributes = $"w:anchor=\"{A(target)}\"";
            }
            else if (href.Length > 0) attributes = $"r:id=\"{reader._package.AddRel(part, "hyperlink", href, external: true)}\"";
            CloseRun();
            // links do not stand in one another
            if (attributes is null || _inLink)
            {
                Content(e, inside);
                return;
            }
            _inLink = true;
            _text.Append($"<w:hyperlink {attributes}{(e["office:title"] is { Length: > 0 } tip ? $" w:tooltip=\"{A(tip)}\"" : "")}{(e["office:target-frame-name"] is { Length: > 0 } frame ? $" w:tgtFrame=\"{A(frame)}\"" : "")} w:history=\"1\">");
            Content(e, inside);
            CloseRun();
            _text.Append("</w:hyperlink>");
            _inLink = false;
        }

        private bool _inLink;

        private void Mark(string? name, bool? start, bool both = false)
        {
            if (name is null) return;
            CloseRun();
            if (both || start == true) _text.Append(reader.BookmarkStart(name));
            if (both || start == false) _text.Append(reader.BookmarkEnd(name));
        }

        private void Ruby(XElem e, Look look)
        {
            if (e.Child("text:ruby-base") is not { } below) return;
            var above = e.Child("text:ruby-text");
            var size = (int)Math.Round((reader._styles.FontSize(_currentStyle) ?? 12) * 2);
            string Run(XElem x, bool small) => $"<w:r>{(small ? $"<w:rPr><w:sz w:val=\"{size / 2}\"/></w:rPr>" : look.Xml)}<w:t xml:space=\"preserve\">{XmlText.Content(_source.PlainText(x))}</w:t></w:r>";
            InRun($"<w:ruby><w:rubyPr><w:rubyAlign w:val=\"center\"/><w:hps w:val=\"{size / 2}\"/><w:hpsRaise w:val=\"{size - 2}\"/><w:hpsBaseText w:val=\"{size}\"/><w:lid w:val=\"ja-JP\"/></w:rubyPr><w:rt>{(above is null ? "" : Run(above, true))}</w:rt><w:rubyBase>{Run(below, false)}</w:rubyBase></w:ruby>", look);
        }

        // ───────────── tracked changes ─────────────

        private void Revision(XElem e)
        {
            if (e["text:change-id"] is not { } id || !reader._changes.TryGetValue(id, out var change)) return;
            if (e.Name == "text:change-end")
            {
                CloseRun();
                if (change.Kind == "insertion") _inserted = null;
                return;
            }
            if (e.Name == "text:change-start")
            {
                CloseRun();
                if (change.Kind == "insertion") _inserted = change;
                return;
            }
            if (change.Deleted is not { } deleted || _deleting) return;
            CloseRun();
            var inserted = _inserted;
            (_deleting, _deletion, _inserted) = (true, change, null);
            var first = true;
            foreach (var p in deleted.Descendants().Where(d => d.Name is "text:p" or "text:h").ToList())
            {
                if (!first)
                {
                    // the end of this paragraph was deleted: Word keeps both and marks the end between them
                    CloseRun();
                    _markDeleted = true;
                    var props = _current;
                    _current = props.Copy();
                    EndParagraph();
                    _markDeleted = false;
                    _current = props;
                    _current.Remove("numPr");
                    _text.Clear();
                    _textEnd = -1;
                }
                first = false;
                var blank = _afterBlank;
                _afterBlank = true;
                Content(p, LookOf(reader._styles.Find("paragraph", p["text:style-name"], scope)) is { Xml.Length: > 0 } own ? own : _look);
                _afterBlank = blank;
            }
            CloseRun();
            (_deleting, _deletion, _inserted) = (false, null, inserted);
        }

        // ───────────── first letters ─────────────

        private sealed record DropCap(int Lines, int Length, int Distance, OdfStyle? Style);

        private DropCap? _dropCap;

        /// <summary>The first letters of a paragraph as the frame Word has for them, a paragraph of its own; gives what is left of the text.</summary>
        private string TakeCapital(string text, Look look)
        {
            var cap = _dropCap!;
            _dropCap = null;
            var length = cap.Length > 0 ? Math.Min(cap.Length, text.Length) : text.IndexOf(' ') is > 0 and var word ? word : text.Length;
            var size = reader._styles.FontSize(_currentStyle) ?? 12;
            var height = OdfUnits.Percent(reader._styles.Get(_currentStyle, ParaGroup, "fo:line-height")) ?? 1;
            var font = reader._styles.FindFont(reader._styles.Get(_currentStyle, TextGroup, "style:font-name"))?.Family;
            // height of a line and of capitals as parts of the size
            var (line, capital) = font switch { "Calibri" => (1.22, 0.634), "Cambria" => (1.17, 0.667), "Aptos" => (1.28, 0.66), "Verdana" => (1.215, 0.727), "Segoe UI" => (1.33, 0.7), "Arial" or "Liberation Sans" => (1.15, 0.716), _ => (1.15, 0.662) };
            var pitch = size * line * height;
            var letters = ((cap.Lines - 1) * pitch + capital * size) / capital;
            // where Word puts the base line of a line of exact height, and where that of the last of these lines is
            var lower = 0.79 * cap.Lines * pitch - (cap.Lines - 1 + 0.685) * pitch;
            var run = look.With(reader, cap.Style).Direct.Copy();
            run.Val("position", (long)Math.Round(lower * 2));
            run.Val("sz", (long)Math.Round(letters * 2));
            var props = WordProps.Para();
            if (_current.ToString().Contains("<w:pStyle", StringComparison.Ordinal) && reader.StyleId("paragraph", reader._styles.NamedOf(_currentStyle)?.Name) is { } id) props.Raw("pStyle", $"<w:pStyle w:val=\"{A(id)}\"/>");
            props.OnOff("keepNext", true);
            props.Raw("framePr", $"<w:framePr w:dropCap=\"drop\" w:lines=\"{cap.Lines}\"{(cap.Distance > 0 ? $" w:hSpace=\"{cap.Distance}\"" : "")} w:wrap=\"around\" w:vAnchor=\"text\" w:hAnchor=\"text\"/>");
            props.Set("spacing", "before", 0);
            props.Set("spacing", "after", 0);
            props.Set("spacing", "line", (long)Math.Round(cap.Lines * pitch * 20));
            props.Set("spacing", "lineRule", "exact");
            props.Set("ind", "firstLine", 0);
            props.Val("textAlignment", "baseline");
            _xml.Append("<w:p><w:pPr>").Append(props).Append("<w:rPr>").Append(run).Append("</w:rPr></w:pPr><w:r><w:rPr>").Append(run).Append("</w:rPr><w:t xml:space=\"preserve\">").Append(XmlText.Content(text[..length])).Append("</w:t></w:r></w:p>");
            return text[length..];
        }
    }
}
