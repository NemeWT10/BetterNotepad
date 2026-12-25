using System.Globalization;
using System.Text;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;
using static BetterNotepad.OpenDocument.Common.OdfUnits;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtWriter
{
    private readonly StringBuilder _regions = new();
    private readonly HashSet<string> _sequences = new(StringComparer.Ordinal);
    private readonly HashSet<string> _tableNames = new(StringComparer.Ordinal);
    private int _ids;

    /// <summary>One flow of text of the file: the body, a header, a note, a cell, a text box.</summary>
    private sealed partial class Flow(OdtWriter writer, string part, OdfAutoStyles auto, StoryPlace place, TableContext? table = null, int depth = 0)
    {
        private readonly StringBuilder _xml = new();

        public string Xml => _xml.ToString();
        public string Part => part;
        public OdfAutoStyles Auto => auto;
        public StoryPlace Place => place;
        public int Depth => depth;
        public OdtWriter Writer => writer;

        /// <summary>What the table around gives its paragraphs, null outside of one or when that is nothing.</summary>
        public TableContext? Table => table;

        private StyleSheet Styles => writer._document.Styles;

        // ───────────── sections ─────────────

        /// <summary>The page style the next paragraph or table asks for, with the number its page gets; and a break without one.</summary>
        private string? _master, _break;
        private int? _pageNumber;
        private bool _inSection, _goesOn;

        /// <summary>The whole body with its sections.</summary>
        public void Body()
        {
            var sections = writer.Sections();
            var blocks = writer._document.Body.Blocks;
            var from = 0;
            SectionProps? page = null;
            for (var i = 0; i < sections.Count; i++)
            {
                var to = from;
                while (to < blocks.Length && blocks[to] is not Paragraph { Section: not null }) to++;
                if (to < blocks.Length) to++;
                var s = sections[i];
                var newPage = page is null || s.Start != SectionStart.Continuous || s.PageWidth != page.PageWidth || s.PageHeight != page.PageHeight;
                if (s.Start == SectionStart.NextColumn && page is not null && s.Columns > 1 && page.Columns == s.Columns) (newPage, _break) = (false, "column");
                if (newPage)
                {
                    var name = writer.MasterFor(s);
                    if (page is not null || s.PageNumberStart is not null) (_master, _pageNumber) = (name, s.PageNumberStart);
                    if (page is not null && s.Start is SectionStart.EvenPage or SectionStart.OddPage) _break = s.Start == SectionStart.EvenPage ? "even-page" : "odd-page";
                    page = s;
                }
                var columns = s.Columns > 1 || s.ColumnSizes is { Count: > 1 };
                double left = (s.MarginLeft + s.Gutter - page!.MarginLeft - page.Gutter) / 20.0, right = (s.MarginRight - page.MarginRight) / 20.0;
                var margins = !newPage && (Math.Abs(left) > 0.5 || Math.Abs(right) > 0.5);
                _inSection = columns || margins;
                if (_inSection)
                {
                    // Word spreads the text evenly only where the same page goes on below
                    var balanced = i + 1 < sections.Count && sections[i + 1].Start == SectionStart.Continuous;
                    var style = auto.Style("section", "Sect", $"<style:section-properties{(margins ? $" fo:margin-left=\"{Pt(left)}\" fo:margin-right=\"{Pt(right)}\"" : "")} text:dont-balance-text-columns=\"{(balanced ? "false" : "true")}\" style:editable=\"false\">{(columns ? writer.ColumnsXml(s) : "<style:columns fo:column-count=\"1\" fo:column-gap=\"0pt\"/>")}</style:section-properties>");
                    _xml.Append($"<text:section text:style-name=\"{style}\" text:name=\"Section{i + 1}\">");
                }
                var before = _xml.Length;
                _goesOn = i + 1 < sections.Count && sections[i + 1].Start == SectionStart.Continuous;
                Blocks(blocks.AsSpan(from, to - from).ToArray());
                CloseLists();
                if (_xml.Length == before) Empty();
                if (_inSection) _xml.Append("</text:section>");
                from = to;
            }
            Finish();
        }

        private void Empty() => _xml.Append($"<text:p text:style-name=\"{A(StyleName(ParaProps.Empty, Styles.Resolve(ParaProps.Empty, table), RunProps.Empty, null, "", ""))}\"/>");

        public void Finish()
        {
            CloseLists();
            // the last paragraph of a cell or note has no end to delete: that mark belongs to a deleted row
            if (_deleted is [.., ""])
            {
                _deleted.RemoveAt(_deleted.Count - 1);
                if (_deleted is [""]) _deleted = null;
                writer._losses.Add(LossKind.TrackedChanges);
            }
            if (_carried is not null) EndCarried();
            // an insertion that goes on to the very end closes in the last paragraph
            if (_inserting is { } open)
            {
                var end = $"<text:change-end text:change-id=\"{open.Id}\"/>";
                var tail = _xml.Length < 9 ? "" : _xml.ToString(_xml.Length - 9, 9);
                _xml.Insert(tail is "</text:p>" or "</text:h>" ? _xml.Length - 9 : _xml.Length, end);
                (_inserting, _insertEnds) = (null, false);
            }
            if (_pending.Length > 0 || _break is "page" && place == StoryPlace.Body) Empty();
            _pending.Clear();
        }

        // ───────────── blocks ─────────────

        /// <summary>What stands between blocks and has to go into the next paragraph: bookmarks, ends of comments.</summary>
        private readonly StringBuilder _pending = new();

        public void Blocks(IReadOnlyList<Block> blocks)
        {
            if (depth > 30) throw new InvalidDataException("The document is nested too deep.");
            for (var i = 0; i < blocks.Count; i++)
            {
                switch (blocks[i])
                {
                    case MarkerBlock m: Marker(m); break;
                    case Table t:
                        CloseLists();
                        WriteTable(t);
                        break;
                    case Paragraph p when IsFiller(p): break;
                    // an empty paragraph that only ends its section takes no room where the page goes on
                    case Paragraph { Section: not null, Text.Length: 0 } p when i > 0 && _goesOn && p.Marks.All(m => m.Mark.Kind == MarkKind.FieldEnd && _indexFields.Contains(m.Mark.Id)) && p.Props.PageBreakBefore != true && _carried is null: break;
                    case Paragraph p:
                        if (IndexFrom(blocks, i) is { } end)
                        {
                            i = Index(blocks, i, end);
                            break;
                        }
                        if (p.Props.Frame is { DropCap: "drop" or "margin" } cap && p.Text.Length > 0 && i + 1 < blocks.Count && blocks[i + 1] is Paragraph)
                        {
                            _cap = (p, cap);
                            break;
                        }
                        if (p.Props.Frame is { DropCap: null or "none" } frame && place == StoryPlace.Body)
                        {
                            var same = new List<Block>();
                            while (i < blocks.Count && blocks[i] is Paragraph { Props.Frame: { } f } q && f == frame) { same.Add(WithoutFrame(q)); i++; }
                            i--;
                            CloseLists();
                            Framed(same, frame);
                            break;
                        }
                        WriteParagraph(p);
                        break;
                }
            }
        }

        private static Paragraph WithoutFrame(Paragraph p) => new() { Text = p.Text, Runs = p.Runs, Objects = p.Objects, Marks = p.Marks, Props = p.Props with { Frame = null }, MarkProps = p.MarkProps, Section = p.Section };

        /// <summary>The hair's breadth of a paragraph that parts two tables or ends a section behind one: OpenDocument needs none.</summary>
        private static bool IsFiller(Paragraph p) => p is { Text.Length: 0, Marks.Length: 0, Props: { Line: <= 20, LineRule: LineRule.Exact, SpaceBefore: 0, SpaceAfter: 0 }, MarkProps.Size: <= 2 };

        private void Marker(MarkerBlock m)
        {
            switch (m.Kind)
            {
                case "bookmarkStart" when m.Name is not (null or "_GoBack"): _pending.Append(writer.BookmarkStart(m.Id, m.Name)); break;
                case "bookmarkEnd": _pending.Append(writer.BookmarkEnd(m.Id)); break;
                case "commentRangeStart": _pending.Append(CommentStart(m.Id)); break;
                case "commentRangeEnd": _pending.Append(CommentEnd(m.Id)); break;
                case "sdt" when !m.IsEnd && (m.Raw.Contains("<w14:checkbox", StringComparison.Ordinal) || m.Raw.Contains("<w:dropDownList", StringComparison.Ordinal) || m.Raw.Contains("<w:comboBox", StringComparison.Ordinal) || m.Raw.Contains("<w:date", StringComparison.Ordinal)):
                    writer._losses.Add(LossKind.FormControls);
                    break;
                case "altChunk": writer._losses.Add(LossKind.EmbeddedObjects); break;
                case "del" or "moveFrom": writer._losses.Add(LossKind.TrackedChanges); break;
            }
        }

        // ───────────── lists ─────────────

        private string? _list;
        private int _open;

        private void CloseLists()
        {
            for (; _open > 0; _open--) _xml.Append("</text:list-item></text:list>");
            _list = null;
        }

        /// <summary>Opens and closes lists so that the next paragraph is an item of its level.</summary>
        private void Item(int numId, int level)
        {
            var numbering = writer._document.Numbering;
            var name = writer.ListName(numId, auto == writer._shared);
            var state = writer.StateOf(writer.KeyOf(numId));
            var starts = numbering.Lists[numId].StartOverrides;
            var first = state.Begun.Add(numId);
            // a new count of all levels is a list of its own; one level that gets a number stays in its list
            var anew = first && state.Last is not null && (starts.Count > 1 && starts.ContainsKey(0) && level == 0);
            var from = first && !anew && starts.TryGetValue(level, out var s) ? s : first && anew && starts[0] != (numbering.Level(numId, 0)?.Start ?? 1) ? starts[0] : (int?)null;
            if (_list != name || anew) CloseLists();
            var start = from is null ? "" : $" text:start-value=\"{Math.Max(0, from.Value)}\"";
            if (_open == 0)
            {
                var id = "list" + N(++writer._ids);
                var goesOn = state.Last is not null && !anew;
                _xml.Append($"<text:list xml:id=\"{id}\"{(!goesOn ? "" : writer._lastList == state.Last ? " text:continue-numbering=\"true\"" : $" text:continue-list=\"{state.Last}\"")} text:style-name=\"{A(name)}\">");
                (state.Last, writer._lastList, _list, _open) = (id, id, name, 1);
                while (_open <= level)
                {
                    _xml.Append("<text:list-item><text:list>");
                    _open++;
                }
                _xml.Append($"<text:list-item{start}>");
                return;
            }
            if (level + 1 > _open)
            {
                while (_open <= level)
                {
                    _xml.Append(_open < level ? "<text:list><text:list-item>" : $"<text:list><text:list-item{start}>");
                    _open++;
                }
                return;
            }
            for (; _open > level + 1; _open--) _xml.Append("</text:list-item></text:list>");
            _xml.Append($"</text:list-item><text:list-item{start}>");
        }

        // ───────────── paragraphs ─────────────

        private (Paragraph Letters, FrameProps Frame)? _cap;

        /// <summary>A paragraph whose end is deleted goes on in the next one.</summary>
        private (string Element, string Attributes, string Content)? _carried;

        private void WriteParagraph(Paragraph p)
        {
            var f = Styles.Resolve(p.Props, table);
            var named = Styles.Get(f.StyleId);
            var heading = f.OutlineLevel < 9;
            var outlined = heading && named is not null && writer._outlineStyles.Contains(named.Id) && f.NumId > 0 && f.NumId == Styles.Resolve(ParaProps.Empty with { Style = named.Id }).NumId && f.NumLevel == f.OutlineLevel;
            var numbered = f.NumId > 0 && !outlined && _carried is null;
            if (p.Props.Extra?.Contains("<w:pPrChange", StringComparison.Ordinal) == true) writer._losses.Add(LossKind.TrackedChanges);

            var direct = p.Props;
            // the part of the table's style
            if (table is not null) direct = OdtLook.Difference(Styles.Resolve(p.Props).Props, f.Props) is var from ? from.With(direct) with { Style = direct.Style } : direct;
            // a display equation has an alignment of its own, in OpenDocument it is that of its paragraph
            if (p.Text.Trim() == "\uFFFC" && p.Objects[0].Object is MathObject { Display: true } math) direct = direct with { Align = math.Xml.Path("m:oMathParaPr", "m:jc")?["m:val"] switch { "left" => ParaAlign.Left, "right" => ParaAlign.Right, _ => ParaAlign.Center } };
            var content = new Inline(this, p, f);
            var segments = content.Write(_cap);
            var cap = _cap;
            _cap = null;
            var pending = _pending.ToString();
            _pending.Clear();

            if (numbered) Item(f.NumId, f.NumLevel);
            else if (_carried is null) CloseLists();
            var element = heading ? "h" : "p";
            for (var i = 0; i < segments.Count; i++)
            {
                var (xml, before) = segments[i];
                if (before is not null) _break = before;
                // nothing behind a break: the next paragraph begins there
                // (behind a page break; the end of a paragraph goes along into the next column)
                if (i > 0 && i == segments.Count - 1 && xml.Length == 0 && p.Section is null && before == "page") break;
                if (i == 0 && xml.Length == 0 && segments.Count > 1 && pending.Length == 0 && (segments[1].Xml.Length > 0 || segments[1].Before == "column")) continue;
                if (_carried is { } c && i == 0)
                {
                    _carried = (c.Element, c.Attributes, c.Content + pending + xml);
                    if (segments.Count == 1 && content.MarkDeleted) return;
                    EndCarried();
                    continue;
                }
                var props = i == 0 || i == 1 && segments[0].Xml.Length == 0 ? direct : direct with { IndentFirst = 0, SpaceBefore = 0, NumId = null };
                var letters = content.WholeLook;
                var drop = cap is { } k && i == 0 ? $"<style:drop-cap style:lines=\"{Math.Clamp(k.Frame.Lines ?? 3, 2, 10)}\" style:length=\"{k.Letters.Text.Length}\" style:distance=\"{TwipsToPt(k.Frame.HSpace)}\"{CapStyle(k.Letters)}/>" : "";
                var list = numbered && p.Props.NumId is not null ? $" style:list-style-name=\"{A(writer.ListName(f.NumId, auto == writer._shared))}\"" : p.Props.NumId == 0 && Styles.Resolve(ParaProps.Empty with { Style = f.StyleId }).NumId > 0 ? " style:list-style-name=\"\"" : "";
                var name = StyleName(props, f, letters, content.IsEmpty ? null : false, drop, list);
                var attributes = $" text:style-name=\"{A(name)}\"";
                if (heading)
                {
                    attributes += $" text:outline-level=\"{f.OutlineLevel + 1}\"";
                    if (p.Props.NumId == 0) attributes += " text:is-list-header=\"true\"";
                }
                if (f.NumId > 0 && !content.IsEmpty && p.MarkProps != RunProps.Empty && p.MarkProps with { Extra = null } != letters) attributes += $" loext:marker-style-name=\"{A(content.StyleOf(p.MarkProps))}\"";
                if (content.MarkDeleted && i == segments.Count - 1)
                {
                    _carried = (element, attributes, pending + xml);
                    return;
                }
                _xml.Append($"<text:{element}{attributes}>").Append(i == 0 ? pending : "").Append(xml).Append($"</text:{element}>");
            }
        }

        private void EndCarried()
        {
            var (element, attributes, content) = _carried!.Value;
            _carried = null;
            _xml.Append($"<text:{element}{attributes}>{content}{FlushDeleted()}</text:{element}>");
        }

        private string CapStyle(Paragraph letters)
        {
            var r = letters.PropsAt(0);
            var own = new RunProps { Fonts = r.Fonts, Color = r.Color, Bold = r.Bold, Italic = r.Italic };
            return own == RunProps.Empty ? "" : $" style:style-name=\"{A(auto.Style("text", "T", writer.TextProperties(own, null, null, 12)))}\"";
        }

        /// <summary>
        /// The style of a paragraph: the named one when nothing is set directly, else an automatic one based on it. The page style and break that wait are used up.
        /// </summary>
        private string StyleName(ParaProps direct, ParaFormat whole, RunProps letters, bool? _, string inside, string attributes)
        {
            var parent = writer.ParagraphStyleName(whole.StyleId);
            var more = new StringBuilder();
            if (_master is not null)
            {
                attributes += $" style:master-page-name=\"{A(_master)}\"";
                more.Append($" style:page-number=\"{(_pageNumber is { } n ? n.ToString(CultureInfo.InvariantCulture) : "auto")}\"");
                if (_break is "even-page" or "odd-page") more.Append($" fo:break-before=\"{_break}\"");
                direct = direct with { PageBreakBefore = null };
                (_master, _pageNumber, _break) = (null, null, null);
            }
            else if (_break is not null)
            {
                more.Append($" fo:break-before=\"{_break}\"");
                direct = direct with { PageBreakBefore = null };
                _break = null;
            }
            direct = direct with { Style = null, NumId = null, NumLevel = null, Frame = null, OutlineLevel = null, Extra = null, TextDirection = null };
            var named = Styles.Resolve(ParaProps.Empty with { Style = whole.StyleId });
            var properties = writer.Properties(direct, whole, Moves(direct, whole, named), more.ToString(), inside);
            var size = letters.Size is { } own ? own / 2.0 : Styles.Resolve(RunProps.Empty, whole.StyleId, table).Size;
            var text = writer.TextProperties(letters with { Style = null }, whole, direct.SuppressHyphens, size);
            return properties.Length + text.Length + attributes.Length == 0 ? parent : auto.Style("paragraph", "P", properties + text, $" style:parent-style-name=\"{A(parent)}\"{attributes}");
        }

        private static bool Moves(ParaProps direct, ParaFormat whole, ParaFormat named) => direct.Tabs is null && named.Tabs.Length > 0 && Math.Abs(whole.IndentStart - named.IndentStart) > 0.01;

        // ───────────── frames of paragraphs ─────────────

        /// <summary>Paragraphs Word shows in a frame, as a text frame that hangs on the next paragraph.</summary>
        private void Framed(List<Block> blocks, FrameProps frame)
        {
            var inside = new Flow(writer, part, auto, StoryPlace.TextBox, null, depth + 1);
            inside.Blocks(blocks);
            inside.Finish();
            var width = frame.Width is > 0 and var w ? w / 20.0 : 144;
            string across = frame.XAlign ?? (frame.X is null ? "left" : "from-left"), down = frame.YAlign ?? "from-top";
            var style = auto.Style("graphic", "fr", $"<style:graphic-properties style:wrap=\"{(frame.Wrap is "notBeside" ? "none" : "parallel")}\" style:number-wrapped-paragraphs=\"no-limit\" fo:margin-left=\"{TwipsToPt(frame.HSpace)}\" fo:margin-right=\"{TwipsToPt(frame.HSpace)}\" fo:margin-top=\"{TwipsToPt(frame.VSpace)}\" fo:margin-bottom=\"{TwipsToPt(frame.VSpace)}\""
                + $" style:horizontal-pos=\"{across}\" style:horizontal-rel=\"{(frame.HAnchor switch { "page" => "page", "margin" => "page-content", _ => "paragraph" })}\" style:vertical-pos=\"{(down == "inline" ? "from-top" : down == "center" ? "middle" : down)}\" style:vertical-rel=\"{(frame.VAnchor switch { "page" => "page", "margin" => "page-content", _ => "paragraph" })}\" fo:padding=\"0pt\" fo:border=\"none\" draw:fill=\"none\" fo:background-color=\"transparent\"/>");
            _pending.Append($"<draw:frame draw:style-name=\"{style}\" draw:name=\"Frame{++writer._ids}\" text:anchor-type=\"paragraph\"{(across == "from-left" ? $" svg:x=\"{TwipsToPt(frame.X ?? 0)}\"" : "")}{(down is "from-top" or "inline" ? $" svg:y=\"{TwipsToPt(frame.Y ?? 0)}\"" : "")} svg:width=\"{Pt(width)}\"><draw:text-box fo:min-height=\"{TwipsToPt(frame.Height ?? 0)}\">{inside.Xml}</draw:text-box></draw:frame>");
        }

        // ───────────── tracked changes ─────────────

        /// <summary>Deleted text that is not in the file yet, a piece for each paragraph it was in.</summary>
        private List<string>? _deleted;
        private string _deletedBy = "";

        private string FlushDeleted()
        {
            if (_deleted is null) return "";
            var id = writer.Region("deletion", _deletedBy, string.Concat(_deleted.Select(d => $"<text:p text:style-name=\"{A(writer.ParagraphStyleName(null))}\">{d}</text:p>")));
            _deleted = null;
            return $"<text:change text:change-id=\"{id}\"/>";
        }

        private (string Id, string By)? _inserting;
        private bool _insertEnds;
    }

    /// <summary>How far the lists of one definition have come.</summary>
    private sealed class ListState
    {
        public string? Last { get; set; }
        public HashSet<int> Begun { get; } = [];
    }

    private readonly Dictionary<string, ListState> _listStates = new(StringComparer.Ordinal);
    private string? _lastList;

    private ListState StateOf(string key) => _listStates.TryGetValue(key, out var s) ? s : _listStates[key] = new ListState();

    /// <summary>Notes a change with who made it and gives its id.</summary>
    private string Region(string kind, string raw, string inside = "")
    {
        var id = "ct" + N(++_ids);
        string Of(string name)
        {
            var at = raw.IndexOf($" {name}=\"", StringComparison.Ordinal);
            return at < 0 ? "" : raw[(at + name.Length + 3)..raw.IndexOf('"', at + name.Length + 3)];
        }
        var date = Of("w:date");
        _regions.Append($"<text:changed-region xml:id=\"{id}\" text:id=\"{id}\"><text:{kind}><office:change-info><dc:creator>{XmlText.Content(XmlText.Decode(Of("w:author")))}</dc:creator>{(date.Length == 0 ? "" : $"<dc:date>{date.TrimEnd('Z')}</dc:date>")}</office:change-info>{inside}</text:{kind}></text:changed-region>");
        return id;
    }

    // ───────────── bookmarks ─────────────

    private readonly Dictionary<int, string> _bookmarks = [];

    private string BookmarkStart(int id, string name)
    {
        _bookmarks[id] = name;
        return $"<text:bookmark-start text:name=\"{A(name)}\"/>";
    }

    private string BookmarkEnd(int id) => _bookmarks.Remove(id, out var name) ? $"<text:bookmark-end text:name=\"{A(name)}\"/>" : "";
}
