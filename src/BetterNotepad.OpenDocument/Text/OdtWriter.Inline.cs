using System.Globalization;
using System.Text;
using BetterNotepad.Office.Drawing;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Word.Model;
using BetterNotepad.Word.Reading;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtWriter
{
    private sealed partial class Flow
    {
        /// <summary>Writes what stands in one paragraph: spans, links, fields, notes, drawings. Page and column breaks part it into pieces.</summary>
        private sealed partial class Inline
        {
            private readonly Flow _flow;
            private readonly OdtWriter _writer;
            private readonly Paragraph _p;
            private readonly ParaFormat _format;
            private readonly List<(string Xml, string? Before)> _segments = [];
            private readonly Dictionary<RunProps, (string Open, string Close)> _spans = [];
            private readonly Stack<string> _closers = new();
            private StringBuilder _out = new();
            private string? _before;
            private bool _blank = true;

            public Inline(Flow flow, Paragraph p, ParaFormat format)
            {
                (_flow, _writer, _p, _format) = (flow, flow.Writer, p, format);
                var marks = p.MarkProps.Extra ?? "";
                MarkDeleted = marks.Contains("<w:del ", StringComparison.Ordinal) || marks.Contains("<w:moveFrom ", StringComparison.Ordinal);
                _markInserted = marks.Contains("<w:ins ", StringComparison.Ordinal) || marks.Contains("<w:moveTo ", StringComparison.Ordinal);
                IsEmpty = p.Text.Length == 0;
                WholeLook = RunProps.Empty;
                if (IsEmpty) WholeLook = Effective(p.MarkProps) with { Style = null, Extra = null };
                // the same look from the first letter to the mark belongs to the paragraph
                else if (p.Runs.Length == 1 && p.Runs[0].Props is { Style: null } only && only != RunProps.Empty && only with { Extra = null } == p.MarkProps with { Extra = null } && Plain(only.Extra) is null) WholeLook = Effective(only) with { Extra = null };
            }

            public bool IsEmpty { get; }

            /// <summary>The end of the paragraph is deleted: it goes on in the next one.</summary>
            public bool MarkDeleted { get; }

            private readonly bool _markInserted;

            /// <summary>Formatting that goes into the style of the paragraph because all its letters have it.</summary>
            public RunProps WholeLook { get; }

            public List<(string Xml, string? Before)> Write((Paragraph Letters, FrameProps Frame)? cap)
            {
                if (cap is { } c)
                {
                    // the first letters stand in the text again; their size and place come from the style
                    OdfXml.AppendText(_out, c.Letters.Text, ref _blank);
                    foreach (var o in c.Letters.Objects) Object(o.Object, c.Letters.PropsAt(o.Offset));
                }
                var marks = _p.Marks;
                int at = 0, mark = 0, run = 0;
                while (true)
                {
                    for (; mark < marks.Length && marks[mark].Offset <= at; mark++)
                        if (Mark(ref mark, ref at)) break;
                    if (mark < marks.Length && marks[mark].Offset <= at) continue;
                    if (at >= _p.Text.Length) break;
                    while (run < _p.Runs.Length - 1 && _p.Runs[run].End <= at) run++;
                    var props = _p.Runs[run].Props;
                    var end = Math.Min(_p.Runs[run].End, _p.Text.Length);
                    if (mark < marks.Length) end = Math.Min(end, marks[mark].Offset);
                    Letters(at, end, props);
                    at = end;
                }
                // changes that end with the paragraph
                if (_flow._insertEnds && !_markInserted) EndInsert();
                if (_markInserted && _flow._inserting is null) StartInsert(_p.MarkProps.Extra!);
                if (_markInserted) _flow._insertEnds = true;
                while (_closers.TryPop(out var left)) _out.Append(left);
                if (MarkDeleted)
                {
                    if (_flow._deleted is null) (_flow._deleted, _flow._deletedBy) = ([""], _p.MarkProps.Extra!);
                    _flow._deleted.Add("");
                }
                else _out.Append(_flow.FlushDeleted());
                Break(null);
                return _segments;
            }

            private void Break(string? next)
            {
                _segments.Add((_out.ToString(), _before));
                _out = new StringBuilder();
                (_before, _blank) = (next, true);
            }

            // ───────────── letters ─────────────

            private void Letters(int from, int to, RunProps props)
            {
                Live();
                var (open, close) = Span(props);
                var inside = false;
                void Open()
                {
                    if (!inside) _out.Append(open);
                    inside = true;
                }
                void Close()
                {
                    if (inside) _out.Append(close);
                    inside = false;
                }
                var start = from;
                for (var i = from; i <= to; i++)
                {
                    if (i < to && _p.Text[i] is not (Paragraph.Object or Paragraph.PageBreak or Paragraph.ColumnBreak)) continue;
                    if (i > start)
                    {
                        Open();
                        OdfXml.AppendText(_out, _p.Text.AsSpan(start, i - start), ref _blank);
                    }
                    start = i + 1;
                    if (i == to) break;
                    if (_p.Text[i] == Paragraph.Object)
                    {
                        if (_p.ObjectAtOffset(i) is not { } o) continue;
                        // what floats belongs beside spans; what stands in the line has the size of the letters around it, which the height of the line needs
                        if (o is DrawingObject d && !d.Raw.Contains("<wp:inline", StringComparison.Ordinal)) Close();
                        else Open();
                        Object(o, props);
                        if (_labels.Count > 0 && _labels[^1].From == i + 1)
                        {
                            start = Math.Min(to, _labels[^1].To);
                            i = start - 1;
                        }
                        continue;
                    }
                    Close();
                    if (_closers.Count > 0) _out.Append("<text:line-break/>"); // inside of a link there is no place for a break of the page
                    else Break(_p.Text[i] == Paragraph.PageBreak ? "page" : "column");
                }
                Close();
            }

            /// <summary>Text that stays: what was deleted before it and what was inserted until here ends.</summary>
            private void Live()
            {
                if (_flow._deleted is not null) _out.Append(_flow.FlushDeleted());
                if (_flow._insertEnds) EndInsert();
            }

            public string StyleOf(RunProps props)
            {
                var direct = Effective(props) with { Style = null };
                return _flow.Auto.Style("text", "T", _writer.TextProperties(direct, _format, null, SizeOf(props)));
            }

            private double SizeOf(RunProps props) => _flow.Styles.Resolve(props, _format.StyleId, _flow.Table).Size;

            private (string Open, string Close) Span(RunProps props)
            {
                if (_spans.TryGetValue(props, out var span)) return span;
                if (props.Extra is { } extra && Plain(extra) is { } lost) _writer._losses.Add(lost);
                var named = _writer.NameOf(props.Style, StyleKind.Character);
                if (_flow.Styles.Get(props.Style)?.Name == "Default Paragraph Font") named = null;
                var direct = Effective(props) with { Style = null };
                if (WholeLook != RunProps.Empty && !IsEmpty) direct = RunProps.Empty;
                var text = _writer.TextProperties(direct, _format, null, SizeOf(props));
                var (open, close) = ("", "");
                if (named is not null) (open, close) = ($"<text:span text:style-name=\"{A(named)}\">", "</text:span>");
                if (text.Length > 0) (open, close) = (open + $"<text:span text:style-name=\"{A(_flow.Auto.Style("text", "T", text))}\">", close + "</text:span>");
                return _spans[props] = (open, close);
            }

            /// <summary>What formatting we only carry along and cannot write means to the user; null for nothing to speak of.</summary>
            private static LossKind? Plain(string? extra)
            {
                if (extra is null) return null;
                if (extra.Contains("<w:rPrChange", StringComparison.Ordinal)) return LossKind.TrackedChanges;
                return extra.Contains("<w14:textFill", StringComparison.Ordinal) || extra.Contains("<w14:textOutline", StringComparison.Ordinal) || extra.Contains("<w14:glow", StringComparison.Ordinal) || extra.Contains("<w14:reflection", StringComparison.Ordinal)
                    || extra.Contains("<w14:shadow", StringComparison.Ordinal) || extra.Contains("<w14:props3d", StringComparison.Ordinal) ? LossKind.TextEffects : null;
            }

            /// <summary>
            /// Direct formatting with what OpenDocument would see otherwise: the part of a table's style, and bold that two styles of Word switch off for each other.
            /// </summary>
            private RunProps Effective(RunProps props)
            {
                var sheet = _flow.Styles;
                var now = sheet.Resolve(props, _format.StyleId, _flow.Table);
                var direct = props;
                if (_flow.Table is { } table && table.Run != RunProps.Empty)
                {
                    var without = sheet.Resolve(props, _format.StyleId);
                    direct = (OdtLook.Difference(without.Props, now.Props) with { Style = null }).With(direct);
                    if (now.Bold != without.Bold) direct = direct with { Bold = now.Bold };
                    if (now.Italic != without.Italic) direct = direct with { Italic = now.Italic };
                    if (now.Caps != without.Caps) direct = direct with { Caps = now.Caps };
                }
                if (props.Style is null) return direct;
                bool Shown(Func<RunProps, bool?> get)
                {
                    foreach (var chain in new[] { sheet.Chain(props.Style), sheet.Chain(_format.StyleId) })
                        foreach (var s in chain.Reverse())
                            if (get(s.Run) is { } b) return b;
                    return get(sheet.DefaultRun) ?? false;
                }
                if (props.Bold is null && Shown(r => r.Bold) != now.Bold) direct = direct with { Bold = now.Bold };
                if (props.Italic is null && Shown(r => r.Italic) != now.Italic) direct = direct with { Italic = now.Italic };
                if (props.Caps is null && Shown(r => r.Caps) != now.Caps) direct = direct with { Caps = now.Caps };
                if (props.SmallCaps is null && Shown(r => r.SmallCaps) != now.SmallCaps) direct = direct with { SmallCaps = now.SmallCaps };
                return direct;
            }

            // ───────────── marks ─────────────

            /// <summary>One mark; true when it moved the place in the text (a field written as a whole).</summary>
            private bool Mark(ref int index, ref int at)
            {
                var m = _p.Marks[index].Mark;
                switch (m.Kind)
                {
                    // references to notes name the note itself
                    case MarkKind.BookmarkStart when m.Value?.StartsWith("note_", StringComparison.Ordinal) == true && _writer.NoteAt(m.Value) is not null: break;
                    case MarkKind.BookmarkStart when m.Value is not (null or "_GoBack"): _out.Append(_writer.BookmarkStart(m.Id, m.Value)); break;
                    case MarkKind.BookmarkEnd: _out.Append(_writer.BookmarkEnd(m.Id)); break;
                    case MarkKind.CommentStart: _out.Append(_flow.CommentStart(m.Id)); break;
                    case MarkKind.CommentEnd: _out.Append(_flow.CommentEnd(m.Id)); break;
                    case MarkKind.CommentReference: _out.Append(_flow.CommentAt(m.Id)); break;
                    case MarkKind.LinkStart: Link(m); break;
                    case MarkKind.LinkEnd or MarkKind.WrapEnd when m.Value is not ("ins" or "moveTo"):
                        if (_opened.Remove(m.Id) && _closers.TryPop(out var close)) _out.Append(close);
                        break;
                    case MarkKind.WrapStart when m.Value is "ins" or "moveTo": StartInsert(m.Raw); break;
                    case MarkKind.WrapEnd: _flow._insertEnds = _flow._inserting is not null; break;
                    case MarkKind.WrapStart when m.Value == "sdt": Control(m); break;
                    case MarkKind.FieldStart: return Field(ref index, ref at);
                    case MarkKind.FieldEnd: FieldEnd(m.Id); break;
                    case MarkKind.Raw: Raw(m); break;
                }
                return false;
            }

            /// <summary>Links and controls that were opened here and have to be closed by their ends.</summary>
            private readonly HashSet<int> _opened = [];

            private void Open(int id, string open, string close)
            {
                _out.Append(open);
                _closers.Push(close);
                _opened.Add(id);
            }

            private void Link(InlineMark m)
            {
                var value = m.Value ?? "#";
                string? href = null;
                if (value.StartsWith("rel:", StringComparison.Ordinal))
                {
                    var hash = value.IndexOf('#');
                    var id = hash < 0 ? value[4..] : value[4..hash];
                    if (_writer._package.RelById(_flow.Part, id) is { } rel) href = rel.Target + (hash < 0 ? "" : value[hash..]);
                }
                else if (value.Length > 1) href = value;
                if (href is null || _closers.Count > 0) return;
                string Of(string name)
                {
                    var from = m.Raw.IndexOf($"w:{name}=\"", StringComparison.Ordinal);
                    return from < 0 ? "" : XmlText.Decode(m.Raw[(from + name.Length + 4)..m.Raw.IndexOf('"', from + name.Length + 4)]);
                }
                Live();
                Open(m.Id, $"<text:a xlink:type=\"simple\" xlink:href=\"{A(href)}\"{(Of("tgtFrame") is { Length: > 0 } frame ? $" office:target-frame-name=\"{A(frame)}\"" : "")}{(Of("tooltip") is { Length: > 0 } tip ? $" office:title=\"{A(tip)}\"" : "")}{LinkStyle(m)}>", "</text:a>");
            }

            /// <summary>The style of the letters in a link: without one LibreOffice would make them blue.</summary>
            private string LinkStyle(InlineMark m)
            {
                var from = _p.Marks.First(x => x.Mark == m).Offset;
                var name = from < _p.Text.Length ? _writer.NameOf(_p.PropsAt(from).Style, StyleKind.Character) : null;
                name ??= _writer._document.Styles.ByName("Default Paragraph Font", StyleKind.Character) is { } plain ? _writer._names[plain.Id] : null;
                return name is null ? "" : $" text:style-name=\"{A(name)}\" text:visited-style-name=\"{A(name)}\"";
            }

            private void StartInsert(string raw)
            {
                var by = System.Text.RegularExpressions.Regex.Replace(raw, " w:id=\"[^\"]*\"", "");
                by = by[(by.IndexOf(" w:author", StringComparison.Ordinal) is >= 0 and var at ? at : 0)..].TrimEnd('/', '>', ' ');
                if (_flow._deleted is not null) _out.Append(_flow.FlushDeleted());
                if (_flow._inserting is { } open && open.By == by)
                {
                    _flow._insertEnds = false;
                    return;
                }
                if (_flow._inserting is not null) EndInsert();
                var id = _writer.Region("insertion", by);
                _flow._inserting = (id, by);
                _flow._insertEnds = false;
                _out.Append($"<text:change-start text:change-id=\"{id}\"/>");
            }

            private void EndInsert()
            {
                if (_flow._inserting is { } open) _out.Append($"<text:change-end text:change-id=\"{open.Id}\"/>");
                (_flow._inserting, _flow._insertEnds) = (null, false);
            }

            private void Raw(InlineMark m)
            {
                if (m.Raw.StartsWith("<w:del", StringComparison.Ordinal) || m.Raw.StartsWith("<w:moveFrom ", StringComparison.Ordinal))
                {
                    if (_flow._insertEnds) EndInsert();
                    // read as if it were still there
                    var text = Fragment.Wrap("<w:p>" + m.Raw.Replace("w:delText", "w:t", StringComparison.Ordinal) + "</w:p>");
                    var p = XmlParser.Parse(text).Children[0];
                    var blocks = new List<Block>();
                    var inside = p.Children.FirstOrDefault();
                    if (inside is null) return;
                    var again = Fragment.Wrap("<w:p>" + text[inside.ContentStart..inside.ContentEnd] + "</w:p>");
                    new StoryReader(again, new PropPool()).Read(XmlParser.Parse(again).Children[0], blocks);
                    if (blocks.OfType<Paragraph>().FirstOrDefault() is not { } deleted) return;
                    var flow = new Flow(_writer, _flow.Part, _flow.Auto, StoryPlace.TextBox, _flow.Table, _flow.Depth + 1);
                    var xml = string.Concat(new Inline(flow, deleted, _format).Write(null).Select(s => s.Xml));
                    if (_flow._deleted is null) (_flow._deleted, _flow._deletedBy) = ([""], m.Raw[..(m.Raw.IndexOf('>') + 1)]);
                    _flow._deleted[^1] += xml;
                }
                // code of a field that began in an earlier paragraph, positions of the pointer and the like say nothing here
                else if (m.Raw.Contains("<w:altChunk", StringComparison.Ordinal)) _writer._losses.Add(LossKind.EmbeddedObjects);
            }

            // ───────────── objects ─────────────

            private void Object(InlineObject o, RunProps props)
            {
                switch (o)
                {
                    case NoteReference n: Note(n); break;
                    case NoteNumber: break; // the program writes it
                    case AbsoluteTab:
                        _out.Append("<text:tab/>");
                        break;
                    case MathObject m: _out.Append(_writer.Equation(m, SizeOf(props), _format.Align)); break;
                    case DrawingObject d: _out.Append(_writer.Drawing(_flow, d)); break;
                    case UnknownObject u when u.Raw.StartsWith("<w:ruby", StringComparison.Ordinal):
                    {
                        var x = XmlParser.Parse(Fragment.Wrap(u.Raw)).Children[0];
                        string Text(string name) => XmlText.Content(string.Concat(x.Child(name)?.Descendants().Where(e => e.Name == "w:t").Select(e => e.Text) ?? []));
                        _out.Append($"<text:ruby><text:ruby-base>{Text("w:rubyBase")}</text:ruby-base><text:ruby-text>{Text("w:rt")}</text:ruby-text></text:ruby>");
                        break;
                    }
                    case UnknownObject u: OdfXml.AppendText(_out, u.Shown, ref _blank); break;
                }
                // not every program counts a blank behind a drawing that follows a blank
                if (o is not (DrawingObject or MathObject)) _blank = false;
            }

            private void Note(NoteReference n)
            {
                var id = n.Endnote ? StoryId.Endnote(n.Id) : StoryId.Footnote(n.Id);
                if (_writer._document.Get(id) is not { } story) return;
                var kind = n.Endnote ? "endnote" : "footnote";
                var number = n.Endnote ? ++_writer._endnotes : ++_writer._footnotes;
                // a mark of one's own is the text behind the reference
                var label = "";
                if (n.CustomMark && _p.Objects.First(o => o.Object == n).Offset is var at)
                {
                    var end = at + 1;
                    while (end < _p.Text.Length && _p.Text[end] is not (Paragraph.Object or ' ' or Paragraph.Tab) && _p.PropsAt(end) == _p.PropsAt(at)) end++;
                    label = _p.Text[(at + 1)..end];
                    _labels.Add((at + 1, end));
                }
                var flow = new Flow(_writer, story.Part, _flow.Auto, StoryPlace.Note, null, _flow.Depth + 1);
                flow.Blocks([.. WithoutNumber(story.Blocks, label)]);
                flow.Finish();
                _out.Append($"<text:note text:id=\"{(n.Endnote ? "edn" : "ftn")}{number}\" text:note-class=\"{kind}\"><text:note-citation{(label.Length == 0 ? "" : $" text:label=\"{A(label)}\"")}>{(label.Length == 0 ? N(number) : XmlText.Content(label))}</text:note-citation><text:note-body>{(flow.Xml.Length == 0 ? "<text:p/>" : flow.Xml)}</text:note-body></text:note>");
            }

            /// <summary>Marks of notes that stand in the text as letters and are written with their note.</summary>
            private readonly List<(int From, int To)> _labels = [];

            /// <summary>The text of a note without its number, and without the tab between them that only the indent asks for.</summary>
            private static IEnumerable<Block> WithoutNumber(IReadOnlyList<Block> blocks, string label)
            {
                var first = true;
                foreach (var b in blocks)
                {
                    if (!first || b is not Paragraph p)
                    {
                        yield return b;
                        continue;
                    }
                    first = false;
                    var cut = p.Text.Length > 0 && p.Objects.Any(o => o.Offset == 0 && o.Object is NoteNumber) ? 1 : label.Length > 0 && p.Text.StartsWith(label, StringComparison.Ordinal) ? label.Length : 0;
                    if (cut > 0 && cut < p.Text.Length && p.Text[cut] == Paragraph.Tab) cut++;
                    yield return cut == 0 ? p : From(p, cut);
                }
            }

            /// <summary>A paragraph from a place on.</summary>
            private static Paragraph From(Paragraph p, int at) => new()
            {
                Text = p.Text[at..], Runs = [.. p.Runs.Where(r => r.End > at).Select(r => new RunSpan(r.End - at, r.Props))], Objects = [.. p.Objects.Where(o => o.Offset >= at).Select(o => new ObjectAt(o.Offset - at, o.Object))],
                Marks = [.. p.Marks.Select(m => new MarkAt(Math.Max(0, m.Offset - at), m.Mark))], Props = p.Props, MarkProps = p.MarkProps, Section = p.Section,
            };
        }

        // ───────────── comments ─────────────

        private string CommentStart(int id) => writer.Annotation(id, ranged: true, this);

        private string CommentEnd(int id) => writer._annotated.Contains(id) ? $"<office:annotation-end office:name=\"__Annotation__{id + 1}\"/>" : "";

        private string CommentAt(int id) => writer._annotated.Contains(id) ? "" : writer.Annotation(id, ranged: false, this);
    }

    private int _footnotes, _endnotes;
    private readonly HashSet<int> _annotated = [];

    /// <summary>A comment, where its range starts or where it stands.</summary>
    private string Annotation(int id, bool ranged, Flow at)
    {
        if (!_document.Comments.TryGetValue(id, out var c) || !_annotated.Add(id)) return "";
        var flow = new Flow(this, "word/comments.xml", at.Auto, StoryPlace.Comment, null, at.Depth + 1);
        flow.Blocks(_document.Get(StoryId.Comment(id))?.Blocks ?? []);
        flow.Finish();
        return $"<office:annotation office:name=\"__Annotation__{id + 1}\" loext:resolved=\"{(c.Resolved ? "true" : "false")}\"{(c.ReplyTo is { } parent ? $" loext:parent-name=\"__Annotation__{parent + 1}\"" : "")}><dc:creator>{XmlText.Content(c.Author)}</dc:creator>"
            + $"{(c.Date is { } d ? $"<dc:date>{d.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture)}</dc:date>" : "")}<meta:creator-initials>{XmlText.Content(c.Initials)}</meta:creator-initials>{flow.Xml}</office:annotation>";
    }
}
