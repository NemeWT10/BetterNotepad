using System.Text;
using System.Text.RegularExpressions;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Xml;
using BetterNotepad.OpenDocument.Common;
using BetterNotepad.Word.Model;

namespace BetterNotepad.OpenDocument.Text;

internal sealed partial class OdtWriter
{
    /// <summary>An instruction of Word taken apart: PAGEREF _Toc1 \h → kind, arguments, switches with their values.</summary>
    private sealed record Code(string Kind, List<string> Arguments, List<(string Name, string Value)> Switches)
    {
        public static Code Parse(string instruction)
        {
            var words = Regex.Matches(instruction, "\"((?:[^\"\\\\]|\\\\.)*)\"|(\\S+)").Select(m => (Text: m.Groups[1].Success ? m.Groups[1].Value : m.Value, Quoted: m.Groups[1].Success)).ToList();
            var code = new Code(words.Count == 0 ? "" : words[0].Text.ToUpperInvariant(), [], []);
            for (var i = 1; i < words.Count; i++)
            {
                if (words[i].Quoted || !words[i].Text.StartsWith('\\') || words[i].Text.Length < 2)
                {
                    code.Arguments.Add(words[i].Text);
                    continue;
                }
                var name = words[i].Text[..2].ToLowerInvariant();
                var value = words[i].Text[2..];
                // switches that are followed by a value
                if (value.Length == 0 && i + 1 < words.Count && (words[i + 1].Quoted || !words[i + 1].Text.StartsWith('\\')) && TakesValue(code.Kind, name)) value = words[++i].Text;
                code.Switches.Add((name, value));
            }
            return code;
        }

        private static bool TakesValue(string kind, string name) => name is "\\*" or "\\@" or "\\#" || kind switch
        {
            "TOC" => name is "\\o" or "\\c" or "\\t" or "\\b" or "\\l" or "\\n" or "\\s" or "\\p" or "\\a" or "\\f" or "\\d", "INDEX" => name is "\\c" or "\\e" or "\\g" or "\\h" or "\\k" or "\\l" or "\\s" or "\\b" or "\\f" or "\\z", "SEQ" => name is "\\r" or "\\s",
            "HYPERLINK" => name is "\\l" or "\\o" or "\\t", "XE" => name is "\\r" or "\\t" or "\\f", "TC" => name is "\\l" or "\\f", _ => false,
        };

        public string? Switch(string name) => Switches.Find(s => s.Name == name) is { Name: not null } s ? s.Value : null;

        /// <summary>Only switches with these names (and those that say nothing: keep the formatting).</summary>
        public bool Only(params ReadOnlySpan<string> names)
        {
            foreach (var (name, value) in Switches)
                if (!names.Contains(name) && !(name == "\\*" && (value.Equals("MERGEFORMAT", StringComparison.OrdinalIgnoreCase) || value.Equals("CHARFORMAT", StringComparison.OrdinalIgnoreCase)))) return false;
            return true;
        }

        /// <summary>style:num-format for \* roman and the like; null for one there is none for.</summary>
        public string? NumFormat()
        {
            foreach (var (name, value) in Switches)
                if (name == "\\*")
                    switch (value)
                    {
                        case "roman": return "i";
                        case "ROMAN" or "Roman": return "I";
                        case "alphabetic": return "a";
                        case "ALPHABETIC": return "A";
                        case "Arabic" or "ARABIC" or "arabic" or "MERGEFORMAT" or "CHARFORMAT" or "Mergeformat": break;
                        default: return null;
                    }
            return "1";
        }
    }

    /// <summary>"d MMMM yyyy" as a date style.</summary>
    private static string DateXml(string picture, string name)
    {
        var sb = new StringBuilder();
        var hours = picture.IndexOfAny(['h', 'H']) >= 0;
        var date = picture.IndexOfAny(['d', 'M', 'y', 'Y', 'D']) >= 0;
        for (var i = 0; i < picture.Length;)
        {
            var c = picture[i];
            var n = 1;
            while (i + n < picture.Length && picture[i + n] == c) n++;
            var style = n > 1 ? " number:style=\"long\"" : "";
            if (c == '\'')
            {
                var end = picture.IndexOf('\'', i + 1);
                if (end < 0) end = picture.Length;
                Text(picture[(i + 1)..end]);
                i = Math.Min(picture.Length, end + 1);
                continue;
            }
            if (picture.AsSpan(i).StartsWith("am/pm", StringComparison.OrdinalIgnoreCase))
            {
                sb.Append("<number:am-pm/>");
                i += 5;
                continue;
            }
            switch (c)
            {
                case 'd' or 'D': sb.Append(n > 2 ? $"<number:day-of-week{(n > 3 ? " number:style=\"long\"" : "")}/>" : $"<number:day{style}/>"); break;
                case 'M': sb.Append(n > 2 ? $"<number:month number:textual=\"true\"{(n > 3 ? " number:style=\"long\"" : "")}/>" : $"<number:month{style}/>"); break;
                case 'y' or 'Y': sb.Append(n > 2 ? "<number:year number:style=\"long\"/>" : "<number:year/>"); break;
                case 'h' or 'H': sb.Append($"<number:hours{style}/>"); break;
                case 'm' when hours || !date: sb.Append($"<number:minutes{style}/>"); break;
                case 's': sb.Append($"<number:seconds{style}/>"); break;
                default: Text(new string(c, n)); break;
            }
            i += n;
        }
        var kind = date ? "date" : "time";
        return $"<number:{kind}-style style:name=\"{name}\">{sb.Replace("</number:text><number:text>", "")}</number:{kind}-style>";

        void Text(string s) => sb.Append($"<number:text>{XmlText.Content(s)}</number:text>");
    }

    private int _references, _indexes;

    private sealed partial class Flow
    {
        private sealed partial class Inline
        {
            /// <summary>Fields left open here, by their number: what closes each of them.</summary>
            private readonly Dictionary<int, string> _fields = [];

            /// <summary>A field: one OpenDocument knows is written as a whole and its text passed over; any other keeps its code in marks around its text.</summary>
            private bool Field(ref int index, ref int at)
            {
                var m = _p.Marks[index].Mark;
                if (_flow._indexFields.Contains(m.Id)) return false;
                var code = Code.Parse(m.Value ?? "");
                var end = Array.FindIndex(_p.Marks, index + 1, x => x.Mark.Kind == MarkKind.FieldEnd && x.Mark.Id == m.Id);
                switch (code.Kind)
                {
                    case "XE" when code.Arguments.Count > 0: Entry(code); return false;
                    case "TC" when code.Arguments.Count > 0:
                        _out.Append($"<text:toc-mark text:string-value=\"{A(code.Arguments[0])}\" text:outline-level=\"{(int.TryParse(code.Switch("\\l"), out var level) ? Math.Clamp(level, 1, 9) : 1)}\"/>");
                        return false;
                    case "HYPERLINK" when end >= 0 && _closers.Count == 0:
                    {
                        var target = (code.Arguments.FirstOrDefault() ?? "") + (code.Switch("\\l") is { Length: > 0 } place ? "#" + place : "");
                        Live();
                        Open(m.Id, $"<text:a xlink:type=\"simple\" xlink:href=\"{A(target)}\"{LinkStyle(m)}>", "</text:a>");
                        return false;
                    }
                    case "FORMCHECKBOX":
                    {
                        var on = Regex.IsMatch(m.Raw, "<w:checked(/>| w:val=\"(1|true|on)\")") || !m.Raw.Contains("<w:checked", StringComparison.Ordinal) && Regex.IsMatch(m.Raw, "<w:default(/>| w:val=\"(1|true|on)\")");
                        _out.Append($"<loext:content-control loext:checkbox=\"true\" loext:checked=\"{(on ? "true" : "false")}\" loext:checked-state=\"☒\" loext:unchecked-state=\"☐\">{(on ? "☒" : "☐")}</loext:content-control>");
                        return end >= 0 && Skip(end, ref index, ref at);
                    }
                }
                if (end >= 0 && Whole(code, _p.Text[at.._p.Marks[end].Offset].Replace(Paragraph.Object.ToString(), ""), at) is { } xml)
                {
                    Live();
                    var (open, close) = at < _p.Text.Length ? Span(_p.PropsAt(at)) : ("", "");
                    _out.Append(open).Append(xml).Append(close);
                    _blank = false;
                    // bookmarks and comments that stand in the shown text are kept behind it
                    for (var i = index + 1; i < end; i++)
                        if (_p.Marks[i].Mark.Kind is MarkKind.BookmarkStart or MarkKind.BookmarkEnd or MarkKind.CommentStart or MarkKind.CommentEnd or MarkKind.CommentReference)
                        {
                            int k = i, same = at;
                            Mark(ref k, ref same);
                        }
                    return Skip(end, ref index, ref at);
                }
                if (code.Kind is "CITATION" or "BIBLIOGRAPHY") _writer._losses.Add(LossKind.Bibliography);
                if (code.Kind is "MERGEFIELD" && code.Arguments.Count == 0 || code.Kind is "" or "PRIVATE" or "ADVANCE") return false;
                // the way LibreOffice carries fields of Word it does not know
                Live();
                _out.Append($"<field:fieldmark-start text:name=\"Field{++_writer._references}\" field:type=\"{(code.Kind is "FORMTEXT" ? "vnd.oasis.opendocument.field.FORMTEXT" : "vnd.oasis.opendocument.field.UNHANDLED")}\"><field:param field:name=\"vnd.oasis.opendocument.field.code\" field:value=\"{A((m.Value ?? "").Trim())}\"/></field:fieldmark-start>");
                if (end >= 0) _fields[m.Id] = "<field:fieldmark-end/>";
                else _flow._openFields.Add(m.Id);
                return false;
            }

            private bool Skip(int end, ref int index, ref int at)
            {
                at = _p.Marks[end].Offset;
                index = end + 1;
                return true;
            }

            private void FieldEnd(int id)
            {
                if (_fields.Remove(id, out var close)) _out.Append(close);
                else if (_opened.Remove(id) && _closers.TryPop(out var link)) _out.Append(link);
                else if (_flow._openFields.Remove(id)) _out.Append("<field:fieldmark-end/>");
            }

            private void Entry(Code code)
            {
                var levels = Regex.Split(code.Arguments[0], "(?<!\\\\):").Select(l => l.Replace("\\:", ":")).ToArray();
                var keys = string.Concat(levels.Take(Math.Min(2, levels.Length - 1)).Select((k, i) => $" text:key{i + 1}=\"{A(k)}\""));
                _out.Append($"<text:alphabetical-index-mark text:string-value=\"{A(levels[^1])}\"{keys}{(code.Switch("\\b") is not null ? " text:main-entry=\"true\"" : "")}/>");
            }

            /// <summary>The element of a field with the text it shows; null for one OpenDocument has no like for.</summary>
            private string? Whole(Code c, string shown, int at)
            {
                var text = new StringBuilder();
                var blank = false;
                OdfXml.AppendText(text, shown, ref blank);
                string Simple(string name, string attributes = "") => $"<text:{name}{attributes}>{text}</text:{name}>";
                string Dated(string name)
                {
                    var picture = c.Switch("\\@");
                    var style = picture is null ? "" : $" style:data-style-name=\"{_flow.Auto.Add("N", picture, n => DateXml(picture, n))}\"";
                    return Simple(name, style);
                }
                switch (c.Kind)
                {
                    case "PAGE" when c.Only("\\*") && c.NumFormat() is { } f: return Simple("page-number", $" text:select-page=\"current\"{(f == "1" ? "" : $" style:num-format=\"{f}\"")}");
                    case "NUMPAGES" when c.Only("\\*") && c.NumFormat() is { } f: return Simple("page-count", f == "1" ? "" : $" style:num-format=\"{f}\"");
                    case "DATE" when c.Only("\\@"): return Dated("date");
                    case "TIME" when c.Only("\\@"): return Dated("time");
                    case "CREATEDATE" when c.Only("\\@"): return Dated("creation-date");
                    case "SAVEDATE" when c.Only("\\@"): return Dated("modification-date");
                    case "PRINTDATE" when c.Only("\\@"): return Dated("print-date");
                    case "AUTHOR" when c.Only(): return Simple("initial-creator");
                    case "LASTSAVEDBY" when c.Only(): return Simple("creator");
                    case "TITLE" when c.Only(): return Simple("title");
                    case "SUBJECT" when c.Only(): return Simple("subject");
                    case "KEYWORDS" when c.Only(): return Simple("keywords");
                    case "COMMENTS" when c.Only(): return Simple("description");
                    case "REVNUM" when c.Only(): return Simple("editing-cycles");
                    case "EDITTIME" when c.Only(): return Simple("editing-duration");
                    case "FILENAME" when c.Only("\\p"): return Simple("file-name", $" text:display=\"{(c.Switch("\\p") is null ? "name-and-extension" : "full")}\"");
                    case "TEMPLATE" when c.Only(): return Simple("template-name");
                    case "NUMWORDS" when c.Only(): return Simple("word-count");
                    case "NUMCHARS" when c.Only(): return Simple("character-count");
                    case "DOCPROPERTY" when c.Only() && c.Arguments.Count == 1: return Simple("user-defined", $" text:name=\"{A(c.Arguments[0])}\"");
                    case "MERGEFIELD" when c.Only() && c.Arguments.Count == 1: return Simple("database-display", $" text:table-name=\"\" text:table-type=\"table\" text:column-name=\"{A(c.Arguments[0])}\" text:database-name=\"\"");
                    case "STYLEREF" when c.Only("\\n") && c.Arguments.Count == 1 && Heading(c.Arguments[0]) is { } level: return Simple("chapter", $" text:display=\"{(c.Switch("\\n") is null ? "name" : "plain-number")}\" text:outline-level=\"{level}\"");
                    case "SEQ" when c.Only("\\*") && c.Arguments.Count == 1 && c.NumFormat() is { } f:
                    {
                        var name = c.Arguments[0];
                        _writer._sequences.Add(name);
                        return Simple("sequence", $" text:ref-name=\"ref{A(name)}{_writer._references++}\" text:name=\"{A(name)}\" text:formula=\"ooow:{A(name)}+1\" style:num-format=\"{f}\"");
                    }
                    case "PAGEREF" when c.Only("\\h") && c.Arguments.Count == 1: return Reference("page");
                    case "REF" when c.Only("\\h", "\\p", "\\r", "\\n", "\\w") && c.Arguments.Count == 1:
                        return Reference(c.Switch("\\p") is not null ? "direction" : c.Switch("\\r") is not null ? "number" : c.Switch("\\n") is not null ? "number-no-superior" : c.Switch("\\w") is not null ? "number-all-superior" : "text");
                    case "NOTEREF" when c.Only("\\h") && c.Arguments.Count == 1 && _writer.NoteAt(c.Arguments[0]) is { } note: return Simple("note-ref", $" text:note-class=\"{note.Class}\" text:reference-format=\"text\" text:ref-name=\"{note.Id}\"");
                    default: return null;
                }

                string Reference(string format) => Simple("bookmark-ref", $" text:reference-format=\"{format}\" text:ref-name=\"{A(c.Arguments[0])}\"");
            }

            private int? Heading(string name) =>
                OdtNames.Known(name, false) is { Name: var known } && known.StartsWith("heading ", StringComparison.Ordinal) ? known[^1] - '0' : int.TryParse(name, out var n) && n is >= 1 and <= 9 ? n : null;

            // ───────────── content controls ─────────────

            private void Control(InlineMark m)
            {
                Live();
                var raw = m.Raw;
                string? Val(string element, string attribute = "w:val")
                {
                    var found = Regex.Match(raw, $"<{element}\\b[^>]*?\\b{attribute}=\"([^\"]*)\"");
                    return found.Success ? found.Groups[1].Value : null; // stays escaped as it is
                }
                bool Has(string element) => Regex.IsMatch(raw, $"<{element}[ />]");
                var sb = new StringBuilder("<loext:content-control");
                if (Has("w:showingPlcHdr")) sb.Append(" loext:showing-place-holder=\"true\"");
                if (Has("w14:checkbox"))
                {
                    string State(string element, string usual) => int.TryParse(Val(element, "w14:val"), System.Globalization.NumberStyles.HexNumber, null, out var c) && c is > 0x20 and < 0xD800 ? ((char)c).ToString() : usual;
                    sb.Append($" loext:checkbox=\"true\" loext:checked=\"{(XElem.ParseBool(Val("w14:checked", "w14:val")) == true ? "true" : "false")}\" loext:checked-state=\"{State("w14:checkedState", "☒")}\" loext:unchecked-state=\"{State("w14:uncheckedState", "☐")}\"");
                }
                if (Has("w:comboBox")) sb.Append(" loext:combobox=\"true\"");
                if (Has("w:dropDownList")) sb.Append(" loext:dropdown=\"true\"");
                if (Has("w:date")) sb.Append($" loext:date=\"true\"{(Val("w:dateFormat") is { } format ? $" loext:date-format=\"{format}\"" : "")}{(Val("w:date", "w:fullDate") is { } now ? $" loext:current-date=\"{now}\"" : "")}");
                if (Has("w:text")) sb.Append(" loext:plain-text=\"true\"");
                if (Has("w:picture")) sb.Append(" loext:picture=\"true\"");
                foreach (var (element, name) in new[] { ("w:alias", "alias"), ("w:tag", "tag"), ("w:lock", "lock") })
                    if (Val(element) is { Length: > 0 } v) sb.Append($" loext:{name}=\"{v}\"");
                sb.Append('>');
                foreach (Match item in Regex.Matches(raw, "<w:listItem\\b[^>]*>"))
                {
                    var shown = Regex.Match(item.Value, "w:displayText=\"([^\"]*)\"");
                    var value = Regex.Match(item.Value, "w:value=\"([^\"]*)\"");
                    sb.Append($"<loext:list-item loext:display-text=\"{(shown.Success ? shown : value).Groups[1].Value}\" loext:value=\"{value.Groups[1].Value}\"/>");
                }
                Open(m.Id, sb.ToString(), "</loext:content-control>");
            }
        }

        // ───────────── indexes ─────────────

        /// <summary>Fields whose result is written as an index; and others that began in a paragraph and end in a later one.</summary>
        private readonly HashSet<int> _indexFields = [], _openFields = [];

        /// <summary>The last block of a table of contents or index that begins in a paragraph; null when none does.</summary>
        private int? IndexFrom(IReadOnlyList<Block> blocks, int from)
        {
            if (place != StoryPlace.Body || blocks[from] is not Paragraph p) return null;
            foreach (var (_, m) in p.Marks)
            {
                if (m.Kind != MarkKind.FieldStart || m.FieldType is not ("TOC" or "INDEX") || _indexFields.Contains(m.Id)) continue;
                for (var i = from; i < blocks.Count; i++)
                    if (blocks[i] is Paragraph q && q.Marks.Any(x => x.Mark.Kind == MarkKind.FieldEnd && x.Mark.Id == m.Id)) return i;
                return null;
            }
            return null;
        }

        /// <summary>Writes an index and gives the number of the last block it took.</summary>
        private int Index(IReadOnlyList<Block> blocks, int from, int to)
        {
            var first = (Paragraph)blocks[from];
            var field = first.Marks.First(m => m.Mark is { Kind: MarkKind.FieldStart, FieldType: "TOC" or "INDEX" }).Mark;
            _indexFields.Add(field.Id);
            var code = Code.Parse(field.Value ?? "");
            CloseLists();
            // Word lets the field end in the paragraph behind the last entry
            var last = to > from && blocks[to] is Paragraph { Text.Length: 0 } ? to - 1 : to;
            // a section that ends in the index ends behind it
            var number = ++writer._indexes;
            var style = auto.Style("section", "Sect", "<style:section-properties style:editable=\"false\"><style:columns fo:column-count=\"1\" fo:column-gap=\"0pt\"/></style:section-properties>");
            var sequence = code.Switch("\\c");
            var kind = code.Kind == "INDEX" ? "alphabetical-index" : sequence is null ? "table-of-content" : "illustration-index";
            var polish = writer._options.Polish;
            var name = kind switch { "alphabetical-index" => polish ? "Indeks" : "Index", "table-of-content" => polish ? "Spis treści" : "Table of Contents", _ => polish ? "Spis ilustracji" : "Table of Figures" };
            _xml.Append($"<text:{kind} text:style-name=\"{style}\" text:protected=\"false\" text:name=\"{A(name + N(number))}\">");
            if (kind == "table-of-content") _xml.Append(ContentsSource(code));
            else if (kind == "illustration-index") _xml.Append($"<text:illustration-index-source text:caption-sequence-name=\"{A(sequence!)}\" text:caption-sequence-format=\"text\"/>");
            else _xml.Append("<text:alphabetical-index-source/>");
            _xml.Append("<text:index-body>");
            Blocks([.. blocks.Skip(from).Take(last - from + 1)]);
            CloseLists();
            _xml.Append($"</text:index-body></text:{kind}>");
            return last;
        }

        private string ContentsSource(Code code)
        {
            var levels = code.Switch("\\o") is { } range && Regex.Match(range, "(\\d)\\s*-\\s*(\\d)") is { Success: true } m ? Math.Clamp(int.Parse(m.Groups[2].Value), 1, 9) : 9;
            var own = code.Switch("\\t") is { Length: > 0 } t ? t.Split(';', ',') : [];
            var outline = code.Switch("\\o") is not null || code.Switch("\\u") is not null;
            var sb = new StringBuilder($"<text:table-of-content-source text:outline-level=\"{levels}\" text:use-outline-level=\"{(outline ? "true" : "false")}\"{(own.Length > 1 ? " text:use-index-source-styles=\"true\"" : "")}>");
            var links = code.Switch("\\h") is not null;
            for (var i = 1; i <= levels; i++)
            {
                var style = Styles.ByName($"toc {i}") is { } s ? writer._names[s.Id] : $"Contents_20_{i}";
                sb.Append($"<text:table-of-content-entry-template text:outline-level=\"{i}\" text:style-name=\"{A(style)}\">{(links ? "<text:index-entry-link-start/>" : "")}<text:index-entry-chapter/><text:index-entry-text/><text:index-entry-tab-stop style:type=\"right\" style:leader-char=\".\"/><text:index-entry-page-number/>{(links ? "<text:index-entry-link-end/>" : "")}</text:table-of-content-entry-template>");
            }
            for (var i = 0; i + 1 < own.Length; i += 2)
                if (Styles.ByName(own[i].Trim()) is { } s && int.TryParse(own[i + 1].Trim(), out var level) && level is >= 1 and <= 9)
                    sb.Append($"<text:index-source-styles text:outline-level=\"{level}\"><text:index-source-style text:style-name=\"{A(writer._names[s.Id])}\"/></text:index-source-styles>");
            return sb.Append("</text:table-of-content-source>").ToString();
        }
    }

    private Dictionary<string, (string Class, string Id)>? _noteMarks;

    /// <summary>The note a bookmark stands around, by the number it will have.</summary>
    private (string Class, string Id)? NoteAt(string bookmark)
    {
        if (_noteMarks is null)
        {
            _noteMarks = new(StringComparer.Ordinal);
            int foot = 0, end = 0;
            void Walk(IEnumerable<Block> blocks)
            {
                foreach (var b in blocks)
                {
                    if (b is Table t) foreach (var r in t.Rows) foreach (var c in r.Cells) Walk(c.Blocks);
                    if (b is not Paragraph p) continue;
                    foreach (var o in p.Objects)
                    {
                        if (o.Object is not NoteReference n) continue;
                        var id = n.Endnote ? ("endnote", "edn" + N(++end)) : ("footnote", "ftn" + N(++foot));
                        foreach (var (offset, m) in p.Marks)
                            if (m is { Kind: MarkKind.BookmarkStart, Value: { } name } && offset <= o.Offset && p.Marks.Any(x => x.Mark.Kind == MarkKind.BookmarkEnd && x.Mark.Id == m.Id && x.Offset > o.Offset && x.Offset <= o.Offset + 1 + (n.CustomMark ? 3 : 0))) _noteMarks.TryAdd(name, id);
                    }
                }
            }
            Walk(_document.Body.Blocks);
        }
        return _noteMarks.TryGetValue(bookmark, out var found) ? found : null;
    }
}
